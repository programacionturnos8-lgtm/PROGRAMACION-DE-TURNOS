import * as XLSX from 'xlsx';
import JSZip from 'jszip';
import { Collaborator, ShiftRecord, ShiftEquivalence, TrainingNote, CoordinatorAssignment, CoordinatorInfo } from '../types/shifts';
import {
  cleanCedula,
  cedulasEqual,
  canonicalNumericCedulaKey,
  isExplicitValidCedula,
  normalizeName,
  areNamesMatching,
  findEquivalenceForCode,
  applyTrainingNotesToShifts,
  applyCoordinatorsToShifts,
  applyCoordinatorAssignmentsToCollaborators,
  buildCoordinatorId,
  isGenericShiftLine,
  isGenericShiftCargo,
  isPreparationAreaText
} from './matcherService';
import { INITIAL_EQUIVALENCES } from '../data/initialData';

// Catálogo base extendido de turnos industriales colombianos/latinoamericanos (respaldo si el Excel no define alguno)
const DEFAULT_SYSTEM_EQUIVALENCES: ShiftEquivalence[] = [
  ...INITIAL_EQUIVALENCES,
  { codigo: 'M', descripcion: 'Turno Mañana', horario: '06:00 a 14:00', categoria: 'operativo' },
  { codigo: 'T', descripcion: 'Turno Tarde', horario: '14:00 a 22:00', categoria: 'operativo' },
  { codigo: 'N', descripcion: 'Turno Noche', horario: '22:00 a 06:00', categoria: 'operativo' },
  { codigo: 'L', descripcion: 'Descanso Legal / Libre', horario: 'Libre / No programado', categoria: 'descanso' },
  { codigo: 'LIBRE', descripcion: 'Día Libre de Descanso', horario: 'Libre / No programado', categoria: 'descanso' },
  { codigo: 'DESCANSO', descripcion: 'Descanso Semanal Obligatorio', horario: 'Libre / No programado', categoria: 'descanso' },
  { codigo: '6-2', descripcion: 'Turno Primero', horario: '06:00 a 14:00', categoria: 'operativo' },
  { codigo: '2-10', descripcion: 'Turno Segundo', horario: '14:00 a 22:00', categoria: 'operativo' },
  { codigo: '10-6', descripcion: 'Turno Tercero', horario: '22:00 a 06:00', categoria: 'operativo' },
  { codigo: 'INC', descripcion: 'Incapacidad Médica', horario: 'Reposo Médico Certificado', categoria: 'ausencia' },
  { codigo: 'PER', descripcion: 'Permiso Especial Autorizado', horario: 'Permiso Laboral', categoria: 'ausencia' }
];

/**
 * Convierte valores de hora de Excel (seriales fraccionarios 0..1, Date o texto) a formato legible HH:MM.
 */
function formatExcelTimeValue(rawVal: any, formattedVal: any, treatZeroAsMidnight: boolean = false): string {
  const fmtStr = String(formattedVal ?? '').replace(/\u00A0/g, ' ').trim();
  if (fmtStr && (/\d{1,2}:\d{2}/.test(fmtStr) || /\d{1,2}\s*(a\.?m\.?|p\.?m\.?)/i.test(fmtStr))) {
    return fmtStr;
  }

  if (rawVal instanceof Date && !isNaN(rawVal.getTime())) {
    const hh = String(rawVal.getHours()).padStart(2, '0');
    const mm = String(rawVal.getMinutes()).padStart(2, '0');
    return `${hh}:${mm}`;
  }

  // En Excel las horas se almacenan como fracción de día entre 0 y 1 (ej: 0.25 = 06:00, 0.5833 = 14:00)
  if (typeof rawVal === 'number' && rawVal >= 0 && rawVal < 1 && (rawVal !== 0 || treatZeroAsMidnight)) {
    const totalMinutes = Math.round(rawVal * 24 * 60);
    const hh = String(Math.floor(totalMinutes / 60) % 24).padStart(2, '0');
    const mm = String(totalMinutes % 60).padStart(2, '0');
    return `${hh}:${mm}`;
  }

  // Serial de Excel con fecha base 1899-12-30 + fracción horaria (ej: 0.25 o 1.25)
  if (typeof rawVal === 'number' && rawVal >= 1 && rawVal < 5 && rawVal % 1 !== 0) {
    const frac = rawVal % 1;
    const totalMinutes = Math.round(frac * 24 * 60);
    const hh = String(Math.floor(totalMinutes / 60) % 24).padStart(2, '0');
    const mm = String(totalMinutes % 60).padStart(2, '0');
    return `${hh}:${mm}`;
  }

  if (fmtStr) return fmtStr;
  return String(rawVal ?? '').replace(/\u00A0/g, ' ').trim();
}

/**
 * Determina la categoría semántica de una equivalencia a partir del código y descripción.
 */
function inferEquivalenceCategory(code: string, desc: string, horario: string): ShiftEquivalence['categoria'] {
  const text = normalizeName(`${code} ${desc} ${horario}`);
  if (
    code === 'D' ||
    code === 'L' ||
    code === 'DESC' ||
    text.includes('descanso') ||
    text.includes('libre') ||
    text.includes('festivo') ||
    text.includes('compensatorio')
  ) {
    return 'descanso';
  }
  if (
    code === 'VAC' ||
    code === 'INC' ||
    code === 'PER' ||
    text.includes('vacacion') ||
    text.includes('incapacidad') ||
    text.includes('permiso') ||
    text.includes('licencia') ||
    text.includes('calamidad') ||
    text.includes('ausencia')
  ) {
    return 'ausencia';
  }
  if (code === 'CAP' || text.includes('capacitacion') || text.includes('induccion') || text.includes('reunion')) {
    return 'especial';
  }
  return 'operativo';
}

const SPANISH_MONTH_PREFIXES: Record<string, string> = {
  ene: '01',
  feb: '02',
  mar: '03',
  abr: '04',
  may: '05',
  jun: '06',
  jul: '07',
  ago: '08',
  sep: '09',
  oct: '10',
  nov: '11',
  dic: '12'
};

const SPANISH_MONTH_FULL_REGEX =
  /\b(enero|febrero|marzo|abril|mayo|junio|julio|agosto|septiembre|setiembre|octubre|noviembre|diciembre|ene|feb|mar|abr|may|jun|jul|ago|sep|oct|nov|dic)\b/i;

function resolveSpanishMonthNumber(monthText: string): number | undefined {
  const norm = normalizeName(monthText);
  if (!norm) return undefined;
  if (norm.startsWith('set')) return 9;
  const code = SPANISH_MONTH_PREFIXES[norm.slice(0, 3)];
  return code ? parseInt(code, 10) : undefined;
}

function parseExcelSerialDate(serial: number): { y: number; m: number; d: number } | null {
  if (!Number.isFinite(serial) || serial <= 0) return null;
  const ssf = (XLSX as any).SSF || (XLSX as any).default?.SSF;
  if (ssf && typeof ssf.parse_date_code === 'function') {
    const parsed = ssf.parse_date_code(serial);
    if (parsed && parsed.y && parsed.m && parsed.d) {
      return { y: parsed.y, m: parsed.m, d: parsed.d };
    }
  }
  const adjustedSerial = serial >= 60 ? Math.floor(serial) : Math.floor(serial) + 1;
  const dt = new Date(Date.UTC(1899, 11, 30) + adjustedSerial * 86400000);
  if (isNaN(dt.getTime())) return null;
  return { y: dt.getUTCFullYear(), m: dt.getUTCMonth() + 1, d: dt.getUTCDate() };
}

/**
 * Infiere el año y mes predominantes de una hoja a partir de su nombre, títulos y celdas de fecha explícitas.
 */
function inferSheetDateContext(
  sheetName: string,
  rawGrid: any[][],
  fmtGrid: any[][],
  fallbackYear: number = new Date().getFullYear(),
  fallbackMonth: number = new Date().getMonth() + 1
): { year: number; month: number } {
  const ymCounts = new Map<string, number>();
  let detectedYear: number | undefined;
  let detectedMonth: number | undefined;

  const inspectText = (txt: string) => {
    if (!txt) return;
    const yearM = txt.match(/\b(20\d{2})\b/);
    if (yearM && !detectedYear) {
      detectedYear = parseInt(yearM[1], 10);
    }
    const monthM = txt.match(SPANISH_MONTH_FULL_REGEX);
    if (monthM) {
      const mNum = resolveSpanishMonthNumber(monthM[1]);
      if (mNum && !detectedMonth) detectedMonth = mNum;
    }
  };

  inspectText(sheetName);

  for (let r = 0; r < Math.min(rawGrid.length, 40); r++) {
    const row = rawGrid[r] || [];
    for (let c = 0; c < Math.min(row.length, 60); c++) {
      const raw = row[c];
      const fmt = String(fmtGrid[r]?.[c] ?? '').replace(/\u00A0/g, ' ').trim();

      if (raw instanceof Date && !isNaN(raw.getTime())) {
        const key = `${raw.getFullYear()}-${String(raw.getMonth() + 1).padStart(2, '0')}`;
        ymCounts.set(key, (ymCounts.get(key) || 0) + 1);
      } else if (typeof raw === 'number' && raw > 30000 && raw < 60000) {
        const dObj = parseExcelSerialDate(raw);
        if (dObj && dObj.y && dObj.m) {
          const key = `${dObj.y}-${String(dObj.m).padStart(2, '0')}`;
          ymCounts.set(key, (ymCounts.get(key) || 0) + 1);
        }
      } else if (fmt) {
        const isoM = fmt.match(/\b(20\d{2})-(\d{2})-(\d{2})\b/);
        if (isoM) {
          const key = `${isoM[1]}-${isoM[2]}`;
          ymCounts.set(key, (ymCounts.get(key) || 0) + 1);
        } else {
          const slashM = fmt.match(/\b(\d{1,2})[\/\-\.](\d{1,2})[\/\-\.](20\d{2})\b/);
          if (slashM) {
            const m = parseInt(slashM[2], 10);
            if (m >= 1 && m <= 12) {
              const key = `${slashM[3]}-${String(m).padStart(2, '0')}`;
              ymCounts.set(key, (ymCounts.get(key) || 0) + 1);
            }
          } else {
            inspectText(fmt);
          }
        }
      }
    }
  }

  if (ymCounts.size > 0) {
    const best = Array.from(ymCounts.entries()).sort((a, b) => b[1] - a[1])[0][0];
    const [yStr, mStr] = best.split('-');
    return { year: parseInt(yStr, 10), month: parseInt(mStr, 10) };
  }

  return {
    year: detectedYear || fallbackYear,
    month: detectedMonth || fallbackMonth
  };
}

/**
 * Convierte valores de fecha de Excel (números de serie, strings o fechas) a string YYYY-MM-DD
 */
function stripLeadingWeekdayPrefix(str: string): string {
  return str
    .replace(
      /^(?:lunes|lun|martes|mar|miercoles|mi[eé]rcoles|mi[eé]|jueves|jue|viernes|vie|sabado|s[aá]bado|s[aá]b|domingo|dom)[.,:\s\-\n\r]+/i,
      ''
    )
    .trim();
}

/**
 * Convierte valores de fecha de Excel (números de serie, strings o fechas) a string YYYY-MM-DD
 */
export function formatExcelDate(
  raw: any,
  defaultYear: number = new Date().getFullYear(),
  defaultMonth: number = new Date().getMonth() + 1
): string {
  if (raw === null || raw === undefined || raw === '') return '';
  if (raw instanceof Date) {
    if (isNaN(raw.getTime())) return '';
    const y = raw.getFullYear();
    const m = String(raw.getMonth() + 1).padStart(2, '0');
    const d = String(raw.getDate()).padStart(2, '0');
    return `${y}-${m}-${d}`;
  }
  if (typeof raw === 'number') {
    // Número serial de Excel (ej: 45600 -> 2024-11-10)
    if (raw > 20000 && raw < 70000) {
      const dateObj = parseExcelSerialDate(raw);
      if (dateObj) {
        const y = dateObj.y;
        const m = String(dateObj.m).padStart(2, '0');
        const d = String(dateObj.d).padStart(2, '0');
        return `${y}-${m}-${d}`;
      }
    }
    if (raw >= 1 && raw <= 31 && Number.isInteger(raw)) {
      return `${defaultYear}-${String(defaultMonth).padStart(2, '0')}-${String(raw).padStart(2, '0')}`;
    }
    return '';
  }

  const rawText = String(raw).replace(/\u00A0/g, ' ').replace(/\s+/g, ' ').trim();
  if (!rawText) return '';
  const str = stripLeadingWeekdayPrefix(rawText) || rawText;

  // Formato ISO: YYYY-MM-DD
  if (/^\d{4}-\d{2}-\d{2}$/.test(str)) return str;

  // Formato DD/MM/YYYY o DD-MM-YYYY
  const partsSlash = str.split(/[\/\-\.]/);
  if (partsSlash.length === 3 && /^\d+$/.test(partsSlash[0].trim()) && /^\d+$/.test(partsSlash[1].trim()) && /^\d+$/.test(partsSlash[2].trim())) {
    const p0 = parseInt(partsSlash[0], 10);
    const p1 = parseInt(partsSlash[1], 10);
    const p2 = parseInt(partsSlash[2], 10);

    if (partsSlash[0].trim().length === 4 && p1 >= 1 && p1 <= 12 && p2 >= 1 && p2 <= 31) {
      // YYYY/MM/DD
      return `${partsSlash[0].trim()}-${String(p1).padStart(2, '0')}-${String(p2).padStart(2, '0')}`;
    } else if (partsSlash[2].trim().length === 4 && p1 >= 1 && p1 <= 12 && p0 >= 1 && p0 <= 31) {
      // DD/MM/YYYY
      return `${partsSlash[2].trim()}-${String(p1).padStart(2, '0')}-${String(p0).padStart(2, '0')}`;
    } else if (partsSlash[2].trim().length === 2 && p1 >= 1 && p1 <= 12 && p0 >= 1 && p0 <= 31) {
      // DD/MM/YY
      const fullYear = p2 < 50 ? 2000 + p2 : 1900 + p2;
      return `${fullYear}-${String(p1).padStart(2, '0')}-${String(p0).padStart(2, '0')}`;
    }
  }

  // Formato DD/MM (sin año, e.g. "10/11")
  if (partsSlash.length === 2 && /^\d{1,2}$/.test(partsSlash[0].trim()) && /^\d{1,2}$/.test(partsSlash[1].trim())) {
    const day = parseInt(partsSlash[0], 10);
    const month = parseInt(partsSlash[1], 10);
    if (day >= 1 && day <= 31 && month >= 1 && month <= 12) {
      return `${defaultYear}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
    }
  }

  // Días con nombres de mes en español (ej: "10-nov", "10 nov", "10 de nov", "jueves 10 de noviembre")
  const spanishMatch = str.match(
    /(\d{1,2})\s*(?:[\/\-\s]+(?:de\s+)?)?(enero|febrero|marzo|abril|mayo|junio|julio|agosto|septiembre|setiembre|octubre|noviembre|diciembre|ene|feb|mar|abr|may|jun|jul|ago|sep|oct|nov|dic)\b(?:\s*(?:de\s*|del\s*|[-/])?\s*(20\d{2}))?/i
  );
  if (spanishMatch) {
    const day = parseInt(spanishMatch[1], 10);
    const mNum = resolveSpanishMonthNumber(spanishMatch[2]);
    const yNum = spanishMatch[3] ? parseInt(spanishMatch[3], 10) : defaultYear;
    if (day >= 1 && day <= 31 && mNum) {
      return `${yNum}-${String(mNum).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
    }
  }

  // Día de semana + número de día sin mes explícito (ej: "Lun 07", "Martes 8")
  const weekdayDayMatch = rawText.match(
    /^(?:lunes|lun|martes|mar|miercoles|mi[eé]rcoles|mi[eé]|jueves|jue|viernes|vie|sabado|s[aá]bado|s[aá]b|domingo|dom)[.,:\s-]+(\d{1,2})$/i
  );
  if (weekdayDayMatch && weekdayDayMatch[1]) {
    const dayNum = parseInt(weekdayDayMatch[1], 10);
    if (dayNum >= 1 && dayNum <= 31) {
      return `${defaultYear}-${String(defaultMonth).padStart(2, '0')}-${String(dayNum).padStart(2, '0')}`;
    }
  }

  // Fecha incrustada después de texto o día de la semana (ej: "Lunes 03/12/2026" o "2026-12-03")
  const embeddedIso = rawText.match(/(\d{4}-\d{2}-\d{2})/);
  if (embeddedIso) return embeddedIso[1];
  const embeddedSlash = rawText.match(/(\d{1,2})[\/\-\.](\d{1,2})[\/\-\.](\d{2,4})/);
  if (embeddedSlash) {
    const d = parseInt(embeddedSlash[1], 10);
    const m = parseInt(embeddedSlash[2], 10);
    const yRaw = embeddedSlash[3];
    const y = yRaw.length === 2 ? (parseInt(yRaw, 10) < 50 ? 2000 + parseInt(yRaw, 10) : 1900 + parseInt(yRaw, 10)) : parseInt(yRaw, 10);
    if (d >= 1 && d <= 31 && m >= 1 && m <= 12) {
      return `${y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
    }
  }

  return '';
}

/**
 * Extrae una o múltiples fechas YYYY-MM-DD de una celda (ej: "10 y 11/11/2026", "10, 11-nov", o fecha única).
 */
function extractAllDatesFromCell(
  rawVal: any,
  fmtVal: any,
  defaultYear: number,
  defaultMonth: number
): string[] {
  const results: string[] = [];
  const pushValid = (d: string) => {
    if (/^\d{4}-\d{2}-\d{2}$/.test(d) && !results.includes(d)) {
      results.push(d);
    }
  };

  // Priorizar siempre fechas nativas de Excel (Date o serial numérico) antes que la cadena formateada (evita inversión M/D/YY de SheetJS)
  if (rawVal instanceof Date && !isNaN(rawVal.getTime())) {
    pushValid(formatExcelDate(rawVal, defaultYear, defaultMonth));
    if (results.length > 0) return results;
  }
  if (typeof rawVal === 'number' && rawVal > 20000 && rawVal < 70000) {
    pushValid(formatExcelDate(rawVal, defaultYear, defaultMonth));
    if (results.length > 0) return results;
  }

  const fmtStr = String(fmtVal ?? '').replace(/\u00A0/g, ' ').trim();
  const rawStr = typeof rawVal === 'string' ? rawVal.replace(/\u00A0/g, ' ').trim() : '';
  const textToScan = rawStr || fmtStr;

  if (textToScan) {
    // Caso 1: múltiples días compartiendo mes numérico (ej: "10 y 11/11/2026", "10, 11 y 12-11")
    const multiNumericRegex = /\b(\d{1,2}(?:\s*(?:,|y|e)\s*\d{1,2})+)\s*[\/\-\.]\s*(\d{1,2})(?:\s*[\/\-\.]\s*(\d{2,4}))?\b/gi;
    let m: RegExpExecArray | null;
    while ((m = multiNumericRegex.exec(textToScan)) !== null) {
      const days = m[1].match(/\d{1,2}/g) || [];
      const month = parseInt(m[2], 10);
      const yRaw = m[3];
      const year = yRaw
        ? yRaw.length === 2
          ? parseInt(yRaw, 10) < 50
            ? 2000 + parseInt(yRaw, 10)
            : 1900 + parseInt(yRaw, 10)
          : parseInt(yRaw, 10)
        : defaultYear;
      if (month >= 1 && month <= 12) {
        for (const dStr of days) {
          const day = parseInt(dStr, 10);
          if (day >= 1 && day <= 31) {
            pushValid(`${year}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`);
          }
        }
      }
    }

    // Caso 2: múltiples días compartiendo mes en español (ej: "10 y 11 de noviembre", "10, 11-nov 2026")
    const multiSpanishRegex = /\b(\d{1,2}(?:\s*(?:,|y|e)\s*\d{1,2})+)\s*(?:[\/\-\s]+(?:de\s+)?)?(enero|febrero|marzo|abril|mayo|junio|julio|agosto|septiembre|setiembre|octubre|noviembre|diciembre|ene|feb|mar|abr|may|jun|jul|ago|sep|oct|nov|dic)\b(?:\s*(?:de\s*|del\s*)?(20\d{2}))?/gi;
    while ((m = multiSpanishRegex.exec(textToScan)) !== null) {
      const days = m[1].match(/\d{1,2}/g) || [];
      const month = resolveSpanishMonthNumber(m[2]);
      const year = m[3] ? parseInt(m[3], 10) : defaultYear;
      if (month) {
        for (const dStr of days) {
          const day = parseInt(dStr, 10);
          if (day >= 1 && day <= 31) {
            pushValid(`${year}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`);
          }
        }
      }
    }

    // Caso 3: múltiples fechas completas separadas en el mismo texto (ej: "10/11/2026 y 11/11/2026")
    const multiIso = textToScan.match(/\b20\d{2}-\d{2}-\d{2}\b/g) || [];
    multiIso.forEach(pushValid);

    const textWithoutIso = textToScan.replace(/\b20\d{2}-\d{2}-\d{2}\b/g, ' ');
    const multiSlash = textWithoutIso.match(/\b\d{1,2}[\/\-\.]\d{1,2}(?:[\/\-\.]\d{2,4})?\b/g) || [];
    for (const token of multiSlash) {
      pushValid(formatExcelDate(token, defaultYear, defaultMonth));
    }

    const multiSpTokens =
      textToScan.match(
        /\b\d{1,2}\s*(?:[\/\-\s]+(?:de\s+)?)?(?:enero|febrero|marzo|abril|mayo|junio|julio|agosto|septiembre|setiembre|octubre|noviembre|diciembre|ene|feb|mar|abr|may|jun|jul|ago|sep|oct|nov|dic)\b(?:\s*(?:de\s*|del\s*)?20\d{2})?/gi
      ) || [];
    for (const token of multiSpTokens) {
      pushValid(formatExcelDate(token, defaultYear, defaultMonth));
    }
  }

  if (results.length === 0) {
    const singleRaw = formatExcelDate(rawVal, defaultYear, defaultMonth);
    pushValid(singleRaw);
    if (results.length === 0 && fmtVal) {
      pushValid(formatExcelDate(fmtVal, defaultYear, defaultMonth));
    }
    if (results.length === 0) {
      const check = isDateLikeHeader(rawVal || fmtVal, defaultYear, defaultMonth);
      if (check.isDate) pushValid(check.dateStr);
    }
  }

  return results;
}

/**
 * Determina si una celda o encabezado representa una fecha o día en matriz de programación
 */
export function isDateLikeHeader(
  val: any,
  defaultYear: number = new Date().getFullYear(),
  defaultMonth: number = new Date().getMonth() + 1
): { isDate: boolean; dateStr: string } {
  if (val === null || val === undefined || val === '') return { isDate: false, dateStr: '' };

  if (val instanceof Date) {
    const formatted = formatExcelDate(val, defaultYear, defaultMonth);
    return { isDate: /^\d{4}-\d{2}-\d{2}$/.test(formatted), dateStr: formatted };
  }

  // Número serial de fecha en Excel
  if (typeof val === 'number' && val > 30000 && val < 60000) {
    const formatted = formatExcelDate(val, defaultYear, defaultMonth);
    return { isDate: /^\d{4}-\d{2}-\d{2}$/.test(formatted), dateStr: formatted };
  }

  const defaultMonthStr = String(defaultMonth).padStart(2, '0');

  // Número de día del mes (1 a 31) en cuadrículas mensuales
  if (typeof val === 'number' && val >= 1 && val <= 31 && Number.isInteger(val)) {
    return { isDate: true, dateStr: `${defaultYear}-${defaultMonthStr}-${String(val).padStart(2, '0')}` };
  }

  const rawStr = String(val).replace(/\u00A0/g, ' ').replace(/\s+/g, ' ').trim();
  if (!rawStr) return { isDate: false, dateStr: '' };

  // Evitar confundir nombres de turno/línea ("Turno 1", "T1", "Linea 2") con fechas
  const normVal = normalizeName(rawStr);
  if (/^(turno|t|linea|l|area|proceso|semana|sem|mes)\s*\d+$/.test(normVal)) {
    return { isDate: false, dateStr: '' };
  }

  // Quitar prefijo de día de la semana ("Lunes 07/12/2026", "Lun\n07-dic", "Martes 8")
  const str = stripLeadingWeekdayPrefix(rawStr) || rawStr;

  // "1", "02", "15", ... "31"
  if (/^\d{1,2}$/.test(str)) {
    const num = parseInt(str, 10);
    if (num >= 1 && num <= 31) {
      return { isDate: true, dateStr: `${defaultYear}-${defaultMonthStr}-${String(num).padStart(2, '0')}` };
    }
  }

  // Formato ISO directo (o con hora exportada por CSV/Sheets: "2026-12-07 00:00:00")
  const isoDateMatch = str.match(/^(\d{4}-\d{2}-\d{2})(?:[T\s]\d{2}:\d{2}(?::\d{2})?)?$/);
  if (isoDateMatch) {
    return { isDate: true, dateStr: isoDateMatch[1] };
  }

  // Formatos con barras o guiones "10/11/2026", "10-11-2026", "10/11"
  if (/^\d{1,2}[\/\-\.]\d{1,2}([\/\-\.]\d{2,4})?$/.test(str)) {
    const formatted = formatExcelDate(str, defaultYear, defaultMonth);
    return { isDate: /^\d{4}-\d{2}-\d{2}$/.test(formatted), dateStr: formatted };
  }

  // Día con mes en español explícito (ej: "10-nov", "10 de noviembre", "mar 11-nov", "jueves 12 de nov 2026")
  const explicitMonthMatch = rawStr.match(
    /(?:^(?:lunes|lun|martes|mar|miercoles|mi[eé]rcoles|mi[eé]|jueves|jue|viernes|vie|sabado|s[aá]bado|s[aá]b|domingo|dom)[.,\s-]*)?(\d{1,2})\s*(?:[\/\-\s]+(?:de\s+)?)?(enero|febrero|marzo|abril|mayo|junio|julio|agosto|septiembre|setiembre|octubre|noviembre|diciembre|ene|feb|mar|abr|may|jun|jul|ago|sep|oct|nov|dic)\b(?:\s*(?:de\s*|del\s*|[-/])?\s*(20\d{2}))?/i
  );
  if (explicitMonthMatch && explicitMonthMatch[1] && explicitMonthMatch[2]) {
    const dayNum = parseInt(explicitMonthMatch[1], 10);
    const mNum = resolveSpanishMonthNumber(explicitMonthMatch[2]);
    const yNum = explicitMonthMatch[3] ? parseInt(explicitMonthMatch[3], 10) : defaultYear;
    if (dayNum >= 1 && dayNum <= 31 && mNum) {
      return { isDate: true, dateStr: `${yNum}-${String(mNum).padStart(2, '0')}-${String(dayNum).padStart(2, '0')}` };
    }
  }

  // Mes primero (ej: "DIC 07", "DIC-07", "NOV 10 2026")
  const monthFirstMatch = rawStr.match(
    /(?:^(?:lunes|lun|martes|mar|miercoles|mi[eé]rcoles|mi[eé]|jueves|jue|viernes|vie|sabado|s[aá]bado|s[aá]b|domingo|dom)[.,\s-]*)?(enero|febrero|marzo|abril|mayo|junio|julio|agosto|septiembre|setiembre|octubre|noviembre|diciembre|ene|feb|mar|abr|may|jun|jul|ago|sep|oct|nov|dic)\s*[\/\-\s]+\s*(\d{1,2})\b(?:\s*(?:de\s*|del\s*|[-/,])?\s*(20\d{2}))?/i
  );
  if (monthFirstMatch && monthFirstMatch[1] && monthFirstMatch[2]) {
    const mNum = resolveSpanishMonthNumber(monthFirstMatch[1]);
    const dayNum = parseInt(monthFirstMatch[2], 10);
    const yNum = monthFirstMatch[3] ? parseInt(monthFirstMatch[3], 10) : defaultYear;
    if (dayNum >= 1 && dayNum <= 31 && mNum) {
      return { isDate: true, dateStr: `${yNum}-${String(mNum).padStart(2, '0')}-${String(dayNum).padStart(2, '0')}` };
    }
  }

  // Días de la semana solos (Lunes a Domingo): mapear a la semana en curso
  const weekdayNames: Record<string, number> = {
    lunes: 1, lun: 1,
    martes: 2, mar: 2,
    miercoles: 3, mie: 3,
    jueves: 4, jue: 4,
    viernes: 5, vie: 5,
    sabado: 6, sab: 6,
    domingo: 0, dom: 0
  };
  if (weekdayNames[normVal] !== undefined) {
    const targetDay = weekdayNames[normVal];
    const now = new Date();
    const currentDay = now.getDay();
    const diff = targetDay - currentDay;
    const targetDate = new Date(now);
    targetDate.setDate(now.getDate() + diff);
    return { isDate: true, dateStr: formatExcelDate(targetDate, defaultYear, defaultMonth) };
  }

  return { isDate: false, dateStr: '' };
}

function normalizeSheetTitleForClassifier(sheetName: string): string {
  return normalizeName(String(sheetName || '').replace(/[_\/.\-]+/g, ' '));
}

export function isLeemeSheetName(sheetName: string): boolean {
  const norm = normalizeSheetTitleForClassifier(sheetName);
  return (
    norm === 'leeme' ||
    norm.startsWith('leeme ') ||
    norm.endsWith(' leeme') ||
    norm.includes('leeme')
  );
}

function isExplicitEquivalenceSheetName(sheetName: string): boolean {
  if (isLeemeSheetName(sheetName)) return true;
  const norm = normalizeSheetTitleForClassifier(sheetName);
  return (
    norm.includes('equivalencia') ||
    norm.includes('convencion') ||
    norm.includes('nomenclatura') ||
    norm.includes('leyenda') ||
    norm === 'codigos' ||
    norm === 'horarios' ||
    norm === 'tabla turnos' ||
    norm === 'tabla de turnos' ||
    norm === 'turnos'
  );
}

function normalizeHeaderText(raw: any): string {
  return normalizeName(String(raw ?? '').replace(/[./_\-°º#]+/g, ' '));
}

function isFormulaErrorOrBlankText(rawText: string): boolean {
  const t = String(rawText || '').replace(/\u00A0/g, ' ').trim().toUpperCase();
  if (!t) return true;
  if (/^#(?:N\/A|NA|VALUE!|REF!|NAME\?|DIV\/0!|NUM!|NULL!|¡VALOR!|¡REF!|¡NOMBRE\?|¡N\/A)$/.test(t)) {
    return true;
  }
  return t === 'N/A' || t === 'NA' || t === '0' || t === '-' || t === '--';
}

function isBossPlaceholderText(rawText: string): boolean {
  if (isFormulaErrorOrBlankText(rawText)) return true;
  const clean = String(rawText || '').replace(/\u00A0/g, ' ').trim();
  if (!clean || /^[-–—_.*/]+$/.test(clean)) return true;
  const norm = normalizeName(clean);
  return (
    !norm ||
    norm === 'na' ||
    norm === 'n a' ||
    norm === 'no aplica' ||
    norm === 'sin asignar' ||
    norm === 'por asignar' ||
    norm === 'pendiente' ||
    norm === 'ninguno' ||
    norm === 'ninguna' ||
    norm === 'no tiene' ||
    norm === 'no tiene jefe' ||
    norm === 'no tiene jefe asignado' ||
    norm === 'sin jefe' ||
    norm === 'sin jefe asignado' ||
    norm === 'sin coordinador' ||
    norm === 'sin coordinadora' ||
    norm === 'vacio'
  );
}

function extractCedulaFromExcelCell(rawVal: any, fmtVal: any): string {
  // Priorizar valor crudo cuando es numérico/texto válido para evitar redondeo científico ("1.11E+09") en columnas estrechas
  const rawStr = rawVal !== undefined && rawVal !== null ? String(rawVal).replace(/\u00A0/g, ' ').trim() : '';
  const fmtStr = fmtVal !== undefined && fmtVal !== null ? String(fmtVal).replace(/\u00A0/g, ' ').trim() : '';

  const candidates: string[] = [];
  if (typeof rawVal === 'number' && Number.isFinite(rawVal)) {
    candidates.push(String(Math.trunc(rawVal)));
  } else if (rawStr && !isFormulaErrorOrBlankText(rawStr)) {
    candidates.push(rawStr);
  }
  if (fmtStr && !isFormulaErrorOrBlankText(fmtStr) && fmtStr !== rawStr) {
    candidates.push(fmtStr);
  }

  for (const cand of candidates) {
    // Tolerar celdas tipo "1114454999 - ROMERO MARIA", "1114454999 ROMERO" o "CC 1114454999 (ACTIVO)"
    // antes de que cleanCedula concatene letras del nombre con el número.
    if (!/^\d+(?:[.,]\d+)?[eE][+]?\d+$/.test(cand)) {
      const embeddedDigitsWithTrailingText = cand.match(
        /^(?:c\.?\s*c\.?|t\.?\s*i\.?|c\.?\s*e\.?|p\.?\s*p\.?\s*t\.?|dni|nit|doc(?:umento)?|ced(?:ula)?|id)?\s*[:.\-#/\s]*(\d[\d.,\s]{3,18}\d)(?:\s*[-–/(]\s*|\s+)[a-zA-ZáéíóúñÁÉÍÓÚÑ].*$/i
      );
      if (embeddedDigitsWithTrailingText?.[1]) {
        const cleanedLead = cleanCedula(embeddedDigitsWithTrailingText[1]);
        if (isExplicitValidCedula(cleanedLead)) {
          return cleanedLead;
        }
      }
    }
    const cleaned = cleanCedula(cand);
    if (isExplicitValidCedula(cleaned)) {
      return cleaned;
    }
  }
  return '';
}

function isPersonColumnHeaderText(val: string): boolean {
  if (!val || val.length > 70) return false;
  const hasExplicitWorkerWord =
    val.includes('colaborador') ||
    val.includes('empleado') ||
    val.includes('trabajador') ||
    val.includes('funcionario') ||
    val.includes('asociado') ||
    val === 'persona' ||
    val === 'personas';
  const hasNonPersonSubject =
    val.includes('linea') ||
    val.includes('area') ||
    val.includes('seccion') ||
    val.includes('cargo') ||
    val.includes('puesto') ||
    val.includes('turno') ||
    val.includes('empresa') ||
    val.includes('planta') ||
    val.includes('maquina') ||
    val.includes('capacitac') ||
    val.includes('coordinador') ||
    val.includes('supervisor') ||
    val.includes('jefe') ||
    val.includes('lider') ||
    val.includes('encargado') ||
    val.includes('responsable') ||
    val.includes('producto') ||
    val.includes('proyecto') ||
    val.includes('cliente') ||
    val.includes('referencia') ||
    val.includes('ciudad') ||
    val.includes('sede') ||
    val.includes('archivo') ||
    val.includes('hoja');
  if (hasNonPersonSubject && !hasExplicitWorkerWord) return false;
  if (val.includes('nombre') || hasExplicitWorkerWord) return true;
  if (
    val === 'operario' ||
    val === 'operarios' ||
    val === 'operador' ||
    val === 'operadores' ||
    val === 'operario asignado' ||
    val === 'operador asignado' ||
    val === 'personal' ||
    /^personal\b/.test(val)
  ) {
    return true;
  }
  return /^(?:datos|listado|nombre|registro)\s+(?:del?\s+)?(?:colaborador|empleado|trabajador|operario|operador|personal|funcionario)/.test(
    val
  );
}

function scoreCedulaColumnHeader(val: string): number {
  if (!val || val.length > 55) return 0;
  // Excluir encabezados de otro sujeto o de centro de costo / consecutivo
  if (
    val.includes('centro de costo') ||
    val.includes('centro costo') ||
    val.includes('ceco') ||
    val.includes('cenco') ||
    val.includes('coordinador') ||
    val.includes('supervisor') ||
    val.includes('jefe') ||
    val.includes('lider') ||
    val.includes('ciudad') ||
    val.includes('codigo turno') ||
    val.includes('codigo de turno') ||
    val.includes('cod turno')
  ) {
    return 0;
  }
  if (
    val.includes('cedula') ||
    val.includes('identificacion') ||
    val.includes('documento') ||
    /\bced\b/.test(val) ||
    /\bdoc\b/.test(val) ||
    val === 'dni' ||
    val === 'ppt' ||
    val.includes('pasaporte')
  ) {
    return 100;
  }
  if (
    val === 'c c' ||
    /^(?:n|no|nro|num|numero)\s*(?:de\s*)?(?:cc|c\s*c|ced|doc)\b/.test(val) ||
    /\bc\s*c\s*(?:ti|ce|c\s*e|o|nit|rut)\b/.test(val)
  ) {
    return 80;
  }
  if (
    val.includes('id empleado') ||
    val.includes('id colaborador') ||
    val.includes('id trabajador') ||
    val.includes('id personal') ||
    val.includes('id funcionario') ||
    val.includes('codigo empleado') ||
    val.includes('cod empleado') ||
    val.includes('codigo colaborador') ||
    val.includes('cod colaborador') ||
    val.includes('codigo trabajador') ||
    val.includes('cod trabajador') ||
    val.includes('codigo personal') ||
    val.includes('cod personal') ||
    val.includes('codigo funcionario') ||
    val.includes('cod funcionario') ||
    val === 'ficha' ||
    val === 'carnet' ||
    val === 'nit' ||
    val === 'rut' ||
    val === 'curp' ||
    val === 'dpi' ||
    val === 'dui' ||
    /^(?:n|no|nro|num|numero)\s*(?:de\s*)?id\b/.test(val)
  ) {
    return 60;
  }
  if (val === 'cc' || (/\bc\s*c\b/.test(val) && val.length <= 24)) {
    return 40;
  }
  if (val === 'id' || val === 'cod' || val === 'codigo') {
    return val === 'id' ? 20 : 10;
  }
  return 0;
}

function isCedulaColumnHeaderText(val: string): boolean {
  return scoreCedulaColumnHeader(val) >= 20;
}

function isStrictHeaderKeywordForRowGuard(val: string): boolean {
  if (!val) return false;
  if (scoreCedulaColumnHeader(val) >= 60 || val === 'id' || val === 'cc' || val === 'c c') {
    return true;
  }
  if (
    val.includes('nombre') ||
    val.includes('apellido') ||
    val.includes('colaborador') ||
    val.includes('empleado') ||
    val.includes('trabajador') ||
    val.includes('funcionario') ||
    val.includes('asociado') ||
    val === 'fecha' ||
    val === 'fechas' ||
    val === 'turno' ||
    val === 'turnos'
  ) {
    return !val.includes('coordinador') && !val.includes('supervisor');
  }
  return false;
}

function rowContainsExplicitScheduleHeaderKeyword(row: any[], fmtRow?: any[]): boolean {
  let keywordCount = 0;
  for (let c = 0; c < Math.max(row?.length || 0, fmtRow?.length || 0); c++) {
    const val = normalizeHeaderText(fmtRow?.[c] ?? row?.[c] ?? '');
    if (!val) continue;
    if (isStrictHeaderKeywordForRowGuard(val)) {
      keywordCount++;
      if (scoreCedulaColumnHeader(val) >= 100 || keywordCount >= 2) {
        return true;
      }
    }
  }
  return false;
}

function rowContainsNumericCedula(row: any[], fmtRow?: any[]): boolean {
  if (rowContainsExplicitScheduleHeaderKeyword(row, fmtRow)) {
    return false;
  }
  for (let c = 0; c < Math.max(row?.length || 0, fmtRow?.length || 0); c++) {
    const raw = row?.[c];
    const fmt = fmtRow?.[c];
    const txt = String(fmt ?? raw ?? '').replace(/\u00A0/g, ' ').trim();
    if (!txt) continue;
    // Descartar fechas seriales de Excel, fechas con separadores (/, ., -) o meses en texto
    if (raw instanceof Date) continue;
    if (typeof raw === 'number' && raw >= 30000 && raw < 70000) continue;
    if (/^\d{1,2}[\/\.\-]\d{1,2}(?:[\/\.\-]\d{2,4})?$/.test(txt)) continue;
    if (!/^\d+(?:[.,]\d+)?[eE][+]?\d+$/.test(txt) && !/^\d{1,3}(?:\.\d{3}){1,4}$/.test(txt)) {
      if (isDateLikeHeader(raw).isDate || (fmt && isDateLikeHeader(fmt).isDate)) continue;
    }
    const cleaned = extractCedulaFromExcelCell(raw, fmt);
    if (/^\d{5,14}$/.test(cleaned) || (cleaned.length >= 5 && /\d{5,}/.test(cleaned))) {
      return true;
    }
  }
  return false;
}

function sheetLooksLikeWorkerSchedule(sheet: XLSX.WorkSheet, skipIfBossHeader: boolean = false): boolean {
  const rawGrid: any[][] = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '', raw: true });
  const fmtGrid: any[][] = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '', raw: false });
  expandSheetMerges(sheet, rawGrid, fmtGrid);
  for (let r = 0; r < Math.min(rawGrid.length, 100); r++) {
    const row = rawGrid[r] || [];
    let hasPersonCol = false;
    let hasLeaderSubjectCol = false;
    let hasWorkerAttrCol = false;
    let hasDateOrTurno = false;
    let hasBossCol = false;
    let dateCount = 0;
    for (let c = 0; c < Math.max(row.length, (fmtGrid[r] || []).length); c++) {
      const val = normalizeHeaderText(fmtGrid[r]?.[c] ?? row[c] ?? '');
      if (!val) continue;
      if (
        val.includes('cargo') ||
        val.includes('funcion') ||
        val.includes('actividad') ||
        val.includes('preparacion')
      ) {
        hasWorkerAttrCol = true;
      }
      if (
        val.includes('coordinador') ||
        val.includes('coordinadora') ||
        val.includes('jefe asignado') ||
        val === 'jefe' ||
        val.includes('supervisor')
      ) {
        hasBossCol = true;
      } else if (isPersonColumnHeaderText(val) || isCedulaColumnHeaderText(val) || val.includes('apellido')) {
        hasPersonCol = true;
      } else if (/\blider/.test(val) && !val.includes('asignad')) {
        hasLeaderSubjectCol = true;
      } else if (
        val === 'fecha' ||
        val === 'fechas' ||
        val === 'turno' ||
        val === 'turnos' ||
        val === 'horario' ||
        val === 'horarios' ||
        val === 'hora' ||
        val === 'horas' ||
        val === 'franja' ||
        val === 'programacion' ||
        val === 'cod turno' ||
        val.includes('fecha program') ||
        val.includes('fecha turno') ||
        val.includes('turno asignado') ||
        val.includes('turno programado') ||
        val.includes('horario asignado')
      ) {
        hasDateOrTurno = true;
      } else if (isDateLikeHeader(row[c]).isDate || isDateLikeHeader(fmtGrid[r]?.[c]).isDate) {
        dateCount++;
      }
    }
    if ((hasPersonCol || hasLeaderSubjectCol) && dateCount < 2 && r + 1 < rawGrid.length && !rowContainsNumericCedula(rawGrid[r + 1], fmtGrid[r + 1])) {
      const nextRow = rawGrid[r + 1] || [];
      let nextDateCount = 0;
      for (let c = 0; c < nextRow.length; c++) {
        if (isDateLikeHeader(nextRow[c]).isDate || isDateLikeHeader(fmtGrid[r + 1]?.[c]).isDate) {
          nextDateCount++;
        }
      }
      dateCount = Math.max(dateCount, nextDateCount);
    }
    if (skipIfBossHeader && hasBossCol && dateCount < 2 && !(hasWorkerAttrCol && hasDateOrTurno)) {
      return false;
    }
    if ((hasPersonCol || (hasLeaderSubjectCol && !hasBossCol)) && (hasDateOrTurno || dateCount >= 2)) return true;
  }
  return false;
}

export function isExplicitNotesSheetName(sheetName: string): boolean {
  const norm = normalizeSheetTitleForClassifier(sheetName);
  return (
    norm.includes('nota adicional') ||
    norm.includes('notas adicional') ||
    norm.includes('capacitac') ||
    /\bformacion\b/.test(norm) ||
    /\bentrenamiento\b/.test(norm) ||
    norm.includes('novedad') ||
    /\breunion(?:es)?\b/.test(norm) ||
    /\bnotas\b/.test(norm) ||
    norm === 'nota' ||
    norm === 'observaciones'
  );
}

export function isExplicitCoordinatorsSheetName(sheetName: string): boolean {
  const norm = normalizeSheetTitleForClassifier(sheetName);
  const isProductionOrPrepNamedSheet =
    norm.includes('preparacion') ||
    norm.includes('produccion') ||
    norm.includes('envasado') ||
    norm.includes('empaque') ||
    norm.includes('planta');
  return (
    norm.includes('coordinador') ||
    norm.includes('coordinadora') ||
    norm.includes('coordinacion') ||
    /\bcoordinad\b/.test(norm) ||
    /\bcoord\b/.test(norm) ||
    /\bsupervisor(?:es|as)?\b/.test(norm) ||
    /\bencargad[oa]s?\b/.test(norm) ||
    (/\blider(?:es)?\b/.test(norm) && !isProductionOrPrepNamedSheet) ||
    /\bjefes?\b/.test(norm) ||
    norm === 'directorio' ||
    norm.includes('directorio jefe') ||
    norm.includes('contacto jefe') ||
    norm.includes('jefes de linea') ||
    norm.includes('jefe de linea') ||
    norm.includes('jefe asignado') ||
    norm.includes('jefes asignados') ||
    norm.includes('asignacion jefe') ||
    norm.includes('asignacion de jefe') ||
    norm.includes('asignacion coordinador')
  );
}

function isCoordinatorDirectorySheetName(sheetName: string): boolean {
  const norm = normalizeSheetTitleForClassifier(sheetName);
  const hasDirWord =
    norm.includes('informacion') ||
    /\binfo\b/.test(norm) ||
    norm.includes('directorio') ||
    norm.includes('contacto') ||
    norm.includes('datos');
  const hasWorkerMappingWord =
    norm.includes('asignad') ||
    norm.includes('asignac') ||
    norm.includes('trabajador') ||
    norm.includes('colaborador') ||
    norm.includes('empleado') ||
    norm.includes('operario') ||
    norm.includes('personal') ||
    norm.includes('censo');
  return hasDirWord && !hasWorkerMappingWord;
}

/**
 * Propaga valores de celdas combinadas vertical u horizontalmente dentro de tablas de datos/matrices.
 */
function expandSheetMerges(sheet: XLSX.WorkSheet, rawGrid: any[][], fmtGrid: any[][]) {
  const merges = sheet['!merges'];
  if (!Array.isArray(merges)) return;

  for (const merge of merges) {
    const sr = merge.s.r;
    const er = merge.e.r;
    const sc = merge.s.c;
    const ec = merge.e.c;

    const topRaw = rawGrid[sr]?.[sc] ?? '';
    const topFmt = fmtGrid[sr]?.[sc] ?? '';
    if (topRaw === '' && topFmt === '') continue;

    const normTop = normalizeName(String(topFmt || topRaw));
    const isSheetTitleBanner =
      sc === 0 &&
      ec - sc >= 4 &&
      er === sr &&
      (normTop.includes('programacion') ||
        normTop.includes('cronograma') ||
        normTop.includes('notas adicional') ||
        normTop.includes('capacitacion') ||
        normTop.includes('semana del'));

    const isVerticalMerge = er > sr && er - sr <= 2000 && ec - sc <= 6;
    const isHorizontalDataMerge =
      er >= sr &&
      er - sr <= 40 &&
      ec > sc &&
      ec - sc <= 14 &&
      !isSheetTitleBanner &&
      (sr >= 1 || sc > 0 || ec - sc <= 4);

    if (isVerticalMerge || isHorizontalDataMerge) {
      for (let r = sr; r <= er; r++) {
        if (!rawGrid[r]) rawGrid[r] = [];
        if (!fmtGrid[r]) fmtGrid[r] = [];
        for (let c = sc; c <= ec; c++) {
          if ((rawGrid[r][c] === undefined || rawGrid[r][c] === '') && (fmtGrid[r][c] === undefined || fmtGrid[r][c] === '')) {
            rawGrid[r][c] = topRaw;
            fmtGrid[r][c] = topFmt;
          }
        }
      }
    }
  }
}

function effectiveFechaOrHorario(fecha: string, horario: string): boolean {
  return Boolean(fecha || horario);
}

function isGenericTrainingPlaceholder(text?: string): boolean {
  const norm = normalizeName(text || '');
  return (
    !norm ||
    norm === 'capacitacion o reunion adicional' ||
    norm === 'capacitacion programada' ||
    norm === 'capacitacion' ||
    norm === 'reunion' ||
    norm === 'novedad'
  );
}

function extractTrainingBannerTitle(rawText: string): string {
  const cleaned = rawText
    .replace(/\u00A0/g, ' ')
    .replace(/^(capacitaci[oó]n|tema|taller|inducci[oó]n|reuni[oó]n|charla|actividad|novedad|evento)\s*[:\-]\s*/i, '')
    .trim();
  const norm = normalizeName(cleaned);
  if (
    !norm ||
    norm === 'notas adicionales' ||
    norm === 'capacitaciones' ||
    norm === 'programacion de capacitaciones' ||
    norm === 'programacion capacitaciones'
  ) {
    return '';
  }
  return cleaned;
}

function findEmbeddedCollaboratorInText(
  rawText: string,
  knownCollaborators: string[]
): { persona: string; remainingText: string } | null {
  if (!rawText || knownCollaborators.length === 0) return null;
  const normText = normalizeName(rawText);
  if (!normText || normText.length < 6) return null;

  // 1. Celda completa coincide únicamente con el nombre de un colaborador conocido (sin texto extra de capacitación)
  const rawTokensCount = normText.split(' ').filter(Boolean).length;
  for (const col of knownCollaborators) {
    const colTokensCount = normalizeName(col).split(' ').filter(Boolean).length;
    if (colTokensCount === 0 || rawTokensCount > colTokensCount) continue;
    const res = areNamesMatching(rawText, col);
    if (res.match && res.confidence >= 0.88) {
      return { persona: rawText.trim(), remainingText: '' };
    }
  }

  // 2. Nombre completo contenido dentro de una celda mixta (ej: "JUAN PEREZ - Capacitación BPM")
  let bestCol = '';
  let bestNormCol = '';
  for (const col of knownCollaborators) {
    const normCol = normalizeName(col);
    const tokens = normCol.split(' ').filter((t) => t.length > 1);
    if (tokens.length < 2 || normCol.length < 7) continue;
    if (normText.includes(normCol) && normCol.length > bestNormCol.length) {
      bestCol = col;
      bestNormCol = normCol;
    }
  }

  if (!bestCol) return null;

  const escTokens = bestNormCol.split(' ').map((t) => t.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'));
  // Construir patrón tolerante a tildes/mayúsculas para remover solo el nombre de la cadena original
  const stripPattern = new RegExp(
    escTokens
      .map((tk) =>
        tk
          .replace(/a/g, '[aáàä]')
          .replace(/e/g, '[eéèë]')
          .replace(/i/g, '[iíìï]')
          .replace(/o/g, '[oóòö]')
          .replace(/u/g, '[uúùü]')
          .replace(/n/g, '[nñ]')
      )
      .join('[\\s,]+'),
    'i'
  );
  const remaining = rawText
    .replace(stripPattern, ' ')
    .replace(/^[\s:\-|·,;/()]+|[\s:\-|·,;/()]+$/g, '')
    .replace(/\s+/g, ' ')
    .trim();

  return { persona: bestCol, remainingText: remaining };
}

/**
 * Lee la pestaña "Notas adicionales" / "Capacitaciones" y extrae la programación de capacitaciones.
 */
export function extractTrainingNotesFromWorkbook(
  workbook: XLSX.WorkBook,
  defaultYear: number = new Date().getFullYear(),
  defaultMonth: number = new Date().getMonth() + 1,
  knownCollaborators: string[] = []
): TrainingNote[] {
  const notesSheets = workbook.SheetNames.filter(isExplicitNotesSheetName);
  if (notesSheets.length === 0) return [];

  const extracted: TrainingNote[] = [];

  for (const sheetName of notesSheets) {
    const sheet = workbook.Sheets[sheetName];
    if (!sheet) continue;

    const rawGrid: any[][] = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '', raw: true });
    const fmtGrid: any[][] = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '', raw: false });
    if (!rawGrid || rawGrid.length === 0) continue;

    expandSheetMerges(sheet, rawGrid, fmtGrid);
    const sheetCtx = inferSheetDateContext(sheetName, rawGrid, fmtGrid, defaultYear, defaultMonth);

    const getCell = (r: number, c: number) =>
      String(fmtGrid[r]?.[c] ?? rawGrid[r]?.[c] ?? '').replace(/\u00A0/g, ' ').trim();

    const detectNotesHeaderAtRow = (r: number) => {
      const row = rawGrid[r] || [];
      let tFecha = -1;
      let tTurno = -1;
      let tHorario = -1;
      let tInicio = -1;
      let tFin = -1;
      let tCap = -1;
      let tNovedad = -1;
      let tObs = -1;
      let tCedula = -1;
      let tNombre = -1;
      let tApellidos = -1;
      let tLinea = -1;
      const tDateCols: { colIndex: number; dateStr: string }[] = [];

      for (let c = 0; c < row.length; c++) {
        const rawCell = row[c];
        const fmtCell = getCell(r, c);
        const val = normalizeName(fmtCell || String(rawCell ?? ''));
        if (!val) continue;

        if (tFecha === -1 && (val === 'fecha' || val.includes('fecha') || val === 'dia' || val === 'dias') && !val.includes('nacimiento')) {
          tFecha = c;
        } else if (tCedula === -1 && (val.includes('cedula') || val.includes('documento') || val.includes('identificacion') || val === 'cc' || val === 'c c' || val === 'id' || val === 'dni' || val === 'nit')) {
          tCedula = c;
        } else if (tInicio === -1 && (val.includes('hora inicio') || val.includes('hora de inicio') || val === 'h inicio' || val === 'hora ini' || val === 'inicio' || val === 'desde')) {
          tInicio = c;
        } else if (tFin === -1 && (val.includes('hora fin') || val.includes('hora final') || val === 'h fin' || val === 'hora term' || val === 'fin' || val === 'hasta')) {
          tFin = c;
        } else if (tHorario === -1 && (val.includes('horario') || val.includes('hora') || val.includes('franja') || val.includes('rango') || val.includes('duracion'))) {
          tHorario = c;
        } else if (tTurno === -1 && (val === 'turno' || val.includes('turno') || val === 'codigo' || val === 'cod' || (val.includes('jornada') && !val.includes('capacit')))) {
          tTurno = c;
        } else if (tLinea === -1 && (val.includes('linea') || val.includes('area') || val.includes('seccion') || val.includes('proceso') || val.includes('planta') || val.includes('sector') || val.includes('cargo'))) {
          tLinea = c;
        } else if (
          tCap === -1 &&
          (val.includes('capacitac') ||
            val.includes('tema') ||
            val.includes('formacion') ||
            val.includes('curso') ||
            val.includes('taller') ||
            val.includes('induccion') ||
            val.includes('charla') ||
            val.includes('entrenamiento') ||
            val.includes('reunion') ||
            val.includes('actividad') ||
            val.includes('evento') ||
            val.includes('motivo') ||
            val.includes('asunto') ||
            val === 'programa')
        ) {
          tCap = c;
        } else if (tNovedad === -1 && val.includes('novedad')) {
          tNovedad = c;
        } else if (tApellidos === -1 && (val.includes('apellido') || val.includes('primer apellido')) && !val.includes('nombre')) {
          tApellidos = c;
        } else if (
          tNombre === -1 &&
          (val.includes('nombre') ||
            val.includes('colaborador') ||
            val.includes('participante') ||
            val.includes('asistente') ||
            val.includes('citado') ||
            val.includes('dirigido') ||
            val.includes('personal') ||
            val.includes('persona') ||
            val.includes('empleado') ||
            val.includes('operario') ||
            val.includes('trabajador') ||
            val.includes('integrante') ||
            val.includes('convocado') ||
            val.includes('programado')) &&
          !val.includes('capacit') &&
          !val.includes('curso') &&
          !val.includes('taller') &&
          !val.includes('tema') &&
          !val.includes('formacion') &&
          !val.includes('reunion') &&
          !val.includes('charla') &&
          !val.includes('actividad') &&
          !val.includes('evento') &&
          !val.includes('novedad') &&
          !val.includes('induccion') &&
          !val.includes('entrenamiento') &&
          !val.includes('motivo') &&
          !val.includes('asunto') &&
          !val.includes('programa') &&
          !val.includes('observacion') &&
          !val.includes('detalle')
        ) {
          tNombre = c;
        } else if (tObs === -1 && (val.includes('nota') || val.includes('observacion') || val.includes('descripcion') || val.includes('detalle') || val.includes('comentario'))) {
          tObs = c;
        } else {
          const d1 = isDateLikeHeader(rawCell, sheetCtx.year, sheetCtx.month);
          if (d1.isDate) {
            tDateCols.push({ colIndex: c, dateStr: d1.dateStr });
          } else if (fmtCell) {
            const d2 = isDateLikeHeader(fmtCell, sheetCtx.year, sheetCtx.month);
            if (d2.isDate) {
              tDateCols.push({ colIndex: c, dateStr: d2.dateStr });
            }
          }
        }
      }

      if (tCap === -1 && tNovedad !== -1) {
        tCap = tNovedad;
        tNovedad = -1;
      } else if (tCap === -1 && tObs !== -1) {
        tCap = tObs;
        tObs = -1;
      }

      const hasValidCols =
        (tFecha !== -1 && (tCap !== -1 || tObs !== -1 || tHorario !== -1 || tInicio !== -1 || tNombre !== -1 || tApellidos !== -1 || tTurno !== -1)) ||
        (tCap !== -1 && (tNombre !== -1 || tApellidos !== -1 || tCedula !== -1 || tTurno !== -1 || tLinea !== -1 || tHorario !== -1)) ||
        (tDateCols.length >= 2 && (tNombre !== -1 || tApellidos !== -1 || tCedula !== -1 || tLinea !== -1 || tTurno !== -1 || tCap !== -1 || tHorario !== -1));

      if (!hasValidCols) return null;
      return {
        headerRow: r,
        fechaCol: tFecha,
        turnoCol: tTurno,
        horarioCol: tHorario,
        inicioCol: tInicio,
        finCol: tFin,
        capCol: tCap,
        novedadCol: tNovedad,
        obsCol: tObs,
        cedulaCol: tCedula,
        nombreCol: tNombre,
        apellidosCol: tApellidos,
        lineaCol: tLinea,
        dateColumns: tDateCols
      };
    };

    let headerRow = -1;
    let fechaCol = -1;
    let turnoCol = -1;
    let horarioCol = -1;
    let inicioCol = -1;
    let finCol = -1;
    let capCol = -1;
    let novedadCol = -1;
    let obsCol = -1;
    let cedulaCol = -1;
    let nombreCol = -1;
    let apellidosCol = -1;
    let lineaCol = -1;
    let dateColumns: { colIndex: number; dateStr: string }[] = [];

    for (let r = 0; r < rawGrid.length; r++) {
      const detected = detectNotesHeaderAtRow(r);
      if (detected) {
        headerRow = detected.headerRow;
        fechaCol = detected.fechaCol;
        turnoCol = detected.turnoCol;
        horarioCol = detected.horarioCol;
        inicioCol = detected.inicioCol;
        finCol = detected.finCol;
        capCol = detected.capCol;
        novedadCol = detected.novedadCol;
        obsCol = detected.obsCol;
        cedulaCol = detected.cedulaCol;
        nombreCol = detected.nombreCol;
        apellidosCol = detected.apellidosCol;
        lineaCol = detected.lineaCol;
        dateColumns = detected.dateColumns;
        break;
      }
    }

    // Extraer posible contexto en filas de título arriba del encabezado (p. ej. "CAPACITACIÓN: BPM | FECHA: 10/11/2026 | HORA: 9:00 a 11:00")
    let bannerFecha = '';
    let bannerHorario = '';
    let bannerCap = '';
    let bannerTurno = '';
    if (headerRow > 0) {
      for (let br = 0; br < headerRow; br++) {
        const brow = rawGrid[br] || [];
        for (let bc = 0; bc < brow.length; bc++) {
          const bTxt = getCell(br, bc);
          if (!bTxt) continue;
          const bNorm = normalizeName(bTxt);
          if (!bannerFecha) {
            const bDates = extractAllDatesFromCell(rawGrid[br]?.[bc], bTxt, sheetCtx.year, sheetCtx.month);
            if (bDates.length > 0) bannerFecha = bDates[0];
          }
          if (!bannerHorario && (/\d{1,2}[:.]\d{2}/.test(bTxt) || /\d{1,2}\s*(?:a\.?m\.?|p\.?m\.?)/i.test(bTxt))) {
            bannerHorario = formatExcelTimeValue(rawGrid[br]?.[bc], bTxt);
          }
          if (
            !bannerCap &&
            (bNorm.includes('capacit') ||
              bNorm.includes('tema') ||
              bNorm.includes('taller') ||
              bNorm.includes('induccion') ||
              bNorm.includes('reunion') ||
              bNorm.includes('charla') ||
              bNorm.includes('actividad') ||
              bNorm.includes('evento') ||
              bNorm.includes('curso') ||
              bNorm.includes('formacion') ||
              bNorm.includes('entrenamiento'))
          ) {
            const extractedTitle = extractTrainingBannerTitle(bTxt);
            if (extractedTitle) bannerCap = extractedTitle;
          }
          if (!bannerTurno) {
            const tm = bTxt.match(/\b(T\d+|TURNO\s*[A-Z0-9]+)\b/i);
            if (tm) bannerTurno = tm[1].toUpperCase();
          }
        }
      }
    }

    const sheetNotesStart = extracted.length;

    if (headerRow !== -1) {
      let lastFecha = bannerFecha;
      let lastTurno = bannerTurno;
      let lastHorario = bannerHorario;
      let lastCap = bannerCap;
      let lastLinea = '';

      for (let r = headerRow + 1; r < rawGrid.length; r++) {
        // Soportar múltiples tablas apiladas dentro de la misma pestaña "Notas adicionales"
        const repeatedHeader = detectNotesHeaderAtRow(r);
        if (repeatedHeader) {
          fechaCol = repeatedHeader.fechaCol;
          turnoCol = repeatedHeader.turnoCol;
          horarioCol = repeatedHeader.horarioCol;
          inicioCol = repeatedHeader.inicioCol;
          finCol = repeatedHeader.finCol;
          capCol = repeatedHeader.capCol;
          novedadCol = repeatedHeader.novedadCol;
          obsCol = repeatedHeader.obsCol;
          cedulaCol = repeatedHeader.cedulaCol;
          nombreCol = repeatedHeader.nombreCol;
          apellidosCol = repeatedHeader.apellidosCol;
          lineaCol = repeatedHeader.lineaCol;
          dateColumns = repeatedHeader.dateColumns;
          lastFecha = bannerFecha;
          lastTurno = bannerTurno;
          lastHorario = bannerHorario;
          lastCap = bannerCap;
          lastLinea = '';
          continue;
        }

        const row = rawGrid[r] || [];
        const nonEmptyDistinct = Array.from(
          new Set(row.map((_, idx) => getCell(r, idx)).filter(Boolean))
        );
        if (nonEmptyDistinct.length === 0) {
          lastFecha = bannerFecha;
          lastTurno = bannerTurno;
          lastHorario = bannerHorario;
          lastCap = bannerCap;
          lastLinea = '';
          continue;
        }

        if (dateColumns.length >= 2) {
          // MODO MATRIZ EN NOTAS ADICIONALES (Personas/Áreas o Capacitaciones en filas x Fechas en columnas)
          const cedula = cedulaCol !== -1 ? getCell(r, cedulaCol) : '';
          let nombrePersona = nombreCol !== -1 ? getCell(r, nombreCol) : '';
          if (apellidosCol !== -1) {
            const ap = getCell(r, apellidosCol);
            if (ap) nombrePersona = `${nombrePersona} ${ap}`.trim();
          }
          const linea = lineaCol !== -1 ? getCell(r, lineaCol) : '';
          const rowTurno = turnoCol !== -1 ? getCell(r, turnoCol).toUpperCase() : bannerTurno;
          let rowHorario = horarioCol !== -1 ? formatExcelTimeValue(rawGrid[r]?.[horarioCol], fmtGrid[r]?.[horarioCol]) : '';
          if (!rowHorario && (inicioCol !== -1 || finCol !== -1)) {
            const hIni = inicioCol !== -1 ? formatExcelTimeValue(rawGrid[r]?.[inicioCol], fmtGrid[r]?.[inicioCol], true) : '';
            const hFin = finCol !== -1 ? formatExcelTimeValue(rawGrid[r]?.[finCol], fmtGrid[r]?.[finCol], true) : '';
            if (hIni && hFin) rowHorario = `${hIni} a ${hFin}`;
            else rowHorario = hIni || hFin;
          }
          if (!rowHorario) rowHorario = bannerHorario;

          if (normalizeName(nombrePersona).includes('total') || normalizeName(linea).includes('total')) continue;
          const rowCap = capCol !== -1 ? getCell(r, capCol) : bannerCap;

          for (const dc of dateColumns) {
            const cellVal = getCell(r, dc.colIndex);
            if (!cellVal) continue;
            const timeMatch = cellVal.match(/(\d{1,2}[:.]\d{2}\s*(?:a\.?m\.?|p\.?m\.?)?\s*(?:a|al|-|–)\s*\d{1,2}[:.]\d{2}\s*(?:a\.?m\.?|p\.?m\.?)?)/i) ||
              cellVal.match(/(\d{1,2}\s*(?:a\.?m\.?|p\.?m\.?)\s*(?:a|al|-|–)\s*\d{1,2}\s*(?:a\.?m\.?|p\.?m\.?))/i);
            const capTimeMatch = !rowHorario && rowCap
              ? (rowCap.match(/(\d{1,2}[:.]\d{2}\s*(?:a\.?m\.?|p\.?m\.?)?\s*(?:a|al|-|–)\s*\d{1,2}[:.]\d{2}\s*(?:a\.?m\.?|p\.?m\.?)?)/i) ||
                 rowCap.match(/(\d{1,2}\s*(?:a\.?m\.?|p\.?m\.?)\s*(?:a|al|-|–)\s*\d{1,2}\s*(?:a\.?m\.?|p\.?m\.?))/i))
              : null;
            const horarioCell = timeMatch?.[1]?.trim() || rowHorario || capTimeMatch?.[1]?.trim() || undefined;

            // Si no hay columna de persona pero las filas representan la capacitación y las celdas contienen nombres
            if (!nombrePersona && !cedula && rowCap && !isMatrixCheckMarker(cellVal)) {
              const cleanedCell = timeMatch ? cellVal.replace(timeMatch[0], '').replace(/^[\s:\-|·]+|[\s:\-|·]+$/g, '').trim() : cellVal;
              if (cleanedCell) {
                extracted.push({
                  fecha: dc.dateStr,
                  codigoTurno: rowTurno || undefined,
                  horario: horarioCell,
                  capacitacion: rowCap,
                  nombrePersona: cleanedCell,
                  linea: linea || undefined
                });
                continue;
              }
            }

            const capText = isMatrixCheckMarker(cellVal) && rowCap ? rowCap : cellVal;
            extracted.push({
              fecha: dc.dateStr,
              codigoTurno: rowTurno || undefined,
              horario: horarioCell,
              capacitacion: capText,
              nombrePersona: nombrePersona || undefined,
              cedula: cedula || undefined,
              linea: linea || undefined
            });
          }
          continue;
        }

        // Detectar fila separadora/título combinada a mitad de tabla (ej: "CAPACITACIÓN: BPM Y MANIPULACIÓN")
        const normBanner = normalizeName(nonEmptyDistinct[0]);
        const isMergedSectionBanner =
          nonEmptyDistinct.length === 1 &&
          ((nombreCol !== -1 && capCol !== -1 && getCell(r, nombreCol) === getCell(r, capCol)) ||
            normBanner.includes('capacit') ||
            normBanner.includes('reunion') ||
            normBanner.includes('taller') ||
            normBanner.includes('charla') ||
            normBanner.includes('tema') ||
            normBanner.includes('induccion') ||
            normBanner.includes('actividad'));
        if (isMergedSectionBanner) {
          const sectionTitle = extractTrainingBannerTitle(nonEmptyDistinct[0]);
          if (sectionTitle) lastCap = sectionTitle;
          const bannerDates = extractAllDatesFromCell(nonEmptyDistinct[0], nonEmptyDistinct[0], sheetCtx.year, sheetCtx.month);
          if (bannerDates.length > 0) lastFecha = bannerDates[0];
          const bTimeM =
            nonEmptyDistinct[0].match(/(\d{1,2}[:.]\d{2}\s*(?:a\.?m\.?|p\.?m\.?)?\s*(?:a|al|-|–)\s*\d{1,2}[:.]\d{2}\s*(?:a\.?m\.?|p\.?m\.?)?)/i) ||
            nonEmptyDistinct[0].match(/(\d{1,2}\s*(?:a\.?m\.?|p\.?m\.?)\s*(?:a|al|-|–)\s*\d{1,2}\s*(?:a\.?m\.?|p\.?m\.?))/i);
          if (bTimeM?.[1]) lastHorario = bTimeM[1].trim();
          continue;
        }

        const rawFechaVal = fechaCol !== -1 ? (rawGrid[r]?.[fechaCol] ?? fmtGrid[r]?.[fechaCol] ?? '') : '';
        const fechasRow = fechaCol !== -1
          ? extractAllDatesFromCell(rawFechaVal, fmtGrid[r]?.[fechaCol], sheetCtx.year, sheetCtx.month)
          : [];

        const rawTurno = turnoCol !== -1 ? getCell(r, turnoCol).toUpperCase() : '';
        let horario = horarioCol !== -1 ? formatExcelTimeValue(rawGrid[r]?.[horarioCol], fmtGrid[r]?.[horarioCol]) : '';
        if (!horario && (inicioCol !== -1 || finCol !== -1)) {
          const hIni = inicioCol !== -1 ? formatExcelTimeValue(rawGrid[r]?.[inicioCol], fmtGrid[r]?.[inicioCol], true) : '';
          const hFin = finCol !== -1 ? formatExcelTimeValue(rawGrid[r]?.[finCol], fmtGrid[r]?.[finCol], true) : '';
          if (hIni && hFin) horario = `${hIni} a ${hFin}`;
          else horario = hIni || hFin;
        }

        let capacitacion = capCol !== -1 ? getCell(r, capCol) : '';
        const extraNovedad = novedadCol !== -1 && novedadCol !== capCol ? getCell(r, novedadCol) : '';
        const extraObs = obsCol !== -1 && obsCol !== capCol ? getCell(r, obsCol) : '';

        for (const extraVal of [extraNovedad, extraObs]) {
          if (!extraVal || extraVal === capacitacion || isMatrixCheckMarker(extraVal)) continue;
          if (!capacitacion || isMatrixCheckMarker(capacitacion) || isGenericTrainingPlaceholder(capacitacion)) {
            capacitacion = extraVal;
          } else if (!normalizeName(capacitacion).includes(normalizeName(extraVal))) {
            capacitacion = `${capacitacion} (${extraVal})`;
          }
        }

        // Si el horario viene embebido dentro del texto de capacitación y no hubo columna horario
        if (!horario && capacitacion) {
          const timeRangeMatch = capacitacion.match(/(\d{1,2}[:.]\d{2}\s*(?:a\.?m\.?|p\.?m\.?)?\s*(?:a|al|-|–)\s*\d{1,2}[:.]\d{2}\s*(?:a\.?m\.?|p\.?m\.?)?)/i) ||
            capacitacion.match(/(\d{1,2}\s*(?:a\.?m\.?|p\.?m\.?)\s*(?:a|al|-|–)\s*\d{1,2}\s*(?:a\.?m\.?|p\.?m\.?))/i);
          if (timeRangeMatch?.[1]) {
            horario = timeRangeMatch[1].trim();
          }
        }

        const cedula = cedulaCol !== -1 ? getCell(r, cedulaCol) : '';
        let nombrePersona = nombreCol !== -1 ? getCell(r, nombreCol) : '';
        if (apellidosCol !== -1) {
          const ap = getCell(r, apellidosCol);
          if (ap) nombrePersona = `${nombrePersona} ${ap}`.trim();
        }
        const linea = lineaCol !== -1 ? getCell(r, lineaCol) : '';

        // Si la fila no tuvo nombreCol pero el texto de capacitación incluye un colaborador conocido
        if (!nombrePersona && capacitacion && knownCollaborators.length > 0) {
          const embedded = findEmbeddedCollaboratorInText(capacitacion, knownCollaborators);
          if (embedded) {
            nombrePersona = embedded.persona;
            if (embedded.remainingText) capacitacion = embedded.remainingText;
          }
        }

        if (normalizeName(nombrePersona).includes('total') || normalizeName(capacitacion).includes('total')) continue;

        const effectiveFechas =
          fechasRow.length > 0
            ? fechasRow
            : (nombrePersona || cedula || rawTurno || capacitacion) && lastFecha
            ? [lastFecha]
            : [''];
        const primaryFecha = effectiveFechas[0] || '';

        const effectiveTurno = rawTurno || ((nombrePersona || cedula || primaryFecha) ? lastTurno : '');
        const effectiveHorario = horario || ((nombrePersona || cedula || primaryFecha) ? lastHorario : '');
        const effectiveCap =
          (capacitacion && !isMatrixCheckMarker(capacitacion) ? capacitacion : '') ||
          ((nombrePersona || cedula || primaryFecha) ? lastCap : '');
        const effectiveLinea = linea || ((nombrePersona || cedula) ? lastLinea : '');

        if (primaryFecha) lastFecha = primaryFecha;
        if (effectiveTurno) lastTurno = effectiveTurno;
        if (effectiveHorario) lastHorario = effectiveHorario;
        if (effectiveCap && !isGenericTrainingPlaceholder(effectiveCap)) lastCap = effectiveCap;
        if (effectiveLinea) lastLinea = effectiveLinea;

        const hasTargetScope = Boolean(primaryFecha || effectiveTurno || nombrePersona || cedula || effectiveLinea);
        if (hasTargetScope && (effectiveCap || effectiveHorario || (nombrePersona && effectiveFechaOrHorario(primaryFecha, effectiveHorario)))) {
          for (const fItem of effectiveFechas) {
            extracted.push({
              fecha: fItem || undefined,
              codigoTurno: effectiveTurno || undefined,
              horario: effectiveHorario || undefined,
              capacitacion: effectiveCap || 'Capacitación o reunión adicional',
              nombrePersona: nombrePersona || undefined,
              cedula: cedula || undefined,
              linea: effectiveLinea || undefined
            });
          }
        }
      }
    }

    // PASADA 2 (Respaldo si la hoja "Notas adicionales" tiene notas sin encabezados formales o en texto libre)
    if (extracted.length === sheetNotesStart) {
      let lastPass2Fecha = '';
      let lastPass2Turno = '';
      let lastPass2Horario = '';
      let lastPass2Cap = '';

      for (let r = 0; r < rawGrid.length; r++) {
        const row = rawGrid[r] || [];
        const hasAny = row.some((cell, idx) => String(fmtGrid[r]?.[idx] ?? cell ?? '').trim() !== '');
        if (!hasAny) {
          lastPass2Fecha = '';
          lastPass2Turno = '';
          lastPass2Horario = '';
          lastPass2Cap = '';
          continue;
        }

        let foundFechas: string[] = [];
        let foundTurno = '';
        let foundHorario = '';
        let foundCedula = '';
        let foundPersona = '';
        const textCandidates: string[] = [];

        for (let c = 0; c < row.length; c++) {
          const rawVal = rawGrid[r]?.[c];
          const fmtVal = getCell(r, c);
          if (!fmtVal && !rawVal) continue;

          let remainingText = fmtVal;

          if (foundFechas.length === 0) {
            const cellDates = extractAllDatesFromCell(rawVal, fmtVal, sheetCtx.year, sheetCtx.month);
            if (cellDates.length > 0) {
              foundFechas = cellDates;
              remainingText = remainingText
                .replace(/\b\d{4}-\d{2}-\d{2}\b/g, '')
                .replace(/\b\d{1,2}(?:\s*(?:,|y|e)\s*\d{1,2})*\s*[\/\-\.]\s*\d{1,2}(?:[\/\-\.]\d{2,4})?\b/g, '')
                .replace(/\b\d{1,2}(?:\s*(?:,|y|e)\s*\d{1,2})*\s*(?:[\/\-\s]+(?:de\s+)?)?(?:enero|febrero|marzo|abril|mayo|junio|julio|agosto|septiembre|setiembre|octubre|noviembre|diciembre|ene|feb|mar|abr|may|jun|jul|ago|sep|oct|nov|dic)\b(?:\s*(?:de\s*|del\s*)?20\d{2})?/gi, '')
                .replace(/^[\s:\-|·]+/, '')
                .trim();
              if (!remainingText || typeof rawVal === 'number' || rawVal instanceof Date) continue;
            }
          }

          if (!foundHorario && (/\d{1,2}[:.]\d{2}/.test(remainingText) || /\d{1,2}\s*(a\.?m\.?|p\.?m\.?)/i.test(remainingText))) {
            const timeM = remainingText.match(/(\d{1,2}[:.]\d{2}\s*(?:a\.?m\.?|p\.?m\.?)?\s*(?:a|al|-|–)\s*\d{1,2}[:.]\d{2}\s*(?:a\.?m\.?|p\.?m\.?)?)/i) ||
              remainingText.match(/(\d{1,2}\s*(?:a\.?m\.?|p\.?m\.?)\s*(?:a|al|-|–)\s*\d{1,2}\s*(?:a\.?m\.?|p\.?m\.?))/i);
            if (timeM?.[1]) {
              foundHorario = timeM[1].trim();
              const stripped = remainingText.replace(timeM[0], '').replace(/^[\s:\-|·]+|[\s:\-|·]+$/g, '').trim();
              if (!stripped) continue;
              remainingText = stripped;
            } else if (remainingText.length <= 24) {
              foundHorario = formatExcelTimeValue(rawVal, remainingText);
              continue;
            }
          }

          if (!foundCedula && /^\d{5,14}$/.test(cleanCedula(remainingText)) && remainingText.replace(/[\d.\s-]/g, '').length === 0) {
            foundCedula = cleanCedula(remainingText);
            continue;
          }

          if (!foundTurno && (isShiftTokenLike(remainingText) || (remainingText.length <= 6 && /^(T\d+|M|T|N|TURNO\s*[A-Z0-9-]+)$/i.test(remainingText)))) {
            const normTok = normalizeName(remainingText);
            if (normTok !== 'si' && normTok !== 'no' && normTok !== 'ok') {
              foundTurno = remainingText.toUpperCase();
              continue;
            }
          }

          if (!foundPersona && knownCollaborators.length > 0) {
            const matchedCol = findEmbeddedCollaboratorInText(remainingText, knownCollaborators);
            if (matchedCol) {
              foundPersona = matchedCol.persona;
              if (!matchedCol.remainingText) continue;
              remainingText = matchedCol.remainingText;
            }
          }

          if (remainingText) {
            textCandidates.push(remainingText);
          }
        }

        const uniqueTexts = Array.from(new Set(textCandidates));
        const joinedText = uniqueTexts.join(' · ').trim();
        const normJoined = normalizeName(joinedText);
        const isHeaderNoise =
          normJoined === 'notas adicionales' ||
          normJoined === 'capacitaciones' ||
          normJoined === 'programacion de capacitaciones' ||
          normJoined.startsWith('fecha turno');
        if (isHeaderNoise) continue;

        const effectiveFechas =
          foundFechas.length > 0
            ? foundFechas
            : (foundPersona || foundCedula || foundTurno || uniqueTexts.length > 0) && lastPass2Fecha
            ? [lastPass2Fecha]
            : [''];
        if (foundFechas.length > 0) lastPass2Fecha = foundFechas[0];

        const effectiveTurno = foundTurno || (foundPersona || foundCedula ? lastPass2Turno : '');
        const effectiveHorario = foundHorario || (foundPersona || foundCedula ? lastPass2Horario : '');
        const effectiveCap = joinedText || (foundPersona || foundCedula || effectiveFechas[0] ? lastPass2Cap : '');

        if (effectiveTurno) lastPass2Turno = effectiveTurno;
        if (effectiveHorario) lastPass2Horario = effectiveHorario;
        if (joinedText && !isGenericTrainingPlaceholder(joinedText)) lastPass2Cap = joinedText;

        if ((effectiveFechas[0] || effectiveTurno || foundCedula || foundPersona) && (effectiveCap.length >= 3 || effectiveHorario)) {
          for (const fItem of effectiveFechas) {
            extracted.push({
              fecha: fItem || undefined,
              codigoTurno: effectiveTurno || undefined,
              horario: effectiveHorario || undefined,
              capacitacion: effectiveCap || 'Capacitación programada',
              nombrePersona: foundPersona || undefined,
              cedula: foundCedula || undefined
            });
          }
        }
      }
    }
  }

  return extracted;
}

/**
 * Extrae las equivalencias de una hoja individual soportando:
 * - Tablas con encabezado (Código / Descripción / Horario o Hora Inicio + Hora Fin)
 * - Títulos combinados arriba (ej: "TABLA DE EQUIVALENCIAS" en fila 1 y encabezados en fila 2)
 * - Tablas laterales a la derecha de la programación
 * - Hojas explícitas de Tabla de Equivalencias sin fila de encabezado formal
 */
function extractEquivalencesFromSheet(
  sheet: XLSX.WorkSheet,
  isExplicitSheet: boolean
): ShiftEquivalence[] {
  const rawGrid: any[][] = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '', raw: true });
  const fmtGrid: any[][] = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '', raw: false });
  if (!rawGrid || rawGrid.length === 0) return [];

  expandSheetMerges(sheet, rawGrid, fmtGrid);

  const extracted: ShiftEquivalence[] = [];
  const seenCodes = new Set<string>();

  const getRawText = (r: number, c: number) =>
    String(fmtGrid[r]?.[c] ?? rawGrid[r]?.[c] ?? '').replace(/\u00A0/g, ' ').replace(/\s+/g, ' ').trim();

  const getTimeCell = (r: number, c: number) =>
    formatExcelTimeValue(rawGrid[r]?.[c], fmtGrid[r]?.[c], true);

  const getCell = (r: number, c: number) => {
    const rawVal = rawGrid[r]?.[c];
    const fmtVal = fmtGrid[r]?.[c];
    if (typeof rawVal === 'number' && rawVal > 0 && rawVal < 1) {
      return formatExcelTimeValue(rawVal, fmtVal, true);
    }
    return String(fmtVal ?? rawVal ?? '').replace(/\u00A0/g, ' ').replace(/\s+/g, ' ').trim();
  };

  const looksLikeTimeOrRange = (txt: string) => {
    if (!txt) return false;
    return (
      /\d{1,2}[:h.]\d{2}/.test(txt) ||
      /\d{1,2}\s*(a\.?m\.?|p\.?m\.?)/i.test(txt) ||
      /\d{1,2}\s*(?:a|al|-|–)\s*\d{1,2}/i.test(txt)
    );
  };

  const isCodeHeaderToken = (val: string) =>
    val === 'codigo' ||
    val === 'cod' ||
    val === 'codigo turno' ||
    val === 'codigo de turno' ||
    val === 'cod de turno' ||
    val === 'codigo de horario' ||
    val === 'cod turno' ||
    val === 'turno / codigo' ||
    val === 'turno codigo' ||
    val === 'codigo / turno' ||
    val === 'codigo turno' ||
    val === 'turno' ||
    val === 'turnos' ||
    val === 'sigla' ||
    val === 'siglas' ||
    val === 'convencion' ||
    val === 'convenciones' ||
    val === 'clave' ||
    val === 'nomenclatura' ||
    val === 'simbolo' ||
    val === 'abreviatura' ||
    val === 'abreviacion' ||
    val === 'equivalencia' ||
    val === 'equivalencias' ||
    val === 'id turno' ||
    val === 'referencia' ||
    val === 'ref' ||
    val === 'letra' ||
    val === 'tipo turno';

  const headerWordsToSkip = new Set([
    'codigo', 'cod', 'turno', 'turnos', 'convencion', 'convenciones', 'sigla', 'clave',
    'nomenclatura', 'simbolo', 'horario', 'horarios', 'descripcion', 'hora', 'hora inicio',
    'hora fin', 'hora inicial', 'hora final', 'hora entrada', 'hora salida', 'inicio', 'fin',
    'entrada', 'salida', 'jornada', 'tabla', 'equivalencia', 'equivalencias', 'nota', 'notas'
  ]);

  const looksLikeInstructionOrProse = (codeCell: string, descCell: string, horarioCell: string): boolean => {
    const rawC = codeCell.trim();
    if (!rawC) return true;
    if (/^(?:\d+[.)•\-]|[*•\-]|nota\b|importante\b|atencion\b|recuerda\b|instruccion|observacion\b|regla\b|ejemplo\b)/i.test(rawC)) {
      return true;
    }
    if (/:$/.test(rawC)) return true;
    if (!horarioCell && descCell.length > 35 && inferEquivalenceCategory(rawC, descCell, '') === 'operativo') {
      return true;
    }
    return false;
  };

  // PASADA 1: Detectar bloques con fila de encabezado explícita (incluyendo tablas laterales o debajo de la fila 60)
  for (let r = 0; r < rawGrid.length; r++) {
    const row = rawGrid[r] || [];
    for (let c = 0; c < row.length; c++) {
      const val = normalizeName(getRawText(r, c));
      if (!val || !isCodeHeaderToken(val)) continue;

      // En hojas que NO son explícitas de equivalencias, evitar confundir la columna TURNO de una tabla de programación de trabajadores
      if (!isExplicitSheet) {
        let hasWorkerLeftCols = false;
        for (let lc = 0; lc < c; lc++) {
          const lVal = normalizeName(getRawText(r, lc));
          if (
            lVal.includes('nombre') ||
            lVal.includes('colaborador') ||
            lVal.includes('cedula') ||
            lVal.includes('documento') ||
            lVal.includes('empleado') ||
            lVal === 'fecha'
          ) {
            hasWorkerLeftCols = true;
            break;
          }
        }
        if (hasWorkerLeftCols) continue;
      }

      // Buscar columnas relacionadas en la misma fila a la derecha (deteniéndose si empieza otro bloque paralelo)
      let descCol = -1;
      let horarioCol = -1;
      let inicioCol = -1;
      let finCol = -1;
      let obsCol = -1;

      const scanLimit = Math.min(row.length, c + 12);
      for (let hc = c + 1; hc < scanLimit; hc++) {
        const hVal = normalizeName(getRawText(r, hc));
        if (!hVal) continue;
        // Si encontramos otra columna de código distinta después de ya haber visto al menos una columna de datos, empieza otra tabla lateral
        if (
          isCodeHeaderToken(hVal) &&
          (horarioCol !== -1 || inicioCol !== -1 || finCol !== -1 || descCol !== -1) &&
          hVal !== 'turno'
        ) {
          break;
        }
        if (hc > c + 2 && hVal === 'turno' && (horarioCol !== -1 || inicioCol !== -1 || descCol !== -1)) {
          break;
        }

        if (inicioCol === -1 && (hVal.includes('inicio') || hVal.includes('inicial') || hVal.includes('entrada') || hVal.includes('ingreso') || hVal === 'desde' || hVal === 'hora i' || hVal === 'de')) {
          inicioCol = hc;
        } else if (finCol === -1 && (hVal.includes('fin') || hVal.includes('final') || hVal.includes('salida') || hVal === 'hasta' || hVal === 'hora f' || hVal.includes('termino') || hVal === 'a')) {
          finCol = hc;
        } else if (horarioCol === -1 && (hVal.includes('horario') || hVal.includes('jornada') || hVal === 'hora' || hVal === 'horas' || hVal.includes('rango') || hVal.includes('franja') || hVal === 'tiempo')) {
          horarioCol = hc;
        } else if (descCol === -1 && (hVal.includes('descripcion') || hVal.includes('significado') || hVal.includes('nombre') || hVal.includes('detalle') || hVal.includes('concepto') || hVal === 'turno')) {
          descCol = hc;
        } else if (obsCol === -1 && (hVal.includes('observacion') || hVal.includes('nota') || hVal.includes('tipo') || hVal.includes('categoria'))) {
          obsCol = hc;
        }
      }

      // Soportar encabezados de 2 filas (ej. fila r: "HORARIO" sobre C:D y fila r+1: "INICIO | FIN")
      let dataStartRow = r + 1;
      if (r + 1 < rawGrid.length && inicioCol === -1 && finCol === -1) {
        let subInicio = -1;
        let subFin = -1;
        for (let hc = c + 1; hc < scanLimit; hc++) {
          const shVal = normalizeName(getRawText(r + 1, hc));
          if (!shVal) continue;
          if (subInicio === -1 && (shVal.includes('inicio') || shVal.includes('inicial') || shVal.includes('entrada') || shVal.includes('ingreso') || shVal === 'desde' || shVal === 'de')) {
            subInicio = hc;
          } else if (subFin === -1 && (shVal.includes('fin') || shVal.includes('final') || shVal.includes('salida') || shVal === 'hasta' || shVal.includes('termino') || shVal === 'a')) {
            subFin = hc;
          }
        }
        if (subInicio !== -1 || subFin !== -1) {
          inicioCol = subInicio;
          finCol = subFin;
          dataStartRow = r + 2;
        }
      }

      // Verificar que realmente hay al menos otra columna reconocida al lado
      if (descCol === -1 && horarioCol === -1 && inicioCol === -1 && finCol === -1) continue;

      let blankStreak = 0;
      for (let er = dataStartRow; er < rawGrid.length; er++) {
        const rawCodeCell = getRawText(er, c).toUpperCase();
        if (!rawCodeCell) {
          blankStreak++;
          if (!isExplicitSheet && blankStreak >= 8) break;
          continue;
        }

        const prevBlankStreak = blankStreak;
        blankStreak = 0;

        const normCode = normalizeName(rawCodeCell);
        if (rawCodeCell.length > 25 || normCode.includes('total') || normCode.includes('resumen') || headerWordsToSkip.has(normCode)) {
          if (normCode.includes('total') || normCode.includes('resumen')) break;
          if (prevBlankStreak >= 2 && rawCodeCell.length > 25) break;
          continue;
        }
        if (normCode.includes('nombre') && normCode.includes('colaborador')) break;

        const rawDesc = descCol !== -1 ? getRawText(er, descCol) : (obsCol !== -1 ? getRawText(er, obsCol) : '');
        let rawHorario = horarioCol !== -1 ? getTimeCell(er, horarioCol) : '';

        if (inicioCol !== -1 || finCol !== -1) {
          const startStr = inicioCol !== -1 ? getTimeCell(er, inicioCol) : '';
          const endStr = finCol !== -1 ? getTimeCell(er, finCol) : '';
          if (startStr && endStr && (inicioCol !== finCol || !rawHorario || !looksLikeTimeOrRange(rawHorario))) {
            rawHorario = `${startStr} a ${endStr}`;
          } else if (!rawHorario || !looksLikeTimeOrRange(rawHorario)) {
            rawHorario = startStr || endStr || rawHorario;
          }
        }

        // Si no había columna horario pero la descripción o columna adyacente contiene la hora
        if (!rawHorario && rawDesc && looksLikeTimeOrRange(rawDesc)) {
          rawHorario = rawDesc;
        }
        if (!rawHorario) {
          for (let probe = c + 1; probe <= Math.min(c + 6, (rawGrid[er]?.length || 1) - 1); probe++) {
            if (probe === descCol) continue;
            const probeVal = getCell(er, probe);
            if (probeVal && looksLikeTimeOrRange(probeVal)) {
              rawHorario = probeVal;
              break;
            }
          }
        }

        if (looksLikeInstructionOrProse(rawCodeCell, rawDesc, rawHorario)) {
          if (prevBlankStreak >= 2) break;
          continue;
        }

        const finalDesc = rawDesc || (rawHorario ? `Turno ${rawCodeCell}` : '');
        const finalHorario = rawHorario || rawDesc;

        if (rawCodeCell && !seenCodes.has(rawCodeCell) && (finalDesc || finalHorario)) {
          const eq: ShiftEquivalence = {
            codigo: rawCodeCell,
            descripcion: finalDesc || `Turno ${rawCodeCell}`,
            horario: finalHorario || 'Horario asignado',
            categoria: inferEquivalenceCategory(rawCodeCell, finalDesc, finalHorario)
          };
          extracted.push(eq);
          seenCodes.add(rawCodeCell);
        }
      }
    }
  }

  // PASADA 2: Si es una hoja explícita (LEEME o Tabla de Equivalencias) y la Pasada 1 no detectó filas
  if (isExplicitSheet && extracted.length === 0) {
    for (let r = 0; r < rawGrid.length; r++) {
      const row = rawGrid[r] || [];
      for (let c = 0; c < Math.min(row.length, 8); c++) {
        const rawTextCell = getRawText(r, c);
        if (!rawTextCell) continue;

        // Soportar leyenda en una sola celda: "T1 = 06:00 a 14:00" o "T1: 6:00 am - 2:00 pm"
        const inlineMatch = rawTextCell.match(/^([A-Z0-9\-]{1,10})\s*(?:=|:|-)\s*(.+)$/i);
        if (inlineMatch && looksLikeTimeOrRange(inlineMatch[2])) {
          const codeKey = inlineMatch[1].trim().toUpperCase();
          const horarioText = inlineMatch[2].trim();
          if (!seenCodes.has(codeKey) && !headerWordsToSkip.has(normalizeName(codeKey))) {
            extracted.push({
              codigo: codeKey,
              descripcion: `Turno ${codeKey}`,
              horario: horarioText,
              categoria: inferEquivalenceCategory(codeKey, '', horarioText)
            });
            seenCodes.add(codeKey);
            continue;
          }
        }

        const cellCode = rawTextCell.toUpperCase();
        if (!cellCode || cellCode.length > 14) continue;
        const normCode = normalizeName(cellCode);
        if (
          !normCode ||
          headerWordsToSkip.has(normCode) ||
          normCode.includes('tabla de') ||
          normCode.includes('equivalencia') ||
          normCode.includes('fecha') ||
          normCode.includes('total') ||
          looksLikeTimeOrRange(cellCode) ||
          looksLikeInstructionOrProse(cellCode, '', '')
        ) {
          continue;
        }

        if (cellCode.split(/\s+/).length > 2) continue;

        const rightVals: string[] = [];
        for (let rc = c + 1; rc < Math.min(row.length, c + 8); rc++) {
          const rv = getCell(r, rc);
          if (rv) rightVals.push(rv);
        }
        if (rightVals.length === 0) continue;

        const timeVals = rightVals.filter(looksLikeTimeOrRange);
        const textVals = rightVals.filter(v => !looksLikeTimeOrRange(v) && !headerWordsToSkip.has(normalizeName(v)));

        let horario = '';
        if (timeVals.length >= 2) {
          horario = `${timeVals[0]} a ${timeVals[1]}`;
        } else if (timeVals.length === 1) {
          horario = timeVals[0];
        } else if (textVals.length > 0) {
          horario = textVals[textVals.length - 1];
        }

        const descripcion = textVals[0] || (horario ? `Turno ${cellCode}` : '');
        const inferredCat = inferEquivalenceCategory(cellCode, descripcion, horario);

        // Exigir hora explícita o categoría conocida (descanso/ausencia/especial) para no confundir notas informativas de LEEME con turnos
        const isReliableHeaderlessEntry =
          timeVals.length > 0 ||
          (inferredCat !== 'operativo' && cellCode.length <= 10 && (!textVals[0] || textVals[0].length <= 45));

        if (isReliableHeaderlessEntry && (horario || descripcion)) {
          const eq: ShiftEquivalence = {
            codigo: cellCode,
            descripcion: descripcion || `Turno ${cellCode}`,
            horario: horario || descripcion,
            categoria: inferredCat
          };
          if (!seenCodes.has(cellCode)) {
            extracted.push(eq);
            seenCodes.add(cellCode);
          }
          break;
        }
      }
    }
  }

  return extracted;
}

function getMimeFromFilename(filename: string): string {
  const lower = filename.toLowerCase();
  if (lower.endsWith('.png')) return 'image/png';
  if (lower.endsWith('.webp')) return 'image/webp';
  if (lower.endsWith('.gif')) return 'image/gif';
  return 'image/jpeg';
}

function uint8ToBase64(bytes: Uint8Array): string {
  let binary = '';
  const chunkSize = 0x8000;
  for (let i = 0; i < bytes.length; i += chunkSize) {
    const chunk = bytes.subarray(i, i + chunkSize);
    binary += String.fromCharCode(...chunk);
  }
  return btoa(binary);
}

/**
 * Comprime una imagen (bytes o File) a un data URL JPEG liviano (máx. 144x144) para almacenarla en Firestore sin exceder límites.
 */
export async function compressImageBytesToDataUrl(bytes: Uint8Array, mimeType: string = 'image/jpeg'): Promise<string> {
  if (!bytes || bytes.length === 0) return '';

  if (typeof document !== 'undefined' && typeof Image !== 'undefined' && typeof URL !== 'undefined') {
    try {
      const copy = new Uint8Array(bytes.byteLength);
      copy.set(bytes);
      const blob = new Blob([copy.buffer], { type: mimeType });
      const objectUrl = URL.createObjectURL(blob);
      try {
        const img = await new Promise<HTMLImageElement>((resolve, reject) => {
          const el = new Image();
          el.onload = () => resolve(el);
          el.onerror = () => reject(new Error('No se pudo decodificar la imagen'));
          el.src = objectUrl;
        });

        const maxDim = 144;
        const scale = Math.min(1, maxDim / Math.max(img.width || 1, img.height || 1));
        const width = Math.max(1, Math.round((img.width || maxDim) * scale));
        const height = Math.max(1, Math.round((img.height || maxDim) * scale));

        const canvas = document.createElement('canvas');
        canvas.width = width;
        canvas.height = height;
        const ctx = canvas.getContext('2d');
        if (ctx) {
          ctx.fillStyle = '#FFFFFF';
          ctx.fillRect(0, 0, width, height);
          ctx.drawImage(img, 0, 0, width, height);
          const compressed = canvas.toDataURL('image/jpeg', 0.78);
          if (compressed.length <= 55000) {
            return compressed;
          }
          return canvas.toDataURL('image/jpeg', 0.58);
        }
      } finally {
        URL.revokeObjectURL(objectUrl);
      }
    } catch {
      // Si falla Canvas, intentar fallback base64 si es pequeño
    }
  }

  const base64 = `data:${mimeType};base64,${uint8ToBase64(bytes)}`;
  return base64.length <= 58000 ? base64 : '';
}

export async function compressImageFileToDataUrl(file: File): Promise<string> {
  const buf = await file.arrayBuffer();
  return compressImageBytesToDataUrl(new Uint8Array(buf), file.type || 'image/jpeg');
}

function normalizeZipPath(baseDir: string, target: string): string {
  const unixTarget = String(target || '').replace(/\\/g, '/');
  const cleanTarget = unixTarget.replace(/^\/+/, '');
  if (unixTarget.startsWith('/')) return cleanTarget;
  const normBase = String(baseDir || '').replace(/\\/g, '/');
  const parts = (normBase ? `${normBase}/${cleanTarget}` : cleanTarget).split('/');
  const resolved: string[] = [];
  for (const part of parts) {
    if (!part || part === '.') continue;
    if (part === '..') resolved.pop();
    else resolved.push(part);
  }
  return resolved.join('/');
}

function getZipFile(zip: JSZip, targetPath: string): JSZip.JSZipObject | null {
  const norm = targetPath.replace(/\\/g, '/').replace(/^\/+/, '');
  const exact = zip.file(norm);
  if (exact) return exact;
  const lower = norm.toLowerCase();
  for (const key of Object.keys(zip.files)) {
    if (key.toLowerCase() === lower && !zip.files[key].dir) {
      return zip.files[key];
    }
  }
  return null;
}

function decodeXmlEntities(str: string): string {
  return str
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'");
}

function colLettersToZeroIndex(letters: string): number {
  let idx = 0;
  const upper = letters.toUpperCase();
  for (let i = 0; i < upper.length; i++) {
    idx = idx * 26 + (upper.charCodeAt(i) - 64);
  }
  return idx - 1;
}

function parseRelsMap(relsXml: string): Map<string, { type: string; target: string }> {
  const map = new Map<string, { type: string; target: string }>();
  const relMatches = relsXml.matchAll(/<(?:[a-zA-Z0-9_]+:)?Relationship\b[^>]*>/gi);
  for (const m of relMatches) {
    const tag = m[0];
    const id = tag.match(/\bId="([^"]+)"/i)?.[1];
    const type = tag.match(/\bType="([^"]+)"/i)?.[1] || '';
    const target = tag.match(/\bTarget="([^"]+)"/i)?.[1];
    if (id && target) {
      map.set(id, { type, target: decodeXmlEntities(target) });
    }
  }
  return map;
}

interface EmbeddedImageAnchor {
  fromRow: number;
  toRow: number;
  fromCol: number;
  toCol: number;
  dataUrl: string;
}

interface ExtractedSheetImages {
  byCell: Map<string, string>;
  byRow: Map<number, string>;
  anchors: EmbeddedImageAnchor[];
}

function isOle2BinaryExcel(dataBuffer: ArrayBuffer): boolean {
  const bytes = new Uint8Array(dataBuffer);
  return (
    bytes.length >= 8 &&
    bytes[0] === 0xd0 &&
    bytes[1] === 0xcf &&
    bytes[2] === 0x11 &&
    bytes[3] === 0xe0
  );
}

async function loadRichDataMaps(zip: JSZip): Promise<{
  richRelOrder: string[];
  rvToRichRelIdx: number[];
  vmToRvIdx: Map<number, number>;
}> {
  const richValueRelXml = await getZipFile(zip, 'xl/richData/richValueRel.xml')?.async('text');
  const richValueRelRelsXml = await getZipFile(zip, 'xl/richData/_rels/richValueRel.xml.rels')?.async('text');
  const richDataRels = richValueRelRelsXml ? parseRelsMap(richValueRelRelsXml) : null;
  const richRelOrder: string[] = [];
  if (richValueRelXml && richDataRels) {
    for (const m of richValueRelXml.matchAll(/<(?:[a-zA-Z0-9_]+:)?rel\b[^>]*\b[a-zA-Z0-9_]+:id=["']([^"']+)["']/gi)) {
      const rel = richDataRels.get(m[1]);
      if (rel) richRelOrder.push(normalizeZipPath('xl/richData', rel.target));
    }
  }

  // Detectar qué posición <v> dentro de cada <rv s="k"> corresponde a _rvRel:LocalImageIdentifier
  const imageSlotByStructureIdx = new Map<number, number>();
  const structureXml =
    (await getZipFile(zip, 'xl/richData/rdrichvaluestructure.xml')?.async('text')) ||
    (await getZipFile(zip, 'xl/richData/richValueStructure.xml')?.async('text'));
  if (structureXml) {
    let sIdx = 0;
    for (const sm of structureXml.matchAll(/<(?:[a-zA-Z0-9_]+:)?s\b[^>]*>([\s\S]*?)<\/(?:[a-zA-Z0-9_]+:)?s>/gi)) {
      let kIdx = 0;
      for (const km of sm[1].matchAll(/<(?:[a-zA-Z0-9_]+:)?k\b[^>]*>/gi)) {
        const keyName = km[0].match(/\bn=["']([^"']+)["']/i)?.[1] || '';
        if (/localimageidentifier/i.test(keyName)) {
          imageSlotByStructureIdx.set(sIdx, kIdx);
          break;
        }
        kIdx++;
      }
      sIdx++;
    }
  }

  const rvToRichRelIdx: number[] = [];
  const rdrichvalueXml =
    (await getZipFile(zip, 'xl/richData/rdrichvalue.xml')?.async('text')) ||
    (await getZipFile(zip, 'xl/richData/richValue.xml')?.async('text'));
  if (rdrichvalueXml) {
    for (const m of rdrichvalueXml.matchAll(/<(?:[a-zA-Z0-9_]+:)?rv\b([^>]*)>([\s\S]*?)<\/(?:[a-zA-Z0-9_]+:)?rv>/gi)) {
      const structIdxAttr = m[1].match(/\bs=["'](\d+)["']/i)?.[1];
      const structIdx = structIdxAttr !== undefined ? parseInt(structIdxAttr, 10) : 0;
      const targetSlot = imageSlotByStructureIdx.get(structIdx) ?? 0;
      // Preservar TODAS las posiciones <v> (incluso etiquetas autocerradas <v/> y cadenas) para no desplazar el índice del slot
      const vVals = Array.from(
        m[2].matchAll(/<(?:[a-zA-Z0-9_]+:)?v\b[^>]*>([\s\S]*?)<\/(?:[a-zA-Z0-9_]+:)?v>|<(?:[a-zA-Z0-9_]+:)?v\b[^>]*\/>/gi)
      ).map((vm) => {
        const txt = String(vm[1] ?? '').trim();
        return /^\d+$/.test(txt) ? parseInt(txt, 10) : NaN;
      });
      const chosen = !Number.isNaN(vVals[targetSlot]) ? vVals[targetSlot] : vVals.find((n) => !Number.isNaN(n));
      rvToRichRelIdx.push(chosen !== undefined ? chosen : -1);
    }
  }

  const vmToRvIdx = new Map<number, number>();
  const metadataXml = await getZipFile(zip, 'xl/metadata.xml')?.async('text');
  if (metadataXml) {
    // Identificar el índice 1-based del metadataType "XLRICHVALUE" (para no mezclar con XLDAPR / matrices dinámicas)
    let richValueTypeId: number | null = null;
    const metaTypesBlock = metadataXml.match(
      /<(?:[a-zA-Z0-9_]+:)?metadataTypes\b[^>]*>([\s\S]*?)<\/(?:[a-zA-Z0-9_]+:)?metadataTypes>/i
    )?.[1];
    if (metaTypesBlock) {
      let typeIdx = 1;
      for (const mt of metaTypesBlock.matchAll(/<(?:[a-zA-Z0-9_]+:)?metadataType\b[^>]*>/gi)) {
        const nameAttr = mt[0].match(/\bname="([^"]+)"/i)?.[1] || '';
        if (nameAttr.toUpperCase() === 'XLRICHVALUE') {
          richValueTypeId = typeIdx;
          break;
        }
        typeIdx++;
      }
    }

    const valueMetaBlock = metadataXml.match(
      /<(?:[a-zA-Z0-9_]+:)?valueMetadata\b[^>]*>([\s\S]*?)<\/(?:[a-zA-Z0-9_]+:)?valueMetadata>/i
    )?.[1];
    if (valueMetaBlock) {
      let vmIdx = 1;
      for (const bk of valueMetaBlock.matchAll(/<(?:[a-zA-Z0-9_]+:)?bk>([\s\S]*?)<\/(?:[a-zA-Z0-9_]+:)?bk>/gi)) {
        const rcs = Array.from(bk[1].matchAll(/<(?:[a-zA-Z0-9_]+:)?rc\b[^>]*>/gi)).map((m) => m[0]);
        let pickedRv: number | undefined;
        for (const rcTag of rcs) {
          const tVal = rcTag.match(/\bt="(\d+)"/i)?.[1];
          const vVal = rcTag.match(/\bv="(\d+)"/i)?.[1];
          if (vVal === undefined) continue;
          if (richValueTypeId === null || !tVal || parseInt(tVal, 10) === richValueTypeId) {
            pickedRv = parseInt(vVal, 10);
            break;
          }
        }
        if (pickedRv !== undefined) {
          vmToRvIdx.set(vmIdx, pickedRv);
        }
        vmIdx++;
      }
    }
  }

  return { richRelOrder, rvToRichRelIdx, vmToRvIdx };
}

/**
 * Extrae imágenes incrustadas (flotantes en drawings/shapes o "Colocar en celda" de Excel 365) de las hojas especificadas de un .xlsx.
 */
async function extractSheetEmbeddedImages(
  dataBuffer: ArrayBuffer,
  targetSheetNames: string[]
): Promise<Map<string, ExtractedSheetImages>> {
  const result = new Map<string, ExtractedSheetImages>();
  if (
    targetSheetNames.length === 0 ||
    !dataBuffer ||
    !(dataBuffer instanceof ArrayBuffer) ||
    dataBuffer.byteLength === 0 ||
    isOle2BinaryExcel(dataBuffer)
  ) {
    return result;
  }

  try {
    const zip = await JSZip.loadAsync(dataBuffer);
    const workbookXml = await getZipFile(zip, 'xl/workbook.xml')?.async('text');
    const workbookRelsXml = await getZipFile(zip, 'xl/_rels/workbook.xml.rels')?.async('text');
    if (!workbookXml || !workbookRelsXml) return result;

    const wbRels = parseRelsMap(workbookRelsXml);
    const sheetPathByName = new Map<string, string>();
    const sheetPathByTrimLower = new Map<string, string>();
    const sheetTags = workbookXml.matchAll(/<(?:[a-zA-Z0-9_]+:)?sheet\b[^>]*>/gi);
    for (const m of sheetTags) {
      const tag = m[0];
      const name = decodeXmlEntities(tag.match(/\bname=["']([^"']+)["']/i)?.[1] || '');
      const rId =
        tag.match(/\b[a-zA-Z0-9_]+:id=["']([^"']+)["']/i)?.[1] ||
        tag.match(/\bid=["']([^"']+)["']/i)?.[1] ||
        '';
      const rel = wbRels.get(rId);
      if (name && rel) {
        const normPath = normalizeZipPath('xl', rel.target);
        sheetPathByName.set(name, normPath);
        sheetPathByTrimLower.set(name.trim().toLowerCase(), normPath);
      }
    }

    const mediaCache = new Map<string, string>();
    const loadMediaDataUrl = async (mediaPath: string): Promise<string> => {
      if (mediaCache.has(mediaPath)) return mediaCache.get(mediaPath) || '';
      const normLower = mediaPath.toLowerCase();
      if (normLower.endsWith('.emf') || normLower.endsWith('.wmf') || normLower.endsWith('.svg')) return '';
      const file = getZipFile(zip, mediaPath);
      if (!file) return '';
      const bytes = await file.async('uint8array');
      const dataUrl = await compressImageBytesToDataUrl(bytes, getMimeFromFilename(mediaPath));
      if (dataUrl) mediaCache.set(mediaPath, dataUrl);
      return dataUrl;
    };

    const { richRelOrder, rvToRichRelIdx, vmToRvIdx } = await loadRichDataMaps(zip);

    // Mapa opcional xl/cellimages.xml (WPS / DISPIMG)
    const dispImgMap = new Map<string, string>();
    const cellImagesXml = await getZipFile(zip, 'xl/cellimages.xml')?.async('text');
    const cellImagesRelsXml = await getZipFile(zip, 'xl/_rels/cellimages.xml.rels')?.async('text');
    if (cellImagesXml && cellImagesRelsXml) {
      const ciRels = parseRelsMap(cellImagesRelsXml);
      for (const block of cellImagesXml.matchAll(/<(?:[a-zA-Z0-9_]+:)?cellImage\b[^>]*>([\s\S]*?)<\/(?:[a-zA-Z0-9_]+:)?cellImage>/gi)) {
        const nameAttr = block[1].match(/\bname="([^"]+)"/i)?.[1];
        const embedId = block[1].match(/<(?:[a-zA-Z0-9_]+:)?blip\b[^>]*\b[a-zA-Z0-9_]+:(?:embed|link)="([^"]+)"/i)?.[1];
        if (nameAttr && embedId) {
          const rel = ciRels.get(embedId);
          if (rel) {
            const mediaPath = normalizeZipPath('xl', rel.target);
            const dataUrl = await loadMediaDataUrl(mediaPath);
            if (dataUrl) dispImgMap.set(nameAttr, dataUrl);
          }
        }
      }
    }

    interface SheetGeometry {
      getRowHeightEmu: (r: number) => number;
      getColWidthEmu: (c: number) => number;
      emuYToRow: (yEmu: number) => { row: number; off: number };
      emuXToCol: (xEmu: number) => { col: number; off: number };
      merges: Array<{ sr: number; sc: number; er: number; ec: number }>;
    }

    const parseSheetGeometry = (sheetXml?: string): SheetGeometry => {
      const defaultRowPtMatch = sheetXml?.match(/<sheetFormatPr\b[^>]*\bdefaultRowHeight=["']([0-9.]+)["']/i)?.[1];
      const defaultRowPt = defaultRowPtMatch ? parseFloat(defaultRowPtMatch) : 15;
      const defaultRowEmu = Math.max(127000, Math.round((Number.isFinite(defaultRowPt) && defaultRowPt > 0 ? defaultRowPt : 15) * 12700));
      const defaultColWMatch = sheetXml?.match(/<sheetFormatPr\b[^>]*\bdefaultColWidth=["']([0-9.]+)["']/i)?.[1];
      const defaultColChars = defaultColWMatch ? parseFloat(defaultColWMatch) : 8.43;
      const defaultColEmu = Math.max(250000, Math.round((Number.isFinite(defaultColChars) && defaultColChars > 0 ? defaultColChars : 8.43) * 72400));

      const rowHeightsEmu = new Map<number, number>();
      const colWidthsEmu = new Map<number, number>();
      const merges: Array<{ sr: number; sc: number; er: number; ec: number }> = [];

      if (sheetXml) {
        for (const rm of sheetXml.matchAll(/<(?:[a-zA-Z0-9_]+:)?row\b([^>]*)>/gi)) {
          const rAttr = rm[1].match(/\br=["'](\d+)["']/i)?.[1];
          const htAttr = rm[1].match(/\bht=["']([0-9.]+)["']/i)?.[1];
          if (rAttr && htAttr) {
            const rIdx = parseInt(rAttr, 10) - 1;
            const ht = parseFloat(htAttr);
            if (rIdx >= 0 && Number.isFinite(ht) && ht > 0) {
              rowHeightsEmu.set(rIdx, Math.round(ht * 12700));
            }
          }
        }
        for (const cm of sheetXml.matchAll(/<(?:[a-zA-Z0-9_]+:)?col\b([^>]*)>/gi)) {
          const minAttr = cm[1].match(/\bmin=["'](\d+)["']/i)?.[1];
          const maxAttr = cm[1].match(/\bmax=["'](\d+)["']/i)?.[1];
          const wAttr = cm[1].match(/\bwidth=["']([0-9.]+)["']/i)?.[1];
          if (minAttr && maxAttr && wAttr) {
            const cMin = parseInt(minAttr, 10) - 1;
            const cMax = Math.min(200, parseInt(maxAttr, 10) - 1);
            const w = parseFloat(wAttr);
            if (cMin >= 0 && Number.isFinite(w) && w > 0) {
              const emu = Math.round(w * 72400);
              for (let c = cMin; c <= cMax; c++) colWidthsEmu.set(c, emu);
            }
          }
        }
        for (const mm of sheetXml.matchAll(/<(?:[a-zA-Z0-9_]+:)?mergeCell\b[^>]*\bref=["']([A-Z]+)(\d+):([A-Z]+)(\d+)["']/gi)) {
          merges.push({
            sc: colLettersToZeroIndex(mm[1]),
            sr: parseInt(mm[2], 10) - 1,
            ec: colLettersToZeroIndex(mm[3]),
            er: parseInt(mm[4], 10) - 1
          });
        }
      }

      const getRowHeightEmu = (r: number) => rowHeightsEmu.get(r) ?? defaultRowEmu;
      const getColWidthEmu = (c: number) => colWidthsEmu.get(c) ?? defaultColEmu;
      const emuYToRow = (yEmu: number) => {
        let acc = 0;
        const target = Math.max(0, yEmu);
        for (let r = 0; r < 5000; r++) {
          const h = getRowHeightEmu(r);
          if (acc + h > target) return { row: r, off: target - acc };
          acc += h;
        }
        return { row: 4999, off: 0 };
      };
      const emuXToCol = (xEmu: number) => {
        let acc = 0;
        const target = Math.max(0, xEmu);
        for (let c = 0; c < 300; c++) {
          const w = getColWidthEmu(c);
          if (acc + w > target) return { col: c, off: target - acc };
          acc += w;
        }
        return { col: 299, off: 0 };
      };

      return { getRowHeightEmu, getColWidthEmu, emuYToRow, emuXToCol, merges };
    };

    const resolveBestAxisByOverlap = (
      fromIdx: number,
      fromOff: number,
      toIdx: number,
      toOff: number,
      getSizeEmu: (idx: number) => number
    ): number => {
      if (toIdx <= fromIdx) return fromIdx;
      let bestIdx = fromIdx;
      let bestOverlap = -1;
      for (let i = fromIdx; i <= toIdx; i++) {
        const size = Math.max(1, getSizeEmu(i));
        let overlap = size;
        if (i === fromIdx) {
          overlap = Math.max(0, size - Math.min(size, Math.max(0, fromOff)));
        } else if (i === toIdx) {
          overlap = Math.min(size, Math.max(0, toOff));
        }
        if (overlap > bestOverlap) {
          bestOverlap = overlap;
          bestIdx = i;
        }
      }
      return bestIdx;
    };

    for (const sheetName of targetSheetNames) {
      const sheetPath = sheetPathByName.get(sheetName) || sheetPathByTrimLower.get(sheetName.trim().toLowerCase());
      if (!sheetPath) continue;

      const byCell = new Map<string, string>();
      const byRow = new Map<number, string>();
      const spanByCell = new Map<string, string>();
      const spanByRow = new Map<number, string>();
      const anchors: EmbeddedImageAnchor[] = [];

      const sheetXml = await getZipFile(zip, sheetPath)?.async('text');
      const sheetGeom = parseSheetGeometry(sheetXml);

      const sheetDir = sheetPath.includes('/') ? sheetPath.slice(0, sheetPath.lastIndexOf('/')) : '';
      const sheetFile = sheetPath.includes('/') ? sheetPath.slice(sheetPath.lastIndexOf('/') + 1) : sheetPath;
      const sheetRelsPath = `${sheetDir ? `${sheetDir}/` : ''}_rels/${sheetFile}.rels`;
      const sheetRelsXml = await getZipFile(zip, sheetRelsPath)?.async('text');

      // 1. Imágenes en drawings (twoCellAnchor / oneCellAnchor / absoluteAnchor) incluyendo formas y grupos
      if (sheetRelsXml) {
        const sheetRels = parseRelsMap(sheetRelsXml);
        for (const rel of sheetRels.values()) {
          const relLower = rel.type.toLowerCase();
          if (!relLower.includes('drawing') && !relLower.includes('vml')) continue;
          const drawingPath = normalizeZipPath(sheetDir, rel.target);
          const drawingXml = await getZipFile(zip, drawingPath)?.async('text');
          const drawingDir = drawingPath.includes('/') ? drawingPath.slice(0, drawingPath.lastIndexOf('/')) : '';
          const drawingFile = drawingPath.includes('/') ? drawingPath.slice(drawingPath.lastIndexOf('/') + 1) : drawingPath;
          const drawingRelsXml = await getZipFile(zip, `${drawingDir ? `${drawingDir}/` : ''}_rels/${drawingFile}.rels`)?.async('text');
          if (!drawingXml || !drawingRelsXml) continue;

          const drawingRels = parseRelsMap(drawingRelsXml);
          const anchorRegex = /<(?:xdr:)?(?:twoCellAnchor|oneCellAnchor|absoluteAnchor)\b[^>]*>([\s\S]*?)<\/(?:xdr:)?(?:twoCellAnchor|oneCellAnchor|absoluteAnchor)>/gi;
          for (const am of drawingXml.matchAll(anchorRegex)) {
            const block = am[1];
            const embedIds = pickAllEmbedIdsFromDrawingBlock(block, drawingRels);
            if (embedIds.length === 0) continue;

            const fromBlock = block.match(/<(?:xdr:)?from>([\s\S]*?)<\/(?:xdr:)?from>/i)?.[1] || '';
            const toBlock = block.match(/<(?:xdr:)?to>([\s\S]*?)<\/(?:xdr:)?to>/i)?.[1] || '';
            const extMatch = block.match(/<(?:xdr:)?ext\b[^>]*\bcx=["'](-?\d+)["'][^>]*\bcy=["'](-?\d+)["']/i);
            const posMatch = block.match(/<(?:xdr:)?pos\b[^>]*\bx=["'](-?\d+)["'][^>]*\by=["'](-?\d+)["']/i);

            let fromRow = -1;
            let fromCol = -1;
            let fromRowOff = 0;
            let fromColOff = 0;
            let toRow = -1;
            let toCol = -1;
            let toRowOff = 0;
            let toColOff = 0;

            const fromColStr = fromBlock.match(/<(?:xdr:)?col>(\d+)<\/(?:xdr:)?col>/i)?.[1];
            const fromRowStr = fromBlock.match(/<(?:xdr:)?row>(\d+)<\/(?:xdr:)?row>/i)?.[1];

            if (fromColStr && fromRowStr) {
              fromRow = parseInt(fromRowStr, 10);
              fromCol = parseInt(fromColStr, 10);
              fromRowOff = parseInt(fromBlock.match(/<(?:xdr:)?rowOff>(-?\d+)<\/(?:xdr:)?rowOff>/i)?.[1] || '0', 10) || 0;
              fromColOff = parseInt(fromBlock.match(/<(?:xdr:)?colOff>(-?\d+)<\/(?:xdr:)?colOff>/i)?.[1] || '0', 10) || 0;

              const toColStr = toBlock.match(/<(?:xdr:)?col>(\d+)<\/(?:xdr:)?col>/i)?.[1];
              const toRowStr = toBlock.match(/<(?:xdr:)?row>(\d+)<\/(?:xdr:)?row>/i)?.[1];
              if (toColStr && toRowStr) {
                toRow = parseInt(toRowStr, 10);
                toCol = parseInt(toColStr, 10);
                toRowOff = parseInt(toBlock.match(/<(?:xdr:)?rowOff>(-?\d+)<\/(?:xdr:)?rowOff>/i)?.[1] || '0', 10) || 0;
                toColOff = parseInt(toBlock.match(/<(?:xdr:)?colOff>(-?\d+)<\/(?:xdr:)?colOff>/i)?.[1] || '0', 10) || 0;
              } else if (extMatch) {
                // oneCellAnchor con <xdr:ext cx="..." cy="..."/>
                const cx = Math.max(0, parseInt(extMatch[1], 10));
                const cy = Math.max(0, parseInt(extMatch[2], 10));
                let remY = fromRowOff + cy;
                let rCur = fromRow;
                while (remY > sheetGeom.getRowHeightEmu(rCur) && rCur < fromRow + 50) {
                  remY -= sheetGeom.getRowHeightEmu(rCur);
                  rCur++;
                }
                toRow = rCur;
                toRowOff = remY;
                let remX = fromColOff + cx;
                let cCur = fromCol;
                while (remX > sheetGeom.getColWidthEmu(cCur) && cCur < fromCol + 30) {
                  remX -= sheetGeom.getColWidthEmu(cCur);
                  cCur++;
                }
                toCol = cCur;
                toColOff = remX;
              } else {
                toRow = fromRow;
                toCol = fromCol;
              }
            } else if (posMatch) {
              // absoluteAnchor con <xdr:pos x="..." y="..."/> + <xdr:ext cx="..." cy="..."/>
              const px = Math.max(0, parseInt(posMatch[1], 10));
              const py = Math.max(0, parseInt(posMatch[2], 10));
              const startR = sheetGeom.emuYToRow(py);
              const startC = sheetGeom.emuXToCol(px);
              fromRow = startR.row;
              fromRowOff = startR.off;
              fromCol = startC.col;
              fromColOff = startC.off;
              if (extMatch) {
                const endR = sheetGeom.emuYToRow(py + Math.max(0, parseInt(extMatch[2], 10)));
                const endC = sheetGeom.emuXToCol(px + Math.max(0, parseInt(extMatch[1], 10)));
                toRow = endR.row;
                toRowOff = endR.off;
                toCol = endC.col;
                toColOff = endC.off;
              } else {
                toRow = fromRow;
                toCol = fromCol;
              }
            }

            if (fromRow < 0 || fromCol < 0) continue;
            const looksLikeWideHeaderBanner = fromRow <= 2 && toCol - fromCol >= 4;

            for (let eIdx = 0; eIdx < embedIds.length; eIdx++) {
              const imgRel = drawingRels.get(embedIds[eIdx]);
              if (!imgRel) continue;
              const mediaPath = normalizeZipPath(drawingDir, imgRel.target);
              const dataUrl = await loadMediaDataUrl(mediaPath);
              if (!dataUrl) continue;

              const targetRow = resolveBestAxisByOverlap(fromRow, fromRowOff, toRow, toRowOff, sheetGeom.getRowHeightEmu);
              const baseCol = resolveBestAxisByOverlap(fromCol, fromColOff, toCol, toColOff, sheetGeom.getColWidthEmu);
              const targetCol = eIdx === 0 ? baseCol : fromCol + eIdx;

              anchors.push({
                fromRow: targetRow,
                toRow: Math.max(targetRow, toRow),
                fromCol: targetCol,
                toCol: Math.max(toCol, targetCol),
                dataUrl
              });
              byCell.set(`${targetRow}:${targetCol}`, dataUrl);
              if (!looksLikeWideHeaderBanner && !byRow.has(targetRow)) {
                byRow.set(targetRow, dataUrl);
              }

              const maxSpanR = Math.min(toRow, fromRow + 5);
              const maxSpanC = Math.min(toCol, targetCol + 3);
              for (let sr = fromRow; sr <= maxSpanR; sr++) {
                if (!looksLikeWideHeaderBanner && !spanByRow.has(sr)) spanByRow.set(sr, dataUrl);
                for (let sc = targetCol; sc <= maxSpanC; sc++) {
                  if (!spanByCell.has(`${sr}:${sc}`)) spanByCell.set(`${sr}:${sc}`, dataUrl);
                }
              }
            }
          }
        }
      }

      // 2. Imágenes "Colocar en celda" (Excel 365 richData / vm) y WPS DISPIMG
      if (sheetXml) {
        if (richRelOrder.length > 0) {
          for (const cm of sheetXml.matchAll(/<(?:[a-zA-Z0-9_]+:)?c\b[^>]*>/gi)) {
            const cTag = cm[0];
            const ref = cTag.match(/\br=["']([A-Z]+)(\d+)["']/i);
            const vmAttr = cTag.match(/\bvm=["'](\d+)["']/i)?.[1];
            if (!ref || !vmAttr) continue;

            const col = colLettersToZeroIndex(ref[1]);
            const row = parseInt(ref[2], 10) - 1;
            const vm = parseInt(vmAttr, 10);

            const rvIdx = vmToRvIdx.get(vm);
            const relIdx =
              rvIdx !== undefined && rvToRichRelIdx[rvIdx] !== undefined && rvToRichRelIdx[rvIdx] >= 0
                ? rvToRichRelIdx[rvIdx]
                : richRelOrder.length >= vm
                ? vm - 1
                : -1;

            const mediaPath = relIdx >= 0 ? richRelOrder[relIdx] : undefined;
            if (!mediaPath) continue;
            const dataUrl = await loadMediaDataUrl(mediaPath);
            if (!dataUrl) continue;

            anchors.push({ fromRow: row, toRow: row, fromCol: col, toCol: col, dataUrl });
            byCell.set(`${row}:${col}`, dataUrl);
            if (!byRow.has(row)) {
              byRow.set(row, dataUrl);
            }
          }
        }

        if (dispImgMap.size > 0) {
          for (const cm of sheetXml.matchAll(/<(?:[a-zA-Z0-9_]+:)?c\b([^>]*)>([\s\S]*?)<\/(?:[a-zA-Z0-9_]+:)?c>/gi)) {
            const ref = cm[1].match(/\br=["']([A-Z]+)(\d+)["']/i);
            const fMatch = cm[2].match(/DISPIMG\(["']([^"']+)["']/i);
            if (!ref || !fMatch) continue;
            const dataUrl = dispImgMap.get(fMatch[1]);
            if (!dataUrl) continue;
            const col = colLettersToZeroIndex(ref[1]);
            const row = parseInt(ref[2], 10) - 1;
            anchors.push({ fromRow: row, toRow: row, fromCol: col, toCol: col, dataUrl });
            byCell.set(`${row}:${col}`, dataUrl);
            if (!byRow.has(row)) {
              byRow.set(row, dataUrl);
            }
          }
        }
      }

      // 3. Propagar fotos exactas dentro de celdas combinadas sin invadir celdas vecinas que ya tienen foto propia
      for (const mg of sheetGeom.merges) {
        if (mg.ec - mg.sc >= 5 || (mg.er - mg.sr + 1) > 120 || (mg.er - mg.sr + 1) * (mg.ec - mg.sc + 1) > 250) continue;
        let foundUrl = '';
        for (let mr = mg.sr; mr <= mg.er && !foundUrl; mr++) {
          for (let mc = mg.sc; mc <= mg.ec && !foundUrl; mc++) {
            foundUrl = byCell.get(`${mr}:${mc}`) || '';
          }
        }
        if (!foundUrl) continue;
        for (let mr = mg.sr; mr <= mg.er; mr++) {
          if (!byRow.has(mr)) byRow.set(mr, foundUrl);
          for (let mc = mg.sc; mc <= mg.ec; mc++) {
            if (!byCell.has(`${mr}:${mc}`)) byCell.set(`${mr}:${mc}`, foundUrl);
          }
        }
      }

      // 4. Completar respaldo de spans solo donde ninguna foto exacta fue colocada
      for (const [k, url] of spanByCell.entries()) {
        if (!byCell.has(k)) byCell.set(k, url);
      }
      for (const [rIdx, url] of spanByRow.entries()) {
        if (!byRow.has(rIdx)) byRow.set(rIdx, url);
      }

      result.set(sheetName, { byCell, byRow, anchors });
    }
  } catch (err) {
    console.warn('No se pudieron leer imágenes incrustadas del Excel:', err);
  }

  return result;
}

interface RawSheetImage {
  sheetName: string;
  index: number;
  bytes: Uint8Array;
  mimeType: string;
  anchorHint?: string;
}

interface RawSheetImageResult {
  images: RawSheetImage[];
  skippedVectorCount: number;
  isLegacyBinaryXls: boolean;
}

interface PreparedVisionImage {
  index: number;
  mimeType: string;
  dataBase64: string;
  dataUrlFull: string;
  sheetName: string;
  anchorHint?: string;
}

function getRasterMimeFromPath(mediaPath: string): string {
  const lower = mediaPath.toLowerCase();
  if (lower.endsWith('.png')) return 'image/png';
  if (lower.endsWith('.jpg') || lower.endsWith('.jpeg') || lower.endsWith('.jfif')) return 'image/jpeg';
  if (lower.endsWith('.webp')) return 'image/webp';
  if (lower.endsWith('.gif')) return 'image/gif';
  if (lower.endsWith('.bmp')) return 'image/bmp';
  return 'image/png';
}

function isRasterExtension(targetPath: string): boolean {
  return /\.(png|jpe?g|jfif|webp|gif|bmp)$/i.test(targetPath);
}

function unwrapAlternateContent(block: string): string {
  return block.replace(
    /<mc:AlternateContent\b[^>]*>([\s\S]*?)<\/mc:AlternateContent>/gi,
    (_full, inner: string) => {
      const choice = inner.match(/<mc:Choice\b[^>]*>([\s\S]*?)<\/mc:Choice>/i)?.[1] || '';
      const fallback = inner.match(/<mc:Fallback\b[^>]*>([\s\S]*?)<\/mc:Fallback>/i)?.[1] || '';
      const hasBlip = (s: string) => /<(?:[a-zA-Z0-9_]+:)?blip\b/i.test(s);
      if (choice && hasBlip(choice)) return choice;
      if (fallback && hasBlip(fallback)) return fallback;
      return choice || fallback || inner;
    }
  );
}

function pickBestEmbedIdFromDrawingBlock(
  block: string,
  drawingRels: Map<string, { type: string; target: string }>
): string | undefined {
  const cleanBlock = unwrapAlternateContent(block);
  const embedIds = Array.from(
    cleanBlock.matchAll(/<(?:[a-zA-Z0-9_]+:)?blip\b[^>]*\b[a-zA-Z0-9_]+:(?:embed|link)=["']([^"']+)["']/gi)
  ).map((m) => m[1]);
  if (embedIds.length === 0) return undefined;
  const rasterPreferred = embedIds.find((id) => {
    const target = drawingRels.get(id)?.target?.toLowerCase() || '';
    return isRasterExtension(target);
  });
  return rasterPreferred || embedIds[0];
}

function pickAllEmbedIdsFromDrawingBlock(
  block: string,
  drawingRels: Map<string, { type: string; target: string }>
): string[] {
  const cleanBlock = unwrapAlternateContent(block);
  const chosen: string[] = [];
  const pushUnique = (id: string | undefined) => {
    if (id && !chosen.includes(id)) chosen.push(id);
  };

  // Separar por formas individuales (<pic>, <sp>) dentro del bloque para soportar grupos (<grpSp>)
  const subBlocks = Array.from(
    cleanBlock.matchAll(/<(?:[a-zA-Z0-9_]+:)?(?:pic|sp)\b[^>]*>[\s\S]*?<\/(?:[a-zA-Z0-9_]+:)?(?:pic|sp)>/gi)
  ).map((m) => m[0]);

  if (subBlocks.length > 0) {
    for (const sb of subBlocks) {
      pushUnique(pickBestEmbedIdFromDrawingBlock(sb, drawingRels));
    }
  }
  if (chosen.length === 0) {
    pushUnique(pickBestEmbedIdFromDrawingBlock(cleanBlock, drawingRels));
  }
  return chosen;
}

function zeroColToLetters(colIdx: number): string {
  let n = colIdx + 1;
  let s = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s || 'A';
}

/**
 * Extrae las imágenes originales (en resolución completa) de las pestañas indicadas del .xlsx
 * para analizarlas visualmente cuando la pestaña contiene capturas, organigramas o fotos.
 */
async function extractRawImagesFromSheets(
  dataBuffer: ArrayBuffer,
  targetSheetNames: string[]
): Promise<RawSheetImageResult> {
  const collected: RawSheetImage[] = [];
  let skippedVectorCount = 0;
  if (!dataBuffer || !(dataBuffer instanceof ArrayBuffer) || dataBuffer.byteLength === 0) {
    return { images: collected, skippedVectorCount, isLegacyBinaryXls: false };
  }
  const isLegacyBinaryXls = isOle2BinaryExcel(dataBuffer);
  if (targetSheetNames.length === 0 || isLegacyBinaryXls) {
    return { images: collected, skippedVectorCount, isLegacyBinaryXls };
  }

  try {
    const zip = await JSZip.loadAsync(dataBuffer);
    const workbookXml = await getZipFile(zip, 'xl/workbook.xml')?.async('text');
    const workbookRelsXml = await getZipFile(zip, 'xl/_rels/workbook.xml.rels')?.async('text');
    if (!workbookXml || !workbookRelsXml) {
      return { images: collected, skippedVectorCount, isLegacyBinaryXls };
    }

    const wbRels = parseRelsMap(workbookRelsXml);
    const sheetPathByName = new Map<string, string>();
    const sheetPathByTrimLower = new Map<string, string>();
    for (const m of workbookXml.matchAll(/<(?:[a-zA-Z0-9_]+:)?sheet\b[^>]*>/gi)) {
      const tag = m[0];
      const name = decodeXmlEntities(tag.match(/\bname=["']([^"']+)["']/i)?.[1] || '');
      const rId =
        tag.match(/\b[a-zA-Z0-9_]+:id=["']([^"']+)["']/i)?.[1] ||
        tag.match(/\bid=["']([^"']+)["']/i)?.[1] ||
        '';
      const rel = wbRels.get(rId);
      if (name && rel) {
        const normPath = normalizeZipPath('xl', rel.target);
        sheetPathByName.set(name, normPath);
        sheetPathByTrimLower.set(name.trim().toLowerCase(), normPath);
      }
    }

    const { richRelOrder, rvToRichRelIdx, vmToRvIdx } = await loadRichDataMaps(zip);

    // Cargar cellimages (DISPIMG)
    const dispImgMediaByName = new Map<string, string>();
    const cellImagesXml = await getZipFile(zip, 'xl/cellimages.xml')?.async('text');
    const cellImagesRelsXml = await getZipFile(zip, 'xl/_rels/cellimages.xml.rels')?.async('text');
    if (cellImagesXml && cellImagesRelsXml) {
      const ciRels = parseRelsMap(cellImagesRelsXml);
      for (const block of cellImagesXml.matchAll(/<(?:[a-zA-Z0-9_]+:)?cellImage\b[^>]*>([\s\S]*?)<\/(?:[a-zA-Z0-9_]+:)?cellImage>/gi)) {
        const nameAttr = block[1].match(/\bname="([^"]+)"/i)?.[1];
        const embedId = block[1].match(/<(?:[a-zA-Z0-9_]+:)?blip\b[^>]*\b[a-zA-Z0-9_]+:(?:embed|link)="([^"]+)"/i)?.[1];
        if (nameAttr && embedId) {
          const rel = ciRels.get(embedId);
          if (rel) dispImgMediaByName.set(nameAttr, normalizeZipPath('xl', rel.target));
        }
      }
    }

    let globalIdx = 0;

    for (const sheetName of targetSheetNames) {
      const sheetPath = sheetPathByName.get(sheetName) || sheetPathByTrimLower.get(sheetName.trim().toLowerCase());
      if (!sheetPath) continue;

      const addedMediaForSheet = new Set<string>();
      const pushMedia = async (mediaPath: string, anchorHint?: string) => {
        const normMediaKey = mediaPath.toLowerCase();
        if (!mediaPath || addedMediaForSheet.has(normMediaKey)) return;
        if (normMediaKey.endsWith('.emf') || normMediaKey.endsWith('.wmf') || normMediaKey.endsWith('.svg')) {
          skippedVectorCount++;
          return;
        }
        const file = getZipFile(zip, mediaPath);
        if (!file) return;
        const bytes = await file.async('uint8array');
        if (!bytes || bytes.length < 256) return;
        addedMediaForSheet.add(normMediaKey);
        collected.push({
          sheetName,
          index: globalIdx++,
          bytes,
          mimeType: getRasterMimeFromPath(mediaPath),
          anchorHint
        });
      };

      const sheetDir = sheetPath.includes('/') ? sheetPath.slice(0, sheetPath.lastIndexOf('/')) : '';
      const sheetFile = sheetPath.includes('/') ? sheetPath.slice(sheetPath.lastIndexOf('/') + 1) : sheetPath;
      const sheetRelsPath = `${sheetDir ? `${sheetDir}/` : ''}_rels/${sheetFile}.rels`;
      const sheetRelsXml = await getZipFile(zip, sheetRelsPath)?.async('text');

      if (sheetRelsXml) {
        const sheetRels = parseRelsMap(sheetRelsXml);
        for (const rel of sheetRels.values()) {
          const relTypeLower = rel.type.toLowerCase();
          if (relTypeLower.includes('image')) {
            await pushMedia(normalizeZipPath(sheetDir, rel.target));
            continue;
          }
          if (!relTypeLower.includes('drawing') && !relTypeLower.includes('chart') && !relTypeLower.includes('diagram')) {
            continue;
          }

          const drawingPath = normalizeZipPath(sheetDir, rel.target);
          const drawingXml = await getZipFile(zip, drawingPath)?.async('text');
          const drawingDir = drawingPath.includes('/') ? drawingPath.slice(0, drawingPath.lastIndexOf('/')) : '';
          const drawingFile = drawingPath.includes('/') ? drawingPath.slice(drawingPath.lastIndexOf('/') + 1) : drawingPath;
          const drawingRelsXml = await getZipFile(zip, `${drawingDir ? `${drawingDir}/` : ''}_rels/${drawingFile}.rels`)?.async('text');
          if (!drawingRelsXml) continue;

          const drawingRels = parseRelsMap(drawingRelsXml);
          if (drawingXml) {
            const anchorRegex =
              /<(?:xdr:)?(?:twoCellAnchor|oneCellAnchor|absoluteAnchor)\b[^>]*>([\s\S]*?)<\/(?:xdr:)?(?:twoCellAnchor|oneCellAnchor|absoluteAnchor)>/gi;
            for (const am of drawingXml.matchAll(anchorRegex)) {
              const block = am[1];
              const fromBlock = block.match(/<(?:xdr:)?from>([\s\S]*?)<\/(?:xdr:)?from>/i)?.[1] || '';
              const toBlock = block.match(/<(?:xdr:)?to>([\s\S]*?)<\/(?:xdr:)?to>/i)?.[1] || '';
              const extMatch = block.match(/<(?:xdr:)?ext\b[^>]*\bcx=["'](-?\d+)["'][^>]*\bcy=["'](-?\d+)["']/i);
              const posMatch = block.match(/<(?:xdr:)?pos\b[^>]*\bx=["'](-?\d+)["'][^>]*\by=["'](-?\d+)["']/i);
              const fromColStr = fromBlock.match(/<(?:xdr:)?col>(\d+)<\/(?:xdr:)?col>/i)?.[1];
              const fromRowStr = fromBlock.match(/<(?:xdr:)?row>(\d+)<\/(?:xdr:)?row>/i)?.[1];
              const toColStr = toBlock.match(/<(?:xdr:)?col>(\d+)<\/(?:xdr:)?col>/i)?.[1];
              const toRowStr = toBlock.match(/<(?:xdr:)?row>(\d+)<\/(?:xdr:)?row>/i)?.[1];

              let hint: string | undefined;
              if (fromRowStr && fromColStr) {
                const fRow = parseInt(fromRowStr, 10);
                const fCol = parseInt(fromColStr, 10);
                const fCell = `${zeroColToLetters(fCol)}${fRow + 1}`;
                let tCell =
                  toRowStr && toColStr
                    ? `${zeroColToLetters(parseInt(toColStr, 10))}${parseInt(toRowStr, 10) + 1}`
                    : '';
                if (!tCell && extMatch) {
                  const approxRows = Math.max(0, Math.floor(parseInt(extMatch[2], 10) / 190500));
                  const approxCols = Math.max(0, Math.floor(parseInt(extMatch[1], 10) / 609600));
                  tCell = `${zeroColToLetters(fCol + approxCols)}${fRow + approxRows + 1}`;
                }
                hint = tCell && tCell !== fCell ? `celda ${fCell} (rango ${fCell}:${tCell})` : `celda ${fCell}`;
              } else if (posMatch) {
                const fRow = Math.max(0, Math.floor(parseInt(posMatch[2], 10) / 190500));
                const fCol = Math.max(0, Math.floor(parseInt(posMatch[1], 10) / 609600));
                const fCell = `${zeroColToLetters(fCol)}${fRow + 1}`;
                if (extMatch) {
                  const tRow = Math.max(fRow, Math.floor((parseInt(posMatch[2], 10) + parseInt(extMatch[2], 10)) / 190500));
                  const tCol = Math.max(fCol, Math.floor((parseInt(posMatch[1], 10) + parseInt(extMatch[1], 10)) / 609600));
                  const tCell = `${zeroColToLetters(tCol)}${tRow + 1}`;
                  hint = tCell !== fCell ? `celda ${fCell} (rango ${fCell}:${tCell})` : `celda ${fCell}`;
                } else {
                  hint = `celda ${fCell}`;
                }
              }

              const embedIds = pickAllEmbedIdsFromDrawingBlock(block, drawingRels);
              for (const embedId of embedIds) {
                const imgRel = drawingRels.get(embedId);
                if (!imgRel) continue;
                await pushMedia(normalizeZipPath(drawingDir, imgRel.target), hint);
              }
            }

            // VML dibujos (<v:imagedata o:relid="..." / r:id="..." / o:href="...")
            for (const vm of drawingXml.matchAll(/<(?:v:)?imagedata\b[^>]*\b(?:o:relid|r:id|o:href)=["']([^"']+)["']/gi)) {
              const imgRel = drawingRels.get(vm[1]);
              if (imgRel) await pushMedia(normalizeZipPath(drawingDir, imgRel.target));
            }
          }

          // Respaldo: cualquier relación de imagen en el drawing/chart/diagram que no haya entrado por anchor
          for (const dRel of drawingRels.values()) {
            if (dRel.type.toLowerCase().includes('image') || isRasterExtension(dRel.target)) {
              await pushMedia(normalizeZipPath(drawingDir, dRel.target));
            }
          }
        }
      }

      // Imágenes "Colocar en celda" (richData) y DISPIMG
      const sheetXml = (richRelOrder.length > 0 || dispImgMediaByName.size > 0)
        ? await getZipFile(zip, sheetPath)?.async('text')
        : undefined;
      if (sheetXml) {
        if (richRelOrder.length > 0) {
          for (const cm of sheetXml.matchAll(/<(?:[a-zA-Z0-9_]+:)?c\b[^>]*>/gi)) {
            const cTag = cm[0];
            const ref = cTag.match(/\br=["']([A-Z]+)(\d+)["']/i);
            const vmAttr = cTag.match(/\bvm=["'](\d+)["']/i)?.[1];
            if (!ref || !vmAttr) continue;
            const vm = parseInt(vmAttr, 10);
            const rvIdx = vmToRvIdx.get(vm);
            const relIdx =
              rvIdx !== undefined && rvToRichRelIdx[rvIdx] !== undefined && rvToRichRelIdx[rvIdx] >= 0
                ? rvToRichRelIdx[rvIdx]
                : richRelOrder.length >= vm
                ? vm - 1
                : -1;
            const mediaPath = relIdx >= 0 ? richRelOrder[relIdx] : undefined;
            if (mediaPath) {
              await pushMedia(mediaPath, `celda ${ref[1]}${ref[2]}`);
            }
          }
        }
        if (dispImgMediaByName.size > 0) {
          for (const cm of sheetXml.matchAll(/<(?:[a-zA-Z0-9_]+:)?c\b([^>]*)>([\s\S]*?)<\/(?:[a-zA-Z0-9_]+:)?c>/gi)) {
            const ref = cm[1].match(/\br=["']([A-Z]+)(\d+)["']/i);
            const fMatch = cm[2].match(/DISPIMG\(["']([^"']+)["']/i);
            if (!ref || !fMatch) continue;
            const mediaPath = dispImgMediaByName.get(fMatch[1]);
            if (mediaPath) {
              await pushMedia(mediaPath, `celda ${ref[1]}${ref[2]}`);
            }
          }
        }
      }
    }
  } catch (err) {
    console.warn('No se pudieron extraer imágenes de respaldo del Excel:', err);
  }

  return { images: collected, skippedVectorCount, isLegacyBinaryXls };
}

async function prepareImageForVision(raw: RawSheetImage, totalCount: number = 1): Promise<PreparedVisionImage> {
  if (typeof document !== 'undefined' && typeof Image !== 'undefined' && typeof URL !== 'undefined') {
    try {
      const copy = new Uint8Array(raw.bytes.byteLength);
      copy.set(raw.bytes);
      const blob = new Blob([copy.buffer], { type: raw.mimeType });
      const objectUrl = URL.createObjectURL(blob);
      try {
        const img = await new Promise<HTMLImageElement>((resolve, reject) => {
          const el = new Image();
          el.onload = () => resolve(el);
          el.onerror = () => reject(new Error('No se pudo decodificar la imagen del Excel'));
          el.src = objectUrl;
        });

        const maxDim = totalCount > 10 ? 1024 : totalCount > 4 ? 1280 : 1536;
        const scale = Math.min(1, maxDim / Math.max(img.width || 1, img.height || 1));
        const width = Math.max(1, Math.round((img.width || 1024) * scale));
        const height = Math.max(1, Math.round((img.height || 1024) * scale));

        const canvas = document.createElement('canvas');
        canvas.width = width;
        canvas.height = height;
        const ctx = canvas.getContext('2d');
        if (ctx) {
          ctx.fillStyle = '#FFFFFF';
          ctx.fillRect(0, 0, width, height);
          ctx.drawImage(img, 0, 0, width, height);
          let dataUrlFull = canvas.toDataURL('image/png');
          let mimeType = 'image/png';
          const jpegQuality = totalCount > 10 ? 0.78 : 0.86;
          if (dataUrlFull.length > 650_000 || totalCount > 2 || raw.mimeType === 'image/jpeg') {
            dataUrlFull = canvas.toDataURL('image/jpeg', jpegQuality);
            mimeType = 'image/jpeg';
          }
          if (dataUrlFull.length > 3_200_000) {
            dataUrlFull = canvas.toDataURL('image/jpeg', 0.68);
            mimeType = 'image/jpeg';
          }
          const dataBase64 = dataUrlFull.replace(/^data:image\/[a-zA-Z0-9.+-]+;base64,/, '');
          return {
            index: raw.index,
            mimeType,
            dataBase64,
            dataUrlFull,
            sheetName: raw.sheetName,
            anchorHint: raw.anchorHint
          };
        }
      } finally {
        URL.revokeObjectURL(objectUrl);
      }
    } catch {
      // Fallback directo si falla Canvas
    }
  }

  const normalizedMime = raw.mimeType === 'image/bmp' ? 'image/png' : raw.mimeType;
  const dataBase64 = uint8ToBase64(raw.bytes);
  return {
    index: raw.index,
    mimeType: normalizedMime,
    dataBase64,
    dataUrlFull: `data:${normalizedMime};base64,${dataBase64}`,
    sheetName: raw.sheetName,
    anchorHint: raw.anchorHint
  };
}

async function prepareImagesForVisionWithBudget(rawImages: RawSheetImage[]): Promise<PreparedVisionImage[]> {
  const sliced = rawImages.slice(0, 30);
  const prepared = await Promise.all(sliced.map((img) => prepareImageForVision(img, sliced.length)));
  const totalBase64Len = prepared.reduce((acc, p) => acc + p.dataBase64.length, 0);

  // Si aún excede ~9 MB de base64 total, recomprimir con menor resolución para respetar límite de Gemini (20 MB)
  if (totalBase64Len > 9_000_000 && typeof document !== 'undefined' && typeof Image !== 'undefined') {
    for (const item of prepared) {
      if (item.dataBase64.length < 300_000) continue;
      try {
        const img = await new Promise<HTMLImageElement>((resolve, reject) => {
          const el = new Image();
          el.onload = () => resolve(el);
          el.onerror = () => reject(new Error('err'));
          el.src = item.dataUrlFull;
        });
        const scale = Math.min(1, 960 / Math.max(img.width || 1, img.height || 1));
        const canvas = document.createElement('canvas');
        canvas.width = Math.max(1, Math.round((img.width || 960) * scale));
        canvas.height = Math.max(1, Math.round((img.height || 960) * scale));
        const ctx = canvas.getContext('2d');
        if (ctx) {
          ctx.fillStyle = '#FFFFFF';
          ctx.fillRect(0, 0, canvas.width, canvas.height);
          ctx.drawImage(img, 0, 0, canvas.width, canvas.height);
          const recompressed = canvas.toDataURL('image/jpeg', 0.72);
          item.dataUrlFull = recompressed;
          item.mimeType = 'image/jpeg';
          item.dataBase64 = recompressed.replace(/^data:image\/[a-zA-Z0-9.+-]+;base64,/, '');
        }
      } catch {
        // conservar versión anterior
      }
    }
  }

  return prepared;
}

async function cropImageDataUrlToAvatar(
  fullDataUrl: string,
  box?: { ymin: number; xmin: number; ymax: number; xmax: number },
  allowFullFallback: boolean = false
): Promise<string> {
  if (!fullDataUrl || typeof document === 'undefined' || typeof Image === 'undefined') return '';

  let ymin = box?.ymin ?? 0;
  let xmin = box?.xmin ?? 0;
  let ymax = box?.ymax ?? 0;
  let xmax = box?.xmax ?? 0;

  // Tolerar si las coordenadas llegaron en escala 0..1 en vez de 0..1000
  if (xmax > 0 && ymax > 0 && xmax <= 1 && ymax <= 1) {
    ymin *= 1000;
    xmin *= 1000;
    ymax *= 1000;
    xmax *= 1000;
  }

  const hasValidBox = ymax > ymin && xmax > xmin && xmax - xmin >= 3 && ymax - ymin >= 3;
  if (!hasValidBox && !allowFullFallback) return '';

  try {
    const img = await new Promise<HTMLImageElement>((resolve, reject) => {
      const el = new Image();
      el.onload = () => resolve(el);
      el.onerror = () => reject(new Error('No se pudo cargar imagen para recorte'));
      el.src = fullDataUrl;
    });

    const natW = img.naturalWidth || img.width;
    const natH = img.naturalHeight || img.height;
    if (!natW || !natH) return '';

    if (!hasValidBox) {
      const aspect = Math.max(natW, natH) / Math.max(1, Math.min(natW, natH));
      // Nunca usar una captura ancha/grande de tabla Excel completa como foto de avatar
      if (natW > 650 || natH > 650 || aspect > 2.2) {
        return '';
      }
      ymin = 0;
      xmin = 0;
      ymax = 1000;
      xmax = 1000;
    }

    const boxW = xmax - xmin;
    const boxH = ymax - ymin;
    const padX = Math.round(boxW * 0.05);
    const padY = Math.round(boxH * 0.05);
    const cXmin = Math.max(0, xmin - padX);
    const cYmin = Math.max(0, ymin - padY);
    const cXmax = Math.min(1000, xmax + padX);
    const cYmax = Math.min(1000, ymax + padY);

    const sx = Math.max(0, Math.floor((cXmin / 1000) * natW));
    const sy = Math.max(0, Math.floor((cYmin / 1000) * natH));
    const sw = Math.max(1, Math.min(natW - sx, Math.ceil(((cXmax - cXmin) / 1000) * natW)));
    const sh = Math.max(1, Math.min(natH - sy, Math.ceil(((cYmax - cYmin) / 1000) * natH)));

    const maxDim = 144;
    const scale = Math.min(1, maxDim / Math.max(sw, sh));
    const dw = Math.max(1, Math.round(sw * scale));
    const dh = Math.max(1, Math.round(sh * scale));

    const canvas = document.createElement('canvas');
    canvas.width = dw;
    canvas.height = dh;
    const ctx = canvas.getContext('2d');
    if (!ctx) return '';
    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(0, 0, dw, dh);
    ctx.drawImage(img, sx, sy, sw, sh, 0, 0, dw, dh);

    const out = canvas.toDataURL('image/jpeg', 0.8);
    return out.length <= 58000 ? out : canvas.toDataURL('image/jpeg', 0.6);
  } catch {
    return '';
  }
}

interface VisionSheetContext {
  defaultYear: number;
  defaultMonth: number;
  equivalences: ShiftEquivalence[];
  knownAreas: string[];
  knownDates: string[];
  knownCollaborators?: string[];
  sheetTextPreview?: string[];
}

function buildSheetTextPreview(workbook: XLSX.WorkBook, sheetNames: string[]): string[] {
  const lines: string[] = [];
  for (const sName of sheetNames) {
    const sheet = workbook.Sheets[sName];
    if (!sheet) continue;
    const rawGrid: any[][] = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '', raw: true });
    const fmtGrid: any[][] = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '', raw: false });
    expandSheetMerges(sheet, rawGrid, fmtGrid);
    const sheetCtx = inferSheetDateContext(sName, rawGrid, fmtGrid);

    for (let r = 0; r < rawGrid.length && lines.length < 220; r++) {
      const row = rawGrid[r] || [];
      const taggedCells: string[] = [];
      let lastVal = '';
      for (let c = 0; c < row.length; c++) {
        const rawVal = row[c];
        const fmtVal = fmtGrid[r]?.[c];
        let txt = '';
        if (rawVal instanceof Date && !isNaN(rawVal.getTime())) {
          txt = formatExcelDate(rawVal, sheetCtx.year, sheetCtx.month);
        } else if (typeof rawVal === 'number' && rawVal > 30000 && rawVal < 70000) {
          txt = formatExcelDate(rawVal, sheetCtx.year, sheetCtx.month);
        } else if (typeof rawVal === 'number' && rawVal > 0 && rawVal < 1) {
          txt = formatExcelTimeValue(rawVal, fmtVal, true);
        } else {
          txt = String(fmtVal ?? rawVal ?? '').replace(/\u00A0/g, ' ').replace(/\s+/g, ' ').trim();
        }
        if (!txt) continue;
        if (txt === lastVal) continue;
        lastVal = txt;
        taggedCells.push(`${zeroColToLetters(c)}${r + 1}:${txt}`);
      }
      if (taggedCells.length === 0) continue;
      lines.push(`[${sName} F${r + 1}] ${taggedCells.join(' | ').slice(0, 1200)}`);
    }
  }
  return lines;
}

async function extractTrainingNotesFromSheetImages(
  rawImages: RawSheetImage[],
  context: VisionSheetContext
): Promise<{ notes: TrainingNote[]; warning?: string }> {
  const hasPreview = Boolean(context.sheetTextPreview && context.sheetTextPreview.length > 0);
  if (typeof window === 'undefined' || typeof fetch === 'undefined' || (rawImages.length === 0 && !hasPreview)) {
    return { notes: [] };
  }

  try {
    const prepared = rawImages.length > 0 ? await prepareImagesForVisionWithBudget(rawImages) : [];
    const response = await fetch('/api/excel/extract-sheet-images', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        kind: 'training_notes',
        images: prepared.map((p) => ({
          index: p.index,
          mimeType: p.mimeType,
          dataBase64: p.dataBase64,
          sheetName: p.sheetName,
          anchorHint: p.anchorHint
        })),
        context: {
          defaultYear: context.defaultYear,
          defaultMonth: context.defaultMonth,
          equivalences: context.equivalences.slice(0, 80).map((e) => ({
            codigo: e.codigo,
            horario: e.horario,
            descripcion: e.descripcion
          })),
          knownAreas: context.knownAreas.slice(0, 100),
          knownDates: context.knownDates.slice(0, 60),
          knownCollaborators: (context.knownCollaborators || []).slice(0, 180),
          sheetTextPreview: (context.sheetTextPreview || []).slice(0, 200)
        }
      })
    });

    const data = await response.json();
    if (!response.ok) {
      return {
        notes: [],
        warning: data?.error || 'No se pudieron leer las imágenes de la pestaña Notas adicionales.'
      };
    }

    const notes: TrainingNote[] = Array.isArray(data?.notes) ? data.notes : [];
    return { notes };
  } catch (err: any) {
    return {
      notes: [],
      warning: err?.message || 'Error de conexión al analizar las imágenes de Notas adicionales.'
    };
  }
}

async function extractCoordinatorsFromSheetImages(
  rawImages: RawSheetImage[],
  context: VisionSheetContext
): Promise<{ assignments: CoordinatorAssignment[]; warning?: string }> {
  const hasPreview = Boolean(context.sheetTextPreview && context.sheetTextPreview.length > 0);
  if (typeof window === 'undefined' || typeof fetch === 'undefined' || (rawImages.length === 0 && !hasPreview)) {
    return { assignments: [] };
  }

  try {
    const prepared = rawImages.length > 0 ? await prepareImagesForVisionWithBudget(rawImages) : [];
    const byIndex = new Map<number, PreparedVisionImage>(prepared.map((p) => [p.index, p]));

    const response = await fetch('/api/excel/extract-sheet-images', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        kind: 'coordinators',
        images: prepared.map((p) => ({
          index: p.index,
          mimeType: p.mimeType,
          dataBase64: p.dataBase64,
          sheetName: p.sheetName,
          anchorHint: p.anchorHint
        })),
        context: {
          defaultYear: context.defaultYear,
          defaultMonth: context.defaultMonth,
          equivalences: context.equivalences.slice(0, 80).map((e) => ({
            codigo: e.codigo,
            horario: e.horario,
            descripcion: e.descripcion
          })),
          knownAreas: context.knownAreas.slice(0, 100),
          knownDates: context.knownDates.slice(0, 60),
          knownCollaborators: (context.knownCollaborators || []).slice(0, 180),
          sheetTextPreview: (context.sheetTextPreview || []).slice(0, 200)
        }
      })
    });

    const data = await response.json();
    if (!response.ok) {
      return {
        assignments: [],
        warning: data?.error || 'No se pudieron leer las imágenes de la pestaña Programacion coordinadores.'
      };
    }

    const rawCoords: Array<{
      cedulaTrabajador?: string;
      nombreTrabajador?: string;
      nombre?: string;
      telefono?: string;
      area?: string;
      codigoTurno?: string;
      fecha?: string;
      photoImageIndex?: number;
      photoBox?: { ymin: number; xmin: number; ymax: number; xmax: number };
    }> = Array.isArray(data?.coordinators) ? data.coordinators : [];

    // Contar cuántos coordinadores distintos referencian cada imagen (para permitir recorte completo en retratos dedicados)
    const namesPerImgIdx = new Map<number, Set<string>>();
    for (const c of rawCoords) {
      if (typeof c.photoImageIndex === 'number' && c.photoImageIndex >= 0 && c.nombre) {
        const s = namesPerImgIdx.get(c.photoImageIndex) || new Set<string>();
        s.add(normalizeName(c.nombre));
        namesPerImgIdx.set(c.photoImageIndex, s);
      }
    }

    const cropCache = new Map<string, string>();
    const assignments: CoordinatorAssignment[] = [];

    for (const c of rawCoords) {
      const nombre = (c.nombre || '').trim();
      if (!nombre) continue;

      let fotoUrl: string | undefined;
      if (typeof c.photoImageIndex === 'number' && c.photoImageIndex >= 0) {
        const srcImg =
          byIndex.get(c.photoImageIndex) ||
          (byIndex.size === 1 && c.photoImageIndex === 1 ? byIndex.get(0) : undefined);
        if (srcImg) {
          const usedIdx = srcImg.index;
          const allowFullFallback = (namesPerImgIdx.get(c.photoImageIndex)?.size || 0) <= 1;
          const bx = c.photoBox || { ymin: 0, xmin: 0, ymax: 0, xmax: 0 };
          const cacheKey = `${usedIdx}:${bx.ymin},${bx.xmin},${bx.ymax},${bx.xmax}:${allowFullFallback ? '1' : '0'}`;
          if (cropCache.has(cacheKey)) {
            fotoUrl = cropCache.get(cacheKey) || undefined;
          } else {
            const cropped = await cropImageDataUrlToAvatar(srcImg.dataUrlFull, bx, allowFullFallback);
            cropCache.set(cacheKey, cropped);
            fotoUrl = cropped || undefined;
          }
        }
      }

      assignments.push({
        cedulaTrabajador: c.cedulaTrabajador?.trim() || undefined,
        nombreTrabajador: c.nombreTrabajador?.trim() || undefined,
        fecha: c.fecha?.trim() || undefined,
        codigoTurno: c.codigoTurno?.trim().toUpperCase() || undefined,
        area: c.area?.trim() || undefined,
        nombre,
        telefono: c.telefono?.trim() || undefined,
        fotoUrl
      });
    }

    return { assignments };
  } catch (err: any) {
    return {
      assignments: [],
      warning: err?.message || 'Error de conexión al analizar las imágenes de Programacion coordinadores.'
    };
  }
}

function mergeTrainingNotes(primary: TrainingNote[], secondary: TrainingNote[]): TrainingNote[] {
  const ordered = [...primary, ...secondary].sort((a, b) => {
    const aGeneric = isGenericTrainingPlaceholder(a.capacitacion) ? 1 : 0;
    const bGeneric = isGenericTrainingPlaceholder(b.capacitacion) ? 1 : 0;
    return aGeneric - bGeneric;
  });

  const merged: TrainingNote[] = [];
  const seen = new Set<string>();
  const specificScopeKeys = new Set<string>();

  for (const n of ordered) {
    const scopeKey = [
      n.fecha || '',
      normalizeName(n.nombrePersona || ''),
      cleanCedula(n.cedula || ''),
      (n.codigoTurno || '').toUpperCase()
    ].join('|');

    const isGeneric = isGenericTrainingPlaceholder(n.capacitacion);
    if (isGeneric && (n.nombrePersona || n.cedula) && specificScopeKeys.has(scopeKey)) {
      continue;
    }

    const key = [
      n.fecha || '',
      (n.codigoTurno || '').toUpperCase(),
      (n.horario || '').toLowerCase(),
      normalizeName(n.capacitacion || ''),
      normalizeName(n.nombrePersona || ''),
      cleanCedula(n.cedula || ''),
      normalizeName(n.linea || '')
    ].join('|');
    if (seen.has(key)) continue;
    seen.add(key);

    if (!isGeneric && (n.nombrePersona || n.cedula)) {
      specificScopeKeys.add(scopeKey);
    }
    merged.push(n);
  }
  return merged;
}

function findMatchingCoordinatorProfile<T extends { nombre: string; telefono?: string; fotoUrl?: string }>(
  targetName: string,
  candidates: T[]
): T | undefined {
  const normTarget = normalizeName(targetName);
  if (!normTarget || candidates.length === 0) return undefined;

  const exact = candidates.find((c) => normalizeName(c.nombre) === normTarget);
  if (exact) return exact;

  let bestFuzzy: { item: T; score: number } | null = null;
  for (const c of candidates) {
    const m = areNamesMatching(targetName, c.nombre);
    if (m.match && m.confidence >= 0.78 && (!bestFuzzy || m.confidence > bestFuzzy.score)) {
      bestFuzzy = { item: c, score: m.confidence };
    }
  }
  if (bestFuzzy) return bestFuzzy.item;

  // Coincidencia unívoca por nombre corto o primer nombre + inicial (ej: "Carlos" <-> "Carlos Alberto Mendoza")
  const targetTokens = normTarget.split(' ').filter(Boolean);
  if (targetTokens.length >= 1) {
    const mainTok = targetTokens[0];
    if (mainTok.length >= 3) {
      const matches = candidates.filter((c) => {
        const cTokens = normalizeName(c.nombre).split(' ').filter(Boolean);
        if (cTokens.length === 0) return false;
        if (targetTokens.length === 1) {
          return cTokens.includes(mainTok);
        }
        return targetTokens.every((tt) =>
          cTokens.some((ct) => ct === tt || (tt.length === 1 && ct.startsWith(tt)))
        );
      });
      if (matches.length === 1) return matches[0];
    }
  }
  return undefined;
}

function mergeCoordinatorAssignments(
  textAssignments: CoordinatorAssignment[],
  imageAssignments: CoordinatorAssignment[]
): CoordinatorAssignment[] {
  if (imageAssignments.length === 0) return textAssignments;
  if (textAssignments.length === 0) return imageAssignments;

  // Consolidar directorio de contactos (foto + teléfono) desde las imágenes por nombre
  const dirEntries: Array<{ nombre: string; telefono?: string; fotoUrl?: string }> = [];
  const dirMap = new Map<string, { nombre: string; telefono?: string; fotoUrl?: string }>();
  for (const a of imageAssignments) {
    const nn = normalizeName(a.nombre);
    if (!nn) continue;
    const prev = dirMap.get(nn);
    const updated = {
      nombre: a.nombre,
      telefono: prev?.telefono || a.telefono,
      fotoUrl: prev?.fotoUrl || a.fotoUrl
    };
    dirMap.set(nn, updated);
  }
  dirEntries.push(...dirMap.values());

  // Filtrar entradas puramente de directorio sin área/turno/cédula cuando ya existen asignaciones específicas equivalentes en texto
  const textCandidates = textAssignments.filter((t) => Boolean(t.cedulaTrabajador || t.nombreTrabajador || t.area || t.codigoTurno));
  const filteredImages = imageAssignments.filter((a) => {
    if (a.cedulaTrabajador || a.nombreTrabajador || a.area || a.codigoTurno) return true;
    return !findMatchingCoordinatorProfile(a.nombre, textCandidates);
  });

  // Enriquecer las asignaciones de imagen que falten tel/foto entre sí y desde texto
  const textDirEntries = textAssignments.map((t) => ({ nombre: t.nombre, telefono: t.telefono, fotoUrl: t.fotoUrl }));
  const merged: CoordinatorAssignment[] = filteredImages.map((imgItem) => {
    const tMatch = findMatchingCoordinatorProfile(imgItem.nombre, textDirEntries);
    const isDirEntry =
      imgItem.esDirectorio ||
      Boolean(
        !imgItem.area &&
          !imgItem.codigoTurno &&
          !imgItem.fecha &&
          !imgItem.cedulaTrabajador &&
          !imgItem.nombreTrabajador
      );
    return {
      ...imgItem,
      ...(isDirEntry ? { esDirectorio: true } : {}),
      telefono: imgItem.telefono || tMatch?.telefono,
      fotoUrl: imgItem.fotoUrl || tMatch?.fotoUrl
    };
  });

  const makeAssignmentDedupKey = (a: CoordinatorAssignment) =>
    [
      a.cedulaTrabajador ? canonicalNumericCedulaKey(a.cedulaTrabajador) : '',
      normalizeName(a.nombreTrabajador || ''),
      a.fecha || '',
      (a.codigoTurno || '').toUpperCase(),
      normalizeName(a.area || ''),
      normalizeName(a.nombre)
    ].join('|');

  const hasSpecificImageAssignments = filteredImages.some((a) => Boolean(a.area || a.codigoTurno));
  const seen = new Set(merged.map(makeAssignmentDedupKey));
  for (const a of textAssignments) {
    const isPerWorkerRow = Boolean(a.cedulaTrabajador || a.nombreTrabajador);
    const isIncompleteText = !isPerWorkerRow && !a.esDirectorio && (!a.area || !a.codigoTurno || (!a.telefono && !a.fotoUrl));
    if (hasSpecificImageAssignments && isIncompleteText) {
      const coveredByImg = filteredImages.some((img) => {
        const samePerson = areNamesMatching(img.nombre, a.nombre).match || Boolean(findMatchingCoordinatorProfile(a.nombre, [img]));
        if (!samePerson) return false;
        const areaOk = !a.area || normalizeName(img.area || '') === normalizeName(a.area || '');
        const turnoOk = !a.codigoTurno || normalizeName(img.codigoTurno || '') === normalizeName(a.codigoTurno || '');
        return areaOk && turnoOk;
      });
      if (coveredByImg || (!a.area && !a.codigoTurno)) {
        continue;
      }
    }

    const key = makeAssignmentDedupKey(a);
    if (!seen.has(key)) {
      seen.add(key);
      const imgDir = findMatchingCoordinatorProfile(a.nombre, dirEntries);
      const resolvedName =
        imgDir && normalizeName(a.nombre).split(' ').length === 1 && imgDir.nombre.split(/\s+/).length >= 2
          ? imgDir.nombre
          : a.nombre;
      merged.push({
        ...a,
        nombre: resolvedName,
        telefono: a.telefono || imgDir?.telefono,
        fotoUrl: a.fotoUrl || imgDir?.fotoUrl
      });
    }
  }
  return merged;
}

function normalizeCoordinatorPhotoUrl(
  rawText: string,
  hyperlinkTarget?: string,
  formulaText?: string
): string | undefined {
  const formulaUrl = formulaText?.match(/IMAGE\s*\(\s*"([^"]+)"/i)?.[1];
  const candidates = [hyperlinkTarget || '', formulaUrl || '', rawText || '']
    .map((s) => s.trim())
    .filter(Boolean);

  for (const val of candidates) {
    if (val.startsWith('data:image/')) {
      return val.length <= 58000 ? val : undefined;
    }
    if (/^https?:\/\//i.test(val)) {
      const driveFileMatch = val.match(/drive\.google\.com\/file\/d\/([a-zA-Z0-9_-]+)/i) || val.match(/drive\.google\.com\/open\?id=([a-zA-Z0-9_-]+)/i);
      if (driveFileMatch?.[1]) {
        return `https://drive.google.com/thumbnail?id=${driveFileMatch[1]}&sz=w256`;
      }
      return val.slice(0, 500);
    }
  }
  return undefined;
}

function isSingleShiftTokenLike(val: string, knownEquivCodes?: Set<string>): boolean {
  const clean = val.replace(/\u00A0/g, ' ').replace(/\s+/g, ' ').trim().toUpperCase();
  if (!clean || clean.length > 28) return false;
  if (knownEquivCodes && knownEquivCodes.has(clean)) return true;
  if (
    /^(T\d+|TURNO\s*[A-Z0-9-]+|(?:1ER|2DO|3ER|PRIMER|SEGUNDO|TERCER)\s*TURNO|TURNO\s*(?:DIA|DIURNO|NOCHE|NOCTURNO|TARDE|MA[ÑN]ANA)|DIURNO|NOCTURNO|JORNADA\s*(?:MA[ÑN]ANA|TARDE|NOCHE|DIA|DIURNA|NOCTURNA)|M|T|N|D|DESC|VAC|CAP)$/i.test(
      clean
    )
  ) {
    return true;
  }
  const norm = normalizeName(clean);
  return (
    norm === 'manana' ||
    norm === 'tarde' ||
    norm === 'noche' ||
    norm === 'dia' ||
    norm === 'diurno' ||
    norm === 'nocturno' ||
    norm === 'turno manana' ||
    norm === 'turno tarde' ||
    norm === 'turno noche' ||
    norm === 'turno dia' ||
    norm === 'turno diurno' ||
    norm === 'turno nocturno' ||
    norm === 'primer turno' ||
    norm === 'segundo turno' ||
    norm === 'tercer turno' ||
    norm === '1er turno' ||
    norm === '2do turno' ||
    norm === '3er turno' ||
    norm === 'jornada manana' ||
    norm === 'jornada tarde' ||
    norm === 'jornada noche' ||
    norm === 'jornada dia'
  );
}

function isMultiShiftCodeList(val: string, knownEquivCodes?: Set<string>): boolean {
  const clean = val.replace(/\u00A0/g, ' ').trim().toUpperCase();
  if (!clean || clean.length > 36) return false;
  if (/\d{1,2}[:.]\d{2}/.test(clean) || /\b(?:A\.?\s*M\.?|P\.?\s*M\.?)\b/i.test(clean)) return false;
  const parts = clean.split(/\s*(?:\/|,|\||&|\by\b|-)\s*/i).filter(Boolean);
  if (parts.length < 2) return false;
  return parts.every((p) => isSingleShiftTokenLike(p, knownEquivCodes));
}

function isShiftTokenLike(val: string, knownEquivCodes?: Set<string>): boolean {
  return isSingleShiftTokenLike(val, knownEquivCodes) || isMultiShiftCodeList(val, knownEquivCodes);
}

function extractShiftTokenFromHeader(val: string, knownEquivCodes?: Set<string>): string | null {
  const clean = val.replace(/\u00A0/g, ' ').replace(/\s+/g, ' ').trim().toUpperCase();
  if (!clean) return null;
  if (isShiftTokenLike(clean, knownEquivCodes)) return clean;

  // Descartar fechas numéricas tipo 2026-11-10 o 10/11
  if (/^\d{4}-\d{2}-\d{2}$/.test(clean) || /^\d{1,2}\/\d{1,2}(?:\/\d{2,4})?$/.test(clean)) {
    return null;
  }

  // Si además del token incluye un rango horario explícito (ej. "TURNO 1: 6:00 a. m. - 2:00 p. m.", "T1 (6:00 - 14:00)"), conservar todo para empatar equivalencias de la misma franja
  const hasExplicitTimeRange =
    /\d{1,2}[:.]\d{2}\s*(?:A\.?\s*M\.?|P\.?\s*M\.?)?\s*(?:A|AL|-|–|HASTA)\s*\d{1,2}[:.]\d{2}/i.test(clean) ||
    /\d{1,2}\s*(?:A\.?\s*M\.?|P\.?\s*M\.?)\s*(?:A|AL|-|–|HASTA)\s*\d{1,2}\s*(?:A\.?\s*M\.?|P\.?\s*M\.?)/i.test(clean);
  const hasHourOnlyRange =
    /\(\s*\d{1,2}\s*(?:A|AL|-|–|HASTA)\s*\d{1,2}\s*\)/i.test(clean) ||
    /^\d{1,2}\s*(?:A|AL|-|–|HASTA)\s*\d{1,2}$/i.test(clean);

  // Cabeceras compuestas (incluye saltos de línea): "TURNO T1 (10:00 p.m. - 6:00 a.m.)", "TURNO 2 (2 - 10)"
  const leadParen = clean.match(/^([A-Z0-9\s/-]{1,28}?)\s*(?:\(|-|–|\/|:)\s*(?:\d|TURNO|MA[ÑN]ANA|TARDE|NOCHE|DIA|DIURNO|NOCTURNO|DESCANSO)[\s\S]+$/i);
  if (leadParen && isShiftTokenLike(leadParen[1].trim(), knownEquivCodes)) {
    return hasExplicitTimeRange || hasHourOnlyRange ? clean : leadParen[1].trim().toUpperCase();
  }
  const leadSpaceTime = clean.match(
    /^(T\d+|TURNO\s*[A-Z0-9-]+|(?:1ER|2DO|3ER|PRIMER|SEGUNDO|TERCER)\s*TURNO|TURNO\s*(?:DIA|DIURNO|NOCHE|NOCTURNO|TARDE|MA[ÑN]ANA)|M|T|N)\s+\d{1,2}(?:[:.]\d{2}|\s*(?:A\.?\s*M\.?|P\.?\s*M\.?))/i
  );
  if (leadSpaceTime) {
    return hasExplicitTimeRange || hasHourOnlyRange ? clean : leadSpaceTime[1].trim().toUpperCase();
  }

  // Cabeceras tipo "COORDINADOR T1", "COORDINADOR TURNO 1", "COORDINADOR NOCHE"
  const afterRole = clean.match(/^(?:COORDINADOR|SUPERVISOR|LIDER|RESPONSABLE)\s+(?:DE\s+)?(.+)$/i);
  if (afterRole?.[1]) {
    const nested = extractShiftTokenFromHeader(afterRole[1], knownEquivCodes);
    if (nested) return nested;
  }

  // Cabecera puramente horaria de franja (ej: "6:00 a.m. - 2:00 p.m.", "06:00 - 14:00", "6-2", "2-10", "10-6", "6-14", "14-22")
  const isTimeBandHeader =
    hasExplicitTimeRange ||
    /^(?:FRANJA|HORARIO)?\s*(?:6\s*(?:A|-|–)\s*2|2\s*(?:A|-|–)\s*10|10\s*(?:A|-|–)\s*6|6\s*(?:A|-|–)\s*14|14\s*(?:A|-|–)\s*22|22\s*(?:A|-|–)\s*6)(?:\s*(?:A\.?\s*M\.?|P\.?\s*M\.?|H|HRS?))?$/i.test(clean);
  if (isTimeBandHeader) {
    return clean;
  }

  return null;
}

function isMatrixCheckMarker(val: string): boolean {
  const norm = normalizeName(val);
  return (
    norm === 'x' ||
    norm === 'si' ||
    norm === 'ok' ||
    norm === 'asignado' ||
    val.trim() === '✓' ||
    val.trim() === '✔'
  );
}

function splitTurnoAndAreaFromMatrixCell(
  cellVal: string,
  knownEquivCodes?: Set<string>
): { codigoTurno?: string; areaOverride?: string } {
  const cleaned = cellVal.replace(/\u00A0/g, ' ').trim();
  if (isShiftTokenLike(cleaned, knownEquivCodes)) {
    return { codigoTurno: cleaned.toUpperCase() };
  }
  const parenMatch = cleaned.match(/^(.+?)\s*\(([^)]+)\)$/);
  if (parenMatch) {
    const left = parenMatch[1].trim();
    const right = parenMatch[2].trim();
    if (isShiftTokenLike(left, knownEquivCodes) && !isShiftTokenLike(right, knownEquivCodes)) {
      return { codigoTurno: left.toUpperCase(), areaOverride: right };
    }
    if (isShiftTokenLike(right, knownEquivCodes) && !isShiftTokenLike(left, knownEquivCodes)) {
      return { codigoTurno: right.toUpperCase(), areaOverride: left };
    }
    return { codigoTurno: left.toUpperCase(), areaOverride: right };
  }
  const dashMatch = cleaned.match(/^([A-Z0-9]+)\s+-\s+(.+)$/i);
  if (dashMatch && isSingleShiftTokenLike(dashMatch[1], knownEquivCodes) && !isSingleShiftTokenLike(dashMatch[2], knownEquivCodes)) {
    return { codigoTurno: dashMatch[1].toUpperCase(), areaOverride: dashMatch[2].trim() };
  }
  return { areaOverride: cleaned };
}

function extractPhoneFromCellText(rawCell: string): string | undefined {
  const cleaned = String(rawCell ?? '').replace(/\u00A0/g, ' ').trim();
  if (!cleaned) return undefined;
  const phoneMatch = cleaned.match(/(?:\+?57[\s.-]*)?(?:\(?\d{3}\)?[\s.-]*\d{3}[\s.-]*\d{4}|\b\d{7,12}\b)/);
  if (!phoneMatch) return undefined;
  const digits = phoneMatch[0].replace(/[^\d]/g, '');
  if (digits.length < 7 || digits.length > 13) return undefined;
  return phoneMatch[0].trim();
}

function extractRawPhoneCellString(rawVal: any, fmtVal: any): string {
  if (
    typeof rawVal === 'number' &&
    Number.isFinite(rawVal) &&
    rawVal >= 1_000_000 &&
    Math.abs(rawVal - Math.round(rawVal)) < 0.001
  ) {
    return String(Math.round(rawVal));
  }
  return String(fmtVal ?? rawVal ?? '')
    .replace(/\u00A0/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function extractInlineNameAndPhone(rawCell: string): { nombre: string; telefono?: string } {
  const cleaned = rawCell.replace(/\u00A0/g, ' ').trim();
  const phoneMatch = cleaned.match(/(?:\+?57[\s.-]*)?(?:\(?\d{3}\)?[\s.-]*\d{3}[\s.-]*\d{4}|\b\d{7,12}\b)/);
  if (!phoneMatch) return { nombre: cleaned };
  const digits = phoneMatch[0].replace(/[^\d]/g, '');
  if (digits.length < 7 || digits.length > 13) return { nombre: cleaned };
  const phone = phoneMatch[0].trim();
  const nombre = cleaned
    .replace(phoneMatch[0], '')
    .replace(/[\s()\-·|/:]+$/g, '')
    .replace(/\b(tel|cel|celular|telefono|whatsapp|wpp|contacto)\s*[:.]?/gi, '')
    .replace(/\s+/g, ' ')
    .trim();
  return { nombre: nombre || cleaned, telefono: phone };
}

/**
 * Lee la pestaña "Programacion coordinadores" (admite tabla por filas, matriz por fechas, matriz por turnos,
 * matriz por áreas y directorio de contacto/fotos separado en la misma hoja).
 */
export async function extractCoordinatorAssignmentsFromWorkbook(
  workbook: XLSX.WorkBook,
  dataBuffer: ArrayBuffer,
  defaultYear: number = new Date().getFullYear(),
  defaultMonth: number = new Date().getMonth() + 1,
  knownEquivCodes?: Set<string>
): Promise<CoordinatorAssignment[]> {
  const coordSheets = workbook.SheetNames.filter(isExplicitCoordinatorsSheetName);
  if (coordSheets.length === 0) return [];

  const embeddedImagesBySheet = await extractSheetEmbeddedImages(dataBuffer, coordSheets);
  const extracted: CoordinatorAssignment[] = [];
  const directoryContacts = new Map<string, { displayNombre: string; telefono?: string; fotoUrl?: string }>();

  const registerDirectoryContact = (nombre: string, telefono?: string, fotoUrl?: string) => {
    const cleanName = nombre.replace(/\u00A0/g, ' ').replace(/\s+/g, ' ').trim();
    const nn = normalizeName(cleanName);
    if (!nn) return;
    const prev = directoryContacts.get(nn);
    const betterDisplay =
      prev?.displayNombre && prev.displayNombre.split(/\s+/).length >= cleanName.split(/\s+/).length
        ? prev.displayNombre
        : cleanName;
    directoryContacts.set(nn, {
      displayNombre: betterDisplay,
      telefono: prev?.telefono || telefono || undefined,
      fotoUrl: prev?.fotoUrl || fotoUrl || undefined
    });
  };

  for (const sheetName of coordSheets) {
    const sheet = workbook.Sheets[sheetName];
    if (!sheet) continue;

    const rawGrid: any[][] = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '', raw: true });
    const fmtGrid: any[][] = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '', raw: false });
    if (!rawGrid || rawGrid.length === 0) continue;

    expandSheetMerges(sheet, rawGrid, fmtGrid);
    const sheetImgs = embeddedImagesBySheet.get(sheetName);
    const sheetCtx = inferSheetDateContext(sheetName, rawGrid, fmtGrid, defaultYear, defaultMonth);

    const getCell = (r: number, c: number) =>
      String(fmtGrid[r]?.[c] ?? rawGrid[r]?.[c] ?? '').replace(/\u00A0/g, ' ').trim();

    const getHyperlink = (r: number, c: number): string | undefined => {
      if (c < 0) return undefined;
      const addr = XLSX.utils.encode_cell({ r, c });
      return (sheet[addr] as any)?.l?.Target;
    };

    const getFormula = (r: number, c: number): string | undefined => {
      if (c < 0) return undefined;
      const addr = XLSX.utils.encode_cell({ r, c });
      return (sheet[addr] as any)?.f;
    };

    interface DetectedTable {
      headerRow: number;
      mode: 'dateMatrix' | 'turnoMatrix' | 'areaMatrix' | 'tabular' | 'workerBoss' | 'directory';
      fechaCol: number;
      turnoCol: number;
      horarioCol: number;
      areaCol: number;
      nombreCol: number;
      cedulaCol: number;
      workerNombreCol: number;
      telefonoCol: number;
      fotoCol: number;
      dateColumns: { colIndex: number; dateStr: string }[];
      turnoColumns: { colIndex: number; endColIndex: number; turnoCode: string }[];
      areaColumns: { colIndex: number; areaName: string }[];
    }

    const isLikelyCoordinatorName = (val: string): boolean => {
      const clean = val.replace(/\u00A0/g, ' ').trim();
      if (!clean || clean.length < 3) return false;
      if (isBossPlaceholderText(clean)) return false;
      const norm = normalizeName(clean);
      if (isSingleShiftTokenLike(clean, knownEquivCodes)) return false;
      return /[a-z]/i.test(norm);
    };

    const combineTurnoAndHorario = (turnoStr: string, horarioStr: string): string => {
      const t = turnoStr.trim().toUpperCase();
      const h = horarioStr.trim().toUpperCase();
      if (t && h && t !== h) {
        return `${t} (${h})`;
      }
      return t || h;
    };

    const detectTableAtRow = (r: number): DetectedTable | null => {
      const row = rawGrid[r] || [];
      const fmtRow = fmtGrid[r] || [];
      if (rowContainsNumericCedula(row, fmtRow)) {
        return null;
      }

      let tFecha = -1;
      let tTurno = -1;
      let tHorario = -1;
      let tArea = -1;
      let tCedula = -1;
      let bestCedulaScore = 0;
      const tBossCols: number[] = [];
      const tExplicitWorkerCols: number[] = [];
      const tPlainNombreCols: number[] = [];
      let tTelefono = -1;
      let tFoto = -1;
      const tDateCols: { colIndex: number; dateStr: string }[] = [];
      const tTurnoCols: { colIndex: number; endColIndex: number; turnoCode: string }[] = [];
      const tOtherNamedCols: { colIndex: number; headerText: string }[] = [];
      let repeatedNombreHeaders = 0;

      for (let c = 0; c < row.length; c++) {
        const rawCell = row[c];
        const fmtCell = getCell(r, c);
        const val = normalizeName(fmtCell || String(rawCell ?? ''));
        if (!val) continue;

        const roleWithShiftMatch = fmtCell.match(/^(?:COORDINADOR|COORDINADORA|SUPERVISOR|LIDER|RESPONSABLE)\s+(?:DE\s+)?(.+)$/i);
        const roleShiftTok = roleWithShiftMatch?.[1]
          ? extractShiftTokenFromHeader(roleWithShiftMatch[1], knownEquivCodes)
          : null;

        const cedScore =
          !val.includes('coordinador') && !val.includes('coordinadora') && !val.includes('jefe')
            ? scoreCedulaColumnHeader(val)
            : 0;

        if (
          tFoto === -1 &&
          (/\b(foto|fotografia|imagen|img|pic|photo|avatar|perfil|rostro|carnet)\b/i.test(val) ||
            val.includes('foto') ||
            val.includes('imagen') ||
            val.includes('avatar') ||
            val.includes('fotografia') ||
            val.includes('perfil') ||
            val.includes('rostro'))
        ) {
          tFoto = c;
        } else if (cedScore >= 20 && cedScore > bestCedulaScore) {
          bestCedulaScore = cedScore;
          tCedula = c;
        } else if (
          tTelefono === -1 &&
          (/\b(tel|cel|tlf|telf|fono|wpp|movil|whatsapp|telefono|celular|contacto)\b/i.test(val) ||
            val.includes('telefono') ||
            val.includes('celular') ||
            val.includes('whatsapp') ||
            val.includes('contacto') ||
            val.includes('movil') ||
            val === 'numero')
        ) {
          tTelefono = c;
        } else if (
          tArea === -1 &&
          (/^(?:area|areas|linea|lineas|subarea|seccion|proceso|zona|sector|planta|departamento|depto)(?:\s+(?:de|y|o|asignada|produccion|trabajo|operacion|linea|area)\b.*)?$/i.test(val) ||
            /\b(?:area|linea)\s*(?:y|o|de)?\s*(?:area|linea|produccion)\b/i.test(val))
        ) {
          tArea = c;
        } else if (tFecha === -1 && (val === 'fecha' || val.includes('fecha') || val === 'dia' || val === 'dias')) {
          tFecha = c;
        } else if (tTurno === -1 && (val === 'turno' || val === 'turnos' || val === 'codigo' || val === 'codigo turno' || val === 'cod' || val === 'jornada')) {
          tTurno = c;
        } else if (tHorario === -1 && (val === 'horario' || val === 'franja' || val === 'franja horaria' || val === 'rango horario' || val === 'hora')) {
          tHorario = c;
        } else if (
          !roleShiftTok &&
          (val.includes('coordinador') ||
            val.includes('coordinadora') ||
            val.includes('supervisor') ||
            val.includes('responsable') ||
            val.includes('encargado') ||
            val.includes('lider') ||
            val.includes('jefe') ||
            val.includes('persona a cargo') ||
            val === 'a cargo')
        ) {
          tBossCols.push(c);
          repeatedNombreHeaders++;
        } else if (
          !roleShiftTok &&
          (val.includes('colaborador') ||
            val.includes('trabajador') ||
            val.includes('empleado') ||
            val.includes('operario') ||
            val.includes('funcionario'))
        ) {
          tExplicitWorkerCols.push(c);
        } else if (!roleShiftTok && (val.includes('nombre') || val === 'apellidos' || val.includes('apellidos y nombres'))) {
          tPlainNombreCols.push(c);
          repeatedNombreHeaders++;
        } else {
          // Priorizar franjas cortas explícitas ("6-2", "2-10", "10-6", "T1", "Turno 2") antes de inferir fecha dd-mm
          const explicitShiftBandFirst = /^(?:T\d+|TURNO\b.*|FRANJA\b.*|HORARIO\b.*|6\s*(?:A|-|–)\s*2|2\s*(?:A|-|–)\s*10|10\s*(?:A|-|–)\s*6|6\s*(?:A|-|–)\s*14|14\s*(?:A|-|–)\s*22|22\s*(?:A|-|–)\s*6)$/i.test(
            fmtCell.trim()
          );

          if (!explicitShiftBandFirst) {
            const d1 = isDateLikeHeader(rawCell, sheetCtx.year, sheetCtx.month);
            if (d1.isDate) {
              tDateCols.push({ colIndex: c, dateStr: d1.dateStr });
              continue;
            }
            if (fmtCell) {
              const d2 = isDateLikeHeader(fmtCell, sheetCtx.year, sheetCtx.month);
              if (d2.isDate) {
                tDateCols.push({ colIndex: c, dateStr: d2.dateStr });
                continue;
              }
            }
          }

          const shiftTok = roleShiftTok || extractShiftTokenFromHeader(fmtCell, knownEquivCodes);
          if (shiftTok) {
            const prev = tTurnoCols[tTurnoCols.length - 1];
            if (prev && prev.endColIndex === c - 1 && normalizeName(prev.turnoCode) === normalizeName(shiftTok)) {
              prev.endColIndex = c;
            } else {
              tTurnoCols.push({ colIndex: c, endColIndex: c, turnoCode: shiftTok });
            }
          } else if (
            fmtCell.length >= 2 &&
            fmtCell.length <= 45 &&
            !val.includes('observacion') &&
            !val.includes('comentario') &&
            val !== 'nota' &&
            val !== 'notas' &&
            val !== 'horario' &&
            val !== 'hora' &&
            !val.includes('franja')
          ) {
            tOtherNamedCols.push({ colIndex: c, headerText: fmtCell });
          }
        }
      }

      const tNombre = tBossCols.length > 0 ? tBossCols[0] : (tPlainNombreCols.length > 0 ? tPlainNombreCols[0] : -1);
      const tWorkerNombre =
        tExplicitWorkerCols.length > 0
          ? tExplicitWorkerCols[0]
          : tBossCols.length > 0 && tPlainNombreCols.length > 0
          ? tPlainNombreCols[0]
          : -1;

      // Si hay varias columnas "Coordinador" (cabecera de 2 filas donde la fila anterior tenía T1/T2/T3), delegar a turnoMatrix de fila agrupada
      if (repeatedNombreHeaders >= 2 && r > 0) {
        const groupedTurnos: { colIndex: number; endColIndex: number; turnoCode: string }[] = [];
        for (let c = 0; c < row.length; c++) {
          const subVal = normalizeName(getCell(r, c));
          if (
            subVal.includes('coordinador') ||
            subVal.includes('supervisor') ||
            subVal.includes('nombre') ||
            subVal.includes('lider') ||
            subVal.includes('encargado') ||
            subVal.includes('responsable')
          ) {
            let aboveTok = extractShiftTokenFromHeader(getCell(r - 1, c), knownEquivCodes);
            if (!aboveTok) {
              // Soportar cabeceras agrupadas sin combinar donde T1 está en c-1 o c-2 (ej: [T1 | "" | ""] sobre [Foto | Coord | Tel])
              for (let back = 1; back <= 2 && c - back >= 0; back++) {
                const candidateTxt = getCell(r - 1, c - back);
                if (!candidateTxt) continue;
                const tok = extractShiftTokenFromHeader(candidateTxt, knownEquivCodes);
                if (tok) aboveTok = tok;
                break;
              }
            }
            if (aboveTok) {
              groupedTurnos.push({ colIndex: c, endColIndex: c, turnoCode: aboveTok });
            }
          }
        }
        if (groupedTurnos.length >= 2) {
          let effAreaCol = tArea;
          let effFechaCol = tFecha;
          if (effAreaCol === -1 || effFechaCol === -1) {
            const aboveRow = rawGrid[r - 1] || [];
            for (let c = 0; c < aboveRow.length; c++) {
              const av = normalizeName(getCell(r - 1, c));
              if (!av) continue;
              if (
                effAreaCol === -1 &&
                (av.includes('area') || av.includes('linea') || av.includes('seccion') || av.includes('proceso') || av === 'planta')
              ) {
                effAreaCol = c;
              } else if (effFechaCol === -1 && (av === 'fecha' || av.includes('fecha') || av === 'dia')) {
                effFechaCol = c;
              }
            }
          }
          if (effAreaCol !== -1 || effFechaCol !== -1) {
            return {
              headerRow: r,
              mode: 'turnoMatrix',
              fechaCol: effFechaCol,
              turnoCol: tTurno,
              horarioCol: tHorario,
              areaCol: effAreaCol,
              nombreCol: -1,
              cedulaCol: -1,
              workerNombreCol: -1,
              telefonoCol: tTelefono,
              fotoCol: tFoto,
              dateColumns: [],
              turnoColumns: groupedTurnos,
              areaColumns: []
            };
          }
        }
      }

      if (tTurno === -1 && tHorario !== -1) {
        tTurno = tHorario;
      }

      const isWorkerBossTable =
        tNombre !== -1 &&
        tDateCols.length < 2 &&
        tTurnoCols.length < 2 &&
        (tWorkerNombre !== -1 || (tCedula !== -1 && !isCoordinatorDirectorySheetName(sheetName)));

      if (isWorkerBossTable) {
        return {
          headerRow: r,
          mode: 'workerBoss',
          fechaCol: tFecha,
          turnoCol: tTurno,
          horarioCol: tHorario === tTurno ? -1 : tHorario,
          areaCol: tArea,
          nombreCol: tNombre,
          cedulaCol: tCedula,
          workerNombreCol: tWorkerNombre,
          telefonoCol: tTelefono,
          fotoCol: tFoto,
          dateColumns: [],
          turnoColumns: [],
          areaColumns: []
        };
      }

      if (tDateCols.length >= 2 && (tNombre !== -1 || tArea !== -1 || tTurno !== -1)) {
        return {
          headerRow: r,
          mode: 'dateMatrix',
          fechaCol: tFecha,
          turnoCol: tTurno,
          horarioCol: tHorario === tTurno ? -1 : tHorario,
          areaCol: tArea,
          nombreCol: tNombre,
          cedulaCol: -1,
          workerNombreCol: -1,
          telefonoCol: tTelefono,
          fotoCol: tFoto,
          dateColumns: tDateCols,
          turnoColumns: [],
          areaColumns: []
        };
      }

      if (tTurnoCols.length >= 2 && (tArea !== -1 || tFecha !== -1 || tNombre !== -1)) {
        return {
          headerRow: r,
          mode: 'turnoMatrix',
          fechaCol: tFecha,
          turnoCol: tTurno,
          horarioCol: tHorario === tTurno ? -1 : tHorario,
          areaCol: tArea,
          nombreCol: tNombre,
          cedulaCol: -1,
          workerNombreCol: -1,
          telefonoCol: tTelefono,
          fotoCol: tFoto,
          dateColumns: [],
          turnoColumns: tTurnoCols,
          areaColumns: []
        };
      }

      if (
        tTurnoCols.length === 1 &&
        tArea !== -1 &&
        tNombre === -1 &&
        tOtherNamedCols.length === 0 &&
        !row.some((cell, idx) => Boolean(extractPhoneFromCellText(getCell(r, idx))))
      ) {
        return {
          headerRow: r,
          mode: 'turnoMatrix',
          fechaCol: tFecha,
          turnoCol: tTurno,
          horarioCol: tHorario === tTurno ? -1 : tHorario,
          areaCol: tArea,
          nombreCol: -1,
          cedulaCol: -1,
          workerNombreCol: -1,
          telefonoCol: tTelefono,
          fotoCol: tFoto,
          dateColumns: [],
          turnoColumns: tTurnoCols,
          areaColumns: []
        };
      }

      if (tNombre === -1 && tArea === -1 && (tFecha !== -1 || tTurno !== -1) && tOtherNamedCols.length >= 1) {
        return {
          headerRow: r,
          mode: 'areaMatrix',
          fechaCol: tFecha,
          turnoCol: tTurno,
          horarioCol: tHorario === tTurno ? -1 : tHorario,
          areaCol: -1,
          nombreCol: -1,
          cedulaCol: -1,
          workerNombreCol: -1,
          telefonoCol: tTelefono,
          fotoCol: tFoto,
          dateColumns: [],
          turnoColumns: [],
          areaColumns: tOtherNamedCols.map((o) => ({ colIndex: o.colIndex, areaName: o.headerText }))
        };
      }

      if (tNombre !== -1 && (tFecha !== -1 || tTurno !== -1 || tArea !== -1)) {
        return {
          headerRow: r,
          mode: 'tabular',
          fechaCol: tFecha,
          turnoCol: tTurno,
          horarioCol: tHorario === tTurno ? -1 : tHorario,
          areaCol: tArea,
          nombreCol: tNombre,
          cedulaCol: -1,
          workerNombreCol: -1,
          telefonoCol: tTelefono,
          fotoCol: tFoto,
          dateColumns: [],
          turnoColumns: [],
          areaColumns: []
        };
      }

      if (
        tNombre !== -1 &&
        (tTelefono !== -1 ||
          tFoto !== -1 ||
          tCedula !== -1 ||
          (isCoordinatorDirectorySheetName(sheetName) && (sheetImgs?.anchors.length || 0) > 0))
      ) {
        return {
          headerRow: r,
          mode: 'directory',
          fechaCol: -1,
          turnoCol: -1,
          horarioCol: -1,
          areaCol: -1,
          nombreCol: tNombre,
          cedulaCol: tCedula,
          workerNombreCol: -1,
          telefonoCol: tTelefono,
          fotoCol: tFoto,
          dateColumns: [],
          turnoColumns: [],
          areaColumns: []
        };
      }

      return null;
    };

    const tables: DetectedTable[] = [];
    for (let r = 0; r < rawGrid.length; r++) {
      const detected = detectTableAtRow(r);
      if (detected) {
        tables.push(detected);
      }
    }

    for (let tIdx = 0; tIdx < tables.length; tIdx++) {
      const tbl = tables[tIdx];
      const nextHeaderRow = tIdx + 1 < tables.length ? tables[tIdx + 1].headerRow : rawGrid.length;

      // Auto-detectar columnas sin encabezado de Teléfono o Foto dentro del rango de la tabla
      let autoTelCol = tbl.telefonoCol;
      let autoFotoCol = tbl.fotoCol;
      if (autoTelCol === -1 || autoFotoCol === -1) {
        const usedCols = new Set<number>(
          [
            tbl.fechaCol,
            tbl.turnoCol,
            tbl.horarioCol,
            tbl.areaCol,
            tbl.nombreCol,
            tbl.cedulaCol,
            tbl.workerNombreCol,
            tbl.telefonoCol,
            tbl.fotoCol
          ].filter((c) => c >= 0)
        );
        tbl.dateColumns.forEach((d) => usedCols.add(d.colIndex));
        tbl.turnoColumns.forEach((t) => {
          for (let c = t.colIndex; c <= t.endColIndex; c++) usedCols.add(c);
        });
        tbl.areaColumns.forEach((a) => usedCols.add(a.colIndex));

        const probeEnd = Math.min(nextHeaderRow, tbl.headerRow + 16);
        let maxColProbe = rawGrid[tbl.headerRow]?.length || 0;
        for (let pr = tbl.headerRow + 1; pr < probeEnd; pr++) {
          maxColProbe = Math.max(maxColProbe, rawGrid[pr]?.length || 0);
        }

        let bestTelCol = -1;
        let bestTelHits = 0;
        let bestFotoCol = -1;
        let bestFotoHits = 0;

        for (let pc = 0; pc < maxColProbe; pc++) {
          if (usedCols.has(pc)) continue;
          let telHits = 0;
          let nonEmptyTelCol = 0;
          let fotoHits = 0;
          for (let pr = tbl.headerRow + 1; pr < probeEnd; pr++) {
            const cTxt = getCell(pr, pc);
            if (cTxt) {
              nonEmptyTelCol++;
              if (extractPhoneFromCellText(cTxt)) telHits++;
            }
            if (
              sheetImgs?.byCell.has(`${pr}:${pc}`) ||
              normalizeCoordinatorPhotoUrl(cTxt, getHyperlink(pr, pc), getFormula(pr, pc))
            ) {
              fotoHits++;
            }
          }
          if (autoTelCol === -1 && telHits > bestTelHits && telHits >= Math.max(1, Math.ceil(nonEmptyTelCol * 0.5))) {
            bestTelHits = telHits;
            bestTelCol = pc;
          }
          if (autoFotoCol === -1 && fotoHits > bestFotoHits) {
            bestFotoHits = fotoHits;
            bestFotoCol = pc;
          }
        }
        if (autoTelCol === -1 && bestTelCol !== -1) autoTelCol = bestTelCol;
        if (autoFotoCol === -1 && bestFotoCol !== -1) autoFotoCol = bestFotoCol;
      }

      let lastFecha = '';
      let lastTurno = '';
      let lastArea = '';
      let sawDataRow = false;
      let sawBlankAfterData = false;

      for (let r = tbl.headerRow + 1; r < nextHeaderRow; r++) {
        const row = rawGrid[r] || [];
        const hasAny = row.some((cell, idx) => String(fmtGrid[r]?.[idx] ?? cell ?? '').trim() !== '');
        if (!hasAny) {
          lastFecha = '';
          lastTurno = '';
          lastArea = '';
          if (sawDataRow) sawBlankAfterData = true;
          continue;
        }

        const rawWorkerCedula =
          tbl.cedulaCol !== -1 ? extractCedulaFromExcelCell(rawGrid[r]?.[tbl.cedulaCol], fmtGrid[r]?.[tbl.cedulaCol]) : '';
        const rawWorkerNombre = tbl.workerNombreCol !== -1 ? getCell(r, tbl.workerNombreCol) : '';
        const rowNombre = tbl.nombreCol !== -1 ? getCell(r, tbl.nombreCol) : '';
        const rowArea = tbl.areaCol !== -1 ? getCell(r, tbl.areaCol) : '';
        const rowTurnoRaw = tbl.turnoCol !== -1 ? getCell(r, tbl.turnoCol) : '';
        const rowHorarioRaw = tbl.horarioCol !== -1 ? getCell(r, tbl.horarioCol) : '';
        const rowTurno = combineTurnoAndHorario(rowTurnoRaw, rowHorarioRaw);
        const rowTelRaw = autoTelCol !== -1 ? getCell(r, autoTelCol) : '';
        const rowTel = extractPhoneFromCellText(rowTelRaw) || rowTelRaw;

        if (sawBlankAfterData && tbl.mode !== 'directory' && tbl.mode !== 'workerBoss') {
          const hasSectionBanner = row.some((cell, idx) => {
            const normCell = normalizeName(String(fmtGrid[r]?.[idx] ?? cell ?? ''));
            return /^(directorio|contactos?|equivalencias?|convenciones?|notas?\b|observaciones?\b|capacitaciones?\b)/i.test(normCell);
          });
          if (hasSectionBanner) break;
          if (tbl.mode === 'turnoMatrix' && tbl.areaCol !== -1 && !rowArea && tbl.fechaCol === -1) {
            break;
          }
        }
        sawDataRow = true;

        if (
          normalizeName(rowNombre).includes('total') ||
          normalizeName(rowArea).includes('total') ||
          normalizeName(rawWorkerNombre).includes('total') ||
          normalizeName(rawWorkerCedula).includes('total')
        ) {
          continue;
        }

        let rowFecha = '';
        if (tbl.fechaCol !== -1) {
          const rawFechaVal = rawGrid[r]?.[tbl.fechaCol] || fmtGrid[r]?.[tbl.fechaCol];
          rowFecha = formatExcelDate(rawFechaVal, sheetCtx.year, sheetCtx.month) || formatExcelDate(fmtGrid[r]?.[tbl.fechaCol], sheetCtx.year, sheetCtx.month);
          if (!/^\d{4}-\d{2}-\d{2}$/.test(rowFecha)) {
            const check = isDateLikeHeader(rawFechaVal || fmtGrid[r]?.[tbl.fechaCol], sheetCtx.year, sheetCtx.month);
            rowFecha = check.isDate && /^\d{4}-\d{2}-\d{2}$/.test(check.dateStr) ? check.dateStr : '';
          }
        }

        const textPhoto = autoFotoCol !== -1
          ? normalizeCoordinatorPhotoUrl(getCell(r, autoFotoCol), getHyperlink(r, autoFotoCol), getFormula(r, autoFotoCol))
          : undefined;
        const cellEmbeddedImg = autoFotoCol !== -1
          ? sheetImgs?.byCell.get(`${r}:${autoFotoCol}`)
          : tbl.nombreCol !== -1
          ? sheetImgs?.byCell.get(`${r}:${tbl.nombreCol}`)
          : undefined;
        const rowEmbeddedImg = tbl.mode === 'turnoMatrix' && tbl.turnoColumns.length > 1 ? undefined : sheetImgs?.byRow.get(r);
        const fotoUrl = textPhoto || cellEmbeddedImg || rowEmbeddedImg;

        if (tbl.mode === 'workerBoss') {
          if (rawWorkerCedula || rawWorkerNombre) {
            const { nombre, telefono: inlineTel } = extractInlineNameAndPhone(rowNombre);
            if (!isLikelyCoordinatorName(nombre)) continue;
            const finalTel = rowTel || inlineTel;
            registerDirectoryContact(nombre, finalTel || undefined, fotoUrl);
            extracted.push({
              cedulaTrabajador: rawWorkerCedula || undefined,
              nombreTrabajador: rawWorkerNombre || undefined,
              fecha: rowFecha || undefined,
              codigoTurno: rowTurno || undefined,
              area: rowArea || undefined,
              nombre,
              telefono: finalTel || undefined,
              fotoUrl
            });
          }
          continue;
        }

        if (tbl.mode === 'directory') {
          if (rowNombre) {
            const { nombre, telefono: inlineTel } = extractInlineNameAndPhone(rowNombre);
            const cleanName = isLikelyCoordinatorName(nombre) ? nombre : rowNombre;
            if (isLikelyCoordinatorName(cleanName)) {
              registerDirectoryContact(cleanName, rowTel || inlineTel || undefined, fotoUrl);
            }
          }
          continue;
        }

        if (tbl.mode === 'dateMatrix') {
          if (rowNombre) registerDirectoryContact(rowNombre, rowTel || undefined, fotoUrl);
          for (const dc of tbl.dateColumns) {
            const cellVal = getCell(r, dc.colIndex);
            if (!cellVal) continue;

            if (tbl.nombreCol !== -1 && rowNombre) {
              if (isMatrixCheckMarker(cellVal)) {
                extracted.push({
                  fecha: dc.dateStr,
                  codigoTurno: rowTurno || undefined,
                  area: rowArea || undefined,
                  nombre: rowNombre,
                  telefono: rowTel || undefined,
                  fotoUrl
                });
              } else {
                const { codigoTurno, areaOverride } = splitTurnoAndAreaFromMatrixCell(cellVal, knownEquivCodes);
                if (!codigoTurno && !areaOverride) continue;
                extracted.push({
                  fecha: dc.dateStr,
                  codigoTurno: codigoTurno || rowTurno || undefined,
                  area: areaOverride || rowArea || undefined,
                  nombre: rowNombre,
                  telefono: rowTel || undefined,
                  fotoUrl
                });
              }
            } else if (rowArea || rowTurno) {
              const { nombre, telefono: inlineTel } = extractInlineNameAndPhone(cellVal);
              if (!isLikelyCoordinatorName(nombre)) continue;
              registerDirectoryContact(nombre, rowTel || inlineTel, fotoUrl);
              extracted.push({
                fecha: dc.dateStr,
                codigoTurno: rowTurno || undefined,
                area: rowArea || undefined,
                nombre,
                telefono: rowTel || inlineTel || undefined,
                fotoUrl
              });
            }
          }
          continue;
        }

        if (tbl.mode === 'turnoMatrix') {
          const rowHasShiftEntry = tbl.turnoColumns.some((tc) => {
            for (let sc = tc.colIndex; sc <= tc.endColIndex; sc++) {
              if (getCell(r, sc)) return true;
            }
            return false;
          });
          const effFecha = rowFecha || (lastFecha && (rowArea || rowNombre || rowHasShiftEntry) ? lastFecha : '');
          const effArea = rowArea || (lastArea && (effFecha || rowHasShiftEntry) ? lastArea : '');
          if (rowFecha) lastFecha = rowFecha;
          if (effArea) lastArea = effArea;
          if (rowNombre) registerDirectoryContact(rowNombre, rowTel || undefined, fotoUrl);

          for (let tcIdx = 0; tcIdx < tbl.turnoColumns.length; tcIdx++) {
            const tc = tbl.turnoColumns[tcIdx];
            let valueCol = tc.colIndex;
            let cellVal = getCell(r, tc.colIndex);

            // Si un encabezado estuvo combinado en varias columnas (ej: TURNO 1 en B4:D4 = [Foto | Coord | Tel]), elegir la celda del nombre dentro del bloque
            if (tc.endColIndex > tc.colIndex) {
              let bestVal = '';
              let bestCol = tc.colIndex;
              for (let sc = tc.colIndex; sc <= tc.endColIndex; sc++) {
                const cand = getCell(r, sc);
                if (!cand) continue;
                if (normalizeCoordinatorPhotoUrl(cand, getHyperlink(r, sc), getFormula(r, sc))) continue;
                const { nombre: candName } = extractInlineNameAndPhone(cand);
                if (isLikelyCoordinatorName(candName) && !extractPhoneFromCellText(candName)) {
                  bestVal = cand;
                  bestCol = sc;
                  break;
                }
                if (!bestVal) {
                  bestVal = cand;
                  bestCol = sc;
                }
              }
              cellVal = bestVal;
              valueCol = bestCol;
            }

            if (!cellVal) continue;

            // Resolver teléfono y foto propios del bloque de turno sin invadir columnas que pertenecen al siguiente bloque
            const prevTurnoEnd = tcIdx > 0 ? tbl.turnoColumns[tcIdx - 1].endColIndex : -1;
            const nextTurnoStart = tcIdx + 1 < tbl.turnoColumns.length ? tbl.turnoColumns[tcIdx + 1].colIndex : Number.POSITIVE_INFINITY;
            let adjTel = '';
            let adjFoto: string | undefined;

            const isProtectedBaseCol = (cIdx: number) =>
              cIdx === tbl.areaCol || cIdx === tbl.fechaCol || cIdx === tbl.turnoCol || cIdx === tbl.horarioCol || cIdx === tbl.nombreCol;

            const checkAdjCol = (adjC: number) => {
              if (adjC < 0 || adjC === valueCol || isProtectedBaseCol(adjC)) return;
              const adjHeader = normalizeName(getCell(tbl.headerRow, adjC));
              const adjTxt = getCell(r, adjC);
              if (
                !adjTel &&
                (adjHeader.includes('tel') ||
                  adjHeader.includes('cel') ||
                  adjHeader.includes('whatsapp') ||
                  adjHeader.includes('contacto') ||
                  adjHeader === 'numero' ||
                  (!adjHeader && extractPhoneFromCellText(adjTxt)))
              ) {
                adjTel = extractPhoneFromCellText(adjTxt) || adjTxt;
              }
              if (
                !adjFoto &&
                (adjHeader.includes('foto') ||
                  adjHeader.includes('imagen') ||
                  adjHeader.includes('avatar') ||
                  adjHeader.includes('rostro') ||
                  adjHeader === 'img' ||
                  (!adjHeader && sheetImgs?.byCell.has(`${r}:${adjC}`)))
              ) {
                adjFoto =
                  normalizeCoordinatorPhotoUrl(adjTxt, getHyperlink(r, adjC), getFormula(r, adjC)) ||
                  sheetImgs?.byCell.get(`${r}:${adjC}`);
              }
            };

            if (tc.endColIndex > tc.colIndex) {
              // Bloque explícitamente delimitado por columnas combinadas [tc.colIndex .. tc.endColIndex]
              for (let adjC = tc.colIndex; adjC <= tc.endColIndex; adjC++) {
                checkAdjCol(adjC);
              }
            } else {
              const leftCol = valueCol - 1;
              const leftHeaderNorm = leftCol >= 0 ? normalizeName(getCell(tbl.headerRow, leftCol)) : '';
              if (leftCol > prevTurnoEnd && leftCol >= 0) {
                checkAdjCol(leftCol);
              }
              for (let adjC = valueCol + 1; adjC <= valueCol + 2 && adjC < nextTurnoStart; adjC++) {
                // Evitar leer la columna izquierda del siguiente turno (ej. Foto de T2 en [Foto | Coord T2 | Tel])
                if (tbl.headerRow > 0 && nextTurnoStart < Number.POSITIVE_INFINITY) {
                  const aboveTok = extractShiftTokenFromHeader(getCell(tbl.headerRow - 1, adjC), knownEquivCodes);
                  if (aboveTok && normalizeName(aboveTok) !== normalizeName(tc.turnoCode)) {
                    break;
                  }
                }
                const adjHeaderNorm = normalizeName(getCell(tbl.headerRow, adjC));
                if (
                  nextTurnoStart < Number.POSITIVE_INFINITY &&
                  adjC === nextTurnoStart - 1 &&
                  leftHeaderNorm &&
                  adjHeaderNorm &&
                  adjHeaderNorm === leftHeaderNorm
                ) {
                  break;
                }
                checkAdjCol(adjC);
              }
            }
            const blockTel = adjTel || rowTel;
            const blockFoto = adjFoto || sheetImgs?.byCell.get(`${r}:${valueCol}`) || fotoUrl;

            if (tbl.nombreCol !== -1 && rowNombre && tbl.areaCol === -1) {
              // Matriz donde filas = Coordinadores y columnas = Turnos (celdas contienen el Área/Línea o ✓)
              if (isMatrixCheckMarker(cellVal)) {
                extracted.push({
                  fecha: effFecha || undefined,
                  codigoTurno: tc.turnoCode,
                  area: undefined,
                  nombre: rowNombre,
                  telefono: blockTel || undefined,
                  fotoUrl: blockFoto
                });
              } else {
                const { codigoTurno, areaOverride } = splitTurnoAndAreaFromMatrixCell(cellVal, knownEquivCodes);
                extracted.push({
                  fecha: effFecha || undefined,
                  codigoTurno: codigoTurno || tc.turnoCode,
                  area: areaOverride || cellVal,
                  nombre: rowNombre,
                  telefono: blockTel || undefined,
                  fotoUrl: blockFoto
                });
              }
            } else {
              const { nombre, telefono: inlineTel } = extractInlineNameAndPhone(cellVal);
              if (!isLikelyCoordinatorName(nombre)) continue;
              registerDirectoryContact(nombre, blockTel || inlineTel, blockFoto);
              extracted.push({
                fecha: effFecha || undefined,
                codigoTurno: tc.turnoCode,
                area: effArea || undefined,
                nombre,
                telefono: blockTel || inlineTel || undefined,
                fotoUrl: blockFoto
              });
            }
          }
          continue;
        }

        if (tbl.mode === 'areaMatrix') {
          const effFecha = rowFecha || (lastFecha && rowTurno ? lastFecha : '');
          const effTurno = rowTurno || (lastTurno && rowFecha ? lastTurno : '');
          if (rowFecha) lastFecha = rowFecha;
          if (effTurno) lastTurno = effTurno;

          for (const ac of tbl.areaColumns) {
            const cellVal = getCell(r, ac.colIndex);
            if (!cellVal) continue;
            const { nombre, telefono: inlineTel } = extractInlineNameAndPhone(cellVal);
            if (!isLikelyCoordinatorName(nombre)) continue;
            registerDirectoryContact(nombre, rowTel || inlineTel, fotoUrl);
            extracted.push({
              fecha: effFecha || undefined,
              codigoTurno: effTurno || undefined,
              area: ac.areaName,
              nombre,
              telefono: rowTel || inlineTel || undefined,
              fotoUrl
            });
          }
          continue;
        }

        // MODO TABULAR
        if ((rowArea && lastArea && normalizeName(rowArea) !== normalizeName(lastArea)) || (rowFecha && lastFecha && rowFecha !== lastFecha)) {
          if (!rowTurno) lastTurno = '';
        }
        const effectiveFecha = rowFecha || (rowNombre && lastFecha ? lastFecha : '');
        const effectiveTurno = rowTurno || (rowNombre && lastTurno ? lastTurno : '');
        const effectiveArea = rowArea || (rowNombre && lastArea ? lastArea : '');

        if (rowFecha) lastFecha = rowFecha;
        if (effectiveTurno) lastTurno = effectiveTurno;
        if (effectiveArea) lastArea = effectiveArea;

        if (rowNombre) {
          const { nombre, telefono: inlineTel } = extractInlineNameAndPhone(rowNombre);
          if (!isLikelyCoordinatorName(nombre)) continue;
          const finalTel = rowTel || inlineTel;
          registerDirectoryContact(nombre, finalTel, fotoUrl);
          extracted.push({
            fecha: effectiveFecha || undefined,
            codigoTurno: effectiveTurno || undefined,
            area: effectiveArea || undefined,
            nombre,
            telefono: finalTel || undefined,
            fotoUrl
          });
        }
      }
    }
    // Escáner espacial de tarjetas visuales y bloques de contacto sin cabecera explícita
    const isLikelyPersonCardText = (val: string): boolean => {
      const clean = val.replace(/\u00A0/g, ' ').trim();
      if (!isLikelyCoordinatorName(clean)) return false;
      const norm = normalizeName(clean);
      if (
        /^(coordinador|coordinadora|supervisor|supervisora|lider|responsable|jefe|encargad|area|linea|turno|fecha|telefono|celular|movil|whatsapp|numero|cedula|documento|identificacion|nombre|cargo|foto|imagen|directorio|contacto|programacion|total|observacion|nota)/i.test(
          norm
        ) ||
        /\d{4,}/.test(clean)
      ) {
        return false;
      }
      return clean.split(/\s+/).length <= 5;
    };

    const multiColTableRows = new Set<number>();
    const structuredWorkerBossRows = new Set<number>();
    const structuredHeaderRows = new Set<number>();
    for (let tIdx = 0; tIdx < tables.length; tIdx++) {
      const tbl = tables[tIdx];
      structuredHeaderRows.add(tbl.headerRow);
      const nextHeaderRow = tIdx + 1 < tables.length ? tables[tIdx + 1].headerRow : rawGrid.length;
      if ((tbl.mode === 'turnoMatrix' && tbl.turnoColumns.length > 1) || (tbl.mode === 'areaMatrix' && tbl.areaColumns.length > 1)) {
        for (let mr = tbl.headerRow; mr < nextHeaderRow; mr++) {
          multiColTableRows.add(mr);
        }
      }
      if (tbl.mode === 'workerBoss' || tbl.mode === 'directory') {
        for (let mr = tbl.headerRow; mr < nextHeaderRow; mr++) {
          structuredWorkerBossRows.add(mr);
        }
      }
    }

    // 1) Emparejar cada ancla de imagen con nombres/teléfonos cercanos (para tarjetas de foto + nombre + celular)
    if (sheetImgs && sheetImgs.anchors.length > 0) {
      const contentAnchors = sheetImgs.anchors.filter(
        (anc) => !(anc.fromRow <= 2 && anc.toCol - anc.fromCol >= 4)
      );
      const anchorDist = (anc: { fromRow: number; toRow: number; fromCol: number; toCol: number }, r: number, c: number) => {
        const rDist = r < anc.fromRow ? anc.fromRow - r : r > anc.toRow ? r - anc.toRow : 0;
        const cDist = c < anc.fromCol ? anc.fromCol - c : c > anc.toCol ? c - anc.toCol : 0;
        return rDist + cDist * 3;
      };

      for (let aIdx = 0; aIdx < contentAnchors.length; aIdx++) {
        const anc = contentAnchors[aIdx];
        const inMultiColTable = multiColTableRows.has(anc.fromRow);
        let foundName = '';
        let foundTel: string | undefined;
        let bestNameDist = 999;
        let bestTelDist = 999;

        const rMin = inMultiColTable ? anc.fromRow : Math.max(0, anc.fromRow - 2);
        const rMax = inMultiColTable ? Math.min(rawGrid.length - 1, anc.toRow) : Math.min(rawGrid.length - 1, anc.toRow + 3);
        for (let sr = rMin; sr <= rMax; sr++) {
          const rowLen = rawGrid[sr]?.length || 0;
          const cMin = inMultiColTable ? anc.fromCol : Math.max(0, anc.fromCol - 2);
          const cMax = inMultiColTable ? Math.min(rowLen - 1, anc.toCol + 1) : Math.min(rowLen - 1, anc.toCol + 3);
          for (let sc = cMin; sc <= cMax; sc++) {
            const cellTxt = getCell(sr, sc);
            if (!cellTxt) continue;
            const dist = anchorDist(anc, sr, sc);

            // Evitar robar el nombre/teléfono que pertenece estrictamente a otra tarjeta/foto más cercana
            const ownedByOtherAnchor = contentAnchors.some(
              (other, oIdx) => oIdx !== aIdx && anchorDist(other, sr, sc) < dist
            );
            if (ownedByOtherAnchor) continue;

            const tel = extractPhoneFromCellText(cellTxt);
            if (tel) {
              const { nombre: inlineName } = extractInlineNameAndPhone(cellTxt);
              if (inlineName && inlineName !== cellTxt && isLikelyPersonCardText(inlineName) && dist < bestNameDist) {
                foundName = inlineName;
                bestNameDist = dist;
              }
              if (dist < bestTelDist) {
                foundTel = tel;
                bestTelDist = dist;
              }
              continue;
            }

            if (isLikelyPersonCardText(cellTxt) && dist < bestNameDist) {
              foundName = cellTxt;
              bestNameDist = dist;
            }
          }
        }
        if (foundName) {
          registerDirectoryContact(foundName, foundTel, anc.dataUrl);
        }
      }
    }

    // 2) Escanear celdas con teléfono en toda la hoja para asociar nombre + foto adyacente aunque no haya tabla formal
    const getSafeSingleRowImg = (nr: number, nc: number): string | undefined => {
      if (multiColTableRows.has(nr)) return undefined;
      const rowAnchors =
        sheetImgs?.anchors.filter((a) => a.fromRow <= nr && a.toRow >= nr && !(a.fromRow <= 2 && a.toCol - a.fromCol >= 4)) || [];
      if (rowAnchors.length !== 1) return undefined;
      const only = rowAnchors[0];
      if (nc < only.fromCol - 2 || nc > only.toCol + 2) return undefined;
      return sheetImgs?.byRow.get(nr);
    };

    for (let r = 0; r < rawGrid.length; r++) {
      if (structuredWorkerBossRows.has(r)) continue;
      const rowLen = rawGrid[r]?.length || 0;
      for (let c = 0; c < rowLen; c++) {
        const txt = getCell(r, c);
        if (!txt) continue;
        const tel = extractPhoneFromCellText(txt);
        if (!tel) continue;

        const { nombre: inlineName } = extractInlineNameAndPhone(txt);
        if (inlineName && inlineName !== txt && isLikelyPersonCardText(inlineName)) {
          registerDirectoryContact(inlineName, tel, sheetImgs?.byCell.get(`${r}:${c}`) || getSafeSingleRowImg(r, c));
          continue;
        }

        const neighborOffsets = [
          [r, c - 1],
          [r, c + 1],
          [r - 1, c],
          [r + 1, c],
          [r - 2, c]
        ];
        for (const [nr, nc] of neighborOffsets) {
          if (nr < 0 || nr >= rawGrid.length || nc < 0) continue;
          if (structuredHeaderRows.has(nr) || structuredWorkerBossRows.has(nr)) continue;
          if (multiColTableRows.has(nr) && nr !== r) continue;
          const cand = getCell(nr, nc);
          if (cand && isLikelyPersonCardText(cand)) {
            const singleRowImg = getSafeSingleRowImg(nr, nc);
            const allowAboveCell = !multiColTableRows.has(nr) && nr > 0 && !getCell(nr - 1, nc);
            const nearbyPhoto =
              sheetImgs?.byCell.get(`${nr}:${nc}`) ||
              sheetImgs?.byCell.get(`${r}:${c}`) ||
              (allowAboveCell ? sheetImgs?.byCell.get(`${nr - 1}:${nc}`) : undefined) ||
              sheetImgs?.byCell.get(`${nr}:${nc - 1}`) ||
              (!multiColTableRows.has(nr) ? sheetImgs?.byCell.get(`${nr}:${nc + 1}`) : undefined) ||
              singleRowImg;
            registerDirectoryContact(cand, tel, nearbyPhoto);
            break;
          }
        }
      }
    }
  }

  // Enriquecer teléfono y foto por nombre (exacto, difuso o nombre corto unívoco sin cortocircuitar entradas incompletas)
  for (const item of extracted) {
    registerDirectoryContact(item.nombre, item.telefono, item.fotoUrl);
  }

  const directoryListWithContact = Array.from(directoryContacts.values())
    .filter((val) => Boolean(val.telefono || val.fotoUrl))
    .map((val) => ({
      nombre: val.displayNombre,
      telefono: val.telefono,
      fotoUrl: val.fotoUrl
    }));

  const telDirectoryList = directoryListWithContact.filter((d) => Boolean(d.telefono));
  const fotoDirectoryList = directoryListWithContact.filter((d) => Boolean(d.fotoUrl));

  const enrichedExtracted = extracted.map((item) => {
    const exact = directoryContacts.get(normalizeName(item.nombre));
    const telMatch = !item.telefono && !exact?.telefono
      ? findMatchingCoordinatorProfile(item.nombre, telDirectoryList)
      : undefined;
    const fotoMatch = !item.fotoUrl && !exact?.fotoUrl
      ? findMatchingCoordinatorProfile(item.nombre, fotoDirectoryList)
      : undefined;

    const fullCandidate = telMatch?.nombre || fotoMatch?.nombre || exact?.displayNombre;
    const resolvedName =
      fullCandidate &&
      normalizeName(item.nombre).split(' ').length === 1 &&
      fullCandidate.split(/\s+/).length >= 2
        ? fullCandidate
        : item.nombre;

    return {
      ...item,
      nombre: resolvedName,
      telefono: item.telefono || exact?.telefono || telMatch?.telefono,
      fotoUrl: item.fotoUrl || exact?.fotoUrl || fotoMatch?.fotoUrl
    };
  });

  // Incluir los contactos leídos de hojas tipo directorio ("informacion coordinadores") aunque no tengan columnas de área/turno/fecha
  const coveredNormNames = new Set(
    enrichedExtracted.map((item) => normalizeName(item.nombre)).filter(Boolean)
  );
  for (const [normKey, dir] of directoryContacts.entries()) {
    if (!dir.displayNombre || isBossPlaceholderText(dir.displayNombre)) continue;
    if (!coveredNormNames.has(normKey)) {
      enrichedExtracted.push({
        nombre: dir.displayNombre,
        telefono: dir.telefono,
        fotoUrl: dir.fotoUrl,
        esDirectorio: true
      });
    }
  }

  return enrichedExtracted;
}

/**
 * Extrae las equivalencias de todo el libro Excel, dando prioridad estricta a las hojas
 * nombradas como "Tabla de equivalencias" / "Equivalencias" / "Convenciones".
 */
export function extractEquivalencesDetailed(workbook: XLSX.WorkBook): {
  allEquivalences: ShiftEquivalence[];
  extractedFromFile: ShiftEquivalence[];
} {
  const extractedFromFileMap = new Map<string, ShiftEquivalence>();

  // 1. Si existe una hoja "LEEME", leer las equivalencias EXCLUSIVAMENTE desde "LEEME" (sin mezclar códigos por defecto ni otras hojas)
  const leemeSheets = workbook.SheetNames.filter(isLeemeSheetName);
  if (leemeSheets.length > 0) {
    for (const sheetName of leemeSheets) {
      const sheet = workbook.Sheets[sheetName];
      if (!sheet) continue;
      const found = extractEquivalencesFromSheet(sheet, true);
      for (const eq of found) {
        const key = eq.codigo.trim().toUpperCase();
        if (!extractedFromFileMap.has(key)) {
          extractedFromFileMap.set(key, { ...eq, codigo: key });
        }
      }
    }
    const leemeEquivs = Array.from(extractedFromFileMap.values());
    if (leemeEquivs.length > 0) {
      return {
        allEquivalences: leemeEquivs,
        extractedFromFile: leemeEquivs
      };
    }
  }

  // 2. Si no hay hoja LEEME (o estaba vacía), revisar hojas explícitas de Tabla de Equivalencias (evitando hojas de programación llamadas "Turnos")
  const isPureEquivSheet = (name: string) => {
    if (isLeemeSheetName(name)) return false;
    if (!isExplicitEquivalenceSheetName(name)) return false;
    const sheet = workbook.Sheets[name];
    return sheet ? !sheetLooksLikeWorkerSchedule(sheet) : true;
  };
  const explicitSheets = workbook.SheetNames.filter(isPureEquivSheet);

  for (const sheetName of explicitSheets) {
    const sheet = workbook.Sheets[sheetName];
    if (!sheet) continue;
    const found = extractEquivalencesFromSheet(sheet, true);
    for (const eq of found) {
      const key = eq.codigo.trim().toUpperCase();
      extractedFromFileMap.set(key, { ...eq, codigo: key });
    }
  }

  // 3. Solo si no hubo hojas explícitas con equivalencias, buscar tablas laterales en hojas regulares
  if (extractedFromFileMap.size === 0) {
    const regularSheets = workbook.SheetNames.filter(
      name => !isPureEquivSheet(name) && !isLeemeSheetName(name)
    );
    for (const sheetName of regularSheets) {
      const sheet = workbook.Sheets[sheetName];
      if (!sheet) continue;
      const found = extractEquivalencesFromSheet(sheet, false);
      for (const eq of found) {
        const key = eq.codigo.trim().toUpperCase();
        extractedFromFileMap.set(key, { ...eq, codigo: key });
      }
    }
  }

  const extractedFromFile = Array.from(extractedFromFileMap.values());
  // Si el archivo trajo sus propias equivalencias, devolver SOLO esas (no contaminar con códigos por defecto)
  if (extractedFromFile.length > 0) {
    return {
      allEquivalences: extractedFromFile,
      extractedFromFile
    };
  }

  return {
    allEquivalences: [...DEFAULT_SYSTEM_EQUIVALENCES],
    extractedFromFile: []
  };
}

/**
 * Extrae la tabla de equivalencias de cualquier hoja, tabla lateral o región (compatibilidad)
 */
export function extractEquivalencesFromAnywhere(workbook: XLSX.WorkBook): ShiftEquivalence[] {
  return extractEquivalencesDetailed(workbook).allEquivalences;
}

/**
 * Parsea un archivo Excel enfocado en leer su hoja o tabla de equivalencias.
 */
export async function parseEquivalencesFile(
  dataBuffer: ArrayBuffer
): Promise<{ equivalences: ShiftEquivalence[]; warnings: string[] }> {
  const workbook = XLSX.read(dataBuffer, { type: 'array' });
  const { extractedFromFile } = extractEquivalencesDetailed(workbook);
  if (extractedFromFile.length === 0) {
    throw new Error('No se encontraron códigos ni horarios en la hoja "Tabla de equivalencias". Verifica que tenga columnas como Código, Descripción y Horario (o Hora Inicio / Hora Fin).');
  }
  return { equivalences: extractedFromFile, warnings: [] };
}

/**
 * Parsea el Archivo 1: Maestro de Colaboradores (Cédula + Nombre completo)
 */
export async function parseMasterCollaboratorsFile(
  dataBuffer: ArrayBuffer
): Promise<{ collaborators: Collaborator[]; warnings: string[] }> {
  const workbook = XLSX.read(dataBuffer, { type: 'array' });
  const warnings: string[] = [];
  const collaborators: Collaborator[] = [];
  const collabByCanonicalCedula = new Map<string, Collaborator>();

  const isExplicitMasterSheetName = (name: string): boolean => {
    const n = normalizeSheetTitleForClassifier(name);
    return (
      n.includes('maestro') ||
      n.includes('colaborador') ||
      n.includes('personal') ||
      n.includes('empleado') ||
      n.includes('trabajador') ||
      n.includes('nomina') ||
      n.includes('censo') ||
      n === 'base' ||
      n === 'bd' ||
      n === 'base datos' ||
      n.includes('base personal') ||
      n.includes('base de datos')
    );
  };

  const allEligibleSheets = [...workbook.SheetNames].filter(name => {
    const norm = normalizeName(name);
    if (isLeemeSheetName(name) || isExplicitNotesSheetName(name) || norm.includes('portada')) {
      return false;
    }
    if (isExplicitCoordinatorsSheetName(name)) {
      const sheet = workbook.Sheets[name];
      return sheet ? sheetLooksLikeWorkerSchedule(sheet, true) : false;
    }
    if (isExplicitEquivalenceSheetName(name)) {
      const sheet = workbook.Sheets[name];
      return sheet ? sheetLooksLikeWorkerSchedule(sheet) : false;
    }
    return true;
  });

  const explicitMasterSheets = allEligibleSheets.filter(isExplicitMasterSheetName);
  const sheetsToRead = explicitMasterSheets.length > 0 ? explicitMasterSheets : allEligibleSheets;

  const upsertCollaborator = (incoming: Collaborator) => {
    const key = canonicalNumericCedulaKey(incoming.cedula);
    if (!key) return;
    const existing = collabByCanonicalCedula.get(key);
    if (!existing) {
      collabByCanonicalCedula.set(key, incoming);
      collaborators.push(incoming);
    } else {
      if (!existing.cargoDefault && incoming.cargoDefault) existing.cargoDefault = incoming.cargoDefault;
      if (!existing.funcionesDefault && incoming.funcionesDefault) existing.funcionesDefault = incoming.funcionesDefault;
      if (!existing.jefeDefault?.nombre && incoming.jefeDefault?.nombre) {
        existing.jefeDefault = incoming.jefeDefault;
      } else if (existing.jefeDefault && !existing.jefeDefault.telefono && incoming.jefeDefault?.telefono) {
        existing.jefeDefault = { ...existing.jefeDefault, telefono: incoming.jefeDefault.telefono };
      }
      if (incoming.nombreCompleto.length > existing.nombreCompleto.length) {
        existing.nombreCompleto = incoming.nombreCompleto;
      }
    }
  };

  const detectMasterHeaderAtRow = (grid: any[][], fmtGrid: any[][], r: number, requireStrong: boolean = false) => {
    const row = grid[r] || [];
    const fmtRow = fmtGrid[r] || [];
    if (requireStrong && rowContainsNumericCedula(row, fmtRow)) return null;

    let bestCedulaCol = -1;
    let bestCedulaScore = 0;
    const nameCols: number[] = [];
    const apellidosCols: number[] = [];
    let cargoCol = -1;
    let funcionesCol = -1;
    let jefeCol = -1;
    let jefeTelCol = -1;
    const phoneCandidates: Array<{ col: number; txt: string; explicitBossPhone: boolean }> = [];

    for (let c = 0; c < Math.max(row.length, fmtRow.length); c++) {
      const txt = normalizeHeaderText(fmtRow[c] ?? row[c] ?? '');
      if (!txt) continue;

      const hasPhoneKeyword =
        /\b(tel|cel|tlf|telf|fono|wpp|movil|whatsapp|telefono|celular)\b/i.test(txt) ||
        txt.includes('telefono') ||
        txt.includes('celular') ||
        txt.includes('whatsapp') ||
        (txt.includes('numero') && txt.includes('contacto'));
      const hasBossKeyword =
        txt.includes('jefe') ||
        txt.includes('coordinador') ||
        txt.includes('supervisor') ||
        txt.includes('lider') ||
        txt.includes('encargado') ||
        txt.includes('responsable') ||
        txt.includes('novedad');
      const isWorkerOrEmergencyPhone =
        txt.includes('emergencia') ||
        txt.includes('colaborador') ||
        txt.includes('empleado') ||
        txt.includes('trabajador') ||
        txt.includes('operario');

      const cedScore = scoreCedulaColumnHeader(txt);
      if (cedScore > bestCedulaScore) {
        bestCedulaScore = cedScore;
        bestCedulaCol = c;
      } else if ((txt.includes('apellido') || txt.includes('primer apellido') || txt.includes('segundo apellido')) && !txt.includes('nombre')) {
        apellidosCols.push(c);
      } else if (isPersonColumnHeaderText(txt)) {
        nameCols.push(c);
      } else if (hasPhoneKeyword) {
        if (!isWorkerOrEmergencyPhone || hasBossKeyword) {
          phoneCandidates.push({ col: c, txt, explicitBossPhone: hasBossKeyword });
        }
      } else if (
        jefeCol === -1 &&
        txt.length <= 45 &&
        (txt.includes('jefe') ||
          txt.includes('coordinador') ||
          txt.includes('supervisor') ||
          txt.includes('encargado') ||
          txt.includes('lider') ||
          txt.includes('responsable'))
      ) {
        jefeCol = c;
      } else if (funcionesCol === -1 && (txt.includes('funcion') || txt.includes('actividad') || txt.includes('tarea') || txt === 'labor' || txt === 'labores')) {
        funcionesCol = c;
      } else if (cargoCol === -1 && (txt.includes('cargo') || txt.includes('puesto') || txt.includes('rol') || txt.includes('ocupacion'))) {
        cargoCol = c;
      }
    }

    if (phoneCandidates.length > 0) {
      const explicitBossPhone =
        phoneCandidates.find((p) => p.explicitBossPhone && (p.txt.includes('jefe') || p.txt.includes('coordinador'))) ||
        phoneCandidates.find((p) => p.explicitBossPhone);
      if (explicitBossPhone) {
        jefeTelCol = explicitBossPhone.col;
      } else if (jefeCol !== -1) {
        // Solo usar una columna genérica "TELEFONO"/"CELULAR" si va inmediatamente después de "JEFE ASIGNADO"
        // (evita tomar la columna "TELEFONO" del trabajador si aparece antes del jefe).
        const adjacentBossPhone = phoneCandidates.find((p) => p.col > jefeCol && p.col - jefeCol <= 2);
        if (adjacentBossPhone) {
          jefeTelCol = adjacentBossPhone.col;
        }
      }
    }

    if (requireStrong && (bestCedulaScore < 60 || (nameCols.length === 0 && apellidosCols.length === 0))) {
      return null;
    }

    if (bestCedulaCol !== -1 && (nameCols.length > 0 || apellidosCols.length > 0)) {
      return { headerRow: r, cedulaCol: bestCedulaCol, nameCols, apellidosCols, cargoCol, funcionesCol, jefeCol, jefeTelCol };
    }
    return null;
  };

  for (const sheetName of sheetsToRead) {
    const sheet = workbook.Sheets[sheetName];
    if (!sheet) continue;
    const grid: any[][] = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '', raw: true });
    const fmtGrid: any[][] = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '', raw: false });
    if (!grid || grid.length < 2) continue;
    expandSheetMerges(sheet, grid, fmtGrid);

    let activeHeader: ReturnType<typeof detectMasterHeaderAtRow> = null;
    for (let r = 0; r < Math.min(grid.length, 100); r++) {
      const detected = detectMasterHeaderAtRow(grid, fmtGrid, r, false);
      if (detected) {
        activeHeader = detected;
        break;
      }
    }

    if (activeHeader) {
      for (let r = activeHeader.headerRow + 1; r < grid.length; r++) {
        const stacked = detectMasterHeaderAtRow(grid, fmtGrid, r, true);
        if (stacked) {
          activeHeader = stacked;
          continue;
        }
        const row = grid[r] || [];
        const fmtRow = fmtGrid[r] || [];
        const cleanId = extractCedulaFromExcelCell(row[activeHeader.cedulaCol], fmtRow[activeHeader.cedulaCol]);
        if (!cleanId) continue;

        const nameParts = activeHeader.nameCols
          .map(cIdx => String(fmtRow[cIdx] || row[cIdx] || '').replace(/\u00A0/g, ' ').replace(/\s+/g, ' ').trim())
          .filter(v => !isFormulaErrorOrBlankText(v));
        const apParts = activeHeader.apellidosCols
          .map(cIdx => String(fmtRow[cIdx] || row[cIdx] || '').replace(/\u00A0/g, ' ').replace(/\s+/g, ' ').trim())
          .filter(v => !isFormulaErrorOrBlankText(v));
        const fullName = [...nameParts, ...apParts].join(' ').trim();
        if (!fullName || isPersonColumnHeaderText(normalizeHeaderText(fullName))) continue;

        const rawCargo = activeHeader.cargoCol !== -1 ? String(fmtRow[activeHeader.cargoCol] || row[activeHeader.cargoCol] || '').trim() : '';
        const rawFunciones = activeHeader.funcionesCol !== -1 ? String(fmtRow[activeHeader.funcionesCol] || row[activeHeader.funcionesCol] || '').trim() : '';
        const rawJefe = activeHeader.jefeCol !== -1 ? String(fmtRow[activeHeader.jefeCol] || row[activeHeader.jefeCol] || '').replace(/\u00A0/g, ' ').trim() : '';
        const rawJefeTel = activeHeader.jefeTelCol !== -1 ? extractRawPhoneCellString(row[activeHeader.jefeTelCol], fmtRow[activeHeader.jefeTelCol]) : '';

        let jefeDefault: Collaborator['jefeDefault'];
        if (rawJefe && !isBossPlaceholderText(rawJefe)) {
          const parsedJefe = extractInlineNameAndPhone(rawJefe);
          const colTel = rawJefeTel && !isFormulaErrorOrBlankText(rawJefeTel)
            ? (extractPhoneFromCellText(rawJefeTel) || rawJefeTel)
            : undefined;
          const bossName = parsedJefe.nombre || rawJefe;
          const bossTel = colTel || parsedJefe.telefono;
          if (bossName && !isBossPlaceholderText(bossName)) {
            jefeDefault = {
              nombre: bossName,
              telefono: bossTel || undefined
            };
          }
        }

        upsertCollaborator({
          cedula: cleanId,
          nombreCompleto: fullName,
          cargoDefault: !isFormulaErrorOrBlankText(rawCargo) ? rawCargo : undefined,
          funcionesDefault: !isFormulaErrorOrBlankText(rawFunciones) ? rawFunciones : undefined,
          jefeDefault
        });
      }
    }
  }

  // Fallback posicional en todas las hojas elegibles si las columnas no tenían nombres estándar
  if (collaborators.length === 0 && sheetsToRead.length > 0) {
    for (const sheetName of sheetsToRead) {
      const sheet = workbook.Sheets[sheetName];
      if (!sheet) continue;
      const grid: any[][] = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '', raw: true });
      const fmtGrid: any[][] = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '', raw: false });
      expandSheetMerges(sheet, grid, fmtGrid);
      for (let r = 0; r < grid.length; r++) {
        const row = grid[r] || [];
        const fmtRow = fmtGrid[r] || [];
        const cleanId = extractCedulaFromExcelCell(row[0], fmtRow[0]);
        const fullName = String(fmtRow[1] || row[1] || '').replace(/\u00A0/g, ' ').replace(/\s+/g, ' ').trim();
        if (/^\d{4,15}$/.test(cleanId) && fullName.length >= 3 && !isFormulaErrorOrBlankText(fullName)) {
          const rawCargo = String(fmtRow[2] || row[2] || '').trim();
          upsertCollaborator({
            cedula: cleanId,
            nombreCompleto: fullName,
            cargoDefault: !isFormulaErrorOrBlankText(rawCargo) ? rawCargo : undefined
          });
        }
      }
    }
  }

  if (collaborators.length === 0) {
    throw new Error('No se encontraron registros de colaboradores con cédula y nombre en las hojas del archivo.');
  }

  let finalCollaborators = collaborators;
  if (workbook.SheetNames.some(isExplicitCoordinatorsSheetName)) {
    try {
      const now = new Date();
      const masterCoords = await extractCoordinatorAssignmentsFromWorkbook(
        workbook,
        dataBuffer,
        now.getFullYear(),
        now.getMonth() + 1
      );
      if (masterCoords.length > 0) {
        finalCollaborators = applyCoordinatorAssignmentsToCollaborators(finalCollaborators, masterCoords);
      }
    } catch {
      // Ignorar si la pestaña auxiliar de coordinadores no contiene datos utilizables
    }
  }

  return { collaborators: finalCollaborators, warnings };
}

/**
 * Parsea el Archivo 2: Programación de Turnos (admite filas tabulares y matriz semanal de calendario)
 */
export async function parseScheduleAndEquivalencesFile(
  dataBuffer: ArrayBuffer
): Promise<{
  shifts: ShiftRecord[];
  equivalences: ShiftEquivalence[];
  extractedEquivalences: ShiftEquivalence[];
  trainingNotes: TrainingNote[];
  matchedNotesCount: number;
  coordinatorAssignments: CoordinatorAssignment[];
  matchedCoordinatorsCount: number;
  unknownCodes: string[];
  warnings: string[];
  inferredCollaborators: Collaborator[];
}> {
  const workbook = XLSX.read(dataBuffer, { type: 'array' });
  const warnings: string[] = [];

  // 1. Extraer tabla de equivalencias (dando prioridad a hoja dedicada o tabla lateral)
  const { allEquivalences: equivalences, extractedFromFile: extractedEquivalences } = extractEquivalencesDetailed(workbook);
  const equivMap = new Map<string, ShiftEquivalence>();
  equivalences.forEach(eq => equivMap.set(eq.codigo.toUpperCase(), eq));

  const shifts: ShiftRecord[] = [];
  const unknownCodesSet = new Set<string>();
  const inferredCollaboratorsMap = new Map<string, Collaborator>();
  const inlineCoordAssignments: CoordinatorAssignment[] = [];

  const candidateSheets = workbook.SheetNames.filter(name => {
    const norm = normalizeName(name);
    if (isLeemeSheetName(name) || isExplicitNotesSheetName(name) || norm.includes('portada')) {
      return false;
    }
    if (isExplicitCoordinatorsSheetName(name)) {
      const sheet = workbook.Sheets[name];
      return sheet ? sheetLooksLikeWorkerSchedule(sheet, true) : false;
    }
    if (isExplicitEquivalenceSheetName(name)) {
      const sheet = workbook.Sheets[name];
      return sheet ? sheetLooksLikeWorkerSchedule(sheet) : false;
    }
    return true;
  });

  const sheetsToProcess = candidateSheets.length > 0 ? candidateSheets : workbook.SheetNames;

  for (const sheetName of sheetsToProcess) {
    const sheet = workbook.Sheets[sheetName];
    if (!sheet) continue;
    const grid: any[][] = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '', raw: true });
    const fmtGrid: any[][] = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '', raw: false });
    if (!grid || grid.length < 2) continue;

    expandSheetMerges(sheet, grid, fmtGrid);
    const sheetCtx = inferSheetDateContext(sheetName, grid, fmtGrid);

    const isExplicitCalendarCell = (rawH: any, fmtH: any): boolean => {
      if (rawH instanceof Date && !isNaN(rawH.getTime())) return true;
      if (typeof rawH === 'number' && rawH >= 30000 && rawH < 70000) return true;
      const str = String(fmtH ?? rawH ?? '').replace(/\u00A0/g, ' ').trim();
      return (
        /[\/\-]/.test(str) ||
        /\d+\s*(?:de\s*)?(?:ene|feb|mar|abr|may|jun|jul|ago|sep|oct|nov|dic)/i.test(str) ||
        /\b(?:ene|feb|mar|abr|may|jun|jul|ago|sep|oct|nov|dic)[a-z]*\s*\d{1,2}\b/i.test(str)
      );
    };

    const isWeekdayOnlyCell = (rawH: any, fmtH: any): boolean => {
      const norm = normalizeName(String(fmtH ?? rawH ?? ''));
      return /^(?:lunes|lun|martes|mar|miercoles|mie|jueves|jue|viernes|vie|sabado|sab|domingo|dom)$/.test(norm);
    };

    interface DetectedScheduleHeader {
      headerRow: number;
      dataStartRow: number;
      nameCols: number[];
      apellidosCols: number[];
      cedulaCol: number;
      cargoCol: number;
      funcionesCol: number;
      lineaCol: number;
      jefeCol: number;
      jefeTelCol: number;
      fechaCol: number;
      turnoCol: number;
      horaInicioCol: number;
      horaFinCol: number;
      dateColumns: { colIndex: number; dateStr: string }[];
    }

    const detectScheduleHeaderAtRow = (
      r: number,
      allowWeekdayDateUpgrade: boolean = true,
      requireStrongHeader: boolean = false
    ): DetectedScheduleHeader | null => {
      const row = grid[r] || [];
      const fmtRow = fmtGrid[r] || [];

      // Una fila que ya contiene un número de cédula (5-14 dígitos) es una fila de colaborador, nunca un encabezado
      if (rowContainsNumericCedula(row, fmtRow)) {
        return null;
      }

      const tempNameCols: number[] = [];
      const tempApellidosCols: number[] = [];
      let tempCedulaCol = -1;
      let tempCedulaScore = 0;
      let tempCargoCol = -1;
      let tempFuncionesCol = -1;
      let tempLineaCol = -1;
      let tempJefeCol = -1;
      let tempJefeTelCol = -1;
      let tempFechaCol = -1;
      let tempJornadaCol = -1;
      let tempTurnoCol = -1;
      let tempHoraInicioCol = -1;
      let tempHoraFinCol = -1;
      const tempDateCols: { colIndex: number; dateStr: string; isExplicit: boolean }[] = [];

      const schedPhoneCandidates: Array<{ col: number; val: string; explicitBossPhone: boolean }> = [];

      const totalCols = Math.max(row.length, fmtRow.length);
      for (let c = 0; c < totalCols; c++) {
        const cellRaw = row[c];
        const cellFormatted = fmtRow[c];
        const val = normalizeHeaderText(cellFormatted || cellRaw);
        if (!val) continue;

        const hasPhoneKeyword =
          /\b(tel|cel|tlf|telf|fono|wpp|movil|whatsapp|telefono|celular)\b/i.test(val) ||
          val.includes('telefono') ||
          val.includes('celular') ||
          val.includes('whatsapp') ||
          (val.includes('numero') && val.includes('contacto'));
        const hasBossKeyword =
          val.includes('jefe') ||
          val.includes('coordinador') ||
          val.includes('supervisor') ||
          val.includes('lider') ||
          val.includes('encargado') ||
          val.includes('responsable') ||
          val.includes('novedad');
        const isWorkerOrEmergencyPhone =
          val.includes('emergencia') ||
          val.includes('colaborador') ||
          val.includes('empleado') ||
          val.includes('trabajador') ||
          val.includes('operario');

        const cedScore = scoreCedulaColumnHeader(val);
        if (cedScore > 0 && cedScore > tempCedulaScore) {
          tempCedulaScore = cedScore;
          tempCedulaCol = c;
        } else if ((val.includes('apellido') || val.includes('primer apellido') || val.includes('segundo apellido')) && !val.includes('nombre')) {
          tempApellidosCols.push(c);
        } else if (isPersonColumnHeaderText(val)) {
          tempNameCols.push(c);
        } else if (val.length <= 45 && hasPhoneKeyword) {
          if (!isWorkerOrEmergencyPhone || hasBossKeyword) {
            schedPhoneCandidates.push({ col: c, val, explicitBossPhone: hasBossKeyword });
          }
        } else if (
          tempJefeCol === -1 &&
          val.length <= 45 &&
          (val.includes('jefe') ||
            val.includes('coordinador') ||
            val.includes('supervisor') ||
            val.includes('encargado') ||
            val.includes('lider') ||
            val.includes('responsable'))
        ) {
          tempJefeCol = c;
        } else if (tempFuncionesCol === -1 && val.length <= 36 && (val.includes('funcion') || val.includes('actividad') || val.includes('tarea') || val.includes('responsabilidad') || val === 'labor' || val === 'labores')) {
          tempFuncionesCol = c;
        } else if (tempCargoCol === -1 && val.length <= 36 && (val.includes('cargo') || val.includes('puesto') || val.includes('rol') || val.includes('ocupacion'))) {
          tempCargoCol = c;
        } else if (
          tempLineaCol === -1 &&
          val.length <= 42 &&
          (val.includes('linea') ||
            val.includes('area') ||
            val.includes('seccion') ||
            val.includes('proceso') ||
            val.includes('planta') ||
            val.includes('sector') ||
            val.includes('zona') ||
            val.includes('departamento') ||
            val === 'depto' ||
            val.includes('subarea') ||
            val.includes('celula') ||
            val.includes('ubicacion') ||
            val.includes('frente') ||
            val.includes('centro'))
        ) {
          tempLineaCol = c;
        } else if (
          tempFechaCol === -1 &&
          (val === 'fecha' ||
            val === 'fechas' ||
            val === 'dia' ||
            val === 'dias' ||
            (val.includes('fecha') && !val.includes('nacimiento') && !val.includes('ingreso') && !val.includes('nac')))
        ) {
          tempFechaCol = c;
        } else if (
          tempHoraInicioCol === -1 &&
          (val === 'hora inicio' ||
            val === 'hora entrada' ||
            val === 'hora inicial' ||
            val === 'hora de inicio' ||
            val === 'hora de entrada' ||
            val === 'entrada')
        ) {
          tempHoraInicioCol = c;
        } else if (
          tempHoraFinCol === -1 &&
          (val === 'hora fin' ||
            val === 'hora salida' ||
            val === 'hora final' ||
            val === 'hora de fin' ||
            val === 'hora de salida' ||
            val === 'salida')
        ) {
          tempHoraFinCol = c;
        } else if (
          tempTurnoCol === -1 &&
          (val === 'turno' ||
            val === 'turnos' ||
            val === 'codigo' ||
            val === 'cod' ||
            val === 'horario' ||
            val === 'horarios' ||
            val === 'hora' ||
            val === 'horas' ||
            val === 'franja' ||
            val === 'franja horaria' ||
            val === 'programacion' ||
            val === 'shift' ||
            val.includes('codigo turno') ||
            val.includes('codigo de turno') ||
            val.includes('cod turno') ||
            val.includes('turno programado') ||
            val.includes('turno asignado') ||
            val.includes('turno laboral') ||
            val.includes('turno horario') ||
            val.includes('horario turno') ||
            val.includes('horario asignado') ||
            val.includes('horario laboral') ||
            val.includes('horario de trabajo') ||
            val.includes('programacion turno') ||
            val.includes('programacion de turno') ||
            (val.includes('horario') && !val.includes('jefe') && !val.includes('coordinador')))
        ) {
          tempTurnoCol = c;
        } else if (tempJornadaCol === -1 && (val === 'jornada' || val === 'jornada laboral')) {
          tempJornadaCol = c;
        } else {
          const dateCheck = isDateLikeHeader(cellRaw, sheetCtx.year, sheetCtx.month);
          if (dateCheck.isDate) {
            tempDateCols.push({
              colIndex: c,
              dateStr: dateCheck.dateStr,
              isExplicit: isExplicitCalendarCell(cellRaw, cellFormatted) || isWeekdayOnlyCell(cellRaw, cellFormatted)
            });
          } else if (cellFormatted && cellFormatted !== cellRaw) {
            const fmtDateCheck = isDateLikeHeader(cellFormatted, sheetCtx.year, sheetCtx.month);
            if (fmtDateCheck.isDate) {
              tempDateCols.push({
                colIndex: c,
                dateStr: fmtDateCheck.dateStr,
                isExplicit: isExplicitCalendarCell(cellRaw, cellFormatted) || isWeekdayOnlyCell(cellRaw, cellFormatted)
              });
            }
          }
        }
      }

      if (schedPhoneCandidates.length > 0) {
        const explicitSchedBossPhone =
          schedPhoneCandidates.find((p) => p.explicitBossPhone && (p.val.includes('jefe') || p.val.includes('coordinador'))) ||
          schedPhoneCandidates.find((p) => p.explicitBossPhone);
        if (explicitSchedBossPhone) {
          tempJefeTelCol = explicitSchedBossPhone.col;
        } else if (tempJefeCol !== -1) {
          const adjSchedBossPhone = schedPhoneCandidates.find((p) => p.col > tempJefeCol && p.col - tempJefeCol <= 2);
          if (adjSchedBossPhone) {
            tempJefeTelCol = adjSchedBossPhone.col;
          }
        }
      }

      // Si no hay columna de nombre explícita pero sí una columna titulada "Líder" / "Líder de preparación", usarla como columna de persona
      if (tempNameCols.length === 0 && tempApellidosCols.length === 0 && tempJefeCol !== -1) {
        const leaderHeaderText = normalizeHeaderText(fmtRow[tempJefeCol] || row[tempJefeCol] || '');
        const isSubjectLeaderCol =
          /\blider/.test(leaderHeaderText) &&
          !/(?:jefe|coordinador|supervisor|encargado|responsable|asignad)/.test(leaderHeaderText);
        if (isSubjectLeaderCol) {
          tempNameCols.push(tempJefeCol);
          tempJefeCol = -1;
        }
      }

      // Verificar si un encabezado débil ("ID" o "COD") realmente contiene consecutivos cortos (1,2,3...) mientras no hay otra cédula
      if (tempCedulaCol !== -1 && tempCedulaScore <= 20) {
        let validIdCount = 0;
        let shortSeqCount = 0;
        for (let pr = r + 1; pr < Math.min(grid.length, r + 8); pr++) {
          const rawProbe = grid[pr]?.[tempCedulaCol];
          const fmtProbe = fmtGrid[pr]?.[tempCedulaCol];
          const cVal = cleanCedula(rawProbe !== '' && rawProbe !== undefined ? rawProbe : fmtProbe);
          if (/^\d{5,14}$/.test(cVal)) validIdCount++;
          else if (/^\d{1,3}$/.test(cVal)) shortSeqCount++;
        }
        if (validIdCount === 0 && shortSeqCount >= 2) {
          tempCedulaCol = -1;
          tempCedulaScore = 0;
        }
      }

      if (tempJornadaCol !== -1) {
        if (tempFechaCol === -1 && tempTurnoCol !== -1) tempFechaCol = tempJornadaCol;
        else if (tempTurnoCol === -1) tempTurnoCol = tempJornadaCol;
      }

      // Evitar que una tabla lateral de equivalencias (CODIGO | DESCRIPCION | HORARIO) en la misma fila bloquee el modo matriz semanal
      if (tempTurnoCol !== -1 && tempFechaCol === -1) {
        let hasEquivNeighborToRight = false;
        for (let ec = tempTurnoCol + 1; ec <= Math.min(row.length - 1, tempTurnoCol + 4); ec++) {
          const ev = normalizeHeaderText(fmtRow[ec] || row[ec] || '');
          if (
            ev.includes('horario') ||
            ev.includes('descripcion') ||
            ev.includes('hora inicio') ||
            ev.includes('hora entrada') ||
            ev === 'inicio'
          ) {
            hasEquivNeighborToRight = true;
            break;
          }
        }
        const hasBlankColBeforeTurno =
          tempTurnoCol > 0 && !String(fmtRow[tempTurnoCol - 1] || row[tempTurnoCol - 1] || '').trim();
        let nextRowDateCountLeft = 0;
        let nextRowDateCountAll = 0;
        if (r + 1 < grid.length && !rowContainsNumericCedula(grid[r + 1], fmtGrid[r + 1])) {
          const nextLen = (grid[r + 1] || []).length;
          for (let nc = 0; nc < nextLen; nc++) {
            const dChk =
              isDateLikeHeader(grid[r + 1]?.[nc], sheetCtx.year, sheetCtx.month).isDate ||
              isDateLikeHeader(fmtGrid[r + 1]?.[nc], sheetCtx.year, sheetCtx.month).isDate;
            if (dChk) {
              nextRowDateCountAll++;
              if (nc < tempTurnoCol) nextRowDateCountLeft++;
            }
          }
        }
        // También despejar si "TURNOS" / "PROGRAMACION" en fila r es un título combinado encima de >= 2 fechas reales en fila r+1
        const isGroupBannerAboveDates = tempDateCols.length === 0 && nextRowDateCountAll >= 2;
        if (
          isGroupBannerAboveDates ||
          (hasEquivNeighborToRight && (tempDateCols.length >= 2 || hasBlankColBeforeTurno || nextRowDateCountLeft >= 2))
        ) {
          tempTurnoCol = -1;
        }
      }

      let dataStartRow = r + 1;

      // Soportar encabezados de 2 filas (ej: fila r tiene LUNES, MARTES... o NOMBRE, y fila r+1 tiene 07/12/2026, 08/12/2026...)
      if (
        allowWeekdayDateUpgrade &&
        (tempNameCols.length > 0 || tempCedulaCol !== -1 || tempApellidosCols.length > 0) &&
        tempFechaCol === -1 &&
        tempTurnoCol === -1
      ) {
        const allWeekdayOnly =
          tempDateCols.length > 0 &&
          tempDateCols.every((dc) => isWeekdayOnlyCell(grid[r]?.[dc.colIndex], fmtGrid[r]?.[dc.colIndex]));

        const extractRowDateCols = (probeRowIdx: number) => {
          const cols: { colIndex: number; dateStr: string; isExplicit: boolean }[] = [];
          const pRow = grid[probeRowIdx] || [];
          for (let c = 0; c < pRow.length; c++) {
            if (
              tempNameCols.includes(c) ||
              tempApellidosCols.includes(c) ||
              c === tempCedulaCol ||
              c === tempCargoCol ||
              c === tempFuncionesCol ||
              c === tempLineaCol ||
              c === tempJefeCol ||
              c === tempJefeTelCol
            ) {
              continue;
            }
            const rawC = pRow[c];
            const fmtC = fmtGrid[probeRowIdx]?.[c];
            const chk1 = isDateLikeHeader(rawC, sheetCtx.year, sheetCtx.month);
            if (chk1.isDate) {
              cols.push({ colIndex: c, dateStr: chk1.dateStr, isExplicit: isExplicitCalendarCell(rawC, fmtC) });
            } else if (fmtC && fmtC !== rawC) {
              const chk2 = isDateLikeHeader(fmtC, sheetCtx.year, sheetCtx.month);
              if (chk2.isDate) {
                cols.push({ colIndex: c, dateStr: chk2.dateStr, isExplicit: isExplicitCalendarCell(rawC, fmtC) });
              }
            }
          }
          return cols;
        };

        if (r + 1 < grid.length) {
          const nextRowHasCedula = rowContainsNumericCedula(grid[r + 1], fmtGrid[r + 1]);
          const buildRowPersonText = (rowIdx: number) => {
            const parts: string[] = [];
            for (const nc of tempNameCols) {
              parts.push(String(fmtGrid[rowIdx]?.[nc] || grid[rowIdx]?.[nc] || ''));
            }
            for (const apCol of tempApellidosCols) {
              parts.push(String(fmtGrid[rowIdx]?.[apCol] || grid[rowIdx]?.[apCol] || ''));
            }
            return normalizeHeaderText(parts.join(' '));
          };
          const rowNameNorm = buildRowPersonText(r);
          const nextNameNorm = buildRowPersonText(r + 1);
          const nextNameIsSubHeaderOrSame =
            !nextNameNorm ||
            nextNameNorm === rowNameNorm ||
            isPersonColumnHeaderText(nextNameNorm) ||
            nextNameNorm.includes('apellido');

          if (!nextRowHasCedula && nextNameIsSubHeaderOrSame) {
            const nextCols = extractRowDateCols(r + 1);
            const hasCollapsedSingleDateBanner =
              tempDateCols.length >= 2 && new Set(tempDateCols.map((d) => d.dateStr)).size <= 1;
            const nextDistinctDates = new Set(nextCols.map((nc) => nc.dateStr)).size;
            const nextLooksLikeSubHeader =
              nextCols.length >= 2 &&
              (tempDateCols.length <= 1 ||
                (hasCollapsedSingleDateBanner && nextDistinctDates >= 2) ||
                (allWeekdayOnly && nextCols.some((nc) => nc.isExplicit || /^\d{1,2}$/.test(String(fmtGrid[r + 1]?.[nc.colIndex] || grid[r + 1]?.[nc.colIndex] || '').trim()))) ||
                (tempNameCols.length > 0 && nextNameNorm && nextNameNorm === rowNameNorm));

            if (nextLooksLikeSubHeader) {
              tempDateCols.length = 0;
              nextCols.forEach((nc) => tempDateCols.push({ colIndex: nc.colIndex, dateStr: nc.dateStr, isExplicit: nc.isExplicit }));
              dataStartRow = r + 2;
            }
          }
        }

        if (!requireStrongHeader && dataStartRow === r + 1 && (allWeekdayOnly || tempDateCols.length === 0) && r > 0) {
          const prevCols = extractRowDateCols(r - 1);
          if (prevCols.length >= 2 && prevCols.some((pc) => pc.isExplicit)) {
            tempDateCols.length = 0;
            prevCols.forEach((pc) => tempDateCols.push({ colIndex: pc.colIndex, dateStr: pc.dateStr, isExplicit: pc.isExplicit }));
          }
        }
      }

      // Al detectar tablas apiladas debajo de datos existentes, exigir señales claras de cabecera (después de resolver encabezados de 2 filas)
      if (requireStrongHeader) {
        const explicitDateCount = tempDateCols.filter(d => d.isExplicit).length;
        const hasExplicitDateHeaders = explicitDateCount >= 2;
        const hasTruePersonHeaderLabel =
          tempApellidosCols.length > 0 ||
          tempNameCols.some((colIdx) => {
            const h = normalizeHeaderText(fmtRow[colIdx] || row[colIdx] || '');
            return (
              h.includes('nombre') ||
              h.includes('colaborador') ||
              h.includes('empleado') ||
              h.includes('trabajador') ||
              h.includes('funcionario') ||
              h.includes('asociado') ||
              /\blider/.test(h)
            );
          });
        const hasMatrixWithNamedPerson = hasTruePersonHeaderLabel && explicitDateCount >= 2;
        const hasKeywordCol = tempCedulaScore >= 60 || tempFechaCol !== -1 || tempTurnoCol !== -1 || tempHoraInicioCol !== -1;
        if ((!hasKeywordCol && !hasExplicitDateHeaders && !hasMatrixWithNamedPerson) || (!hasTruePersonHeaderLabel && tempCedulaScore < 60)) {
          return null;
        }
      }

      const hasUnambiguousSingleDateCol =
        tempDateCols.length === 1 &&
        tempFechaCol === -1 &&
        tempTurnoCol === -1 &&
        (() => {
          const colIdx = tempDateCols[0].colIndex;
          const rCheck = dataStartRow - 1;
          return isExplicitCalendarCell(grid[rCheck]?.[colIdx], fmtGrid[rCheck]?.[colIdx]);
        })();

      const hasTabularScheduleCols =
        tempFechaCol !== -1 || tempTurnoCol !== -1 || (tempHoraInicioCol !== -1 && tempHoraFinCol !== -1);

      if (
        (tempNameCols.length > 0 || tempCedulaCol !== -1 || tempApellidosCols.length > 0) &&
        (hasTabularScheduleCols || tempDateCols.length >= 2 || hasUnambiguousSingleDateCol)
      ) {
        return {
          headerRow: r,
          dataStartRow,
          nameCols: tempNameCols,
          apellidosCols: tempApellidosCols,
          cedulaCol: tempCedulaCol,
          cargoCol: tempCargoCol,
          funcionesCol: tempFuncionesCol,
          lineaCol: tempLineaCol,
          jefeCol: tempJefeCol,
          jefeTelCol: tempJefeTelCol,
          fechaCol: tempFechaCol,
          turnoCol: tempTurnoCol,
          horaInicioCol: tempHoraInicioCol,
          horaFinCol: tempHoraFinCol,
          dateColumns: tempDateCols.map(({ colIndex, dateStr }) => ({ colIndex, dateStr }))
        };
      }
      return null;
    };

    let activeHeader: DetectedScheduleHeader | null = null;
    for (let r = 0; r < Math.min(grid.length, 100); r++) {
      const detected = detectScheduleHeaderAtRow(r, true, false);
      if (detected) {
        activeHeader = detected;
        break;
      }
    }

    // Si la hoja no tiene columnas de programación reconocibles (p. ej. es solo una hoja Maestro de cédula + nombre), omitirla sin fallar
    if (!activeHeader) {
      const firstRowVals = (grid[0] || []).map(v => normalizeHeaderText(v)).join(' ');
      const looksLikeSchedulePositional = firstRowVals.includes('turno') || firstRowVals.includes('linea') || firstRowVals.includes('fecha');
      if (!looksLikeSchedulePositional && sheetsToProcess.length > 1) {
        continue;
      }
      activeHeader = {
        headerRow: 0,
        dataStartRow: 1,
        nameCols: [0],
        apellidosCols: [],
        cedulaCol: -1,
        cargoCol: 1,
        funcionesCol: -1,
        lineaCol: 2,
        jefeCol: -1,
        jefeTelCol: -1,
        fechaCol: 3,
        turnoCol: 4,
        horaInicioCol: -1,
        horaFinCol: -1,
        dateColumns: []
      };
    }

    const defaultLineaFromSheet =
      !isGenericShiftLine(sheetName) &&
      (candidateSheets.length > 1 ||
        isPreparationAreaText(sheetName) ||
        /\b(?:linea|envasado|empaque|mezclas|planta)\b/.test(normalizeName(sheetName)))
        ? sheetName
        : 'Línea de Producción';
    let currentSectionLinea = '';
    let lastTabularFecha = '';
    let lastTabularLinea = '';
    let lastTabularJefe = '';
    let lastTabularJefeTel = '';

    const resolveRowBossInfo = (
      jefeColIdx: number,
      jefeTelColIdx: number,
      rowArr: any[],
      fmtArr: any[],
      allowForwardFill: boolean
    ): { coordinador?: CoordinatorInfo; jefeDefault?: Collaborator['jefeDefault'] } => {
      const rawJefeCell = jefeColIdx !== -1 ? String(fmtArr[jefeColIdx] ?? rowArr[jefeColIdx] ?? '').replace(/\u00A0/g, ' ').replace(/\s+/g, ' ').trim() : '';
      const rawJefeTelCell = jefeTelColIdx !== -1 ? extractRawPhoneCellString(rowArr[jefeTelColIdx], fmtArr[jefeTelColIdx]) : '';

      const cleanJefeCell = !isBossPlaceholderText(rawJefeCell) ? rawJefeCell : '';
      const cleanTelCell = !isFormulaErrorOrBlankText(rawJefeTelCell) ? (extractPhoneFromCellText(rawJefeTelCell) || rawJefeTelCell) : '';

      let bossName = '';
      let bossTel = cleanTelCell;
      if (cleanJefeCell) {
        const parsed = extractInlineNameAndPhone(cleanJefeCell);
        const candidateName = parsed.nombre || cleanJefeCell;
        if (candidateName && !isBossPlaceholderText(candidateName)) {
          bossName = candidateName;
          if (!bossTel && parsed.telefono) bossTel = parsed.telefono;
        }
      }

      if (allowForwardFill) {
        if (bossName) {
          lastTabularJefe = bossName;
          lastTabularJefeTel = bossTel;
        } else if (rawJefeCell && isBossPlaceholderText(rawJefeCell)) {
          lastTabularJefe = '';
          lastTabularJefeTel = '';
        } else if (lastTabularJefe) {
          bossName = lastTabularJefe;
          if (!bossTel) bossTel = lastTabularJefeTel;
        }
      }

      if (!bossName) return {};
      return {
        coordinador: {
          id: buildCoordinatorId(bossName),
          nombre: bossName,
          telefono: bossTel || undefined
        },
        jefeDefault: {
          nombre: bossName,
          telefono: bossTel || undefined
        }
      };
    };

    for (let r = activeHeader.dataStartRow; r < grid.length; r++) {
      // Detectar tablas apiladas dentro de la misma hoja (p. ej. Semana 2 o Línea 2 con nuevos encabezados y fechas)
      if (r >= activeHeader.dataStartRow) {
        const nextHeader = detectScheduleHeaderAtRow(r, true, true);
        if (nextHeader) {
          activeHeader = nextHeader;
          currentSectionLinea = '';
          lastTabularFecha = '';
          lastTabularLinea = '';
          lastTabularJefe = '';
          lastTabularJefeTel = '';
          r = nextHeader.dataStartRow - 1;
          continue;
        }
      }

      const row = grid[r] || [];
      const fmtRow = fmtGrid[r] || [];
      const {
        nameCols,
        apellidosCols,
        cedulaCol,
        cargoCol,
        funcionesCol,
        lineaCol,
        jefeCol,
        jefeTelCol,
        fechaCol,
        turnoCol,
        horaInicioCol,
        horaFinCol,
        dateColumns
      } = activeHeader;

      const nameParts = nameCols
        .map(cIdx => String(fmtRow[cIdx] || row[cIdx] || '').replace(/\u00A0/g, ' ').replace(/\s+/g, ' ').trim())
        .filter(v => !isFormulaErrorOrBlankText(v));
      const apParts = apellidosCols
        .map(cIdx => String(fmtRow[cIdx] || row[cIdx] || '').replace(/\u00A0/g, ' ').replace(/\s+/g, ' ').trim())
        .filter(v => !isFormulaErrorOrBlankText(v));
      const rawName = [...nameParts, ...apParts].join(' ').trim();

      const rawCedula = cedulaCol !== -1 ? extractCedulaFromExcelCell(row[cedulaCol], fmtRow[cedulaCol]) : '';

      const isMatrixMode = dateColumns.length >= 2 || (dateColumns.length === 1 && fechaCol === -1 && turnoCol === -1 && horaInicioCol === -1);

      if (isMatrixMode) {
        const dateCellVals = dateColumns
          .map((dc) => String(fmtRow[dc.colIndex] || row[dc.colIndex] || '').replace(/\u00A0/g, ' ').replace(/\s+/g, ' ').trim())
          .filter(Boolean);
        const isMergedRowBanner =
          Boolean(rawName) &&
          dateCellVals.length > 0 &&
          dateCellVals.every((v) => v === rawName) &&
          !/\d{4,}/.test(rawCedula);

        const rawCargoProbe = cargoCol !== -1 ? String(fmtRow[cargoCol] || row[cargoCol] || '').trim() : '';
        const rawFuncProbe = funcionesCol !== -1 ? String(fmtRow[funcionesCol] ?? row[funcionesCol] ?? '').trim() : '';
        const rawLineaProbe = lineaCol !== -1 ? String(fmtRow[lineaCol] || row[lineaCol] || '').trim() : '';
        const sectionProbeText = String(
          fmtRow[0] || row[0] || rawName || rawLineaProbe || ''
        ).replace(/\u00A0/g, ' ').trim();
        const isUnmergedSectionBanner =
          dateCellVals.length === 0 &&
          !/\d{4,}/.test(rawCedula) &&
          ((Boolean(rawLineaProbe) && !rawName) ||
            (!rawCargoProbe && !rawFuncProbe && isPreparationAreaText(sectionProbeText)));

        // Detectar filas divisorias de sección/área si no hay columna Línea explícita, si la fila está combinada o si anuncia una nueva sección
        if ((lineaCol === -1 && dateCellVals.length === 0) || isMergedRowBanner || isUnmergedSectionBanner) {
          const probeText = sectionProbeText;
          const normProbe = normalizeName(probeText);
          if (
            !/\d{4,}/.test(rawCedula) &&
            probeText &&
            probeText.length <= 70 &&
            !normProbe.includes('total') &&
            !normProbe.includes('resumen') &&
            !normProbe.includes('convencion') &&
            !normProbe.includes('nota')
          ) {
            currentSectionLinea = probeText;
            continue;
          }
        }

        if (!rawName && !rawCedula) continue;
        const normNameCheck = normalizeName(rawName);
        if (normNameCheck.includes('total') || normNameCheck.includes('resumen')) continue;

        const rawCargoVal = rawCargoProbe;
        const cargo = !isFormulaErrorOrBlankText(rawCargoVal) ? rawCargoVal : 'Operario';
        const rawFuncVal = funcionesCol !== -1 ? String(fmtRow[funcionesCol] ?? row[funcionesCol] ?? '').replace(/\u00A0/g, ' ').trim() : '';
        const funciones = !isFormulaErrorOrBlankText(rawFuncVal) ? rawFuncVal : '';
        const rawLineaVal = rawLineaProbe;
        const linea = !isFormulaErrorOrBlankText(rawLineaVal) ? rawLineaVal : (currentSectionLinea || defaultLineaFromSheet);
        const { coordinador: rowBoss, jefeDefault: rowJefeDefault } = resolveRowBossInfo(jefeCol, jefeTelCol, row, fmtRow, false);

        if (rawCedula) {
          const cedKey = canonicalNumericCedulaKey(rawCedula);
          if (!inferredCollaboratorsMap.has(cedKey)) {
            inferredCollaboratorsMap.set(cedKey, {
              cedula: rawCedula,
              nombreCompleto: rawName || `Colaborador ${rawCedula}`,
              cargoDefault: cargo,
              funcionesDefault: funciones || undefined,
              jefeDefault: rowJefeDefault
            });
          } else {
            const prevCol = inferredCollaboratorsMap.get(cedKey)!;
            if (rawName && (prevCol.nombreCompleto.startsWith('Colaborador ') || rawName.length > prevCol.nombreCompleto.length)) {
              prevCol.nombreCompleto = rawName;
            }
            if (cargo && !isGenericShiftCargo(cargo) && isGenericShiftCargo(prevCol.cargoDefault)) {
              prevCol.cargoDefault = cargo;
            }
            if (!prevCol.funcionesDefault && funciones) prevCol.funcionesDefault = funciones;
            if (!prevCol.jefeDefault?.nombre && rowJefeDefault?.nombre) prevCol.jefeDefault = rowJefeDefault;
          }
        }

        for (const dateCol of dateColumns) {
          const rawCode = String(fmtRow[dateCol.colIndex] || row[dateCol.colIndex] || '')
            .replace(/\u00A0/g, ' ')
            .replace(/\s+/g, ' ')
            .trim()
            .toUpperCase();
          const normCodeCheck = normalizeName(rawCode);
          if (
            rawCode &&
            rawCode.length <= 100 &&
            rawCode !== rawName.toUpperCase() &&
            normCodeCheck !== 'total' &&
            normCodeCheck !== 'subtotal' &&
            normCodeCheck !== 'observaciones' &&
            normCodeCheck !== 'firma'
          ) {
            const equiv = findEquivalenceForCode(rawCode, equivMap);
            if (!equiv) unknownCodesSet.add(rawCode);

            if (rowBoss?.nombre) {
              inlineCoordAssignments.push({
                fecha: dateCol.dateStr,
                codigoTurno: rawCode,
                area: linea || defaultLineaFromSheet,
                nombre: rowBoss.nombre,
                telefono: rowBoss.telefono
              });
            }

            shifts.push({
              id: `shift-matrix-${sheetName}-${r}-${dateCol.colIndex}-${rawName || rawCedula}`,
              nombreColaborador: rawName || `Colaborador ${rawCedula}`,
              cedula: rawCedula || undefined,
              cargo: cargo || 'Operario de Planta',
              funciones: funciones || undefined,
              coordinador: rowBoss,
              fecha: dateCol.dateStr,
              linea: linea || defaultLineaFromSheet,
              codigoTurno: rawCode,
              equivalencia: equiv,
              esCodigoDesconocido: !equiv
            });
          }
        }
      } else {
        // CASO FILAS TABULARES
        if (!rawName && !rawCedula) continue;
        const normNameCheck = normalizeName(rawName);
        if (normNameCheck.includes('total') || normNameCheck.includes('resumen')) continue;

        const rawCargoVal = cargoCol !== -1 ? String(fmtRow[cargoCol] || row[cargoCol] || '').trim() : '';
        const cargo = !isFormulaErrorOrBlankText(rawCargoVal) ? rawCargoVal : 'Operario';
        const rawFuncVal = funcionesCol !== -1 ? String(fmtRow[funcionesCol] ?? row[funcionesCol] ?? '').replace(/\u00A0/g, ' ').trim() : '';
        const funciones = !isFormulaErrorOrBlankText(rawFuncVal) ? rawFuncVal : '';

        const rawFechaCell = fechaCol !== -1 ? row[fechaCol] : '';
        const fmtFechaCell = fechaCol !== -1 ? fmtRow[fechaCol] : '';
        let fechasRow = fechaCol !== -1
          ? extractAllDatesFromCell(rawFechaCell, fmtFechaCell, sheetCtx.year, sheetCtx.month)
          : [];
        if (fechasRow.length === 0 && fechaCol !== -1) {
          const fFallback =
            formatExcelDate(rawFechaCell, sheetCtx.year, sheetCtx.month) ||
            formatExcelDate(fmtFechaCell, sheetCtx.year, sheetCtx.month);
          if (/^\d{4}-\d{2}-\d{2}$/.test(fFallback)) fechasRow = [fFallback];
        }
        if (fechasRow.length > 0) {
          lastTabularFecha = fechasRow[0];
        } else if (lastTabularFecha) {
          fechasRow = [lastTabularFecha];
        } else {
          fechasRow = [new Date().toISOString().split('T')[0]];
        }

        const rowLineaRaw = lineaCol !== -1 ? String(fmtRow[lineaCol] || row[lineaCol] || '').trim() : '';
        const rowLinea = !isFormulaErrorOrBlankText(rowLineaRaw) ? rowLineaRaw : '';
        if (rowLinea) lastTabularLinea = rowLinea;
        const linea = rowLinea || lastTabularLinea || defaultLineaFromSheet;
        const { coordinador: rowBoss, jefeDefault: rowJefeDefault } = resolveRowBossInfo(jefeCol, jefeTelCol, row, fmtRow, true);

        let rawTurno = turnoCol !== -1
          ? String(fmtRow[turnoCol] || row[turnoCol] || '').replace(/\u00A0/g, ' ').replace(/\s+/g, ' ').trim().toUpperCase()
          : '';
        if (!rawTurno && horaInicioCol !== -1 && horaFinCol !== -1) {
          const startStr = formatExcelTimeValue(row[horaInicioCol], fmtRow[horaInicioCol], true);
          const endStr = formatExcelTimeValue(row[horaFinCol], fmtRow[horaFinCol], true);
          if (startStr && endStr) {
            rawTurno = `${startStr} - ${endStr}`.toUpperCase();
          }
        }

        if (rawCedula) {
          const cedKey = canonicalNumericCedulaKey(rawCedula);
          if (!inferredCollaboratorsMap.has(cedKey)) {
            inferredCollaboratorsMap.set(cedKey, {
              cedula: rawCedula,
              nombreCompleto: rawName || `Colaborador ${rawCedula}`,
              cargoDefault: cargo,
              funcionesDefault: funciones || undefined,
              jefeDefault: rowJefeDefault
            });
          } else {
            const prevCol = inferredCollaboratorsMap.get(cedKey)!;
            if (rawName && (prevCol.nombreCompleto.startsWith('Colaborador ') || rawName.length > prevCol.nombreCompleto.length)) {
              prevCol.nombreCompleto = rawName;
            }
            if (cargo && !isGenericShiftCargo(cargo) && isGenericShiftCargo(prevCol.cargoDefault)) {
              prevCol.cargoDefault = cargo;
            }
            if (!prevCol.funcionesDefault && funciones) prevCol.funcionesDefault = funciones;
            if (!prevCol.jefeDefault?.nombre && rowJefeDefault?.nombre) prevCol.jefeDefault = rowJefeDefault;
          }
        }

        if (rawTurno && rawTurno.length <= 100) {
          const equiv = findEquivalenceForCode(rawTurno, equivMap);
          if (!equiv) unknownCodesSet.add(rawTurno);

          for (const fechaItem of fechasRow) {
            if (rowBoss?.nombre) {
              inlineCoordAssignments.push({
                fecha: fechaItem,
                codigoTurno: rawTurno,
                area: linea || defaultLineaFromSheet,
                nombre: rowBoss.nombre,
                telefono: rowBoss.telefono
              });
            }
            shifts.push({
              id: `shift-row-${sheetName}-${r}-${rawName || rawCedula}-${fechaItem}`,
              nombreColaborador: rawName || `Colaborador ${rawCedula}`,
              cedula: rawCedula || undefined,
              cargo: cargo || 'Operario de Producción',
              funciones: funciones || undefined,
              coordinador: rowBoss,
              fecha: fechaItem,
              linea: linea || defaultLineaFromSheet,
              codigoTurno: rawTurno,
              equivalencia: equiv,
              esCodigoDesconocido: !equiv
            });
          }
        }
      }
    }
  }

  if (shifts.length === 0) {
    throw new Error('No se detectaron registros de turnos válidos en las hojas del archivo de programación.');
  }

  // Inferir año y mes predominantes de los turnos para fechas cortas en "Notas adicionales"
  const ymFreq = new Map<string, number>();
  for (const s of shifts) {
    const m = s.fecha?.match(/^(\d{4})-(\d{2})-/);
    if (m) {
      const key = `${m[1]}-${m[2]}`;
      ymFreq.set(key, (ymFreq.get(key) || 0) + 1);
    }
  }
  const bestYm = Array.from(ymFreq.entries()).sort((a, b) => b[1] - a[1])[0]?.[0];
  const defaultNoteYear = bestYm ? parseInt(bestYm.split('-')[0], 10) : new Date().getFullYear();
  const defaultNoteMonth = bestYm ? parseInt(bestYm.split('-')[1], 10) : new Date().getMonth() + 1;

  const knownAreasForContext = Array.from(
    new Set(
      shifts
        .flatMap((s) => [s.linea, s.cargo, s.funciones])
        .map((v) => String(v || '').trim())
        .filter((v) => v && !isGenericShiftLine(v))
    )
  ).slice(0, 100);
  const knownDatesForContext = Array.from(new Set(shifts.map((s) => s.fecha).filter(Boolean))).sort().slice(0, 60);
  const allKnownCollabsForLocal = Array.from(
    new Set(shifts.map((s) => String(s.nombreColaborador || '').trim()).filter(Boolean))
  );
  const knownCollabsForContext = allKnownCollabsForLocal.slice(0, 180);

  let trainingNotes = extractTrainingNotesFromWorkbook(
    workbook,
    defaultNoteYear,
    defaultNoteMonth,
    allKnownCollabsForLocal
  );
  const notesSheets = workbook.SheetNames.filter(isExplicitNotesSheetName);
  if (notesSheets.length > 0) {
    const rawNotesRes = await extractRawImagesFromSheets(dataBuffer, notesSheets);
    const notesTextPreview = buildSheetTextPreview(workbook, notesSheets);
    if (rawNotesRes.images.length > 0) {
      const imgNotesRes = await extractTrainingNotesFromSheetImages(rawNotesRes.images, {
        defaultYear: defaultNoteYear,
        defaultMonth: defaultNoteMonth,
        equivalences,
        knownAreas: knownAreasForContext,
        knownDates: knownDatesForContext,
        knownCollaborators: knownCollabsForContext,
        sheetTextPreview: notesTextPreview
      });
      if (imgNotesRes.notes.length > 0) {
        const textHasTargetedPersonOrSchedule = trainingNotes.some((n) => Boolean(n.nombrePersona || n.cedula || n.horario));
        trainingNotes = textHasTargetedPersonOrSchedule
          ? mergeTrainingNotes(imgNotesRes.notes, trainingNotes)
          : imgNotesRes.notes;
      } else if (imgNotesRes.warning) {
        warnings.push(imgNotesRes.warning);
      }
    } else if (trainingNotes.length === 0 && notesTextPreview.length > 0) {
      const textAiNotesRes = await extractTrainingNotesFromSheetImages([], {
        defaultYear: defaultNoteYear,
        defaultMonth: defaultNoteMonth,
        equivalences,
        knownAreas: knownAreasForContext,
        knownDates: knownDatesForContext,
        knownCollaborators: knownCollabsForContext,
        sheetTextPreview: notesTextPreview
      });
      if (textAiNotesRes.notes.length > 0) {
        trainingNotes = textAiNotesRes.notes;
      } else if (textAiNotesRes.warning) {
        warnings.push(textAiNotesRes.warning);
      }
    } else if (trainingNotes.length === 0) {
      if (rawNotesRes.isLegacyBinaryXls) {
        warnings.push('El archivo está en formato Excel antiguo (.xls). Guárdalo como .xlsx para poder leer las imágenes de "Notas adicionales".');
      } else if (rawNotesRes.skippedVectorCount > 0) {
        warnings.push('Las imágenes en "Notas adicionales" están en formato vectorial (.emf/.wmf); pégalas como imagen PNG/JPG o tabla de celdas.');
      }
    }
  }

  const inferredCols = Array.from(inferredCollaboratorsMap.values());
  const { shifts: notedShifts, matchedCount: matchedNotesCount } = applyTrainingNotesToShifts(
    shifts,
    trainingNotes,
    inferredCols,
    equivalences
  );

  const knownEquivCodesSet = new Set(equivalences.map((e) => e.codigo.trim().toUpperCase()).filter(Boolean));
  let coordinatorAssignments = await extractCoordinatorAssignmentsFromWorkbook(
    workbook,
    dataBuffer,
    defaultNoteYear,
    defaultNoteMonth,
    knownEquivCodesSet
  );

  const coordSheets = workbook.SheetNames.filter(isExplicitCoordinatorsSheetName);
  const needsVisionFallbackForCoords =
    coordSheets.length > 0 &&
    (coordinatorAssignments.length === 0 ||
      coordinatorAssignments.every((c) => !c.telefono && !c.fotoUrl));
  if (needsVisionFallbackForCoords) {
    const rawCoordsRes = await extractRawImagesFromSheets(dataBuffer, coordSheets);
    const coordTextPreview = buildSheetTextPreview(workbook, coordSheets);
    if (rawCoordsRes.images.length > 0) {
      const imgCoordsRes = await extractCoordinatorsFromSheetImages(rawCoordsRes.images, {
        defaultYear: defaultNoteYear,
        defaultMonth: defaultNoteMonth,
        equivalences,
        knownAreas: knownAreasForContext,
        knownDates: knownDatesForContext,
        knownCollaborators: knownCollabsForContext,
        sheetTextPreview: coordTextPreview
      });
      if (imgCoordsRes.assignments.length > 0) {
        const taggedImgCoords = imgCoordsRes.assignments.map((a) =>
          !a.area && !a.codigoTurno && !a.fecha && !a.cedulaTrabajador && !a.nombreTrabajador
            ? { ...a, esDirectorio: true }
            : a
        );
        coordinatorAssignments = mergeCoordinatorAssignments(coordinatorAssignments, taggedImgCoords);
      } else if (imgCoordsRes.warning) {
        warnings.push(imgCoordsRes.warning);
      }
    } else if (coordinatorAssignments.length === 0 && coordTextPreview.length > 0) {
      const textAiCoordsRes = await extractCoordinatorsFromSheetImages([], {
        defaultYear: defaultNoteYear,
        defaultMonth: defaultNoteMonth,
        equivalences,
        knownAreas: knownAreasForContext,
        knownDates: knownDatesForContext,
        knownCollaborators: knownCollabsForContext,
        sheetTextPreview: coordTextPreview
      });
      if (textAiCoordsRes.assignments.length > 0) {
        coordinatorAssignments = textAiCoordsRes.assignments.map((a) =>
          !a.area && !a.codigoTurno && !a.fecha && !a.cedulaTrabajador && !a.nombreTrabajador
            ? { ...a, esDirectorio: true }
            : a
        );
      } else if (textAiCoordsRes.warning) {
        warnings.push(textAiCoordsRes.warning);
      }
    }
  }

  if (inlineCoordAssignments.length > 0) {
    coordinatorAssignments = [...coordinatorAssignments, ...inlineCoordAssignments];
  }

  const enrichedInferredCols =
    coordinatorAssignments.length > 0
      ? applyCoordinatorAssignmentsToCollaborators(inferredCols, coordinatorAssignments)
      : inferredCols;

  const { shifts: coordShifts } = applyCoordinatorsToShifts(
    notedShifts,
    coordinatorAssignments,
    equivalences
  );
  const matchedCoordinatorsCount = coordShifts.filter((s) => Boolean(s.coordinador?.nombre)).length;

  return {
    shifts: coordShifts,
    equivalences,
    extractedEquivalences,
    trainingNotes,
    matchedNotesCount,
    coordinatorAssignments,
    matchedCoordinatorsCount,
    unknownCodes: Array.from(unknownCodesSet),
    warnings,
    inferredCollaborators: enrichedInferredCols
  };
}

/**
 * Función Universal Inteligente:
 * Auto-detecta si el archivo tiene maestro, turnos, tabla de equivalencias, pestaña "Notas adicionales" (capacitaciones)
 * y pestaña "Programacion coordinadores", extrayendo todo simultáneamente.
 */
export async function parseUniversalExcelFile(dataBuffer: ArrayBuffer): Promise<{
  collaborators: Collaborator[];
  hasMasterDatabase: boolean;
  shifts: ShiftRecord[];
  equivalences: ShiftEquivalence[];
  extractedEquivalences: ShiftEquivalence[];
  trainingNotes: TrainingNote[];
  matchedNotesCount: number;
  coordinatorAssignments: CoordinatorAssignment[];
  matchedCoordinatorsCount: number;
  unknownCodes: string[];
  warnings: string[];
  summary: string;
}> {
  const workbook = XLSX.read(dataBuffer, { type: 'array' });
  let detectedCollaborators: Collaborator[] = [];
  let masterDerivedCount = 0;
  let masterHasExplicitBossCol = false;
  let detectedShifts: ShiftRecord[] = [];
  const { allEquivalences, extractedFromFile } = extractEquivalencesDetailed(workbook);
  let detectedEquivalences: ShiftEquivalence[] = extractedFromFile.length > 0 ? extractedFromFile : allEquivalences;
  let detectedTrainingNotes: TrainingNote[] = [];
  let matchedNotesCount = 0;
  let detectedCoordinators: CoordinatorAssignment[] = [];
  let matchedCoordinatorsCount = 0;
  let unknownCodes: string[] = [];
  const warnings: string[] = [];

  const hasDedicatedMasterOrNonScheduleSheet = workbook.SheetNames.some((name) => {
    const norm = normalizeName(name);
    if (
      isLeemeSheetName(name) ||
      isExplicitNotesSheetName(name) ||
      isExplicitCoordinatorsSheetName(name) ||
      isExplicitEquivalenceSheetName(name) ||
      norm.includes('portada')
    ) {
      return false;
    }
    const nClass = normalizeSheetTitleForClassifier(name);
    const isNamedMaster =
      nClass.includes('maestro') ||
      nClass.includes('colaborador') ||
      nClass.includes('personal') ||
      nClass.includes('empleado') ||
      nClass.includes('trabajador') ||
      nClass.includes('nomina') ||
      nClass.includes('censo') ||
      nClass === 'base' ||
      nClass === 'bd' ||
      nClass === 'base datos' ||
      nClass.includes('base personal') ||
      nClass.includes('base de datos');
    if (isNamedMaster) return true;
    const sheet = workbook.Sheets[name];
    return Boolean(sheet && !sheetLooksLikeWorkerSchedule(sheet));
  });

  // 1. Extraer colaboradores del maestro
  try {
    const resCols = await parseMasterCollaboratorsFile(dataBuffer);
    detectedCollaborators = resCols.collaborators;
    masterDerivedCount = resCols.collaborators.length;
    masterHasExplicitBossCol = resCols.collaborators.some((c) => Boolean(c.jefeDefault?.nombre));
  } catch {
    // Archivo posiblemente solo de programación o equivalencias
  }

  // 2. Extraer turnos y cruzarlos inmediatamente contra equivalencias, notas y jefes asignados
  try {
    const resShifts = await parseScheduleAndEquivalencesFile(dataBuffer);
    detectedShifts = resShifts.shifts;
    detectedTrainingNotes = resShifts.trainingNotes;
    matchedNotesCount = resShifts.matchedNotesCount;
    detectedCoordinators = resShifts.coordinatorAssignments;
    matchedCoordinatorsCount = resShifts.matchedCoordinatorsCount;
    if (resShifts.warnings.length > 0) {
      warnings.push(...resShifts.warnings);
    }
    if (resShifts.extractedEquivalences.length > 0) {
      detectedEquivalences = resShifts.extractedEquivalences;
    } else if (resShifts.equivalences.length > 0 && extractedFromFile.length === 0) {
      detectedEquivalences = resShifts.equivalences;
    }
    unknownCodes = resShifts.unknownCodes;

    if (resShifts.inferredCollaborators.length > 0) {
      const existingByKey = new Map<string, Collaborator>();
      detectedCollaborators.forEach((c) => {
        const key = canonicalNumericCedulaKey(c.cedula);
        if (key) existingByKey.set(key, c);
      });
      for (const inf of resShifts.inferredCollaborators) {
        const key = canonicalNumericCedulaKey(inf.cedula);
        if (!key) continue;
        const prev = existingByKey.get(key);
        if (!prev) {
          detectedCollaborators.push(inf);
          existingByKey.set(key, inf);
        } else {
          if (prev.nombreCompleto.startsWith('Colaborador ') && inf.nombreCompleto && !inf.nombreCompleto.startsWith('Colaborador ')) {
            prev.nombreCompleto = inf.nombreCompleto;
          }
          if (inf.cargoDefault && !isGenericShiftCargo(inf.cargoDefault) && isGenericShiftCargo(prev.cargoDefault)) {
            prev.cargoDefault = inf.cargoDefault;
          }
          if (!prev.funcionesDefault && inf.funcionesDefault) {
            prev.funcionesDefault = inf.funcionesDefault;
          }
          if (!prev.jefeDefault?.nombre && inf.jefeDefault?.nombre) {
            prev.jefeDefault = inf.jefeDefault;
          } else if (prev.jefeDefault && !prev.jefeDefault.telefono && inf.jefeDefault?.telefono) {
            prev.jefeDefault = { ...prev.jefeDefault, telefono: inf.jefeDefault.telefono };
          }
        }
      }
    }

    // Completar cédula, nombreColaborador y funciones usando el Maestro unificado
    if (detectedCoordinators.length > 0 && detectedCollaborators.length > 0) {
      detectedCollaborators = applyCoordinatorAssignmentsToCollaborators(
        detectedCollaborators,
        detectedCoordinators
      );
    }

    if (detectedCollaborators.length > 0 && detectedShifts.length > 0) {
      const colabByKey = new Map<string, Collaborator>();
      detectedCollaborators.forEach((c) => {
        const key = canonicalNumericCedulaKey(c.cedula);
        if (key) colabByKey.set(key, c);
      });
      const hasPerCedulaCoordOverride = detectedCoordinators.some(
        (a) => isExplicitValidCedula(cleanCedula(a.cedulaTrabajador || '')) || Boolean(a.nombreTrabajador)
      );
      detectedShifts = detectedShifts.map((s) => {
        let col = s.cedula ? colabByKey.get(canonicalNumericCedulaKey(s.cedula)) : undefined;
        if (!col && s.nombreColaborador) {
          let bestScore = 0;
          for (const candidate of detectedCollaborators) {
            const m = areNamesMatching(s.nombreColaborador, candidate.nombreCompleto);
            if (m.match && m.confidence >= 0.85 && m.confidence > bestScore) {
              bestScore = m.confidence;
              col = candidate;
            }
          }
        }
        let nextShift = s;
        if (col && !s.cedula && isExplicitValidCedula(cleanCedula(col.cedula))) {
          nextShift = { ...nextShift, cedula: col.cedula };
        }
        if (col && (!s.nombreColaborador || s.nombreColaborador.startsWith('Colaborador '))) {
          nextShift = { ...nextShift, nombreColaborador: col.nombreCompleto };
        }
        if (col && col.cargoDefault && !isGenericShiftCargo(col.cargoDefault) && isGenericShiftCargo(nextShift.cargo)) {
          nextShift = { ...nextShift, cargo: col.cargoDefault };
        }
        if (col && !nextShift.funciones && col.funcionesDefault) {
          nextShift = { ...nextShift, funciones: col.funcionesDefault };
        }
        if (!hasPerCedulaCoordOverride && col?.jefeDefault?.nombre) {
          const sameBoss =
            nextShift.coordinador?.nombre &&
            areNamesMatching(nextShift.coordinador.nombre, col.jefeDefault.nombre).match;
          if (!nextShift.coordinador?.nombre || masterHasExplicitBossCol || sameBoss) {
            nextShift = {
              ...nextShift,
              coordinador: {
                id: buildCoordinatorId(col.jefeDefault.nombre),
                nombre: col.jefeDefault.nombre,
                telefono: col.jefeDefault.telefono || (sameBoss ? nextShift.coordinador?.telefono : undefined),
                fotoUrl: col.jefeDefault.fotoUrl || (sameBoss ? nextShift.coordinador?.fotoUrl : undefined)
              }
            };
          }
        } else if (col?.jefeDefault && nextShift.coordinador?.nombre && (!nextShift.coordinador.telefono || !nextShift.coordinador.fotoUrl)) {
          const sameBoss = areNamesMatching(nextShift.coordinador.nombre, col.jefeDefault.nombre).match;
          if (sameBoss) {
            nextShift = {
              ...nextShift,
              coordinador: {
                ...nextShift.coordinador,
                telefono: nextShift.coordinador.telefono || col.jefeDefault.telefono,
                fotoUrl: nextShift.coordinador.fotoUrl || col.jefeDefault.fotoUrl
              }
            };
          }
        }
        return nextShift;
      });
    }

    // Re-cruzar notas de capacitación usando también las cédulas del maestro completo y equivalencias
    if (detectedTrainingNotes.length > 0 && detectedShifts.length > 0) {
      const applied = applyTrainingNotesToShifts(
        detectedShifts,
        detectedTrainingNotes,
        detectedCollaborators,
        detectedEquivalences
      );
      detectedShifts = applied.shifts;
      matchedNotesCount = applied.matchedCount;
    }

    if (detectedCoordinators.length > 0 && detectedShifts.length > 0) {
      const appliedCoords = applyCoordinatorsToShifts(
        detectedShifts,
        detectedCoordinators,
        detectedEquivalences
      );
      detectedShifts = appliedCoords.shifts;
      matchedCoordinatorsCount = detectedShifts.filter((s) => Boolean(s.coordinador?.nombre)).length;
    } else if (detectedShifts.length > 0) {
      matchedCoordinatorsCount = detectedShifts.filter((s) => Boolean(s.coordinador?.nombre)).length;
    }
  } catch (shiftErr: any) {
    const msg = String(shiftErr?.message || '');
    if (!msg.includes('No se detectaron registros de turnos')) {
      console.warn('Error inesperado analizando turnos y notas:', shiftErr);
      if (msg) warnings.push(`No se pudieron leer algunas hojas de programación: ${msg}`);
    } else {
      const nonAuxSheets = workbook.SheetNames.filter(
        (s) => !isLeemeSheetName(s) && !isExplicitNotesSheetName(s) && !isExplicitCoordinatorsSheetName(s) && !normalizeName(s).includes('portada')
      );
      if (
        nonAuxSheets.some((s) => sheetLooksLikeWorkerSchedule(workbook.Sheets[s])) ||
        nonAuxSheets.length >= 2
      ) {
        warnings.push('No se detectaron turnos válidos en las hojas de programación de este archivo. Verifica los encabezados de fecha, nombre/cédula y códigos de turno.');
      }
    }
  }

  const now = new Date();
  if (detectedShifts.length === 0) {
    const allStandaloneCollabs = detectedCollaborators.map((c) => c.nombreCompleto).filter(Boolean);
    const standaloneCollabs = allStandaloneCollabs.slice(0, 180);
    const notesSheets = workbook.SheetNames.filter(isExplicitNotesSheetName);
    if (notesSheets.length > 0) {
      detectedTrainingNotes = extractTrainingNotesFromWorkbook(
        workbook,
        now.getFullYear(),
        now.getMonth() + 1,
        allStandaloneCollabs
      );
      const rawNotesRes = await extractRawImagesFromSheets(dataBuffer, notesSheets);
      const notesPreview = buildSheetTextPreview(workbook, notesSheets);
      if (rawNotesRes.images.length > 0) {
        const imgNotesRes = await extractTrainingNotesFromSheetImages(rawNotesRes.images, {
          defaultYear: now.getFullYear(),
          defaultMonth: now.getMonth() + 1,
          equivalences: detectedEquivalences,
          knownAreas: [],
          knownDates: [],
          knownCollaborators: standaloneCollabs,
          sheetTextPreview: notesPreview
        });
        if (imgNotesRes.notes.length > 0) {
          detectedTrainingNotes = mergeTrainingNotes(imgNotesRes.notes, detectedTrainingNotes);
        } else if (imgNotesRes.warning) {
          warnings.push(imgNotesRes.warning);
        }
      } else if (detectedTrainingNotes.length === 0 && notesPreview.length > 0) {
        const textNotesRes = await extractTrainingNotesFromSheetImages([], {
          defaultYear: now.getFullYear(),
          defaultMonth: now.getMonth() + 1,
          equivalences: detectedEquivalences,
          knownAreas: [],
          knownDates: [],
          knownCollaborators: standaloneCollabs,
          sheetTextPreview: notesPreview
        });
        if (textNotesRes.notes.length > 0) {
          detectedTrainingNotes = textNotesRes.notes;
        } else if (textNotesRes.warning) {
          warnings.push(textNotesRes.warning);
        }
      }
    }

    const standaloneKnownCodes = new Set(detectedEquivalences.map((e) => e.codigo.trim().toUpperCase()).filter(Boolean));
    const standaloneCoords = await extractCoordinatorAssignmentsFromWorkbook(
      workbook,
      dataBuffer,
      now.getFullYear(),
      now.getMonth() + 1,
      standaloneKnownCodes
    );
    if (standaloneCoords.length > 0) {
      detectedCoordinators = standaloneCoords;
      if (detectedCollaborators.length > 0) {
        detectedCollaborators = applyCoordinatorAssignmentsToCollaborators(
          detectedCollaborators,
          detectedCoordinators
        );
      }
    }
  }

  if (
    detectedCollaborators.length === 0 &&
    detectedShifts.length === 0 &&
    extractedFromFile.length === 0 &&
    detectedTrainingNotes.length === 0 &&
    detectedCoordinators.length === 0
  ) {
    if (warnings.length > 0) {
      throw new Error(warnings[0]);
    }
    throw new Error('No se pudieron reconocer datos de colaboradores, turnos ni tabla de equivalencias en las hojas de este archivo Excel.');
  }

  const parts: string[] = [];
  if (detectedCollaborators.length > 0) parts.push(`${detectedCollaborators.length} colaboradores`);
  if (detectedShifts.length > 0) parts.push(`${detectedShifts.length} turnos`);
  if (extractedFromFile.length > 0) {
    parts.push(`${extractedFromFile.length} códigos de tabla de equivalencias`);
  } else if (detectedEquivalences.length > 0) {
    parts.push(`${detectedEquivalences.length} códigos de equivalencias`);
  }
  if (detectedTrainingNotes.length > 0) {
    parts.push(`${detectedTrainingNotes.length} notas de capacitación`);
  }
  if (detectedCoordinators.length > 0) {
    parts.push(`${detectedCoordinators.length} asignaciones de jefes/coordinadores`);
  }

  const hasMasterDatabase =
    masterDerivedCount > 0 && (hasDedicatedMasterOrNonScheduleSheet || masterHasExplicitBossCol);

  return {
    collaborators: detectedCollaborators,
    hasMasterDatabase,
    shifts: detectedShifts,
    equivalences: detectedEquivalences,
    extractedEquivalences: extractedFromFile,
    trainingNotes: detectedTrainingNotes,
    matchedNotesCount,
    coordinatorAssignments: detectedCoordinators,
    matchedCoordinatorsCount,
    unknownCodes,
    warnings: Array.from(new Set(warnings)),
    summary: parts.join(' · ')
  };
}

/**
 * Parsea texto copiado y pegado directamente desde celdas de Excel / Google Sheets
 */
export async function parsePastedSpreadsheetText(text: string): Promise<{
  collaborators: Collaborator[];
  shifts: ShiftRecord[];
  equivalences: ShiftEquivalence[];
  extractedEquivalences: ShiftEquivalence[];
  trainingNotes: TrainingNote[];
  coordinatorAssignments: CoordinatorAssignment[];
  warnings: string[];
  summary: string;
}> {
  const wb = XLSX.read(text, { type: 'string' });
  const buffer = XLSX.write(wb, { type: 'array', bookType: 'xlsx' });
  const res = await parseUniversalExcelFile(buffer);
  return {
    collaborators: res.collaborators,
    shifts: res.shifts,
    equivalences: res.equivalences,
    extractedEquivalences: res.extractedEquivalences,
    trainingNotes: res.trainingNotes,
    coordinatorAssignments: res.coordinatorAssignments,
    warnings: res.warnings,
    summary: res.summary
  };
}

/**
 * Genera y descarga los archivos Excel de plantilla corporativa oficial
 */
export function downloadExcelTemplate(type: 'maestro' | 'programacion') {
  const wb = XLSX.utils.book_new();

  if (type === 'maestro') {
    const data = [
      ['CEDULA', 'NOMBRE COMPLETO', 'CARGO HABITUAL', 'FUNCIONES', 'JEFE ASIGNADO', 'TELEFONO JEFE'],
      ['1098765432', 'CARLOS ANDRES GONZALEZ PEREZ', 'Operario de Envasado', 'Operarios de productividad - Envasado y Empaque', 'ANDRES FELIPE CORRAL', '3107757254'],
      ['1098765433', 'MARIA FERNANDA RODRIGUEZ SILVA', 'Inspectora de Calidad', 'Control de calidad en línea', 'PAULA ANDREA RUIZ', '3159041122'],
      ['1098765434', 'JUAN DAVID MARTINEZ CASTRO', 'Operario de Empaque', 'Empaque secundario y paletizado', 'DIANA CAROLINA MEJIA', '3148829041'],
      ['1098765435', 'LUISA PAOLA SANCHEZ VEGA', 'Líder de Mezclado', 'Operación de mezcladores', 'CARLOS ALBERTO MENDOZA', '3124567890'],
      ['1098765436', 'JULIAN ANDRES MORALES DUARTE', 'Técnico de Mantenimiento', 'Mantenimiento preventivo y ajuste mecánico', 'JORGE IVAN RESTREPO', '3186342099']
    ];
    const ws = XLSX.utils.aoa_to_sheet(data);
    ws['!cols'] = [{ wch: 16 }, { wch: 34 }, { wch: 26 }, { wch: 42 }, { wch: 26 }, { wch: 16 }];
    XLSX.utils.book_append_sheet(wb, ws, 'Colaboradores');
    XLSX.writeFile(wb, 'Maestro_Colaboradores_Plantilla.xlsx');
  } else {
    const data = [
      ['NOMBRE DEL COLABORADOR', 'CARGO', 'FUNCIONES', 'FECHA', 'LINEA DE PRODUCCION', 'TURNO', 'JEFE ASIGNADO', 'TELEFONO JEFE'],
      ['CARLOS ANDRES GONZALEZ PEREZ', 'Operario de Envasado', 'Operarios de productividad - Llenadora y balanceo de línea', '2026-11-10', 'Línea 1 - Envasado Alta Velocidad', 'T1', 'ANDRES FELIPE CORRAL', '3107757254'],
      ['CARLOS ANDRES GONZALEZ PEREZ', 'Operario de Envasado', 'Operarios de productividad - Llenadora y balanceo de línea', '2026-11-11', 'Línea 1 - Envasado Alta Velocidad', 'T1', 'ANDRES FELIPE CORRAL', '3107757254'],
      ['CARLOS ANDRES GONZALEZ PEREZ', 'Operario de Empaque', 'Operarios de productividad - Sellado de cajas y paletizado', '2026-11-12', 'Línea 2 - Empaque Secundario', 'T2', 'DIANA CAROLINA MEJIA', '3148829041'],
      ['JULIAN ANDRES MORALES DUARTE', 'Técnico de Mantenimiento', 'Inspección de tableros y ajuste mecánico', '2026-11-10', 'Línea 5 - Mantenimiento Preventivo', 'T4', 'JORGE IVAN RESTREPO', '3186342099'],
      ['MARIA FERNANDA RODRIGUEZ SILVA', 'Inspectora de Calidad', 'Muestreo de lote y verificación de etiquetado', '2026-11-10', 'Línea 4 - Aseguramiento Calidad', 'T1', 'PAULA ANDREA RUIZ', '3159041122']
    ];

    const equivData = [
      ['CODIGO', 'DESCRIPCION DEL TURNO', 'HORARIO LABORAL'],
      ['T1', 'Turno Mañana', '06:00 a 14:00'],
      ['T2', 'Turno Tarde', '14:00 a 22:00'],
      ['T3', 'Turno Noche', '22:00 a 06:00'],
      ['T4', 'Turno Intermedio / Apoyo', '08:00 a 17:00'],
      ['T5', 'Turno Especial Fin de Semana', '07:00 a 19:00'],
      ['D', 'Descanso Legal Obligatorio', 'Libre / No programado'],
      ['VAC', 'Vacaciones Legales', 'Periodo vacacional'],
      ['CAP', 'Capacitación y SST', '08:00 a 12:00']
    ];

    const wsProg = XLSX.utils.aoa_to_sheet(data);
    wsProg['!cols'] = [{ wch: 32 }, { wch: 24 }, { wch: 42 }, { wch: 14 }, { wch: 32 }, { wch: 10 }, { wch: 24 }, { wch: 16 }];

    const wsEquiv = XLSX.utils.aoa_to_sheet(equivData);
    wsEquiv['!cols'] = [{ wch: 12 }, { wch: 30 }, { wch: 24 }];

    const notesData = [
      ['FECHA', 'TURNO', 'HORARIO', 'CAPACITACION', 'NOMBRE DEL COLABORADOR'],
      ['2026-11-10', 'T1', '09:00 a 11:00', 'Buenas Prácticas de Manufactura (BPM)', 'CARLOS ANDRES GONZALEZ PEREZ'],
      ['2026-11-10', 'T4', '14:00 a 16:00', 'Seguridad Eléctrica y Bloqueo LOTO', 'JULIAN ANDRES MORALES DUARTE']
    ];
    const wsNotas = XLSX.utils.aoa_to_sheet(notesData);
    wsNotas['!cols'] = [{ wch: 14 }, { wch: 10 }, { wch: 18 }, { wch: 40 }, { wch: 34 }];

    const coordsData = [
      ['AREA / LINEA', 'TURNO', 'JEFE ASIGNADO', 'TELEFONO'],
      ['Línea 1 - Envasado Alta Velocidad', 'T1', 'ANDRES FELIPE CORRAL', '3107757254'],
      ['Línea 2 - Empaque Secundario', 'T2', 'DIANA CAROLINA MEJIA', '3148829041'],
      ['Línea 4 - Aseguramiento Calidad', 'T1', 'PAULA ANDREA RUIZ', '3159041122'],
      ['Línea 5 - Mantenimiento Preventivo', 'T4', 'JORGE IVAN RESTREPO', '3186342099']
    ];
    const wsCoords = XLSX.utils.aoa_to_sheet(coordsData);
    wsCoords['!cols'] = [{ wch: 34 }, { wch: 12 }, { wch: 28 }, { wch: 18 }];

    XLSX.utils.book_append_sheet(wb, wsProg, 'Programacion_Semanal');
    XLSX.utils.book_append_sheet(wb, wsEquiv, 'Tabla de equivalencias');
    XLSX.utils.book_append_sheet(wb, wsNotas, 'Notas adicionales');
    XLSX.utils.book_append_sheet(wb, wsCoords, 'Jefes_Asignados');
    XLSX.writeFile(wb, 'Programacion_Turnos_Con_Equivalencias.xlsx');
  }
}
