import {
  Collaborator,
  ShiftRecord,
  ShiftEquivalence,
  SystemAlert,
  QueryResult,
  TrainingNote,
  CoordinatorAssignment,
  CoordinatorInfo,
  LineTeammateRecord
} from '../types/shifts';

/**
 * Limpia y normaliza el número de cédula eliminando prefijos de documento (CC, TI, etc.), decimales .0, puntos, guiones, espacios y notación científica.
 */
export function cleanCedula(cedula: string | number): string {
  if (cedula === null || cedula === undefined) return '';
  let str = String(cedula).replace(/\u00A0/g, ' ').trim();
  if (!str) return '';

  // Convertir notación científica de Excel (ej: "1.114454999E+09" o "1,11445E+9")
  if (/^\d+(?:[.,]\d+)?[eE][+]?\d+$/.test(str)) {
    const asNum = Number(str.replace(',', '.'));
    if (Number.isFinite(asNum) && asNum > 0 && asNum <= Number.MAX_SAFE_INTEGER) {
      str = String(Math.round(asNum));
    }
  }

  str = str.replace(/([.,]0+)$/, '');
  str = str.replace(
    /^(?:c\.?\s*c\.?|t\.?\s*i\.?|c\.?\s*e\.?|p\.?\s*p\.?\s*t\.?|dni|nit|doc(?:umento)?|ced(?:ula)?|id)\s*[:.\-#/\s]+(?=\d)/i,
    ''
  );
  str = str.replace(
    /^(?:c\.?\s*c\.?|t\.?\s*i\.?|ced(?:ula)?|doc(?:umento)?)\s*(?=\d{5,})/i,
    ''
  );
  return str.replace(/[^0-9a-zA-Z]/g, '').trim();
}

export function isExplicitValidCedula(cleanedCedula: string): boolean {
  return cleanedCedula.length >= 4 && /\d{4,}/.test(cleanedCedula);
}

export function canonicalNumericCedulaKey(cedula: string | number): string {
  const cleaned = cleanCedula(cedula);
  if (!cleaned) return '';
  if (/^\d+$/.test(cleaned)) {
    return cleaned.replace(/^0+/, '') || cleaned;
  }
  return cleaned.toUpperCase();
}

export function cedulasEqual(a: string | number, b: string | number): boolean {
  const ca = cleanCedula(a);
  const cb = cleanCedula(b);
  if (!ca || !cb) return false;
  if (ca.toUpperCase() === cb.toUpperCase()) return true;
  if (/^\d{4,}$/.test(ca) && /^\d{4,}$/.test(cb)) {
    return canonicalNumericCedulaKey(ca) === canonicalNumericCedulaKey(cb);
  }
  return false;
}

/**
 * Normaliza nombres eliminando tildes, diacríticos, mayúsculas y espacios duplicados.
 */
export function normalizeName(name: string): string {
  if (!name) return '';
  return name
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '') // Quita tildes
    .replace(/[^a-z0-9\s]/g, '')     // Remueve caracteres especiales
    .replace(/\s+/g, ' ')           // Unifica espacios múltiples
    .trim();
}

/**
 * Busca la equivalencia correspondiente a un código de turno tolerando diferencias
 * de espacios, guiones (ej: "T-1" vs "T1"), prefijos ("TURNO T1") o ceros a la izquierda.
 */
export function findEquivalenceForCode(
  rawCode: string,
  equivMap: Map<string, ShiftEquivalence>
): ShiftEquivalence | undefined {
  if (!rawCode) return undefined;
  const cleanKey = rawCode.replace(/\u00A0/g, ' ').replace(/\s+/g, ' ').trim().toUpperCase();
  if (!cleanKey) return undefined;

  // 1. Coincidencia exacta
  const direct = equivMap.get(cleanKey);
  if (direct) return direct;

  // 2. Sin espacios ni guiones (ej: "T 1", "T-1" -> "T1")
  const compactKey = cleanKey.replace(/[\s\-_.]/g, '');
  for (const [k, eq] of equivMap.entries()) {
    if (k.replace(/[\s\-_.]/g, '') === compactKey) {
      return eq;
    }
  }

  // 3. Removiendo prefijo "TURNO " o probando código numérico ("1" <-> "T1", "TURNO 1" <-> "T1")
  const withoutTurno = compactKey.replace(/^TURNO/, '');
  if (withoutTurno && withoutTurno !== compactKey) {
    for (const [k, eq] of equivMap.entries()) {
      const kComp = k.replace(/[\s\-_.]/g, '').replace(/^TURNO/, '');
      if (kComp === withoutTurno) return eq;
    }
  }
  if (/^\d{1,3}$/.test(withoutTurno)) {
    const numNorm = String(parseInt(withoutTurno, 10));
    for (const [k, eq] of equivMap.entries()) {
      const kComp = k.replace(/[\s\-_.]/g, '').replace(/^TURNO/, '');
      if (kComp === `T${numNorm}` || (/^\d{1,3}$/.test(kComp) && String(parseInt(kComp, 10)) === numNorm)) {
        return eq;
      }
    }
  }

  // 4. Código acompañado de etiqueta/paréntesis (ej: "T19 (BPM)" -> "T19")
  const headToken = cleanKey.split(/\s*(?:\(|\/|-(?![\d\s]*[ap]m))/i)[0].trim();
  if (headToken && headToken !== cleanKey) {
    const headDirect = equivMap.get(headToken);
    if (headDirect) return headDirect;
    const headCompact = headToken.replace(/[\s\-_.]/g, '').replace(/^TURNO/, '');
    if (headCompact) {
      for (const [k, eq] of equivMap.entries()) {
        if (k.replace(/[\s\-_.]/g, '').replace(/^TURNO/, '') === headCompact) {
          return eq;
        }
      }
    }
  }

  // 5. Si la celda ya contiene directamente un rango horario (ej: "06:00 a 14:00", "2:00 p.m. - 9:00 p.m.")
  const ivCode = parseTimeIntervalMinutes(rawCode);
  if (ivCode) {
    for (const eq of equivMap.values()) {
      const ivEq = parseTimeIntervalMinutes(eq.horario);
      if (ivEq && ivEq.start === ivCode.start && ivEq.end === ivCode.end) {
        return eq;
      }
    }
    return {
      codigo: cleanKey,
      descripcion: 'Horario Programado Directo',
      horario: rawCode.replace(/\u00A0/g, ' ').replace(/\s+/g, ' ').trim(),
      categoria: 'operativo'
    };
  }

  return undefined;
}

const NAME_STOP_WORDS = new Set(['de', 'del', 'la', 'las', 'los', 'san', 'y', 'e']);

/**
 * Compara si dos nombres corresponden al mismo colaborador con tolerancia a:
 * - Mayúsculas/minúsculas y tildes
 * - Espacios redundantes
 * - Orden de apellidos y nombres (ej: "Juan Pérez Gómez" vs "Pérez Gómez Juan")
 */
export function areNamesMatching(nameA: string, nameB: string): { match: boolean; confidence: number } {
  const normA = normalizeName(nameA);
  const normB = normalizeName(nameB);

  if (!normA || !normB) return { match: false, confidence: 0 };
  if (normA === normB) return { match: true, confidence: 1.0 };

  const rawTokensA = normA.split(' ').filter(t => t.length > 1);
  const rawTokensB = normB.split(' ').filter(t => t.length > 1);
  const tokensA = rawTokensA.filter(t => !NAME_STOP_WORDS.has(t));
  const tokensB = rawTokensB.filter(t => !NAME_STOP_WORDS.has(t));
  const effA = tokensA.length > 0 ? tokensA : rawTokensA;
  const effB = tokensB.length > 0 ? tokensB : rawTokensB;

  if (effA.length === 0 || effB.length === 0) return { match: false, confidence: 0 };

  // Comprueba si contienen exactamente las mismas palabras sin importar el orden
  if (effA.length === effB.length) {
    const sortedA = [...effA].sort().join(' ');
    const sortedB = [...effB].sort().join(' ');
    if (sortedA === sortedB) {
      return { match: true, confidence: 0.98 };
    }
  }

  // Coincidencia por subcadena directa (ej: "carlos andres gonzalez" dentro de "carlos andres gonzalez perez")
  if (normA.length >= 6 && normB.length >= 6 && Math.min(effA.length, effB.length) >= 2) {
    if (normA.includes(normB) || normB.includes(normA)) {
      return { match: true, confidence: 0.95 };
    }
  }

  // Intersección de palabras significativas
  const setB = new Set(effB);
  const intersection = effA.filter(token => setB.has(token));
  const minLen = Math.min(effA.length, effB.length);
  const ratio = minLen > 0 ? intersection.length / minLen : 0;

  // Si coinciden todas las palabras de la cadena más corta (ej: "julian andres morales" dentro de "julian andres morales duarte")
  if (minLen >= 2 && intersection.length === minLen) {
    return { match: true, confidence: 0.95 };
  }

  // Si coinciden al menos 2 palabras significativas y el ratio es >= 0.60
  if (intersection.length >= 2 && ratio >= 0.6) {
    return { match: true, confidence: ratio };
  }

  return { match: false, confidence: ratio };
}

/**
 * Detecta si en el maestro de colaboradores existen dos o más personas con el mismo nombre o
 * nombres ambiguos con cédulas diferentes.
 */
export function detectAmbiguitiesInMaster(collaborators: Collaborator[]): SystemAlert[] {
  const alerts: SystemAlert[] = [];
  const normalizedMap = new Map<string, Collaborator[]>();

  for (const c of collaborators) {
    const norm = normalizeName(c.nombreCompleto);
    if (!norm) continue;
    const existing = normalizedMap.get(norm) || [];
    existing.push(c);
    normalizedMap.set(norm, existing);
  }

  normalizedMap.forEach((list, normKey) => {
    if (list.length > 1) {
      const distinctCedulas = new Set(list.map(c => canonicalNumericCedulaKey(c.cedula)).filter(Boolean));
      if (distinctCedulas.size > 1) {
        alerts.push({
          id: `amb-${normKey}-${Date.now()}`,
          tipo: 'ambiguedad_nombre',
          nivel: 'alto',
          titulo: `Homónimo / Ambigüedad crítica detectada: "${list[0].nombreCompleto}"`,
          mensaje: `Se encontraron ${list.length} colaboradores con nombres idénticos o equivalentes pero distintas cédulas (${list.map(c => cleanCedula(c.cedula)).join(', ')}).`,
          detalle: `Para evitar asignar turnos de forma errónea, la asignación automática requiere revisión manual del administrador en los archivos fuentes.`,
          fechaRegistro: new Date().toISOString()
        });
      }
    }
  });

  return alerts;
}

/**
 * Realiza la búsqueda integral de turnos para un colaborador a partir de su cédula o nombre.
 */
export function queryShiftsByCedula(
  inputCedula: string,
  collaborators: Collaborator[],
  shifts: ShiftRecord[],
  equivalences: Map<string, ShiftEquivalence>,
  existingAlerts: SystemAlert[] = []
): { result?: QueryResult; error?: string; isAmbiguous?: boolean; alertTriggered?: SystemAlert } {
  const rawInput = (inputCedula || '').trim();
  const targetCedula = cleanCedula(rawInput);

  if (!rawInput && !targetCedula) {
    return { error: 'Por favor ingresa un número de cédula válido.' };
  }

  // 1. Buscar en el maestro de colaboradores por cédula (tolerando ceros a la izquierda)
  let foundCollaborators = collaborators.filter(c => cedulasEqual(c.cedula, targetCedula));

  // 2. Si no se encontró por cédula directa, verificar si ingresó el nombre o coincidencia por nombre
  const inputLooksPurelyNumeric =
    /^\d{4,}$/.test(targetCedula) &&
    !/[a-z]{3,}/i.test(rawInput.replace(/^(?:c\.?\s*c\.?|t\.?\s*i\.?|c\.?\s*e\.?|doc(?:umento)?|ced(?:ula)?|id)\s*[:.\-#/\s]*/i, ''));

  if (foundCollaborators.length === 0 && rawInput.length >= 3 && !inputLooksPurelyNumeric) {
    const nameMatches = collaborators.filter(c => {
      const match = areNamesMatching(c.nombreCompleto, rawInput);
      return match.match && match.confidence >= 0.7;
    });

    if (nameMatches.length > 0) {
      foundCollaborators = nameMatches;
    }
  }

  // 3. Si aún no está en el Maestro pero sí está en los Turnos cargados
  if (foundCollaborators.length === 0) {
    // Buscar si hay turnos con esa cédula o ese nombre
    const shiftMatches = shifts.filter(s => {
      const sc = cleanCedula(s.cedula || '');
      if (isExplicitValidCedula(sc) && targetCedula) {
        if (cedulasEqual(sc, targetCedula)) return true;
        if (inputLooksPurelyNumeric) return false;
      }
      if (inputLooksPurelyNumeric) return false;
      const check = areNamesMatching(s.nombreColaborador, rawInput);
      return check.match && check.confidence >= 0.7;
    });

    if (shiftMatches.length > 0) {
      // Sintetizar colaborador a partir del registro del turno encontrado
      const first = shiftMatches[0];
      const synthesizedColab: Collaborator = {
        cedula: first.cedula ? cleanCedula(first.cedula) : (targetCedula || 'S/C'),
        nombreCompleto: first.nombreColaborador,
        cargoDefault: first.cargo || 'Colaborador de Planta',
        funcionesDefault: first.funciones,
        jefeDefault: first.coordinador?.nombre
          ? {
              nombre: first.coordinador.nombre,
              telefono: first.coordinador.telefono,
              fotoUrl: first.coordinador.fotoUrl
            }
          : undefined
      };
      foundCollaborators = [synthesizedColab];
    }
  }

  if (foundCollaborators.length === 0) {
    return {
      error: `No se encontró ningún colaborador registrado con la identificación "${inputCedula}". Verifica el número o contacta al administrador de talento humano.`
    };
  }

  const collaborator = foundCollaborators[0];

  // 4. Buscar turnos correspondientes en el archivo de programación
  const matchedShifts: ShiftRecord[] = [];
  const unknownCodesDetected = new Set<string>();
  const colabCedulaClean = cleanCedula(collaborator.cedula);
  let matchedByNameWithoutCedula = false;

  for (const shift of shifts) {
    let isMatch = false;
    const shiftCedulaClean = cleanCedula(shift.cedula || '');

    // 4.1 Si el turno tiene cédula explícita válida (>=4 dígitos) y el colaborador también, exigir coincidencia de cédula
    if (isExplicitValidCedula(shiftCedulaClean) && colabCedulaClean) {
      isMatch = cedulasEqual(shiftCedulaClean, colabCedulaClean);
    } else {
      // 4.2 Solo si falta alguna cédula, coincidir por nombre normalizado verificando que no haya mejor coincidencia con otro colaborador
      const check = areNamesMatching(shift.nombreColaborador, collaborator.nombreCompleto);
      if (check.match) {
        const betterOther = collaborators.some(other => {
          if (cedulasEqual(other.cedula, colabCedulaClean)) return false;
          const otherCheck = areNamesMatching(shift.nombreColaborador, other.nombreCompleto);
          return otherCheck.match && otherCheck.confidence > check.confidence;
        });
        if (!betterOther) {
          isMatch = true;
          matchedByNameWithoutCedula = true;
        }
      }
    }

    if (isMatch) {
      const codeKey = (shift.codigoTurno || '').trim().toUpperCase();
      const equiv = findEquivalenceForCode(codeKey, equivalences);

      let resolvedCoord = shift.coordinador;
      if (!resolvedCoord?.nombre && collaborator.jefeDefault?.nombre) {
        resolvedCoord = {
          id: buildCoordinatorId(collaborator.jefeDefault.nombre),
          nombre: collaborator.jefeDefault.nombre,
          telefono: collaborator.jefeDefault.telefono,
          fotoUrl: collaborator.jefeDefault.fotoUrl
        };
      } else if (resolvedCoord?.nombre && (!resolvedCoord.telefono || !resolvedCoord.fotoUrl) && collaborator.jefeDefault) {
        const sameBoss =
          !collaborator.jefeDefault.nombre ||
          areNamesMatching(resolvedCoord.nombre, collaborator.jefeDefault.nombre).match;
        if (sameBoss) {
          resolvedCoord = {
            ...resolvedCoord,
            telefono: resolvedCoord.telefono || collaborator.jefeDefault.telefono,
            fotoUrl: resolvedCoord.fotoUrl || collaborator.jefeDefault.fotoUrl
          };
        }
      }

      const resolvedCargo =
        !isGenericShiftCargo(shift.cargo)
          ? shift.cargo
          : collaborator.cargoDefault && !isGenericShiftCargo(collaborator.cargoDefault)
          ? collaborator.cargoDefault
          : shift.cargo || collaborator.cargoDefault || 'Colaborador de Planta';

      const resolvedShift: ShiftRecord = {
        ...shift,
        cargo: resolvedCargo,
        funciones: shift.funciones || collaborator.funcionesDefault,
        coordinador: resolvedCoord,
        equivalencia: equiv,
        esCodigoDesconocido: !equiv && codeKey.length > 0
      };

      if (!equiv && codeKey.length > 0) {
        unknownCodesDetected.add(codeKey);
      }

      matchedShifts.push(resolvedShift);
    }
  }

  // 5. Verificar ambigüedad de homónimo EXACTO únicamente si los turnos dependieron de coincidencia sin cédula
  if (matchedByNameWithoutCedula) {
    const exactHomonyms = collaborators.filter(c => {
      if (cedulasEqual(c.cedula, collaborator.cedula)) return false;
      const match = areNamesMatching(c.nombreCompleto, collaborator.nombreCompleto);
      return match.match && match.confidence >= 0.98;
    });

    if (exactHomonyms.length > 0) {
      const alert: SystemAlert = {
        id: `amb-query-${collaborator.cedula}`,
        tipo: 'ambiguedad_nombre',
        nivel: 'alto',
        titulo: `Coincidencia ambigua para ${collaborator.nombreCompleto}`,
        mensaje: `La cédula ${collaborator.cedula} tiene coincidencia exacta de nombre con otra cédula (${exactHomonyms.map(c => c.cedula).join(', ')}) en turnos sin número de cédula.`,
        detalle: 'El sistema ha bloqueado la entrega automática para no asignar turnos cruzados. Se notificó al administrador.',
        fechaRegistro: new Date().toISOString()
      };

      return {
        isAmbiguous: true,
        error: `Atención: Se detectó un homónimo exacto para ${collaborator.nombreCompleto} (cédula ${collaborator.cedula}) y la programación no incluye cédula en esas filas. Contacta al administrador.`,
        alertTriggered: alert
      };
    }
  }

  // Ordenar cronológicamente (más antiguo o actual a más futuro)
  matchedShifts.sort((a, b) => {
    return new Date(a.fecha).getTime() - new Date(b.fecha).getTime();
  });

  // Agrupar líneas únicas asignadas
  const lineasAsignadas = Array.from(new Set(matchedShifts.map(s => s.linea).filter(Boolean)));

  // Determinar próximo turno (el más cercano a hoy o el primero de la lista si todos son futuros)
  const now = new Date();
  now.setHours(0, 0, 0, 0);

  const upcomingShifts = matchedShifts.filter(s => {
    const d = new Date(s.fecha + 'T00:00:00');
    return !isNaN(d.getTime()) && d >= now;
  });

  const proximoTurno = upcomingShifts.length > 0 ? upcomingShifts[0] : matchedShifts[0];

  // Crear alertas si hay códigos desconocidos encontrados en la programación
  const alerts: SystemAlert[] = [];
  if (unknownCodesDetected.size > 0) {
    alerts.push({
      id: `unk-codes-${Date.now()}`,
      tipo: 'codigo_no_encontrado',
      nivel: 'medio',
      titulo: `Códigos no definidos en tabla de equivalencias`,
      mensaje: `El colaborador ${collaborator.nombreCompleto} tiene turnos con códigos no reconocidos: ${Array.from(unknownCodesDetected).join(', ')}.`,
      detalle: `Revisa la tabla de equivalencias del Excel para registrar estos códigos.`,
      fechaRegistro: new Date().toISOString()
    });
  }

  const esOperarioProductividad = isCollaboratorProductivityOperator(collaborator, matchedShifts);
  const personalLinea = esOperarioProductividad
    ? buildLineRosterForCollaborator(collaborator, matchedShifts, shifts, equivalences)
    : [];

  return {
    result: {
      colaborador: collaborator,
      turnos: matchedShifts,
      lineasAsignadas,
      totalTurnos: matchedShifts.length,
      proximoTurno,
      alertasAsociadas: alerts,
      esOperarioProductividad,
      personalLinea
    }
  };
}

function normalizeShiftCodeForMatch(code: string): string {
  return String(code || '')
    .replace(/\u00A0/g, ' ')
    .trim()
    .toUpperCase()
    .replace(/^TURNO\s*/i, '')
    .replace(/[\s\-_.]/g, '');
}

function normalizeTimeRangeTokens(text: string): string {
  return String(text || '')
    .toLowerCase()
    .replace(/\u00A0/g, ' ')
    .replace(/\./g, '')
    .replace(/(\d{1,2})h(\d{2})/g, '$1:$2')
    .replace(/\b([ap])\s+m\b/g, '$1m')
    .replace(/\s+/g, ' ')
    .trim();
}

function compactHorarioForCompare(text: string): string {
  return normalizeTimeRangeTokens(text)
    .replace(/\s+(?:a|al|hasta)\s+/g, '')
    .replace(/[\s\-–/]/g, '');
}

function stripTimePrefixLabel(text: string): string {
  let prev = text.trim();
  for (let i = 0; i < 4; i++) {
    const next = prev
      .replace(/^(?:turno\s*\d+|t\s*\d+|franja(?:\s*horaria)?|horario(?:\s*laboral)?|jornada)\s*(?:[:\-–]\s*|\s+(?=[(\[\d]))/i, '')
      .replace(/^(?:de|desde)\s+/i, '')
      .replace(/^\(([^()]+)\)$/, '$1')
      .trim();
    if (next === prev) break;
    prev = next;
  }
  return prev;
}

function parseClockTokenWithMeridiem(raw: string): { minutes: number; hasMeridiem: boolean; meridiem: string } | null {
  const clean = stripTimePrefixLabel(normalizeTimeRangeTokens(raw)).replace(/^[(\[]\s*|\s*[)\]]$/g, '').trim();
  // Priorizar tokens horarios explícitos (con :mm o am/pm/m) sobre enteros sueltos (ej: "turno 1: 10:00 pm")
  const explicitMatch = clean.match(/(\d{1,2})(?::(\d{2}))\s*(am|pm|m)?\b|(\d{1,2})\s*(am|pm|m)\b/);
  let hourStr: string | undefined;
  let minStr: string | undefined;
  let merStr = '';
  if (explicitMatch) {
    if (explicitMatch[1] !== undefined) {
      hourStr = explicitMatch[1];
      minStr = explicitMatch[2];
      merStr = explicitMatch[3] || '';
    } else {
      hourStr = explicitMatch[4];
      merStr = explicitMatch[5] || '';
    }
  } else {
    const bareMatch = clean.match(/\b(\d{1,2})\b/);
    if (!bareMatch) return null;
    hourStr = bareMatch[1];
  }
  if (!hourStr) return null;

  let hour = parseInt(hourStr, 10);
  const mins = minStr ? parseInt(minStr, 10) : 0;
  if (mins < 0 || mins > 59) return null;
  if (hour === 24 && mins === 0) {
    return { minutes: 0, hasMeridiem: true, meridiem: '24h' };
  }
  const meridiem = merStr;
  const hasMeridiem = Boolean(meridiem) || hour >= 13 || hour === 0;
  if (meridiem === 'pm' && hour < 12) hour += 12;
  if (meridiem === 'am' && hour === 12) hour = 0;
  if (meridiem === 'm' && hour !== 12) hour = hour < 12 ? hour : 12;
  if (hour < 0 || hour > 23) return null;
  return { minutes: hour * 60 + mins, hasMeridiem, meridiem };
}

function parseSingleClockMinutes(raw: string): number | null {
  return parseClockTokenWithMeridiem(raw)?.minutes ?? null;
}

export function parseTimeIntervalMinutes(horario?: string): { start: number; end: number } | null {
  if (!horario) return null;
  const clean = stripTimePrefixLabel(normalizeTimeRangeTokens(horario));

  // Extraer primero un rango explícito con formato horario (con ":" o "am/pm/m") si viene dentro de texto/paréntesis
  const explicitRangeMatch = clean.match(
    /(\d{1,2}(?::\d{2})?\s*(?:am|pm|m)?)\s*(?:-|–|\ba\b|\bal\b|\bhasta\b|\/)\s*(\d{1,2}(?::\d{2})?\s*(?:am|pm|m)?)/i
  );
  const parts = explicitRangeMatch
    ? [explicitRangeMatch[1].trim(), explicitRangeMatch[2].trim()]
    : clean.split(/\s*(?:-|–|\ba\b|\bal\b|\bhasta\b|\/)\s*/i).map((p) => p.trim()).filter(Boolean);
  if (parts.length < 2) return null;

  const sTok = parseClockTokenWithMeridiem(parts[0]);
  const eTok = parseClockTokenWithMeridiem(parts[1]);
  if (!sTok || !eTok) return null;

  let start = sTok.minutes;
  let endRaw = eTok.minutes;

  // Inferir AM/PM en abreviaturas de planta sin meridiem explícito (ej: "6-2", "2-10", "10-6", "9-6 a.m.")
  if (!sTok.hasMeridiem && !eTok.hasMeridiem) {
    if (start >= 360 && start <= 660 && endRaw >= 60 && endRaw <= 300) {
      // "6 a 2" -> 06:00 a 14:00, "8 a 4" -> 08:00 a 16:00
      endRaw += 720;
    } else if (start >= 60 && start <= 300 && endRaw >= 420 && endRaw <= 720) {
      // "2 a 10" -> 14:00 a 22:00
      start += 720;
      endRaw += 720;
    } else if (start >= 540 && start <= 660 && endRaw >= 300 && endRaw <= 420) {
      // "10 a 6" -> 22:00 a 06:00
      start += 720;
    }
  } else if (!sTok.hasMeridiem && eTok.meridiem === 'am' && start >= 480 && start <= 719 && endRaw <= 480) {
    // "9:00 - 6:00 a.m." -> 21:00 a 06:00
    start += 720;
  } else if (!sTok.hasMeridiem && eTok.meridiem === 'pm' && start >= 60 && start <= 480 && endRaw - start > 720) {
    // "2 - 10 p.m." -> 14:00 a 22:00
    start += 720;
  }

  const end = endRaw <= start ? endRaw + 1440 : endRaw;
  return { start, end };
}

function computeTimeOverlapMinutes(
  a: { start: number; end: number },
  b: { start: number; end: number }
): number {
  let maxOverlap = 0;
  for (const offset of [-1440, 0, 1440]) {
    const s = Math.max(a.start, b.start + offset);
    const e = Math.min(a.end, b.end + offset);
    if (e > s) maxOverlap = Math.max(maxOverlap, e - s);
  }
  return maxOverlap;
}

function isHorarioCompatibleWithShift(noteHorario?: string, shiftHorario?: string): boolean {
  const ivNote = parseTimeIntervalMinutes(noteHorario);
  const ivShift = parseTimeIntervalMinutes(shiftHorario);
  if (ivNote && ivShift) {
    if (computeTimeOverlapMinutes(ivNote, ivShift) > 0) return true;
    // Tolerar capacitación/reunión justo antes o después del turno (hasta 180 min)
    for (const offset of [-1440, 0, 1440]) {
      const ns = ivNote.start + offset;
      const ne = ivNote.end + offset;
      if (Math.abs(ns - ivShift.start) <= 180 || Math.abs(ne - ivShift.start) <= 120 || Math.abs(ns - ivShift.end) <= 120) {
        return true;
      }
    }
    return false;
  }

  // Si la nota solo indica una hora puntual (ej: "9:00 p.m."), verificar si cae dentro o cerca del turno
  const singleMin = parseSingleClockMinutes(noteHorario || '');
  if (singleMin !== null && ivShift) {
    for (const offset of [-1440, 0, 1440]) {
      const pt = singleMin + offset;
      if (pt >= ivShift.start - 180 && pt <= ivShift.end + 120) return true;
    }
  }
  return false;
}

function parseStartHourFromHorario(horario?: string): number | null {
  const min = parseSingleClockMinutes(horario || '');
  return min !== null ? Math.floor(min / 60) % 24 : null;
}

function isShiftWildcardText(rawText: string): boolean {
  const normText = normalizeName(rawText);
  return (
    normText === 'todos' ||
    normText === 'todas' ||
    normText === 'general' ||
    normText === 'todos los turnos' ||
    normText === 'todas las jornadas' ||
    normText === 'aplica todos' ||
    normText === 'cualquiera'
  );
}

function doShiftCodesMatch(
  shiftCode: string,
  noteTurno?: string,
  shiftEquiv?: ShiftEquivalence
): boolean {
  const rawNote = String(noteTurno || '').replace(/\u00A0/g, ' ').trim();
  if (!rawNote) return true;

  if (isShiftWildcardText(rawNote)) {
    return true;
  }

  const rawShiftHead = String(shiftCode || '').split(/\s+-\s+|\(|:(?!\d{2})/)[0].trim();
  const target = normalizeShiftCodeForMatch(shiftCode);
  const targetHead = normalizeShiftCodeForMatch(rawShiftHead);
  if (!target && !targetHead) return false;

  const targetNumericSuffix =
    target.match(/^T(\d+)$/)?.[1] || targetHead.match(/^T(\d+)$/)?.[1] || '';

  const equivDescNorm = shiftEquiv?.descripcion
    ? normalizeName(shiftEquiv.descripcion).replace(/^turno\s+/, '').trim()
    : '';
  const equivHorarioNorm = shiftEquiv?.horario
    ? compactHorarioForCompare(shiftEquiv.horario)
    : '';
  const startHour = parseStartHourFromHorario(shiftEquiv?.horario);

  const tokens = rawNote
    .split(/[,;/|&\n]+|\by\b/i)
    .flatMap((t) => {
      const trimmed = t.trim();
      if (!trimmed) return [];
      // Si viene "T1 - T18" o "TURNO 1 - TURNO 2", separar ambos códigos sin partir rangos horarios ("6-2", "2-10", "10-6", "6:00 a.m - 2:00 p.m.")
      if (
        !parseTimeIntervalMinutes(trimmed) &&
        /^(?:TURNO\s*\d+|T\d+)(?:\s*-\s*(?:TURNO\s*\d+|T\d+))+$/i.test(trimmed)
      ) {
        return trimmed.split(/\s*-\s*/).map((s) => s.trim()).filter(Boolean);
      }
      return [trimmed];
    });

  for (const rawTok of tokens) {
    if (isShiftWildcardText(rawTok)) return true;

    const isTimeIntervalToken = Boolean(parseTimeIntervalMinutes(rawTok));
    const dashParts = isTimeIntervalToken ? [] : rawTok.split(/\s+-\s+/).map((p) => p.trim()).filter(Boolean);
    const headPart = rawTok.split(/\s+-\s+|\(|:(?!\d{2})/)[0].trim();
    const parenPart = rawTok.match(/\(([^)]+)\)/)?.[1]?.trim() || '';

    for (const candidate of [rawTok, headPart, parenPart, ...dashParts]) {
      if (!candidate) continue;
      const candNorm = normalizeShiftCodeForMatch(candidate);
      if (candNorm === target || (Boolean(targetHead) && candNorm === targetHead)) {
        return true;
      }

      // Tolerar "1" / "TURNO 1" contra "T1" (sin confundir "1" con "T10")
      if (targetNumericSuffix && candNorm === targetNumericSuffix) {
        return true;
      }

      // Coincidir contra descripción de equivalencia (ej. "Mañana" <-> "Turno Mañana")
      const candWords = normalizeName(candidate).replace(/^turno\s+/, '').trim();
      if (equivDescNorm && candWords && (candWords === equivDescNorm || (candWords.length >= 4 && equivDescNorm.includes(candWords)))) {
        return true;
      }

      // Coincidir contra horario de equivalencia (exigir coincidencia exacta de rango horario cuando ambos son intervalos)
      if (equivHorarioNorm) {
        const ivShift = parseTimeIntervalMinutes(shiftEquiv?.horario);
        const ivCand = parseTimeIntervalMinutes(candidate);
        if (ivShift && ivCand) {
          if (ivShift.start === ivCand.start && ivShift.end === ivCand.end) {
            return true;
          }
          continue;
        }
        const candHorarioNorm = compactHorarioForCompare(candidate);
        if (
          candHorarioNorm.length >= 9 &&
          (candHorarioNorm === equivHorarioNorm || equivHorarioNorm.includes(candHorarioNorm) || candHorarioNorm.includes(equivHorarioNorm))
        ) {
          return true;
        }
      }

      // Respaldo semántico cuando la hoja usa palabras como "Mañana", "Tarde", "Noche", "Diurno", "Nocturno"
      if (startHour !== null && candWords) {
        if ((candWords === 'manana' || candWords === 'am' || candWords === 'diurno' || candWords === 'dia') && startHour >= 5 && startHour < 12) {
          return true;
        }
        if ((candWords === 'tarde' || candWords === 'pm') && startHour >= 12 && startHour < 18) {
          return true;
        }
        if ((candWords === 'noche' || candWords === 'nocturno' || candWords === 'madrugada') && (startHour >= 18 || startHour < 5)) {
          return true;
        }
      }
    }
  }
  return false;
}

function formatTrainingNoteLabel(note: TrainingNote): string {
  const cap = (note.capacitacion || '').trim();
  const horario = (note.horario || '').trim();
  if (cap && horario) {
    const capCompact = compactHorarioForCompare(cap);
    const horarioCompact = compactHorarioForCompare(horario);
    if (horarioCompact.length >= 4 && capCompact.includes(horarioCompact)) {
      return cap;
    }
    return `${cap} · Horario: ${horario}`;
  }
  if (cap) return cap;
  if (horario) return `Capacitación o reunión adicional · Horario: ${horario}`;
  return '';
}

function isGroupWildcardPersonText(text: string): boolean {
  const norm = normalizeName(text);
  if (!norm) return true;
  return (
    norm === 'todos' ||
    norm === 'todas' ||
    norm === 'todo el personal' ||
    norm === 'todos los colaboradores' ||
    norm === 'toda la planta' ||
    norm === 'personal de planta' ||
    norm === 'general' ||
    norm === 'equipo' ||
    norm === 'todos los turnos'
  );
}

function doesNoteMatchCollaborator(
  shiftNormName: string,
  shiftRawName: string,
  shiftCedula: string,
  noteCedulas: string[],
  noteNameCandidates: string[],
  rawNombrePersona?: string
): boolean {
  if (rawNombrePersona && isGroupWildcardPersonText(rawNombrePersona)) {
    return true;
  }

  if (noteCedulas.length > 0) {
    if (shiftCedula && noteCedulas.includes(shiftCedula)) return true;
    if (noteNameCandidates.length === 0) return false;
  }

  if (noteNameCandidates.length > 0) {
    return noteNameCandidates.some((cand) => {
      if (isGroupWildcardPersonText(cand)) return true;
      const m = areNamesMatching(shiftRawName, cand);
      if (m.match) return true;
      const nc = normalizeName(cand);
      if (shiftNormName && nc && nc.length >= 4 && (shiftNormName.includes(nc) || nc.includes(shiftNormName))) {
        return true;
      }
      // Tolerar coincidencia exacta por un apellido + primer nombre aunque vengan iniciales sueltas
      const shiftTokens = shiftNormName.split(' ').filter((t) => t.length >= 2);
      const candTokens = nc.split(' ').filter((t) => t.length >= 2);
      if (candTokens.length >= 2 && shiftTokens.length >= 2) {
        const shared = candTokens.filter((t) => shiftTokens.includes(t));
        if (shared.length >= 2) return true;
      }
      return false;
    });
  }

  return true;
}

/**
 * Cruza las notas de capacitación leídas de la pestaña "Notas adicionales" contra los turnos programados,
 * asignando la nota con su capacitación/reunión y horario. Cuando la nota nombra a la persona en una fecha
 * y horario específico, se vincula directamente a su turno de esa fecha aunque su código de turno sea diferente.
 */
export function applyTrainingNotesToShifts(
  shifts: ShiftRecord[],
  notes: TrainingNote[],
  collaborators: Collaborator[] = [],
  equivalences: ShiftEquivalence[] = []
): { shifts: ShiftRecord[]; matchedCount: number } {
  if (!notes || notes.length === 0 || shifts.length === 0) {
    return { shifts, matchedCount: 0 };
  }

  const equivMap = new Map<string, ShiftEquivalence>();
  for (const eq of equivalences) {
    if (eq?.codigo) equivMap.set(eq.codigo.trim().toUpperCase(), eq);
  }

  const cedulaByNormName = new Map<string, string>();
  const collaboratorsWithCedula: Array<{ cedula: string; nombreCompleto: string }> = [];
  for (const c of collaborators) {
    const cc = cleanCedula(c.cedula);
    const nn = normalizeName(c.nombreCompleto);
    if (cc && nn) {
      cedulaByNormName.set(nn, cc);
      collaboratorsWithCedula.push({ cedula: cc, nombreCompleto: c.nombreCompleto });
    }
  }

  const resolveCedulaForShift = (shift: ShiftRecord, shiftNormName: string): string => {
    const direct = cleanCedula(shift.cedula || '');
    if (direct) return direct;
    const exact = cedulaByNormName.get(shiftNormName);
    if (exact) return exact;

    let bestMatchCedula = '';
    let bestConfidence = 0;
    for (const c of collaboratorsWithCedula) {
      const m = areNamesMatching(shift.nombreColaborador, c.nombreCompleto);
      if (m.match && m.confidence > bestConfidence) {
        bestConfidence = m.confidence;
        bestMatchCedula = c.cedula;
      }
    }
    return bestMatchCedula;
  };

  // Pre-calcular meta de cada turno y contar cuántos turnos tiene cada persona en cada fecha
  const shiftMeta = shifts.map((shift) => {
    const normName = normalizeName(shift.nombreColaborador);
    const cedula = resolveCedulaForShift(shift, normName);
    const equiv = shift.equivalencia || findEquivalenceForCode(shift.codigoTurno, equivMap);
    const personKey = cedula || normName || shift.id;
    return { shift, normName, cedula, equiv, personKey };
  });

  const shiftsByPersonAndDate = new Map<string, number[]>();
  shiftMeta.forEach((m, idx) => {
    const key = `${m.personKey}::${m.shift.fecha}`;
    const arr = shiftsByPersonAndDate.get(key) || [];
    arr.push(idx);
    shiftsByPersonAndDate.set(key, arr);
  });

  const labelsByShiftIdx = new Map<number, string[]>();
  const addLabelToShift = (idx: number, label: string) => {
    if (!label) return;
    const arr = labelsByShiftIdx.get(idx) || [];
    if (!arr.includes(label)) {
      arr.push(label);
      labelsByShiftIdx.set(idx, arr);
    }
  };

  for (const note of notes) {
    const label = formatTrainingNoteLabel(note);
    if (!label) continue;

    const noteCedulas = note.cedula
      ? note.cedula
          .split(/[\n,;/|]+/)
          .map((c) => cleanCedula(c))
          .filter((c) => c.length >= 3)
      : [];
    const noteNameCandidates = note.nombrePersona
      ? note.nombrePersona
          .split(/[\n,;/|•]+/)
          .map((p) => p.replace(/^\s*(?:\d+[.)-]|\*|-)\s*/, '').trim())
          .filter((p) => p.length >= 3)
      : [];

    const hasExplicitPerson =
      noteCedulas.length > 0 ||
      (noteNameCandidates.length > 0 && !(note.nombrePersona && isGroupWildcardPersonText(note.nombrePersona)));

    if (hasExplicitPerson) {
      // Para cada persona en sus fechas candidatas: no descartar una novedad nominal por diferencias de salón/área
      const candidateIndicesByPersonDate = new Map<string, number[]>();

      shiftMeta.forEach((m, idx) => {
        if (note.fecha && m.shift.fecha !== note.fecha) return;
        const personOk = doesNoteMatchCollaborator(
          m.normName,
          m.shift.nombreColaborador,
          m.cedula,
          noteCedulas,
          noteNameCandidates,
          note.nombrePersona
        );
        if (!personOk) return;

        const key = `${m.personKey}::${m.shift.fecha}`;
        const list = candidateIndicesByPersonDate.get(key) || [];
        list.push(idx);
        candidateIndicesByPersonDate.set(key, list);
      });

      for (const indices of candidateIndicesByPersonDate.values()) {
        // Si tiene varios turnos en esa misma fecha, priorizar coincidencia de código, horario o área/línea
        if (indices.length > 1) {
          const codeMatches = note.codigoTurno
            ? indices.filter((idx) =>
                doShiftCodesMatch(shiftMeta[idx].shift.codigoTurno, note.codigoTurno, shiftMeta[idx].equiv)
              )
            : [];
          if (codeMatches.length > 0) {
            codeMatches.forEach((idx) => addLabelToShift(idx, label));
            continue;
          }

          const timeMatches = note.horario
            ? indices.filter((idx) => isHorarioCompatibleWithShift(note.horario, shiftMeta[idx].equiv?.horario))
            : [];
          if (timeMatches.length > 0) {
            timeMatches.forEach((idx) => addLabelToShift(idx, label));
            continue;
          }

          const lineMatches = note.linea
            ? indices.filter((idx) => scoreAreaMatch(shiftMeta[idx].shift.linea, note.linea) > 0)
            : [];
          if (lineMatches.length > 0) {
            lineMatches.forEach((idx) => addLabelToShift(idx, label));
            continue;
          }
        }

        // Si tiene un único turno en esa fecha (lo habitual cuando su turno cambió por la novedad/capacitación),
        // vincular directamente el registro de esa fecha con el nombre real de la capacitación y horario
        indices.forEach((idx) => addLabelToShift(idx, label));
      }
      continue;
    }

    // Caso nota grupal / sin persona específica: cruzar por fecha + turno (o compatibilidad horaria) + área/cargo
    const isWildcardPerson = Boolean(note.nombrePersona && isGroupWildcardPersonText(note.nombrePersona));
    shiftMeta.forEach((m, idx) => {
      if (note.fecha && m.shift.fecha !== note.fecha) return;

      const codeOk = note.codigoTurno
        ? doShiftCodesMatch(m.shift.codigoTurno, note.codigoTurno, m.equiv) ||
          Boolean(note.horario && isHorarioCompatibleWithShift(note.horario, m.equiv?.horario))
        : !isWildcardPerson && note.horario && m.equiv?.horario && parseTimeIntervalMinutes(m.equiv.horario)
        ? isHorarioCompatibleWithShift(note.horario, m.equiv.horario)
        : true;
      if (!codeOk) return;

      if (note.linea) {
        const lineScore = scoreAreaMatch(m.shift.linea, note.linea);
        const cargoFuncScore = lineScore === 0
          ? scoreAreaMatch(`${m.shift.cargo || ''} ${m.shift.funciones || ''}`, note.linea)
          : 0;
        if (lineScore === 0 && cargoFuncScore === 0) return;
      }

      addLabelToShift(idx, label);
    });
  }

  let matchedCount = 0;
  const enrichedShifts = shiftMeta.map((m, idx) => {
    const labels = labelsByShiftIdx.get(idx);
    if (labels && labels.length > 0) {
      matchedCount++;
      return {
        ...m.shift,
        notaCapacitacion: labels.join(' | ')
      };
    }
    return m.shift;
  });

  return { shifts: enrichedShifts, matchedCount };
}

/**
 * Genera un identificador estable para un coordinador compatible con reglas de Firestore.
 */
export function buildCoordinatorId(nombre: string): string {
  const norm = normalizeName(nombre).replace(/\s+/g, '-').slice(0, 64);
  return norm ? `coord-${norm}` : 'coord-asignado';
}

const AREA_STOP_WORDS = new Set([
  'linea',
  'area',
  'seccion',
  'proceso',
  'zona',
  'sector',
  'planta',
  'produccion',
  'de',
  'la',
  'el',
  'los',
  'las',
  'y',
  'en',
  'del',
  'al'
]);

const GENERIC_SHIFT_LINE_PATTERNS = [
  'linea de produccion',
  'planta principal',
  'programacion',
  'programacion semanal',
  'programacion de turnos',
  'programacion turnos',
  'turnos',
  'general',
  'sin linea',
  'sin asignar',
  'hoja 1',
  'hoja1',
  'sheet1',
  'sheet 1',
  'base',
  'datos',
  'consolidado'
];

export function isGenericShiftLine(linea?: string): boolean {
  const norm = normalizeName(linea || '');
  if (!norm) return true;
  return GENERIC_SHIFT_LINE_PATTERNS.includes(norm);
}

const REST_SHIFT_CODES = new Set([
  'D',
  'DESC',
  'DESCANSO',
  'VAC',
  'VACACIONES',
  'LIBRE',
  'L',
  'INC',
  'INCAPACIDAD',
  'LIC',
  'LICENCIA',
  'CAL',
  'PERMISO',
  'PER'
]);

function stemSpanishAreaToken(token: string): string {
  if (token.length >= 6 && token.endsWith('es')) return token.slice(0, -2);
  if (token.length >= 5 && token.endsWith('s')) return token.slice(0, -1);
  return token;
}

/**
 * Evalúa si un área o línea del turno coincide con el área asignada al coordinador.
 * Devuelve 0 si no coincide, o un puntaje de especificidad (1 = general/todos, 4-6 = coincidencia específica).
 */
export function scoreAreaMatch(shiftLinea: string, coordinatorArea?: string): number {
  const rawCoordArea = String(coordinatorArea || '').replace(/\u00A0/g, ' ').trim();
  if (!rawCoordArea) return 1;

  const normFull = normalizeName(rawCoordArea);
  if (
    !normFull ||
    normFull === 'todos' ||
    normFull === 'todas' ||
    normFull === 'general' ||
    normFull === 'todas las lineas' ||
    normFull === 'todas las areas' ||
    normFull === 'toda la planta' ||
    normFull === 'todas las plantas' ||
    normFull === 'planta' ||
    normFull === 'produccion' ||
    normFull === 'planta produccion' ||
    normFull === 'planta de produccion' ||
    normFull === 'planta principal' ||
    normFull === 'operaciones'
  ) {
    return 1;
  }

  const normShift = normalizeName(shiftLinea);
  if (!normShift) return 0;

  const tokenizeAreaWords = (normText: string): string[] => {
    const collapsed = normText.replace(/\blinea\s*(\d+)\b/g, 'l$1');
    return collapsed
      .split(' ')
      .filter((t) => t && !AREA_STOP_WORDS.has(t))
      .map(stemSpanishAreaToken);
  };

  const shiftTokens = tokenizeAreaWords(normShift);

  const candidates = rawCoordArea
    .split(/[\n,;/|&]+|\by\b/i)
    .flatMap((part) => {
      const trimmed = part.trim();
      if (!trimmed) return [];
      // Separar rangos/listas de códigos de línea con guion (ej: "L1 - L2", "Línea 1 - Línea 2") sin romper "L1 - CALDOS"
      if (/^(?:l[ií]nea\s*|l)\s*\d+(?:\s*[-–]\s*(?:l[ií]nea\s*|l)\s*\d+)+$/i.test(trimmed)) {
        return trimmed.split(/\s*[-–]\s*/).map((s) => normalizeName(s)).filter(Boolean);
      }
      const norm = normalizeName(trimmed);
      return norm ? [norm] : [];
    });

  const hasWordBoundaryPhrase = (haystack: string, needle: string): boolean => {
    const escaped = needle.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    return new RegExp(`(?:^|\\s)${escaped}(?:$|\\s)`).test(haystack);
  };

  let bestScore = 0;

  for (const cand of candidates) {
    if (cand === 'todos' || cand === 'todas' || cand === 'general') {
      bestScore = Math.max(bestScore, 1);
      continue;
    }

    if (cand === normShift) {
      return 6;
    }

    if (
      cand.length >= 4 &&
      normShift.length >= 4 &&
      (hasWordBoundaryPhrase(normShift, cand) || hasWordBoundaryPhrase(cand, normShift))
    ) {
      bestScore = Math.max(bestScore, 5);
      continue;
    }

    // Abreviaturas comunes L1 <-> Linea 1
    const compactCand = cand.replace(/\s+/g, '');
    const compactShift = normShift.replace(/\s+/g, '');
    const candL = compactCand.match(/^(?:linea|l)(\d+)$/)?.[1];
    const shiftL = compactShift.match(/^(?:linea|l)(\d+)$/)?.[1];
    if (candL && shiftL && candL === shiftL) {
      bestScore = Math.max(bestScore, 5);
      continue;
    }

    const candTokens = tokenizeAreaWords(cand);
    if (candTokens.length > 0 && shiftTokens.length > 0) {
      // Si ambos especifican número de línea (L1 vs L2), nunca cruzar líneas distintas
      const candLineNums = candTokens.filter((t) => /^l\d+$/.test(t));
      const shiftLineNums = shiftTokens.filter((t) => /^l\d+$/.test(t));
      if (
        candLineNums.length > 0 &&
        shiftLineNums.length > 0 &&
        !candLineNums.some((ln) => shiftLineNums.includes(ln))
      ) {
        continue;
      }

      const allCandInShift = candTokens.every((t) => shiftTokens.includes(t));
      const allShiftInCand = shiftTokens.every((t) => candTokens.includes(t));
      if (allCandInShift || allShiftInCand) {
        bestScore = Math.max(bestScore, 5);
        continue;
      }

      // Exigir al menos 2 palabras significativas compartidas y >= 60% de cobertura mutua
      // para evitar falsos positivos de 1 sola palabra de familia (ej. "caldo" entre "CALDOS CUBOS" y "SACHET CALDOS")
      const sharedTokens = candTokens.filter((t) => shiftTokens.includes(t));
      const minCount = Math.min(candTokens.length, shiftTokens.length);
      if (sharedTokens.length >= 2 && minCount > 0 && sharedTokens.length / minCount >= 0.6) {
        bestScore = Math.max(bestScore, 4);
      }
    }
  }

  return bestScore;
}

function getSemanticBandInterval(text: string): { start: number; end: number } | null {
  const norm = normalizeName(text).replace(/^turno\s+/, '').trim();
  if (!norm) return null;
  if (
    norm === 'manana' ||
    norm === 'am' ||
    norm === 'diurno' ||
    norm === 'dia' ||
    norm === 'primero' ||
    norm === 'primer' ||
    norm === '1er' ||
    norm === 't1' ||
    norm === '1'
  ) {
    return { start: 360, end: 840 }; // 06:00 - 14:00
  }
  if (
    norm === 'tarde' ||
    norm === 'pm' ||
    norm === 'segundo' ||
    norm === '2do' ||
    norm === 't2' ||
    norm === '2'
  ) {
    return { start: 840, end: 1320 }; // 14:00 - 22:00
  }
  if (
    norm === 'noche' ||
    norm === 'nocturno' ||
    norm === 'madrugada' ||
    norm === 'tercero' ||
    norm === 'tercer' ||
    norm === '3er' ||
    norm === 't3' ||
    norm === '3'
  ) {
    return { start: 1320, end: 1800 }; // 22:00 - 06:00
  }
  return null;
}

function resolveCoordBandIntervals(
  coordCodigoTurno: string,
  equivMap: Map<string, ShiftEquivalence>
): Array<{ start: number; end: number }> {
  const intervals: Array<{ start: number; end: number }> = [];
  const allEquivs = Array.from(equivMap.values());

  const wholeInterval = parseTimeIntervalMinutes(coordCodigoTurno);
  const coordTokens = wholeInterval
    ? [coordCodigoTurno.trim()]
    : coordCodigoTurno
        .split(/[,;/|&\n]+|\by\b/i)
        .flatMap((t) => {
          const trimmed = t.trim();
          if (!trimmed) return [];
          // Si viene "T1 - T18" o "TURNO 1 - TURNO 2", separar sin partir rangos horarios tipo "6-2", "2-10", "10-6"
          if (
            !findEquivalenceForCode(trimmed, equivMap) &&
            !parseTimeIntervalMinutes(trimmed) &&
            /^(?:TURNO\s*\d+|T\d+)(?:\s*-\s*(?:TURNO\s*\d+|T\d+))+$/i.test(trimmed)
          ) {
            return trimmed.split(/\s*-\s*/).map((s) => s.trim()).filter(Boolean);
          }
          return [trimmed];
        });

  for (const tok of coordTokens) {
    const headTok = tok.split(/\s+-\s+|\(|:(?!\d{2})/)[0].trim();
    const parenTok = tok.match(/\(([^)]+)\)/)?.[1]?.trim() || '';
    const normHead = normalizeName(headTok).replace(/^turno\s+/, '').trim();

    let eq =
      findEquivalenceForCode(tok, equivMap) ||
      findEquivalenceForCode(headTok, equivMap) ||
      findEquivalenceForCode(headTok.replace(/^TURNO\s+/i, 'T'), equivMap);

    // También tolerar coincidencia contra descripción de equivalencia (ej. "Mañana" <-> "Turno Mañana" o "1" <-> "T1")
    if (!eq && /^\d+$/.test(normHead)) {
      eq = findEquivalenceForCode(`T${normHead}`, equivMap);
    }
    if (!eq && normHead.length >= 3) {
      eq = allEquivs.find((e) => {
        const desc = normalizeName(e.descripcion || '').replace(/^turno\s+/, '').trim();
        return Boolean(desc && (desc === normHead || desc.includes(normHead) || normHead.includes(desc)));
      });
    }

    const parsed =
      parseTimeIntervalMinutes(eq?.horario) ||
      parseTimeIntervalMinutes(parenTok) ||
      parseTimeIntervalMinutes(tok) ||
      getSemanticBandInterval(headTok) ||
      getSemanticBandInterval(tok);

    if (parsed) {
      intervals.push(parsed);
    }
  }

  return intervals;
}

/**
 * Evalúa si el turno/equivalencia del trabajador pertenece a la misma franja horaria
 * que el turno asignado al coordinador (por ej. coordinador en T1 22:00-06:00 cubre T18 21:00-06:00).
 * Devuelve un puntaje proporcional entre 3.2 y 5.6 según traslape y cercanía de franja, o 0 si no corresponde.
 */
function scoreCoordFranjaMatch(
  shiftEquiv: ShiftEquivalence | undefined,
  shiftCode: string,
  coordCodigoTurno: string,
  equivMap: Map<string, ShiftEquivalence>
): number {
  const shiftInterval =
    parseTimeIntervalMinutes(shiftEquiv?.horario) ||
    getSemanticBandInterval(shiftEquiv?.descripcion || '') ||
    getSemanticBandInterval(shiftCode);
  if (!shiftInterval) return 0;

  const coordIntervals = resolveCoordBandIntervals(coordCodigoTurno, equivMap);
  if (coordIntervals.length === 0) return 0;

  const shiftDur = Math.max(1, shiftInterval.end - shiftInterval.start);
  const shiftMid = (shiftInterval.start + shiftInterval.end) / 2;

  let bestScore = 0;
  for (const cIv of coordIntervals) {
    const coordDur = Math.max(1, cIv.end - cIv.start);
    const overlapMins = computeTimeOverlapMinutes(shiftInterval, cIv);
    const ratioOnShift = overlapMins / shiftDur;
    const ratioOnCoord = overlapMins / coordDur;
    const maxRatio = Math.max(ratioOnShift, ratioOnCoord);

    if (overlapMins >= 180 || maxRatio >= 0.45) {
      // Bonus por cercanía de punto medio horario para desempatar turnos puente (ej. 10:00-18:00)
      const cMid = (cIv.start + cIv.end) / 2;
      let minMidDiff = Math.abs(shiftMid - cMid);
      for (const offset of [-1440, 1440]) {
        minMidDiff = Math.min(minMidDiff, Math.abs(shiftMid - (cMid + offset)));
      }
      const proximityBonus = Math.max(0, 0.35 * (1 - Math.min(minMidDiff, 360) / 360));
      const candidateScore = 3.2 + 2.1 * Math.min(1, maxRatio) + proximityBonus;
      if (candidateScore > bestScore) {
        bestScore = candidateScore;
      }
    }
  }

  return bestScore;
}

/**
 * Cruza la programación de coordinadores contra los turnos de cada colaborador
 * según fecha (si se especifica), código de turno o franja horaria de su equivalencia, y línea de producción.
 */
function enrichCoordinatorDirectoryAndAssignments(assignments: CoordinatorAssignment[]) {
  const directoryByNormName = new Map<string, { nombre: string; telefono?: string; fotoUrl?: string }>();
  for (const a of assignments) {
    const nn = normalizeName(a.nombre);
    if (!nn) continue;
    const prev = directoryByNormName.get(nn);
    const betterName =
      prev?.nombre && prev.nombre.split(/\s+/).length >= a.nombre.trim().split(/\s+/).length
        ? prev.nombre
        : a.nombre.trim();
    directoryByNormName.set(nn, {
      nombre: betterName,
      telefono: prev?.telefono || a.telefono?.trim() || undefined,
      fotoUrl: prev?.fotoUrl || a.fotoUrl?.trim() || undefined
    });
  }

  const directoryEntries = Array.from(directoryByNormName.values());

  const findInDirectory = (targetName: string): { nombre: string; telefono?: string; fotoUrl?: string } | undefined => {
    const nn = normalizeName(targetName);
    if (!nn) return undefined;
    const exact = directoryByNormName.get(nn);
    if (exact && exact.telefono && exact.fotoUrl) return exact;

    let matchedDir = directoryEntries.find((d) => {
      if (normalizeName(d.nombre) === nn) return false;
      if (!d.telefono && !d.fotoUrl) return false;
      const m = areNamesMatching(targetName, d.nombre);
      return m.match && m.confidence >= 0.78;
    });
    if (!matchedDir) {
      const aTokens = nn.split(' ').filter(Boolean);
      if (aTokens.length >= 1 && aTokens[0].length >= 3) {
        const singleMatches = directoryEntries.filter((d) => {
          if (normalizeName(d.nombre) === nn) return false;
          if (!d.telefono && !d.fotoUrl) return false;
          const dTokens = normalizeName(d.nombre).split(' ').filter(Boolean);
          return aTokens.length === 1
            ? dTokens.includes(aTokens[0])
            : aTokens.every((at) => dTokens.some((dt) => dt === at || (at.length === 1 && dt.startsWith(at))));
        });
        if (singleMatches.length === 1) {
          matchedDir = singleMatches[0];
        }
      }
    }
    if (!exact && !matchedDir) return undefined;
    return {
      nombre:
        matchedDir && nn.split(' ').length === 1 && matchedDir.nombre.split(/\s+/).length >= 2
          ? matchedDir.nombre
          : exact?.nombre || matchedDir!.nombre,
      telefono: exact?.telefono || matchedDir?.telefono,
      fotoUrl: exact?.fotoUrl || matchedDir?.fotoUrl
    };
  };

  const normalizedAssignments = assignments.map((a) => {
    const dir = findInDirectory(a.nombre);
    return {
      ...a,
      nombre: dir?.nombre || a.nombre,
      telefono: a.telefono?.trim() || dir?.telefono,
      fotoUrl: a.fotoUrl?.trim() || dir?.fotoUrl
    };
  });

  return { normalizedAssignments, directoryByNormName, directoryEntries, findInDirectory };
}

function isDirectoryOnlyAssignment(a: CoordinatorAssignment): boolean {
  return Boolean(
    a.esDirectorio ||
      (!a.area && !a.codigoTurno && !a.fecha && !a.cedulaTrabajador && !a.nombreTrabajador)
  );
}

/**
 * Actualiza el jefeDefault de cada colaborador usando el cruce por cédula (pestaña "coordinadora asignado")
 * o enriqueciendo teléfono/foto desde el directorio de coordinadores.
 * Si existe mapeo por cédula, las cédulas que NO aparezcan quedan explícitamente sin jefeDefault.
 */
export function applyCoordinatorAssignmentsToCollaborators(
  collaborators: Collaborator[],
  assignments: CoordinatorAssignment[]
): Collaborator[] {
  if (!collaborators || collaborators.length === 0 || !assignments || assignments.length === 0) {
    return collaborators;
  }

  const { normalizedAssignments, findInDirectory } = enrichCoordinatorDirectoryAndAssignments(assignments);
  const perCedulaAssignments = normalizedAssignments.filter((a) => isExplicitValidCedula(cleanCedula(a.cedulaTrabajador || '')));
  const perWorkerNameAssignments = normalizedAssignments.filter(
    (a) => !isExplicitValidCedula(cleanCedula(a.cedulaTrabajador || '')) && Boolean(a.nombreTrabajador)
  );
  const hasPerCedulaMapping = perCedulaAssignments.length > 0 || perWorkerNameAssignments.length > 0;

  if (!hasPerCedulaMapping) {
    return collaborators.map((col) => {
      if (!col.jefeDefault?.nombre) return col;
      const dir = findInDirectory(col.jefeDefault.nombre);
      if (!dir) return col;
      const nextNombre =
        normalizeName(col.jefeDefault.nombre).split(' ').length === 1 && dir.nombre.split(/\s+/).length >= 2
          ? dir.nombre
          : col.jefeDefault.nombre;
      const nextTel = col.jefeDefault.telefono?.trim() || dir.telefono;
      const nextFoto = col.jefeDefault.fotoUrl?.trim() || dir.fotoUrl;
      if (
        nextNombre === col.jefeDefault.nombre &&
        nextTel === col.jefeDefault.telefono &&
        nextFoto === col.jefeDefault.fotoUrl
      ) {
        return col;
      }
      return {
        ...col,
        jefeDefault: {
          nombre: nextNombre,
          telefono: nextTel,
          fotoUrl: nextFoto
        }
      };
    });
  }

  const byCedulaKey = new Map<string, CoordinatorAssignment>();
  for (const a of perCedulaAssignments) {
    const key = canonicalNumericCedulaKey(a.cedulaTrabajador || '');
    if (!key) continue;
    const prev = byCedulaKey.get(key);
    if (!prev) {
      byCedulaKey.set(key, a);
    } else {
      byCedulaKey.set(key, {
        ...prev,
        telefono: prev.telefono || a.telefono,
        fotoUrl: prev.fotoUrl || a.fotoUrl
      });
    }
  }

  return collaborators.map((col) => {
    const cedKey = canonicalNumericCedulaKey(col.cedula);
    let matched = cedKey ? byCedulaKey.get(cedKey) : undefined;

    if (!matched && perWorkerNameAssignments.length > 0 && col.nombreCompleto) {
      const nameMatches = perWorkerNameAssignments.filter((a) => {
        const res = areNamesMatching(col.nombreCompleto, a.nombreTrabajador || '');
        return res.match && res.confidence >= 0.9;
      });
      if (nameMatches.length === 1) {
        matched = nameMatches[0];
      }
    }

    if (matched?.nombre) {
      return {
        ...col,
        jefeDefault: {
          nombre: matched.nombre.trim(),
          telefono: matched.telefono?.trim() || undefined,
          fotoUrl: matched.fotoUrl?.trim() || undefined
        }
      };
    }

    if (!col.jefeDefault) return col;
    return {
      ...col,
      jefeDefault: undefined
    };
  });
}

/**
 * Cruza la programación de coordinadores contra los turnos de cada colaborador.
 * Prioriza el cruce exacto por cédula del trabajador (pestaña "coordinadora asignado");
 * si existe dicho cruce por cédula, las cédulas ausentes quedan explícitamente sin jefe asignado.
 * En archivos sin tabla por cédula, cruza por fecha, turno/franja y área/línea.
 */
export function applyCoordinatorsToShifts(
  shifts: ShiftRecord[],
  assignments: CoordinatorAssignment[],
  equivalences: ShiftEquivalence[] = []
): { shifts: ShiftRecord[]; matchedCount: number } {
  if (!assignments || assignments.length === 0 || shifts.length === 0) {
    return { shifts, matchedCount: 0 };
  }

  const equivMap = new Map<string, ShiftEquivalence>();
  for (const eq of equivalences) {
    if (eq?.codigo) equivMap.set(eq.codigo.trim().toUpperCase(), eq);
  }

  const {
    normalizedAssignments,
    directoryByNormName,
    directoryEntries
  } = enrichCoordinatorDirectoryAndAssignments(assignments);

  const perCedulaAssignments = normalizedAssignments.filter((a) =>
    isExplicitValidCedula(cleanCedula(a.cedulaTrabajador || ''))
  );
  const perWorkerNameAssignments = normalizedAssignments.filter(
    (a) => !isExplicitValidCedula(cleanCedula(a.cedulaTrabajador || '')) && Boolean(a.nombreTrabajador)
  );
  const hasPerCedulaAuthoritative = perCedulaAssignments.length > 0 || perWorkerNameAssignments.length > 0;

  if (hasPerCedulaAuthoritative) {
    const workerBossListByCedulaKey = new Map<string, CoordinatorAssignment[]>();
    for (const a of perCedulaAssignments) {
      const key = canonicalNumericCedulaKey(a.cedulaTrabajador || '');
      if (!key) continue;
      const list = workerBossListByCedulaKey.get(key) || [];
      list.push(a);
      workerBossListByCedulaKey.set(key, list);
    }

    let matchedCount = 0;
    const enrichedShifts = shifts.map((shift) => {
      const shiftCed = cleanCedula(shift.cedula || '');
      const shiftCedKey = isExplicitValidCedula(shiftCed) ? canonicalNumericCedulaKey(shiftCed) : '';
      let candidates = shiftCedKey ? workerBossListByCedulaKey.get(shiftCedKey) : undefined;

      if (!candidates && !shiftCedKey && perWorkerNameAssignments.length > 0 && shift.nombreColaborador) {
        const matchedByName = perWorkerNameAssignments.filter((a) => {
          const res = areNamesMatching(shift.nombreColaborador, a.nombreTrabajador || '');
          return res.match && res.confidence >= 0.9;
        });
        if (matchedByName.length > 0) {
          candidates = matchedByName;
        }
      }

      if (!candidates || candidates.length === 0) {
        if (!shift.coordinador) return shift;
        return {
          ...shift,
          coordinador: undefined
        };
      }

      let chosen = candidates[0];
      if (candidates.length > 1) {
        const shiftEquiv = shift.equivalencia || findEquivalenceForCode(shift.codigoTurno, equivMap);
        let bestCandScore = -1;
        for (const cand of candidates) {
          let sc = 0;
          if (cand.fecha) {
            sc += cand.fecha === shift.fecha ? 5 : -2;
          }
          if (cand.codigoTurno && doShiftCodesMatch(shift.codigoTurno, cand.codigoTurno, shiftEquiv)) {
            sc += 4;
          }
          if (cand.area) {
            sc += scoreAreaMatch(shift.linea, cand.area);
          }
          if (cand.telefono) sc += 0.25;
          if (cand.fotoUrl) sc += 0.25;
          if (sc > bestCandScore) {
            bestCandScore = sc;
            chosen = cand;
          }
        }
      }

      matchedCount++;
      return {
        ...shift,
        coordinador: {
          id: buildCoordinatorId(chosen.nombre),
          nombre: chosen.nombre.trim(),
          telefono: chosen.telefono?.trim() || undefined,
          fotoUrl: chosen.fotoUrl?.trim() || undefined
        }
      };
    });

    return { shifts: enrichedShifts, matchedCount };
  }

  const scheduleAssignments = normalizedAssignments.filter((a) => !isDirectoryOnlyAssignment(a));
  let matchedCount = 0;

  const enrichedShifts = shifts.map((shift) => {
    const normCode = normalizeShiftCodeForMatch(shift.codigoTurno);
    const isRestCode = REST_SHIFT_CODES.has(normCode);
    const shiftEquiv = shift.equivalencia || findEquivalenceForCode(shift.codigoTurno, equivMap);
    const shiftLineIsGeneric = isGenericShiftLine(shift.linea);

    let bestAssignment: CoordinatorAssignment | null = null;
    let bestScore = -1;
    const dateAndTurnoMatches: CoordinatorAssignment[] = [];

    for (const a of scheduleAssignments) {
      let score = 0;

      // 1. Fecha (si el registro del coordinador tiene fecha explícita, debe coincidir)
      if (a.fecha) {
        if (shift.fecha !== a.fecha) continue;
        score += 4;
      } else {
        score += 1;
      }

      // 2. Turno: coincidencia exacta, o cobertura por franja horaria de equivalencias en la línea
      if (a.codigoTurno) {
        const isWildcardTurno = isShiftWildcardText(a.codigoTurno);
        if (doShiftCodesMatch(shift.codigoTurno, a.codigoTurno, shiftEquiv)) {
          if (isRestCode && isWildcardTurno) continue;
          score += isWildcardTurno ? 2 : 6;
        } else if (!isRestCode) {
          const franjaScore = scoreCoordFranjaMatch(shiftEquiv, shift.codigoTurno, a.codigoTurno, equivMap);
          if (franjaScore <= 0) continue;
          score += franjaScore;
        } else {
          continue;
        }
      } else {
        if (isRestCode) continue;
        score += 1;
      }

      dateAndTurnoMatches.push(a);

      // 3. Área / Línea (y respaldo contra cargo/funciones del colaborador)
      let areaScore = scoreAreaMatch(shift.linea, a.area);
      if (areaScore === 0) {
        const cargoFuncScore = scoreAreaMatch(`${shift.cargo || ''} ${shift.funciones || ''}`, a.area);
        if (cargoFuncScore > 0) {
          areaScore = Math.min(cargoFuncScore, shiftLineIsGeneric ? 3.5 : 3.0);
        }
      }
      if (areaScore === 0) continue;
      score += areaScore;

      // Desempate: preferir el que tenga teléfono y foto
      if (a.telefono) score += 0.25;
      if (a.fotoUrl) score += 0.25;

      if (score > bestScore) {
        bestScore = score;
        bestAssignment = a;
      }
    }

    // Respaldo: si la programación principal tenía línea genérica y solo hay un coordinador asignado para esa fecha y turno
    if (!bestAssignment && shiftLineIsGeneric && dateAndTurnoMatches.length > 0 && !isRestCode) {
      const uniqueNames = new Set(dateAndTurnoMatches.map((m) => normalizeName(m.nombre)).filter(Boolean));
      if (uniqueNames.size === 1) {
        bestAssignment =
          dateAndTurnoMatches.find((m) => m.fotoUrl && m.telefono) ||
          dateAndTurnoMatches.find((m) => m.fotoUrl || m.telefono) ||
          dateAndTurnoMatches[0];
      }
    }

    // Si el turno ya traía jefe asignado en una columna directa o Base de Datos, conservarlo y completar teléfono/foto faltante desde el directorio
    if (shift.coordinador?.nombre) {
      const existingNorm = normalizeName(shift.coordinador.nombre);
      const exactDir = directoryByNormName.get(existingNorm);
      const fuzzyDir =
        exactDir ||
        directoryEntries.find((d) => {
          const m = areNamesMatching(shift.coordinador!.nombre, d.nombre);
          return m.match && m.confidence >= 0.78;
        }) ||
        (() => {
          const tokens = existingNorm.split(' ').filter(Boolean);
          if (tokens.length === 1 && tokens[0].length >= 3) {
            const singles = directoryEntries.filter((d) =>
              normalizeName(d.nombre).split(' ').includes(tokens[0])
            );
            return singles.length === 1 ? singles[0] : undefined;
          }
          return undefined;
        })();
      const resolvedNombre =
        fuzzyDir?.nombre &&
        existingNorm.split(' ').length === 1 &&
        fuzzyDir.nombre.split(/\s+/).length >= 2
          ? fuzzyDir.nombre
          : shift.coordinador.nombre;
      const resolvedPhone =
        shift.coordinador.telefono?.trim() ||
        fuzzyDir?.telefono?.trim() ||
        (bestAssignment && areNamesMatching(shift.coordinador.nombre, bestAssignment.nombre).match
          ? bestAssignment.telefono?.trim()
          : undefined);
      const resolvedPhoto =
        shift.coordinador.fotoUrl?.trim() ||
        fuzzyDir?.fotoUrl?.trim() ||
        (bestAssignment && areNamesMatching(shift.coordinador.nombre, bestAssignment.nombre).match
          ? bestAssignment.fotoUrl?.trim()
          : undefined);
      matchedCount++;
      return {
        ...shift,
        coordinador: {
          ...shift.coordinador,
          id: buildCoordinatorId(resolvedNombre),
          nombre: resolvedNombre,
          telefono: resolvedPhone || undefined,
          fotoUrl: resolvedPhoto || undefined
        }
      };
    }

    if (bestAssignment && bestAssignment.nombre) {
      matchedCount++;
      const info: CoordinatorInfo = {
        id: buildCoordinatorId(bestAssignment.nombre),
        nombre: bestAssignment.nombre.trim(),
        telefono: bestAssignment.telefono?.trim() || undefined,
        fotoUrl: bestAssignment.fotoUrl?.trim() || undefined
      };
      return {
        ...shift,
        coordinador: info
      };
    }

    return shift;
  });

  return { shifts: enrichedShifts, matchedCount };
}

/**
 * Indica si un cargo corresponde únicamente a un relleno genérico ("Operario", "Operativo", etc.)
 * que puede completarse con el cargo específico del Maestro / Base de datos.
 */
export function isGenericShiftCargo(cargo?: string): boolean {
  const norm = normalizeName(cargo || '');
  if (!norm) return true;
  return (
    norm === 'operario' ||
    norm === 'operaria' ||
    norm === 'operativo' ||
    norm === 'operario de planta' ||
    norm === 'operaria de planta' ||
    norm === 'operario de produccion' ||
    norm === 'operaria de produccion' ||
    norm === 'colaborador' ||
    norm === 'colaborador de planta'
  );
}

/**
 * Detecta si una descripción de funciones corresponde a "operarios de productividad"
 * (tolerando singular/plural, género, acentos, conectores y palabras como área/línea).
 */
export function isProductivityOperatorText(text?: string): boolean {
  const norm = normalizeName(text || '');
  if (!norm) return false;
  return /\b(?:operari[oa]s?|operador(?:es|as)?)\b(?:\s+(?:de|del|en|para|area|linea)){0,4}\s+productividad\b/.test(
    norm
  );
}

function hasProductivityKeywordInFunctions(text?: string): boolean {
  const norm = normalizeName(text || '');
  if (!norm) return false;
  if (/\b(?:no|sin)\s+(?:aplica\s+)?productividad\b/.test(norm)) {
    return false;
  }
  return /\bproductividad\b/.test(norm);
}

/**
 * Detecta si una descripción de funciones corresponde a "operario de producción" / "operario producción".
 */
export function isProductionOperatorText(text?: string): boolean {
  const norm = normalizeName(text || '');
  if (!norm) return false;
  return /\b(?:operari[oa]s?|operador(?:es|as)?)\b(?:\s+(?:de|del|en|para|area|linea)){0,4}\s+produccion(?:es)?\b/.test(
    norm
  );
}

/**
 * Detecta si el cargo o funciones corresponde a "líder de preparación" / "líder área de preparación".
 */
export function isPreparationLeaderText(text?: string): boolean {
  const norm = normalizeName(text || '');
  if (!norm) return false;
  if (/\b(?:auxiliar|ayudante|asistente)\s+(?:de|del)\s+lider\b/.test(norm)) {
    return false;
  }
  return /\blider(?:es|esa|esas)?\b(?:\s+(?:de|del|en|la|las|los|area|areas|linea|lineas|sala|salas|cuarto|cuartos|zona|zonas|proceso|procesos|turno|turnos|equipo|planta|seccion)){0,5}\s+(?:preparacion(?:es)?|prep)\b/.test(
    norm
  );
}

/**
 * Detecta si un nombre de área, línea, cargo o funciones corresponde al área de Preparación.
 */
export function isPreparationAreaText(text?: string): boolean {
  const norm = normalizeName(text || '');
  if (!norm) return false;
  return /\bpreparacion(?:es)?\b|\bprep\b/.test(norm);
}

export type LineTeamRole =
  | 'lider_preparacion'
  | 'operario_productividad'
  | 'operario_produccion';

export function getLineTeamRole(
  collaborator?: Collaborator | null,
  shifts: ShiftRecord[] = []
): LineTeamRole | null {
  if (
    isPreparationLeaderText(collaborator?.funcionesDefault) ||
    isPreparationLeaderText(collaborator?.cargoDefault) ||
    shifts.some((s) => isPreparationLeaderText(s.funciones) || isPreparationLeaderText(s.cargo))
  ) {
    return 'lider_preparacion';
  }
  if (
    isProductivityOperatorText(collaborator?.funcionesDefault) ||
    isProductivityOperatorText(collaborator?.cargoDefault) ||
    hasProductivityKeywordInFunctions(collaborator?.funcionesDefault) ||
    shifts.some(
      (s) =>
        isProductivityOperatorText(s.funciones) ||
        isProductivityOperatorText(s.cargo) ||
        hasProductivityKeywordInFunctions(s.funciones)
    )
  ) {
    return 'operario_productividad';
  }
  if (
    isProductionOperatorText(collaborator?.funcionesDefault) ||
    shifts.some((s) => isProductionOperatorText(s.funciones))
  ) {
    return 'operario_produccion';
  }
  return null;
}

export function getLineTeamRoleLabel(role: LineTeamRole | null): string {
  switch (role) {
    case 'lider_preparacion':
      return 'Líder de preparación';
    case 'operario_produccion':
      return 'Operario de producción';
    case 'operario_productividad':
      return 'Operario de productividad';
    default:
      return 'Operario de línea';
  }
}

/**
 * Determina si un colaborador tiene acceso a la programación del personal de su línea o área
 * (operario de productividad, operario de producción o líder de preparación).
 */
export function isCollaboratorProductivityOperator(
  collaborator?: Collaborator | null,
  shifts: ShiftRecord[] = []
): boolean {
  return getLineTeamRole(collaborator, shifts) !== null;
}

function areProductionLinesCompatible(lineA: string, lineB: string): boolean {
  const normA = normalizeName(lineA);
  const normB = normalizeName(lineB);
  if (!normA || !normB) return false;
  if (normA === normB) return true;
  if (isGenericShiftLine(lineA) || isGenericShiftLine(lineB)) return false;
  return scoreAreaMatch(lineA, lineB) >= 5;
}

function isShiftInPreparationArea(shift: ShiftRecord): boolean {
  return (
    isPreparationAreaText(shift.linea) ||
    isPreparationAreaText(shift.cargo) ||
    isPreparationAreaText(shift.funciones)
  );
}

function isNonWorkingShift(shift: ShiftRecord, equivMap: Map<string, ShiftEquivalence>): boolean {
  const normCode = normalizeShiftCodeForMatch(shift.codigoTurno);
  if (!normCode || REST_SHIFT_CODES.has(normCode)) return true;
  const codeKey = (shift.codigoTurno || '').trim().toUpperCase();
  const equiv = shift.equivalencia || findEquivalenceForCode(codeKey, equivMap);
  return equiv?.categoria === 'descanso' || equiv?.categoria === 'ausencia';
}

function resolveShiftTimeInterval(
  shift: ShiftRecord,
  equivMap: Map<string, ShiftEquivalence>
): { start: number; end: number } | null {
  const codeKey = (shift.codigoTurno || '').trim().toUpperCase();
  const equiv = shift.equivalencia || findEquivalenceForCode(codeKey, equivMap);
  return (
    parseTimeIntervalMinutes(equiv?.horario) ||
    parseTimeIntervalMinutes(shift.codigoTurno) ||
    getSemanticBandInterval(equiv?.descripcion || '') ||
    getSemanticBandInterval(shift.codigoTurno)
  );
}

function doShiftsRepresentSameTurn(
  shiftA: ShiftRecord,
  shiftB: ShiftRecord,
  equivMap: Map<string, ShiftEquivalence>
): boolean {
  if (isNonWorkingShift(shiftA, equivMap) || isNonWorkingShift(shiftB, equivMap)) {
    return false;
  }

  const codeA = (shiftA.codigoTurno || '').trim();
  const codeB = (shiftB.codigoTurno || '').trim();
  const normA = normalizeShiftCodeForMatch(codeA);
  const normB = normalizeShiftCodeForMatch(codeB);
  if (!normA || !normB) return false;
  if (normA === normB) return true;

  const equivA = shiftA.equivalencia || findEquivalenceForCode(codeA.toUpperCase(), equivMap);
  const equivB = shiftB.equivalencia || findEquivalenceForCode(codeB.toUpperCase(), equivMap);

  if (
    !isShiftWildcardText(codeA) &&
    !isShiftWildcardText(codeB) &&
    (doShiftCodesMatch(codeA, codeB, equivA) || doShiftCodesMatch(codeB, codeA, equivB))
  ) {
    return true;
  }

  const ivA = resolveShiftTimeInterval(shiftA, equivMap);
  const ivB = resolveShiftTimeInterval(shiftB, equivMap);
  if (ivA && ivB) {
    if (ivA.start === ivB.start && ivA.end === ivB.end) {
      return true;
    }
    const overlapMins = computeTimeOverlapMinutes(ivA, ivB);
    const maxDur = Math.max(1, ivA.end - ivA.start, ivB.end - ivB.start);
    if (overlapMins >= 180 && overlapMins / maxDur >= 0.55) {
      return true;
    }
  }

  return false;
}

/**
 * Construye la programación del personal asignado:
 * - Para operario de productividad u operario de producción (en sus funciones): únicamente quienes estén en sus mismas líneas, fecha y turno asignado.
 * - Para líder de preparación: únicamente los colaboradores programados en el área de preparación durante su mismo turno y fecha.
 * Nunca expone cédulas de terceros.
 */
function formatLocalTodayIso(): string {
  const d = new Date();
  const y = d.getFullYear();
  const m = String(d.getMonth() + 1).padStart(2, '0');
  const day = String(d.getDate()).padStart(2, '0');
  return `${y}-${m}-${day}`;
}

export function buildLineRosterForCollaborator(
  collaborator: Collaborator,
  collaboratorShifts: ShiftRecord[],
  allShifts: ShiftRecord[],
  equivalences?: Map<string, ShiftEquivalence> | ShiftEquivalence[],
  referenceDateIso: string = formatLocalTodayIso()
): LineTeammateRecord[] {
  if (!allShifts || allShifts.length === 0) {
    return [];
  }

  const role = getLineTeamRole(collaborator, collaboratorShifts);
  if (!role) return [];

  const equivMap = new Map<string, ShiftEquivalence>();
  if (equivalences instanceof Map) {
    equivalences.forEach((v, k) => equivMap.set(k.trim().toUpperCase(), v));
  } else if (Array.isArray(equivalences)) {
    equivalences.forEach((eq) => {
      if (eq?.codigo) equivMap.set(eq.codigo.trim().toUpperCase(), eq);
    });
  }

  const colabCedulaClean = cleanCedula(collaborator.cedula);
  const roster: LineTeammateRecord[] = [];
  const seenKeys = new Set<string>();

  const pushShiftToRoster = (s: ShiftRecord, matchingScopes: ShiftRecord[]) => {
    if (isNonWorkingShift(s, equivMap)) return;
    const shiftNormCode = normalizeShiftCodeForMatch(s.codigoTurno);

    const sCed = cleanCedula(s.cedula || '');
    const esColaboradorActual =
      (isExplicitValidCedula(sCed) && isExplicitValidCedula(colabCedulaClean) && cedulasEqual(sCed, colabCedulaClean)) ||
      areNamesMatching(s.nombreColaborador, collaborator.nombreCompleto).match;

    const dedupeKey = [
      s.fecha,
      normalizeName(s.linea),
      normalizeName(s.nombreColaborador),
      shiftNormCode
    ].join('|');
    if (seenKeys.has(dedupeKey)) return;
    seenKeys.add(dedupeKey);

    const codeKey = (s.codigoTurno || '').trim().toUpperCase();
    const equiv = s.equivalencia || findEquivalenceForCode(codeKey, equivMap);

    const esMismoTurno = matchingScopes.some((sc) => {
      if (sc.fecha && s.fecha && sc.fecha !== s.fecha) return false;
      return doShiftsRepresentSameTurn(s, sc, equivMap);
    });

    roster.push({
      id: s.id || `line-${s.fecha}-${shiftNormCode}-${roster.length}`,
      nombreColaborador: s.nombreColaborador,
      cargo: s.cargo || 'Operativo',
      funciones: s.funciones,
      fecha: s.fecha,
      linea: s.linea,
      codigoTurno: codeKey || s.codigoTurno,
      horario: equiv?.horario,
      descripcionTurno: equiv?.descripcion,
      coordinadorNombre: s.coordinador?.nombre,
      coordinadorTelefono: s.coordinador?.telefono,
      esMismoTurno,
      esColaboradorActual
    });
  };

  if (role === 'lider_preparacion') {
    if (!collaboratorShifts || collaboratorShifts.length === 0) {
      return [];
    }

    const leaderOperativeScopes = collaboratorShifts.filter(
      (s) => !isNonWorkingShift(s, equivMap)
    );
    if (leaderOperativeScopes.length === 0) {
      return [];
    }

    for (const s of allShifts) {
      if (isNonWorkingShift(s, equivMap)) continue;

      const matchingScopes = leaderOperativeScopes.filter(
        (sc) => (!sc.fecha || !s.fecha || sc.fecha === s.fecha) && doShiftsRepresentSameTurn(s, sc, equivMap)
      );
      if (matchingScopes.length === 0) continue;

      const matchesPrepOrLeaderLine =
        isShiftInPreparationArea(s) ||
        matchingScopes.some(
          (sc) => !isGenericShiftLine(sc.linea) && areProductionLinesCompatible(s.linea, sc.linea)
        );
      if (!matchesPrepOrLeaderLine) continue;

      pushShiftToRoster(s, matchingScopes);
    }
  } else {
    if (!collaboratorShifts || collaboratorShifts.length === 0) {
      return [];
    }

    const isEligibleLineFunc = (fn?: string) =>
      isProductivityOperatorText(fn) ||
      hasProductivityKeywordInFunctions(fn) ||
      isProductionOperatorText(fn);
    const colabHasDefaultLineFunc =
      isEligibleLineFunc(collaborator.funcionesDefault) ||
      isProductivityOperatorText(collaborator.cargoDefault);
    const matchedProdShifts = colabHasDefaultLineFunc
      ? collaboratorShifts
      : collaboratorShifts.filter(
          (s) => isEligibleLineFunc(s.funciones) || isProductivityOperatorText(s.cargo)
        );
    const prodShifts = matchedProdShifts.length > 0 ? matchedProdShifts : collaboratorShifts;

    const operativeScopes = prodShifts.filter((s) => !isNonWorkingShift(s, equivMap));
    if (operativeScopes.length === 0) {
      return [];
    }

    for (const s of allShifts) {
      if (isNonWorkingShift(s, equivMap)) continue;

      const matchingScopes = operativeScopes.filter(
        (sc) =>
          sc.fecha === s.fecha &&
          areProductionLinesCompatible(s.linea, sc.linea) &&
          doShiftsRepresentSameTurn(s, sc, equivMap)
      );
      if (matchingScopes.length === 0) continue;
      pushShiftToRoster(s, matchingScopes);
    }
  }

  const compareRoster = (a: LineTeammateRecord, b: LineTeammateRecord) => {
    const dateCmp = a.fecha.localeCompare(b.fecha);
    if (dateCmp !== 0) return dateCmp;
    const lineCmp = a.linea.localeCompare(b.linea, 'es');
    if (lineCmp !== 0) return lineCmp;
    if (a.esMismoTurno !== b.esMismoTurno) return a.esMismoTurno ? -1 : 1;
    const codeCmp = a.codigoTurno.localeCompare(b.codigoTurno, 'es');
    if (codeCmp !== 0) return codeCmp;
    return a.nombreColaborador.localeCompare(b.nombreColaborador, 'es');
  };

  roster.sort(compareRoster);

  const MAX_LINE_ROSTER_ITEMS = 250;
  if (roster.length <= MAX_LINE_ROSTER_ITEMS) {
    return roster;
  }

  const upcoming = roster.filter((r) => !r.fecha || r.fecha >= referenceDateIso);
  if (upcoming.length >= MAX_LINE_ROSTER_ITEMS) {
    return upcoming.slice(0, MAX_LINE_ROSTER_ITEMS);
  }

  const past = roster.filter((r) => Boolean(r.fecha) && r.fecha < referenceDateIso);
  const recentPastCount = MAX_LINE_ROSTER_ITEMS - upcoming.length;
  const kept = [...past.slice(-recentPastCount), ...upcoming];
  kept.sort(compareRoster);
  return kept;
}
