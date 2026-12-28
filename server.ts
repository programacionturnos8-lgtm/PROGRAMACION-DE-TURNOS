import express from 'express';
import fs from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';
import { GoogleGenAI, Type, ThinkingLevel } from '@google/genai';
import { isAllowedRunAppCheckUrl, probePublicRunAppUrl } from './src/utils/shareUrlStatus.ts';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const app = express();
const PORT = process.env.PORT ? parseInt(process.env.PORT, 10) : 3000;

app.use(express.json({ limit: '50mb' }));
app.use(express.urlencoded({ extended: true, limit: '50mb' }));

const ALLOWED_IMAGE_MIME_TYPES = new Set([
  'image/png',
  'image/jpeg',
  'image/jpg',
  'image/webp',
  'image/gif'
]);

function getGeminiClient(): GoogleGenAI {
  const apiKey = process.env.GEMINI_API_KEY;
  if (!apiKey) {
    throw new Error('MISSING_GEMINI_API_KEY');
  }
  return new GoogleGenAI({
    apiKey,
    httpOptions: {
      headers: {
        'User-Agent': 'aistudio-build'
      }
    }
  });
}

interface IncomingSheetImage {
  index: number;
  mimeType: string;
  dataBase64: string;
  sheetName?: string;
  anchorHint?: string;
}

interface ExtractionContextHint {
  defaultYear?: number;
  defaultMonth?: number;
  equivalences?: Array<{ codigo: string; horario: string; descripcion?: string }>;
  knownAreas?: string[];
  knownDates?: string[];
  knownCollaborators?: string[];
  sheetTextPreview?: string[];
}

const SPANISH_WEEKDAYS_UTC = ['domingo', 'lunes', 'martes', 'miércoles', 'jueves', 'viernes', 'sábado'];

function formatDateWithSpanishWeekday(isoDate: string): string {
  const m = isoDate.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return isoDate;
  const d = new Date(Date.UTC(parseInt(m[1], 10), parseInt(m[2], 10) - 1, parseInt(m[3], 10), 12, 0, 0));
  if (isNaN(d.getTime())) return isoDate;
  return `${isoDate} (${SPANISH_WEEKDAYS_UTC[d.getUTCDay()]})`;
}

function parseModelJsonSafe<T>(rawText: string | undefined, fallback: T): T {
  const raw = String(rawText ?? '').trim();
  if (!raw) return fallback;
  const unwrapped = raw
    .replace(/^```(?:json)?\s*/i, '')
    .replace(/\s*```$/i, '')
    .trim();
  try {
    return JSON.parse(unwrapped) as T;
  } catch {
    const startObj = unwrapped.indexOf('{');
    const endObj = unwrapped.lastIndexOf('}');
    if (startObj !== -1 && endObj > startObj) {
      try {
        return JSON.parse(unwrapped.slice(startObj, endObj + 1)) as T;
      } catch {
        // continuar al fallback
      }
    }
    throw new Error('La respuesta de análisis visual no tuvo un formato JSON válido.');
  }
}

async function generateVisionJsonWithRetry(
  ai: GoogleGenAI,
  contents: { parts: Array<{ text: string } | { inlineData: { mimeType: string; data: string } }> },
  systemInstruction: string,
  responseSchema: Record<string, unknown>
) {
  const models = ['gemini-4-hydrogen', 'gemini-3.1-flash-lite'];
  let lastError: unknown;

  for (const model of models) {
    for (let attempt = 0; attempt < 3; attempt++) {
      try {
        return await ai.models.generateContent({
          model,
          contents,
          config: {
            systemInstruction,
            responseMimeType: 'application/json',
            responseSchema: responseSchema as any,
            thinkingConfig: { thinkingLevel: ThinkingLevel.LOW }
          }
        });
      } catch (err: any) {
        lastError = err;
        const msg = String(err?.message || '');
        const status = typeof err?.status === 'number' ? err.status : 0;
        const isTransient =
          status === 503 ||
          status === 429 ||
          status === 500 ||
          /503|429|UNAVAILABLE|RESOURCE_EXHAUSTED|high demand|overloaded|ECONNRESET|ETIMEDOUT/i.test(msg);

        if (!isTransient) {
          throw err;
        }
        if (attempt < 2) {
          const delayMs = 800 * Math.pow(2, attempt) + Math.floor(Math.random() * 250);
          await new Promise((resolve) => setTimeout(resolve, delayMs));
        }
      }
    }
  }

  throw lastError;
}

/**
 * Extrae programación estructurada desde imágenes incrustadas y/o texto en pestañas de Excel
 * ("Notas adicionales" / Capacitaciones y "Programacion coordinadores") usando Gemini.
 */
app.post('/api/excel/extract-sheet-images', async (req, res) => {
  try {
    const body = req.body as {
      kind?: unknown;
      images?: unknown;
      context?: ExtractionContextHint;
    };

    const kind = body?.kind;
    if (kind !== 'training_notes' && kind !== 'coordinators') {
      return res.status(400).json({ error: 'Tipo de extracción inválido.' });
    }

    const rawImagesArr = Array.isArray(body?.images) ? body.images : [];
    const ctx = body?.context || {};
    const previewList = Array.isArray(ctx.sheetTextPreview)
      ? ctx.sheetTextPreview.slice(0, 220).map((l) => String(l || '').trim()).filter(Boolean)
      : [];

    if (rawImagesArr.length === 0 && previewList.length === 0) {
      return res.status(400).json({ error: 'No se recibieron imágenes ni texto de celdas para analizar.' });
    }

    if (rawImagesArr.length > 30) {
      return res.status(400).json({ error: 'Demasiadas imágenes en una sola solicitud (máximo 30).' });
    }

    const sanitizedImages: IncomingSheetImage[] = [];
    for (let i = 0; i < rawImagesArr.length; i++) {
      const raw = rawImagesArr[i] as Record<string, unknown>;
      const rawMime = typeof raw?.mimeType === 'string' ? raw.mimeType.toLowerCase().trim() : '';
      const mimeType = rawMime === 'image/jpg' ? 'image/jpeg' : rawMime;
      if (!ALLOWED_IMAGE_MIME_TYPES.has(mimeType)) {
        return res.status(400).json({ error: `Formato de imagen no soportado: ${rawMime || 'desconocido'}` });
      }

      const rawBase64 = typeof raw?.dataBase64 === 'string' ? raw.dataBase64.trim() : '';
      const cleanBase64 = rawBase64.replace(/^data:image\/[a-zA-Z0-9.+-]+;base64,/, '');
      if (!cleanBase64 || cleanBase64.length > 20 * 1024 * 1024) {
        return res.status(400).json({ error: `Contenido de imagen #${i} vacío o excede el límite permitido.` });
      }

      sanitizedImages.push({
        index: typeof raw?.index === 'number' && Number.isInteger(raw.index) ? raw.index : i,
        mimeType,
        dataBase64: cleanBase64,
        sheetName: typeof raw?.sheetName === 'string' ? raw.sheetName.slice(0, 80) : undefined,
        anchorHint: typeof raw?.anchorHint === 'string' ? raw.anchorHint.slice(0, 80) : undefined
      });
    }

    let ai: GoogleGenAI;
    try {
      ai = getGeminiClient();
    } catch {
      return res.status(503).json({
        error:
          'No se encontró la clave GEMINI_API_KEY en Settings > Secrets para leer las imágenes de las pestañas del Excel.'
      });
    }

    const defaultYear =
      typeof ctx.defaultYear === 'number' && ctx.defaultYear >= 2020 && ctx.defaultYear <= 2050
        ? ctx.defaultYear
        : new Date().getFullYear();
    const defaultMonth =
      typeof ctx.defaultMonth === 'number' && ctx.defaultMonth >= 1 && ctx.defaultMonth <= 12
        ? ctx.defaultMonth
        : new Date().getMonth() + 1;

    const equivLines = Array.isArray(ctx.equivalences)
      ? ctx.equivalences
          .slice(0, 80)
          .map((e) => `${String(e.codigo || '').trim()}: ${String(e.horario || '').trim()} (${String(e.descripcion || '').trim()})`)
          .join('\n')
      : '';
    const areaLines = Array.isArray(ctx.knownAreas)
      ? ctx.knownAreas.slice(0, 100).map((a) => String(a || '').trim()).filter(Boolean).join(', ')
      : '';
    const dateLines = Array.isArray(ctx.knownDates)
      ? ctx.knownDates
          .slice(0, 60)
          .map((d) => formatDateWithSpanishWeekday(String(d || '').trim()))
          .filter(Boolean)
          .join(', ')
      : '';
    const collabLines = Array.isArray(ctx.knownCollaborators)
      ? ctx.knownCollaborators.slice(0, 180).map((c) => String(c || '').trim()).filter(Boolean).join(', ')
      : '';
    const previewLines = previewList.join('\n');

    const parts: Array<{ text: string } | { inlineData: { mimeType: string; data: string } }> = [];
    for (const img of sanitizedImages) {
      parts.push({
        text: `Imagen #${img.index} (Pestaña: "${img.sheetName || ''}"${img.anchorHint ? `, ubicación en hoja: ${img.anchorHint}` : ''}):`
      });
      parts.push({
        inlineData: {
          mimeType: img.mimeType,
          data: img.dataBase64
        }
      });
    }

    const sharedContextPrompt = [
      `Contexto de la programación principal del archivo Excel:`,
      `- Año/Mes principal: ${defaultYear}-${String(defaultMonth).padStart(2, '0')}`,
      dateLines ? `- Fechas y días programados en la hoja principal: ${dateLines}` : '',
      areaLines ? `- Áreas/Líneas existentes en la programación: ${areaLines}` : '',
      equivLines ? `- Tabla de equivalencias de códigos de turno (úsalos para entender a qué franja de horario corresponde cada código):\n${equivLines}` : '',
      collabLines ? `- Nombres de colaboradores de la programación (úsalos para reconocer ortografía exacta si aparece en la imagen): ${collabLines}` : '',
      previewLines ? `- Texto escrito en celdas de la misma pestaña (úsalos en conjunto con las imágenes para títulos, nombres, teléfonos, filas o columnas):\n${previewLines}` : ''
    ]
      .filter(Boolean)
      .join('\n');

    if (kind === 'training_notes') {
      parts.push({
        text: `${sharedContextPrompt}

Analiza cuidadosamente TODAS las imágenes y el texto de celdas de la pestaña "Notas adicionales" / "Capacitaciones" y extrae CADA novedad de capacitación, charla, formación o reunión programada por persona, fecha y horario.

Reglas clave (MUY IMPORTANTE):
1. NOMBRE REAL DE LA CAPACITACIÓN (CRÍTICO):
   - Lee SIEMPRE con exactitud el nombre/tema real de la capacitación, reunión o novedad que corresponde a cada persona y horario (por ejemplo: "BPM", "Manejo de Extintores", "Inducción SST", "Reunión de Calidad", "Charla Seguridad", etc.).
   - Búscalo en cualquier columna ("CAPACITACIÓN", "TEMA", "NOMBRE CAPACITACIÓN", "ACTIVIDAD", "NOVEDAD", "MOTIVO", "ASUNTO", "OBSERVACIÓN", "DETALLE"), en títulos combinados/bandas de color arriba del bloque, o dentro de la misma celda junto al horario o nombre de la persona.
   - NUNCA omitas ni reemplaces por texto genérico un nombre o título visible en la imagen o en el texto de la hoja. Solo usa "Capacitación o reunión adicional" si de verdad NO existe ningún nombre/tema/motivo escrito en ninguna parte del cuadro para ese registro.
2. FECHAS Y NOVEDADES POR PERSONA:
   - Convierte todas las fechas a YYYY-MM-DD usando el Año/Mes o las "Fechas y días programados" del contexto cuando solo aparezca el día o nombre del día (ej. "Martes 2", "02 dic"). Si aplica a varios días, genera un registro por fecha.
   - Cuando exista una novedad en fecha y horario para una persona (motivo por el cual ese día tiene un horario o turno distinto), extrae un registro separado para CADA persona listada con su nombre completo exacto en nombrePersona, su fecha, su horario y el nombre real de la capacitación en capacitacion.
3. HORARIO vs CÓDIGO DE TURNO:
   - Coloca el horario visible de la capacitación/novedad en horario (ej: "9:00 p.m. - 10:00 p.m." o "08:00 a 10:00").
   - Solo coloca codigoTurno si el código (ej: "T1", "T18", "CAP") aparece escrito explícitamente para ese registro; si solo se muestra el horario, deja codigoTurno="" para cruzar directamente por persona, fecha y horario.
4. LÍNEA / ÁREA: Solo inclúyelo en linea si especifica la línea de producción del trabajador; si el texto indica el salón o nombre del curso, ponlo en capacitacion y deja linea="".`
      });

      const response = await generateVisionJsonWithRetry(
        ai,
        { parts },
        'Eres un extractor experto de tablas, calendarios e infografías industriales en español. Extrae únicamente datos visibles sin inventar información, capturando siempre los nombres reales de capacitaciones y personas.',
        {
          type: Type.OBJECT,
          properties: {
            notes: {
              type: Type.ARRAY,
              items: {
                type: Type.OBJECT,
                properties: {
                  fecha: { type: Type.STRING, description: 'Fecha YYYY-MM-DD o vacío si aplica en general' },
                  codigoTurno: { type: Type.STRING, description: 'Código de turno explícito si aparece (T1, T18, etc.), o vacío' },
                  horario: { type: Type.STRING, description: 'Horario exacto de la capacitación o novedad, ej: 9:00 p.m. - 10:00 p.m.' },
                  capacitacion: { type: Type.STRING, description: 'Nombre o tema exacto y completo de la capacitación, charla, reunión o novedad por persona (nunca genérico si hay un título visible)' },
                  nombrePersona: { type: Type.STRING, description: 'Nombre completo del colaborador citado en la novedad, o vacío' },
                  cedula: { type: Type.STRING, description: 'Cédula si aparece, o vacío' },
                  linea: { type: Type.STRING, description: 'Línea de producción o cargo objetivo si se especifica, o vacío' }
                },
                required: ['fecha', 'codigoTurno', 'horario', 'capacitacion', 'nombrePersona', 'cedula', 'linea']
              }
            }
          },
          required: ['notes']
        }
      );

      const parsed = parseModelJsonSafe<{ notes?: Array<Record<string, unknown>> }>(response.text, { notes: [] });
      const notes = Array.isArray(parsed?.notes)
        ? parsed.notes
            .map((n) => {
              const rawCap = typeof n.capacitacion === 'string' ? n.capacitacion.trim() : '';
              const horario = typeof n.horario === 'string' ? n.horario.trim() || undefined : undefined;
              const nombrePersona = typeof n.nombrePersona === 'string' ? n.nombrePersona.trim() || undefined : undefined;
              const cedula = typeof n.cedula === 'string' ? n.cedula.trim() || undefined : undefined;
              const fecha = typeof n.fecha === 'string' ? n.fecha.trim() || undefined : undefined;
              const codigoTurno = typeof n.codigoTurno === 'string' ? n.codigoTurno.trim().toUpperCase() || undefined : undefined;
              const linea = typeof n.linea === 'string' ? n.linea.trim() || undefined : undefined;
              const capacitacion = rawCap || (horario || nombrePersona || cedula ? 'Capacitación o reunión adicional' : '');
              return {
                fecha,
                codigoTurno,
                horario,
                capacitacion,
                nombrePersona,
                cedula,
                linea
              };
            })
            .filter((n) => Boolean(n.capacitacion))
        : [];

      return res.json({ notes });
    }

    // kind === 'coordinators'
    parts.push({
      text: `${sharedContextPrompt}

Analiza cuidadosamente TODAS las imágenes adjuntas y el texto de celdas de la pestaña "Programacion coordinadores" y extrae TODAS las asignaciones de coordinadores/supervisores/líderes visibles, con su NOMBRE COMPLETO EXACTO, LÍNEA/ÁREA DE PRODUCCIÓN, TURNO/FRANJA HORARIA, TELÉFONO y FOTO.

Reglas clave (MUY IMPORTANTE):
1. NOMBRE DEL COORDINADOR (CRÍTICO):
   - Lee con máxima precisión letra por letra el NOMBRE COMPLETO del coordinador/supervisor de cada celda, fila, columna o tarjeta.
   - NO confundas nombres de líneas ("CALDOS CUBOS", "SACHET", "PASTAS"), días o códigos de turno ("T1", "T2", "Turno 1") con el nombre del coordinador. Si una celda dice "T1 - Carlos Pérez", nombre="Carlos Pérez" y codigoTurno="T1".
   - Si existe un directorio/tarjetas (Foto + Nombre + Teléfono) y aparte un cuadro/matriz de rotación (Líneas vs Turnos/Días), CRUZA ambos para que CADA asignación por línea y turno lleve el nombre completo correcto, su teléfono y su foto.
2. ÁREAS / LÍNEAS DE PRODUCCIÓN (CRÍTICO):
   - En area coloca la línea o área de producción exacta asignada al coordinador (usa preferiblemente los nombres exactos de "Áreas/Líneas existentes en la programación" del contexto cuando correspondan claramente, ej: "CALDOS CUBOS").
   - Si la imagen es una matriz donde las filas o columnas son líneas de producción y los cruces son turnos/coordinadores, genera un registro separado para CADA línea y turno ocupado. Si un coordinador cubre varias líneas en el mismo turno, genera un registro por línea o sepáralas con ", ". Solo deja area="" si explícitamente dice "Todas las líneas" o "Toda la planta".
3. TURNOS Y FRANJAS DE HORARIOS:
   - En codigoTurno coloca el turno asignado al coordinador exactamente como indica su código, nombre de jornada o franja horaria (ej: "T1", "T2", "T3", "6:00 a.m. - 2:00 p.m.", "2:00 p.m. - 10:00 p.m.", "10:00 p.m. - 6:00 a.m.", "Mañana", "Tarde", "Noche").
   - El sistema cruza automáticamente al coordinador de esa franja con todas las equivalencias horarias pertenecientes al mismo rango horario en su línea (ej. T1 10pm-6am también cubre T18 9pm-6am en esa línea); por eso NUNCA omitas el codigoTurno o franja si es visible. Solo deja "" si cubre todos los turnos de esa línea.
4. FECHAS:
   - SOLO coloca fecha (en formato YYYY-MM-DD) si la programación separa explícitamente asignaciones distintas por día o columna de fecha individual.
   - NUNCA tomes la fecha de inicio de un título de semana (ej: "Semana del 1 al 7 de diciembre" o "Vigencia del...") como una fecha puntual: en asignaciones semanales o generales sin columnas por día, deja fecha="".
5. TELÉFONO Y FOTO (CRÍTICO):
   - Extrae cualquier número de teléfono, celular o WhatsApp visible para ese coordinador en telefono (con o sin espacios/guiones, ej: "310 555 1234" o "3105551234").
   - Si el texto de celdas ya tiene los turnos/líneas y las imágenes adjuntas son retratos sueltos (Imagen #1, #2...), usa las coordenadas de celda en anchorHint (ej: "celda C14" o "rango B12:C14") y las etiquetas de celda del texto (ej: "C15:Nombre", "C16:310...") para emparejar cada retrato con su coordinador aunque la imagen del rostro no tenga texto adentro.
   - Si su fotografía/rostro está dentro de una captura grande (ej. Imagen #0), indica photoImageIndex: <índice k> y photoBox: { ymin, xmin, ymax, xmax } en escala 0..1000 enmarcando su rostro/retrato completo.
   - Si una imagen separada (ej. Imagen #1, #2...) ES en sí misma el retrato del coordinador, indica photoImageIndex: <índice m> y photoBox: { ymin: 0, xmin: 0, ymax: 1000, xmax: 1000 }.
   - Si no hay foto visible en ninguna imagen, usa photoImageIndex: -1 y photoBox: { ymin: 0, xmin: 0, ymax: 0, xmax: 0 }.`
    });

    const response = await generateVisionJsonWithRetry(
      ai,
      { parts },
      'Eres un extractor experto de programaciones operativas, cuadrículas de supervisores por línea/turno, tarjetas de contacto y organigramas visuales en español. Lee con máxima fidelidad los nombres completos de cada coordinador, sus líneas de producción, turnos/franjas horarias, teléfonos y coordenadas de fotos sin inventar ni omitir filas visibles.',
      {
        type: Type.OBJECT,
        properties: {
          coordinators: {
            type: Type.ARRAY,
            items: {
              type: Type.OBJECT,
              properties: {
                cedulaTrabajador: { type: Type.STRING, description: 'Cédula del trabajador/colaborador solo si la tabla asigna jefe por trabajador, o vacío' },
                nombreTrabajador: { type: Type.STRING, description: 'Nombre del trabajador/colaborador solo si la tabla asigna jefe por trabajador, o vacío' },
                nombre: { type: Type.STRING, description: 'Nombre completo y exacto del coordinador o jefe asignado (sin códigos de turno ni nombres de línea)' },
                telefono: { type: Type.STRING, description: 'Teléfono, celular o WhatsApp visible del coordinador/jefe, o vacío' },
                area: { type: Type.STRING, description: 'Línea o área de producción asignada (preferiblemente coincidente con el contexto), o vacío solo si aplica a toda la planta' },
                codigoTurno: { type: Type.STRING, description: 'Turno o franja horaria asignada (ej: T1, T2, T3, Noche, 10:00 p.m. - 6:00 a.m.) o vacío si cubre todos' },
                fecha: { type: Type.STRING, description: 'Fecha YYYY-MM-DD únicamente si aplica a un día puntual, o vacío si aplica a toda la semana' },
                photoImageIndex: { type: Type.INTEGER, description: 'Índice 0-based de la Imagen #k que contiene la foto del coordinador/jefe, o -1 si no tiene foto' },
                photoBox: {
                  type: Type.OBJECT,
                  properties: {
                    ymin: { type: Type.INTEGER },
                    xmin: { type: Type.INTEGER },
                    ymax: { type: Type.INTEGER },
                    xmax: { type: Type.INTEGER }
                  },
                  required: ['ymin', 'xmin', 'ymax', 'xmax']
                }
              },
              required: ['cedulaTrabajador', 'nombreTrabajador', 'nombre', 'telefono', 'area', 'codigoTurno', 'fecha', 'photoImageIndex', 'photoBox']
            }
          }
        },
        required: ['coordinators']
      }
    );

    const parsed = parseModelJsonSafe<{ coordinators?: Array<Record<string, unknown>> }>(
      response.text,
      { coordinators: [] }
    );
    const coordinators = Array.isArray(parsed?.coordinators)
      ? parsed.coordinators
          .map((c) => {
            const boxRaw = (c.photoBox as Record<string, unknown>) || {};
            return {
              cedulaTrabajador: typeof c.cedulaTrabajador === 'string' ? c.cedulaTrabajador.trim() || undefined : undefined,
              nombreTrabajador: typeof c.nombreTrabajador === 'string' ? c.nombreTrabajador.trim() || undefined : undefined,
              nombre: typeof c.nombre === 'string' ? c.nombre.trim() : '',
              telefono: typeof c.telefono === 'string' ? c.telefono.trim() || undefined : undefined,
              area: typeof c.area === 'string' ? c.area.trim() || undefined : undefined,
              codigoTurno: typeof c.codigoTurno === 'string' ? c.codigoTurno.trim().toUpperCase() || undefined : undefined,
              fecha: typeof c.fecha === 'string' ? c.fecha.trim() || undefined : undefined,
              photoImageIndex: typeof c.photoImageIndex === 'number' && Number.isInteger(c.photoImageIndex) ? c.photoImageIndex : -1,
              photoBox: {
                ymin: typeof boxRaw.ymin === 'number' ? boxRaw.ymin : 0,
                xmin: typeof boxRaw.xmin === 'number' ? boxRaw.xmin : 0,
                ymax: typeof boxRaw.ymax === 'number' ? boxRaw.ymax : 0,
                xmax: typeof boxRaw.xmax === 'number' ? boxRaw.xmax : 0
              }
            };
          })
          .filter((c) => Boolean(c.nombre))
      : [];

    return res.json({ coordinators });
  } catch (error: any) {
    console.error('Error en /api/excel/extract-sheet-images:', error);
    const status = typeof error?.status === 'number' && error.status >= 400 && error.status < 600 ? error.status : 500;
    return res.status(status).json({
      error: error?.message || 'Error al analizar las imágenes de las pestañas del Excel.'
    });
  }
});

/**
 * Endpoint de proxy para descargar archivos de Google Drive o Google Sheets sin restricciones CORS del navegador
 */
app.get('/api/drive/download', async (req, res) => {
  try {
    const rawInput = (req.query.url as string) || (req.query.id as string) || '';
    if (!rawInput) {
      return res.status(400).json({ error: 'Falta el parámetro url o id' });
    }

    const input = rawInput.trim();
    // Extraer fileId
    let fileId: string | null = null;
    const sheetsMatch = input.match(/\/spreadsheets(?:\/u\/\d+)?\/d\/([a-zA-Z0-9_-]+)/);
    if (sheetsMatch) fileId = sheetsMatch[1];

    if (!fileId) {
      const driveMatch = input.match(/\/file(?:\/u\/\d+)?\/d\/([a-zA-Z0-9_-]+)/);
      if (driveMatch) fileId = driveMatch[1];
    }

    if (!fileId) {
      const idParamMatch = input.match(/[?&]id=([a-zA-Z0-9_-]+)/);
      if (idParamMatch) fileId = idParamMatch[1];
    }

    if (!fileId && /^[a-zA-Z0-9_-]{25,}$/.test(input)) {
      fileId = input;
    }

    if (!fileId) {
      return res.status(400).json({ error: 'No se pudo reconocer un ID o URL válida de Google Drive' });
    }

    const authHeader = req.headers.authorization;
    const headers: Record<string, string> = {
      'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'
    };
    if (authHeader) {
      headers['Authorization'] = authHeader;
    }

    // Intento 1: Si hay token de Google OAuth, consultar API oficial de Drive
    if (authHeader) {
      try {
        const metaRes = await fetch(`https://www.googleapis.com/drive/v3/files/${fileId}?fields=id,name,mimeType`, {
          headers
        });
        if (metaRes.ok) {
          const meta = (await metaRes.json()) as { id: string; name: string; mimeType: string };
          let downloadUrl = `https://www.googleapis.com/drive/v3/files/${fileId}?alt=media`;
          if (meta.mimeType === 'application/vnd.google-apps.spreadsheet') {
            downloadUrl = `https://www.googleapis.com/drive/v3/files/${fileId}/export?mimeType=application/vnd.openxmlformats-officedocument.spreadsheetml.sheet`;
          }
          const fileRes = await fetch(downloadUrl, { headers });
          if (fileRes.ok) {
            const arrayBuffer = await fileRes.arrayBuffer();
            res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
            res.setHeader('X-Filename', encodeURIComponent(meta.name || 'turnos_drive.xlsx'));
            return res.send(Buffer.from(arrayBuffer));
          }
        }
      } catch (authErr) {
        console.warn('Fallo descarga autenticada de Drive, probando enlace público:', authErr);
      }
    }

    // Intento 2: Descarga de Google Sheets como XLSX
    const sheetsExportUrl = `https://docs.google.com/spreadsheets/d/${fileId}/export?format=xlsx`;
    const sheetsRes = await fetch(sheetsExportUrl, {
      headers,
      redirect: 'follow'
    });

    if (sheetsRes.ok && sheetsRes.headers.get('content-type')?.includes('spreadsheetml')) {
      const arrayBuffer = await sheetsRes.arrayBuffer();
      res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
      res.setHeader('X-Filename', encodeURIComponent(`Google_Sheet_${fileId.substring(0, 8)}.xlsx`));
      return res.send(Buffer.from(arrayBuffer));
    }

    // Intento 3: Descarga directa de archivo de Google Drive (Google Drive direct download link)
    const driveDirectUrl = `https://drive.google.com/uc?export=download&id=${fileId}`;
    const driveRes = await fetch(driveDirectUrl, {
      headers,
      redirect: 'follow'
    });

    if (driveRes.ok) {
      const arrayBuffer = await driveRes.arrayBuffer();
      res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
      res.setHeader('X-Filename', encodeURIComponent(`Archivo_Drive_${fileId.substring(0, 8)}.xlsx`));
      return res.send(Buffer.from(arrayBuffer));
    }

    return res.status(403).json({
      error: 'No se pudo descargar el archivo. Verifica que el enlace tenga permisos de visualización ("Cualquier persona con el enlace puede ver") o inicia sesión con Google.'
    });
  } catch (error: any) {
    console.error('Error en /api/drive/download:', error);
    res.status(500).json({ error: error.message || 'Error interno al procesar el archivo de Drive' });
  }
});

app.get('/api/health', (_req, res) => {
  res.json({ ok: true });
});

function normalizeTrailingSlashUrl(raw: string): string {
  const trimmed = raw.trim();
  if (!trimmed) return '';
  return trimmed.endsWith('/') ? trimmed : `${trimmed}/`;
}

app.get('/api/share/status', async (req, res) => {
  const rawAppUrl = typeof process.env.APP_URL === 'string' ? process.env.APP_URL.trim() : '';
  const devUrl = rawAppUrl && /^https?:\/\//i.test(rawAppUrl) ? normalizeTrailingSlashUrl(rawAppUrl) : '';
  const sharedPreviewUrl =
    devUrl && devUrl.includes('://ais-dev-')
      ? devUrl.replace('://ais-dev-', '://ais-pre-')
      : '';

  const requestedUrl = typeof req.query.url === 'string' ? req.query.url.trim() : '';
  const targetUrl = requestedUrl || sharedPreviewUrl || devUrl;

  if (!targetUrl) {
    return res.json({
      url: '',
      reachable: false,
      status: 0,
      reason: 'no_url',
      devUrl,
      sharedPreviewUrl
    });
  }

  if (!isAllowedRunAppCheckUrl(targetUrl)) {
    return res.status(400).json({
      error: 'Solo se permite verificar URLs HTTPS públicas de Cloud Run / AI Studio (*.run.app).'
    });
  }

  const probeResult = await probePublicRunAppUrl(targetUrl);
  const requestHost = String(req.headers['x-forwarded-host'] || req.headers.host || '')
    .split(',')[0]
    .trim()
    .toLowerCase()
    .replace(/:\d+$/, '');
  let targetHost = '';
  try {
    targetHost = new URL(targetUrl).hostname.toLowerCase();
  } catch {
    targetHost = '';
  }
  const isSelfPublicHost =
    Boolean(requestHost) &&
    targetHost === requestHost &&
    !targetHost.startsWith('ais-dev-') &&
    !targetHost.startsWith('ais-pre-');

  const finalResult =
    !probeResult.reachable && probeResult.reason === 'network_error' && isSelfPublicHost
      ? { ...probeResult, reachable: true, status: 200, reason: 'ok' as const }
      : probeResult;

  return res.json({
    ...finalResult,
    devUrl,
    sharedPreviewUrl
  });
});

async function bootstrap() {
  const distPath = path.resolve(__dirname, 'dist');
  const hasBuiltDist = fs.existsSync(path.resolve(distPath, 'index.html'));
  const isProduction =
    hasBuiltDist &&
    (process.env.NODE_ENV === 'production' || process.env.NODE_ENV !== 'development');

  if (!isProduction) {
    const { createServer: createViteServer } = await import('vite');
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: 'spa'
    });
    app.use(vite.middlewares);
  } else {
    app.use(express.static(distPath));
    app.get('*', (_req, res) => {
      res.sendFile(path.resolve(distPath, 'index.html'));
    });
  }

  app.listen(PORT, '0.0.0.0', () => {
    console.log(`Servidor de Consulta de Turnos activo en http://0.0.0.0:${PORT}`);
  });
}

bootstrap().catch((err) => {
  console.error('Error iniciando el servidor:', err);
  process.exit(1);
});
