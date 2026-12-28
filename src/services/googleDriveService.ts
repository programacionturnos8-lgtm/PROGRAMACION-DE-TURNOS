import { getAccessToken } from './googleAuth';

export interface DriveFileItem {
  id: string;
  name: string;
  mimeType: string;
  modifiedTime?: string;
  size?: string;
  iconLink?: string;
  suggestedType?: 'maestro' | 'programacion' | 'desconocido';
}

/**
 * Consulta archivos de Excel y Google Sheets alojados en la unidad de Google Drive del usuario.
 */
export async function listDriveSpreadsheets(): Promise<DriveFileItem[]> {
  const token = await getAccessToken();
  if (!token) {
    throw new Error('No hay sesión iniciada en Google. Por favor inicia sesión.');
  }

  // Buscar archivos de hojas de cálculo (Google Sheets, .xlsx, .xls, .csv)
  const q = encodeURIComponent(
    "trashed = false and (" +
    "mimeType = 'application/vnd.google-apps.spreadsheet' or " +
    "mimeType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' or " +
    "mimeType = 'application/vnd.ms-excel' or " +
    "mimeType = 'text/csv' or " +
    "name contains '.xlsx' or " +
    "name contains '.xls')"
  );

  const fields = encodeURIComponent('files(id, name, mimeType, modifiedTime, size, iconLink)');
  const url = `https://www.googleapis.com/drive/v3/files?q=${q}&orderBy=modifiedTime desc&pageSize=30&fields=${fields}`;

  const res = await fetch(url, {
    headers: { Authorization: `Bearer ${token}` }
  });

  if (!res.ok) {
    const errorData = await res.json().catch(() => ({}));
    throw new Error(errorData.error?.message || `Error al consultar Google Drive (${res.status})`);
  }

  const data = await res.json();
  const rawFiles: any[] = data.files || [];

  return rawFiles.map(f => {
    const lower = (f.name || '').toLowerCase();
    let suggested: 'maestro' | 'programacion' | 'desconocido' = 'desconocido';

    if (lower.includes('maestro') || lower.includes('personal') || lower.includes('colaborador') || lower.includes('empleado') || lower.includes('trabajador')) {
      suggested = 'maestro';
    } else if (lower.includes('turno') || lower.includes('programacion') || lower.includes('horario') || lower.includes('planta') || lower.includes('linea')) {
      suggested = 'programacion';
    }

    return {
      id: f.id,
      name: f.name,
      mimeType: f.mimeType,
      modifiedTime: f.modifiedTime,
      size: f.size,
      iconLink: f.iconLink,
      suggestedType: suggested
    };
  });
}

/**
 * Descarga el contenido binario de un archivo de Google Drive en formato ArrayBuffer.
 * Si es una hoja nativa de Google Sheets, la exporta transparentemente a formato XLSX.
 */
export async function downloadDriveFileBuffer(fileId: string, mimeType: string): Promise<ArrayBuffer> {
  const token = await getAccessToken();
  if (!token) {
    throw new Error('No hay sesión iniciada en Google. Por favor inicia sesión.');
  }

  let downloadUrl: string;

  if (mimeType === 'application/vnd.google-apps.spreadsheet') {
    // Exportar Google Sheet a archivo Excel .xlsx
    downloadUrl = `https://www.googleapis.com/drive/v3/files/${fileId}/export?mimeType=application/vnd.openxmlformats-officedocument.spreadsheetml.sheet`;
  } else {
    // Archivo binario directo (.xlsx / .xls / .csv)
    downloadUrl = `https://www.googleapis.com/drive/v3/files/${fileId}?alt=media`;
  }

  const res = await fetch(downloadUrl, {
    headers: { Authorization: `Bearer ${token}` }
  });

  if (!res.ok) {
    const errorText = await res.text().catch(() => '');
    throw new Error(`Error descargando archivo de Google Drive (${res.status}): ${errorText.substring(0, 100)}`);
  }

  return await res.arrayBuffer();
}

/**
 * Extrae el identificador único de un enlace de Google Drive o Google Sheets.
 */
export function extractDriveFileId(input: string): string | null {
  if (!input) return null;
  const trimmed = input.trim();

  // Caso 1: https://docs.google.com/spreadsheets/d/{ID}/edit o /u/0/d/{ID}
  const sheetsMatch = trimmed.match(/\/spreadsheets(?:\/u\/\d+)?\/d\/([a-zA-Z0-9_-]+)/);
  if (sheetsMatch) return sheetsMatch[1];

  // Caso 2: https://drive.google.com/file/d/{ID}/view o /u/0/d/{ID}
  const driveMatch = trimmed.match(/\/file(?:\/u\/\d+)?\/d\/([a-zA-Z0-9_-]+)/);
  if (driveMatch) return driveMatch[1];

  // Caso 3: ...id={ID}
  const idParamMatch = trimmed.match(/[?&]id=([a-zA-Z0-9_-]+)/);
  if (idParamMatch) return idParamMatch[1];

  // Caso 4: Carpeta /folders/{ID}
  const folderMatch = trimmed.match(/\/folders\/([a-zA-Z0-9_-]+)/);
  if (folderMatch) return folderMatch[1];

  // Caso 5: Es el ID directo alfanumérico (ej: 1BxiMVs0XRA5nFMdKvBdBZjgmUUqptlbs74OgvE2upms)
  if (/^[a-zA-Z0-9_-]{20,}$/.test(trimmed)) {
    return trimmed;
  }

  return null;
}

/**
 * Descarga una hoja de cálculo a partir de su enlace de Drive o ID.
 * Utiliza el endpoint proxy del servidor o descarga autenticada con token de Google.
 */
export async function downloadSpreadsheetByUrlOrId(urlOrId: string): Promise<{ buffer: ArrayBuffer; name: string }> {
  const fileId = extractDriveFileId(urlOrId);
  if (!fileId) {
    throw new Error('No se reconoció un enlace o ID de Google Drive válido. Debe ser un link de Google Sheets o archivo de Drive.');
  }

  const token = await getAccessToken();

  // Intento 1: Proxy del servidor (elimina problemas de CORS y bloqueos de red)
  try {
    const proxyHeaders: Record<string, string> = {};
    if (token) {
      proxyHeaders['Authorization'] = `Bearer ${token}`;
    }
    const proxyRes = await fetch(`/api/drive/download?id=${encodeURIComponent(fileId)}`, {
      headers: proxyHeaders
    });

    if (proxyRes.ok) {
      const buffer = await proxyRes.arrayBuffer();
      const rawHeader = proxyRes.headers.get('X-Filename');
      const filename = rawHeader ? decodeURIComponent(rawHeader) : `Hoja_Drive_${fileId.substring(0, 8)}.xlsx`;
      return { buffer, name: filename };
    }
  } catch (proxyErr) {
    console.warn('Proxy del servidor no disponible, intentando cliente directo:', proxyErr);
  }

  // Intento 2: Si tenemos token de autenticación directo en el cliente
  if (token) {
    try {
      const metaRes = await fetch(`https://www.googleapis.com/drive/v3/files/${fileId}?fields=id,name,mimeType`, {
        headers: { Authorization: `Bearer ${token}` }
      });

      if (metaRes.ok) {
        const meta = await metaRes.json();
        const buffer = await downloadDriveFileBuffer(meta.id, meta.mimeType);
        return { buffer, name: meta.name || 'Archivo_Drive.xlsx' };
      }
    } catch (e) {
      console.warn('Fallo descarga autenticada en cliente, intentando export público:', e);
    }
  }

  // Intento 3: Exportación directa como xlsx (para hojas de Google Sheets con permiso público)
  try {
    const directExportUrl = `https://docs.google.com/spreadsheets/d/${fileId}/export?format=xlsx`;
    const res = await fetch(directExportUrl);

    if (res.ok) {
      const buffer = await res.arrayBuffer();
      return { buffer, name: `Google_Sheet_${fileId.substring(0, 8)}.xlsx` };
    }
  } catch (e) {
    console.warn('Fallo export directo:', e);
  }

  throw new Error(
    'No se pudo descargar el archivo desde Google Drive. Asegúrate de que el archivo tenga permiso "Cualquier persona con el enlace puede ver" o conéctate con Google Drive.'
  );
}

