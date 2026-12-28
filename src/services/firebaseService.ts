import { initializeApp, getApps, getApp } from 'firebase/app';
import { getAuth } from 'firebase/auth';
import {
  getFirestore,
  doc,
  collection,
  getDoc,
  getDocs,
  getDocFromServer,
  setDoc,
  deleteDoc,
  query,
  limit,
  writeBatch,
  serverTimestamp
} from 'firebase/firestore';
import firebaseConfig from '../../firebase-applet-config.json';
import {
  Collaborator,
  ShiftEquivalence,
  ShiftRecord,
  QueryResult,
  SystemAlert,
  CoordinatorInfo,
  LineTeammateRecord
} from '../types/shifts';
import {
  cleanCedula,
  cedulasEqual,
  canonicalNumericCedulaKey,
  isExplicitValidCedula,
  areNamesMatching,
  findEquivalenceForCode,
  buildCoordinatorId,
  isCollaboratorProductivityOperator,
  buildLineRosterForCollaborator,
  isGenericShiftCargo
} from './matcherService';

const app = getApps().length > 0 ? getApp() : initializeApp(firebaseConfig);
export const auth = getAuth(app);
export const db = firebaseConfig.firestoreDatabaseId
  ? getFirestore(app, firebaseConfig.firestoreDatabaseId)
  : getFirestore(app);

export enum OperationType {
  CREATE = 'create',
  UPDATE = 'update',
  DELETE = 'delete',
  LIST = 'list',
  GET = 'get',
  WRITE = 'write'
}

export interface FirestoreErrorInfo {
  error: string;
  operationType: OperationType;
  path: string | null;
  authInfo: {
    userId?: string | null;
    email?: string | null;
    emailVerified?: boolean | null;
    isAnonymous?: boolean | null;
    tenantId?: string | null;
    providerInfo?: {
      providerId?: string | null;
      email?: string | null;
    }[];
  };
}

export function handleFirestoreError(
  error: unknown,
  operationType: OperationType,
  path: string | null
): never {
  const errInfo: FirestoreErrorInfo = {
    error: error instanceof Error ? error.message : String(error),
    authInfo: {
      userId: auth.currentUser?.uid,
      email: auth.currentUser?.email,
      emailVerified: auth.currentUser?.emailVerified,
      isAnonymous: auth.currentUser?.isAnonymous,
      tenantId: auth.currentUser?.tenantId,
      providerInfo:
        auth.currentUser?.providerData?.map((provider) => ({
          providerId: provider.providerId,
          email: provider.email
        })) || []
    },
    operationType,
    path
  };
  console.error('Firestore Error: ', JSON.stringify(errInfo));
  throw new Error(JSON.stringify(errInfo));
}

export async function testConnection(): Promise<boolean> {
  try {
    await getDocFromServer(doc(db, 'test', 'connection'));
    return true;
  } catch (error) {
    if (error instanceof Error && error.message.includes('the client is offline')) {
      console.error('Error de conexión con Firebase Firestore: el cliente está sin conexión.');
    }
    return false;
  }
}

export const SUPER_ADMIN_EMAIL = 'programacionturnos8@gmail.com';
const ADMIN_EMAIL_PATTERN = /^[a-z0-9._%+\-]+@[a-z0-9.\-]+\.[a-z]{2,}$/;

export interface AuthorizedAdminEntry {
  email: string;
  role: 'admin';
  addedByEmail: string;
}

export function normalizeAdminEmail(rawEmail: string): string {
  return String(rawEmail || '').trim().toLowerCase().slice(0, 180);
}

export function isValidAdminEmail(rawEmail: string): boolean {
  const email = normalizeAdminEmail(rawEmail);
  return email.length >= 5 && email.length <= 180 && ADMIN_EMAIL_PATTERN.test(email);
}

export function formatCloudPermissionError(err: unknown): string {
  const rawMsg = err instanceof Error ? err.message : String(err || '');
  if (/permission|insufficient|permission-denied/i.test(rawMsg)) {
    const activeEmail = auth.currentUser?.email;
    if (activeEmail && activeEmail.toLowerCase() !== SUPER_ADMIN_EMAIL) {
      return `La cuenta ${activeEmail} aún no está autorizada para publicar turnos en la nube. Pídele a ${SUPER_ADMIN_EMAIL} que agregue este correo en Consola > Administradores.`;
    }
    return `Permisos insuficientes en Firebase. Verifica haber iniciado sesión con ${SUPER_ADMIN_EMAIL} o con una cuenta Google autorizada.`;
  }
  return rawMsg || 'Error de comunicación con la nube.';
}

export async function checkCurrentUserCloudAdminAccess(): Promise<{
  isAdmin: boolean;
  isSuperAdmin: boolean;
  email: string;
}> {
  const user = auth.currentUser;
  const email = normalizeAdminEmail(user?.email || '');
  if (!user || !email || !user.emailVerified) {
    return { isAdmin: false, isSuperAdmin: false, email };
  }
  if (email === SUPER_ADMIN_EMAIL) {
    return { isAdmin: true, isSuperAdmin: true, email };
  }
  try {
    const uidSnap = await getDoc(doc(db, 'admins', user.uid));
    if (uidSnap.exists()) {
      return { isAdmin: true, isSuperAdmin: false, email };
    }
    if (isValidAdminEmail(email)) {
      const emailSnap = await getDoc(doc(db, 'adminEmails', email));
      if (emailSnap.exists()) {
        return { isAdmin: true, isSuperAdmin: false, email };
      }
    }
    return { isAdmin: false, isSuperAdmin: false, email };
  } catch {
    return { isAdmin: false, isSuperAdmin: false, email };
  }
}

export async function listAuthorizedAdminEmails(): Promise<AuthorizedAdminEntry[]> {
  const user = auth.currentUser;
  if (!user || normalizeAdminEmail(user.email || '') !== SUPER_ADMIN_EMAIL) {
    return [];
  }
  const path = 'adminEmails';
  try {
    const snap = await getDocs(query(collection(db, 'adminEmails'), limit(100)));
    return snap.docs
      .map((d) => {
        const data = d.data();
        return {
          email: normalizeAdminEmail(String(data.email || d.id)),
          role: 'admin' as const,
          addedByEmail: normalizeAdminEmail(String(data.addedByEmail || SUPER_ADMIN_EMAIL))
        };
      })
      .sort((a, b) => a.email.localeCompare(b.email, 'es'));
  } catch (err) {
    handleFirestoreError(err, OperationType.LIST, path);
  }
}

export async function addAuthorizedAdminEmail(rawEmail: string): Promise<AuthorizedAdminEntry> {
  const user = auth.currentUser;
  const activeEmail = normalizeAdminEmail(user?.email || '');
  if (!user || activeEmail !== SUPER_ADMIN_EMAIL) {
    throw new Error(`Solo el administrador principal (${SUPER_ADMIN_EMAIL}) puede autorizar nuevos correos.`);
  }
  const normalized = normalizeAdminEmail(rawEmail);
  if (!isValidAdminEmail(normalized)) {
    throw new Error('Ingresa un correo electrónico válido (ejemplo: coordinador@empresa.com).');
  }
  if (normalized === SUPER_ADMIN_EMAIL) {
    throw new Error(`${SUPER_ADMIN_EMAIL} ya es el administrador principal.`);
  }

  const path = `adminEmails/${normalized}`;
  try {
    await setDoc(doc(db, 'adminEmails', normalized), {
      email: normalized,
      role: 'admin',
      addedByUid: user.uid,
      addedByEmail: activeEmail,
      addedAt: serverTimestamp()
    });
    return {
      email: normalized,
      role: 'admin',
      addedByEmail: activeEmail
    };
  } catch (err) {
    handleFirestoreError(err, OperationType.WRITE, path);
  }
}

export async function removeAuthorizedAdminEmail(rawEmail: string): Promise<void> {
  const user = auth.currentUser;
  const activeEmail = normalizeAdminEmail(user?.email || '');
  if (!user || activeEmail !== SUPER_ADMIN_EMAIL) {
    throw new Error(`Solo el administrador principal (${SUPER_ADMIN_EMAIL}) puede revocar accesos.`);
  }
  const normalized = normalizeAdminEmail(rawEmail);
  if (!isValidAdminEmail(normalized)) {
    throw new Error('Correo electrónico inválido.');
  }
  const path = `adminEmails/${normalized}`;
  try {
    await deleteDoc(doc(db, 'adminEmails', normalized));
  } catch (err) {
    handleFirestoreError(err, OperationType.DELETE, path);
  }
}

export interface CloudPublicationMeta {
  pubId: string;
  activeVersionId: string;
  titulo: string;
  lastSyncTime: string;
  totalCollaborators: number;
  totalShifts: number;
  equivalences: ShiftEquivalence[];
}

function sanitizeString(val: unknown, maxLen: number): string {
  return String(val ?? '').trim().slice(0, maxLen);
}

/**
 * Publica el maestro de colaboradores, turnos y tabla de equivalencias en Firestore
 * indexando cada colaborador por su cédula para consultas instantáneas desde Link o QR.
 */
export async function publishScheduleToCloud(params: {
  collaborators: Collaborator[];
  shifts: ShiftRecord[];
  equivalences: ShiftEquivalence[];
  lastSyncTime: string;
  titulo?: string;
}): Promise<CloudPublicationMeta> {
  const user = auth.currentUser;
  if (!user) {
    throw new Error('Debes iniciar sesión con tu cuenta Google de administrador para publicar en la nube.');
  }

  const versionId = `v-${Date.now()}`;
  const titulo = sanitizeString(params.titulo || 'Programación Oficial Grupo QBCo', 150) || 'Programación Oficial Grupo QBCo';
  const syncLabel =
    sanitizeString(
      params.lastSyncTime || `Publicado ${new Date().toLocaleDateString('es-ES')} ${new Date().toLocaleTimeString('es-ES', { hour: '2-digit', minute: '2-digit' })}`,
      200
    ) || 'Publicado en la nube';

  // Acotar equivalencias a los límites del blueprint (máx 150)
  const boundedEquivs: ShiftEquivalence[] = params.equivalences.slice(0, 150).map((eq) => ({
    codigo: sanitizeString(eq.codigo, 30).toUpperCase(),
    descripcion: sanitizeString(eq.descripcion, 140),
    horario: sanitizeString(eq.horario, 140),
    categoria: eq.categoria || 'operativo'
  }));

  const equivMap = new Map<string, ShiftEquivalence>();
  boundedEquivs.forEach((e) => equivMap.set(e.codigo, e));

  // Unificar colaboradores del maestro + colaboradores inferidos con cédula en turnos (normalizando ceros a la izquierda)
  const allColabsMap = new Map<string, Collaborator>();
  const toPublishCedulaKey = (rawCed: string | number): string => {
    const cleaned = cleanCedula(rawCed);
    if (!cleaned) return '';
    return /^\d{4,}$/.test(cleaned) ? canonicalNumericCedulaKey(cleaned) : cleaned;
  };

  for (const c of params.collaborators) {
    const ced = toPublishCedulaKey(c.cedula);
    if (ced.length >= 4 && ced.length <= 30 && /^[0-9a-zA-Z_-]+$/.test(ced)) {
      const cleanFunciones = sanitizeString(c.funcionesDefault || '', 240);
      const cleanBossName = sanitizeString(c.jefeDefault?.nombre || '', 160);
      const cleanBossTel = sanitizeString(c.jefeDefault?.telefono || '', 40);
      const cleanBossPhoto = sanitizeString(c.jefeDefault?.fotoUrl || '', 59000);
      allColabsMap.set(ced, {
        cedula: ced,
        nombreCompleto: sanitizeString(c.nombreCompleto, 160) || `Colaborador ${ced}`,
        cargoDefault: sanitizeString(c.cargoDefault || '', 120),
        funcionesDefault: cleanFunciones || undefined,
        jefeDefault: cleanBossName
          ? {
              nombre: cleanBossName,
              telefono: cleanBossTel || undefined,
              fotoUrl: cleanBossPhoto || undefined
            }
          : undefined
      });
    }
  }
  for (const s of params.shifts) {
    const ced = toPublishCedulaKey(s.cedula || '');
    if (ced.length >= 4 && ced.length <= 30 && /^[0-9a-zA-Z_-]+$/.test(ced)) {
      const existing = allColabsMap.get(ced);
      const shiftFunciones = sanitizeString(s.funciones || '', 240);
      const shiftBossName = sanitizeString(s.coordinador?.nombre || '', 160);
      const shiftBossTel = sanitizeString(s.coordinador?.telefono || '', 40);
      const shiftBossPhoto = sanitizeString(s.coordinador?.fotoUrl || '', 59000);
      if (!existing) {
        allColabsMap.set(ced, {
          cedula: ced,
          nombreCompleto: sanitizeString(s.nombreColaborador, 160) || `Colaborador ${ced}`,
          cargoDefault: sanitizeString(s.cargo || '', 120),
          funcionesDefault: shiftFunciones || undefined,
          jefeDefault: shiftBossName
            ? {
                nombre: shiftBossName,
                telefono: shiftBossTel || undefined,
                fotoUrl: shiftBossPhoto || undefined
              }
            : undefined
        });
      } else {
        if (existing.nombreCompleto.startsWith('Colaborador ') && s.nombreColaborador && !s.nombreColaborador.startsWith('Colaborador ')) {
          existing.nombreCompleto = sanitizeString(s.nombreColaborador, 160);
        }
        if (!existing.funcionesDefault && shiftFunciones) {
          existing.funcionesDefault = shiftFunciones;
        }
        if (!existing.jefeDefault?.nombre && shiftBossName) {
          existing.jefeDefault = {
            nombre: shiftBossName,
            telefono: shiftBossTel || undefined,
            fotoUrl: shiftBossPhoto || undefined
          };
        } else if (existing.jefeDefault) {
          const sameBoss = !shiftBossName || areNamesMatching(existing.jefeDefault.nombre, shiftBossName).match;
          if (sameBoss) {
            if (!existing.jefeDefault.telefono && shiftBossTel) {
              existing.jefeDefault = { ...existing.jefeDefault, telefono: shiftBossTel };
            }
            if (!existing.jefeDefault.fotoUrl && shiftBossPhoto) {
              existing.jefeDefault = { ...existing.jefeDefault, fotoUrl: shiftBossPhoto };
            }
          }
        }
      }
    }
  }

  const allColabs = Array.from(allColabsMap.values());

  // Enriquecer cada turno con funcionesDefault y jefeDefault del colaborador antes de publicar coordinadores y armar líneas
  const resolvedShiftsForPublish: ShiftRecord[] = params.shifts.map((s) => {
    const cedKey = toPublishCedulaKey(s.cedula || '');
    let matchedCol = cedKey ? allColabsMap.get(cedKey) : undefined;
    if (!matchedCol && s.nombreColaborador) {
      let bestScore = 0;
      for (const c of allColabs) {
        const res = areNamesMatching(s.nombreColaborador, c.nombreCompleto);
        if (res.match && res.confidence > bestScore) {
          bestScore = res.confidence;
          matchedCol = c;
        }
      }
    }
    if (!matchedCol) return s;

    let resolvedCoord = s.coordinador;
    if (!resolvedCoord?.nombre && matchedCol.jefeDefault?.nombre) {
      resolvedCoord = {
        id: buildCoordinatorId(matchedCol.jefeDefault.nombre),
        nombre: matchedCol.jefeDefault.nombre,
        telefono: matchedCol.jefeDefault.telefono,
        fotoUrl: matchedCol.jefeDefault.fotoUrl
      };
    } else if (resolvedCoord?.nombre && (!resolvedCoord.telefono || !resolvedCoord.fotoUrl) && matchedCol.jefeDefault) {
      const sameBoss =
        !matchedCol.jefeDefault.nombre ||
        areNamesMatching(resolvedCoord.nombre, matchedCol.jefeDefault.nombre).match;
      if (sameBoss) {
        resolvedCoord = {
          ...resolvedCoord,
          telefono: resolvedCoord.telefono || matchedCol.jefeDefault.telefono,
          fotoUrl: resolvedCoord.fotoUrl || matchedCol.jefeDefault.fotoUrl
        };
      }
    }

    const resolvedCargo =
      matchedCol.cargoDefault && !isGenericShiftCargo(matchedCol.cargoDefault) && isGenericShiftCargo(s.cargo)
        ? matchedCol.cargoDefault
        : s.cargo;

    return {
      ...s,
      cargo: resolvedCargo,
      funciones: s.funciones || matchedCol.funcionesDefault,
      coordinador: resolvedCoord
    };
  });

  // Construir mapa de homónimos exactos por nombre (solo para proteger coincidencias sin cédula)
  const exactHomonymsMap = new Map<string, string>();
  for (const colab of allColabs) {
    const conflicts = allColabs.filter((other) => {
      if (other.cedula === colab.cedula) return false;
      const m = areNamesMatching(colab.nombreCompleto, other.nombreCompleto);
      return m.match && m.confidence >= 0.98;
    });
    if (conflicts.length > 0) {
      exactHomonymsMap.set(
        colab.cedula,
        sanitizeString(
          `Se detectó un homónimo exacto con la cédula ${colab.cedula} (${conflicts.map((x) => x.cedula).join(', ')}) en turnos sin número de cédula.`,
          300
        )
      );
    }
  }

  // Crear documento de versión
  const versionPath = `publications/${versionId}`;
  const versionPayload = {
    titulo,
    activeVersionId: versionId,
    lastSyncTime: syncLabel,
    totalCollaborators: allColabs.length,
    totalShifts: resolvedShiftsForPublish.length,
    equivalences: boundedEquivs,
    updatedAt: serverTimestamp(),
    updatedByUid: user.uid
  };

  try {
    await setDoc(doc(db, 'publications', versionId), versionPayload);
  } catch (err) {
    handleFirestoreError(err, OperationType.WRITE, versionPath);
  }

  // Pre-agrupar turnos para cada colaborador y recopilar perfiles únicos de coordinadores (desde turnos y jefeDefault)
  const coordinatorsMap = new Map<string, CoordinatorInfo>();
  const registerPublishedCoord = (info: { id?: string; nombre: string; telefono?: string; fotoUrl?: string }) => {
    const rawId = info.id || buildCoordinatorId(info.nombre);
    const safeCoordId = /^[a-zA-Z0-9_-]{1,128}$/.test(rawId) ? rawId : buildCoordinatorId(info.nombre);
    const existingCoord = coordinatorsMap.get(safeCoordId);
    coordinatorsMap.set(safeCoordId, {
      id: safeCoordId,
      nombre: sanitizeString(info.nombre, 160),
      telefono: sanitizeString(info.telefono || existingCoord?.telefono || '', 40) || undefined,
      fotoUrl: sanitizeString(info.fotoUrl || existingCoord?.fotoUrl || '', 59000) || undefined
    });
  };
  for (const s of resolvedShiftsForPublish) {
    if (s.coordinador?.nombre) {
      registerPublishedCoord(s.coordinador);
    }
  }
  for (const c of allColabs) {
    if (c.jefeDefault?.nombre) {
      registerPublishedCoord(c.jefeDefault);
    }
  }

  const allCoords = Array.from(coordinatorsMap.values());
  const BATCH_SIZE = 350;

  for (let i = 0; i < allCoords.length; i += BATCH_SIZE) {
    const chunk = allCoords.slice(i, i + BATCH_SIZE);
    const batch = writeBatch(db);
    for (const coord of chunk) {
      const coordRef = doc(db, 'publications', versionId, 'coordinators', coord.id);
      batch.set(coordRef, {
        coordId: coord.id,
        nombre: sanitizeString(coord.nombre, 160),
        telefono: sanitizeString(coord.telefono || '', 40),
        fotoUrl: sanitizeString(coord.fotoUrl || '', 59000),
        updatedAt: serverTimestamp(),
        updatedByUid: user.uid
      });
    }
    try {
      await batch.commit();
    } catch (err) {
      handleFirestoreError(err, OperationType.WRITE, `${versionPath}/coordinators`);
    }
  }

  for (let i = 0; i < allColabs.length; i += BATCH_SIZE) {
    const chunk = allColabs.slice(i, i + BATCH_SIZE);
    const batch = writeBatch(db);

    for (const colab of chunk) {
      let matchedByNameWithoutCedula = false;
      const matchedRawShifts = resolvedShiftsForPublish
        .filter((shift) => {
          const shiftCed = cleanCedula(shift.cedula || '');
          // Si el turno trae cédula explícita válida (>=4 dígitos), exigir coincidencia por cédula (tolerando ceros a la izquierda)
          if (isExplicitValidCedula(shiftCed)) {
            return cedulasEqual(shiftCed, colab.cedula);
          }
          // Solo si el turno no trae cédula, buscar coincidencia por nombre y evitar asignar si corresponde mejor a otro colaborador
          const check = areNamesMatching(shift.nombreColaborador, colab.nombreCompleto);
          if (!check.match) return false;
          for (const other of allColabs) {
            if (other.cedula === colab.cedula) continue;
            const otherCheck = areNamesMatching(shift.nombreColaborador, other.nombreCompleto);
            if (otherCheck.match && otherCheck.confidence > check.confidence) {
              return false;
            }
          }
          matchedByNameWithoutCedula = true;
          return true;
        })
        .sort((a, b) => new Date(a.fecha).getTime() - new Date(b.fecha).getTime());

      const matchedShifts = matchedRawShifts
        .slice(0, 120)
        .map((s) => {
          const codeKey = sanitizeString(s.codigoTurno, 30).toUpperCase();
          const eq = findEquivalenceForCode(codeKey, equivMap) || s.equivalencia;
          const coordId = s.coordinador?.nombre
            ? sanitizeString(s.coordinador.id || buildCoordinatorId(s.coordinador.nombre), 128)
            : '';
          return {
            id: sanitizeString(s.id, 80),
            nombreColaborador: sanitizeString(s.nombreColaborador || colab.nombreCompleto, 160),
            cedula: colab.cedula,
            cargo: sanitizeString(s.cargo || colab.cargoDefault || 'Operativo', 120),
            funciones: sanitizeString(s.funciones || colab.funcionesDefault || '', 240),
            notaCapacitacion: sanitizeString(s.notaCapacitacion || '', 300),
            coordinadorId: coordId,
            coordinadorNombre: sanitizeString(s.coordinador?.nombre || '', 160),
            coordinadorTelefono: sanitizeString(s.coordinador?.telefono || '', 40),
            fecha: sanitizeString(s.fecha, 30),
            linea: sanitizeString(s.linea || 'Planta Principal', 120),
            codigoTurno: codeKey,
            horario: sanitizeString(eq?.horario || '', 140),
            descripcion: sanitizeString(eq?.descripcion || '', 140),
            categoria: sanitizeString(eq?.categoria || 'operativo', 30),
            esCodigoDesconocido: !eq && codeKey.length > 0
          };
        });

      const isAmb = matchedByNameWithoutCedula && exactHomonymsMap.has(colab.cedula);
      const esOperarioProductividad =
        !isAmb && isCollaboratorProductivityOperator(colab, matchedRawShifts);
      const rawLineRoster = esOperarioProductividad
        ? buildLineRosterForCollaborator(colab, matchedRawShifts, resolvedShiftsForPublish, equivMap)
        : [];
      const personalLinea = rawLineRoster.slice(0, 250).map((item) => ({
        id: sanitizeString(item.id, 80),
        nombreColaborador: sanitizeString(item.nombreColaborador, 160),
        cargo: sanitizeString(item.cargo, 120),
        funciones: sanitizeString(item.funciones || '', 240),
        fecha: sanitizeString(item.fecha, 30),
        linea: sanitizeString(item.linea, 120),
        codigoTurno: sanitizeString(item.codigoTurno, 30),
        horario: sanitizeString(item.horario || '', 140),
        descripcionTurno: sanitizeString(item.descripcionTurno || '', 140),
        coordinadorNombre: sanitizeString(item.coordinadorNombre || '', 160),
        coordinadorTelefono: sanitizeString(item.coordinadorTelefono || '', 40),
        esMismoTurno: Boolean(item.esMismoTurno),
        esColaboradorActual: Boolean(item.esColaboradorActual)
      }));

      const rawJefeCoordId = colab.jefeDefault?.nombre
        ? buildCoordinatorId(colab.jefeDefault.nombre)
        : '';
      const safeJefeCoordId =
        rawJefeCoordId && /^[a-zA-Z0-9_-]{1,128}$/.test(rawJefeCoordId) ? rawJefeCoordId : '';
      const jefeNombre = colab.jefeDefault?.nombre ? sanitizeString(colab.jefeDefault.nombre, 160) : '';
      const jefeTelefono = colab.jefeDefault?.telefono ? sanitizeString(colab.jefeDefault.telefono, 40) : '';

      const docRef = doc(db, 'publications', versionId, 'collaborators', colab.cedula);
      batch.set(docRef, {
        cedula: colab.cedula,
        nombreCompleto: sanitizeString(colab.nombreCompleto, 160),
        cargoDefault: sanitizeString(colab.cargoDefault || '', 120),
        funcionesDefault: sanitizeString(colab.funcionesDefault || '', 240),
        jefeCoordId: safeJefeCoordId,
        jefeNombre,
        jefeTelefono,
        esOperarioProductividad,
        personalLinea,
        isAmbiguous: isAmb,
        ambiguityDetail: isAmb ? exactHomonymsMap.get(colab.cedula) || '' : '',
        turnos: isAmb ? [] : matchedShifts,
        updatedAt: serverTimestamp(),
        updatedByUid: user.uid
      });
    }

    try {
      await batch.commit();
    } catch (err) {
      handleFirestoreError(err, OperationType.WRITE, `${versionPath}/collaborators`);
    }
  }

  // Actualizar puntero canónico 'actual' para que el QR permanente siempre apunte a lo último
  try {
    await setDoc(doc(db, 'publications', 'actual'), versionPayload);
  } catch (err) {
    handleFirestoreError(err, OperationType.WRITE, 'publications/actual');
  }

  return {
    pubId: 'actual',
    activeVersionId: versionId,
    titulo,
    lastSyncTime: syncLabel,
    totalCollaborators: allColabs.length,
    totalShifts: params.shifts.length,
    equivalences: boundedEquivs
  };
}

async function getDocPreferServer(docRef: ReturnType<typeof doc>) {
  try {
    return await getDocFromServer(docRef);
  } catch {
    return await getDoc(docRef);
  }
}

/**
 * Obtiene la metadata de la publicación activa en Firestore (p. ej. "actual" o un ID de versión).
 */
export async function fetchActivePublicationMeta(pubId: string = 'actual'): Promise<CloudPublicationMeta | null> {
  const safeId = /^[a-zA-Z0-9_-]{1,128}$/.test(pubId) ? pubId : 'actual';
  const path = `publications/${safeId}`;
  try {
    const snap = await getDocPreferServer(doc(db, 'publications', safeId));
    if (!snap.exists()) return null;
    const data = snap.data();
    return {
      pubId: safeId,
      activeVersionId: String(data.activeVersionId || safeId),
      titulo: String(data.titulo || 'Programación Oficial Grupo QBCo'),
      lastSyncTime: String(data.lastSyncTime || 'Sincronizado en la nube'),
      totalCollaborators: Number(data.totalCollaborators || 0),
      totalShifts: Number(data.totalShifts || 0),
      equivalences: Array.isArray(data.equivalences) ? (data.equivalences as ShiftEquivalence[]) : []
    };
  } catch (err) {
    // Si hay error de red o aún no existe la publicación, manejar limpiamente sin romper la pantalla pública
    console.warn(`No se pudo consultar ${path}:`, err);
    return null;
  }
}

/**
 * Consulta los turnos de un único colaborador por cédula directamente desde Firestore.
 */
export async function fetchCollaboratorFromCloud(
  versionId: string,
  rawCedula: string,
  equivalences: ShiftEquivalence[]
): Promise<{ result?: QueryResult; error?: string; isAmbiguous?: boolean }> {
  const cleaned = cleanCedula(rawCedula);
  if (!cleaned || cleaned.length < 4 || cleaned.length > 30 || !/^[0-9a-zA-Z_-]+$/.test(cleaned)) {
    return { error: 'Por favor ingresa un número de cédula válido (entre 4 y 30 dígitos).' };
  }

  const path = `publications/${versionId}/collaborators/${cleaned}`;
  try {
    let snap = await getDocPreferServer(doc(db, 'publications', versionId, 'collaborators', cleaned));
    if (!snap.exists() && /^0+\d{4,}$/.test(cleaned)) {
      const stripped = canonicalNumericCedulaKey(cleaned);
      if (stripped && stripped !== cleaned) {
        snap = await getDocPreferServer(doc(db, 'publications', versionId, 'collaborators', stripped));
      }
    }
    if (!snap.exists()) {
      return {
        error: `No se encontró ningún colaborador registrado con la identificación "${rawCedula}". Verifica el número o contacta al administrador de talento humano.`
      };
    }

    const data = snap.data();
    if (data.isAmbiguous) {
      return {
        isAmbiguous: true,
        error:
          data.ambiguityDetail ||
          `Atención: Se detectó una ambigüedad en el registro de nombres con la cédula ${cleaned}. Por seguridad institucional, contacta al administrador.`
      };
    }

    const equivMap = new Map<string, ShiftEquivalence>();
    equivalences.forEach((e) => equivMap.set(e.codigo.trim().toUpperCase(), e));

    const rawTurnos: any[] = Array.isArray(data.turnos) ? data.turnos : [];
    const unknownCodes = new Set<string>();

    // Cargar perfiles únicos de coordinadores (con foto y teléfono) referenciados en los turnos y en jefeCoordId
    const rawJefeCoordId = String(data.jefeCoordId || '').trim();
    const uniqueCoordIds = Array.from(
      new Set(
        [...rawTurnos.map((t) => String(t.coordinadorId || '').trim()), rawJefeCoordId].filter((id) =>
          /^[a-zA-Z0-9_-]{1,128}$/.test(id)
        )
      )
    );
    const coordProfileMap = new Map<string, CoordinatorInfo>();
    if (uniqueCoordIds.length > 0) {
      await Promise.all(
        uniqueCoordIds.map(async (coordId) => {
          try {
            const cSnap = await getDoc(doc(db, 'publications', versionId, 'coordinators', coordId));
            if (cSnap.exists()) {
              const cd = cSnap.data();
              coordProfileMap.set(coordId, {
                id: coordId,
                nombre: String(cd.nombre || ''),
                telefono: cd.telefono ? String(cd.telefono).trim() : undefined,
                fotoUrl: cd.fotoUrl ? String(cd.fotoUrl).trim() : undefined
              });
            }
          } catch {
            // Respaldo con nombre/teléfono incluidos en el turno si falla la lectura de foto
          }
        })
      );
    }

    const resolvedTurnos: ShiftRecord[] = rawTurnos
      .map((t, idx) => {
        const codeKey = String(t.codigoTurno || '').trim().toUpperCase();
        const savedEquiv: ShiftEquivalence | undefined =
          t.horario && String(t.horario).trim()
            ? {
                codigo: codeKey || 'HORARIO',
                horario: String(t.horario).trim(),
                descripcion: String(t.descripcion || 'Horario Programado').trim(),
                categoria: (t.categoria as ShiftEquivalence['categoria']) || 'operativo'
              }
            : undefined;
        const eq = findEquivalenceForCode(codeKey, equivMap) || savedEquiv;
        if (!eq && codeKey.length > 0) {
          unknownCodes.add(codeKey);
        }

        const coordId = String(t.coordinadorId || '').trim();
        const coordDoc = coordId ? coordProfileMap.get(coordId) : undefined;
        const coordName = coordDoc?.nombre || (t.coordinadorNombre ? String(t.coordinadorNombre).trim() : '');
        const coordPhone = coordDoc?.telefono || (t.coordinadorTelefono ? String(t.coordinadorTelefono).trim() : undefined);
        const coordPhoto = coordDoc?.fotoUrl;

        return {
          id: String(t.id || `cloud-${cleaned}-${idx}`),
          nombreColaborador: String(t.nombreColaborador || data.nombreCompleto || ''),
          cedula: cleaned,
          cargo: String(t.cargo || data.cargoDefault || 'Operativo'),
          funciones: t.funciones ? String(t.funciones) : undefined,
          notaCapacitacion: t.notaCapacitacion ? String(t.notaCapacitacion).trim() : undefined,
          coordinador: coordName
            ? {
                id: coordId || buildCoordinatorId(coordName),
                nombre: coordName,
                telefono: coordPhone,
                fotoUrl: coordPhoto
              }
            : undefined,
          fecha: String(t.fecha || ''),
          linea: String(t.linea || 'Planta Principal'),
          codigoTurno: codeKey,
          equivalencia: eq,
          esCodigoDesconocido: !eq && codeKey.length > 0
        };
      })
      .sort((a, b) => new Date(a.fecha).getTime() - new Date(b.fecha).getTime());

    const lineasAsignadas = Array.from(new Set(resolvedTurnos.map((s) => s.linea).filter(Boolean)));
    const now = new Date();
    now.setHours(0, 0, 0, 0);
    const upcoming = resolvedTurnos.filter((s) => {
      const d = new Date(s.fecha + 'T00:00:00');
      return !isNaN(d.getTime()) && d >= now;
    });
    const proximoTurno = upcoming.length > 0 ? upcoming[0] : resolvedTurnos[0];

    const alertasAsociadas: SystemAlert[] = [];
    if (unknownCodes.size > 0) {
      alertasAsociadas.push({
        id: `unk-cloud-${cleaned}-${Date.now()}`,
        tipo: 'codigo_no_encontrado',
        nivel: 'medio',
        titulo: 'Códigos pendientes en tabla de equivalencias',
        mensaje: `Algunos turnos tienen códigos sin horario definido: ${Array.from(unknownCodes).join(', ')}.`,
        fechaRegistro: new Date().toISOString()
      });
    }

    const cloudFuncionesDefault = data.funcionesDefault ? String(data.funcionesDefault).trim() : undefined;
    const jefeCoordDoc = rawJefeCoordId ? coordProfileMap.get(rawJefeCoordId) : undefined;
    const cloudJefeNombre = jefeCoordDoc?.nombre || (data.jefeNombre ? String(data.jefeNombre).trim() : '');
    const cloudJefeTelefono = jefeCoordDoc?.telefono || (data.jefeTelefono ? String(data.jefeTelefono).trim() : undefined);
    const cloudJefeFoto = jefeCoordDoc?.fotoUrl;
    const cloudColab: Collaborator = {
      cedula: cleaned,
      nombreCompleto: String(data.nombreCompleto || ''),
      cargoDefault: String(data.cargoDefault || ''),
      funcionesDefault: cloudFuncionesDefault,
      jefeDefault: cloudJefeNombre
        ? {
            nombre: cloudJefeNombre,
            telefono: cloudJefeTelefono,
            fotoUrl: cloudJefeFoto
          }
        : undefined
    };

    const personalLinea: LineTeammateRecord[] = Array.isArray(data.personalLinea)
      ? data.personalLinea
          .filter((item: any) => item && typeof item === 'object' && Boolean(item.esMismoTurno))
          .map((item: any, idx: number) => ({
            id: String(item.id || `line-cloud-${idx}`),
            nombreColaborador: String(item.nombreColaborador || ''),
            cargo: String(item.cargo || 'Operativo'),
            funciones: item.funciones ? String(item.funciones) : undefined,
            fecha: String(item.fecha || ''),
            linea: String(item.linea || ''),
            codigoTurno: String(item.codigoTurno || ''),
            horario: item.horario ? String(item.horario) : undefined,
            descripcionTurno: item.descripcionTurno ? String(item.descripcionTurno) : undefined,
            coordinadorNombre: item.coordinadorNombre ? String(item.coordinadorNombre) : undefined,
            coordinadorTelefono: item.coordinadorTelefono ? String(item.coordinadorTelefono) : undefined,
            esMismoTurno: Boolean(item.esMismoTurno),
            esColaboradorActual: Boolean(item.esColaboradorActual)
          }))
      : [];

    const esOperarioProductividad =
      Boolean(data.esOperarioProductividad) ||
      isCollaboratorProductivityOperator(cloudColab, resolvedTurnos);

    return {
      result: {
        colaborador: cloudColab,
        turnos: resolvedTurnos,
        lineasAsignadas,
        totalTurnos: resolvedTurnos.length,
        proximoTurno,
        alertasAsociadas,
        esOperarioProductividad,
        personalLinea
      }
    };
  } catch (err) {
    handleFirestoreError(err, OperationType.GET, path);
  }
}
