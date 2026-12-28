import React, { createContext, useContext, useState, useEffect } from 'react';
import {
  Collaborator,
  ShiftEquivalence,
  ShiftRecord,
  SystemAlert,
  QueryResult,
  TrainingNote,
  CoordinatorAssignment
} from '../types/shifts';
import {
  INITIAL_COLLABORATORS,
  INITIAL_EQUIVALENCES,
  INITIAL_SHIFTS,
  INITIAL_ALERTS
} from '../data/initialData';
import {
  cleanCedula,
  cedulasEqual,
  areNamesMatching,
  canonicalNumericCedulaKey,
  queryShiftsByCedula,
  detectAmbiguitiesInMaster,
  findEquivalenceForCode,
  applyTrainingNotesToShifts,
  applyCoordinatorsToShifts,
  applyCoordinatorAssignmentsToCollaborators,
  buildCoordinatorId,
  normalizeName,
  isGenericShiftCargo
} from '../services/matcherService';
import {
  parseMasterCollaboratorsFile,
  parseScheduleAndEquivalencesFile,
  parseUniversalExcelFile,
  parsePastedSpreadsheetText,
  parseEquivalencesFile
} from '../services/excelService';
import { User } from 'firebase/auth';
import { DriveFileItem, downloadDriveFileBuffer, downloadSpreadsheetByUrlOrId } from '../services/googleDriveService';
import { googleSignIn, logoutGoogle, initAuth } from '../services/googleAuth';
import {
  auth,
  testConnection,
  publishScheduleToCloud,
  fetchActivePublicationMeta,
  fetchCollaboratorFromCloud,
  checkCurrentUserCloudAdminAccess,
  formatCloudPermissionError,
  CloudPublicationMeta
} from '../services/firebaseService';
import { safeLocalGet, safeLocalSet, safeLocalRemove } from '../utils/safeStorage';

interface ShiftContextType {
  collaborators: Collaborator[];
  shifts: ShiftRecord[];
  equivalences: ShiftEquivalence[];
  trainingNotes: TrainingNote[];
  coordinatorAssignments: CoordinatorAssignment[];
  alerts: SystemAlert[];
  lastSyncTime: string;
  activeQueryResult: QueryResult | null;
  activeError: string | null;
  isAmbiguousError: boolean;
  isLoading: boolean;
  isCloudLoading: boolean;
  isPublishing: boolean;
  hasUnpublishedChanges: boolean;
  cloudPublishError: string | null;
  cloudMeta: CloudPublicationMeta | null;
  activePubId: string;
  googleUser: User | null;
  googleToken: string | null;
  cloudAdminStatus: { isAdmin: boolean; isSuperAdmin: boolean; email: string } | null;

  // Acciones
  searchByCedula: (cedula: string) => Promise<{ success: boolean; error?: string }>;
  clearSearch: () => void;
  publishToCloud: (titulo?: string) => Promise<CloudPublicationMeta>;
  importMasterFile: (file: File) => Promise<{ count: number; warnings: string[]; publishedToCloud: boolean }>;
  importScheduleFile: (file: File) => Promise<{
    shiftCount: number;
    equivCount: number;
    notesDetectedCount?: number;
    notesMatchedCount?: number;
    coordsDetectedCount?: number;
    coordinatorsMatchedCount?: number;
    warnings: string[];
    publishedToCloud: boolean;
  }>;
  importEquivalencesFile: (file: File) => Promise<{ count: number; warnings: string[]; publishedToCloud: boolean }>;
  importUniversalFile: (file: File) => Promise<{
    summary: string;
    colsCount: number;
    shiftsCount: number;
    equivsCount: number;
    notesDetectedCount?: number;
    notesMatchedCount?: number;
    coordsDetectedCount?: number;
    coordinatorsMatchedCount?: number;
    warnings?: string[];
    publishedToCloud: boolean;
  }>;
  importPastedSpreadsheet: (text: string) => Promise<{
    summary: string;
    count: number;
    notesDetectedCount?: number;
    notesMatchedCount?: number;
    coordsDetectedCount?: number;
    coordinatorsMatchedCount?: number;
    warnings?: string[];
    publishedToCloud: boolean;
  }>;
  importFromDrive: (
    item: DriveFileItem,
    type: 'maestro' | 'programacion' | 'universal'
  ) => Promise<{
    count: number;
    notesDetectedCount?: number;
    notesMatchedCount?: number;
    coordsDetectedCount?: number;
    coordinatorsMatchedCount?: number;
    warnings: string[];
    publishedToCloud: boolean;
  }>;
  importFromDriveUrl: (
    urlOrId: string,
    type: 'maestro' | 'programacion' | 'universal'
  ) => Promise<{
    count: number;
    name: string;
    notesDetectedCount?: number;
    notesMatchedCount?: number;
    coordsDetectedCount?: number;
    coordinatorsMatchedCount?: number;
    warnings: string[];
    publishedToCloud: boolean;
  }>;
  loginWithGoogle: () => Promise<{ user: User; accessToken: string } | null>;
  logoutFromGoogle: () => Promise<void>;
  updateEquivalence: (equiv: ShiftEquivalence) => void;
  deleteEquivalence: (codigo: string) => void;
  clearEquivalences: () => Promise<void>;
  updateCoordinatorProfile: (coordId: string, patch: { telefono?: string; fotoUrl?: string }) => void;
  dismissAlert: (id: string) => void;
  clearAllAlerts: () => void;
  resetToInitialDemoData: () => void;
  simulateGmailSync: () => Promise<string>;
}

const ShiftContext = createContext<ShiftContextType | undefined>(undefined);

const STORAGE_KEYS = {
  COLLABORATORS: 'turnos_app_colabs_v1',
  SHIFTS: 'turnos_app_shifts_v1',
  EQUIVALENCES: 'turnos_app_equivs_v1',
  ALERTS: 'turnos_app_alerts_v1',
  LAST_SYNC: 'turnos_app_last_sync_v1',
  UNPUBLISHED: 'turnos_app_unpublished_v1',
  TRAINING_NOTES: 'turnos_app_training_notes_v1',
  COORDINATORS: 'turnos_app_coordinators_v1'
};

const INITIAL_DEMO_CEDULAS = new Set(INITIAL_COLLABORATORS.map(c => cleanCedula(c.cedula)));

function mergeWithNonDemoCollaborators(
  currentCols: Collaborator[],
  incomingCols: Collaborator[]
): Collaborator[] {
  if (!incomingCols || incomingCols.length === 0) return currentCols;
  const onlyDemo =
    currentCols.length > 0 &&
    currentCols.every(c => INITIAL_DEMO_CEDULAS.has(cleanCedula(c.cedula)));
  if (onlyDemo) {
    return incomingCols;
  }
  const byKey = new Map<string, Collaborator>();
  const result: Collaborator[] = [];
  for (const c of currentCols) {
    const key = canonicalNumericCedulaKey(c.cedula);
    const copy = { ...c };
    if (key) byKey.set(key, copy);
    result.push(copy);
  }
  for (const inc of incomingCols) {
    const key = canonicalNumericCedulaKey(inc.cedula);
    if (!key) continue;
    const prev = byKey.get(key);
    if (!prev) {
      const copy = { ...inc };
      byKey.set(key, copy);
      result.push(copy);
    } else {
      if (prev.nombreCompleto.startsWith('Colaborador ') && inc.nombreCompleto && !inc.nombreCompleto.startsWith('Colaborador ')) {
        prev.nombreCompleto = inc.nombreCompleto;
      }
      if (inc.cargoDefault && !isGenericShiftCargo(inc.cargoDefault) && isGenericShiftCargo(prev.cargoDefault)) {
        prev.cargoDefault = inc.cargoDefault;
      }
      if (!prev.funcionesDefault && inc.funcionesDefault) {
        prev.funcionesDefault = inc.funcionesDefault;
      }
      if (!prev.jefeDefault?.nombre && inc.jefeDefault?.nombre) {
        prev.jefeDefault = { ...inc.jefeDefault };
      } else if (prev.jefeDefault && inc.jefeDefault) {
        const sameBoss =
          !prev.jefeDefault.nombre ||
          !inc.jefeDefault.nombre ||
          areNamesMatching(prev.jefeDefault.nombre, inc.jefeDefault.nombre).match;
        if (sameBoss) {
          prev.jefeDefault = {
            ...prev.jefeDefault,
            telefono: prev.jefeDefault.telefono || inc.jefeDefault.telefono,
            fotoUrl: prev.jefeDefault.fotoUrl || inc.jefeDefault.fotoUrl
          };
        }
      }
    }
  }
  return result;
}

function applyCollaboratorDefaultsToShifts(
  sourceShifts: ShiftRecord[],
  cols: Collaborator[],
  replaceBossFromMaster: boolean = false
): ShiftRecord[] {
  if (!sourceShifts || sourceShifts.length === 0 || !cols || cols.length === 0) {
    return sourceShifts;
  }
  const colabByKey = new Map<string, Collaborator>();
  for (const c of cols) {
    const key = canonicalNumericCedulaKey(c.cedula);
    if (key) colabByKey.set(key, c);
  }

  return sourceShifts.map((s) => {
    let matchedCol: Collaborator | undefined;
    if (s.cedula) {
      matchedCol = colabByKey.get(canonicalNumericCedulaKey(s.cedula)) || cols.find((c) => cedulasEqual(c.cedula, s.cedula!));
    }
    if (!matchedCol && s.nombreColaborador) {
      let bestScore = 0;
      for (const c of cols) {
        const res = areNamesMatching(s.nombreColaborador, c.nombreCompleto);
        if (res.match && res.confidence > bestScore) {
          bestScore = res.confidence;
          matchedCol = c;
        }
      }
    }
    if (!matchedCol) return s;

    let nextCargo = s.cargo;
    if (matchedCol.cargoDefault && !isGenericShiftCargo(matchedCol.cargoDefault) && isGenericShiftCargo(nextCargo)) {
      nextCargo = matchedCol.cargoDefault;
    }

    let nextFunciones = s.funciones;
    if (!nextFunciones && matchedCol.funcionesDefault) {
      nextFunciones = matchedCol.funcionesDefault;
    }

    let nextCoord = s.coordinador;
    if (replaceBossFromMaster) {
      if (matchedCol.jefeDefault?.nombre) {
        const sameBoss =
          nextCoord?.nombre &&
          areNamesMatching(nextCoord.nombre, matchedCol.jefeDefault.nombre).match;
        nextCoord = {
          id: buildCoordinatorId(matchedCol.jefeDefault.nombre),
          nombre: matchedCol.jefeDefault.nombre,
          telefono: matchedCol.jefeDefault.telefono || (sameBoss ? nextCoord?.telefono : undefined),
          fotoUrl: matchedCol.jefeDefault.fotoUrl || (sameBoss ? nextCoord?.fotoUrl : undefined)
        };
      } else {
        nextCoord = undefined;
      }
    } else if (!nextCoord?.nombre && matchedCol.jefeDefault?.nombre) {
      nextCoord = {
        id: buildCoordinatorId(matchedCol.jefeDefault.nombre),
        nombre: matchedCol.jefeDefault.nombre,
        telefono: matchedCol.jefeDefault.telefono,
        fotoUrl: matchedCol.jefeDefault.fotoUrl
      };
    } else if (nextCoord?.nombre && (!nextCoord.telefono || !nextCoord.fotoUrl) && matchedCol.jefeDefault) {
      const sameBoss =
        !matchedCol.jefeDefault.nombre ||
        areNamesMatching(nextCoord.nombre, matchedCol.jefeDefault.nombre).match;
      if (sameBoss) {
        nextCoord = {
          ...nextCoord,
          telefono: nextCoord.telefono || matchedCol.jefeDefault.telefono,
          fotoUrl: nextCoord.fotoUrl || matchedCol.jefeDefault.fotoUrl
        };
      }
    }

    if (nextCargo === s.cargo && nextFunciones === s.funciones && nextCoord === s.coordinador) return s;
    return {
      ...s,
      cargo: nextCargo,
      funciones: nextFunciones,
      coordinador: nextCoord
    };
  });
}

export const ShiftProvider: React.FC<{ children: React.ReactNode }> = ({ children }) => {
  const [collaborators, setCollaborators] = useState<Collaborator[]>(() => {
    try {
      const stored = safeLocalGet(STORAGE_KEYS.COLLABORATORS);
      if (stored) {
        const parsed = JSON.parse(stored);
        if (Array.isArray(parsed) && parsed.length > 0) return parsed;
      }
      return INITIAL_COLLABORATORS;
    } catch {
      return INITIAL_COLLABORATORS;
    }
  });

  const [shifts, setShifts] = useState<ShiftRecord[]>(() => {
    try {
      const stored = safeLocalGet(STORAGE_KEYS.SHIFTS);
      if (stored) {
        const parsed = JSON.parse(stored);
        if (Array.isArray(parsed) && parsed.length > 0) return parsed;
      }
      return INITIAL_SHIFTS;
    } catch {
      return INITIAL_SHIFTS;
    }
  });

  const [equivalences, setEquivalences] = useState<ShiftEquivalence[]>(() => {
    try {
      const stored = safeLocalGet(STORAGE_KEYS.EQUIVALENCES);
      if (stored) {
        const parsed = JSON.parse(stored);
        if (Array.isArray(parsed)) return parsed;
      }
      return INITIAL_EQUIVALENCES;
    } catch {
      return INITIAL_EQUIVALENCES;
    }
  });

  const [alerts, setAlerts] = useState<SystemAlert[]>(() => {
    try {
      const stored = safeLocalGet(STORAGE_KEYS.ALERTS);
      return stored ? JSON.parse(stored) : INITIAL_ALERTS;
    } catch {
      return INITIAL_ALERTS;
    }
  });

  const [trainingNotes, setTrainingNotes] = useState<TrainingNote[]>(() => {
    try {
      const stored = safeLocalGet(STORAGE_KEYS.TRAINING_NOTES);
      return stored ? JSON.parse(stored) : [];
    } catch {
      return [];
    }
  });

  const [coordinatorAssignments, setCoordinatorAssignments] = useState<CoordinatorAssignment[]>(() => {
    try {
      const stored = safeLocalGet(STORAGE_KEYS.COORDINATORS);
      return stored ? JSON.parse(stored) : [];
    } catch {
      return [];
    }
  });

  const [lastSyncTime, setLastSyncTime] = useState<string>(() => {
    return safeLocalGet(STORAGE_KEYS.LAST_SYNC) || 'Programación oficial lista para consulta';
  });

  const [hasUnpublishedChanges, setHasUnpublishedChanges] = useState<boolean>(() => {
    return safeLocalGet(STORAGE_KEYS.UNPUBLISHED) === 'true';
  });

  const [activePubId] = useState<string>(() => {
    if (typeof window !== 'undefined') {
      const params = new URLSearchParams(window.location.search);
      const p = params.get('p');
      if (p && /^[a-zA-Z0-9_-]{1,128}$/.test(p)) return p;
    }
    return 'actual';
  });

  const [cloudMeta, setCloudMeta] = useState<CloudPublicationMeta | null>(null);
  const [cloudPublishError, setCloudPublishError] = useState<string | null>(null);
  const [isCloudLoading, setIsCloudLoading] = useState<boolean>(true);
  const [isPublishing, setIsPublishing] = useState<boolean>(false);

  const [activeQueryResult, setActiveQueryResult] = useState<QueryResult | null>(null);
  const [activeError, setActiveError] = useState<string | null>(null);
  const [isAmbiguousError, setIsAmbiguousError] = useState<boolean>(false);
  const [isLoading, setIsLoading] = useState<boolean>(false);
  const [googleUser, setGoogleUser] = useState<User | null>(null);
  const [googleToken, setGoogleToken] = useState<string | null>(null);
  const [cloudAdminStatus, setCloudAdminStatus] = useState<{
    isAdmin: boolean;
    isSuperAdmin: boolean;
    email: string;
  } | null>(null);

  useEffect(() => {
    const unsubscribe = initAuth(
      (user, token) => {
        setGoogleUser(user);
        setGoogleToken(token || null);
        checkCurrentUserCloudAdminAccess()
          .then((status) => setCloudAdminStatus(status))
          .catch(() => setCloudAdminStatus(null));
      },
      () => {
        setGoogleUser(null);
        setGoogleToken(null);
        setCloudAdminStatus(null);
      }
    );
    return () => {
      if (unsubscribe) unsubscribe();
    };
  }, []);

  // Validar conexión Firestore y cargar publicación activa para Link/QR
  useEffect(() => {
    let cancelled = false;
    async function bootstrapCloud() {
      setIsCloudLoading(true);
      testConnection().catch(() => false);
      const meta = await fetchActivePublicationMeta(activePubId);
      if (cancelled) return;

      if (meta) {
        setCloudMeta(meta);
        const localUnpublished = safeLocalGet(STORAGE_KEYS.UNPUBLISHED) === 'true';
        if (!localUnpublished) {
          if (meta.equivalences.length > 0) {
            setEquivalences(meta.equivalences);
          }
          if (meta.lastSyncTime) {
            setLastSyncTime(meta.lastSyncTime);
          }
        }
      }
      setIsCloudLoading(false);

      // Si el enlace compartido trae ?cedula=..., consultar automáticamente
      if (typeof window !== 'undefined') {
        const params = new URLSearchParams(window.location.search);
        const urlCedula = params.get('cedula');
        if (urlCedula && cleanCedula(urlCedula).length >= 4) {
          if (meta && safeLocalGet(STORAGE_KEYS.UNPUBLISHED) !== 'true') {
            try {
              const res = await fetchCollaboratorFromCloud(
                meta.activeVersionId,
                urlCedula,
                meta.equivalences
              );
              if (!cancelled && res.result) {
                setActiveQueryResult(res.result);
              } else if (!cancelled && res.error) {
                setActiveError(res.error);
                setIsAmbiguousError(!!res.isAmbiguous);
              }
            } catch {
              if (!cancelled) {
                setActiveError('No se pudo consultar la programación en la nube en este momento. Intenta nuevamente.');
              }
            }
          }
        }
      }
    }
    bootstrapCloud();
    return () => {
      cancelled = true;
    };
  }, [activePubId]);

  const markUnpublished = (value: boolean) => {
    setHasUnpublishedChanges(value);
    if (value) {
      safeLocalSet(STORAGE_KEYS.UNPUBLISHED, 'true');
    } else {
      safeLocalRemove(STORAGE_KEYS.UNPUBLISHED);
    }
  };

  const tryAutoPublish = async (params: {
    collaborators: Collaborator[];
    shifts: ShiftRecord[];
    equivalences: ShiftEquivalence[];
    lastSyncTime: string;
  }): Promise<boolean> => {
    if (!auth.currentUser) {
      markUnpublished(true);
      setCloudPublishError('Inicia sesión con Google en la consola y haz clic en "Publicar Ahora" para actualizar el Link y Código QR.');
      return false;
    }
    try {
      setIsPublishing(true);
      setCloudPublishError(null);
      const meta = await publishScheduleToCloud(params);
      setCloudMeta(meta);
      markUnpublished(false);
      return true;
    } catch (err: any) {
      console.warn('No se pudo auto-publicar en Firestore (el usuario puede publicar manualmente):', err);
      setCloudPublishError(formatCloudPermissionError(err));
      markUnpublished(true);
      return false;
    } finally {
      setIsPublishing(false);
    }
  };

  const publishToCloud = async (titulo?: string): Promise<CloudPublicationMeta> => {
    setIsPublishing(true);
    setCloudPublishError(null);
    try {
      const meta = await publishScheduleToCloud({
        collaborators,
        shifts,
        equivalences,
        lastSyncTime,
        titulo
      });
      setCloudMeta(meta);
      markUnpublished(false);
      return meta;
    } catch (err: any) {
      setCloudPublishError(formatCloudPermissionError(err));
      throw err;
    } finally {
      setIsPublishing(false);
    }
  };

  const loginWithGoogle = async () => {
    setIsLoading(true);
    try {
      const res = await googleSignIn();
      if (res) {
        setGoogleUser(res.user);
        setGoogleToken(res.accessToken || null);
        const status = await checkCurrentUserCloudAdminAccess();
        setCloudAdminStatus(status);
      }
      return res;
    } finally {
      setIsLoading(false);
    }
  };

  const logoutFromGoogle = async () => {
    await logoutGoogle();
    setGoogleUser(null);
    setGoogleToken(null);
    setCloudAdminStatus(null);
  };

  const refreshActiveQueryIfNeeded = (
    nextCols: Collaborator[],
    nextShifts: ShiftRecord[],
    nextEquivs: ShiftEquivalence[],
    nextAlerts: SystemAlert[] = alerts
  ) => {
    if (!activeQueryResult || nextShifts.length === 0) return;
    const equivMap = new Map<string, ShiftEquivalence>();
    nextEquivs.forEach((e) => equivMap.set(e.codigo.trim().toUpperCase(), e));
    const refreshed = queryShiftsByCedula(
      activeQueryResult.colaborador.cedula,
      nextCols,
      nextShifts,
      equivMap,
      nextAlerts
    );
    if (refreshed.result) {
      setActiveQueryResult(refreshed.result);
    }
  };

  // Reemplaza la tabla de equivalencias con las leídas del Excel (eliminando códigos residuales) y re-asigna horarios a los turnos
  const applyEquivalencesAndRelink = (
    incomingEquivs: ShiftEquivalence[],
    shiftsToLink?: ShiftRecord[]
  ): { mergedEquivs: ShiftEquivalence[]; relinkedShifts: ShiftRecord[] } => {
    let nextEquivs = [...equivalences];

    if (incomingEquivs.length > 0) {
      const uniqueMap = new Map<string, ShiftEquivalence>();
      incomingEquivs.forEach(pEq => {
        const key = pEq.codigo.trim().toUpperCase();
        if (!key) return;
        uniqueMap.set(key, { ...pEq, codigo: key });
      });

      nextEquivs = Array.from(uniqueMap.values());
      setEquivalences(nextEquivs);
    }

    const equivMap = new Map<string, ShiftEquivalence>();
    nextEquivs.forEach(e => equivMap.set(e.codigo.trim().toUpperCase(), e));

    const sourceShifts = shiftsToLink !== undefined ? shiftsToLink : shifts;
    const relinkedShifts: ShiftRecord[] = sourceShifts.map(s => {
      const codeKey = (s.codigoTurno || '').trim().toUpperCase();
      const equiv = findEquivalenceForCode(codeKey, equivMap);
      return {
        ...s,
        equivalencia: equiv,
        esCodigoDesconocido: !equiv && codeKey.length > 0
      };
    });

    if (sourceShifts.length > 0) {
      setShifts(relinkedShifts);
    }

    return { mergedEquivs: nextEquivs, relinkedShifts };
  };

  const enrichAndCommitShifts = (params: {
    baseShifts: ShiftRecord[];
    cols: Collaborator[];
    equivs: ShiftEquivalence[];
    incomingNotes: TrainingNote[];
    incomingCoords: CoordinatorAssignment[];
    hasOwnShifts: boolean;
    replaceBossFromMaster?: boolean;
  }): {
    finalShifts: ShiftRecord[];
    finalCols: Collaborator[];
    notesDetectedCount: number;
    notesMatchedCount: number;
    coordsDetectedCount: number;
    coordinatorsMatchedCount: number;
  } => {
    const activeNotes =
      params.incomingNotes.length > 0
        ? params.incomingNotes
        : params.hasOwnShifts
        ? []
        : trainingNotes;
    if (params.incomingNotes.length > 0) {
      setTrainingNotes(params.incomingNotes);
    } else if (params.hasOwnShifts && trainingNotes.length > 0) {
      setTrainingNotes([]);
    }

    const activeCoords =
      params.incomingCoords.length > 0
        ? params.incomingCoords
        : params.hasOwnShifts
        ? []
        : coordinatorAssignments;
    if (params.incomingCoords.length > 0) {
      setCoordinatorAssignments(params.incomingCoords);
    } else if (params.hasOwnShifts && coordinatorAssignments.length > 0) {
      setCoordinatorAssignments([]);
    }

    let finalCols = params.cols;
    if (activeCoords.length > 0 && finalCols.length > 0) {
      finalCols = applyCoordinatorAssignmentsToCollaborators(finalCols, activeCoords);
      setCollaborators(finalCols);
    }

    let finalShifts = params.baseShifts;
    let notesMatchedCount = 0;
    if (activeNotes.length > 0 && finalShifts.length > 0) {
      const applied = applyTrainingNotesToShifts(finalShifts, activeNotes, finalCols, params.equivs);
      finalShifts = applied.shifts;
      notesMatchedCount = applied.matchedCount;
    }

    if (finalShifts.length > 0) {
      finalShifts = applyCollaboratorDefaultsToShifts(finalShifts, finalCols, Boolean(params.replaceBossFromMaster));
    }

    if (activeCoords.length > 0 && finalShifts.length > 0) {
      const appliedCoords = applyCoordinatorsToShifts(finalShifts, activeCoords, params.equivs);
      finalShifts = appliedCoords.shifts;
    }

    if (finalShifts.length > 0) {
      setShifts(finalShifts);
    }

    const coordinatorsMatchedCount = finalShifts.filter((s) => Boolean(s.coordinador?.nombre)).length;

    return {
      finalShifts,
      finalCols,
      notesDetectedCount: activeNotes.length,
      notesMatchedCount,
      coordsDetectedCount: activeCoords.length,
      coordinatorsMatchedCount
    };
  };

  const importFromDrive = async (
    item: DriveFileItem,
    type: 'maestro' | 'programacion' | 'universal'
  ): Promise<{
    count: number;
    notesDetectedCount?: number;
    notesMatchedCount?: number;
    coordsDetectedCount?: number;
    coordinatorsMatchedCount?: number;
    warnings: string[];
    publishedToCloud: boolean;
  }> => {
    setIsLoading(true);
    try {
      const buffer = await downloadDriveFileBuffer(item.id, item.mimeType);

      if (type === 'universal') {
        const res = await parseUniversalExcelFile(buffer);
        const nextCols =
          res.collaborators.length > 0
            ? res.hasMasterDatabase
              ? res.collaborators
              : mergeWithNonDemoCollaborators(collaborators, res.collaborators)
            : collaborators;
        if (res.collaborators.length > 0) {
          setCollaborators(nextCols);
          const ambiguityAlerts = detectAmbiguitiesInMaster(nextCols);
          if (ambiguityAlerts.length > 0) setAlerts(prev => [...ambiguityAlerts, ...prev]);
        }
        const eqsToApply = res.extractedEquivalences;
        const { mergedEquivs, relinkedShifts } = applyEquivalencesAndRelink(
          eqsToApply,
          res.shifts.length > 0 ? res.shifts : undefined
        );
        const {
          finalShifts,
          finalCols,
          notesDetectedCount,
          notesMatchedCount,
          coordsDetectedCount,
          coordinatorsMatchedCount
        } = enrichAndCommitShifts({
          baseShifts: relinkedShifts,
          cols: nextCols,
          equivs: mergedEquivs,
          incomingNotes: res.trainingNotes,
          incomingCoords: res.coordinatorAssignments,
          hasOwnShifts: res.shifts.length > 0,
          replaceBossFromMaster: res.hasMasterDatabase && res.shifts.length === 0
        });
        refreshActiveQueryIfNeeded(finalCols, finalShifts, mergedEquivs);

        const syncMsg = `Google Drive: "${item.name}" (${new Date().toLocaleTimeString('es-ES', { hour: '2-digit', minute: '2-digit' })})`;
        setLastSyncTime(syncMsg);
        safeLocalSet(STORAGE_KEYS.LAST_SYNC, syncMsg);

        const publishedToCloud = await tryAutoPublish({
          collaborators: finalCols,
          shifts: finalShifts,
          equivalences: mergedEquivs,
          lastSyncTime: syncMsg
        });

        return {
          count: finalShifts.length || res.collaborators.length || eqsToApply.length,
          notesDetectedCount,
          notesMatchedCount,
          coordsDetectedCount,
          coordinatorsMatchedCount,
          warnings: res.warnings || [],
          publishedToCloud
        };
      } else if (type === 'maestro') {
        const { collaborators: parsedCols, warnings } = await parseMasterCollaboratorsFile(buffer);
        const enrichedCols =
          coordinatorAssignments.length > 0
            ? applyCoordinatorAssignmentsToCollaborators(parsedCols, coordinatorAssignments)
            : parsedCols;
        const ambiguityAlerts = detectAmbiguitiesInMaster(enrichedCols);
        setCollaborators(enrichedCols);
        if (ambiguityAlerts.length > 0) {
          setAlerts(prev => [...ambiguityAlerts, ...prev]);
        }
        let nextShifts = shifts;
        if (nextShifts.length > 0) {
          if (trainingNotes.length > 0) {
            nextShifts = applyTrainingNotesToShifts(nextShifts, trainingNotes, enrichedCols, equivalences).shifts;
          }
          nextShifts = applyCollaboratorDefaultsToShifts(nextShifts, enrichedCols, true);
          if (coordinatorAssignments.length > 0) {
            nextShifts = applyCoordinatorsToShifts(nextShifts, coordinatorAssignments, equivalences).shifts;
          }
          setShifts(nextShifts);
        }
        refreshActiveQueryIfNeeded(enrichedCols, nextShifts, equivalences);
        const syncMsg = `Google Drive: "${item.name}" (${new Date().toLocaleTimeString('es-ES', { hour: '2-digit', minute: '2-digit' })})`;
        setLastSyncTime(syncMsg);
        safeLocalSet(STORAGE_KEYS.LAST_SYNC, syncMsg);

        const publishedToCloud = await tryAutoPublish({
          collaborators: enrichedCols,
          shifts: nextShifts,
          equivalences,
          lastSyncTime: syncMsg
        });

        return { count: enrichedCols.length, warnings, publishedToCloud };
      } else {
        const {
          shifts: parsedShifts,
          equivalences: parsedEquivs,
          extractedEquivalences,
          trainingNotes: parsedNotes,
          coordinatorAssignments: parsedCoords,
          unknownCodes,
          warnings,
          inferredCollaborators
        } = await parseScheduleAndEquivalencesFile(buffer);

        let nextCols = collaborators;
        if (inferredCollaborators && inferredCollaborators.length > 0) {
          nextCols = mergeWithNonDemoCollaborators(collaborators, inferredCollaborators);
          setCollaborators(nextCols);
        }

        const eqsToApply = extractedEquivalences;
        const { mergedEquivs, relinkedShifts } = applyEquivalencesAndRelink(
          eqsToApply,
          parsedShifts.length > 0 ? parsedShifts : undefined
        );
        const {
          finalShifts,
          finalCols,
          notesDetectedCount,
          notesMatchedCount,
          coordsDetectedCount,
          coordinatorsMatchedCount
        } = enrichAndCommitShifts({
          baseShifts: relinkedShifts,
          cols: nextCols,
          equivs: mergedEquivs,
          incomingNotes: parsedNotes,
          incomingCoords: parsedCoords,
          hasOwnShifts: parsedShifts.length > 0
        });
        refreshActiveQueryIfNeeded(finalCols, finalShifts, mergedEquivs);

        const driveEquivMap = new Map<string, ShiftEquivalence>();
        mergedEquivs.forEach(e => driveEquivMap.set(e.codigo.trim().toUpperCase(), e));
        const remainingUnknownDrive = Array.from(
          new Set(
            finalShifts
              .filter(s => s.codigoTurno && !findEquivalenceForCode(s.codigoTurno, driveEquivMap))
              .map(s => s.codigoTurno.toUpperCase())
          )
        );
        if (remainingUnknownDrive.length > 0) {
          const newAlert: SystemAlert = {
            id: `unk-codes-drive-${Date.now()}`,
            tipo: 'codigo_no_encontrado',
            nivel: 'medio',
            titulo: `Códigos no registrados en tabla de equivalencias`,
            mensaje: `Se detectaron ${remainingUnknownDrive.length} códigos en la programación de Drive sin definición: ${remainingUnknownDrive.join(', ')}.`,
            detalle: `Archivo: ${item.name}`,
            fechaRegistro: new Date().toISOString()
          };
          setAlerts(prev => [newAlert, ...prev.filter(a => a.tipo !== 'codigo_no_encontrado')]);
        } else {
          setAlerts(prev => prev.filter(a => a.tipo !== 'codigo_no_encontrado'));
        }

        const syncMsg = `Google Drive: "${item.name}" (${new Date().toLocaleTimeString('es-ES', { hour: '2-digit', minute: '2-digit' })})`;
        setLastSyncTime(syncMsg);
        safeLocalSet(STORAGE_KEYS.LAST_SYNC, syncMsg);

        const publishedToCloud = await tryAutoPublish({
          collaborators: finalCols,
          shifts: finalShifts,
          equivalences: mergedEquivs,
          lastSyncTime: syncMsg
        });

        return {
          count: finalShifts.length,
          notesDetectedCount,
          notesMatchedCount,
          coordsDetectedCount,
          coordinatorsMatchedCount,
          warnings,
          publishedToCloud
        };
      }
    } finally {
      setIsLoading(false);
    }
  };

  const importFromDriveUrl = async (
    urlOrId: string,
    type: 'maestro' | 'programacion' | 'universal'
  ): Promise<{
    count: number;
    name: string;
    notesDetectedCount?: number;
    notesMatchedCount?: number;
    coordsDetectedCount?: number;
    coordinatorsMatchedCount?: number;
    warnings: string[];
    publishedToCloud: boolean;
  }> => {
    setIsLoading(true);
    try {
      const { buffer, name } = await downloadSpreadsheetByUrlOrId(urlOrId);

      if (type === 'universal') {
        const res = await parseUniversalExcelFile(buffer);
        const nextCols =
          res.collaborators.length > 0
            ? res.hasMasterDatabase
              ? res.collaborators
              : mergeWithNonDemoCollaborators(collaborators, res.collaborators)
            : collaborators;
        if (res.collaborators.length > 0) {
          setCollaborators(nextCols);
          const ambiguityAlerts = detectAmbiguitiesInMaster(nextCols);
          if (ambiguityAlerts.length > 0) setAlerts(prev => [...ambiguityAlerts, ...prev]);
        }
        const eqsToApply = res.extractedEquivalences;
        const { mergedEquivs, relinkedShifts } = applyEquivalencesAndRelink(
          eqsToApply,
          res.shifts.length > 0 ? res.shifts : undefined
        );
        const {
          finalShifts,
          finalCols,
          notesDetectedCount,
          notesMatchedCount,
          coordsDetectedCount,
          coordinatorsMatchedCount
        } = enrichAndCommitShifts({
          baseShifts: relinkedShifts,
          cols: nextCols,
          equivs: mergedEquivs,
          incomingNotes: res.trainingNotes,
          incomingCoords: res.coordinatorAssignments,
          hasOwnShifts: res.shifts.length > 0,
          replaceBossFromMaster: res.hasMasterDatabase && res.shifts.length === 0
        });
        refreshActiveQueryIfNeeded(finalCols, finalShifts, mergedEquivs);

        const syncMsg = `Enlace Drive: "${name}" (${new Date().toLocaleTimeString('es-ES', { hour: '2-digit', minute: '2-digit' })})`;
        setLastSyncTime(syncMsg);
        safeLocalSet(STORAGE_KEYS.LAST_SYNC, syncMsg);

        const publishedToCloud = await tryAutoPublish({
          collaborators: finalCols,
          shifts: finalShifts,
          equivalences: mergedEquivs,
          lastSyncTime: syncMsg
        });

        return {
          count: finalShifts.length || res.collaborators.length || eqsToApply.length,
          name,
          notesDetectedCount,
          notesMatchedCount,
          coordsDetectedCount,
          coordinatorsMatchedCount,
          warnings: res.warnings || [],
          publishedToCloud
        };
      } else if (type === 'maestro') {
        const { collaborators: parsedCols, warnings } = await parseMasterCollaboratorsFile(buffer);
        const enrichedCols =
          coordinatorAssignments.length > 0
            ? applyCoordinatorAssignmentsToCollaborators(parsedCols, coordinatorAssignments)
            : parsedCols;
        const ambiguityAlerts = detectAmbiguitiesInMaster(enrichedCols);
        setCollaborators(enrichedCols);
        if (ambiguityAlerts.length > 0) {
          setAlerts(prev => [...ambiguityAlerts, ...prev]);
        }
        let nextShifts = shifts;
        if (nextShifts.length > 0) {
          if (trainingNotes.length > 0) {
            nextShifts = applyTrainingNotesToShifts(nextShifts, trainingNotes, enrichedCols, equivalences).shifts;
          }
          nextShifts = applyCollaboratorDefaultsToShifts(nextShifts, enrichedCols, true);
          if (coordinatorAssignments.length > 0) {
            nextShifts = applyCoordinatorsToShifts(nextShifts, coordinatorAssignments, equivalences).shifts;
          }
          setShifts(nextShifts);
        }
        refreshActiveQueryIfNeeded(enrichedCols, nextShifts, equivalences);
        const syncMsg = `Enlace Drive: "${name}" (${new Date().toLocaleTimeString('es-ES', { hour: '2-digit', minute: '2-digit' })})`;
        setLastSyncTime(syncMsg);
        safeLocalSet(STORAGE_KEYS.LAST_SYNC, syncMsg);

        const publishedToCloud = await tryAutoPublish({
          collaborators: enrichedCols,
          shifts: nextShifts,
          equivalences,
          lastSyncTime: syncMsg
        });

        return { count: enrichedCols.length, name, warnings, publishedToCloud };
      } else {
        const {
          shifts: parsedShifts,
          equivalences: parsedEquivs,
          extractedEquivalences,
          trainingNotes: parsedNotes,
          coordinatorAssignments: parsedCoords,
          unknownCodes,
          warnings,
          inferredCollaborators
        } = await parseScheduleAndEquivalencesFile(buffer);

        let nextCols = collaborators;
        if (inferredCollaborators && inferredCollaborators.length > 0) {
          nextCols = mergeWithNonDemoCollaborators(collaborators, inferredCollaborators);
          setCollaborators(nextCols);
        }

        const eqsToApply = extractedEquivalences;
        const { mergedEquivs, relinkedShifts } = applyEquivalencesAndRelink(
          eqsToApply,
          parsedShifts.length > 0 ? parsedShifts : undefined
        );
        const {
          finalShifts,
          finalCols,
          notesDetectedCount,
          notesMatchedCount,
          coordsDetectedCount,
          coordinatorsMatchedCount
        } = enrichAndCommitShifts({
          baseShifts: relinkedShifts,
          cols: nextCols,
          equivs: mergedEquivs,
          incomingNotes: parsedNotes,
          incomingCoords: parsedCoords,
          hasOwnShifts: parsedShifts.length > 0
        });
        refreshActiveQueryIfNeeded(finalCols, finalShifts, mergedEquivs);

        const urlEquivMap = new Map<string, ShiftEquivalence>();
        mergedEquivs.forEach(e => urlEquivMap.set(e.codigo.trim().toUpperCase(), e));
        const remainingUnknownUrl = Array.from(
          new Set(
            finalShifts
              .filter(s => s.codigoTurno && !findEquivalenceForCode(s.codigoTurno, urlEquivMap))
              .map(s => s.codigoTurno.toUpperCase())
          )
        );
        if (remainingUnknownUrl.length > 0) {
          const newAlert: SystemAlert = {
            id: `unk-codes-drive-url-${Date.now()}`,
            tipo: 'codigo_no_encontrado',
            nivel: 'medio',
            titulo: `Códigos no registrados en tabla de equivalencias`,
            mensaje: `Se detectaron ${remainingUnknownUrl.length} códigos en la programación de Drive sin definición: ${remainingUnknownUrl.join(', ')}.`,
            detalle: `Enlace/Archivo: ${name}`,
            fechaRegistro: new Date().toISOString()
          };
          setAlerts(prev => [newAlert, ...prev.filter(a => a.tipo !== 'codigo_no_encontrado')]);
        } else {
          setAlerts(prev => prev.filter(a => a.tipo !== 'codigo_no_encontrado'));
        }

        const syncMsg = `Enlace Drive: "${name}" (${new Date().toLocaleTimeString('es-ES', { hour: '2-digit', minute: '2-digit' })})`;
        setLastSyncTime(syncMsg);
        safeLocalSet(STORAGE_KEYS.LAST_SYNC, syncMsg);

        const publishedToCloud = await tryAutoPublish({
          collaborators: finalCols,
          shifts: finalShifts,
          equivalences: mergedEquivs,
          lastSyncTime: syncMsg
        });

        return {
          count: finalShifts.length,
          name,
          notesDetectedCount,
          notesMatchedCount,
          coordsDetectedCount,
          coordinatorsMatchedCount,
          warnings,
          publishedToCloud
        };
      }
    } finally {
      setIsLoading(false);
    }
  };

  const importUniversalFile = async (
    file: File
  ): Promise<{
    summary: string;
    colsCount: number;
    shiftsCount: number;
    equivsCount: number;
    notesDetectedCount?: number;
    notesMatchedCount?: number;
    coordsDetectedCount?: number;
    coordinatorsMatchedCount?: number;
    warnings?: string[];
    publishedToCloud: boolean;
  }> => {
    setIsLoading(true);
    try {
      const buffer = await file.arrayBuffer();
      const res = await parseUniversalExcelFile(buffer);

      const nextCols =
        res.collaborators.length > 0
          ? res.hasMasterDatabase
            ? res.collaborators
            : mergeWithNonDemoCollaborators(collaborators, res.collaborators)
          : collaborators;
      if (res.collaborators.length > 0) {
        setCollaborators(nextCols);
        const ambiguityAlerts = detectAmbiguitiesInMaster(nextCols);
        if (ambiguityAlerts.length > 0) {
          setAlerts(prev => [...ambiguityAlerts, ...prev]);
        }
      }

      const eqsToApply = res.extractedEquivalences;
      const { mergedEquivs, relinkedShifts } = applyEquivalencesAndRelink(
        eqsToApply,
        res.shifts.length > 0 ? res.shifts : undefined
      );
      const {
        finalShifts,
        finalCols,
        notesDetectedCount,
        notesMatchedCount,
        coordsDetectedCount,
        coordinatorsMatchedCount
      } = enrichAndCommitShifts({
        baseShifts: relinkedShifts,
        cols: nextCols,
        equivs: mergedEquivs,
        incomingNotes: res.trainingNotes,
        incomingCoords: res.coordinatorAssignments,
        hasOwnShifts: res.shifts.length > 0,
        replaceBossFromMaster: res.hasMasterDatabase && res.shifts.length === 0
      });
      refreshActiveQueryIfNeeded(finalCols, finalShifts, mergedEquivs);

      const finalEquivMap = new Map<string, ShiftEquivalence>();
      mergedEquivs.forEach(e => finalEquivMap.set(e.codigo.trim().toUpperCase(), e));
      const remainingUnknown = Array.from(
        new Set(
          finalShifts
            .filter(s => s.codigoTurno && !findEquivalenceForCode(s.codigoTurno, finalEquivMap))
            .map(s => s.codigoTurno.toUpperCase())
        )
      );

      if (remainingUnknown.length > 0) {
        const newAlert: SystemAlert = {
          id: `unk-codes-universal-${Date.now()}`,
          tipo: 'codigo_no_encontrado',
          nivel: 'medio',
          titulo: `Códigos no registrados en tabla de equivalencias`,
          mensaje: `Se detectaron ${remainingUnknown.length} códigos en la programación sin definición: ${remainingUnknown.join(', ')}.`,
          detalle: `Archivo: ${file.name}`,
          fechaRegistro: new Date().toISOString()
        };
        setAlerts(prev => [newAlert, ...prev.filter(a => a.tipo !== 'codigo_no_encontrado')]);
      } else {
        setAlerts(prev => prev.filter(a => a.tipo !== 'codigo_no_encontrado'));
      }

      const syncMsg = `Archivo Excel: "${file.name}" (${new Date().toLocaleTimeString('es-ES', { hour: '2-digit', minute: '2-digit' })})`;
      setLastSyncTime(syncMsg);
      safeLocalSet(STORAGE_KEYS.LAST_SYNC, syncMsg);

      const publishedToCloud = await tryAutoPublish({
        collaborators: finalCols,
        shifts: finalShifts,
        equivalences: mergedEquivs,
        lastSyncTime: syncMsg
      });

      return {
        summary: res.summary,
        colsCount: res.collaborators.length,
        shiftsCount: res.shifts.length,
        equivsCount: eqsToApply.length,
        notesDetectedCount,
        notesMatchedCount,
        coordsDetectedCount,
        coordinatorsMatchedCount,
        warnings: res.warnings || [],
        publishedToCloud
      };
    } finally {
      setIsLoading(false);
    }
  };

  // Sincronizar en localStorage de forma segura
  useEffect(() => {
    safeLocalSet(STORAGE_KEYS.COLLABORATORS, JSON.stringify(collaborators));
  }, [collaborators]);

  useEffect(() => {
    safeLocalSet(STORAGE_KEYS.SHIFTS, JSON.stringify(shifts));
  }, [shifts]);

  useEffect(() => {
    safeLocalSet(STORAGE_KEYS.EQUIVALENCES, JSON.stringify(equivalences));
  }, [equivalences]);

  useEffect(() => {
    safeLocalSet(STORAGE_KEYS.ALERTS, JSON.stringify(alerts));
  }, [alerts]);

  useEffect(() => {
    safeLocalSet(STORAGE_KEYS.TRAINING_NOTES, JSON.stringify(trainingNotes));
  }, [trainingNotes]);

  useEffect(() => {
    safeLocalSet(STORAGE_KEYS.COORDINATORS, JSON.stringify(coordinatorAssignments));
  }, [coordinatorAssignments]);

  const searchByCedula = async (inputCedula: string): Promise<{ success: boolean; error?: string }> => {
    setActiveError(null);
    setIsAmbiguousError(false);

    // Si no hay cambios locales sin publicar, obtener SIEMPRE la versión activa más reciente del servidor
    let targetMeta = cloudMeta;
    if (!hasUnpublishedChanges) {
      const freshMeta = await fetchActivePublicationMeta(activePubId);
      if (freshMeta) {
        targetMeta = freshMeta;
        setCloudMeta(freshMeta);
        if (freshMeta.equivalences.length > 0) {
          setEquivalences(freshMeta.equivalences);
        }
        if (freshMeta.lastSyncTime) {
          setLastSyncTime(freshMeta.lastSyncTime);
        }
      }
    }

    if (targetMeta && !hasUnpublishedChanges) {
      try {
        // Usar siempre la tabla de equivalencias publicada en la nube (nunca las equivalencias iniciales/locales del celular)
        const cloudRes = await fetchCollaboratorFromCloud(
          targetMeta.activeVersionId,
          inputCedula,
          targetMeta.equivalences
        );

        if (cloudRes.error) {
          setActiveError(cloudRes.error);
          setIsAmbiguousError(!!cloudRes.isAmbiguous);
          setActiveQueryResult(null);
          return { success: false, error: cloudRes.error };
        }

        if (cloudRes.result) {
          setActiveQueryResult(cloudRes.result);
          return { success: true };
        }
      } catch {
        const msg = 'No se pudo conectar con la nube para consultar tu cédula. Verifica tu conexión a internet e intenta de nuevo.';
        setActiveError(msg);
        setActiveQueryResult(null);
        return { success: false, error: msg };
      }
    }

    // Modo local (datos de prueba iniciales o archivos recién subidos antes de publicar en la nube)
    const equivMap = new Map<string, ShiftEquivalence>();
    equivalences.forEach(eq => equivMap.set(eq.codigo.trim().toUpperCase(), eq));

    const { result, error, isAmbiguous, alertTriggered } = queryShiftsByCedula(
      inputCedula,
      collaborators,
      shifts,
      equivMap,
      alerts
    );

    if (alertTriggered) {
      setAlerts(prev => [alertTriggered, ...prev.filter(a => a.id !== alertTriggered.id)]);
    }

    if (error) {
      setActiveError(error);
      setIsAmbiguousError(!!isAmbiguous);
      setActiveQueryResult(null);
      return { success: false, error };
    }

    if (result) {
      setActiveQueryResult(result);
      if (result.alertasAsociadas && result.alertasAsociadas.length > 0) {
        setAlerts(prev => [...result.alertasAsociadas!, ...prev]);
      }
      return { success: true };
    }

    return { success: false, error: 'Ocurrió un error inesperado al consultar los turnos.' };
  };

  const clearSearch = () => {
    setActiveQueryResult(null);
    setActiveError(null);
    setIsAmbiguousError(false);
  };

  const importMasterFile = async (file: File): Promise<{ count: number; warnings: string[]; publishedToCloud: boolean }> => {
    setIsLoading(true);
    try {
      const buffer = await file.arrayBuffer();
      const { collaborators: parsedCols, warnings } = await parseMasterCollaboratorsFile(buffer);
      const enrichedCols =
        coordinatorAssignments.length > 0
          ? applyCoordinatorAssignmentsToCollaborators(parsedCols, coordinatorAssignments)
          : parsedCols;

      const ambiguityAlerts = detectAmbiguitiesInMaster(enrichedCols);

      setCollaborators(enrichedCols);
      if (ambiguityAlerts.length > 0) {
        setAlerts(prev => [...ambiguityAlerts, ...prev]);
      }
      let nextShifts = shifts;
      if (nextShifts.length > 0) {
        if (trainingNotes.length > 0) {
          nextShifts = applyTrainingNotesToShifts(nextShifts, trainingNotes, enrichedCols, equivalences).shifts;
        }
        nextShifts = applyCollaboratorDefaultsToShifts(nextShifts, enrichedCols, true);
        if (coordinatorAssignments.length > 0) {
          nextShifts = applyCoordinatorsToShifts(nextShifts, coordinatorAssignments, equivalences).shifts;
        }
        setShifts(nextShifts);
      }
      refreshActiveQueryIfNeeded(enrichedCols, nextShifts, equivalences);

      const syncMsg = `Actualizado ${new Date().toLocaleDateString('es-ES')} ${new Date().toLocaleTimeString('es-ES', { hour: '2-digit', minute: '2-digit' })}`;
      setLastSyncTime(syncMsg);
      safeLocalSet(STORAGE_KEYS.LAST_SYNC, syncMsg);

      const publishedToCloud = await tryAutoPublish({
        collaborators: enrichedCols,
        shifts: nextShifts,
        equivalences,
        lastSyncTime: syncMsg
      });

      return { count: enrichedCols.length, warnings, publishedToCloud };
    } finally {
      setIsLoading(false);
    }
  };

  const importEquivalencesFile = async (
    file: File
  ): Promise<{ count: number; warnings: string[]; publishedToCloud: boolean }> => {
    setIsLoading(true);
    try {
      const buffer = await file.arrayBuffer();
      const { equivalences: parsedEquivs, warnings } = await parseEquivalencesFile(buffer);
      const { mergedEquivs, relinkedShifts } = applyEquivalencesAndRelink(parsedEquivs);
      let finalShifts = relinkedShifts;
      if (finalShifts.length > 0) {
        if (trainingNotes.length > 0) {
          finalShifts = applyTrainingNotesToShifts(finalShifts, trainingNotes, collaborators, mergedEquivs).shifts;
        }
        if (coordinatorAssignments.length > 0) {
          finalShifts = applyCoordinatorsToShifts(finalShifts, coordinatorAssignments, mergedEquivs).shifts;
        }
        finalShifts = applyCollaboratorDefaultsToShifts(finalShifts, collaborators);
        setShifts(finalShifts);
      }
      refreshActiveQueryIfNeeded(collaborators, finalShifts, mergedEquivs);
      setAlerts(prev => prev.filter(a => a.tipo !== 'codigo_no_encontrado'));

      const syncMsg = `Tabla Equivalencias: "${file.name}" (${new Date().toLocaleTimeString('es-ES', { hour: '2-digit', minute: '2-digit' })})`;
      setLastSyncTime(syncMsg);
      safeLocalSet(STORAGE_KEYS.LAST_SYNC, syncMsg);

      const publishedToCloud = await tryAutoPublish({
        collaborators,
        shifts: finalShifts,
        equivalences: mergedEquivs,
        lastSyncTime: syncMsg
      });

      return { count: parsedEquivs.length, warnings, publishedToCloud };
    } finally {
      setIsLoading(false);
    }
  };

  const importScheduleFile = async (
    file: File
  ): Promise<{
    shiftCount: number;
    equivCount: number;
    notesDetectedCount?: number;
    notesMatchedCount?: number;
    coordsDetectedCount?: number;
    coordinatorsMatchedCount?: number;
    warnings: string[];
    publishedToCloud: boolean;
  }> => {
    setIsLoading(true);
    try {
      const buffer = await file.arrayBuffer();
      const {
        shifts: parsedShifts,
        equivalences: parsedEquivs,
        extractedEquivalences,
        trainingNotes: parsedNotes,
        coordinatorAssignments: parsedCoords,
        unknownCodes,
        warnings,
        inferredCollaborators
      } = await parseScheduleAndEquivalencesFile(buffer);

      let nextCols = collaborators;
      if (inferredCollaborators && inferredCollaborators.length > 0) {
        nextCols = mergeWithNonDemoCollaborators(collaborators, inferredCollaborators);
        setCollaborators(nextCols);
      }

      const eqsToApply = extractedEquivalences;
      const { mergedEquivs, relinkedShifts } = applyEquivalencesAndRelink(
        eqsToApply,
        parsedShifts.length > 0 ? parsedShifts : undefined
      );
      const {
        finalShifts,
        finalCols,
        notesDetectedCount,
        notesMatchedCount,
        coordsDetectedCount,
        coordinatorsMatchedCount
      } = enrichAndCommitShifts({
        baseShifts: relinkedShifts,
        cols: nextCols,
        equivs: mergedEquivs,
        incomingNotes: parsedNotes,
        incomingCoords: parsedCoords,
        hasOwnShifts: parsedShifts.length > 0
      });
      refreshActiveQueryIfNeeded(finalCols, finalShifts, mergedEquivs);

      const schedEquivMap = new Map<string, ShiftEquivalence>();
      mergedEquivs.forEach(e => schedEquivMap.set(e.codigo.trim().toUpperCase(), e));
      const remainingUnknownSched = Array.from(
        new Set(
          finalShifts
            .filter(s => s.codigoTurno && !findEquivalenceForCode(s.codigoTurno, schedEquivMap))
            .map(s => s.codigoTurno.toUpperCase())
        )
      );

      if (remainingUnknownSched.length > 0) {
        const newAlert: SystemAlert = {
          id: `unk-codes-import-${Date.now()}`,
          tipo: 'codigo_no_encontrado',
          nivel: 'medio',
          titulo: `Códigos no registrados en tabla de equivalencias`,
          mensaje: `Se detectaron ${remainingUnknownSched.length} códigos en la programación sin definición: ${remainingUnknownSched.join(', ')}.`,
          detalle: `La aplicación los marcará como "Por definir horario" hasta que sean configurados en la tabla de equivalencias.`,
          fechaRegistro: new Date().toISOString()
        };
        setAlerts(prev => [newAlert, ...prev.filter(a => a.tipo !== 'codigo_no_encontrado')]);
      } else {
        setAlerts(prev => prev.filter(a => a.tipo !== 'codigo_no_encontrado'));
      }

      const syncMsg = `Archivo Excel cargado: ${file.name} (${new Date().toLocaleTimeString('es-ES', { hour: '2-digit', minute: '2-digit' })})`;
      setLastSyncTime(syncMsg);
      safeLocalSet(STORAGE_KEYS.LAST_SYNC, syncMsg);

      const publishedToCloud = await tryAutoPublish({
        collaborators: finalCols,
        shifts: finalShifts,
        equivalences: mergedEquivs,
        lastSyncTime: syncMsg
      });

      return {
        shiftCount: finalShifts.length,
        equivCount: mergedEquivs.length,
        notesDetectedCount,
        notesMatchedCount,
        coordsDetectedCount,
        coordinatorsMatchedCount,
        warnings,
        publishedToCloud
      };
    } finally {
      setIsLoading(false);
    }
  };

  const importPastedSpreadsheet = async (
    text: string
  ): Promise<{
    summary: string;
    count: number;
    notesDetectedCount?: number;
    notesMatchedCount?: number;
    coordsDetectedCount?: number;
    coordinatorsMatchedCount?: number;
    warnings?: string[];
    publishedToCloud: boolean;
  }> => {
    setIsLoading(true);
    try {
      const res = await parsePastedSpreadsheetText(text);

      let nextCols = collaborators;
      if (res.collaborators.length > 0) {
        nextCols = mergeWithNonDemoCollaborators(collaborators, res.collaborators);
        setCollaborators(nextCols);

        const ambiguityAlerts = detectAmbiguitiesInMaster(res.collaborators);
        if (ambiguityAlerts.length > 0) {
          setAlerts(prev => [...ambiguityAlerts, ...prev]);
        }
      }

      const eqsToApply = res.extractedEquivalences;
      const { mergedEquivs, relinkedShifts } = applyEquivalencesAndRelink(
        eqsToApply,
        res.shifts.length > 0 ? res.shifts : undefined
      );
      const {
        finalShifts,
        finalCols,
        notesDetectedCount,
        notesMatchedCount,
        coordsDetectedCount,
        coordinatorsMatchedCount
      } = enrichAndCommitShifts({
        baseShifts: relinkedShifts,
        cols: nextCols,
        equivs: mergedEquivs,
        incomingNotes: res.trainingNotes,
        incomingCoords: res.coordinatorAssignments,
        hasOwnShifts: res.shifts.length > 0
      });
      refreshActiveQueryIfNeeded(finalCols, finalShifts, mergedEquivs);

      const syncMsg = `Celdas Pegadas (${new Date().toLocaleTimeString('es-ES', { hour: '2-digit', minute: '2-digit' })})`;
      setLastSyncTime(syncMsg);
      safeLocalSet(STORAGE_KEYS.LAST_SYNC, syncMsg);

      const publishedToCloud = await tryAutoPublish({
        collaborators: finalCols,
        shifts: finalShifts,
        equivalences: mergedEquivs,
        lastSyncTime: syncMsg
      });

      return {
        summary: res.summary,
        count: finalShifts.length || res.collaborators.length || eqsToApply.length,
        notesDetectedCount,
        notesMatchedCount,
        coordsDetectedCount,
        coordinatorsMatchedCount,
        warnings: res.warnings || [],
        publishedToCloud
      };
    } finally {
      setIsLoading(false);
    }
  };

  const updateEquivalence = (equiv: ShiftEquivalence) => {
    const codeKey = equiv.codigo.trim().toUpperCase();
    const updated = equivalences.filter(e => e.codigo.toUpperCase() !== codeKey);
    updated.push({ ...equiv, codigo: codeKey });
    setEquivalences(updated);

    let updatedShifts = shifts.map(s => {
      if ((s.codigoTurno || '').trim().toUpperCase() === codeKey) {
        return {
          ...s,
          equivalencia: equiv,
          esCodigoDesconocido: false
        };
      }
      return s;
    });
    if (trainingNotes.length > 0 && updatedShifts.length > 0) {
      updatedShifts = applyTrainingNotesToShifts(updatedShifts, trainingNotes, collaborators, updated).shifts;
    }
    if (coordinatorAssignments.length > 0 && updatedShifts.length > 0) {
      updatedShifts = applyCoordinatorsToShifts(updatedShifts, coordinatorAssignments, updated).shifts;
    }
    setShifts(updatedShifts);
    refreshActiveQueryIfNeeded(collaborators, updatedShifts, updated);

    tryAutoPublish({
      collaborators,
      shifts: updatedShifts,
      equivalences: updated,
      lastSyncTime
    });
  };

  const deleteEquivalence = (codigo: string) => {
    const codeKey = codigo.trim().toUpperCase();
    const updated = equivalences.filter(e => e.codigo.toUpperCase() !== codeKey);
    setEquivalences(updated);

    const equivMap = new Map<string, ShiftEquivalence>();
    updated.forEach(e => equivMap.set(e.codigo.trim().toUpperCase(), e));

    let updatedShifts: ShiftRecord[] = shifts.map(s => {
      const sCode = (s.codigoTurno || '').trim().toUpperCase();
      const equiv = findEquivalenceForCode(sCode, equivMap);
      return {
        ...s,
        equivalencia: equiv,
        esCodigoDesconocido: !equiv && sCode.length > 0
      };
    });
    if (trainingNotes.length > 0 && updatedShifts.length > 0) {
      updatedShifts = applyTrainingNotesToShifts(updatedShifts, trainingNotes, collaborators, updated).shifts;
    }
    if (coordinatorAssignments.length > 0 && updatedShifts.length > 0) {
      updatedShifts = applyCoordinatorsToShifts(updatedShifts, coordinatorAssignments, updated).shifts;
    }
    setShifts(updatedShifts);
    refreshActiveQueryIfNeeded(collaborators, updatedShifts, updated);

    tryAutoPublish({
      collaborators,
      shifts: updatedShifts,
      equivalences: updated,
      lastSyncTime
    });
  };

  const clearEquivalences = async () => {
    const updated: ShiftEquivalence[] = [];
    setEquivalences(updated);
    safeLocalSet(STORAGE_KEYS.EQUIVALENCES, JSON.stringify(updated));
    setAlerts(prev => prev.filter(a => a.tipo !== 'codigo_no_encontrado'));

    const emptyMap = new Map<string, ShiftEquivalence>();
    let updatedShifts: ShiftRecord[] = shifts.map(s => {
      const sCode = (s.codigoTurno || '').trim().toUpperCase();
      const equiv = findEquivalenceForCode(sCode, emptyMap);
      return {
        ...s,
        equivalencia: equiv,
        esCodigoDesconocido: !equiv && sCode.length > 0
      };
    });
    if (trainingNotes.length > 0 && updatedShifts.length > 0) {
      updatedShifts = applyTrainingNotesToShifts(updatedShifts, trainingNotes, collaborators, updated).shifts;
    }
    if (coordinatorAssignments.length > 0 && updatedShifts.length > 0) {
      updatedShifts = applyCoordinatorsToShifts(updatedShifts, coordinatorAssignments, updated).shifts;
    }
    setShifts(updatedShifts);
    refreshActiveQueryIfNeeded(collaborators, updatedShifts, updated);

    await tryAutoPublish({
      collaborators,
      shifts: updatedShifts,
      equivalences: updated,
      lastSyncTime
    });
  };

  const updateCoordinatorProfile = (coordId: string, patch: { telefono?: string; fotoUrl?: string }) => {
    const updatedCoords = coordinatorAssignments.map((c) => {
      if (buildCoordinatorId(c.nombre) === coordId) {
        return {
          ...c,
          telefono: patch.telefono !== undefined ? patch.telefono.trim() || undefined : c.telefono,
          fotoUrl: patch.fotoUrl !== undefined ? patch.fotoUrl.trim() || undefined : c.fotoUrl
        };
      }
      return c;
    });
    setCoordinatorAssignments(updatedCoords);

    const updatedCols = collaborators.map((col) => {
      if (col.jefeDefault?.nombre && buildCoordinatorId(col.jefeDefault.nombre) === coordId) {
        return {
          ...col,
          jefeDefault: {
            ...col.jefeDefault,
            telefono: patch.telefono !== undefined ? patch.telefono.trim() || undefined : col.jefeDefault.telefono,
            fotoUrl: patch.fotoUrl !== undefined ? patch.fotoUrl.trim() || undefined : col.jefeDefault.fotoUrl
          }
        };
      }
      return col;
    });
    setCollaborators(updatedCols);

    const updatedShifts = shifts.map((s) => {
      if (s.coordinador && (s.coordinador.id === coordId || buildCoordinatorId(s.coordinador.nombre) === coordId)) {
        return {
          ...s,
          coordinador: {
            ...s.coordinador,
            telefono: patch.telefono !== undefined ? patch.telefono.trim() || undefined : s.coordinador.telefono,
            fotoUrl: patch.fotoUrl !== undefined ? patch.fotoUrl.trim() || undefined : s.coordinador.fotoUrl
          }
        };
      }
      return s;
    });
    setShifts(updatedShifts);
    refreshActiveQueryIfNeeded(updatedCols, updatedShifts, equivalences);

    tryAutoPublish({
      collaborators: updatedCols,
      shifts: updatedShifts,
      equivalences,
      lastSyncTime
    });
  };

  const dismissAlert = (id: string) => {
    setAlerts(prev => prev.filter(a => a.id !== id));
  };

  const clearAllAlerts = () => {
    setAlerts([]);
  };

  const resetToInitialDemoData = () => {
    setCollaborators(INITIAL_COLLABORATORS);
    setShifts(INITIAL_SHIFTS);
    setEquivalences(INITIAL_EQUIVALENCES);
    setAlerts(INITIAL_ALERTS);
    setTrainingNotes([]);
    setCoordinatorAssignments([]);
    const syncMsg = 'Datos de prueba de planta restablecidos';
    setLastSyncTime(syncMsg);
    safeLocalRemove(STORAGE_KEYS.COLLABORATORS);
    safeLocalRemove(STORAGE_KEYS.SHIFTS);
    safeLocalRemove(STORAGE_KEYS.EQUIVALENCES);
    safeLocalRemove(STORAGE_KEYS.ALERTS);
    safeLocalRemove(STORAGE_KEYS.LAST_SYNC);
    safeLocalRemove(STORAGE_KEYS.TRAINING_NOTES);
    safeLocalRemove(STORAGE_KEYS.COORDINATORS);
    markUnpublished(false);
    clearSearch();
  };

  const simulateGmailSync = async (): Promise<string> => {
    setIsLoading(true);
    await new Promise(r => setTimeout(r, 900));
    setIsLoading(false);
    const timeStr = new Date().toLocaleTimeString('es-ES', { hour: '2-digit', minute: '2-digit' });
    const msg = `Sincronizado vía correo corporativo (programacionturnos8@gmail.com) a las ${timeStr}. 0 correos nuevos con adjunto .xlsx pendientes.`;
    setLastSyncTime(`Gmail Sync: ${timeStr}`);
    return msg;
  };

  return (
    <ShiftContext.Provider
      value={{
        collaborators,
        shifts,
        equivalences,
        trainingNotes,
        coordinatorAssignments,
        alerts,
        lastSyncTime,
        activeQueryResult,
        activeError,
        isAmbiguousError,
        isLoading,
        isCloudLoading,
        isPublishing,
        hasUnpublishedChanges,
        cloudPublishError,
        cloudMeta,
        activePubId,
        googleUser,
        googleToken,
        cloudAdminStatus,
        loginWithGoogle,
        logoutFromGoogle,
        importFromDrive,
        importFromDriveUrl,
        searchByCedula,
        clearSearch,
        publishToCloud,
        importMasterFile,
        importScheduleFile,
        importEquivalencesFile,
        importUniversalFile,
        importPastedSpreadsheet,
        updateEquivalence,
        deleteEquivalence,
        clearEquivalences,
        updateCoordinatorProfile,
        dismissAlert,
        clearAllAlerts,
        resetToInitialDemoData,
        simulateGmailSync
      }}
    >
      {children}
    </ShiftContext.Provider>
  );
};

export const useShifts = () => {
  const context = useContext(ShiftContext);
  if (!context) {
    throw new Error('useShifts debe ser usado dentro de ShiftProvider');
  }
  return context;
};
