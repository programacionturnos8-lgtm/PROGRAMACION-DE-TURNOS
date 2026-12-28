import React, { useState, useRef, useEffect } from 'react';
import {
  FileSpreadsheet,
  Upload,
  FolderOpen,
  Sparkles,
  Download,
  Mail,
  RefreshCw,
  Users,
  Calendar,
  AlertTriangle,
  CheckCircle2,
  X,
  LogOut,
  ArrowLeft,
  Clock,
  ShieldAlert,
  Info,
  Layers,
  Settings,
  Database,
  ExternalLink,
  Plus,
  QrCode,
  CloudUpload,
  GraduationCap,
  Trash2,
  RotateCcw,
  Phone,
  UserCheck,
  Pencil,
  Camera,
  ShieldCheck
} from 'lucide-react';
import { useShifts } from '../context/ShiftContext';
import { downloadExcelTemplate, compressImageFileToDataUrl } from '../services/excelService';
import { listDriveSpreadsheets, DriveFileItem } from '../services/googleDriveService';
import { cleanCedula, cedulasEqual, areNamesMatching, buildCoordinatorId, normalizeName } from '../services/matcherService';
import {
  SUPER_ADMIN_EMAIL,
  AuthorizedAdminEntry,
  listAuthorizedAdminEmails,
  addAuthorizedAdminEmail,
  removeAuthorizedAdminEmail,
  formatCloudPermissionError
} from '../services/firebaseService';
import { ShiftEquivalence } from '../types/shifts';
import { ShareQrModal } from './ShareQrModal';

interface AdminPortalScreenProps {
  onBackToUserPortal: () => void;
  onOpenEquivalences: () => void;
}

export const AdminPortalScreen: React.FC<AdminPortalScreenProps> = ({
  onBackToUserPortal,
  onOpenEquivalences
}) => {
  const {
    collaborators,
    shifts,
    equivalences,
    trainingNotes,
    coordinatorAssignments,
    alerts,
    lastSyncTime,
    importMasterFile,
    importScheduleFile,
    importEquivalencesFile,
    importUniversalFile,
    importPastedSpreadsheet,
    importFromDrive,
    importFromDriveUrl,
    googleUser,
    googleToken,
    cloudAdminStatus,
    cloudMeta,
    cloudPublishError,
    hasUnpublishedChanges,
    isPublishing,
    publishToCloud,
    loginWithGoogle,
    logoutFromGoogle,
    dismissAlert,
    clearAllAlerts,
    resetToInitialDemoData,
    deleteEquivalence,
    clearEquivalences,
    updateCoordinatorProfile,
    simulateGmailSync,
    isLoading
  } = useShifts();

  const [activeTab, setActiveTab] = useState<'drive' | 'upload' | 'paste' | 'equivalences' | 'collaborators' | 'trainings' | 'bosses' | 'admins' | 'alerts' | 'email'>('drive');
  const [uploadFeedback, setUploadFeedback] = useState<{ type: 'success' | 'error'; message: string; warnings?: string[]; showShareBtn?: boolean; needsPublish?: boolean } | null>(null);
  const [gmailStatus, setGmailStatus] = useState<string | null>(null);
  const [isShareModalOpen, setIsShareModalOpen] = useState(false);

  // Estados de Google Drive
  const [driveFiles, setDriveFiles] = useState<DriveFileItem[]>([]);
  const [isScanningDrive, setIsScanningDrive] = useState(false);
  const [driveScanError, setDriveScanError] = useState<string | null>(null);
  const [importingFileId, setImportingFileId] = useState<string | null>(null);
  const [driveLinkInput, setDriveLinkInput] = useState('');
  const [isImportingUrl, setIsImportingUrl] = useState(false);

  // Estado para pegar celdas
  const [pastedText, setPastedText] = useState('');
  const [isImportingPaste, setIsImportingPaste] = useState(false);

  // Filtro de colaboradores y jefes
  const [colabSearch, setColabSearch] = useState('');
  const [bossSearch, setBossSearch] = useState('');
  const [editingBossId, setEditingBossId] = useState<string | null>(null);
  const [editingBossPhone, setEditingBossPhone] = useState<string>('');
  const [editingBossPhoto, setEditingBossPhoto] = useState<string>('');

  // Gestión de Administradores autorizados (Multi-Admin)
  const [authorizedAdmins, setAuthorizedAdmins] = useState<AuthorizedAdminEntry[]>([]);
  const [isLoadingAdmins, setIsLoadingAdmins] = useState(false);
  const [newAdminEmailInput, setNewAdminEmailInput] = useState('');
  const [isSavingAdmin, setIsSavingAdmin] = useState(false);
  const [adminManageError, setAdminManageError] = useState<string | null>(null);
  const [adminManageSuccess, setAdminManageSuccess] = useState<string | null>(null);

  const masterInputRef = useRef<HTMLInputElement>(null);
  const scheduleInputRef = useRef<HTMLInputElement>(null);
  const universalInputRef = useRef<HTMLInputElement>(null);
  const equivsInputRef = useRef<HTMLInputElement>(null);

  const loadAuthorizedAdmins = async () => {
    if (!cloudAdminStatus?.isSuperAdmin) {
      setAuthorizedAdmins([]);
      return;
    }
    setIsLoadingAdmins(true);
    setAdminManageError(null);
    try {
      const list = await listAuthorizedAdminEmails();
      setAuthorizedAdmins(list);
    } catch (err: any) {
      setAdminManageError(formatCloudPermissionError(err));
    } finally {
      setIsLoadingAdmins(false);
    }
  };

  useEffect(() => {
    if (activeTab === 'admins' && cloudAdminStatus?.isSuperAdmin) {
      loadAuthorizedAdmins();
    }
  }, [activeTab, cloudAdminStatus?.isSuperAdmin]);

  const handleAddAuthorizedAdmin = async (e: React.FormEvent) => {
    e.preventDefault();
    setAdminManageError(null);
    setAdminManageSuccess(null);
    if (!newAdminEmailInput.trim()) return;
    setIsSavingAdmin(true);
    try {
      const added = await addAuthorizedAdminEmail(newAdminEmailInput);
      setAuthorizedAdmins((prev) =>
        [...prev.filter((item) => item.email !== added.email), added].sort((a, b) =>
          a.email.localeCompare(b.email, 'es')
        )
      );
      setNewAdminEmailInput('');
      setAdminManageSuccess(
        `¡Listo! Se autorizó a ${added.email}. Ya puede ingresar con su cuenta Google en cualquier computador o celular (usando la URL pública) y publicar turnos.`
      );
    } catch (err: any) {
      setAdminManageError(formatCloudPermissionError(err));
    } finally {
      setIsSavingAdmin(false);
    }
  };

  const handleRemoveAuthorizedAdmin = async (email: string) => {
    setAdminManageError(null);
    setAdminManageSuccess(null);
    try {
      await removeAuthorizedAdminEmail(email);
      setAuthorizedAdmins((prev) => prev.filter((item) => item.email !== email));
      setAdminManageSuccess(`Se retiró el acceso de administrador a ${email}.`);
    } catch (err: any) {
      setAdminManageError(formatCloudPermissionError(err));
    }
  };

  useEffect(() => {
    if (activeTab === 'drive' && googleUser && googleToken && driveFiles.length === 0 && !isScanningDrive) {
      handleScanDrive();
    }
  }, [activeTab, googleUser, googleToken]);

  const handleScanDrive = async () => {
    setIsScanningDrive(true);
    setDriveScanError(null);
    try {
      const files = await listDriveSpreadsheets();
      setDriveFiles(files);
      if (files.length === 0) {
        setDriveScanError('No se encontraron archivos de Excel (.xlsx, .xls) ni Google Sheets en tu unidad de Drive.');
      }
    } catch (err: any) {
      setDriveScanError(err.message || 'Error al conectar con Google Drive.');
    } finally {
      setIsScanningDrive(false);
    }
  };

  const handleGoogleLogin = async () => {
    setDriveScanError(null);
    try {
      const res = await loginWithGoogle();
      if (res) {
        setUploadFeedback({
          type: 'success',
          message: `Conectado exitosamente con Google como ${res.user.email}`
        });
        setTimeout(() => {
          handleScanDrive();
        }, 300);
      }
    } catch (err: any) {
      const msg = err.message || '';
      if (!msg.includes('popup-closed-by-user') && !msg.includes('cancelled-popup-request')) {
        setDriveScanError(msg || 'Error al iniciar sesión con Google.');
      }
    }
  };

  const buildExtraSyncDiagnostic = (res: {
    notesDetectedCount?: number;
    notesMatchedCount?: number;
    coordsDetectedCount?: number;
    coordinatorsMatchedCount?: number;
    warnings?: string[];
  }): string => {
    const parts: string[] = [];
    if (res.notesMatchedCount) {
      parts.push(`${res.notesMatchedCount} turnos con capacitación`);
    } else if (res.notesDetectedCount) {
      parts.push(`${res.notesDetectedCount} notas leídas en "Notas adicionales" sin coincidencia exacta en turnos`);
    }
    if (res.coordinatorsMatchedCount) {
      parts.push(`${res.coordinatorsMatchedCount} turnos con jefe asignado`);
    } else if (res.coordsDetectedCount) {
      parts.push(`${res.coordsDetectedCount} registros de jefes detectados`);
    }
    return parts.length > 0 ? ` (${parts.join(', ')})` : '';
  };

  const handleImportByUrl = async (type: 'maestro' | 'programacion' | 'universal') => {
    if (!driveLinkInput.trim()) {
      setDriveScanError('Por favor pega un enlace o ID de archivo de Google Drive / Google Sheets.');
      return;
    }
    setIsImportingUrl(true);
    setDriveScanError(null);
    setUploadFeedback(null);
    try {
      const res = await importFromDriveUrl(driveLinkInput.trim(), type);
      const label = type === 'universal'
        ? 'datos de personal y turnos'
        : type === 'maestro'
        ? `${res.count} colaboradores`
        : `${res.count} turnos y equivalencias`;
      const extraMsg = buildExtraSyncDiagnostic(res);
      setUploadFeedback({
        type: 'success',
        message: `¡Éxito! Se cargaron ${label} desde el enlace de Google Drive ("${res.name}")${extraMsg}.${res.publishedToCloud ? ' Publicado en la nube para Link y QR.' : ' Pendiente por publicar en la nube para que otros celulares lo vean.'}`,
        warnings: res.warnings,
        showShareBtn: true,
        needsPublish: !res.publishedToCloud
      });
      setDriveLinkInput('');
    } catch (err: any) {
      setDriveScanError(err.message || 'Error al descargar el archivo desde el enlace de Drive.');
    } finally {
      setIsImportingUrl(false);
    }
  };

  const handleImportDriveItem = async (item: DriveFileItem, type: 'maestro' | 'programacion' | 'universal') => {
    setImportingFileId(item.id);
    setUploadFeedback(null);
    try {
      const res = await importFromDrive(item, type);
      const label = type === 'universal'
        ? 'información completa (personal y turnos)'
        : type === 'maestro'
        ? `${res.count} colaboradores`
        : `${res.count} turnos y equivalencias`;
      const extraMsg = buildExtraSyncDiagnostic(res);
      setUploadFeedback({
        type: 'success',
        message: `¡Éxito! Se cargaron ${label} desde Google Drive ("${item.name}")${extraMsg}.${res.publishedToCloud ? ' Publicado en la nube para Link y QR.' : ' Pendiente por publicar en la nube para que otros celulares lo vean.'}`,
        warnings: res.warnings,
        showShareBtn: true,
        needsPublish: !res.publishedToCloud
      });
    } catch (err: any) {
      setUploadFeedback({
        type: 'error',
        message: `Error al procesar archivo de Drive "${item.name}": ${err.message}`
      });
    } finally {
      setImportingFileId(null);
    }
  };

  const handleUniversalUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setUploadFeedback(null);
    try {
      const res = await importUniversalFile(file);
      const extraMsg = buildExtraSyncDiagnostic(res);
      setUploadFeedback({
        type: 'success',
        message: `¡Lectura automática exitosa! Se extrajo: ${res.summary} desde "${file.name}"${extraMsg}.${res.publishedToCloud ? ' Publicado automáticamente para compartir por Link o QR.' : ' Pendiente por publicar en la nube para que otros celulares lo vean.'}`,
        warnings: res.warnings,
        showShareBtn: true,
        needsPublish: !res.publishedToCloud
      });
    } catch (err: any) {
      setUploadFeedback({
        type: 'error',
        message: `Error al procesar el archivo Excel: ${err.message}`
      });
    } finally {
      if (universalInputRef.current) universalInputRef.current.value = '';
    }
  };

  const handleMasterUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setUploadFeedback(null);
    try {
      const res = await importMasterFile(file);
      setUploadFeedback({
        type: 'success',
        message: `¡Éxito! Se importaron ${res.count} colaboradores desde "${file.name}".${res.publishedToCloud ? ' Publicado en la nube.' : ' Pendiente por publicar en la nube.'}`,
        showShareBtn: true,
        needsPublish: !res.publishedToCloud
      });
    } catch (err: any) {
      setUploadFeedback({
        type: 'error',
        message: `Error al procesar el maestro de colaboradores: ${err.message || 'Formato no soportado'}`
      });
    } finally {
      if (masterInputRef.current) masterInputRef.current.value = '';
    }
  };

  const handleScheduleUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setUploadFeedback(null);
    try {
      const res = await importScheduleFile(file);
      const extraMsg = buildExtraSyncDiagnostic(res);
      setUploadFeedback({
        type: 'success',
        message: `¡Éxito! Se cargaron ${res.shiftCount} turnos y ${res.equivCount} códigos de equivalencias desde "${file.name}"${extraMsg}.${res.publishedToCloud ? ' Publicado automáticamente para Link y QR.' : ' Pendiente por publicar en la nube para que otros celulares lo vean.'}`,
        warnings: res.warnings,
        showShareBtn: true,
        needsPublish: !res.publishedToCloud
      });
    } catch (err: any) {
      setUploadFeedback({
        type: 'error',
        message: `Error al procesar el archivo de programación: ${err.message || 'Formato no soportado'}`
      });
    } finally {
      if (scheduleInputRef.current) scheduleInputRef.current.value = '';
    }
  };

  const handleEquivalencesUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setUploadFeedback(null);
    try {
      const res = await importEquivalencesFile(file);
      setUploadFeedback({
        type: 'success',
        message: `¡Éxito! Se leyeron ${res.count} códigos y horarios de la Tabla de Equivalencias desde "${file.name}" y se asignaron automáticamente a los turnos.${res.publishedToCloud ? ' Publicado en la nube.' : ' Pendiente por publicar en la nube.'}`,
        showShareBtn: true,
        needsPublish: !res.publishedToCloud
      });
    } catch (err: any) {
      setUploadFeedback({
        type: 'error',
        message: `Error al leer la hoja de Tabla de Equivalencias: ${err.message || 'Formato no soportado'}`
      });
    } finally {
      if (equivsInputRef.current) equivsInputRef.current.value = '';
    }
  };

  const handleImportPasted = async () => {
    if (!pastedText.trim()) {
      setUploadFeedback({ type: 'error', message: 'Por favor pega el contenido copiado de tu Excel o Google Sheets.' });
      return;
    }
    setIsImportingPaste(true);
    setUploadFeedback(null);
    try {
      const res = await importPastedSpreadsheet(pastedText.trim());
      const extraMsg = buildExtraSyncDiagnostic(res);
      setUploadFeedback({
        type: 'success',
        message: `¡Carga exitosa! Se extrajeron: ${res.summary}${extraMsg}.${res.publishedToCloud ? ' Publicado en la nube para Link y QR.' : ' Pendiente por publicar en la nube para que otros celulares lo vean.'}`,
        warnings: res.warnings,
        showShareBtn: true,
        needsPublish: !res.publishedToCloud
      });
      setPastedText('');
    } catch (err: any) {
      setUploadFeedback({
        type: 'error',
        message: `Error al procesar el texto pegado: ${err.message}`
      });
    } finally {
      setIsImportingPaste(false);
    }
  };

  const handleGmailCheck = async () => {
    setGmailStatus('Conectando con buzón corporativo programacionturnos8@gmail.com...');
    const msg = await simulateGmailSync();
    setGmailStatus(msg);
  };

  const handleAdminLogout = () => {
    sessionStorage.removeItem('turnos_admin_auth');
    onBackToUserPortal();
  };

  const ambiguityAlerts = alerts.filter(a => a.tipo === 'ambiguedad_nombre');
  const otherAlerts = alerts.filter(a => a.tipo !== 'ambiguedad_nombre');
  const shiftsWithNotesCount = shifts.filter(s => Boolean(s.notaCapacitacion)).length;

  const uniqueBosses = React.useMemo(() => {
    const map = new Map<
      string,
      { id: string; nombre: string; telefono?: string; fotoUrl?: string; areas: Set<string>; turnosCount: number }
    >();

    for (const s of shifts) {
      if (!s.coordinador?.nombre) continue;
      const key = normalizeName(s.coordinador.nombre) || s.coordinador.nombre.trim().toUpperCase();
      const id = s.coordinador.id || buildCoordinatorId(s.coordinador.nombre);
      const prev = map.get(key);
      if (!prev) {
        map.set(key, {
          id,
          nombre: s.coordinador.nombre.trim(),
          telefono: s.coordinador.telefono?.trim() || undefined,
          fotoUrl: s.coordinador.fotoUrl?.trim() || undefined,
          areas: new Set(s.linea ? [s.linea] : []),
          turnosCount: 1
        });
      } else {
        if (!prev.telefono && s.coordinador.telefono) {
          prev.telefono = s.coordinador.telefono.trim();
        }
        if (!prev.fotoUrl && s.coordinador.fotoUrl) {
          prev.fotoUrl = s.coordinador.fotoUrl.trim();
        }
        if (s.linea) prev.areas.add(s.linea);
        prev.turnosCount += 1;
      }
    }

    for (const ca of coordinatorAssignments) {
      if (!ca.nombre) continue;
      const key = normalizeName(ca.nombre) || ca.nombre.trim().toUpperCase();
      const id = buildCoordinatorId(ca.nombre);
      const prev = map.get(key);
      if (!prev) {
        map.set(key, {
          id,
          nombre: ca.nombre.trim(),
          telefono: ca.telefono?.trim() || undefined,
          fotoUrl: ca.fotoUrl?.trim() || undefined,
          areas: new Set(ca.area ? [ca.area] : []),
          turnosCount: 0
        });
      } else {
        if (!prev.telefono && ca.telefono) {
          prev.telefono = ca.telefono.trim();
        }
        if (!prev.fotoUrl && ca.fotoUrl) {
          prev.fotoUrl = ca.fotoUrl.trim();
        }
        if (ca.area) prev.areas.add(ca.area);
      }
    }

    for (const col of collaborators) {
      if (!col.jefeDefault?.nombre) continue;
      const key = normalizeName(col.jefeDefault.nombre) || col.jefeDefault.nombre.trim().toUpperCase();
      const id = buildCoordinatorId(col.jefeDefault.nombre);
      const prev = map.get(key);
      if (!prev) {
        map.set(key, {
          id,
          nombre: col.jefeDefault.nombre.trim(),
          telefono: col.jefeDefault.telefono?.trim() || undefined,
          fotoUrl: col.jefeDefault.fotoUrl?.trim() || undefined,
          areas: new Set<string>(),
          turnosCount: 0
        });
      } else {
        if (!prev.telefono && col.jefeDefault.telefono) {
          prev.telefono = col.jefeDefault.telefono.trim();
        }
        if (!prev.fotoUrl && col.jefeDefault.fotoUrl) {
          prev.fotoUrl = col.jefeDefault.fotoUrl.trim();
        }
      }
    }

    return Array.from(map.values())
      .map((b) => ({
        id: b.id,
        nombre: b.nombre,
        telefono: b.telefono,
        fotoUrl: b.fotoUrl,
        areas: Array.from(b.areas),
        turnosCount: b.turnosCount
      }))
      .sort((a, b) => a.nombre.localeCompare(b.nombre, 'es'));
  }, [shifts, coordinatorAssignments, collaborators]);

  const filteredBosses = uniqueBosses.filter((b) => {
    const q = bossSearch.toLowerCase().trim();
    if (!q) return true;
    return (
      b.nombre.toLowerCase().includes(q) ||
      (b.telefono && b.telefono.toLowerCase().includes(q)) ||
      b.areas.some((a) => a.toLowerCase().includes(q))
    );
  });

  const filteredCollaborators = collaborators.filter(c => {
    const q = colabSearch.toLowerCase().trim();
    if (!q) return true;
    return c.cedula.includes(q) || c.nombreCompleto.toLowerCase().includes(q) || (c.cargoDefault && c.cargoDefault.toLowerCase().includes(q));
  });

  return (
    <div className="min-h-screen bg-neutral-100 flex flex-col font-sans">
      {/* Barra de navegación superior del Administrador */}
      <header className="sticky top-0 z-40 bg-white border-b border-neutral-200 border-t-[3px] border-t-red-600 shadow-2xs">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 h-16 flex items-center justify-between gap-4">
          <div className="flex items-center gap-3">
            <button
              onClick={onBackToUserPortal}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-neutral-700 hover:text-neutral-950 bg-neutral-100 hover:bg-neutral-200 rounded-lg transition-colors border border-neutral-200 cursor-pointer"
              title="Volver a la vista del colaborador"
            >
              <ArrowLeft className="w-4 h-4 text-red-600" />
              <span className="hidden sm:inline">Ver Portal de Colaboradores</span>
              <span className="sm:hidden">Colaboradores</span>
            </button>

            <div className="h-6 w-px bg-neutral-200 hidden sm:block" />

            <div className="flex items-center gap-3">
              <img
                src="/assets/aistudio/image_e891f8b3.png"
                alt="Grupo QBCo"
                referrerPolicy="no-referrer"
                className="h-8 w-auto object-contain brightness-[1.06] contrast-[1.05] mix-blend-multiply hidden sm:block"
              />
              <div>
                <div className="flex items-center gap-2">
                  <h1 className="text-sm font-bold tracking-tight text-neutral-950 leading-tight">
                    CONSOLA DE ADMINISTRADOR
                  </h1>
                  <span className="text-[10px] font-bold bg-red-50 text-red-700 px-2 py-0.5 rounded border border-red-200">
                    Control de Archivos
                  </span>
                </div>
                <span className="text-[11px] text-neutral-500 block leading-tight">
                  Gestión exclusiva de Maestro, Programación y Equivalencias
                </span>
              </div>
            </div>
          </div>

          <div className="flex items-center gap-2.5">
            {googleUser && (
              <span className="text-xs text-neutral-600 hidden md:inline truncate max-w-[200px]">
                {googleUser.email}
              </span>
            )}

            <button
              onClick={handleAdminLogout}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-red-700 hover:text-red-900 bg-red-50 hover:bg-red-100 rounded-lg transition-colors border border-red-200 cursor-pointer"
              title="Cerrar sesión de administrador"
            >
              <LogOut className="w-3.5 h-3.5" />
              <span className="hidden sm:inline">Salir de Admin</span>
            </button>
          </div>
        </div>
      </header>

      {/* Contenido principal del Administrador */}
      <main className="flex-1 max-w-7xl w-full mx-auto p-4 sm:p-6 space-y-6">
        {/* Banner Informativo de Separación de Roles */}
        <div className="bg-white border border-neutral-200 rounded-2xl p-4 sm:p-5 flex flex-col sm:flex-row sm:items-center justify-between gap-3 shadow-2xs">
          <div className="flex items-start gap-3">
            <div className="w-9 h-9 rounded-xl bg-red-600 text-white flex items-center justify-center shrink-0 mt-0.5">
              <Database className="w-5 h-5" />
            </div>
            <div>
              <h2 className="text-sm font-bold text-neutral-950">
                Pantalla Exclusiva de Administración de Datos
              </h2>
              <p className="text-xs text-neutral-600 mt-0.5 leading-relaxed">
                Los colaboradores que consulten su cédula en la aplicación no verán esta consola ni opciones de carga. Cualquier cambio que realices aquí (archivos de Drive, Excel o equivalencias) se reflejará de inmediato en las consultas de los trabajadores.
              </p>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2 shrink-0 self-start sm:self-auto">
            <button
              type="button"
              onClick={() => setIsShareModalOpen(true)}
              className="inline-flex items-center gap-1.5 px-4 py-2 text-xs font-bold text-white bg-neutral-900 hover:bg-neutral-800 rounded-xl transition-all shadow-sm cursor-pointer"
            >
              <QrCode className="w-3.5 h-3.5 text-red-400" />
              <span>Compartir Link / QR</span>
            </button>

            <button
              onClick={onBackToUserPortal}
              className="inline-flex items-center gap-1.5 px-4 py-2 text-xs font-bold text-white bg-red-600 hover:bg-red-700 rounded-xl transition-all shadow-md shadow-red-600/20 cursor-pointer"
            >
              <span>Probar Consulta como Colaborador</span>
              <ExternalLink className="w-3.5 h-3.5" />
            </button>
          </div>
        </div>

        {/* Estado de Publicación en la Nube para Link y QR */}
        <div
          className={`rounded-2xl p-4 border flex flex-col sm:flex-row sm:items-center justify-between gap-3 shadow-2xs ${
            hasUnpublishedChanges || !cloudMeta
              ? 'bg-amber-50 border-amber-200 text-amber-950'
              : 'bg-emerald-50/80 border-emerald-200 text-emerald-950'
          }`}
        >
          <div className="flex items-start gap-3">
            <CloudUpload
              className={`w-5 h-5 shrink-0 mt-0.5 ${
                hasUnpublishedChanges || !cloudMeta ? 'text-amber-600' : 'text-emerald-600'
              }`}
            />
            <div className="text-xs space-y-0.5">
              <p className="font-bold">
                {hasUnpublishedChanges || !cloudMeta
                  ? 'Turnos cargados localmente (pendiente publicar para el Link / QR)'
                  : `Programación publicada en la nube (${cloudMeta.totalCollaborators} colaboradores · ${cloudMeta.totalShifts} turnos)`}
              </p>
              <p className={hasUnpublishedChanges || !cloudMeta ? 'text-amber-800' : 'text-emerald-800'}>
                {hasUnpublishedChanges || !cloudMeta
                  ? 'Publica tus turnos en la nube para que cualquier colaborador que abra el enlace o escanee el código QR desde su celular vea esta programación.'
                  : 'Todos los colaboradores que abran el Link compartido o escaneen el Código QR verán estos turnos actualizados.'}
              </p>
              {cloudPublishError && (hasUnpublishedChanges || !cloudMeta) && (
                <p className="text-red-700 font-semibold mt-1">
                  Detalle: {cloudPublishError}
                </p>
              )}
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2 shrink-0">
            {(hasUnpublishedChanges || !cloudMeta) && (
              <button
                type="button"
                disabled={isPublishing}
                onClick={async () => {
                  try {
                    if (!googleUser) {
                      const res = await loginWithGoogle();
                      if (!res) return;
                    }
                    const meta = await publishToCloud();
                    setUploadFeedback({
                      type: 'success',
                      message: `¡Publicado en la nube! ${meta.totalCollaborators} colaboradores y ${meta.totalShifts} turnos ya están disponibles vía Link y QR.`,
                      showShareBtn: true
                    });
                  } catch (err: any) {
                    setUploadFeedback({
                      type: 'error',
                      message: formatCloudPermissionError(err)
                    });
                  }
                }}
                className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-bold text-white bg-red-600 hover:bg-red-700 rounded-xl transition-colors shadow-2xs disabled:opacity-50 cursor-pointer"
              >
                <CloudUpload className="w-3.5 h-3.5" />
                <span>{isPublishing ? 'Publicando...' : !googleUser ? 'Conectar Google y Publicar' : 'Publicar Ahora'}</span>
              </button>
            )}
            <button
              type="button"
              onClick={() => setIsShareModalOpen(true)}
              className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-bold text-neutral-800 bg-white hover:bg-neutral-50 border border-neutral-300 rounded-xl transition-colors cursor-pointer"
            >
              <QrCode className="w-3.5 h-3.5 text-red-600" />
              <span>Ver Link y Código QR</span>
            </button>
          </div>
        </div>

        {/* Tarjetas de Métricas de Planta */}
        <div className="grid grid-cols-2 lg:grid-cols-4 gap-3 sm:gap-4">
          <div className="bg-white rounded-xl border border-neutral-200 p-4 shadow-2xs">
            <div className="flex items-center justify-between text-neutral-500 mb-2">
              <span className="text-xs font-bold uppercase tracking-wider">Colaboradores</span>
              <Users className="w-4 h-4 text-red-600" />
            </div>
            <div className="text-2xl font-black text-neutral-950 font-mono-numbers">
              {collaborators.length}
            </div>
            <p className="text-[11px] text-neutral-500 mt-1">Registrados en Maestro</p>
          </div>

          <div className="bg-white rounded-xl border border-neutral-200 p-4 shadow-2xs">
            <div className="flex items-center justify-between text-neutral-500 mb-2">
              <span className="text-xs font-bold uppercase tracking-wider">Turnos Asignados</span>
              <Calendar className="w-4 h-4 text-red-600" />
            </div>
            <div className="text-2xl font-black text-neutral-950 font-mono-numbers">
              {shifts.length}
            </div>
            <p className="text-[11px] text-neutral-500 mt-1">
              {shiftsWithNotesCount > 0 || trainingNotes.length > 0
                ? `${shiftsWithNotesCount} con capacitación`
                : 'Registros en programación'}
            </p>
          </div>

          <div className="bg-white rounded-xl border border-neutral-200 p-4 shadow-2xs">
            <div className="flex items-center justify-between text-neutral-500 mb-2">
              <span className="text-xs font-bold uppercase tracking-wider">Códigos de Turno</span>
              <Clock className="w-4 h-4 text-red-600" />
            </div>
            <div className="text-2xl font-black text-neutral-950 font-mono-numbers">
              {equivalences.length}
            </div>
            <p className="text-[11px] text-neutral-500 mt-1">En tabla de equivalencias</p>
          </div>

          <div className="bg-white rounded-xl border border-neutral-200 p-4 shadow-2xs">
            <div className="flex items-center justify-between text-neutral-500 mb-2">
              <span className="text-xs font-bold uppercase tracking-wider">Alertas y Conflictos</span>
              <AlertTriangle className={`w-4 h-4 ${alerts.length > 0 ? 'text-amber-600' : 'text-neutral-400'}`} />
            </div>
            <div className={`text-2xl font-black font-mono-numbers ${ambiguityAlerts.length > 0 ? 'text-red-600' : 'text-neutral-950'}`}>
              {alerts.length}
            </div>
            <p className="text-[11px] text-neutral-500 mt-1">Homónimos o códigos no definidos</p>
          </div>
        </div>

        {/* Feedback de carga y notificaciones */}
        {uploadFeedback && (
          <div
            className={`p-4 rounded-xl text-xs sm:text-sm border flex flex-col gap-2.5 shadow-2xs ${
              uploadFeedback.type === 'error'
                ? 'bg-rose-50 border-rose-200 text-rose-900'
                : uploadFeedback.needsPublish
                ? 'bg-amber-50 border-amber-200 text-amber-950'
                : 'bg-emerald-50 border-emerald-200 text-emerald-900'
            }`}
          >
            <div className="flex flex-col sm:flex-row sm:items-start justify-between gap-3">
              <div className="flex items-center gap-2">
                {uploadFeedback.type === 'error' ? (
                  <AlertTriangle className="w-5 h-5 text-rose-600 shrink-0" />
                ) : uploadFeedback.needsPublish ? (
                  <AlertTriangle className="w-5 h-5 text-amber-600 shrink-0" />
                ) : (
                  <CheckCircle2 className="w-5 h-5 text-emerald-600 shrink-0" />
                )}
                <span className="font-medium">{uploadFeedback.message}</span>
              </div>
              <div className="flex flex-wrap items-center gap-2 shrink-0">
                {uploadFeedback.type === 'success' && uploadFeedback.needsPublish && (
                  <button
                    type="button"
                    disabled={isPublishing}
                    onClick={async () => {
                      try {
                        if (!googleUser) {
                          const res = await loginWithGoogle();
                          if (!res) return;
                        }
                        const meta = await publishToCloud();
                        setUploadFeedback({
                          type: 'success',
                          message: `¡Publicado en la nube! ${meta.totalCollaborators} colaboradores y ${meta.totalShifts} turnos ya están activos para Link y QR.`,
                          showShareBtn: true,
                          needsPublish: false
                        });
                      } catch (err: any) {
                        setUploadFeedback({
                          type: 'error',
                          message: formatCloudPermissionError(err)
                        });
                      }
                    }}
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 bg-red-600 hover:bg-red-700 text-white text-xs font-bold rounded-lg transition-colors cursor-pointer disabled:opacity-50"
                  >
                    <CloudUpload className="w-3.5 h-3.5" />
                    <span>{isPublishing ? 'Publicando...' : !googleUser ? 'Conectar Google y Publicar' : 'Publicar Ahora'}</span>
                  </button>
                )}
                {uploadFeedback.type === 'success' && uploadFeedback.showShareBtn && (
                  <button
                    type="button"
                    onClick={() => setIsShareModalOpen(true)}
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 bg-neutral-900 hover:bg-neutral-800 text-white text-xs font-bold rounded-lg transition-colors cursor-pointer"
                  >
                    <QrCode className="w-3.5 h-3.5 text-red-400" />
                    <span>Compartir Link / QR</span>
                  </button>
                )}
                <button onClick={() => setUploadFeedback(null)} className="text-slate-400 hover:text-slate-600 cursor-pointer">
                  <X className="w-4 h-4" />
                </button>
              </div>
            </div>
            {uploadFeedback.warnings && uploadFeedback.warnings.length > 0 && (
              <div className="bg-amber-50 border border-amber-200 rounded-lg px-3 py-2 text-xs text-amber-900 flex flex-col sm:flex-row sm:items-center justify-between gap-2">
                <div className="space-y-0.5">
                  {uploadFeedback.warnings.map((w, idx) => (
                    <p key={idx} className="flex items-start gap-1.5">
                      <AlertTriangle className="w-3.5 h-3.5 text-amber-600 shrink-0 mt-0.5" />
                      <span>{w}</span>
                    </p>
                  ))}
                </div>
                {uploadFeedback.warnings.some((w) => /capacit|nota/i.test(w)) && (
                  <button
                    type="button"
                    onClick={() => setActiveTab('trainings')}
                    className="text-amber-900 font-bold underline hover:text-amber-700 shrink-0 cursor-pointer text-left"
                  >
                    Revisar Capacitaciones &rarr;
                  </button>
                )}
              </div>
            )}
          </div>
        )}

        {/* Contenedor Principal de la Consola con Pestañas */}
        <div className="bg-white rounded-2xl border border-slate-200 shadow-sm overflow-hidden flex flex-col">
          {/* Barra de pestañas de administración */}
          <div className="flex items-center gap-1 px-4 sm:px-6 pt-3 border-b border-neutral-200 bg-neutral-50 overflow-x-auto">
            <button
              onClick={() => setActiveTab('drive')}
              className={`px-3.5 py-2.5 text-xs font-semibold rounded-t-xl transition-colors border-b-2 whitespace-nowrap flex items-center gap-1.5 cursor-pointer ${
                activeTab === 'drive'
                  ? 'border-red-600 text-red-600 bg-white font-bold shadow-2xs'
                  : 'border-transparent text-neutral-600 hover:text-neutral-950'
              }`}
            >
              <FolderOpen className="w-3.5 h-3.5 text-red-600" />
              <span>Google Drive (Nube)</span>
              {googleUser && <span className="w-2 h-2 rounded-full bg-emerald-500" />}
            </button>

            <button
              onClick={() => setActiveTab('upload')}
              className={`px-3.5 py-2.5 text-xs font-semibold rounded-t-xl transition-colors border-b-2 whitespace-nowrap flex items-center gap-1.5 cursor-pointer ${
                activeTab === 'upload'
                  ? 'border-red-600 text-red-600 bg-white font-bold shadow-2xs'
                  : 'border-transparent text-neutral-600 hover:text-neutral-950'
              }`}
            >
              <Upload className="w-3.5 h-3.5 text-red-600" />
              <span>Subir Archivo Local (.xlsx)</span>
            </button>

            <button
              onClick={() => setActiveTab('paste')}
              className={`px-3.5 py-2.5 text-xs font-semibold rounded-t-xl transition-colors border-b-2 whitespace-nowrap flex items-center gap-1.5 cursor-pointer ${
                activeTab === 'paste'
                  ? 'border-red-600 text-red-600 bg-white font-bold shadow-2xs'
                  : 'border-transparent text-neutral-600 hover:text-neutral-950'
              }`}
            >
              <Sparkles className="w-3.5 h-3.5 text-red-600" />
              <span>Pegar Celdas (Ctrl+V)</span>
            </button>

            <button
              onClick={() => setActiveTab('equivalences')}
              className={`px-3.5 py-2.5 text-xs font-semibold rounded-t-xl transition-colors border-b-2 whitespace-nowrap flex items-center gap-1.5 cursor-pointer ${
                activeTab === 'equivalences'
                  ? 'border-red-600 text-red-600 bg-white font-bold shadow-2xs'
                  : 'border-transparent text-neutral-600 hover:text-neutral-950'
              }`}
            >
              <Clock className="w-3.5 h-3.5 text-red-600" />
              <span>Tabla de Equivalencias ({equivalences.length})</span>
            </button>

            <button
              onClick={() => setActiveTab('collaborators')}
              className={`px-3.5 py-2.5 text-xs font-semibold rounded-t-xl transition-colors border-b-2 whitespace-nowrap flex items-center gap-1.5 cursor-pointer ${
                activeTab === 'collaborators'
                  ? 'border-red-600 text-red-600 bg-white font-bold shadow-2xs'
                  : 'border-transparent text-neutral-600 hover:text-neutral-950'
              }`}
            >
              <Users className="w-3.5 h-3.5 text-red-600" />
              <span>Censo de Personal ({collaborators.length})</span>
            </button>

            <button
              onClick={() => setActiveTab('trainings')}
              className={`px-3.5 py-2.5 text-xs font-semibold rounded-t-xl transition-colors border-b-2 whitespace-nowrap flex items-center gap-1.5 cursor-pointer ${
                activeTab === 'trainings'
                  ? 'border-red-600 text-red-600 bg-white font-bold shadow-2xs'
                  : 'border-transparent text-neutral-600 hover:text-neutral-950'
              }`}
            >
              <GraduationCap className="w-3.5 h-3.5 text-red-600" />
              <span>Capacitaciones ({trainingNotes.length})</span>
            </button>

            <button
              onClick={() => setActiveTab('bosses')}
              className={`px-3.5 py-2.5 text-xs font-semibold rounded-t-xl transition-colors border-b-2 whitespace-nowrap flex items-center gap-1.5 cursor-pointer ${
                activeTab === 'bosses'
                  ? 'border-red-600 text-red-600 bg-white font-bold shadow-2xs'
                  : 'border-transparent text-neutral-600 hover:text-neutral-950'
              }`}
            >
              <UserCheck className="w-3.5 h-3.5 text-red-600" />
              <span>Jefes Asignados ({uniqueBosses.length})</span>
            </button>

            <button
              onClick={() => setActiveTab('admins')}
              className={`px-3.5 py-2.5 text-xs font-semibold rounded-t-xl transition-colors border-b-2 whitespace-nowrap flex items-center gap-1.5 cursor-pointer ${
                activeTab === 'admins'
                  ? 'border-red-600 text-red-600 bg-white font-bold shadow-2xs'
                  : 'border-transparent text-neutral-600 hover:text-neutral-950'
              }`}
            >
              <ShieldCheck className="w-3.5 h-3.5 text-red-600" />
              <span>Administradores</span>
            </button>

            <button
              onClick={() => setActiveTab('alerts')}
              className={`px-3.5 py-2.5 text-xs font-semibold rounded-t-xl transition-colors border-b-2 whitespace-nowrap flex items-center gap-1.5 cursor-pointer ${
                activeTab === 'alerts'
                  ? 'border-red-600 text-red-600 bg-white font-bold shadow-2xs'
                  : 'border-transparent text-neutral-600 hover:text-neutral-950'
              }`}
            >
              <ShieldAlert className="w-3.5 h-3.5 text-red-600" />
              <span>Alertas y Homónimos</span>
              {alerts.length > 0 && (
                <span className={`text-[10px] font-bold px-1.5 py-0.2 rounded-full ${ambiguityAlerts.length > 0 ? 'bg-red-100 text-red-700' : 'bg-neutral-200 text-neutral-700'}`}>
                  {alerts.length}
                </span>
              )}
            </button>

            <button
              onClick={() => setActiveTab('email')}
              className={`px-3.5 py-2.5 text-xs font-semibold rounded-t-xl transition-colors border-b-2 whitespace-nowrap flex items-center gap-1.5 cursor-pointer ${
                activeTab === 'email'
                  ? 'border-red-600 text-red-600 bg-white font-bold shadow-2xs'
                  : 'border-transparent text-neutral-600 hover:text-neutral-950'
              }`}
            >
              <Mail className="w-3.5 h-3.5 text-neutral-500" />
              <span>Buzón Gmail</span>
            </button>
          </div>

          {/* Cuerpo de la Pestaña Activa */}
          <div className="p-6 space-y-6">
            {/* Input oculto compartido para cargar la hoja Tabla de Equivalencias desde Tab 2 o Tab 4 */}
            <input
              ref={equivsInputRef}
              type="file"
              accept=".xlsx,.xls,.csv"
              onChange={handleEquivalencesUpload}
              className="hidden"
              id="admin-equivs-upload"
            />
            {/* TAB 1: GOOGLE DRIVE */}
            {activeTab === 'drive' && (
              <div className="space-y-6">
                <div className="bg-neutral-50 border border-neutral-200 rounded-xl p-5 space-y-4">
                  <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-4">
                    <div className="space-y-1">
                      <h3 className="text-sm font-bold text-neutral-950 flex items-center gap-2">
                        <FolderOpen className="w-4 h-4 text-red-600" />
                        <span>Sincronización con Google Drive (Nube)</span>
                      </h3>
                      <p className="text-xs text-slate-600">
                        Lee automáticamente los archivos de Personal y Programación que cargues en tu Google Drive corporativo.
                      </p>
                    </div>

                    <div>
                      {!googleUser ? (
                        <button
                          type="button"
                          onClick={handleGoogleLogin}
                          disabled={isLoading}
                          className="inline-flex items-center gap-2.5 px-4 py-2.5 bg-white border border-slate-300 hover:border-slate-400 hover:bg-slate-50 text-slate-700 text-xs font-semibold rounded-xl shadow-2xs transition-all active:scale-[0.98]"
                        >
                          <svg className="w-4 h-4" viewBox="0 0 48 48">
                            <path fill="#EA4335" d="M24 9.5c3.54 0 6.71 1.22 9.21 3.6l6.85-6.85C35.9 2.38 30.47 0 24 0 14.62 0 6.51 5.38 2.56 13.22l7.98 6.19C12.43 13.72 17.74 9.5 24 9.5z"></path>
                            <path fill="#4285F4" d="M46.98 24.55c0-1.57-.15-3.09-.38-4.55H24v9.02h12.94c-.58 2.96-2.26 5.48-4.78 7.18l7.73 6c4.51-4.18 7.09-10.36 7.09-17.65z"></path>
                            <path fill="#FBBC05" d="M10.53 28.59c-.48-1.45-.76-2.99-.76-4.59s.27-3.14.76-4.59l-7.98-6.19C.92 16.46 0 20.12 0 24c0 3.88.92 7.54 2.56 10.78l7.97-6.19z"></path>
                            <path fill="#34A853" d="M24 48c6.48 0 11.93-2.13 15.89-5.81l-7.73-6c-2.15 1.45-4.92 2.3-8.16 2.3-6.26 0-11.57-4.22-13.47-9.91l-7.98 6.19C6.51 42.62 14.62 48 24 48z"></path>
                            <path fill="none" d="M0 0h48v48H0z"></path>
                          </svg>
                          <span>Conectar Google Drive</span>
                        </button>
                      ) : (
                        <div className="flex items-center gap-3">
                          <div className="text-right text-xs">
                            <span className="font-bold text-slate-800 block truncate max-w-[200px]">
                              {googleUser.displayName || googleUser.email}
                            </span>
                            <span className="text-emerald-600 font-semibold flex items-center justify-end gap-1">
                              <span className="w-1.5 h-1.5 rounded-full bg-emerald-500" />
                              {googleToken ? 'Google y Drive Conectados' : 'Cuenta Google Activa'}
                            </span>
                          </div>
                          {!googleToken && (
                            <button
                              type="button"
                              onClick={handleGoogleLogin}
                              disabled={isLoading}
                              className="px-3 py-1.5 text-xs font-semibold text-red-700 bg-red-50 hover:bg-red-100 border border-red-200 rounded-lg cursor-pointer"
                            >
                              Listar Drive
                            </button>
                          )}
                          <button
                            type="button"
                            onClick={logoutFromGoogle}
                            title="Desconectar cuenta Google"
                            className="p-2 text-slate-400 hover:text-slate-600 rounded-lg hover:bg-slate-200"
                          >
                            <LogOut className="w-4 h-4" />
                          </button>
                        </div>
                      )}
                    </div>
                  </div>

                  {driveScanError && (
                    <div className="p-3 bg-amber-50 border border-amber-200 rounded-xl text-xs text-amber-900 flex items-start gap-2">
                      <Info className="w-4 h-4 text-amber-600 shrink-0 mt-0.5" />
                      <div className="space-y-1">
                        <p className="font-semibold">{driveScanError}</p>
                        <p className="text-[11px] text-amber-800">
                          Puedes pegar directamente el enlace compartido de Google Drive a continuación sin necesidad de iniciar sesión.
                        </p>
                      </div>
                    </div>
                  )}

                  {/* Campo de Importación por Enlace directo de Google Drive */}
                  <div className="pt-4 border-t border-slate-200">
                    <label className="block text-xs font-bold text-slate-800 mb-1">
                      Pegar enlace directo de Google Drive o Google Sheets:
                    </label>
                    <p className="text-[11px] text-slate-500 mb-2">
                      Copia el enlace compartido de tu archivo (ej: https://docs.google.com/spreadsheets/d/... o https://drive.google.com/file/d/...)
                    </p>

                    <div className="flex flex-col sm:flex-row items-stretch gap-2">
                      <input
                        type="url"
                        value={driveLinkInput}
                        onChange={(e) => setDriveLinkInput(e.target.value)}
                        placeholder="https://docs.google.com/spreadsheets/d/1BxiMVs0XRA5.../edit"
                        className="flex-1 text-xs p-2.5 bg-white border border-neutral-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-red-600 font-mono-numbers"
                      />

                      <div className="flex flex-wrap items-center gap-1.5 shrink-0">
                        <button
                          type="button"
                          disabled={isImportingUrl || !driveLinkInput.trim()}
                          onClick={() => handleImportByUrl('universal')}
                          className="px-3.5 py-2 text-xs font-bold text-white bg-red-600 hover:bg-red-700 rounded-lg transition-colors shadow-2xs disabled:opacity-50 flex items-center gap-1.5 cursor-pointer"
                        >
                          <Sparkles className="w-3.5 h-3.5" />
                          <span>{isImportingUrl ? 'Descargando...' : 'Carga Automática'}</span>
                        </button>

                        <button
                          type="button"
                          disabled={isImportingUrl || !driveLinkInput.trim()}
                          onClick={() => handleImportByUrl('maestro')}
                          className="px-3 py-2 text-xs font-semibold text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-lg transition-colors shadow-2xs disabled:opacity-50"
                        >
                          Solo Personal
                        </button>

                        <button
                          type="button"
                          disabled={isImportingUrl || !driveLinkInput.trim()}
                          onClick={() => handleImportByUrl('programacion')}
                          className="px-3 py-2 text-xs font-semibold text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-lg transition-colors shadow-2xs disabled:opacity-50"
                        >
                          Solo Turnos
                        </button>
                      </div>
                    </div>
                  </div>
                </div>

                {/* Listado de archivos encontrados en Google Drive */}
                {googleUser && (
                  <div className="space-y-4">
                    <div className="flex items-center justify-between">
                      <div>
                        <h4 className="text-xs font-bold text-slate-900 uppercase tracking-wider">
                          Archivos Encontrados en tu Google Drive ({driveFiles.length})
                        </h4>
                        <p className="text-xs text-slate-500">
                          Selecciona el archivo para importar su contenido a la base de datos
                        </p>
                      </div>

                      <button
                        type="button"
                        onClick={handleScanDrive}
                        disabled={isScanningDrive}
                        className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-neutral-700 bg-white border border-neutral-300 rounded-lg hover:bg-neutral-50 transition-colors shadow-2xs cursor-pointer"
                      >
                        <RefreshCw className={`w-3.5 h-3.5 ${isScanningDrive ? 'animate-spin text-red-600' : 'text-neutral-500'}`} />
                        <span>{isScanningDrive ? 'Buscando...' : 'Actualizar Lista de Drive'}</span>
                      </button>
                    </div>

                    {isScanningDrive ? (
                      <div className="p-8 text-center bg-neutral-50 rounded-xl border border-neutral-200">
                        <RefreshCw className="w-6 h-6 animate-spin text-red-600 mx-auto mb-2" />
                        <p className="text-xs font-medium text-neutral-600">Buscando hojas de cálculo en tu Google Drive...</p>
                      </div>
                    ) : driveFiles.length === 0 ? (
                      <div className="p-8 text-center bg-neutral-50 rounded-xl border border-neutral-200 space-y-2">
                        <FileSpreadsheet className="w-8 h-8 text-neutral-400 mx-auto" />
                        <p className="text-xs font-medium text-neutral-700">No se listaron archivos aún.</p>
                        <p className="text-xs text-neutral-500">Haz clic en "Actualizar Lista de Drive" para consultar los archivos subidos.</p>
                      </div>
                    ) : (
                      <div className="divide-y divide-neutral-100 border border-neutral-200 rounded-xl overflow-hidden bg-white shadow-2xs">
                        {driveFiles.map((file) => {
                          const isProcessing = importingFileId === file.id;
                          const isSheets = file.mimeType.includes('spreadsheet');

                          return (
                            <div
                              key={file.id}
                              className="p-4 flex flex-col sm:flex-row sm:items-center justify-between gap-3 hover:bg-neutral-50/80 transition-colors"
                            >
                              <div className="flex items-start gap-3">
                                <div className="w-9 h-9 rounded-lg bg-emerald-50 text-emerald-600 flex items-center justify-center shrink-0 mt-0.5">
                                  <FileSpreadsheet className="w-5 h-5" />
                                </div>
                                <div>
                                  <div className="flex items-center gap-2">
                                    <span className="text-sm font-semibold text-neutral-900">
                                      {file.name}
                                    </span>
                                    {file.suggestedType === 'maestro' && (
                                      <span className="text-[10px] font-bold bg-red-50 text-red-700 px-2 py-0.5 rounded">
                                        Detectado: Personal
                                      </span>
                                    )}
                                    {file.suggestedType === 'programacion' && (
                                      <span className="text-[10px] font-bold bg-neutral-100 text-neutral-700 px-2 py-0.5 rounded">
                                        Detectado: Turnos
                                      </span>
                                    )}
                                  </div>
                                  <div className="flex items-center gap-3 text-xs text-neutral-500 mt-1">
                                    <span>{isSheets ? 'Google Sheets' : 'Excel .xlsx'}</span>
                                    {file.modifiedTime && (
                                      <>
                                        <span>·</span>
                                        <span>Modificado: {new Date(file.modifiedTime).toLocaleDateString('es-ES')}</span>
                                      </>
                                    )}
                                  </div>
                                </div>
                              </div>

                              <div className="flex flex-wrap items-center gap-1.5 shrink-0 self-end sm:self-auto">
                                <button
                                  type="button"
                                  disabled={isProcessing || isLoading}
                                  onClick={() => handleImportDriveItem(file, 'universal')}
                                  className="px-3 py-1.5 text-xs font-bold text-white bg-red-600 hover:bg-red-700 rounded-lg transition-colors shadow-2xs disabled:opacity-50 flex items-center gap-1 cursor-pointer"
                                >
                                  <Sparkles className="w-3 h-3" />
                                  <span>{isProcessing ? 'Cargando...' : 'Cargar Todo'}</span>
                                </button>
                                <button
                                  type="button"
                                  disabled={isProcessing || isLoading}
                                  onClick={() => handleImportDriveItem(file, 'maestro')}
                                  className="px-2.5 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-lg transition-colors shadow-2xs disabled:opacity-50"
                                >
                                  Personal
                                </button>
                                <button
                                  type="button"
                                  disabled={isProcessing || isLoading}
                                  onClick={() => handleImportDriveItem(file, 'programacion')}
                                  className="px-2.5 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-lg transition-colors shadow-2xs disabled:opacity-50"
                                >
                                  Turnos
                                </button>
                              </div>
                            </div>
                          );
                        })}
                      </div>
                    )}
                  </div>
                )}
              </div>
            )}

            {/* TAB 2: SUBIR ARCHIVOS LOCALES */}
            {activeTab === 'upload' && (
              <div className="space-y-6">
                {/* Sección Destacada: Carga Inteligente Universal */}
                <div className="bg-red-50/60 border border-red-200 rounded-xl p-5 shadow-2xs">
                  <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3 mb-2">
                    <div>
                      <h3 className="text-sm font-bold text-neutral-950 flex items-center gap-2">
                        <Sparkles className="w-4 h-4 text-red-600" />
                        <span>CARGA INTELIGENTE UNIVERSAL (RECOMENDADO)</span>
                      </h3>
                      <p className="text-xs text-neutral-700 mt-1 leading-relaxed">
                        Sube aquí tu archivo Excel (.xlsx o .xls). El sistema analiza sus hojas (incluyendo <strong>&ldquo;Tabla de equivalencias&rdquo;</strong> y <strong>&ldquo;Notas adicionales&rdquo;</strong> de capacitaciones), extrae el personal y cruza todo automáticamente.
                      </p>
                    </div>
                  </div>

                  <div className="flex flex-wrap items-center gap-3 mt-3">
                    <input
                      ref={universalInputRef}
                      type="file"
                      accept=".xlsx,.xls,.csv"
                      onChange={handleUniversalUpload}
                      className="hidden"
                      id="admin-universal-upload"
                    />
                    <label
                      htmlFor="admin-universal-upload"
                      className={`inline-flex items-center gap-2 px-4 py-2.5 bg-red-600 hover:bg-red-700 text-white text-xs font-bold rounded-lg cursor-pointer transition-all shadow-md shadow-red-600/15 ${isLoading ? 'opacity-60 pointer-events-none' : ''}`}
                    >
                      <Upload className="w-4 h-4 text-white" />
                      <span>{isLoading ? 'Leyendo hojas e imágenes...' : 'Seleccionar Archivo Excel Completo (.xlsx / .xls)'}</span>
                    </label>
                    <span className="text-xs text-neutral-600 font-medium">
                      {isLoading
                        ? 'Analizando tablas, programación y notas adicionales...'
                        : 'Auto-detecta tablas, cuadrícula de días, códigos y notas en pestañas'}
                    </span>
                  </div>
                </div>

                <div className="flex items-center gap-2 pt-2">
                  <div className="h-px bg-neutral-200 flex-1" />
                  <span className="text-[11px] font-bold text-neutral-500 uppercase tracking-wider">O CARGAR POR ARCHIVOS SEPARADOS</span>
                  <div className="h-px bg-neutral-200 flex-1" />
                </div>

                {/* Archivo 1: Maestro de Colaboradores */}
                <div className="bg-neutral-50 border border-neutral-200 rounded-xl p-5">
                  <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3 mb-3">
                    <div>
                      <h4 className="text-sm font-bold text-neutral-900 flex items-center gap-1.5">
                        <span className="w-5 h-5 rounded-full bg-red-600 text-white text-xs flex items-center justify-center font-bold">1</span>
                        ARCHIVO 1: MAESTRO DE COLABORADORES
                      </h4>
                      <p className="text-xs text-neutral-600 mt-1">
                        Contiene: <strong>Cédula</strong> y <strong>Nombre completo</strong>.
                      </p>
                    </div>
                    <button
                      type="button"
                      onClick={() => downloadExcelTemplate('maestro')}
                      className="inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-semibold text-neutral-700 bg-white border border-neutral-300 rounded-lg hover:bg-neutral-50 transition-colors shadow-2xs cursor-pointer"
                    >
                      <Download className="w-3.5 h-3.5 text-neutral-500" />
                      <span>Descargar Plantilla Oficial</span>
                    </button>
                  </div>

                  <div className="flex items-center gap-3 mt-4">
                    <input
                      ref={masterInputRef}
                      type="file"
                      accept=".xlsx,.xls,.csv"
                      onChange={handleMasterUpload}
                      className="hidden"
                      id="admin-master-upload"
                    />
                    <label
                      htmlFor="admin-master-upload"
                      className="inline-flex items-center gap-2 px-4 py-2.5 bg-white border border-neutral-300 hover:border-red-500 hover:bg-red-50/30 text-neutral-800 text-xs font-semibold rounded-lg cursor-pointer transition-all shadow-2xs"
                    >
                      <Upload className="w-4 h-4 text-red-600" />
                      <span>Cargar Archivo de Personal (.xlsx)</span>
                    </label>
                    <span className="text-xs text-neutral-500">
                      Actualmente: <strong>{collaborators.length}</strong> colaboradores registrados
                    </span>
                  </div>
                </div>

                {/* Archivo 2: Programación con Tabla de Equivalencias Lateral */}
                <div className="bg-neutral-50 border border-neutral-200 rounded-xl p-5">
                  <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3 mb-3">
                    <div>
                      <h4 className="text-sm font-bold text-neutral-900 flex items-center gap-1.5">
                        <span className="w-5 h-5 rounded-full bg-red-600 text-white text-xs flex items-center justify-center font-bold">2</span>
                        ARCHIVO 2: PROGRAMACIÓN DE TURNOS + EQUIVALENCIAS LATERALES
                      </h4>
                      <p className="text-xs text-neutral-600 mt-1">
                        Contiene: <strong>Nombre, Cargo, Funciones, Fecha, Línea, Código</strong> y al <strong>lado derecho</strong> la <strong>Tabla de Equivalencias</strong>.
                      </p>
                    </div>
                    <button
                      type="button"
                      onClick={() => downloadExcelTemplate('programacion')}
                      className="inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-semibold text-neutral-700 bg-white border border-neutral-300 rounded-lg hover:bg-neutral-50 transition-colors shadow-2xs cursor-pointer"
                    >
                      <Download className="w-3.5 h-3.5 text-neutral-500" />
                      <span>Descargar Plantilla Oficial</span>
                    </button>
                  </div>

                  <div className="flex items-center gap-3 mt-4">
                    <input
                      ref={scheduleInputRef}
                      type="file"
                      accept=".xlsx,.xls"
                      onChange={handleScheduleUpload}
                      className="hidden"
                      id="admin-schedule-upload"
                    />
                    <label
                      htmlFor="admin-schedule-upload"
                      className="inline-flex items-center gap-2 px-4 py-2.5 bg-red-600 hover:bg-red-700 text-white text-xs font-semibold rounded-lg cursor-pointer transition-all shadow-md shadow-red-600/10"
                    >
                      <Upload className="w-4 h-4 text-white" />
                      <span>Cargar Programación Local (.xlsx)</span>
                    </label>
                    <span className="text-xs text-neutral-500">
                      Actualmente: <strong>{shifts.length}</strong> turnos · <strong>{equivalences.length}</strong> equivalencias
                    </span>
                  </div>
                </div>

                {/* Archivo 3: Hoja o Archivo de Tabla de Equivalencias */}
                <div className="bg-neutral-50 border border-neutral-200 rounded-xl p-5">
                  <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3 mb-3">
                    <div>
                      <h4 className="text-sm font-bold text-neutral-900 flex items-center gap-1.5">
                        <span className="w-5 h-5 rounded-full bg-red-600 text-white text-xs flex items-center justify-center font-bold">3</span>
                        TABLA DE EQUIVALENCIAS (HOJA SEPARADA O ARCHIVO INDEPENDIENTE)
                      </h4>
                      <p className="text-xs text-neutral-600 mt-1">
                        Lee exclusivamente la hoja <strong>"LEEME"</strong> (o "Tabla de equivalencias") de tu Excel y reemplaza los códigos cargados eliminando el resto.
                      </p>
                    </div>
                  </div>

                  <div className="flex flex-wrap items-center gap-3 mt-4">
                    <button
                      type="button"
                      onClick={() => equivsInputRef.current?.click()}
                      disabled={isLoading}
                      className="inline-flex items-center gap-2 px-4 py-2.5 bg-white border border-neutral-300 hover:border-red-500 hover:bg-red-50/30 text-neutral-800 text-xs font-semibold rounded-lg cursor-pointer transition-all shadow-2xs disabled:opacity-50"
                    >
                      <Clock className="w-4 h-4 text-red-600" />
                      <span>Cargar Hoja de Equivalencias (.xlsx)</span>
                    </button>
                    <span className="text-xs text-neutral-500">
                      Códigos configurados actualmente: <strong>{equivalences.length}</strong>
                    </span>
                  </div>
                </div>

                {/* Restablecer datos iniciales */}
                <div className="pt-2 flex items-center justify-between border-t border-neutral-100 text-xs text-neutral-500">
                  <span>¿Deseas restablecer la información de ejemplo de planta?</span>
                  <button
                    type="button"
                    onClick={resetToInitialDemoData}
                    className="px-3 py-1.5 text-xs font-semibold text-red-700 hover:bg-red-50 rounded-lg transition-colors border border-red-200 cursor-pointer"
                  >
                    Restablecer Datos de Planta
                  </button>
                </div>
              </div>
            )}

            {/* TAB 3: PEGAR CELDAS DE EXCEL */}
            {activeTab === 'paste' && (
              <div className="space-y-5">
                <div className="bg-red-50/60 border border-red-200 rounded-xl p-5 shadow-2xs space-y-2">
                  <h3 className="text-sm font-bold text-neutral-950 flex items-center gap-2">
                    <Sparkles className="w-4 h-4 text-red-600" />
                    <span>IMPORTAR PEGANDO CELDAS DE EXCEL O GOOGLE SHEETS</span>
                  </h3>
                  <p className="text-xs text-neutral-700 leading-relaxed">
                    Abre tu archivo en Excel o Google Sheets, selecciona las celdas con el ratón, presiona <strong>Ctrl+C</strong> (Copiar) y pégalas aquí con <strong>Ctrl+V</strong>. El sistema procesará automáticamente las filas, columnas de fechas y códigos de turno.
                  </p>
                </div>

                <div className="space-y-3">
                  <div className="flex items-center justify-between">
                    <label htmlFor="admin-paste-area" className="text-xs font-bold text-neutral-800 uppercase tracking-wider">
                      Pega aquí las celdas copiadas:
                    </label>
                    {pastedText && (
                      <button
                        type="button"
                        onClick={() => setPastedText('')}
                        className="text-xs text-neutral-500 hover:text-red-600 cursor-pointer"
                      >
                        Limpiar texto
                      </button>
                    )}
                  </div>

                  <textarea
                    id="admin-paste-area"
                    rows={9}
                    value={pastedText}
                    onChange={(e) => setPastedText(e.target.value)}
                    placeholder="Ejemplo: selecciona las celdas de tu Excel, presiona Ctrl+C y pégalas aquí con Ctrl+V..."
                    className="w-full text-xs font-mono p-3.5 bg-white border border-neutral-300 rounded-xl focus:outline-none focus:ring-2 focus:ring-red-600 leading-relaxed"
                  />

                  <div className="flex items-center justify-between">
                    <span className="text-[11px] text-neutral-500">
                      {pastedText ? `${pastedText.split('\n').length} filas detectadas` : 'Compatible con tablas y matrices de turnos'}
                    </span>

                    <button
                      type="button"
                      disabled={isImportingPaste || !pastedText.trim()}
                      onClick={handleImportPasted}
                      className="px-4 py-2.5 bg-red-600 hover:bg-red-700 disabled:opacity-50 text-white text-xs font-bold rounded-lg shadow-md shadow-red-600/15 flex items-center gap-2 transition-all active:scale-[0.98] cursor-pointer"
                    >
                      <Sparkles className="w-4 h-4" />
                      <span>{isImportingPaste ? 'Procesando datos...' : 'Cargar Celdas Pegadas'}</span>
                    </button>
                  </div>
                </div>
              </div>
            )}

            {/* TAB 4: TABLA DE EQUIVALENCIAS */}
            {activeTab === 'equivalences' && (
              <div className="space-y-4">
                <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
                  <div>
                    <h3 className="text-sm font-bold text-neutral-900">
                      Tabla de Equivalencias de Turnos ({equivalences.length})
                    </h3>
                    <p className="text-xs text-neutral-500">
                      Se actualiza exclusivamente con los códigos definidos en la hoja &ldquo;LEEME&rdquo; de tu Excel
                    </p>
                  </div>
                  <div className="flex flex-wrap items-center gap-2">
                    <button
                      type="button"
                      onClick={() => equivsInputRef.current?.click()}
                      disabled={isLoading}
                      className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-bold text-white bg-red-600 hover:bg-red-700 rounded-lg transition-colors shadow-2xs disabled:opacity-50 cursor-pointer"
                    >
                      <Upload className="w-3.5 h-3.5" />
                      <span>Cargar desde Excel (.xlsx)</span>
                    </button>
                    <button
                      type="button"
                      onClick={onOpenEquivalences}
                      className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-bold text-red-700 bg-red-50 hover:bg-red-100 rounded-lg transition-colors border border-red-200 cursor-pointer"
                    >
                      <Plus className="w-3.5 h-3.5" />
                      <span>Editar o Agregar Código</span>
                    </button>
                    {equivalences.length > 0 && (
                      <button
                        type="button"
                        onClick={async () => {
                          await clearEquivalences();
                          setUploadFeedback({
                            type: 'success',
                            message: 'Se limpió la tabla de equivalencias. Carga tu Excel con la hoja "LEEME" para importar únicamente los códigos oficiales.'
                          });
                        }}
                        disabled={isLoading}
                        className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-neutral-700 bg-white hover:bg-neutral-50 rounded-lg transition-colors border border-neutral-300 cursor-pointer disabled:opacity-50"
                      >
                        <RotateCcw className="w-3.5 h-3.5 text-neutral-600" />
                        <span>Limpiar / Restaurar</span>
                      </button>
                    )}
                  </div>
                </div>

                {equivalences.length === 0 ? (
                  <div className="bg-neutral-50 border border-neutral-200 rounded-xl p-8 text-center space-y-2">
                    <Clock className="w-7 h-7 text-red-500 mx-auto" />
                    <p className="text-xs font-bold text-neutral-900">
                      La tabla de equivalencias está vacía
                    </p>
                    <p className="text-[11px] text-neutral-600 max-w-md mx-auto">
                      Haz clic en &ldquo;Cargar desde Excel (.xlsx)&rdquo; o sube tu archivo completo para importar únicamente los turnos de la hoja &ldquo;LEEME&rdquo;.
                    </p>
                  </div>
                ) : (
                  <div className="border border-neutral-200 rounded-xl overflow-hidden shadow-2xs">
                    <table className="w-full text-left text-xs border-collapse">
                      <thead className="bg-neutral-100 text-neutral-700">
                        <tr>
                          <th className="py-2.5 px-3">Código</th>
                          <th className="py-2.5 px-3">Horario Real Asignado</th>
                          <th className="py-2.5 px-3">Descripción Oficial</th>
                          <th className="py-2.5 px-3">Categoría</th>
                          <th className="py-2.5 px-3 text-right">Eliminar</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-neutral-100">
                        {equivalences.map((eq) => (
                          <tr key={eq.codigo} className="hover:bg-red-50/30">
                            <td className="py-2 px-3 font-mono-numbers font-bold text-red-700">
                              {eq.codigo}
                            </td>
                            <td className="py-2 px-3 font-semibold text-neutral-900 font-mono-numbers">
                              {eq.horario}
                            </td>
                            <td className="py-2 px-3 text-neutral-700">
                              {eq.descripcion}
                            </td>
                            <td className="py-2 px-3 text-neutral-500 capitalize">
                              {eq.categoria || 'operativo'}
                            </td>
                            <td className="py-2 px-3 text-right">
                              <button
                                type="button"
                                onClick={() => deleteEquivalence(eq.codigo)}
                                title={`Eliminar ${eq.codigo}`}
                                className="p-1.5 text-neutral-400 hover:text-red-600 hover:bg-red-50 rounded-lg transition-colors cursor-pointer"
                              >
                                <Trash2 className="w-3.5 h-3.5" />
                              </button>
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                )}
              </div>
            )}

            {/* TAB 5: CENSO DE COLABORADORES */}
            {activeTab === 'collaborators' && (
              <div className="space-y-4">
                <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
                  <div>
                    <h3 className="text-sm font-bold text-neutral-900">
                      Censo de Personal ({collaborators.length})
                    </h3>
                    <p className="text-xs text-neutral-500">
                      Colaboradores cargados desde el Maestro con su estado de turnos asignados
                    </p>
                  </div>

                  <input
                    type="text"
                    value={colabSearch}
                    onChange={(e) => setColabSearch(e.target.value)}
                    placeholder="Buscar por cédula o nombre..."
                    className="text-xs p-2 bg-neutral-50 border border-neutral-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-red-600 max-w-xs"
                  />
                </div>

                <div className="border border-slate-200 rounded-xl overflow-hidden max-h-96 overflow-y-auto">
                  <table className="w-full text-left text-xs border-collapse">
                    <thead className="bg-slate-100 text-slate-700 sticky top-0">
                      <tr>
                        <th className="py-2.5 px-3">Cédula</th>
                        <th className="py-2.5 px-3">Nombre Completo</th>
                        <th className="py-2.5 px-3">Cargo Habitual</th>
                        <th className="py-2.5 px-3 text-center">Turnos Programados</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {filteredCollaborators.map((c) => {
                        const count = shifts.filter(s =>
                          (s.cedula && cedulasEqual(s.cedula, c.cedula)) ||
                          (!s.cedula && areNamesMatching(s.nombreColaborador, c.nombreCompleto).match)
                        ).length;

                        return (
                          <tr key={c.cedula} className="hover:bg-slate-50">
                            <td className="py-2 px-3 font-mono-numbers font-semibold text-slate-900">
                              {c.cedula}
                            </td>
                            <td className="py-2 px-3 text-slate-800 font-medium">
                              {c.nombreCompleto}
                            </td>
                            <td className="py-2 px-3 text-slate-500">
                              {c.cargoDefault || 'Operativo'}
                            </td>
                            <td className="py-2 px-3 text-center">
                              <span
                                className={`inline-block font-mono-numbers text-[11px] font-bold px-2 py-0.5 rounded-full ${
                                  count > 0 ? 'bg-emerald-100 text-emerald-800' : 'bg-amber-100 text-amber-800'
                                }`}
                              >
                                {count} {count === 1 ? 'turno' : 'turnos'}
                              </span>
                            </td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
              </div>
            )}

            {/* TAB 5B: CAPACITACIONES Y NOTAS ADICIONALES */}
            {activeTab === 'trainings' && (
              <div className="space-y-4">
                <div className="space-y-4">
                  <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2">
                    <div>
                      <h3 className="text-sm font-bold text-neutral-900">
                        Capacitaciones y Notas Adicionales ({trainingNotes.length})
                      </h3>
                      <p className="text-xs text-neutral-500">
                        Leídas desde la pestaña &ldquo;Notas adicionales&rdquo;. Turnos vinculados automáticamente: {shiftsWithNotesCount}.
                      </p>
                    </div>
                  </div>

                  {trainingNotes.length === 0 ? (
                    <div className="bg-neutral-50 border border-neutral-200 rounded-xl p-6 text-center space-y-1.5">
                      <Calendar className="w-7 h-7 text-red-500 mx-auto" />
                      <p className="text-xs font-bold text-neutral-900">
                        No se detectaron capacitaciones en &ldquo;Notas adicionales&rdquo;
                      </p>
                      <p className="text-[11px] text-neutral-600 max-w-md mx-auto">
                        Incluye la pestaña <strong>&ldquo;Notas adicionales&rdquo;</strong> en tu Excel con columnas como Fecha, Turno, Horario, Capacitación y Colaborador o Área.
                      </p>
                    </div>
                  ) : (
                    <div className="border border-neutral-200 rounded-xl overflow-hidden max-h-80 overflow-y-auto shadow-2xs">
                      <table className="w-full text-left text-xs border-collapse">
                        <thead className="bg-neutral-100 text-neutral-700 sticky top-0">
                          <tr>
                            <th className="py-2.5 px-3">Fecha</th>
                            <th className="py-2.5 px-3">Turno</th>
                            <th className="py-2.5 px-3">Horario</th>
                            <th className="py-2.5 px-3">Capacitación / Nota</th>
                            <th className="py-2.5 px-3">Aplica a</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-neutral-100 bg-white">
                          {trainingNotes.slice(0, 100).map((note, idx) => (
                            <tr key={`${note.fecha || 'nof'}-${note.codigoTurno || 'not'}-${idx}`} className="hover:bg-red-50/30">
                              <td className="py-2 px-3 font-mono-numbers font-semibold text-neutral-800 whitespace-nowrap">
                                {note.fecha || 'General'}
                              </td>
                              <td className="py-2 px-3 font-mono-numbers font-bold text-red-700 whitespace-nowrap">
                                {note.codigoTurno || 'Todos'}
                              </td>
                              <td className="py-2 px-3 font-mono-numbers text-neutral-700 whitespace-nowrap">
                                {note.horario || '—'}
                              </td>
                              <td className="py-2 px-3 text-neutral-900 font-medium">
                                {note.capacitacion}
                              </td>
                              <td className="py-2 px-3 text-neutral-600">
                                {note.nombrePersona || note.cedula || note.linea || 'Turno / Fecha coincidente'}
                              </td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  )}
                </div>
              </div>
            )}

            {/* TAB 5C: JEFES ASIGNADOS Y TELÉFONOS */}
            {activeTab === 'bosses' && (
              <div className="space-y-4">
                <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
                  <div>
                    <h3 className="text-sm font-bold text-neutral-900">
                      Jefes Asignados y Teléfonos de Novedades ({uniqueBosses.length})
                    </h3>
                    <p className="text-xs text-neutral-500">
                      Leídos desde las columnas <strong>JEFE ASIGNADO / TELÉFONO JEFE</strong> o desde las pestañas de coordinadores. Puedes completar o editar cualquier teléfono aquí.
                    </p>
                  </div>

                  <input
                    type="text"
                    value={bossSearch}
                    onChange={(e) => setBossSearch(e.target.value)}
                    placeholder="Buscar jefe, línea o teléfono..."
                    className="text-xs p-2 bg-neutral-50 border border-neutral-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-red-600 max-w-xs"
                  />
                </div>

                {filteredBosses.length === 0 ? (
                  <div className="bg-neutral-50 border border-neutral-200 rounded-xl p-8 text-center space-y-2">
                    <UserCheck className="w-8 h-8 text-red-500 mx-auto" />
                    <p className="text-xs font-bold text-neutral-900">
                      {uniqueBosses.length === 0
                        ? 'No hay jefes asignados registrados todavía'
                        : 'No hay jefes que coincidan con tu búsqueda'}
                    </p>
                    <p className="text-[11px] text-neutral-600 max-w-md mx-auto">
                      Incluye columnas &ldquo;JEFE ASIGNADO&rdquo; y &ldquo;TELEFONO JEFE&rdquo; en tu Excel de personal o programación, o una pestaña &ldquo;Jefes_Asignados&rdquo; / &ldquo;Programacion coordinadores&rdquo;.
                    </p>
                  </div>
                ) : (
                  <div className="border border-neutral-200 rounded-xl overflow-x-auto shadow-2xs">
                    <table className="w-full text-left text-xs border-collapse">
                      <thead className="bg-neutral-100 text-neutral-700">
                        <tr>
                          <th className="py-2.5 px-3.5">Jefe / Coordinador Asignado</th>
                          <th className="py-2.5 px-3.5">Teléfono de Contacto</th>
                          <th className="py-2.5 px-3.5">Líneas / Áreas</th>
                          <th className="py-2.5 px-3.5 text-center">Turnos Vinculados</th>
                          <th className="py-2.5 px-3.5 text-right">Acción</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-neutral-100 bg-white">
                        {filteredBosses.map((boss) => {
                          const isEditing = editingBossId === boss.id;
                          const displayPhoto = isEditing ? editingBossPhoto : boss.fotoUrl;
                          return (
                            <tr key={boss.id} className="hover:bg-red-50/30">
                              <td className="py-2.5 px-3.5">
                                <div className="flex items-center gap-2.5">
                                  {displayPhoto ? (
                                    <img
                                      src={displayPhoto}
                                      alt={`Foto de ${boss.nombre}`}
                                      className="w-9 h-9 rounded-full object-cover border border-neutral-200 bg-neutral-100 shrink-0"
                                    />
                                  ) : (
                                    <div
                                      className="w-9 h-9 rounded-full bg-red-50 border border-red-200 text-red-700 flex items-center justify-center font-bold text-xs shrink-0"
                                      aria-hidden="true"
                                    >
                                      {boss.nombre.slice(0, 2).toUpperCase()}
                                    </div>
                                  )}
                                  <div className="min-w-0">
                                    <span className="font-bold text-neutral-950 block">
                                      {boss.nombre}
                                    </span>
                                    {isEditing && (
                                      <label className="mt-1 inline-flex items-center gap-1 text-[11px] font-semibold text-red-700 hover:text-red-800 cursor-pointer">
                                        <Camera className="w-3 h-3" />
                                        <span>{editingBossPhoto ? 'Cambiar foto' : 'Subir foto'}</span>
                                        <input
                                          type="file"
                                          accept="image/*"
                                          className="hidden"
                                          onChange={async (e) => {
                                            const file = e.target.files?.[0];
                                            if (!file) return;
                                            try {
                                              const compressed = await compressImageFileToDataUrl(file);
                                              setEditingBossPhoto(compressed);
                                            } catch {
                                              // fallback: ignore unreadable file
                                            }
                                          }}
                                        />
                                      </label>
                                    )}
                                  </div>
                                </div>
                              </td>
                              <td className="py-2.5 px-3.5">
                                {isEditing ? (
                                  <input
                                    type="tel"
                                    value={editingBossPhone}
                                    onChange={(e) => setEditingBossPhone(e.target.value)}
                                    placeholder="Ej: 3107757254"
                                    className="text-xs px-2.5 py-1.5 bg-white border border-neutral-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-red-600 font-mono-numbers w-40"
                                  />
                                ) : boss.telefono ? (
                                  <span className="inline-flex items-center gap-1.5 font-mono-numbers font-semibold text-neutral-900">
                                    <Phone className="w-3.5 h-3.5 text-red-600" />
                                    <span>{boss.telefono}</span>
                                  </span>
                                ) : (
                                  <span className="text-amber-700 font-medium">Sin teléfono</span>
                                )}
                              </td>
                              <td className="py-2.5 px-3.5 text-neutral-600 max-w-xs">
                                {boss.areas.length > 0 ? boss.areas.join(' · ') : 'Todas las áreas'}
                              </td>
                              <td className="py-2.5 px-3.5 text-center">
                                <span className="inline-block font-mono-numbers text-[11px] font-bold px-2 py-0.5 rounded bg-neutral-100 text-neutral-800">
                                  {boss.turnosCount}
                                </span>
                              </td>
                              <td className="py-2.5 px-3.5 text-right whitespace-nowrap">
                                {isEditing ? (
                                  <div className="inline-flex items-center gap-1.5">
                                    <button
                                      type="button"
                                      onClick={() => {
                                        updateCoordinatorProfile(boss.id, {
                                          telefono: editingBossPhone,
                                          fotoUrl: editingBossPhoto
                                        });
                                        setEditingBossId(null);
                                        setEditingBossPhone('');
                                        setEditingBossPhoto('');
                                      }}
                                      className="px-2.5 py-1 bg-red-600 hover:bg-red-700 text-white font-bold rounded-md cursor-pointer"
                                    >
                                      Guardar
                                    </button>
                                    <button
                                      type="button"
                                      onClick={() => {
                                        setEditingBossId(null);
                                        setEditingBossPhone('');
                                        setEditingBossPhoto('');
                                      }}
                                      className="px-2.5 py-1 bg-neutral-100 hover:bg-neutral-200 text-neutral-700 font-semibold rounded-md cursor-pointer"
                                    >
                                      Cancelar
                                    </button>
                                  </div>
                                ) : (
                                  <button
                                    type="button"
                                    onClick={() => {
                                      setEditingBossId(boss.id);
                                      setEditingBossPhone(boss.telefono || '');
                                      setEditingBossPhoto(boss.fotoUrl || '');
                                    }}
                                    className="inline-flex items-center gap-1 px-2.5 py-1 text-neutral-700 hover:text-red-700 hover:bg-red-50 rounded-md font-semibold cursor-pointer transition-colors"
                                  >
                                    <Pencil className="w-3 h-3" />
                                    <span>{boss.telefono || boss.fotoUrl ? 'Editar' : 'Agregar datos'}</span>
                                  </button>
                                )}
                              </td>
                            </tr>
                          );
                        })}
                      </tbody>
                    </table>
                  </div>
                )}
              </div>
            )}

            {/* TAB 5D: ADMINISTRADORES AUTORIZADOS (MULTI-ADMIN) */}
            {activeTab === 'admins' && (
              <div className="space-y-5">
                <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
                  <div>
                    <h3 className="text-sm font-bold text-neutral-950 flex items-center gap-2">
                      <ShieldCheck className="w-4 h-4 text-red-600" />
                      <span>Administradores Autorizados en la Nube</span>
                    </h3>
                    <p className="text-xs text-neutral-500 mt-0.5">
                      Permite que otros coordinadores o administradores ingresen desde otros computadores o celulares y publiquen turnos en la nube con su propia cuenta Google.
                    </p>
                  </div>
                </div>

                {/* Cuenta principal y estado actual */}
                <div className="bg-neutral-50 border border-neutral-200 rounded-xl p-4 space-y-2 text-xs">
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <div>
                      <span className="text-neutral-500 font-semibold block">Administrador Principal (Propietario):</span>
                      <span className="font-mono font-bold text-neutral-950">{SUPER_ADMIN_EMAIL}</span>
                    </div>
                    {googleUser ? (
                      <div className="flex items-center gap-2">
                        <span
                          className={`inline-flex items-center gap-1.5 px-2.5 py-1 rounded-lg font-bold border ${
                            cloudAdminStatus?.isAdmin
                              ? 'bg-emerald-50 text-emerald-800 border-emerald-200'
                              : 'bg-amber-50 text-amber-800 border-amber-200'
                          }`}
                        >
                          {cloudAdminStatus?.isAdmin ? (
                            <>
                              <CheckCircle2 className="w-3.5 h-3.5" />
                              <span>Conectado y autorizado ({googleUser.email})</span>
                            </>
                          ) : (
                            <>
                              <AlertTriangle className="w-3.5 h-3.5" />
                              <span>Conectado sin permiso de publicación ({googleUser.email})</span>
                            </>
                          )}
                        </span>
                      </div>
                    ) : (
                      <button
                        type="button"
                        onClick={handleGoogleLogin}
                        disabled={isLoading}
                        className="inline-flex items-center gap-2 px-3.5 py-2 bg-red-600 hover:bg-red-700 text-white font-bold rounded-lg transition-colors cursor-pointer"
                      >
                        <span>Conectar Google para gestionar permisos</span>
                      </button>
                    )}
                  </div>
                </div>

                {!cloudAdminStatus?.isSuperAdmin ? (
                  <div className="bg-amber-50 border border-amber-200 rounded-xl p-4 text-xs text-amber-950 space-y-1.5">
                    <p className="font-bold">
                      {googleUser
                        ? `Solo la cuenta principal (${SUPER_ADMIN_EMAIL}) puede agregar o quitar administradores.`
                        : `Inicia sesión con ${SUPER_ADMIN_EMAIL} para administrar la lista de correos autorizados.`}
                    </p>
                    <p className="text-amber-900/90 leading-relaxed">
                      Si eres otro administrador abriendo esta app desde otro equipo: pídele a <strong>{SUPER_ADMIN_EMAIL}</strong> que agregue tu correo Google aquí y asegúrate de abrir el enlace público generado con <strong>Publish / Share &rarr; Anyone with the link</strong>.
                    </p>
                  </div>
                ) : (
                  <div className="space-y-4">
                    <form onSubmit={handleAddAuthorizedAdmin} className="bg-white border border-neutral-200 rounded-xl p-4 space-y-3">
                      <label htmlFor="new-admin-email" className="text-xs font-bold text-neutral-900 block">
                        Autorizar un nuevo correo Google de administrador:
                      </label>
                      <div className="flex flex-col sm:flex-row items-stretch gap-2">
                        <input
                          id="new-admin-email"
                          type="email"
                          required
                          value={newAdminEmailInput}
                          onChange={(e) => setNewAdminEmailInput(e.target.value)}
                          placeholder="ejemplo.coordinador@gmail.com"
                          className="flex-1 text-xs p-2.5 bg-neutral-50 border border-neutral-300 rounded-lg focus:bg-white focus:outline-none focus:ring-2 focus:ring-red-600 font-mono"
                        />
                        <button
                          type="submit"
                          disabled={isSavingAdmin || !newAdminEmailInput.trim()}
                          className="inline-flex items-center justify-center gap-1.5 px-4 py-2.5 bg-red-600 hover:bg-red-700 text-white text-xs font-bold rounded-lg transition-colors cursor-pointer disabled:opacity-50"
                        >
                          <Plus className="w-3.5 h-3.5" />
                          <span>{isSavingAdmin ? 'Autorizando...' : 'Autorizar Correo'}</span>
                        </button>
                      </div>
                    </form>

                    {adminManageError && (
                      <div className="p-3 rounded-xl bg-red-50 border border-red-200 text-xs text-red-900 font-medium">
                        {adminManageError}
                      </div>
                    )}

                    {adminManageSuccess && (
                      <div className="p-3 rounded-xl bg-emerald-50 border border-emerald-200 text-xs text-emerald-900 font-semibold">
                        {adminManageSuccess}
                      </div>
                    )}

                    <div className="border border-neutral-200 rounded-xl overflow-hidden bg-white">
                      <div className="px-4 py-2.5 bg-neutral-100 border-b border-neutral-200 flex items-center justify-between">
                        <span className="text-xs font-bold text-neutral-800">
                          Correos adicionales autorizados ({authorizedAdmins.length})
                        </span>
                        <button
                          type="button"
                          onClick={loadAuthorizedAdmins}
                          disabled={isLoadingAdmins}
                          className="inline-flex items-center gap-1 text-[11px] font-semibold text-neutral-600 hover:text-red-700 cursor-pointer"
                        >
                          <RefreshCw className={`w-3 h-3 ${isLoadingAdmins ? 'animate-spin' : ''}`} />
                          <span>Actualizar</span>
                        </button>
                      </div>

                      {isLoadingAdmins ? (
                        <div className="p-6 text-center text-xs text-neutral-500">
                          Cargando administradores autorizados...
                        </div>
                      ) : authorizedAdmins.length === 0 ? (
                        <div className="p-6 text-center text-xs text-neutral-500">
                          Aún no hay correos adicionales autorizados. Agrega arriba el correo Google de cualquier otro coordinador o administrador.
                        </div>
                      ) : (
                        <ul className="divide-y divide-neutral-100">
                          {authorizedAdmins.map((entry) => (
                            <li key={entry.email} className="px-4 py-3 flex items-center justify-between gap-3 text-xs">
                              <div className="min-w-0">
                                <p className="font-mono font-bold text-neutral-900 truncate">{entry.email}</p>
                                <p className="text-[11px] text-neutral-500">
                                  Autorizado para cargar archivos y publicar turnos
                                </p>
                              </div>
                              <button
                                type="button"
                                onClick={() => handleRemoveAuthorizedAdmin(entry.email)}
                                aria-label={`Revocar acceso de ${entry.email}`}
                                className="inline-flex items-center gap-1 px-2.5 py-1.5 text-red-700 hover:bg-red-50 border border-red-200 rounded-lg font-semibold cursor-pointer shrink-0"
                              >
                                <Trash2 className="w-3.5 h-3.5" />
                                <span>Revocar</span>
                              </button>
                            </li>
                          ))}
                        </ul>
                      )}
                    </div>
                  </div>
                )}
              </div>
            )}

            {/* TAB 6: ALERTAS Y AUDITORÍA */}
            {activeTab === 'alerts' && (
              <div className="space-y-4">
                <div className="flex items-center justify-between">
                  <div>
                    <h3 className="text-sm font-bold text-slate-900">
                      Alertas del Sistema y Detección de Conflictos
                    </h3>
                    <p className="text-xs text-slate-500">
                      Control de homónimos, nombres ambiguos y códigos no definidos en equivalencias
                    </p>
                  </div>
                  {alerts.length > 0 && (
                    <button
                      onClick={clearAllAlerts}
                      className="text-xs text-slate-500 hover:text-rose-600 font-medium"
                    >
                      Limpiar todas
                    </button>
                  )}
                </div>

                {ambiguityAlerts.length > 0 && (
                  <div className="space-y-2">
                    <h4 className="text-xs font-bold text-rose-800 uppercase tracking-wider flex items-center gap-1.5">
                      <ShieldAlert className="w-4 h-4 text-rose-600" />
                      <span>Conflictos Críticos de Ambigüedad (Bloqueo Preventivo)</span>
                    </h4>
                    {ambiguityAlerts.map((alert) => (
                      <div
                        key={alert.id}
                        className="bg-rose-50 border border-rose-200 rounded-xl p-4 text-xs text-rose-950 space-y-1 relative"
                      >
                        <button
                          onClick={() => dismissAlert(alert.id)}
                          className="absolute right-3 top-3 text-rose-400 hover:text-rose-700"
                        >
                          <X className="w-4 h-4" />
                        </button>
                        <p className="font-bold text-sm text-rose-900">{alert.titulo}</p>
                        <p className="leading-relaxed">{alert.mensaje}</p>
                        {alert.detalle && (
                          <p className="text-rose-700 italic mt-1 font-mono-numbers">{alert.detalle}</p>
                        )}
                      </div>
                    ))}
                  </div>
                )}

                {otherAlerts.length > 0 ? (
                  <div className="space-y-2">
                    <h4 className="text-xs font-bold text-slate-700 uppercase tracking-wider">
                      Avisos de Sincronización y Códigos
                    </h4>
                    {otherAlerts.map((alert) => (
                      <div
                        key={alert.id}
                        className="bg-slate-50 border border-slate-200 rounded-xl p-4 text-xs text-slate-800 space-y-1 relative"
                      >
                        <button
                          onClick={() => dismissAlert(alert.id)}
                          className="absolute right-3 top-3 text-slate-400 hover:text-slate-600"
                        >
                          <X className="w-4 h-4" />
                        </button>
                        <div className="flex items-center gap-1.5 font-bold text-neutral-900">
                          <Info className="w-4 h-4 text-red-600" />
                          <span>{alert.titulo}</span>
                        </div>
                        <p className="text-neutral-600 leading-relaxed">{alert.mensaje}</p>
                        {alert.detalle && (
                          <p className="text-neutral-500 mt-1">{alert.detalle}</p>
                        )}
                      </div>
                    ))}
                  </div>
                ) : (
                  ambiguityAlerts.length === 0 && (
                    <div className="bg-emerald-50 border border-emerald-200 rounded-xl p-8 text-center text-emerald-900">
                      <CheckCircle2 className="w-8 h-8 text-emerald-600 mx-auto mb-2" />
                      <p className="font-bold text-sm">Sin conflictos en los datos</p>
                      <p className="text-xs text-emerald-700 mt-1">
                        No se detectaron homónimos ambiguos ni códigos de turno huérfanos.
                      </p>
                    </div>
                  )
                )}
              </div>
            )}

            {/* TAB 7: CORREO GMAIL */}
            {activeTab === 'email' && (
              <div className="space-y-5">
                <div className="bg-red-50/50 border border-red-200 rounded-xl p-5 text-xs text-neutral-900 space-y-3">
                  <div className="flex items-center gap-2">
                    <Mail className="w-5 h-5 text-red-600" />
                    <span className="font-bold text-sm">Buzón de Recepción Automática de Turnos</span>
                  </div>
                  <p className="leading-relaxed text-neutral-700">
                    El sistema escucha los archivos adjuntos de tipo <strong>.xlsx</strong> que llegan por correo electrónico de operaciones.
                  </p>
                  <div className="bg-white p-3 rounded-lg border border-neutral-200 font-mono text-xs">
                    <strong>Dirección configurada:</strong> programacionturnos8@gmail.com
                  </div>
                  <div className="flex items-center gap-3 pt-2">
                    <button
                      type="button"
                      onClick={handleGmailCheck}
                      disabled={isLoading}
                      className="px-3.5 py-2 bg-red-600 hover:bg-red-700 text-white rounded-lg font-semibold flex items-center gap-1.5 shadow-2xs cursor-pointer"
                    >
                      <RefreshCw className={`w-3.5 h-3.5 ${isLoading ? 'animate-spin' : ''}`} />
                      <span>Comprobar Nuevos Correos Ahora</span>
                    </button>
                  </div>
                  {gmailStatus && (
                    <div className="p-3 bg-white border border-neutral-200 rounded-lg text-neutral-700 text-xs mt-2">
                      {gmailStatus}
                    </div>
                  )}
                </div>
              </div>
            )}
          </div>
        </div>
      </main>

      {/* Modal para compartir Enlace y Código QR */}
      <ShareQrModal
        isOpen={isShareModalOpen}
        onClose={() => setIsShareModalOpen(false)}
      />
    </div>
  );
};
