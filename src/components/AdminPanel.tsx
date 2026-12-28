import React, { useState, useRef, useEffect } from 'react';
import {
  X,
  Upload,
  FileSpreadsheet,
  AlertTriangle,
  Download,
  Mail,
  RefreshCw,
  Users,
  Calendar,
  CheckCircle2,
  Trash2,
  ArrowRight,
  ShieldAlert,
  Info,
  FolderOpen,
  LogOut,
  ExternalLink,
  Sparkles
} from 'lucide-react';
import { useShifts } from '../context/ShiftContext';
import { downloadExcelTemplate } from '../services/excelService';
import { listDriveSpreadsheets, DriveFileItem } from '../services/googleDriveService';
import { cleanCedula, cedulasEqual, areNamesMatching } from '../services/matcherService';

interface AdminPanelProps {
  isOpen: boolean;
  onClose: () => void;
  onOpenEquivalences: () => void;
}

export const AdminPanel: React.FC<AdminPanelProps> = ({
  isOpen,
  onClose,
  onOpenEquivalences
}) => {
  const {
    collaborators,
    shifts,
    equivalences,
    alerts,
    lastSyncTime,
    importMasterFile,
    importScheduleFile,
     importUniversalFile,
    importPastedSpreadsheet,
    importFromDrive,
    importFromDriveUrl,
    googleUser,
    loginWithGoogle,
    logoutFromGoogle,
    dismissAlert,
    clearAllAlerts,
    resetToInitialDemoData,
    simulateGmailSync,
    isLoading
  } = useShifts();

  const [activeTab, setActiveTab] = useState<'upload' | 'drive' | 'paste' | 'collaborators' | 'alerts' | 'email'>('drive');
  const [uploadFeedback, setUploadFeedback] = useState<{ type: 'success' | 'error'; message: string } | null>(null);
  const [gmailStatus, setGmailStatus] = useState<string | null>(null);

  // Estados de Google Drive
  const [driveFiles, setDriveFiles] = useState<DriveFileItem[]>([]);
  const [isScanningDrive, setIsScanningDrive] = useState(false);
  const [driveScanError, setDriveScanError] = useState<string | null>(null);
  const [importingFileId, setImportingFileId] = useState<string | null>(null);
  const [driveLinkInput, setDriveLinkInput] = useState('');
  const [isImportingUrl, setIsImportingUrl] = useState(false);
  const [pastedText, setPastedText] = useState('');
  const [isImportingPaste, setIsImportingPaste] = useState(false);

  const masterInputRef = useRef<HTMLInputElement>(null);
  const scheduleInputRef = useRef<HTMLInputElement>(null);
  const universalInputRef = useRef<HTMLInputElement>(null);

  // Escanear Drive automáticamente si el usuario ya está autenticado al abrir la pestaña Drive
  useEffect(() => {
    if (activeTab === 'drive' && googleUser && driveFiles.length === 0 && !isScanningDrive) {
      handleScanDrive();
    }
  }, [activeTab, googleUser]);

  if (!isOpen) return null;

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
      setUploadFeedback({
        type: 'success',
        message: `¡Éxito! Se cargaron ${label} desde el enlace de Google Drive ("${res.name}").`
      });
      setDriveLinkInput('');
    } catch (err: any) {
      setDriveScanError(err.message || 'Error al descargar el archivo desde el enlace de Drive.');
    } finally {
      setIsImportingUrl(false);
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
      setUploadFeedback({
        type: 'success',
        message: `¡Carga exitosa! Se extrajeron: ${res.summary}`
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
      setUploadFeedback({
        type: 'success',
        message: `¡Éxito! Se cargaron ${label} desde Google Drive ("${item.name}").`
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
      setUploadFeedback({
        type: 'success',
        message: `¡Lectura automática exitosa! Se extrajo: ${res.summary} desde "${file.name}".`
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
        message: `¡Éxito! Se importaron ${res.count} colaboradores desde "${file.name}".`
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
      setUploadFeedback({
        type: 'success',
        message: `¡Éxito! Se cargaron ${res.shiftCount} turnos y se actualizaron ${res.equivCount} códigos de equivalencias desde "${file.name}".`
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

  const handleGmailCheck = async () => {
    setGmailStatus('Conectando con servidor de correo corporativo...');
    const msg = await simulateGmailSync();
    setGmailStatus(msg);
  };

  const ambiguityAlerts = alerts.filter(a => a.tipo === 'ambiguedad_nombre');
  const otherAlerts = alerts.filter(a => a.tipo !== 'ambiguedad_nombre');

  return (
    <div className="fixed inset-0 z-50 overflow-y-auto bg-slate-900/60 backdrop-blur-xs flex items-center justify-center p-3 sm:p-5">
      <div className="bg-white rounded-2xl max-w-4xl w-full max-h-[92vh] flex flex-col shadow-2xl border border-slate-200 animate-in fade-in zoom-in-95 duration-150">
        {/* Cabecera Principal */}
        <div className="flex items-center justify-between p-5 border-b border-slate-200">
          <div className="flex items-center gap-2.5">
            <div className="w-9 h-9 rounded-xl bg-blue-50 text-blue-600 flex items-center justify-center">
              <FileSpreadsheet className="w-5 h-5" />
            </div>
            <div>
              <h2 className="text-lg font-bold text-slate-900">
                Panel de Administración y Archivos de Turnos
              </h2>
              <p className="text-xs text-slate-500">
                Sincronización con Google Drive, Maestro de Colaboradores y Tabla de Equivalencias
              </p>
            </div>
          </div>
          <button
            onClick={onClose}
            className="p-1.5 text-slate-400 hover:text-slate-600 rounded-lg hover:bg-slate-100"
            aria-label="Cerrar panel de administración"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        {/* Pestañas de Navegación del Panel */}
        <div className="flex items-center gap-1 px-5 pt-3 border-b border-slate-200 bg-slate-50 overflow-x-auto">
          <button
            onClick={() => setActiveTab('drive')}
            className={`px-3.5 py-2 text-xs font-semibold rounded-t-lg transition-colors border-b-2 whitespace-nowrap flex items-center gap-1.5 ${
              activeTab === 'drive'
                ? 'border-blue-600 text-blue-600 bg-white font-bold'
                : 'border-transparent text-slate-600 hover:text-slate-900'
            }`}
          >
            <FolderOpen className="w-3.5 h-3.5 text-blue-600" />
            <span>Google Drive (Archivos Cargados)</span>
            {googleUser && <span className="w-2 h-2 rounded-full bg-emerald-500" />}
          </button>
          <button
            onClick={() => setActiveTab('upload')}
            className={`px-3.5 py-2 text-xs font-semibold rounded-t-lg transition-colors border-b-2 whitespace-nowrap ${
              activeTab === 'upload'
                ? 'border-blue-600 text-blue-600 bg-white font-bold'
                : 'border-transparent text-slate-600 hover:text-slate-900'
            }`}
          >
            Subir Archivo Local (.xlsx)
          </button>
          <button
            onClick={() => setActiveTab('paste')}
            className={`px-3.5 py-2 text-xs font-semibold rounded-t-lg transition-colors border-b-2 whitespace-nowrap flex items-center gap-1.5 ${
              activeTab === 'paste'
                ? 'border-blue-600 text-blue-600 bg-white font-bold'
                : 'border-transparent text-slate-600 hover:text-slate-900'
            }`}
          >
            <Sparkles className="w-3.5 h-3.5 text-blue-600" />
            <span>Pegar Celdas (Ctrl+V)</span>
          </button>
          <button
            onClick={() => setActiveTab('alerts')}
            className={`px-3.5 py-2 text-xs font-semibold rounded-t-lg transition-colors border-b-2 whitespace-nowrap flex items-center gap-1.5 ${
              activeTab === 'alerts'
                ? 'border-blue-600 text-blue-600 bg-white font-bold'
                : 'border-transparent text-slate-600 hover:text-slate-900'
            }`}
          >
            <span>Alertas y Conflictos</span>
            {alerts.length > 0 && (
              <span className={`text-[10px] font-bold px-1.5 py-0.2 rounded-full ${ambiguityAlerts.length > 0 ? 'bg-rose-100 text-rose-700' : 'bg-slate-200 text-slate-700'}`}>
                {alerts.length}
              </span>
            )}
          </button>
          <button
            onClick={() => setActiveTab('collaborators')}
            className={`px-3.5 py-2 text-xs font-semibold rounded-t-lg transition-colors border-b-2 whitespace-nowrap ${
              activeTab === 'collaborators'
                ? 'border-blue-600 text-blue-600 bg-white font-bold'
                : 'border-transparent text-slate-600 hover:text-slate-900'
            }`}
          >
            Colaboradores ({collaborators.length})
          </button>
          <button
            onClick={() => setActiveTab('email')}
            className={`px-3.5 py-2 text-xs font-semibold rounded-t-lg transition-colors border-b-2 whitespace-nowrap flex items-center gap-1 ${
              activeTab === 'email'
                ? 'border-blue-600 text-blue-600 bg-white font-bold'
                : 'border-transparent text-slate-600 hover:text-slate-900'
            }`}
          >
            <Mail className="w-3.5 h-3.5 text-slate-500" />
            <span>Correo Gmail</span>
          </button>
        </div>

        {/* Contenido Dinámico de la Pestaña */}
        <div className="p-5 sm:p-6 overflow-y-auto space-y-6 flex-1">
          {/* Feedback de carga */}
          {uploadFeedback && (
            <div
              className={`p-4 rounded-xl text-xs sm:text-sm border flex items-start justify-between gap-3 ${
                uploadFeedback.type === 'success'
                  ? 'bg-emerald-50 border-emerald-200 text-emerald-900'
                  : 'bg-rose-50 border-rose-200 text-rose-900'
              }`}
            >
              <div className="flex items-center gap-2">
                {uploadFeedback.type === 'success' ? (
                  <CheckCircle2 className="w-5 h-5 text-emerald-600 shrink-0" />
                ) : (
                  <AlertTriangle className="w-5 h-5 text-rose-600 shrink-0" />
                )}
                <span className="font-medium">{uploadFeedback.message}</span>
              </div>
              <button
                onClick={() => setUploadFeedback(null)}
                className="text-slate-400 hover:text-slate-600"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
          )}

          {/* TAB 1: GOOGLE DRIVE (Archivos cargados en la nube) */}
          {activeTab === 'drive' && (
            <div className="space-y-6">
              {/* Card de Conexión de Google */}
              <div className="bg-slate-50 border border-slate-200 rounded-xl p-5">
                <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-4">
                  <div className="space-y-1">
                    <h3 className="text-sm font-bold text-slate-900 flex items-center gap-2">
                      <FolderOpen className="w-4 h-4 text-blue-600" />
                      <span>Sincronización con Google Drive</span>
                    </h3>
                    <p className="text-xs text-slate-600">
                      Accede directamente a los archivos Excel o Google Sheets que subiste a tu Google Drive para leer el personal y la programación.
                    </p>
                  </div>

                  <div>
                    {!googleUser ? (
                      /* Botón oficial de Sign In with Google según lineamientos */
                      <button
                        type="button"
                        onClick={handleGoogleLogin}
                        disabled={isLoading}
                        className="inline-flex items-center gap-2.5 px-4 py-2.5 bg-white border border-slate-300 hover:border-slate-400 hover:bg-slate-50 text-slate-700 text-xs font-semibold rounded-lg shadow-2xs transition-all active:scale-[0.98]"
                      >
                        <svg className="w-4 h-4" viewBox="0 0 48 48">
                          <path fill="#EA4335" d="M24 9.5c3.54 0 6.71 1.22 9.21 3.6l6.85-6.85C35.9 2.38 30.47 0 24 0 14.62 0 6.51 5.38 2.56 13.22l7.98 6.19C12.43 13.72 17.74 9.5 24 9.5z"></path>
                          <path fill="#4285F4" d="M46.98 24.55c0-1.57-.15-3.09-.38-4.55H24v9.02h12.94c-.58 2.96-2.26 5.48-4.78 7.18l7.73 6c4.51-4.18 7.09-10.36 7.09-17.65z"></path>
                          <path fill="#FBBC05" d="M10.53 28.59c-.48-1.45-.76-2.99-.76-4.59s.27-3.14.76-4.59l-7.98-6.19C.92 16.46 0 20.12 0 24c0 3.88.92 7.54 2.56 10.78l7.97-6.19z"></path>
                          <path fill="#34A853" d="M24 48c6.48 0 11.93-2.13 15.89-5.81l-7.73-6c-2.15 1.45-4.92 2.3-8.16 2.3-6.26 0-11.57-4.22-13.47-9.91l-7.98 6.19C6.51 42.62 14.62 48 24 48z"></path>
                          <path fill="none" d="M0 0h48v48H0z"></path>
                        </svg>
                        <span>Conectar mi Google Drive</span>
                      </button>
                    ) : (
                      <div className="flex items-center gap-3">
                        <div className="text-right text-xs">
                          <span className="font-bold text-slate-800 block truncate max-w-[200px]">
                            {googleUser.displayName || googleUser.email}
                          </span>
                          <span className="text-emerald-600 font-semibold flex items-center justify-end gap-1">
                            <span className="w-1.5 h-1.5 rounded-full bg-emerald-500" /> Conectado a Drive
                          </span>
                        </div>
                        <button
                          type="button"
                          onClick={logoutFromGoogle}
                          title="Cerrar sesión de Google"
                          className="p-2 text-slate-400 hover:text-slate-600 rounded-lg hover:bg-slate-200"
                        >
                          <LogOut className="w-4 h-4" />
                        </button>
                      </div>
                    )}
                  </div>
                </div>

                {driveScanError && (
                  <div className="mt-4 p-3 bg-amber-50 border border-amber-200 rounded-lg text-xs text-amber-900 flex items-start gap-2">
                    <Info className="w-4 h-4 text-amber-600 shrink-0 mt-0.5" />
                    <div className="space-y-1">
                      <p className="font-semibold">{driveScanError}</p>
                      <p className="text-[11px] text-amber-800">
                        Si tu navegador bloquea ventanas emergentes o prefieres no iniciar sesión, puedes pegar el enlace del archivo de Drive a continuación o subir el archivo descargado.
                      </p>
                    </div>
                  </div>
                )}

                {/* Importación Directa por Enlace de Google Drive / Sheets */}
                <div className="mt-5 pt-4 border-t border-slate-200">
                  <label className="block text-xs font-bold text-slate-800 mb-1.5">
                    ¿Prefieres importar pegando el enlace de Google Drive o Google Sheets?
                  </label>
                  <p className="text-[11px] text-slate-500 mb-2.5">
                    Copia y pega el enlace compartido (ej: https://docs.google.com/spreadsheets/d/... o https://drive.google.com/file/d/...)
                  </p>

                  <div className="flex flex-col sm:flex-row items-stretch gap-2">
                    <input
                      type="url"
                      value={driveLinkInput}
                      onChange={(e) => setDriveLinkInput(e.target.value)}
                      placeholder="https://docs.google.com/spreadsheets/d/1BxiMVs0XRA5.../edit"
                      className="flex-1 text-xs p-2.5 bg-white border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-blue-600 font-mono-numbers"
                    />

                    <div className="flex flex-wrap items-center gap-1.5 shrink-0">
                      <button
                        type="button"
                        disabled={isImportingUrl || !driveLinkInput.trim()}
                        onClick={() => handleImportByUrl('universal')}
                        className="px-3.5 py-2 text-xs font-bold text-white bg-blue-600 hover:bg-blue-700 rounded-lg transition-colors shadow-2xs disabled:opacity-50 flex items-center gap-1.5"
                      >
                        <Sparkles className="w-3.5 h-3.5" />
                        <span>{isImportingUrl ? 'Leyendo...' : 'Carga Automática'}</span>
                      </button>

                      <button
                        type="button"
                        disabled={isImportingUrl || !driveLinkInput.trim()}
                        onClick={() => handleImportByUrl('maestro')}
                        className="px-3 py-2 text-xs font-semibold text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-lg transition-colors shadow-2xs disabled:opacity-50"
                      >
                        Personal
                      </button>

                      <button
                        type="button"
                        disabled={isImportingUrl || !driveLinkInput.trim()}
                        onClick={() => handleImportByUrl('programacion')}
                        className="px-3 py-2 text-xs font-semibold text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-lg transition-colors shadow-2xs disabled:opacity-50"
                      >
                        Turnos
                      </button>
                    </div>
                  </div>
                </div>
              </div>

              {/* Botón de Escanear Drive y Listado de Archivos */}
              {googleUser && (
                <div className="space-y-4">
                  <div className="flex items-center justify-between">
                    <div>
                      <h4 className="text-xs font-bold text-slate-900 uppercase tracking-wider">
                        Archivos Encontrados en tu Google Drive ({driveFiles.length})
                      </h4>
                      <p className="text-xs text-slate-500">
                        Selecciona cuál archivo corresponde al personal y cuál a la programación
                      </p>
                    </div>

                    <button
                      type="button"
                      onClick={handleScanDrive}
                      disabled={isScanningDrive}
                      className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 transition-colors shadow-2xs"
                    >
                      <RefreshCw className={`w-3.5 h-3.5 ${isScanningDrive ? 'animate-spin text-blue-600' : 'text-slate-500'}`} />
                      <span>{isScanningDrive ? 'Buscando...' : 'Actualizar Lista de Drive'}</span>
                    </button>
                  </div>

                  {isScanningDrive ? (
                    <div className="p-8 text-center bg-slate-50 rounded-xl border border-slate-200">
                      <RefreshCw className="w-6 h-6 animate-spin text-blue-600 mx-auto mb-2" />
                      <p className="text-xs font-medium text-slate-600">Buscando hojas de cálculo y archivos Excel en tu Google Drive...</p>
                    </div>
                  ) : driveFiles.length === 0 ? (
                    <div className="p-8 text-center bg-slate-50 rounded-xl border border-slate-200 space-y-2">
                      <FileSpreadsheet className="w-8 h-8 text-slate-400 mx-auto" />
                      <p className="text-xs font-medium text-slate-700">No se listaron archivos aún.</p>
                      <p className="text-xs text-slate-500">Haz clic en "Actualizar Lista de Drive" para consultar los archivos subidos.</p>
                    </div>
                  ) : (
                    <div className="divide-y divide-slate-100 border border-slate-200 rounded-xl overflow-hidden bg-white shadow-2xs">
                      {driveFiles.map((file) => {
                        const isProcessing = importingFileId === file.id;
                        const isSheets = file.mimeType.includes('spreadsheet');

                        return (
                          <div
                            key={file.id}
                            className="p-4 flex flex-col sm:flex-row sm:items-center justify-between gap-3 hover:bg-slate-50/80 transition-colors"
                          >
                            <div className="flex items-start gap-3">
                              <div className="w-9 h-9 rounded-lg bg-emerald-50 text-emerald-600 flex items-center justify-center shrink-0 mt-0.5">
                                <FileSpreadsheet className="w-5 h-5" />
                              </div>
                              <div>
                                <div className="flex items-center gap-2">
                                  <span className="text-sm font-semibold text-slate-900">
                                    {file.name}
                                  </span>
                                  {file.suggestedType === 'maestro' && (
                                    <span className="text-[10px] font-bold bg-blue-50 text-blue-700 px-2 py-0.5 rounded">
                                      Detectado: Maestro
                                    </span>
                                  )}
                                  {file.suggestedType === 'programacion' && (
                                    <span className="text-[10px] font-bold bg-indigo-50 text-indigo-700 px-2 py-0.5 rounded">
                                      Detectado: Turnos
                                    </span>
                                  )}
                                </div>
                                <div className="flex items-center gap-3 text-xs text-slate-500 mt-1">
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
                                className="px-3 py-1.5 text-xs font-bold text-white bg-blue-600 hover:bg-blue-700 rounded-lg transition-colors shadow-2xs disabled:opacity-50 flex items-center gap-1"
                              >
                                <Sparkles className="w-3 h-3" />
                                <span>{isProcessing ? 'Leyendo...' : 'Cargar Todo'}</span>
                              </button>
                              <button
                                type="button"
                                disabled={isProcessing || isLoading}
                                onClick={() => handleImportDriveItem(file, 'maestro')}
                                className="px-2.5 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:border-blue-500 hover:bg-blue-50/50 rounded-lg transition-colors shadow-2xs disabled:opacity-50"
                              >
                                Solo Personal
                              </button>
                              <button
                                type="button"
                                disabled={isProcessing || isLoading}
                                onClick={() => handleImportDriveItem(file, 'programacion')}
                                className="px-2.5 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:border-blue-500 hover:bg-blue-50/50 rounded-lg transition-colors shadow-2xs disabled:opacity-50"
                              >
                                Solo Turnos
                              </button>
                            </div>
                          </div>
                        );
                      })}
                    </div>
                  )}
                </div>
              )}

              {/* Guía de lectura del prompt */}
              <div className="bg-slate-50 rounded-xl p-4 border border-slate-200 text-xs text-slate-600 space-y-1.5">
                <p className="font-bold text-slate-800">
                  Instrucciones de interpretación automática según tu requerimiento:
                </p>
                <ul className="list-disc list-inside space-y-1 text-slate-600">
                  <li>El archivo de <strong>Personal / Maestro</strong> se usa para obtener el nombre completo a partir de la cédula.</li>
                  <li>El archivo de <strong>Programación</strong> extrae las fechas, cargos, líneas de producción y códigos (T1, T2, T3...).</li>
                  <li>La <strong>tabla de equivalencias ubicada al lado derecho</strong> del Excel se procesa automáticamente para traducir cada código a su horario y descripción real.</li>
                </ul>
              </div>
            </div>
          )}

          {/* TAB 2: CARGA LOCAL DE ARCHIVOS EXCEL */}
          {activeTab === 'upload' && (
            <div className="space-y-6">
              {/* Sección Destacada: Carga Inteligente de Cualquier Archivo */}
              <div className="bg-gradient-to-r from-blue-50 to-indigo-50 border border-blue-200 rounded-xl p-5 shadow-2xs">
                <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3 mb-2">
                  <div>
                    <h3 className="text-sm font-bold text-blue-950 flex items-center gap-2">
                      <Sparkles className="w-4 h-4 text-blue-600" />
                      <span>CARGA INTELIGENTE UNIVERSAL (RECOMENDADO)</span>
                    </h3>
                    <p className="text-xs text-blue-800 mt-1 leading-relaxed">
                      ¿Tienes un archivo Excel con varias hojas, o un solo archivo con personal y programación? Súbelo aquí y el sistema extraerá automáticamente el personal, los turnos (filas o calendario) y la tabla lateral de equivalencias.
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
                    id="universal-upload-input"
                  />
                  <label
                    htmlFor="universal-upload-input"
                    className="inline-flex items-center gap-2 px-4 py-2.5 bg-blue-600 hover:bg-blue-700 text-white text-xs font-bold rounded-lg cursor-pointer transition-all shadow-md shadow-blue-600/15"
                  >
                    <Upload className="w-4 h-4 text-white" />
                    <span>Seleccionar Archivo Excel Completo (.xlsx / .xls)</span>
                  </label>
                  <span className="text-xs text-blue-800 font-medium">
                    Auto-detecta columnas, formatos de calendario y códigos
                  </span>
                </div>
              </div>

              {/* Opciones separadas si se desea cargar por separado */}
              <div className="flex items-center gap-2 pt-2">
                <div className="h-px bg-slate-200 flex-1" />
                <span className="text-[11px] font-bold text-slate-600 uppercase tracking-wider">O CARGAR POR ARCHIVOS SEPARADOS</span>
                <div className="h-px bg-slate-200 flex-1" />
              </div>

              {/* Sección 1: Archivo 1 - Maestro */}
              <div className="bg-slate-50 border border-slate-200 rounded-xl p-5">
                <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3 mb-3">
                  <div>
                    <h3 className="text-sm font-bold text-slate-900 flex items-center gap-1.5">
                      <span className="w-5 h-5 rounded-full bg-blue-600 text-white text-xs flex items-center justify-center font-bold">1</span>
                      ARCHIVO 1: MAESTRO DE COLABORADORES
                    </h3>
                    <p className="text-xs text-slate-600 mt-1">
                      Contiene: <strong>Cédula</strong> y <strong>Nombre completo</strong>.
                    </p>
                  </div>
                  <div className="flex items-center gap-2">
                    <button
                      type="button"
                      onClick={() => downloadExcelTemplate('maestro')}
                      className="inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-semibold text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 transition-colors shadow-2xs"
                    >
                      <Download className="w-3.5 h-3.5 text-slate-500" />
                      <span>Descargar Plantilla</span>
                    </button>
                  </div>
                </div>

                <div className="flex items-center gap-3 mt-4">
                  <input
                    ref={masterInputRef}
                    type="file"
                    accept=".xlsx,.xls,.csv"
                    onChange={handleMasterUpload}
                    className="hidden"
                    id="master-upload-input"
                  />
                  <label
                    htmlFor="master-upload-input"
                    className="inline-flex items-center gap-2 px-4 py-2.5 bg-white border border-slate-300 hover:border-blue-500 hover:bg-blue-50/30 text-slate-800 text-xs font-semibold rounded-lg cursor-pointer transition-all shadow-2xs"
                  >
                    <Upload className="w-4 h-4 text-blue-600" />
                    <span>Seleccionar Archivo Local (.xlsx / .csv)</span>
                  </label>
                  <span className="text-xs text-slate-500">
                    Actualmente: <strong>{collaborators.length}</strong> colaboradores registrados
                  </span>
                </div>
              </div>

              {/* Sección 2: Archivo 2 - Programación con Equivalencias */}
              <div className="bg-slate-50 border border-slate-200 rounded-xl p-5">
                <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3 mb-3">
                  <div>
                    <h3 className="text-sm font-bold text-slate-900 flex items-center gap-1.5">
                      <span className="w-5 h-5 rounded-full bg-blue-600 text-white text-xs flex items-center justify-center font-bold">2</span>
                      ARCHIVO 2: PROGRAMACIÓN DE TURNOS + EQUIVALENCIAS
                    </h3>
                    <p className="text-xs text-slate-600 mt-1">
                      Contiene: <strong>Nombre, Cargo, Fecha, Línea, Código</strong> y en el <strong>lado derecho</strong> la <strong>Tabla de Equivalencias</strong>.
                    </p>
                  </div>
                  <div className="flex items-center gap-2">
                    <button
                      type="button"
                      onClick={() => downloadExcelTemplate('programacion')}
                      className="inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-semibold text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 transition-colors shadow-2xs"
                    >
                      <Download className="w-3.5 h-3.5 text-slate-500" />
                      <span>Descargar Plantilla Oficial</span>
                    </button>
                  </div>
                </div>

                <div className="flex items-center gap-3 mt-4">
                  <input
                    ref={scheduleInputRef}
                    type="file"
                    accept=".xlsx,.xls"
                    onChange={handleScheduleUpload}
                    className="hidden"
                    id="schedule-upload-input"
                  />
                  <label
                    htmlFor="schedule-upload-input"
                    className="inline-flex items-center gap-2 px-4 py-2.5 bg-blue-600 hover:bg-blue-700 text-white text-xs font-semibold rounded-lg cursor-pointer transition-all shadow-md shadow-blue-600/10"
                  >
                    <Upload className="w-4 h-4 text-white" />
                    <span>Cargar Programación Local (.xlsx)</span>
                  </label>
                  <span className="text-xs text-slate-500">
                    Actualmente: <strong>{shifts.length}</strong> turnos · <strong>{equivalences.length}</strong> equivalencias
                  </span>
                </div>

                <div className="mt-4 pt-3 border-t border-slate-200 flex items-center justify-between text-xs text-slate-600">
                  <span>La aplicación extrae automáticamente la tabla lateral de equivalencias de turnos.</span>
                  <button
                    onClick={() => {
                      onClose();
                      onOpenEquivalences();
                    }}
                    className="text-blue-600 font-bold hover:underline shrink-0 ml-2"
                  >
                    Ver tabla de equivalencias &rarr;
                  </button>
                </div>
              </div>

              {/* Botón de restablecer datos iniciales */}
              <div className="pt-2 flex items-center justify-between border-t border-slate-100 text-xs text-slate-500">
                <span>¿Deseas restaurar la información de ejemplo de planta?</span>
                <button
                  type="button"
                  onClick={resetToInitialDemoData}
                  className="px-3 py-1.5 text-xs font-semibold text-rose-700 hover:bg-rose-50 rounded-lg transition-colors border border-rose-200"
                >
                  Restablecer Datos de Planta
                </button>
              </div>
            </div>
          )}

          {/* TAB: PEGAR CELDAS DE EXCEL DIRECTAMENTE */}
          {activeTab === 'paste' && (
            <div className="space-y-5">
              <div className="bg-gradient-to-r from-blue-50 to-indigo-50 border border-blue-200 rounded-xl p-5 shadow-2xs space-y-2">
                <h3 className="text-sm font-bold text-blue-950 flex items-center gap-2">
                  <Sparkles className="w-4 h-4 text-blue-600" />
                  <span>IMPORTAR PEGANDO CELDAS DE EXCEL O GOOGLE SHEETS</span>
                </h3>
                <p className="text-xs text-blue-800 leading-relaxed">
                  Abre tu archivo en Excel o Google Sheets, selecciona las celdas con el ratón, presiona <strong>Ctrl+C</strong> (Copiar) y pégalas aquí con <strong>Ctrl+V</strong>. El sistema procesará automáticamente las filas, columnas de fechas y códigos de turno.
                </p>
              </div>

              <div className="space-y-3">
                <div className="flex items-center justify-between">
                  <label htmlFor="paste-area" className="text-xs font-bold text-slate-800 uppercase tracking-wider">
                    Pega aquí las celdas copiadas (Tablas, Matriz de Turnos o Personal):
                  </label>
                  {pastedText && (
                    <button
                      type="button"
                      onClick={() => setPastedText('')}
                      className="text-xs text-slate-500 hover:text-rose-600"
                    >
                      Limpiar texto
                    </button>
                  )}
                </div>

                <textarea
                  id="paste-area"
                  rows={8}
                  value={pastedText}
                  onChange={(e) => setPastedText(e.target.value)}
                  placeholder="Ejemplo: copia y pega las filas completas de tu Excel aquí..."
                  className="w-full text-xs font-mono p-3 bg-white border border-slate-300 rounded-xl focus:outline-none focus:ring-2 focus:ring-blue-600 leading-relaxed"
                />

                <div className="flex items-center justify-between">
                  <span className="text-[11px] text-slate-500">
                    {pastedText ? `${pastedText.split('\n').length} líneas detectadas` : 'Compatible con cualquier formato de tabla'}
                  </span>

                  <button
                    type="button"
                    disabled={isImportingPaste || !pastedText.trim()}
                    onClick={handleImportPasted}
                    className="px-4 py-2.5 bg-blue-600 hover:bg-blue-700 disabled:opacity-50 text-white text-xs font-bold rounded-lg shadow-md shadow-blue-600/15 flex items-center gap-2 transition-all active:scale-[0.98]"
                  >
                    <Sparkles className="w-4 h-4" />
                    <span>{isImportingPaste ? 'Procesando datos...' : 'Cargar Datos Pegados'}</span>
                  </button>
                </div>
              </div>
            </div>
          )}

          {/* TAB 3: ALERTAS Y AMBIGÜEDADES */}
          {activeTab === 'alerts' && (
            <div className="space-y-4">
              <div className="flex items-center justify-between">
                <div>
                  <h3 className="text-sm font-bold text-slate-900">
                    Alertas del Sistema y Detección de Conflictos
                  </h3>
                  <p className="text-xs text-slate-500">
                    Control de homónimos, nombres ambiguos y códigos no definidos en equivalencias.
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
                      <div className="flex items-center gap-1.5 font-bold text-slate-900">
                        <Info className="w-4 h-4 text-blue-600" />
                        <span>{alert.titulo}</span>
                      </div>
                      <p className="text-slate-600 leading-relaxed">{alert.mensaje}</p>
                      {alert.detalle && (
                        <p className="text-slate-500 mt-1">{alert.detalle}</p>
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

          {/* TAB 4: LISTADO DE COLABORADORES */}
          {activeTab === 'collaborators' && (
            <div className="space-y-4">
              <div className="flex items-center justify-between">
                <div>
                  <h3 className="text-sm font-bold text-slate-900">
                    Colaboradores en Maestro ({collaborators.length})
                  </h3>
                  <p className="text-xs text-slate-500">
                    Base de datos cargada desde el Archivo 1 o Google Drive
                  </p>
                </div>
              </div>

              <div className="border border-slate-200 rounded-xl overflow-hidden max-h-96 overflow-y-auto">
                <table className="w-full text-left text-xs border-collapse">
                  <thead className="bg-slate-100 text-slate-700 sticky top-0">
                    <tr>
                      <th className="py-2.5 px-3">Cédula</th>
                      <th className="py-2.5 px-3">Nombre Completo</th>
                      <th className="py-2.5 px-3">Cargo Habitual</th>
                      <th className="py-2.5 px-3 text-center">Turnos Activos</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {collaborators.map((c) => {
                      const shiftCount = shifts.filter(s =>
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
                                shiftCount > 0
                                  ? 'bg-emerald-100 text-emerald-800'
                                  : 'bg-amber-100 text-amber-800'
                              }`}
                            >
                              {shiftCount} {shiftCount === 1 ? 'turno' : 'turnos'}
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

          {/* TAB 5: INTEGRACIÓN CON GMAIL */}
          {activeTab === 'email' && (
            <div className="space-y-5">
              <div className="bg-blue-50/60 border border-blue-200 rounded-xl p-5 text-xs text-blue-950 space-y-3">
                <div className="flex items-center gap-2">
                  <Mail className="w-5 h-5 text-blue-600" />
                  <span className="font-bold text-sm">Buzón de Recepción Automática de Turnos</span>
                </div>
                <p className="leading-relaxed">
                  El sistema escucha los archivos adjuntos de tipo <strong>.xlsx</strong> que llegan por correo electrónico de operaciones.
                </p>
                <div className="bg-white p-3 rounded-lg border border-blue-100 font-mono-numbers text-xs">
                  <strong>Dirección configurada:</strong> programacionturnos8@gmail.com
                </div>
              </div>

              <div className="border border-slate-200 rounded-xl p-5 space-y-3">
                <h4 className="text-sm font-bold text-slate-900">
                  Comprobación y Sincronización Manual
                </h4>
                <button
                  type="button"
                  onClick={handleGmailCheck}
                  disabled={isLoading}
                  className="inline-flex items-center gap-2 px-4 py-2 bg-slate-900 hover:bg-slate-800 text-white rounded-lg text-xs font-semibold transition-all disabled:opacity-50"
                >
                  <RefreshCw className={`w-3.5 h-3.5 ${isLoading ? 'animate-spin' : ''}`} />
                  <span>Comprobar Bandeja de Correo Ahora</span>
                </button>

                {gmailStatus && (
                  <p className="text-xs font-mono-numbers text-slate-700 bg-slate-100 p-2.5 rounded-lg border border-slate-200">
                    {gmailStatus}
                  </p>
                )}
              </div>
            </div>
          )}
        </div>

        {/* Pie del modal de administración */}
        <div className="p-4 border-t border-slate-200 bg-slate-50 rounded-b-2xl flex items-center justify-between text-xs text-slate-500">
          <span>Última sincronización: {lastSyncTime}</span>
          <button
            onClick={onClose}
            className="px-4 py-2 bg-slate-900 hover:bg-slate-800 font-semibold text-white rounded-lg transition-colors"
          >
            Aceptar y Cerrar
          </button>
        </div>
      </div>
    </div>
  );
};
