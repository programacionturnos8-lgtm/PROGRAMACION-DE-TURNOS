import React, { useState, useRef, useMemo, useEffect, useCallback } from 'react';
import {
  X,
  QrCode,
  Copy,
  Check,
  Download,
  Printer,
  Share2,
  CloudUpload,
  CheckCircle2,
  AlertTriangle,
  ExternalLink,
  RefreshCw,
  Globe,
  ShieldAlert
} from 'lucide-react';
import { QRCodeSVG } from 'qrcode.react';
import { useShifts } from '../context/ShiftContext';
import { formatCloudPermissionError } from '../services/firebaseService';
import { safeLocalGet, safeLocalSet, safeLocalRemove } from '../utils/safeStorage';

interface ShareQrModalProps {
  isOpen: boolean;
  onClose: () => void;
}

interface ShareUrlStatusResponse {
  url: string;
  reachable: boolean;
  status: number;
  reason?: string;
  devUrl?: string;
  sharedPreviewUrl?: string;
}

const CUSTOM_SHARE_URL_KEY = 'turnos_custom_share_url_v1';

function isPrivatePreviewOrStudioUrl(url: string): boolean {
  const lower = url.toLowerCase();
  return (
    lower.includes('://ais-dev-') ||
    lower.includes('://ais-pre-') ||
    lower.includes('aistudio.google.com')
  );
}

function isLocalhostUrl(url: string): boolean {
  const lower = url.toLowerCase();
  return lower.includes('://localhost') || lower.includes('://127.0.0.1');
}

function isRunAppHttpsUrl(url: string): boolean {
  try {
    const parsed = new URL(url);
    return parsed.protocol === 'https:' && /^[a-z0-9-]+\.[a-z0-9.-]+\.run\.app$/i.test(parsed.hostname);
  } catch {
    return false;
  }
}

function isPublicCustomHttpsUrl(url: string): boolean {
  try {
    const parsed = new URL(url.trim());
    if (parsed.protocol !== 'https:') return false;
    const lower = url.trim().toLowerCase();
    return !isPrivatePreviewOrStudioUrl(lower) && !isLocalhostUrl(lower) && Boolean(parsed.hostname.includes('.'));
  } catch {
    return false;
  }
}

export const ShareQrModal: React.FC<ShareQrModalProps> = ({ isOpen, onClose }) => {
  const {
    collaborators,
    shifts,
    cloudMeta,
    hasUnpublishedChanges,
    isPublishing,
    googleUser,
    loginWithGoogle,
    publishToCloud
  } = useShifts();

  const currentOriginUrl = useMemo(() => {
    if (typeof window === 'undefined') return '';
    return `${window.location.origin}/`;
  }, []);

  const candidateAisPreUrl = useMemo(() => {
    if (typeof window === 'undefined') return '';
    const origin = window.location.origin;
    if (origin.includes('://ais-dev-')) {
      return `${origin.replace('://ais-dev-', '://ais-pre-')}/`;
    }
    return '';
  }, []);

  const [shareUrl, setShareUrl] = useState<string>(() => {
    const saved = safeLocalGet(CUSTOM_SHARE_URL_KEY);
    if (saved && /^https?:\/\//i.test(saved) && !isPrivatePreviewOrStudioUrl(saved)) {
      return saved;
    }
    return currentOriginUrl;
  });

  const [devUrlFromServer, setDevUrlFromServer] = useState<string>('');
  const [sharedPreUrlFromServer, setSharedPreUrlFromServer] = useState<string>('');
  const [sharedPreReachable, setSharedPreReachable] = useState<boolean | null>(null);
  const [sharedPreReason, setSharedPreReason] = useState<string>('');
  const [sharedPreStatusCode, setSharedPreStatusCode] = useState<number>(0);

  const [urlCheckState, setUrlCheckState] = useState<
    'idle' | 'checking' | 'ok' | 'restricted' | 'not_found' | 'error'
  >('idle');
  const [urlCheckCode, setUrlCheckCode] = useState<number>(0);

  const [copied, setCopied] = useState(false);
  const [publishError, setPublishError] = useState<string | null>(null);
  const [publishSuccessMsg, setPublishSuccessMsg] = useState<string | null>(null);
  const qrContainerRef = useRef<HTMLDivElement>(null);
  const urlInputRef = useRef<HTMLInputElement>(null);

  const probeUrl = useCallback(async (urlToCheck?: string): Promise<ShareUrlStatusResponse | null> => {
    try {
      const endpoint = urlToCheck
        ? `/api/share/status?url=${encodeURIComponent(urlToCheck)}`
        : '/api/share/status';
      const resp = await fetch(endpoint);
      if (!resp.ok) return null;
      return (await resp.json()) as ShareUrlStatusResponse;
    } catch {
      return null;
    }
  }, []);

  const verifyCurrentUrl = useCallback(
    async (targetUrl: string) => {
      const trimmed = targetUrl.trim();
      if (!trimmed) {
        setUrlCheckState('idle');
        setUrlCheckCode(0);
        return;
      }

      if (!isRunAppHttpsUrl(trimmed)) {
        // URL pública externa (Vercel, Netlify, Cloudflare, Firebase Hosting o dominio propio) o localhost
        if (isPublicCustomHttpsUrl(trimmed) || isLocalhostUrl(trimmed)) {
          setUrlCheckState('ok');
        } else {
          setUrlCheckState('idle');
        }
        setUrlCheckCode(0);
        return;
      }

      setUrlCheckState('checking');
      const data = await probeUrl(trimmed);
      if (!data) {
        setUrlCheckState('error');
        setUrlCheckCode(0);
        return;
      }

      setUrlCheckCode(data.status || 0);
      if (data.reachable) {
        setUrlCheckState('ok');
      } else if (data.reason === 'auth_required' || data.status === 401 || data.status === 403) {
        setUrlCheckState('restricted');
      } else if (data.status === 404 || data.reason === 'not_published') {
        setUrlCheckState('not_found');
      } else {
        const lower = trimmed.toLowerCase();
        const isPreview = lower.includes('://ais-dev-') || lower.includes('://ais-pre-');
        setUrlCheckState(isPreview ? 'error' : 'idle');
      }
    },
    [probeUrl]
  );

  // Al abrir el modal, comprobar si el enlace público (ais-pre- o personalizado) realmente responde o da 404
  useEffect(() => {
    if (!isOpen) return;
    let cancelled = false;

    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', onKeyDown);

    async function inspectShareEndpoints() {
      const currentIsDeployedPublic =
        Boolean(currentOriginUrl) &&
        !isPrivatePreviewOrStudioUrl(currentOriginUrl) &&
        !isLocalhostUrl(currentOriginUrl);

      if (currentIsDeployedPublic) {
        setShareUrl(currentOriginUrl);
        await verifyCurrentUrl(currentOriginUrl);
        return;
      }

      setUrlCheckState('checking');
      const previewProbe = await probeUrl();
      if (cancelled) return;

      const resolvedDev = previewProbe?.devUrl || (currentOriginUrl.includes('://ais-dev-') ? currentOriginUrl : '');
      const resolvedPre = previewProbe?.sharedPreviewUrl || candidateAisPreUrl;
      const preIsLive = Boolean(previewProbe?.reachable && resolvedPre);

      if (resolvedDev) setDevUrlFromServer(resolvedDev);
      if (resolvedPre) setSharedPreUrlFromServer(resolvedPre);
      if (previewProbe) {
        setSharedPreReachable(preIsLive);
        setSharedPreReason(previewProbe.reason || '');
        setSharedPreStatusCode(previewProbe.status || 0);
      }

      const saved = safeLocalGet(CUSTOM_SHARE_URL_KEY);
      if (saved && /^https?:\/\//i.test(saved) && !isPrivatePreviewOrStudioUrl(saved)) {
        if (isRunAppHttpsUrl(saved)) {
          const savedProbe = await probeUrl(saved);
          if (cancelled) return;
          if (savedProbe?.reachable) {
            setShareUrl(saved);
            setUrlCheckState('ok');
            setUrlCheckCode(savedProbe.status || 200);
            return;
          }
          // Si una URL guardada previamente requiere autenticación o da 404, limpiarla y reevaluar
          safeLocalRemove(CUSTOM_SHARE_URL_KEY);
        } else {
          setShareUrl(saved);
          setUrlCheckState(isPublicCustomHttpsUrl(saved) ? 'ok' : 'idle');
          return;
        }
      }

      if (preIsLive && resolvedPre) {
        setShareUrl(resolvedPre);
        setUrlCheckState('ok');
        setUrlCheckCode(previewProbe?.status || 200);
      } else {
        const workingFallback =
          currentOriginUrl && !isLocalhostUrl(currentOriginUrl)
            ? currentOriginUrl
            : resolvedPre || resolvedDev || currentOriginUrl;
        setShareUrl(workingFallback);
        await verifyCurrentUrl(workingFallback);
      }
    }

    inspectShareEndpoints();

    return () => {
      cancelled = true;
      window.removeEventListener('keydown', onKeyDown);
    };
  }, [isOpen, onClose, probeUrl, verifyCurrentUrl, currentOriginUrl, candidateAisPreUrl]);

  if (!isOpen) return null;

  const effectiveDevUrl =
    devUrlFromServer || (currentOriginUrl.includes('://ais-dev-') ? currentOriginUrl : '');
  const effectivePreUrl = sharedPreUrlFromServer || candidateAisPreUrl;

  const lowerShareUrl = shareUrl.trim().toLowerCase();
  const hasShareUrl = Boolean(shareUrl.trim());
  const isDevSessionUrl = lowerShareUrl.includes('://ais-dev-');
  const isPreSessionUrl = lowerShareUrl.includes('://ais-pre-');
  const isStudioUrl = lowerShareUrl.includes('aistudio.google.com');
  const isPreviewEnvUrl = isDevSessionUrl || isPreSessionUrl || isStudioUrl;
  const isDead404 = urlCheckState === 'not_found';
  const isRestricted = urlCheckState === 'restricted';
  const hasVerifiedPublicUrl =
    urlCheckState === 'ok' &&
    !isPreviewEnvUrl &&
    !isLocalhostUrl(shareUrl);
  const showPreviewSetupNotice = !hasVerifiedPublicUrl && isPreviewEnvUrl;
  const showCustomUrlErrorBanner =
    !hasVerifiedPublicUrl && !isPreviewEnvUrl && (isRestricted || isDead404);
  const needsPublish = !cloudMeta || hasUnpublishedChanges;

  const handleUrlChange = (val: string) => {
    setShareUrl(val);
    setUrlCheckCode(0);
    const trimmed = val.trim();
    if (trimmed && /^https?:\/\//i.test(trimmed) && !isPrivatePreviewOrStudioUrl(trimmed)) {
      safeLocalSet(CUSTOM_SHARE_URL_KEY, trimmed);
      setUrlCheckState(isPublicCustomHttpsUrl(trimmed) && !isRunAppHttpsUrl(trimmed) ? 'ok' : 'idle');
    } else {
      setUrlCheckState('idle');
      if (!trimmed) {
        safeLocalRemove(CUSTOM_SHARE_URL_KEY);
      }
    }
  };

  const handleUseDevSessionUrl = async () => {
    const target = effectiveDevUrl || currentOriginUrl;
    safeLocalRemove(CUSTOM_SHARE_URL_KEY);
    setShareUrl(target);
    await verifyCurrentUrl(target);
  };

  const handleTestSharedPreviewUrl = async () => {
    const target = effectivePreUrl;
    if (!target) return;
    setShareUrl(target);
    setUrlCheckState('checking');
    const data = await probeUrl(target);
    if (data) {
      setSharedPreReachable(data.reachable);
      setSharedPreReason(data.reason || '');
      setSharedPreStatusCode(data.status || 0);
      setUrlCheckCode(data.status || 0);
      if (data.reachable) {
        safeLocalSet(CUSTOM_SHARE_URL_KEY, target);
        setUrlCheckState('ok');
      } else if (data.reason === 'auth_required' || data.status === 401 || data.status === 403) {
        setUrlCheckState('restricted');
      } else if (data.status === 404 || data.reason === 'not_published') {
        setUrlCheckState('not_found');
      } else {
        setUrlCheckState('error');
      }
    } else {
      setUrlCheckState('error');
    }
  };

  const handlePublishNow = async () => {
    setPublishError(null);
    setPublishSuccessMsg(null);
    try {
      if (!googleUser) {
        const res = await loginWithGoogle();
        if (!res) return;
      }
      const meta = await publishToCloud();
      setPublishSuccessMsg(
        `¡Programación publicada en la nube! (${meta.totalCollaborators} colaboradores · ${meta.totalShifts} turnos)`
      );
    } catch (err: any) {
      setPublishError(formatCloudPermissionError(err));
    }
  };

  const handleCopyLink = async () => {
    const textToCopy = shareUrl.trim();
    if (!textToCopy) return;
    try {
      await navigator.clipboard.writeText(textToCopy);
      setCopied(true);
      setTimeout(() => setCopied(false), 2500);
    } catch {
      try {
        if (urlInputRef.current) {
          urlInputRef.current.focus();
          urlInputRef.current.select();
          urlInputRef.current.setSelectionRange(0, textToCopy.length);
          const ok = document.execCommand('copy');
          if (ok) {
            setCopied(true);
            setTimeout(() => setCopied(false), 2500);
            return;
          }
        }
        const temp = document.createElement('textarea');
        temp.value = textToCopy;
        temp.setAttribute('readonly', '');
        temp.style.position = 'fixed';
        temp.style.opacity = '0';
        document.body.appendChild(temp);
        temp.select();
        document.execCommand('copy');
        document.body.removeChild(temp);
        setCopied(true);
        setTimeout(() => setCopied(false), 2500);
      } catch {
        urlInputRef.current?.select();
      }
    }
  };

  const handleDownloadQrPng = () => {
    const svgEl = qrContainerRef.current?.querySelector('svg');
    if (!svgEl) return;

    const svgData = new XMLSerializer().serializeToString(svgEl);
    const svgBlob = new Blob([svgData], { type: 'image/svg+xml;charset=utf-8' });
    const url = URL.createObjectURL(svgBlob);

    const img = new Image();
    img.onload = () => {
      const canvas = document.createElement('canvas');
      const width = 720;
      const height = 880;
      canvas.width = width;
      canvas.height = height;
      const ctx = canvas.getContext('2d');
      if (!ctx) return;

      // Fondo blanco limpio
      ctx.fillStyle = '#FFFFFF';
      ctx.fillRect(0, 0, width, height);

      // Franja superior roja Grupo QBCo
      ctx.fillStyle = '#DC2626';
      ctx.fillRect(0, 0, width, 18);

      // Título corporativo
      ctx.fillStyle = '#171717';
      ctx.font = 'bold 34px system-ui, -apple-system, sans-serif';
      ctx.textAlign = 'center';
      ctx.fillText('CONSULTA TUS TURNOS', width / 2, 92);

      ctx.fillStyle = '#525252';
      ctx.font = '20px system-ui, -apple-system, sans-serif';
      ctx.fillText('Grupo QBCo · Escanea el código QR con tu celular', width / 2, 132);

      // Código QR centrado
      const qrSize = 500;
      const qrX = (width - qrSize) / 2;
      const qrY = 175;
      ctx.drawImage(img, qrX, qrY, qrSize, qrSize);

      // Instrucción inferior
      ctx.fillStyle = '#DC2626';
      ctx.font = 'bold 22px system-ui, -apple-system, sans-serif';
      ctx.fillText('Digita tu número de cédula para ver tu horario', width / 2, 740);

      ctx.fillStyle = '#737373';
      ctx.font = '15px monospace';
      ctx.fillText(shareUrl.slice(0, 68), width / 2, 790);

      URL.revokeObjectURL(url);

      const pngUrl = canvas.toDataURL('image/png');
      const a = document.createElement('a');
      a.href = pngUrl;
      a.download = 'QR_Consulta_Turnos_QBCo.png';
      a.click();
    };
    img.src = url;
  };

  const whatsappShareHref = `https://wa.me/?text=${encodeURIComponent(
    `¡Hola! Ya está publicada la programación oficial de turnos Grupo QBCo. Consulta tus fechas, línea, funciones y horario ingresando tu cédula en este enlace:\n${shareUrl}`
  )}`;

  return (
    <div
      className="fixed inset-0 z-50 overflow-y-auto bg-neutral-900/60 backdrop-blur-xs flex items-center justify-center p-4"
      role="dialog"
      aria-modal="true"
      aria-labelledby="share-qr-modal-title"
      onClick={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
    >
      <div className="bg-white rounded-2xl max-w-2xl w-full shadow-2xl border border-neutral-200 overflow-hidden animate-in fade-in zoom-in-95 duration-150 my-auto">
        {/* Cabecera */}
        <div className="p-5 sm:p-6 bg-white border-b border-neutral-200 border-t-4 border-t-red-600 flex items-start justify-between gap-4">
          <div className="flex items-center gap-3">
            <div className="w-10 h-10 rounded-xl bg-red-600 text-white flex items-center justify-center shrink-0">
              <QrCode className="w-5 h-5" />
            </div>
            <div>
              <h2
                id="share-qr-modal-title"
                className="text-base sm:text-lg font-bold text-neutral-950"
              >
                Compartir App con Colaboradores (Link y QR)
              </h2>
              <p className="text-xs text-neutral-500">
                Envía el enlace público por WhatsApp o descarga el código QR para cartelera de planta
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="text-neutral-400 hover:text-neutral-700 p-1.5 rounded-lg hover:bg-neutral-100 transition-colors cursor-pointer"
            aria-label="Cerrar modal"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        {/* Contenido */}
        <div className="p-5 sm:p-6 space-y-5 max-h-[80vh] overflow-y-auto">
          {/* Estado de Publicación en la Nube */}
          <div
            className={`rounded-xl p-4 border flex flex-col sm:flex-row sm:items-center justify-between gap-3 ${
              needsPublish
                ? 'bg-amber-50 border-amber-200 text-amber-950'
                : 'bg-emerald-50 border-emerald-200 text-emerald-950'
            }`}
          >
            <div className="flex items-start gap-2.5">
              {needsPublish ? (
                <AlertTriangle className="w-5 h-5 text-amber-600 shrink-0 mt-0.5" />
              ) : (
                <CheckCircle2 className="w-5 h-5 text-emerald-600 shrink-0 mt-0.5" />
              )}
              <div className="text-xs space-y-0.5">
                <p className="font-bold">
                  {needsPublish
                    ? 'Paso 1 · Falta guardar tus cambios en la nube'
                    : 'Paso 1 · Base de turnos publicada en la nube'}
                </p>
                <p className={needsPublish ? 'text-amber-800' : 'text-emerald-800'}>
                  {needsPublish
                    ? `Tienes ${collaborators.length} colaboradores y ${shifts.length} turnos cargados localmente. Mientras no publiques, otros celulares seguirán viendo la versión anterior (${cloudMeta?.lastSyncTime || 'sin publicación en la nube'}).`
                    : `${cloudMeta?.totalCollaborators || 0} colaboradores · ${cloudMeta?.totalShifts || 0} turnos listos para consultar.`}
                </p>
              </div>
            </div>

            <button
              type="button"
              onClick={handlePublishNow}
              disabled={isPublishing}
              className={`inline-flex items-center justify-center gap-1.5 px-4 py-2 rounded-lg text-xs font-bold shrink-0 cursor-pointer transition-colors shadow-2xs disabled:opacity-50 ${
                needsPublish
                  ? 'bg-red-600 hover:bg-red-700 text-white'
                  : 'bg-white hover:bg-emerald-100 text-emerald-800 border border-emerald-300'
              }`}
            >
              {isPublishing ? (
                <RefreshCw className="w-3.5 h-3.5 animate-spin" />
              ) : (
                <CloudUpload className="w-3.5 h-3.5" />
              )}
              <span>
                {isPublishing
                  ? 'Publicando...'
                  : !googleUser
                  ? 'Conectar Google y Publicar'
                  : needsPublish
                  ? 'Publicar Turnos Ahora'
                  : 'Re-publicar'}
              </span>
            </button>
          </div>

          {publishError && (
            <div className="p-3 rounded-xl bg-red-50 border border-red-200 text-xs text-red-900 font-medium">
              {publishError}
            </div>
          )}

          {publishSuccessMsg && (
            <div className="p-3 rounded-xl bg-emerald-50 border border-emerald-200 text-xs text-emerald-900 font-semibold">
              {publishSuccessMsg}
            </div>
          )}

          {/* Paso 2: Nota informativa no bloqueante cuando se usa una vista previa privada de AI Studio */}
          {showPreviewSetupNotice && (
            <div className="p-3.5 rounded-xl bg-amber-50 border border-amber-200 text-xs text-amber-950 space-y-2">
              <div className="flex items-start gap-2.5">
                <Globe className="w-4 h-4 text-amber-700 shrink-0 mt-0.5" />
                <div className="space-y-1.5">
                  <p className="font-bold text-amber-950">
                    Por qué dice «Acceso restringido» en celulares ({isPreSessionUrl ? 'ais-pre' : 'ais-dev'})
                  </p>
                  <p className="text-amber-900 leading-relaxed">
                    Google AI Studio bloquea los enlaces de vista previa (<code className="font-mono font-semibold">ais-dev</code> / <code className="font-mono font-semibold">ais-pre</code>) fuera de tu cuenta. No se puede quitar desde el código; necesitas una URL pública:
                  </p>
                  <ol className="list-decimal list-inside space-y-1 text-amber-900">
                    <li><strong>Opción gratis (sin tarjeta):</strong> Sube el proyecto con <strong>GitHub</strong> y publícalo gratis en <strong>Vercel</strong>, <strong>Netlify</strong> o <strong>Cloudflare Pages</strong> (ya quedaron listos <code className="font-mono font-semibold">vercel.json</code> y <code className="font-mono font-semibold">netlify.toml</code>).</li>
                    <li><strong>Opción directa:</strong> Pulsa <strong>Publish</strong> en AI Studio (pide facturación en Cloud Run).</li>
                    <li>Pega esa nueva URL pública abajo (ej. <code className="font-mono font-semibold">https://tu-app.vercel.app</code>) y el QR y el botón <strong>Copiar</strong> se actualizarán a verde.</li>
                  </ol>
                </div>
              </div>
            </div>
          )}

          {/* Diagnóstico solo si una URL personalizada externa responde HTTP 404 o 401/403 */}
          {showCustomUrlErrorBanner && (
            <div className="p-4 rounded-xl bg-red-50 border border-red-200 text-xs text-red-950 space-y-1.5">
              <div className="flex items-start gap-2.5">
                <ShieldAlert className="w-4 h-4 text-red-600 shrink-0 mt-0.5" />
                <div className="space-y-1">
                  <p className="font-bold text-red-900">
                    {isRestricted
                      ? 'Esta URL respondió Acceso restringido (requiere inicio de sesión)'
                      : `Esta URL respondió HTTP ${urlCheckCode || 404} (página no encontrada)`}
                  </p>
                  <p className="text-red-900/90 leading-relaxed">
                    Verifica que hayas copiado el enlace público completo generado por <strong>Publish</strong> en AI Studio (<code className="font-mono font-semibold">https://...run.app</code>) y vuelve a pulsar <em>&laquo;Re-verificar enlace&raquo;</em>.
                  </p>
                </div>
              </div>
            </div>
          )}

          {/* Bloque Principal: QR + Enlace */}
          <div className="grid grid-cols-1 md:grid-cols-12 gap-5 items-center">
            {/* Tarjeta QR */}
            <div className="md:col-span-5 flex flex-col items-center justify-center bg-neutral-50 border border-neutral-200 rounded-2xl p-5 space-y-3">
              <div
                ref={qrContainerRef}
                className="bg-white p-3 rounded-xl border border-neutral-200 shadow-2xs"
              >
                <QRCodeSVG
                  value={shareUrl.trim() || 'https://example.com'}
                  size={190}
                  level="M"
                  fgColor="#171717"
                  bgColor="#FFFFFF"
                />
              </div>
              <p className="text-[11px] font-semibold text-neutral-600 text-center">
                QR permanente · Se actualiza automáticamente cada vez que publicas un nuevo Excel
              </p>
              <div className="flex flex-wrap items-center justify-center gap-2 w-full">
                <button
                  type="button"
                  onClick={handleDownloadQrPng}
                  disabled={!hasShareUrl}
                  className="flex-1 inline-flex items-center justify-center gap-1.5 px-3 py-2 bg-red-600 hover:bg-red-700 disabled:bg-neutral-300 disabled:text-neutral-500 disabled:cursor-not-allowed text-white text-xs font-bold rounded-lg transition-colors cursor-pointer shadow-2xs"
                >
                  <Download className="w-3.5 h-3.5" />
                  <span>Descargar QR (PNG)</span>
                </button>
                <button
                  type="button"
                  onClick={() => window.print()}
                  disabled={!hasShareUrl}
                  className="inline-flex items-center justify-center gap-1.5 px-3 py-2 bg-white hover:bg-neutral-100 disabled:opacity-45 disabled:cursor-not-allowed text-neutral-700 border border-neutral-300 text-xs font-semibold rounded-lg transition-colors cursor-pointer"
                  title="Imprimir página"
                >
                  <Printer className="w-3.5 h-3.5" />
                </button>
              </div>
            </div>

            {/* Enlace Directo y Botones de Difusión */}
            <div className="md:col-span-7 space-y-3.5">
              <div className="space-y-1.5">
                <div className="flex items-center justify-between gap-2">
                  <label htmlFor="share-app-url" className="text-xs font-bold text-neutral-800 uppercase tracking-wider block">
                    Enlace de la Aplicación:
                  </label>
                  {urlCheckState === 'checking' && (
                    <span className="inline-flex items-center gap-1 text-[11px] font-semibold text-neutral-500">
                      <RefreshCw className="w-3 h-3 animate-spin" />
                      Verificando...
                    </span>
                  )}
                  {hasVerifiedPublicUrl && (
                    <span className="inline-flex items-center gap-1 text-[11px] font-bold text-emerald-700">
                      <CheckCircle2 className="w-3.5 h-3.5" />
                      Enlace público activo
                    </span>
                  )}
                  {isPreviewEnvUrl && urlCheckState !== 'checking' && (
                    <span className="inline-flex items-center gap-1 text-[11px] font-bold text-amber-700">
                      <AlertTriangle className="w-3.5 h-3.5" />
                      Vista previa privada
                    </span>
                  )}
                  {!isPreviewEnvUrl && urlCheckState === 'restricted' && (
                    <span className="inline-flex items-center gap-1 text-[11px] font-bold text-red-700">
                      <ShieldAlert className="w-3.5 h-3.5" />
                      Acceso restringido
                    </span>
                  )}
                  {!isPreviewEnvUrl && urlCheckState === 'not_found' && (
                    <span className="inline-flex items-center gap-1 text-[11px] font-bold text-red-700">
                      <AlertTriangle className="w-3.5 h-3.5" />
                      HTTP {urlCheckCode || 404} no encontrado
                    </span>
                  )}
                </div>

                <div className="flex items-stretch gap-2">
                  <input
                    ref={urlInputRef}
                    id="share-app-url"
                    type="url"
                    value={shareUrl}
                    onChange={(e) => handleUrlChange(e.target.value)}
                    onBlur={() => verifyCurrentUrl(shareUrl)}
                    placeholder="https://tu-app.vercel.app o https://...run.app"
                    className="flex-1 text-xs p-2.5 bg-neutral-50 border border-neutral-300 rounded-lg focus:bg-white focus:outline-none focus:ring-2 focus:ring-red-600 font-mono"
                  />
                  <button
                    type="button"
                    onClick={handleCopyLink}
                    disabled={!hasShareUrl}
                    title="Copiar enlace"
                    className={`px-3.5 py-2 rounded-lg text-xs font-bold flex items-center gap-1.5 transition-colors shrink-0 ${
                      !hasShareUrl
                        ? 'bg-neutral-200 text-neutral-500 cursor-not-allowed'
                        : copied
                        ? 'bg-emerald-600 text-white cursor-pointer'
                        : 'bg-neutral-900 hover:bg-neutral-800 text-white cursor-pointer'
                    }`}
                  >
                    {copied ? <Check className="w-3.5 h-3.5" /> : <Copy className="w-3.5 h-3.5" />}
                    <span>{copied ? '¡Copiado!' : 'Copiar'}</span>
                  </button>
                </div>

                {/* Botones rápidos de verificación y cambio de URL */}
                <div className="flex flex-wrap items-center gap-2 pt-1">
                  <button
                    type="button"
                    onClick={() => verifyCurrentUrl(shareUrl)}
                    disabled={urlCheckState === 'checking' || !shareUrl.trim()}
                    className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold bg-neutral-100 hover:bg-neutral-200 text-neutral-800 border border-neutral-300 rounded-md transition-colors cursor-pointer disabled:opacity-50"
                  >
                    <RefreshCw className={`w-3 h-3 ${urlCheckState === 'checking' ? 'animate-spin' : ''}`} />
                    <span>Re-verificar enlace</span>
                  </button>

                  {effectiveDevUrl && !isDevSessionUrl && (
                    <button
                      type="button"
                      onClick={handleUseDevSessionUrl}
                      className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold bg-neutral-100 hover:bg-neutral-200 text-neutral-800 border border-neutral-300 rounded-md transition-colors cursor-pointer"
                    >
                      <span>Usar enlace activo de tu sesión</span>
                    </button>
                  )}

                  {effectivePreUrl && shareUrl !== effectivePreUrl && (
                    <button
                      type="button"
                      onClick={handleTestSharedPreviewUrl}
                      className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold bg-neutral-100 hover:bg-neutral-200 text-neutral-800 border border-neutral-300 rounded-md transition-colors cursor-pointer"
                    >
                      <span>Probar enlace compartido (ais-pre)</span>
                    </button>
                  )}
                </div>

                <p className="text-[11px] text-neutral-500 flex items-center gap-1.5 pt-0.5">
                  <Globe className="w-3.5 h-3.5 text-neutral-400 shrink-0" />
                  <span>
                    Cuando publiques la app en Vercel, Netlify, Firebase Hosting o Cloud Run, pega aquí la URL pública (<code className="font-mono">https://...</code>) para generar el link y el QR definitivos.
                  </span>
                </p>
              </div>

              <div className="bg-neutral-50 border border-neutral-200 rounded-xl p-3.5 space-y-1.5 text-xs text-neutral-700">
                <p className="font-bold text-neutral-900">¿Cómo funciona para el colaborador?</p>
                <ul className="space-y-1 list-disc list-inside text-neutral-600">
                  <li>Al abrir el link o escanear el QR verán únicamente la pantalla de consulta (sin opciones de administrador).</li>
                  <li>Solo digitan su número de cédula y ven sus fechas, líneas, funciones, jefe asignado y horarios reales.</li>
                </ul>
              </div>

              <div className="flex flex-wrap items-center gap-2 pt-1">
                {hasShareUrl ? (
                  <a
                    href={whatsappShareHref}
                    target="_blank"
                    rel="noopener noreferrer"
                    className="flex-1 inline-flex items-center justify-center gap-2 px-4 py-2.5 bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-bold rounded-xl transition-colors shadow-2xs"
                  >
                    <Share2 className="w-4 h-4" />
                    <span>Enviar Enlace por WhatsApp</span>
                  </a>
                ) : (
                  <button
                    type="button"
                    disabled
                    className="flex-1 inline-flex items-center justify-center gap-2 px-4 py-2.5 bg-neutral-200 text-neutral-500 text-xs font-bold rounded-xl cursor-not-allowed"
                  >
                    <Share2 className="w-4 h-4" />
                    <span>Enviar Enlace por WhatsApp</span>
                  </button>
                )}

                <a
                  href={shareUrl.trim() || '#'}
                  target="_blank"
                  rel="noopener noreferrer"
                  aria-disabled={!hasShareUrl}
                  className={`inline-flex items-center justify-center gap-1.5 px-3.5 py-2.5 bg-white hover:bg-neutral-100 text-neutral-700 border border-neutral-300 text-xs font-semibold rounded-xl transition-colors ${
                    !hasShareUrl ? 'opacity-50 pointer-events-none' : ''
                  }`}
                >
                  <ExternalLink className="w-3.5 h-3.5" />
                  <span>Abrir Link</span>
                </a>
              </div>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};
