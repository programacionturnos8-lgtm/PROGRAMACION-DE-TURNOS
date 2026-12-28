import React, { useState } from 'react';
import { Lock, ShieldCheck, X, KeyRound, AlertCircle, ArrowRight } from 'lucide-react';
import { useShifts } from '../context/ShiftContext';
import { safeSessionSet } from '../utils/safeStorage';

interface AdminLoginModalProps {
  isOpen: boolean;
  onClose: () => void;
  onSuccess: () => void;
}

export const AdminLoginModal: React.FC<AdminLoginModalProps> = ({
  isOpen,
  onClose,
  onSuccess
}) => {
  const [pinInput, setPinInput] = useState('');
  const [errorMsg, setErrorMsg] = useState<string | null>(null);
  const { loginWithGoogle, googleUser, isLoading } = useShifts();

  if (!isOpen) return null;

  const handlePinSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    setErrorMsg(null);

    // Claves maestras aceptadas para el administrador de planta
    const validPins = ['admin2026', 'turnos2026', 'admin123', 'admin'];

    if (validPins.includes(pinInput.trim().toLowerCase())) {
      safeSessionSet('turnos_admin_auth', 'true');
      onSuccess();
    } else {
      setErrorMsg('Clave de administrador incorrecta. Por favor intenta de nuevo.');
    }
  };

  const handleGoogleAdminLogin = async () => {
    setErrorMsg(null);
    try {
      const res = await loginWithGoogle();
      if (res) {
        safeSessionSet('turnos_admin_auth', 'true');
        onSuccess();
      }
    } catch (err: any) {
      if (!err.message?.includes('popup-closed-by-user')) {
        setErrorMsg(err.message || 'Error al iniciar sesión con Google.');
      }
    }
  };

  return (
    <div className="fixed inset-0 z-50 overflow-y-auto bg-slate-900/60 backdrop-blur-xs flex items-center justify-center p-4">
      <div className="bg-white rounded-2xl max-w-md w-full shadow-2xl border border-neutral-200 overflow-hidden animate-in fade-in zoom-in-95 duration-150">
        {/* Cabecera del modal con logo Grupo QBCo */}
        <div className="p-6 bg-white border-b border-neutral-200 border-t-4 border-t-red-600 flex items-start justify-between">
          <div className="space-y-2">
            <img
              src="/assets/aistudio/image_e891f8b3.png"
              alt="Grupo QBCo"
              referrerPolicy="no-referrer"
              className="h-8 w-auto object-contain brightness-[1.06] contrast-[1.05] mix-blend-multiply"
            />
            <div>
              <h2 className="text-base font-bold text-neutral-950 flex items-center gap-1.5">
                <Lock className="w-4 h-4 text-red-600" />
                <span>Acceso Administrativo</span>
              </h2>
              <p className="text-xs text-neutral-500">
                Gestión de archivos Excel y programación de turnos
              </p>
            </div>
          </div>
          <button
            onClick={onClose}
            className="text-neutral-400 hover:text-neutral-700 p-1.5 rounded-lg hover:bg-neutral-100 transition-colors cursor-pointer"
            aria-label="Cerrar modal"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        {/* Cuerpo del formulario */}
        <div className="p-6 space-y-5">
          <p className="text-xs text-neutral-600 leading-relaxed">
            Esta sección es exclusiva para el personal autorizado de operaciones y talento humano para la carga y actualización de los archivos maestros y la programación semanal.
          </p>

          {/* Opción 1: Iniciar sesión con Google (Administrador principal o autorizado) */}
          <div className="space-y-2">
            <label className="text-xs font-bold text-neutral-700 uppercase tracking-wider block">
              Opción 1: Cuenta Google de Administrador
            </label>
            <button
              type="button"
              onClick={handleGoogleAdminLogin}
              disabled={isLoading}
              className="w-full flex items-center justify-center gap-2.5 px-4 py-2.5 bg-white border border-neutral-300 hover:border-neutral-400 hover:bg-neutral-50 text-neutral-800 text-xs font-semibold rounded-xl shadow-2xs transition-all active:scale-[0.99] cursor-pointer"
            >
              <svg className="w-4 h-4" viewBox="0 0 48 48">
                <path fill="#EA4335" d="M24 9.5c3.54 0 6.71 1.22 9.21 3.6l6.85-6.85C35.9 2.38 30.47 0 24 0 14.62 0 6.51 5.38 2.56 13.22l7.98 6.19C12.43 13.72 17.74 9.5 24 9.5z"></path>
                <path fill="#4285F4" d="M46.98 24.55c0-1.57-.15-3.09-.38-4.55H24v9.02h12.94c-.58 2.96-2.26 5.48-4.78 7.18l7.73 6c4.51-4.18 7.09-10.36 7.09-17.65z"></path>
                <path fill="#FBBC05" d="M10.53 28.59c-.48-1.45-.76-2.99-.76-4.59s.27-3.14.76-4.59l-7.98-6.19C.92 16.46 0 20.12 0 24c0 3.88.92 7.54 2.56 10.78l7.97-6.19z"></path>
                <path fill="#34A853" d="M24 48c6.48 0 11.93-2.13 15.89-5.81l-7.73-6c-2.15 1.45-4.92 2.3-8.16 2.3-6.26 0-11.57-4.22-13.47-9.91l-7.98 6.19C6.51 42.62 14.62 48 24 48z"></path>
                <path fill="none" d="M0 0h48v48H0z"></path>
              </svg>
              <span>Ingresar con Google (Administrador autorizado)</span>
            </button>
            <p className="text-[11px] text-neutral-500 leading-snug">
              Usa <span className="font-mono font-semibold text-neutral-700">programacionturnos8@gmail.com</span> o cualquier correo Google autorizado previamente en la consola.
            </p>
          </div>

          <div className="flex items-center gap-2">
            <div className="h-px bg-neutral-200 flex-1" />
            <span className="text-[11px] font-bold text-neutral-400 uppercase tracking-wider">O con clave de planta</span>
            <div className="h-px bg-neutral-200 flex-1" />
          </div>

          {/* Opción 2: Clave de acceso administrativa */}
          <form onSubmit={handlePinSubmit} className="space-y-3">
            <div>
              <label htmlFor="admin-pin" className="text-xs font-bold text-neutral-700 uppercase tracking-wider block mb-1">
                Clave de Administrador:
              </label>
              <div className="relative">
                <input
                  id="admin-pin"
                  type="password"
                  autoFocus
                  value={pinInput}
                  onChange={(e) => setPinInput(e.target.value)}
                  placeholder="Digita la clave (ej: admin2026)"
                  className="w-full h-11 pl-3.5 pr-10 text-sm bg-neutral-50 border border-neutral-300 rounded-xl focus:bg-white focus:outline-none focus:ring-2 focus:ring-red-600 transition-all font-mono"
                />
                <KeyRound className="w-4 h-4 text-neutral-400 absolute right-3 top-1/2 -translate-y-1/2" />
              </div>
            </div>

            {errorMsg && (
              <div className="p-3 rounded-lg text-xs bg-red-50 border border-red-200 text-red-800 flex items-center gap-2">
                <AlertCircle className="w-4 h-4 text-red-600 shrink-0" />
                <span>{errorMsg}</span>
              </div>
            )}

            <button
              type="submit"
              disabled={!pinInput.trim()}
              className="w-full h-11 bg-red-600 hover:bg-red-700 active:scale-[0.99] disabled:opacity-50 text-white font-bold text-xs tracking-wide rounded-xl shadow-md shadow-red-600/20 transition-all flex items-center justify-center gap-2 cursor-pointer"
            >
              <span>Acceder al Panel de Control</span>
              <ArrowRight className="w-4 h-4" />
            </button>
          </form>
        </div>

        {/* Pie de pantalla */}
        <div className="px-6 py-3 bg-neutral-50 border-t border-neutral-200 text-center text-[11px] text-neutral-500 flex items-center justify-center gap-1.5">
          <ShieldCheck className="w-3.5 h-3.5 text-red-600" />
          <span>Panel exclusivo para administradores autorizados Grupo QBCo</span>
        </div>
      </div>
    </div>
  );
};
