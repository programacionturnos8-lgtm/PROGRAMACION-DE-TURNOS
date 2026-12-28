import React, { useState } from 'react';
import { Lock, ShieldCheck } from 'lucide-react';
import { useShifts } from '../context/ShiftContext';

interface HeaderProps {
  onOpenAdmin: () => void;
  onOpenEquivalences: () => void;
  onGoHome: () => void;
  activeView: 'search' | 'results' | 'admin' | 'equivalences';
  isAdminAuthenticated: boolean;
}

export const Header: React.FC<HeaderProps> = ({
  onOpenAdmin,
  onOpenEquivalences,
  onGoHome,
  activeView,
  isAdminAuthenticated
}) => {
  const { alerts } = useShifts();
  const [logoError, setLogoError] = useState(false);
  const unreadAlertsCount = alerts.filter(a => a.nivel === 'alto' || a.nivel === 'medio').length;

  return (
    <header className="sticky top-0 z-30 bg-white border-b border-neutral-200 border-t-[3px] border-t-red-600">
      <div className="max-w-6xl mx-auto px-4 sm:px-6 h-16 flex items-center justify-between gap-8">
        {/* Zone 1: Brand Wordmark / Logo Grupo QBCo */}
        <button
          onClick={onGoHome}
          className="flex items-center text-left focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-red-600 rounded-lg py-1 cursor-pointer whitespace-nowrap shrink-0"
          aria-label="Inicio Grupo QBCo"
        >
          {!logoError ? (
            <img
              src="/assets/aistudio/image_e891f8b3.png"
              alt="Grupo QBCo - Quality Brands Company"
              referrerPolicy="no-referrer"
              onError={() => setLogoError(true)}
              className="h-9 sm:h-10 w-auto object-contain brightness-[1.06] contrast-[1.05] mix-blend-multiply"
            />
          ) : (
            <span className="text-lg font-extrabold tracking-tight text-neutral-900 whitespace-nowrap">
              GRUPO <span className="text-red-600">QBCo.</span>
            </span>
          )}
        </button>

        {/* Zone 2: Navigation Links */}
        <nav className="hidden md:flex items-center gap-7 text-sm font-medium text-neutral-600">
          <button
            onClick={onGoHome}
            className={`transition-colors whitespace-nowrap shrink-0 hover:text-neutral-950 cursor-pointer py-1 ${
              activeView === 'search' || activeView === 'results'
                ? 'text-red-600 font-semibold border-b-2 border-red-600'
                : 'border-b-2 border-transparent'
            }`}
          >
            Consultar Turnos
          </button>
          <button
            onClick={onOpenEquivalences}
            className={`transition-colors whitespace-nowrap shrink-0 hover:text-neutral-950 cursor-pointer py-1 ${
              activeView === 'equivalences'
                ? 'text-red-600 font-semibold border-b-2 border-red-600'
                : 'border-b-2 border-transparent'
            }`}
          >
            Tabla de Horarios
          </button>
        </nav>

        {/* Zone 3: Primary Action */}
        <div className="flex items-center gap-2 shrink-0">
          <button
            onClick={onOpenAdmin}
            aria-label="Acceso exclusivo para el administrador de turnos"
            className={`flex items-center gap-1.5 px-3.5 min-h-[40px] text-xs font-semibold rounded-lg transition-colors whitespace-nowrap shrink-0 cursor-pointer focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-red-600 ${
              isAdminAuthenticated
                ? 'text-red-800 bg-red-50 border border-red-200 hover:bg-red-100'
                : 'text-neutral-700 hover:text-neutral-950 bg-neutral-100 hover:bg-neutral-200/80 border border-neutral-200'
            }`}
          >
            {isAdminAuthenticated ? (
              <>
                <ShieldCheck className="w-3.5 h-3.5 text-red-600" />
                <span className="hidden sm:inline">Consola Admin</span>
                <span className="sm:hidden">Admin</span>
                {unreadAlertsCount > 0 && (
                  <span className="ml-1 text-[10px] font-bold text-red-800 bg-red-100 px-1.5 py-0.2 rounded">
                    {unreadAlertsCount}
                  </span>
                )}
              </>
            ) : (
              <>
                <Lock className="w-3.5 h-3.5 text-neutral-500" />
                <span className="hidden sm:inline">Acceso Admin</span>
                <span className="sm:hidden">Admin</span>
              </>
            )}
          </button>
        </div>
      </div>
    </header>
  );
};
