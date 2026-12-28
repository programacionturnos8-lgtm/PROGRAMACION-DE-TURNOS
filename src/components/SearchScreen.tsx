import React, { useState, useMemo } from 'react';
import { Search, UserCheck, AlertTriangle, ShieldCheck, X, Lock, Clock, CalendarDays } from 'lucide-react';
import { useShifts } from '../context/ShiftContext';
import { cleanCedula, cedulasEqual, areNamesMatching } from '../services/matcherService';

interface SearchScreenProps {
  onSuccessQuery: () => void;
  onOpenAdmin: () => void;
}

export const SearchScreen: React.FC<SearchScreenProps> = ({ onSuccessQuery, onOpenAdmin }) => {
  const [cedulaInput, setCedulaInput] = useState<string>('');
  const [logoError, setLogoError] = useState(false);
  const [isSearching, setIsSearching] = useState(false);

  const {
    searchByCedula,
    activeError,
    isAmbiguousError,
    lastSyncTime,
    collaborators,
    shifts,
    cloudMeta,
    hasUnpublishedChanges,
    isCloudLoading,
    resetToInitialDemoData
  } = useShifts();

  const isCloudMode = Boolean(cloudMeta && !hasUnpublishedChanges);
  const activeShiftCount = isCloudMode ? (cloudMeta?.totalShifts || 0) : shifts.length;

  const handleSearch = async (e?: React.FormEvent) => {
    if (e) e.preventDefault();
    if (!cedulaInput.trim() || isSearching) return;

    setIsSearching(true);
    try {
      const res = await searchByCedula(cedulaInput);
      if (res.success) {
        onSuccessQuery();
      }
    } finally {
      setIsSearching(false);
    }
  };

  const handleQuickSelect = async (cedula: string) => {
    if (isSearching) return;
    setCedulaInput(cedula);
    setIsSearching(true);
    try {
      const res = await searchByCedula(cedula);
      if (res.success) {
        onSuccessQuery();
      }
    } finally {
      setIsSearching(false);
    }
  };

  const sampleCollaborators = useMemo(() => {
    const targetCedulas = ['1098765436', '1098765432', '1098765433'];
    const preferred = targetCedulas
      .map(tc => collaborators.find(c => cleanCedula(c.cedula) === tc))
      .filter(Boolean) as typeof collaborators;

    if (preferred.length > 0) {
      return preferred;
    }

    if (shifts.length === 0) return collaborators.slice(0, 3);
    const withShifts = collaborators.filter(c => {
      return shifts.some(
        s => (s.cedula && cedulasEqual(s.cedula, c.cedula)) ||
             (!s.cedula && areNamesMatching(s.nombreColaborador, c.nombreCompleto).match)
      );
    });
    if (withShifts.length > 0) return withShifts.slice(0, 3);
    return collaborators.slice(0, 3);
  }, [collaborators, shifts]);

  return (
    <div className="min-h-[calc(100vh-4rem)] bg-gradient-to-b from-white via-neutral-50 to-neutral-100/70 flex flex-col justify-between py-8 sm:py-12 px-4 sm:px-6">
      <div className="max-w-5xl mx-auto w-full my-auto grid grid-cols-1 lg:grid-cols-12 gap-8 lg:gap-12 items-center">
        {/* Columna Izquierda / Cabecera Corporativa con Logo Grupo QBCo */}
        <div className="lg:col-span-5 text-center lg:text-left space-y-5">
          {/* Logo Grupo QBCo en recuadro blanco limpio */}
          <div className="inline-flex items-center justify-center bg-white px-6 py-4 rounded-2xl border border-neutral-200 shadow-xs">
            {!logoError ? (
              <img
                src="/assets/aistudio/image_e891f8b3.png"
                alt="Grupo QBCo - Quality Brands Company"
                referrerPolicy="no-referrer"
                onError={() => setLogoError(true)}
                className="h-14 sm:h-16 w-auto object-contain brightness-[1.06] contrast-[1.05] mix-blend-multiply"
              />
            ) : (
              <div className="text-left">
                <span className="block text-xs font-bold tracking-widest text-neutral-600 uppercase">Grupo</span>
                <span className="text-2xl font-black tracking-tight text-neutral-900">
                  QBCo<span className="text-red-600">.</span>
                </span>
              </div>
            )}
          </div>

          <div className="space-y-3">
            <div className="w-12 h-1 bg-red-600 rounded-full mx-auto lg:mx-0" />
            <h1 className="text-3xl sm:text-4xl font-extrabold tracking-tight text-neutral-950 text-balance">
              CONSULTA TUS TURNOS
            </h1>
            <p className="text-base sm:text-lg text-neutral-600 font-medium leading-relaxed max-w-md mx-auto lg:mx-0">
              Conoce dónde y cuándo estarás trabajando
            </p>
          </div>

          {/* Información de estado sin cápsulas ni puntos decorativos */}
          <div className="pt-2 border-t border-neutral-200/80 space-y-2 text-xs text-neutral-600 max-w-md mx-auto lg:mx-0">
            <div className="flex flex-wrap items-center justify-center lg:justify-start gap-2 font-medium text-neutral-700">
              <span className="inline-flex items-center gap-1.5">
                <CalendarDays className="w-3.5 h-3.5 text-red-600" />
                <span>
                  {isCloudLoading
                    ? 'Sincronizando programación oficial...'
                    : activeShiftCount > 0
                    ? `Programación oficial activa (${activeShiftCount} turnos)`
                    : 'Programación pendiente de carga'}
                </span>
              </span>
              <span aria-hidden="true" className="text-neutral-300">·</span>
              <span className="inline-flex items-center gap-1.5">
                <Clock className="w-3.5 h-3.5 text-red-600" />
                <span>Horarios y líneas de producción</span>
              </span>
            </div>
            <p className="text-[11px] text-neutral-500">
              {lastSyncTime}
            </p>
          </div>
        </div>

        {/* Columna Derecha: Tarjeta principal de consulta por cédula */}
        <div className="lg:col-span-7 w-full max-w-xl mx-auto lg:max-w-none">
          <div className="bg-white rounded-2xl border border-neutral-200 shadow-sm p-6 sm:p-8">
            {hasUnpublishedChanges && (
              <div className="mb-5 p-3.5 rounded-xl bg-amber-50 border border-amber-200 text-xs text-amber-950 flex flex-col sm:flex-row sm:items-center justify-between gap-2.5">
                <div className="flex items-start gap-2">
                  <AlertTriangle className="w-4 h-4 text-amber-600 shrink-0 mt-0.5" />
                  <div>
                    <p className="font-bold text-amber-900">Vista previa local (sin publicar en Link/QR)</p>
                    <p className="text-amber-800 mt-0.5">
                      Los cambios recientes solo se ven en este navegador. Otros celulares seguirán viendo la programación anterior hasta que publiques en la nube.
                    </p>
                  </div>
                </div>
                <button
                  type="button"
                  onClick={onOpenAdmin}
                  className="px-3 py-1.5 bg-red-600 hover:bg-red-700 text-white font-bold rounded-lg shrink-0 cursor-pointer self-start sm:self-center"
                >
                  Ir a Publicar
                </button>
              </div>
            )}

            <form onSubmit={handleSearch} className="space-y-5">
              <div>
                <label htmlFor="cedula-input" className="block text-sm font-semibold text-neutral-800 mb-2">
                  Número de Cédula del Colaborador
                </label>

                <div className="relative">
                  <input
                    id="cedula-input"
                    type="text"
                    inputMode="numeric"
                    autoFocus
                    value={cedulaInput}
                    onChange={(e) => setCedulaInput(e.target.value)}
                    placeholder="Ej: 1098765436"
                    className="w-full h-14 pl-4 pr-12 text-lg sm:text-xl font-mono-numbers font-semibold text-neutral-900 bg-neutral-50 border border-neutral-300 rounded-xl focus:bg-white focus:outline-none focus:ring-2 focus:ring-red-600 focus:border-red-600 transition-all placeholder:text-neutral-400 placeholder:font-normal placeholder:text-base"
                  />

                  {cedulaInput && (
                    <button
                      type="button"
                      onClick={() => setCedulaInput('')}
                      className="absolute right-2 top-1/2 -translate-y-1/2 min-w-[44px] min-h-[44px] flex items-center justify-center text-neutral-400 hover:text-neutral-700 rounded-lg cursor-pointer"
                      aria-label="Borrar cédula"
                    >
                      <X className="w-5 h-5" />
                    </button>
                  )}
                </div>
                <p className="mt-2 text-xs text-neutral-500">
                  Digita tu número sin puntos, comas ni espacios.
                </p>
              </div>

              {/* Mensaje de error / advertencia de ambigüedad */}
              {activeError && (
                <div
                  className={`p-4 rounded-xl text-sm border flex items-start gap-3 ${
                    isAmbiguousError
                      ? 'bg-amber-50 border-amber-200 text-amber-900'
                      : 'bg-red-50 border-red-200 text-red-900'
                  }`}
                >
                  <AlertTriangle className={`w-5 h-5 shrink-0 mt-0.5 ${isAmbiguousError ? 'text-amber-600' : 'text-red-600'}`} />
                  <div className="space-y-2 flex-1">
                    <p className="font-semibold">
                      {isAmbiguousError ? 'Alerta de Homónimo / Ambigüedad' : 'No se pudo completar la consulta'}
                    </p>
                    <p className="text-xs sm:text-sm leading-relaxed">{activeError}</p>
                    <div className="flex flex-wrap items-center gap-2 pt-1">
                      <button
                        type="button"
                        onClick={resetToInitialDemoData}
                        className="text-xs font-bold text-red-700 bg-white border border-red-200 hover:bg-red-50 px-3 py-1.5 min-h-[36px] rounded-md transition-colors cursor-pointer"
                      >
                        Restablecer base oficial de prueba
                      </button>
                      {isAmbiguousError && (
                        <button
                          type="button"
                          onClick={onOpenAdmin}
                          className="text-xs font-semibold text-amber-800 underline hover:text-amber-950 inline-block cursor-pointer"
                        >
                          Contactar a Talento Humano / Administrador &rarr;
                        </button>
                      )}
                    </div>
                  </div>
                </div>
              )}

              {/* Botón principal en rojo corporativo QBCo optimizado para touch */}
              <button
                type="submit"
                disabled={!cedulaInput.trim() || isSearching}
                className="w-full h-14 bg-red-600 hover:bg-red-700 active:scale-[0.99] disabled:opacity-50 disabled:pointer-events-none text-white font-bold text-base sm:text-lg tracking-wide rounded-xl shadow-md shadow-red-600/20 transition-all flex items-center justify-center gap-2.5 cursor-pointer focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-red-600 focus-visible:ring-offset-2"
              >
                <Search className="w-5 h-5" />
                <span>{isSearching ? 'CONSULTANDO TURNOS...' : 'CONSULTAR MIS TURNOS'}</span>
              </button>
            </form>

            {/* Accesos rápidos de prueba (ocultos cuando hay programación real publicada en la nube) */}
            {!isCloudMode && (
              <div className="mt-6 pt-6 border-t border-neutral-100">
                <div className="flex items-center justify-between mb-3">
                  <span className="text-xs font-semibold text-neutral-600">
                    Colaboradores con turnos activos (clic para consultar):
                  </span>
                </div>

                <div className="flex flex-col gap-2">
                  {sampleCollaborators.map((c) => (
                    <button
                      key={c.cedula}
                      type="button"
                      onClick={() => handleQuickSelect(c.cedula)}
                      className="flex items-center justify-between text-left px-3.5 py-2.5 min-h-[48px] rounded-xl bg-neutral-50/70 hover:bg-red-50/70 border border-neutral-200/80 hover:border-red-200 transition-colors group cursor-pointer"
                    >
                      <div className="flex items-center gap-2.5 truncate">
                        <UserCheck className="w-4 h-4 text-red-600 shrink-0" />
                        <span className="text-xs sm:text-sm font-semibold text-neutral-800 truncate group-hover:text-red-700">
                          {c.nombreCompleto}
                        </span>
                      </div>
                      <span className="font-mono-numbers text-xs font-medium text-neutral-500 group-hover:text-red-700 shrink-0 ml-3">
                        {c.cedula}
                      </span>
                    </button>
                  ))}
                </div>
              </div>
            )}
          </div>

          <div className="mt-4 flex items-center justify-center lg:justify-start gap-2 text-xs text-neutral-500 px-1">
            <ShieldCheck className="w-4 h-4 text-red-600 shrink-0" />
            <span>Cruce automático con Maestro de Colaboradores y Tabla de Equivalencias</span>
          </div>
        </div>
      </div>

      {/* Footer corporativo limpio con acceso discreto para Administración */}
      <footer className="text-center text-xs text-neutral-500 mt-10 space-y-2 border-t border-neutral-200/70 pt-6 max-w-5xl mx-auto w-full">
        <p className="font-medium text-neutral-600">
          Grupo QBCo · Sistema Institucional de Consulta de Turnos Operativos
        </p>
        <div>
          <button
            type="button"
            onClick={onOpenAdmin}
            className="inline-flex items-center gap-1.5 text-xs text-neutral-500 hover:text-red-700 transition-colors py-1.5 px-3 rounded-lg hover:bg-red-50/70 cursor-pointer"
          >
            <Lock className="w-3.5 h-3.5" />
            <span>Acceso Administrativo (Gestión de Archivos Excel y Turnos)</span>
          </button>
        </div>
      </footer>
    </div>
  );
};
