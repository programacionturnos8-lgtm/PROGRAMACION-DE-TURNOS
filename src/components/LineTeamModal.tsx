import React, { useEffect, useMemo, useState } from 'react';
import {
  X,
  Users,
  Search,
  MapPin,
  Clock,
  Phone,
  UserCheck,
  Calendar
} from 'lucide-react';
import { LineTeammateRecord } from '../types/shifts';
import type { LineTeamRole } from '../services/matcherService';

interface LineTeamModalProps {
  isOpen: boolean;
  onClose: () => void;
  collaboratorName: string;
  lineasAsignadas: string[];
  personalLinea: LineTeammateRecord[];
  roleType?: LineTeamRole | null;
  roleLabel?: string;
}

function buildTelHref(phone?: string): string {
  if (!phone) return '';
  const cleaned = phone.replace(/[^0-9+]/g, '');
  return cleaned ? `tel:${cleaned}` : '';
}

export const LineTeamModal: React.FC<LineTeamModalProps> = ({
  isOpen,
  onClose,
  collaboratorName,
  lineasAsignadas,
  personalLinea,
  roleType = 'operario_productividad',
  roleLabel = 'Operario de productividad'
}) => {
  const [selectedLine, setSelectedLine] = useState<string>('all');
  const [selectedDate, setSelectedDate] = useState<string>('all');
  const [searchTerm, setSearchTerm] = useState<string>('');

  useEffect(() => {
    if (!isOpen) return;
    setSelectedLine('all');
    setSelectedDate('all');
    setSearchTerm('');

    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [isOpen, onClose]);

  const availableLines = useMemo(() => {
    const fromRoster = personalLinea.map((r) => r.linea).filter(Boolean);
    return Array.from(new Set([...fromRoster, ...lineasAsignadas].filter(Boolean)));
  }, [personalLinea, lineasAsignadas]);

  const availableDates = useMemo(() => {
    return Array.from(new Set(personalLinea.map((r) => r.fecha).filter(Boolean))).sort();
  }, [personalLinea]);

  const filteredRecords = useMemo(() => {
    const q = searchTerm.trim().toLowerCase();
    return personalLinea.filter((item) => {
      if (selectedLine !== 'all' && item.linea !== selectedLine) return false;
      if (selectedDate !== 'all' && item.fecha !== selectedDate) return false;
      if (q) {
        const hay = `${item.nombreColaborador} ${item.cargo} ${item.funciones || ''} ${item.coordinadorNombre || ''} ${item.codigoTurno}`.toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });
  }, [personalLinea, selectedLine, selectedDate, searchTerm]);

  const uniqueTeammatesCount = useMemo(() => {
    return new Set(
      filteredRecords
        .filter((r) => !r.esColaboradorActual)
        .map((r) => r.nombreColaborador.trim().toUpperCase())
    ).size;
  }, [filteredRecords]);

  if (!isOpen) return null;

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center p-3 sm:p-5 bg-neutral-950/60 backdrop-blur-[2px]"
      role="dialog"
      aria-modal="true"
      aria-labelledby="line-team-modal-title"
      onClick={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
    >
      <div className="bg-white rounded-2xl border border-neutral-200 shadow-2xl w-full max-w-5xl max-h-[90vh] flex flex-col overflow-hidden">
        {/* Cabecera institucional */}
        <div className="px-5 sm:px-6 py-4 bg-white border-b border-neutral-200 border-t-[3px] border-t-red-600 flex items-start justify-between gap-4">
          <div className="flex items-start gap-3">
            <div className="w-10 h-10 rounded-xl bg-red-50 border border-red-200 text-red-600 flex items-center justify-center shrink-0 mt-0.5">
              <Users className="w-5 h-5" />
            </div>
            <div>
              <h2
                id="line-team-modal-title"
                className="text-base sm:text-lg font-extrabold text-neutral-950 leading-tight"
              >
                {roleType === 'lider_preparacion'
                  ? 'Personal en el área de Preparación (tu turno)'
                  : 'Personal programado en tu línea (tu turno)'}
              </h2>
              <p className="text-xs text-neutral-600 mt-0.5">
                Habilitado para <span className="font-semibold text-neutral-900">{collaboratorName}</span> ({roleLabel})
              </p>
            </div>
          </div>

          <button
            type="button"
            onClick={onClose}
            aria-label="Cerrar programación de línea"
            className="min-h-[44px] min-w-[44px] inline-flex items-center justify-center text-neutral-500 hover:text-neutral-950 hover:bg-neutral-100 rounded-xl transition-colors cursor-pointer shrink-0"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        {/* Barra de filtros */}
        <div className="px-5 sm:px-6 py-3.5 bg-neutral-50 border-b border-neutral-200 space-y-3">
          <div className="grid grid-cols-1 sm:grid-cols-3 gap-2.5">
            <div className="relative">
              <Search className="w-4 h-4 text-neutral-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
              <input
                type="text"
                value={searchTerm}
                onChange={(e) => setSearchTerm(e.target.value)}
                placeholder="Buscar compañero o cargo..."
                className="w-full min-h-[40px] pl-9 pr-3 text-xs bg-white border border-neutral-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-red-600"
              />
            </div>

            <div>
              <select
                aria-label="Filtrar por línea de producción"
                value={selectedLine}
                onChange={(e) => setSelectedLine(e.target.value)}
                className="w-full min-h-[40px] px-3 text-xs bg-white border border-neutral-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-red-600 text-neutral-800 font-medium"
              >
                <option value="all">
                  {roleType === 'lider_preparacion'
                    ? `Todas en Preparación (${availableLines.length})`
                    : `Todas mis líneas (${availableLines.length})`}
                </option>
                {availableLines.map((line) => (
                  <option key={line} value={line}>
                    {line}
                  </option>
                ))}
              </select>
            </div>

            <div>
              <select
                aria-label="Filtrar por fecha"
                value={selectedDate}
                onChange={(e) => setSelectedDate(e.target.value)}
                className="w-full min-h-[40px] px-3 text-xs bg-white border border-neutral-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-red-600 text-neutral-800 font-medium font-mono-numbers"
              >
                <option value="all">Todas las fechas ({availableDates.length})</option>
                {availableDates.map((d) => (
                  <option key={d} value={d}>
                    {d}
                  </option>
                ))}
              </select>
            </div>
          </div>

          <div className="flex flex-wrap items-center justify-between gap-2 text-xs text-neutral-600">
            <span>
              Mostrando <strong className="text-neutral-950 font-mono-numbers">{filteredRecords.length}</strong> asignaciones
              {' · '}
              <strong className="text-neutral-950 font-mono-numbers">{uniqueTeammatesCount}</strong> compañeros de tu turno
            </span>
            <span className="text-[11px] text-neutral-500">
              Solo personal de tu mismo turno · No incluye descansos ni vacaciones
            </span>
          </div>
        </div>

        {/* Contenido */}
        <div className="flex-1 overflow-y-auto p-4 sm:p-6">
          {filteredRecords.length === 0 ? (
            <div className="py-12 text-center space-y-2 bg-neutral-50 rounded-xl border border-neutral-200 px-4">
              <Users className="w-8 h-8 text-neutral-400 mx-auto" />
              <p className="text-sm font-bold text-neutral-900">
                {personalLinea.length === 0
                  ? 'Aún no hay personal cargado para tu línea o turno'
                  : 'No hay otros colaboradores programados con estos filtros'}
              </p>
              <p className="text-xs text-neutral-600 max-w-md mx-auto">
                {personalLinea.length === 0
                  ? 'Si el archivo de turnos se acaba de actualizar, solicita al administrador re-publicar la programación en la nube para ver tu equipo.'
                  : `Prueba seleccionando "${roleType === 'lider_preparacion' ? 'Todas en Preparación' : 'Todas mis líneas'}", "Todas las fechas" o cambiando la búsqueda.`}
              </p>
            </div>
          ) : (
            <>
              {/* Tabla para escritorio */}
              <div className="hidden md:block border border-neutral-200 rounded-xl overflow-hidden">
                <table className="w-full text-left text-xs border-collapse">
                  <thead className="bg-neutral-100 text-neutral-700 border-b border-neutral-200">
                    <tr>
                      <th className="py-3 px-3.5 font-bold uppercase tracking-wider">Fecha</th>
                      <th className="py-3 px-3.5 font-bold uppercase tracking-wider">Línea</th>
                      <th className="py-3 px-3.5 font-bold uppercase tracking-wider">Colaborador</th>
                      <th className="py-3 px-3.5 font-bold uppercase tracking-wider">Cargo y Funciones</th>
                      <th className="py-3 px-3.5 font-bold uppercase tracking-wider">Turno / Horario</th>
                      <th className="py-3 px-3.5 font-bold uppercase tracking-wider">Jefe Asignado</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-neutral-100 bg-white">
                    {filteredRecords.map((item, idx) => {
                      const telHref = buildTelHref(item.coordinadorTelefono);
                      return (
                        <tr
                          key={item.id || `${item.fecha}-${item.nombreColaborador}-${idx}`}
                          className={
                            item.esColaboradorActual
                              ? 'bg-red-50/50'
                              : 'hover:bg-neutral-50 transition-colors'
                          }
                        >
                          <td className="py-3 px-3.5 font-mono-numbers font-semibold text-neutral-900 whitespace-nowrap">
                            {item.fecha}
                          </td>
                          <td className="py-3 px-3.5 text-neutral-700 font-medium">
                            {item.linea}
                          </td>
                          <td className="py-3 px-3.5">
                            <span className="font-bold text-neutral-950 block">
                              {item.nombreColaborador}
                            </span>
                            {item.esColaboradorActual && (
                              <span className="text-[11px] font-bold text-red-700">
                                Tú ({roleLabel})
                              </span>
                            )}
                          </td>
                          <td className="py-3 px-3.5 max-w-xs">
                            <span className="font-semibold text-neutral-800 block">
                              {item.cargo}
                            </span>
                            {item.funciones && (
                              <span className="text-neutral-600 block mt-0.5 leading-snug">
                                {item.funciones}
                              </span>
                            )}
                          </td>
                          <td className="py-3 px-3.5 whitespace-nowrap">
                            <div className="flex items-center gap-1.5">
                              <span className="font-mono-numbers font-bold text-red-700 bg-red-50 border border-red-200 px-2 py-0.5 rounded">
                                {item.codigoTurno}
                              </span>
                              {item.esMismoTurno && !item.esColaboradorActual && (
                                <span className="text-[11px] font-semibold text-emerald-700">
                                  Mismo turno
                                </span>
                              )}
                            </div>
                            {item.horario && (
                              <span className="text-neutral-600 font-mono-numbers block mt-1">
                                {item.horario}
                              </span>
                            )}
                          </td>
                          <td className="py-3 px-3.5">
                            {item.coordinadorNombre ? (
                              <div className="space-y-0.5">
                                <span className="font-semibold text-neutral-900 block">
                                  {item.coordinadorNombre}
                                </span>
                                {item.coordinadorTelefono && telHref ? (
                                  <a
                                    href={telHref}
                                    className="inline-flex items-center gap-1 text-red-700 hover:text-red-800 font-mono-numbers font-semibold hover:underline"
                                  >
                                    <Phone className="w-3 h-3 shrink-0" />
                                    <span>{item.coordinadorTelefono}</span>
                                  </a>
                                ) : (
                                  <span className="text-neutral-400">Sin teléfono</span>
                                )}
                              </div>
                            ) : (
                              <span className="text-neutral-400">—</span>
                            )}
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>

              {/* Tarjetas para móvil */}
              <div className="md:hidden space-y-3">
                {filteredRecords.map((item, idx) => {
                  const telHref = buildTelHref(item.coordinadorTelefono);
                  return (
                    <div
                      key={item.id || `m-${item.fecha}-${item.nombreColaborador}-${idx}`}
                      className={`rounded-xl border p-4 space-y-2.5 text-xs ${
                        item.esColaboradorActual
                          ? 'bg-red-50/40 border-red-200'
                          : 'bg-white border-neutral-200'
                      }`}
                    >
                      <div className="flex items-start justify-between gap-2">
                        <div>
                          <div className="flex items-center gap-1.5 text-neutral-600 font-mono-numbers">
                            <Calendar className="w-3.5 h-3.5 text-red-600" />
                            <span className="font-semibold text-neutral-900">{item.fecha}</span>
                          </div>
                          <p className="font-bold text-sm text-neutral-950 mt-1">
                            {item.nombreColaborador}
                            {item.esColaboradorActual && (
                              <span className="ml-1.5 text-xs font-bold text-red-700">(Tú)</span>
                            )}
                          </p>
                        </div>

                        <span className="font-mono-numbers font-bold text-red-700 bg-red-50 border border-red-200 px-2 py-1 rounded shrink-0">
                          {item.codigoTurno}
                        </span>
                      </div>

                      <div className="space-y-1 text-neutral-700">
                        <div className="flex items-center gap-1.5">
                          <MapPin className="w-3.5 h-3.5 text-red-600 shrink-0" />
                          <span className="font-medium">{item.linea}</span>
                          {item.esMismoTurno && !item.esColaboradorActual && (
                            <span className="ml-auto font-semibold text-emerald-700">Mismo turno</span>
                          )}
                        </div>
                        {item.horario && (
                          <div className="flex items-center gap-1.5 font-mono-numbers text-neutral-800">
                            <Clock className="w-3.5 h-3.5 text-neutral-500 shrink-0" />
                            <span>{item.horario}</span>
                          </div>
                        )}
                        <p className="text-neutral-800 font-semibold pt-0.5">{item.cargo}</p>
                        {item.funciones && (
                          <p className="text-neutral-600 leading-relaxed">{item.funciones}</p>
                        )}
                      </div>

                      {item.coordinadorNombre && (
                        <div className="pt-2 border-t border-neutral-100 flex items-center justify-between gap-2">
                          <span className="inline-flex items-center gap-1 text-neutral-700 font-medium truncate">
                            <UserCheck className="w-3.5 h-3.5 text-red-600 shrink-0" />
                            <span className="truncate">{item.coordinadorNombre}</span>
                          </span>
                          {item.coordinadorTelefono && telHref && (
                            <a
                              href={telHref}
                              className="inline-flex items-center gap-1 text-red-700 font-mono-numbers font-bold shrink-0"
                            >
                              <Phone className="w-3 h-3" />
                              <span>{item.coordinadorTelefono}</span>
                            </a>
                          )}
                        </div>
                      )}
                    </div>
                  );
                })}
              </div>
            </>
          )}
        </div>

        {/* Pie del modal */}
        <div className="px-5 sm:px-6 py-3.5 bg-neutral-50 border-t border-neutral-200 flex items-center justify-end">
          <button
            type="button"
            onClick={onClose}
            className="min-h-[40px] px-4 py-2 text-xs font-bold text-white bg-neutral-900 hover:bg-neutral-800 rounded-lg transition-colors cursor-pointer"
          >
            Cerrar
          </button>
        </div>
      </div>
    </div>
  );
};
