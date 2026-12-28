import React, { useMemo, useState } from 'react';
import {
  Clock,
  MapPin,
  Briefcase,
  ArrowLeft,
  CalendarPlus,
  Printer,
  AlertCircle,
  Filter,
  Layers,
  ClipboardList,
  GraduationCap,
  Phone,
  UserCheck,
  Users
} from 'lucide-react';
import { useShifts } from '../context/ShiftContext';
import { exportShiftsToCalendar } from '../utils/calendarExport';
import {
  normalizeName,
  getLineTeamRole,
  getLineTeamRoleLabel
} from '../services/matcherService';
import { LineTeamModal } from './LineTeamModal';

interface ResultsScreenProps {
  onBack: () => void;
  onOpenEquivalences: () => void;
}

function buildTelHref(phone?: string): string {
  if (!phone) return '';
  const cleaned = phone.replace(/[^0-9+]/g, '');
  return cleaned ? `tel:${cleaned}` : '';
}

export const ResultsScreen: React.FC<ResultsScreenProps> = ({ onBack, onOpenEquivalences }) => {
  const { activeQueryResult, hasUnpublishedChanges } = useShifts();
  const [filterLine, setFilterLine] = useState<string>('all');
  const [viewMode, setViewMode] = useState<'cards' | 'table'>('cards');
  const [isLineTeamModalOpen, setIsLineTeamModalOpen] = useState(false);

  const assignedBosses = useMemo(() => {
    if (!activeQueryResult) return [];
    const bossMap = new Map<
      string,
      { nombre: string; telefono?: string; fotoUrl?: string; lineas: Set<string> }
    >();

    for (const s of activeQueryResult.turnos) {
      if (!s.coordinador?.nombre) continue;
      const key = normalizeName(s.coordinador.nombre) || s.coordinador.nombre.trim().toUpperCase();
      const existing = bossMap.get(key);
      if (!existing) {
        bossMap.set(key, {
          nombre: s.coordinador.nombre.trim(),
          telefono: s.coordinador.telefono?.trim() || undefined,
          fotoUrl: s.coordinador.fotoUrl?.trim() || undefined,
          lineas: new Set(s.linea ? [s.linea] : [])
        });
      } else {
        if (!existing.telefono && s.coordinador.telefono) {
          existing.telefono = s.coordinador.telefono.trim();
        }
        if (!existing.fotoUrl && s.coordinador.fotoUrl) {
          existing.fotoUrl = s.coordinador.fotoUrl.trim();
        }
        if (s.linea) existing.lineas.add(s.linea);
      }
    }

    if (bossMap.size === 0 && activeQueryResult.colaborador.jefeDefault?.nombre) {
      const def = activeQueryResult.colaborador.jefeDefault;
      bossMap.set(normalizeName(def.nombre) || def.nombre.trim().toUpperCase(), {
        nombre: def.nombre.trim(),
        telefono: def.telefono?.trim() || undefined,
        fotoUrl: def.fotoUrl?.trim() || undefined,
        lineas: new Set(activeQueryResult.lineasAsignadas)
      });
    } else if (activeQueryResult.colaborador.jefeDefault?.nombre) {
      const def = activeQueryResult.colaborador.jefeDefault;
      const defKey = normalizeName(def.nombre) || def.nombre.trim().toUpperCase();
      const match = bossMap.get(defKey);
      if (match) {
        if (!match.telefono && def.telefono) match.telefono = def.telefono.trim();
        if (!match.fotoUrl && def.fotoUrl) match.fotoUrl = def.fotoUrl.trim();
      }
    }

    return Array.from(bossMap.values()).map((b) => ({
      nombre: b.nombre,
      telefono: b.telefono,
      fotoUrl: b.fotoUrl,
      lineas: Array.from(b.lineas)
    }));
  }, [activeQueryResult]);

  if (!activeQueryResult) {
    return (
      <div className="max-w-xl mx-auto py-12 px-4 text-center">
        <p className="text-neutral-600 mb-4">No hay datos de consulta activos.</p>
        <button
          onClick={onBack}
          className="px-4 py-2.5 bg-red-600 hover:bg-red-700 text-white rounded-lg text-sm font-semibold cursor-pointer"
        >
          Volver a consultar
        </button>
      </div>
    );
  }

  const {
    colaborador,
    turnos,
    lineasAsignadas,
    alertasAsociadas,
    esOperarioProductividad,
    personalLinea = []
  } = activeQueryResult;

  const lineTeamRole = getLineTeamRole(colaborador, turnos);
  const lineTeamRoleLabel = getLineTeamRoleLabel(lineTeamRole);
  const isPrepLeader = lineTeamRole === 'lider_preparacion';
  const lineTeamButtonText = isPrepLeader
    ? 'Ver personal de preparación'
    : 'Ver personal de mi línea';

  const uniqueTeammatesCount = new Set(
    personalLinea
      .filter((r) => !r.esColaboradorActual)
      .map((r) => r.nombreColaborador.trim().toUpperCase())
  ).size;

  const uniqueTrainings = turnos
    .filter((s) => Boolean(s.notaCapacitacion))
    .slice(0, 6);

  const filteredShifts = filterLine === 'all'
    ? turnos
    : turnos.filter(s => s.linea === filterLine);

  const formatFechaLegible = (fechaStr: string) => {
    if (!fechaStr) return 'Fecha no especificada';
    const parts = fechaStr.split('-');
    if (parts.length === 3) {
      const year = parseInt(parts[0], 10);
      const month = parseInt(parts[1], 10) - 1;
      const day = parseInt(parts[2], 10);
      const dateObj = new Date(year, month, day);
      return dateObj.toLocaleDateString('es-ES', {
        weekday: 'long',
        year: 'numeric',
        month: 'short',
        day: 'numeric'
      });
    }
    return fechaStr;
  };

  const handlePrint = () => {
    window.print();
  };

  const handleCalendarExport = () => {
    exportShiftsToCalendar(colaborador.nombreCompleto, turnos);
  };

  return (
    <div className="max-w-5xl mx-auto w-full px-4 sm:px-6 py-6 pb-20">
      {/* Barra superior de acciones */}
      <div className="flex flex-wrap items-center justify-between gap-3 mb-6 no-print">
        <button
          onClick={onBack}
          className="inline-flex items-center gap-1.5 text-sm font-medium text-neutral-600 hover:text-neutral-950 transition-colors min-h-[44px] px-3 -ml-2 rounded-lg hover:bg-neutral-100 cursor-pointer"
        >
          <ArrowLeft className="w-4 h-4 text-red-600" />
          <span>Nueva consulta</span>
        </button>

        <div className="flex flex-wrap items-center gap-2">
          {esOperarioProductividad && (
            <button
              type="button"
              onClick={() => setIsLineTeamModalOpen(true)}
              className="inline-flex items-center gap-1.5 px-3.5 min-h-[40px] text-xs font-bold text-white bg-red-600 hover:bg-red-700 rounded-lg transition-colors shadow-xs cursor-pointer"
            >
              <Users className="w-3.5 h-3.5" />
              <span>{lineTeamButtonText}</span>
              {uniqueTeammatesCount > 0 && (
                <span className="font-mono-numbers bg-red-700/80 px-1.5 py-0.5 rounded text-[11px]">
                  {uniqueTeammatesCount}
                </span>
              )}
            </button>
          )}

          <button
            onClick={handleCalendarExport}
            className="inline-flex items-center gap-1.5 px-3.5 min-h-[40px] text-xs font-semibold text-neutral-700 bg-white border border-neutral-200 rounded-lg hover:bg-red-50 hover:border-red-200 hover:text-red-700 transition-colors cursor-pointer"
            title="Añadir al calendario del celular o computadora"
          >
            <CalendarPlus className="w-3.5 h-3.5 text-red-600" />
            <span className="hidden sm:inline">Añadir a Calendario</span>
            <span className="sm:hidden">Calendario</span>
          </button>

          <button
            onClick={handlePrint}
            className="inline-flex items-center gap-1.5 px-3.5 min-h-[40px] text-xs font-semibold text-neutral-700 bg-white border border-neutral-200 rounded-lg hover:bg-neutral-100 transition-colors cursor-pointer"
            title="Imprimir o guardar comprobante en PDF"
          >
            <Printer className="w-3.5 h-3.5 text-neutral-500" />
            <span className="hidden sm:inline">Imprimir / PDF</span>
            <span className="sm:hidden">PDF</span>
          </button>
        </div>
      </div>

      {hasUnpublishedChanges && (
        <div className="mb-4 p-3.5 rounded-xl bg-amber-50 border border-amber-200 text-xs text-amber-950 flex items-start gap-2 no-print">
          <AlertCircle className="w-4 h-4 text-amber-600 shrink-0 mt-0.5" />
          <div>
            <span className="font-bold text-amber-900">Vista previa local sin publicar en la nube: </span>
            <span className="text-amber-800">
              Otros celulares que abran el Link o código QR seguirán viendo la programación anterior hasta que presiones &ldquo;Publicar Ahora&rdquo; en la consola de administración.
            </span>
          </div>
        </div>
      )}

      {/* Saludo corporativo y contacto de jefe asignado */}
      <div className="bg-white rounded-2xl border border-neutral-200 p-6 sm:p-8 shadow-xs mb-6">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-4">
          <div>
            <h1 className="text-2xl sm:text-3xl font-extrabold text-neutral-950 tracking-tight text-balance">
              ¡Hola, {colaborador.nombreCompleto}!
            </h1>
            <p className="mt-1 text-base font-medium text-neutral-600">
              Esta es tu programación de trabajo
            </p>
          </div>

          <div className="flex flex-wrap sm:flex-col items-start sm:items-end gap-1.5 text-xs text-neutral-500 bg-neutral-50 sm:bg-transparent p-3 sm:p-0 rounded-xl border sm:border-0 border-neutral-200">
            <span className="font-semibold text-neutral-700">
              Cédula: <span className="font-mono-numbers text-neutral-950">{colaborador.cedula}</span>
            </span>
            {colaborador.cargoDefault && (
              <span className="text-neutral-600">Cargo: {colaborador.cargoDefault}</span>
            )}
            <span className="text-red-600 font-semibold">
              {turnos.length} {turnos.length === 1 ? 'turno programado' : 'turnos programados'}
            </span>
          </div>
        </div>

        {/* Resumen de Líneas Asignadas */}
        {lineasAsignadas.length > 0 && (
          <div className="mt-6 pt-5 border-t border-neutral-100 flex flex-wrap items-center gap-x-3 gap-y-1.5 text-xs">
            <span className="font-semibold text-neutral-700 flex items-center gap-1.5">
              <Layers className="w-3.5 h-3.5 text-red-600" />
              Líneas asignadas:
            </span>
            <div className="flex flex-wrap items-center gap-1.5 text-neutral-700 font-medium">
              {lineasAsignadas.map((linea, idx) => (
                <React.Fragment key={idx}>
                  {idx > 0 && <span aria-hidden="true" className="text-neutral-300">·</span>}
                  <span>{linea}</span>
                </React.Fragment>
              ))}
            </div>
          </div>
        )}

        {/* Jefe Asignado para Novedades */}
        <div className="mt-4 pt-4 border-t border-neutral-100">
          <div className="bg-neutral-50 border border-neutral-200 rounded-xl p-4">
            <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
              <div className="space-y-1">
                <div className="flex items-center gap-1.5 text-xs font-bold text-neutral-900">
                  <UserCheck className="w-4 h-4 text-red-600 shrink-0" />
                  <span>Jefe asignado para novedades</span>
                </div>
                <p className="text-xs text-neutral-600">
                  En caso de novedad, incapacidad o cambio de turno, comunícate directamente con tu jefe asignado.
                </p>
              </div>
            </div>

            {assignedBosses.length > 0 ? (
              <div className="mt-3 grid grid-cols-1 md:grid-cols-2 gap-2.5">
                {assignedBosses.map((boss) => {
                  const telHref = buildTelHref(boss.telefono);
                  return (
                    <div
                      key={boss.nombre}
                      className="bg-white border border-neutral-200 rounded-lg px-3.5 py-2.5 flex flex-wrap items-center justify-between gap-3"
                    >
                      <div className="flex items-center gap-3 min-w-0">
                        {boss.fotoUrl ? (
                          <img
                            src={boss.fotoUrl}
                            alt={`Foto de ${boss.nombre}`}
                            className="w-12 h-12 rounded-full object-cover border border-neutral-200 bg-neutral-100 shrink-0"
                          />
                        ) : (
                          <div
                            className="w-12 h-12 rounded-full bg-red-50 border border-red-200 text-red-700 flex items-center justify-center font-bold text-sm shrink-0"
                            aria-hidden="true"
                          >
                            {boss.nombre.slice(0, 2).toUpperCase()}
                          </div>
                        )}
                        <div className="min-w-0">
                          <p className="text-xs sm:text-sm font-bold text-neutral-950 truncate">
                            {boss.nombre}
                          </p>
                          {assignedBosses.length > 1 && boss.lineas.length > 0 && (
                            <p className="text-[11px] text-neutral-500 truncate">
                              {boss.lineas.join(' · ')}
                            </p>
                          )}
                        </div>
                      </div>

                      {boss.telefono && telHref ? (
                        <a
                          href={telHref}
                          className="inline-flex items-center gap-1.5 px-3 min-h-[36px] text-xs font-bold text-white bg-red-600 hover:bg-red-700 rounded-lg transition-colors font-mono-numbers shrink-0"
                        >
                          <Phone className="w-3.5 h-3.5" />
                          <span>{boss.telefono}</span>
                        </a>
                      ) : (
                        <span className="text-[11px] font-medium text-neutral-500">
                          Teléfono no registrado en archivo
                        </span>
                      )}
                    </div>
                  );
                })}
              </div>
            ) : (
              <div className="mt-3 bg-white border border-neutral-200 rounded-lg px-3.5 py-3 flex items-center gap-2.5">
                <UserCheck className="w-4 h-4 text-neutral-400 shrink-0" />
                <div>
                  <p className="text-xs sm:text-sm font-bold text-neutral-900">
                    No tiene jefe asignado
                  </p>
                  <p className="text-[11px] text-neutral-500">
                    Esta cédula no registra jefe asignado en la base de datos ni en la pestaña de coordinación actual.
                  </p>
                </div>
              </div>
            )}
          </div>
        </div>

        {/* Acceso adicional exclusivo para Operarios de Productividad / Producción y Líder de Preparación */}
        {esOperarioProductividad && (
          <div className="mt-4 bg-red-50/70 border border-red-200 rounded-xl p-4 flex flex-col sm:flex-row sm:items-center justify-between gap-3 no-print">
            <div className="space-y-0.5">
              <p className="text-xs sm:text-sm font-bold text-neutral-950 flex items-center gap-1.5">
                <Users className="w-4 h-4 text-red-600 shrink-0" />
                <span>
                  {isPrepLeader
                    ? `Programación del área de preparación (${lineTeamRoleLabel})`
                    : `Programación del equipo en tu línea (${lineTeamRoleLabel})`}
                </span>
              </p>
              <p className="text-xs text-neutral-700">
                {isPrepLeader
                  ? 'Consulta el personal programado en el área de preparación durante tu turno asignado.'
                  : `Consulta quiénes estarán asignados en ${lineasAsignadas.length > 1 ? 'tus líneas de producción' : 'tu línea de producción'} durante tu turno asignado.`}
              </p>
            </div>
            <button
              type="button"
              onClick={() => setIsLineTeamModalOpen(true)}
              className="inline-flex items-center justify-center gap-2 px-4 min-h-[42px] text-xs font-bold text-white bg-red-600 hover:bg-red-700 rounded-lg transition-colors shadow-xs shrink-0 cursor-pointer"
            >
              <Users className="w-4 h-4" />
              <span>{lineTeamButtonText} ({uniqueTeammatesCount})</span>
            </button>
          </div>
        )}

        {/* Resumen de Capacitaciones Programadas */}
        {uniqueTrainings.length > 0 && (
          <div className="mt-4 p-3.5 bg-amber-50 border border-amber-200 rounded-xl text-xs text-amber-950 space-y-1.5">
            <div className="flex items-center gap-1.5 font-bold text-amber-900">
              <GraduationCap className="w-4 h-4 text-amber-700 shrink-0" />
              <span>Capacitaciones / Notas adicionales programadas ({turnos.filter(t => t.notaCapacitacion).length}):</span>
            </div>
            <ul className="space-y-1 pl-5 list-disc text-amber-900">
              {uniqueTrainings.map((t, i) => (
                <li key={t.id || i}>
                  <span className="font-semibold font-mono-numbers">{t.fecha}</span> ({t.codigoTurno}): {t.notaCapacitacion}
                </li>
              ))}
            </ul>
          </div>
        )}

        {/* Alerta de códigos no registrados si aplica */}
        {alertasAsociadas && alertasAsociadas.length > 0 && (
          <div className="mt-4 p-3 bg-amber-50 border border-amber-200 rounded-xl text-xs text-amber-900 flex items-start gap-2">
            <AlertCircle className="w-4 h-4 text-amber-600 shrink-0 mt-0.5" />
            <div>
              <p className="font-semibold">Nota para el colaborador y administración:</p>
              <p>Algunos turnos presentan códigos especiales que están pendientes por definir en la tabla de equivalencias del Excel.</p>
            </div>
          </div>
        )}
      </div>

      {/* Barra de control y filtros */}
      <div className="flex flex-col sm:flex-row items-stretch sm:items-center justify-between gap-3 mb-4 no-print">
        <div className="flex items-center gap-2 overflow-x-auto pb-1 sm:pb-0">
          <span className="text-xs font-semibold text-neutral-500 shrink-0 flex items-center gap-1">
            <Filter className="w-3.5 h-3.5 text-red-600" /> Filtrar:
          </span>
          <button
            onClick={() => setFilterLine('all')}
            className={`text-xs px-3 py-2 min-h-[38px] rounded-lg font-medium transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
              filterLine === 'all'
                ? 'bg-red-600 text-white shadow-xs'
                : 'bg-white text-neutral-700 border border-neutral-200 hover:bg-neutral-100'
            }`}
          >
            Todas las líneas ({turnos.length})
          </button>
          {lineasAsignadas.map((l) => (
            <button
              key={l}
              onClick={() => setFilterLine(l)}
              className={`text-xs px-3 py-2 min-h-[38px] rounded-lg font-medium transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                filterLine === l
                  ? 'bg-red-600 text-white shadow-xs'
                  : 'bg-white text-neutral-700 border border-neutral-200 hover:bg-neutral-100'
              }`}
            >
              {l.split(' - ')[0] || l}
            </button>
          ))}
        </div>

        {/* Alternar entre vista de Tarjetas y Tabla */}
        <div className="flex items-center gap-1 bg-neutral-200/70 p-1 rounded-lg self-end sm:self-auto">
          <button
            onClick={() => setViewMode('cards')}
            className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors cursor-pointer whitespace-nowrap ${
              viewMode === 'cards'
                ? 'bg-white text-neutral-950 shadow-2xs font-semibold'
                : 'text-neutral-600 hover:text-neutral-950'
            }`}
          >
            Tarjetas
          </button>
          <button
            onClick={() => setViewMode('table')}
            className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors cursor-pointer whitespace-nowrap ${
              viewMode === 'table'
                ? 'bg-white text-neutral-950 shadow-2xs font-semibold'
                : 'text-neutral-600 hover:text-neutral-950'
            }`}
          >
            Tabla Excel
          </button>
        </div>
      </div>

      {/* LISTADO DE TURNOS CRONOLÓGICOS */}
      {filteredShifts.length === 0 ? (
        <div className="bg-white rounded-2xl border border-neutral-200 p-8 sm:p-10 text-center space-y-4">
          <div className="w-12 h-12 rounded-full bg-red-50 text-red-600 flex items-center justify-center mx-auto">
            <AlertCircle className="w-6 h-6" />
          </div>
          <div>
            <h3 className="text-base font-bold text-neutral-900">
              {turnos.length === 0 ? 'Sin turnos asignados en la programación actual' : 'No hay turnos para el filtro seleccionado'}
            </h3>
            <p className="text-xs sm:text-sm text-neutral-600 mt-1 max-w-md mx-auto">
              {turnos.length === 0
                ? `El colaborador ${colaborador.nombreCompleto} está registrado en el Maestro, pero su nombre no registra turnos en el archivo de programación activo.`
                : 'Intenta seleccionando "Todas las líneas" para ver la programación completa.'}
            </p>
          </div>
          <div className="flex flex-wrap items-center justify-center gap-2 pt-2">
            <button
              onClick={onBack}
              className="px-4 py-2.5 text-xs font-semibold text-neutral-700 bg-neutral-100 hover:bg-neutral-200 rounded-lg transition-colors cursor-pointer"
            >
              Consultar otra cédula
            </button>
          </div>
        </div>
      ) : viewMode === 'cards' ? (
        <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
          {filteredShifts.map((shift, idx) => {
            const isRest = shift.codigoTurno === 'D' || shift.codigoTurno === 'VAC';
            const shiftBossTelHref = buildTelHref(shift.coordinador?.telefono);

            return (
              <div
                key={shift.id || idx}
                className={`rounded-xl border transition-colors p-5 relative ${
                  isRest
                    ? 'border-neutral-200 bg-neutral-50'
                    : 'bg-white border-neutral-200 hover:border-red-300'
                }`}
              >
                {/* Cabecera de la tarjeta: Fecha y Código de Turno */}
                <div className="flex items-start justify-between gap-3 mb-3">
                  <div>
                    <span className="text-xs font-bold text-red-700 uppercase tracking-wide block">
                      {formatFechaLegible(shift.fecha)}
                    </span>
                    <span className="text-xs font-mono-numbers text-neutral-500">
                      {shift.fecha}
                    </span>
                  </div>

                  <div className="text-right">
                    <span
                      className={`inline-block font-mono-numbers font-bold text-sm px-2.5 py-1 rounded-md border ${
                        isRest
                          ? 'bg-neutral-200/80 text-neutral-700 border-neutral-300'
                          : 'bg-red-50 text-red-700 border-red-200'
                      }`}
                    >
                      {shift.codigoTurno}
                    </span>
                  </div>
                </div>

                {/* Equivalencia Real del Turno (Descripción y Horario) */}
                <div className="bg-neutral-50 rounded-lg p-3.5 mb-3 border border-neutral-100">
                  <div className="flex items-center gap-2 mb-1">
                    <Clock className="w-4 h-4 text-red-600 shrink-0" />
                    <span className="text-sm font-bold text-neutral-950 font-mono-numbers">
                      {shift.equivalencia ? shift.equivalencia.horario : 'Horario no especificado'}
                    </span>
                  </div>
                  <p className="text-xs text-neutral-600 font-medium pl-6">
                    {shift.equivalencia ? shift.equivalencia.descripcion : 'Sin descripción en tabla de equivalencias'}
                  </p>
                </div>

                {/* Detalles operativos: Línea, Cargo, Funciones y Jefe */}
                <div className="space-y-1.5 text-xs text-neutral-600 pt-1">
                  <div className="flex items-center gap-2">
                    <MapPin className="w-3.5 h-3.5 text-red-600 shrink-0" />
                    <span className="font-semibold text-neutral-800">Línea:</span>
                    <span className="truncate">{shift.linea}</span>
                  </div>
                  <div className="flex items-center gap-2">
                    <Briefcase className="w-3.5 h-3.5 text-neutral-500 shrink-0" />
                    <span className="font-semibold text-neutral-800">Cargo:</span>
                    <span className="truncate">{shift.cargo}</span>
                  </div>
                  {shift.funciones && (
                    <div className="flex items-start gap-2 pt-1.5 mt-1.5 border-t border-neutral-100">
                      <ClipboardList className="w-3.5 h-3.5 text-red-600 shrink-0 mt-0.5" />
                      <div className="leading-relaxed">
                        <span className="font-semibold text-neutral-800">Funciones: </span>
                        <span className="text-neutral-700">{shift.funciones}</span>
                      </div>
                    </div>
                  )}
                  <div className="flex flex-wrap items-center justify-between gap-2 pt-1.5 mt-1.5 border-t border-neutral-100">
                    <div className="flex items-center gap-2 min-w-0">
                      {shift.coordinador?.fotoUrl ? (
                        <img
                          src={shift.coordinador.fotoUrl}
                          alt={`Foto de ${shift.coordinador.nombre}`}
                          className="w-6 h-6 rounded-full object-cover border border-neutral-200 bg-neutral-100 shrink-0"
                        />
                      ) : (
                        <UserCheck className="w-3.5 h-3.5 text-red-600 shrink-0" />
                      )}
                      <span className="font-semibold text-neutral-800">Jefe:</span>
                      <span className="text-neutral-900 font-medium truncate">
                        {shift.coordinador?.nombre || 'No tiene jefe asignado'}
                      </span>
                    </div>
                    {shift.coordinador?.telefono && shiftBossTelHref && (
                      <a
                        href={shiftBossTelHref}
                        className="inline-flex items-center gap-1 text-red-700 hover:text-red-800 font-mono-numbers font-bold hover:underline shrink-0"
                      >
                        <Phone className="w-3 h-3" />
                        <span>{shift.coordinador.telefono}</span>
                      </a>
                    )}
                  </div>
                </div>

                {shift.notaCapacitacion && (
                  <div className="mt-3 p-3 rounded-lg bg-amber-50 border border-amber-200 flex items-start gap-2 text-xs text-amber-950">
                    <GraduationCap className="w-4 h-4 text-amber-700 shrink-0 mt-0.5" />
                    <div className="leading-relaxed">
                      <span className="font-bold text-amber-900 block">
                        Capacitación / Nota adicional:
                      </span>
                      <span className="text-amber-900">{shift.notaCapacitacion}</span>
                    </div>
                  </div>
                )}

                {shift.esCodigoDesconocido && (
                  <div className="mt-3 pt-2 border-t border-neutral-100 flex items-center gap-1.5 text-[11px] text-amber-700 font-medium">
                    <AlertCircle className="w-3.5 h-3.5 text-amber-600" />
                    <span>Código nuevo pendiente de registrar en equivalencias</span>
                  </div>
                )}
              </div>
            );
          })}
        </div>
      ) : (
        <div className="bg-white rounded-xl border border-neutral-200 overflow-hidden">
          <div className="overflow-x-auto">
            <table className="w-full text-left text-sm border-collapse">
              <thead>
                <tr className="bg-neutral-100 border-b border-neutral-200 text-xs font-bold text-neutral-700 uppercase tracking-wider">
                  <th className="py-3 px-4">Fecha Programada</th>
                  <th className="py-3 px-4">Cargo Real</th>
                  <th className="py-3 px-4">Funciones</th>
                  <th className="py-3 px-4">Línea Asignada</th>
                  <th className="py-3 px-4 text-center">Código</th>
                  <th className="py-3 px-4">Horario del Turno (Equivalencia Real)</th>
                  <th className="py-3 px-4">Jefe Asignado y Teléfono</th>
                  <th className="py-3 px-4">Capacitación / Nota</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-neutral-100">
                {filteredShifts.map((shift, idx) => {
                  const bossTelHref = buildTelHref(shift.coordinador?.telefono);
                  return (
                    <tr
                      key={shift.id || idx}
                      className="hover:bg-red-50/30 transition-colors"
                    >
                      <td className="py-3.5 px-4 font-mono-numbers font-medium text-neutral-900 whitespace-nowrap">
                        {shift.fecha}
                        <span className="block text-xs font-normal text-neutral-500 font-sans capitalize">
                          {formatFechaLegible(shift.fecha).split(',')[0]}
                        </span>
                      </td>
                      <td className="py-3.5 px-4 text-neutral-800 font-medium whitespace-nowrap">
                        {shift.cargo}
                      </td>
                      <td className="py-3.5 px-4 text-neutral-700 max-w-xs">
                        {shift.funciones ? (
                          <span>{shift.funciones}</span>
                        ) : (
                          <span className="text-neutral-400 italic">Según cargo</span>
                        )}
                      </td>
                      <td className="py-3.5 px-4 text-neutral-800 whitespace-nowrap">
                        <span className="inline-flex items-center gap-1.5">
                          <MapPin className="w-3.5 h-3.5 text-red-600" />
                          {shift.linea}
                        </span>
                      </td>
                      <td className="py-3.5 px-4 text-center">
                        <span className="font-mono-numbers font-bold text-xs bg-red-50 text-red-700 border border-red-200 px-2.5 py-1 rounded">
                          {shift.codigoTurno}
                        </span>
                      </td>
                      <td className="py-3.5 px-4">
                        {shift.equivalencia ? (
                          <div>
                            <span className="font-semibold text-neutral-950 block font-mono-numbers text-xs sm:text-sm">
                              {shift.equivalencia.horario}
                            </span>
                            <span className="text-xs text-neutral-500">
                              {shift.equivalencia.descripcion}
                            </span>
                          </div>
                        ) : (
                          <span className="text-xs text-amber-700 font-medium">
                            Sin equivalencia registrada ({shift.codigoTurno})
                          </span>
                        )}
                      </td>
                      <td className="py-3.5 px-4 text-xs whitespace-nowrap">
                        {shift.coordinador?.nombre ? (
                          <div className="flex items-center gap-2.5">
                            {shift.coordinador.fotoUrl && (
                              <img
                                src={shift.coordinador.fotoUrl}
                                alt={`Foto de ${shift.coordinador.nombre}`}
                                className="w-7 h-7 rounded-full object-cover border border-neutral-200 bg-neutral-100 shrink-0"
                              />
                            )}
                            <div className="space-y-0.5">
                              <span className="font-semibold text-neutral-900 block">
                                {shift.coordinador.nombre}
                              </span>
                              {shift.coordinador.telefono && bossTelHref ? (
                                <a
                                  href={bossTelHref}
                                  className="inline-flex items-center gap-1 text-red-700 font-mono-numbers font-bold hover:underline"
                                >
                                  <Phone className="w-3 h-3" />
                                  <span>{shift.coordinador.telefono}</span>
                                </a>
                              ) : (
                                <span className="text-neutral-400">Sin teléfono</span>
                              )}
                            </div>
                          </div>
                        ) : (
                          <span className="text-neutral-500 font-medium">No tiene jefe asignado</span>
                        )}
                      </td>
                      <td className="py-3.5 px-4 text-xs max-w-xs">
                        {shift.notaCapacitacion ? (
                          <span className="inline-flex items-start gap-1.5 text-amber-900 bg-amber-50 border border-amber-200 px-2.5 py-1.5 rounded-lg font-medium">
                            <GraduationCap className="w-3.5 h-3.5 text-amber-700 shrink-0 mt-0.5" />
                            <span>{shift.notaCapacitacion}</span>
                          </span>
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
        </div>
      )}

      {/* Pie de pantalla */}
      <div className="mt-8 pt-6 border-t border-neutral-200 text-center text-xs text-neutral-600 no-print flex flex-col sm:flex-row items-center justify-between gap-3">
        <p>
          Datos extraídos de la programación oficial de planta Grupo QBCo. Ante cualquier novedad, comunícate con tu jefe asignado.
        </p>
        <button
          onClick={onOpenEquivalences}
          className="text-red-600 font-semibold hover:text-red-700 hover:underline shrink-0 cursor-pointer"
        >
          Ver tabla completa de equivalencias de turnos &rarr;
        </button>
      </div>

      {esOperarioProductividad && (
        <LineTeamModal
          isOpen={isLineTeamModalOpen}
          onClose={() => setIsLineTeamModalOpen(false)}
          collaboratorName={colaborador.nombreCompleto}
          lineasAsignadas={lineasAsignadas}
          personalLinea={personalLinea}
          roleType={lineTeamRole}
          roleLabel={lineTeamRoleLabel}
        />
      )}
    </div>
  );
};

