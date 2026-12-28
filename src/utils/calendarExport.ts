import { ShiftRecord } from '../types/shifts';

/**
 * Genera y descarga un archivo .ics (iCalendar) para importar los turnos
 * en Google Calendar, Outlook o el calendario del celular.
 */
export function exportShiftsToCalendar(
  colaboradorNombre: string,
  shifts: ShiftRecord[]
) {
  const events: string[] = [];

  for (const shift of shifts) {
    if (!shift.fecha) continue;
    // Ignorar descansos o vacaciones si no tienen horario
    if (shift.codigoTurno === 'D' || shift.codigoTurno === 'VAC') continue;

    const fechaStr = shift.fecha.replace(/-/g, ''); // YYYYMMDD
    
    // Estimación de horas según equivalencia o default
    let startHour = 6;
    let endHour = 14;

    const horario = shift.equivalencia?.horario || '';
    const match = horario.match(/(\d{1,2}):(\d{2})\s*(?:a|-)\s*(\d{1,2}):(\d{2})/);
    if (match) {
      startHour = parseInt(match[1], 10);
      endHour = parseInt(match[3], 10);
    }

    const startHStr = String(startHour).padStart(2, '0');
    const endHStr = String(endHour).padStart(2, '0');

    const dtStart = `${fechaStr}T${startHStr}0000`;
    let dtEnd = `${fechaStr}T${endHStr}0000`;

    // Si el turno termina al día siguiente (ej: 22:00 a 06:00)
    if (endHour <= startHour) {
      const d = new Date(shift.fecha + 'T00:00:00');
      d.setDate(d.getDate() + 1);
      const nextY = d.getFullYear();
      const nextM = String(d.getMonth() + 1).padStart(2, '0');
      const nextD = String(d.getDate()).padStart(2, '0');
      dtEnd = `${nextY}${nextM}${nextD}T${endHStr}0000`;
    }

    const summary = `Turno ${shift.codigoTurno}: ${shift.equivalencia?.descripcion || 'Laboral'} (${shift.linea})`;
    const funcLine = shift.funciones ? `\\nFunciones: ${shift.funciones}` : '';
    const noteLine = shift.notaCapacitacion ? `\\nCapacitación / Nota: ${shift.notaCapacitacion}` : '';
    const description = `Línea de producción: ${shift.linea}\\nCargo: ${shift.cargo}${funcLine}${noteLine}\\nHorario: ${shift.equivalencia?.horario || 'Programado'}`;

    events.push(`BEGIN:VEVENT
UID:${shift.id}-${Date.now()}@turnosapp
DTSTAMP:${new Date().toISOString().replace(/[-:]/g, '').split('.')[0]}Z
DTSTART:${dtStart}
DTEND:${dtEnd}
SUMMARY:${summary}
DESCRIPTION:${description}
LOCATION:${shift.linea}
STATUS:CONFIRMED
END:VEVENT`);
  }

  const icsContent = `BEGIN:VCALENDAR
VERSION:2.0
PRODID:-//Empresa//Consulta de Turnos//ES
CALSCALE:GREGORIAN
METHOD:PUBLISH
X-WR-CALNAME:Mis Turnos de Trabajo - ${colaboradorNombre}
${events.join('\n')}
END:VCALENDAR`;

  const blob = new Blob([icsContent], { type: 'text/calendar;charset=utf-8' });
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.setAttribute('download', `Turnos_${colaboradorNombre.replace(/\s+/g, '_')}.ics`);
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  URL.revokeObjectURL(url);
}
