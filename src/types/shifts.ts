export interface Collaborator {
  cedula: string;
  nombreCompleto: string;
  cargoDefault?: string;
  funcionesDefault?: string;
  jefeDefault?: {
    nombre: string;
    telefono?: string;
    fotoUrl?: string;
  };
}

export interface ShiftEquivalence {
  codigo: string;
  descripcion: string;
  horario: string;
  categoria?: 'operativo' | 'descanso' | 'ausencia' | 'especial';
}

export interface TrainingNote {
  fecha?: string; // YYYY-MM-DD (opcional si aplica por turno/persona sin fecha)
  codigoTurno?: string;
  horario?: string;
  capacitacion: string;
  nombrePersona?: string;
  cedula?: string;
  linea?: string;
}

export interface CoordinatorInfo {
  id: string;
  nombre: string;
  telefono?: string;
  fotoUrl?: string;
}

export interface CoordinatorAssignment {
  cedulaTrabajador?: string;
  nombreTrabajador?: string;
  fecha?: string; // YYYY-MM-DD (opcional si aplica por turno y área sin fecha específica)
  codigoTurno?: string;
  area?: string;
  nombre: string;
  telefono?: string;
  fotoUrl?: string;
  esDirectorio?: boolean;
}

export interface LineTeammateRecord {
  id: string;
  nombreColaborador: string;
  cargo: string;
  funciones?: string;
  fecha: string;
  linea: string;
  codigoTurno: string;
  horario?: string;
  descripcionTurno?: string;
  coordinadorNombre?: string;
  coordinadorTelefono?: string;
  esMismoTurno?: boolean;
  esColaboradorActual?: boolean;
}

export interface ShiftRecord {
  id: string;
  nombreColaborador: string;
  cedula?: string;
  cargo: string;
  funciones?: string;
  notaCapacitacion?: string;
  coordinador?: CoordinatorInfo;
  fecha: string; // YYYY-MM-DD
  fechaObj?: Date;
  linea: string;
  codigoTurno: string;
  equivalencia?: ShiftEquivalence;
  esCodigoDesconocido?: boolean;
}

export interface SystemAlert {
  id: string;
  tipo: 'ambiguedad_nombre' | 'codigo_no_encontrado' | 'colaborador_no_maestro' | 'formato_invalido';
  titulo: string;
  mensaje: string;
  detalle?: string;
  fechaRegistro: string;
  nivel: 'alto' | 'medio' | 'info';
}

export interface QueryResult {
  colaborador: Collaborator;
  turnos: ShiftRecord[];
  turnosPorSemana?: { [semana: string]: ShiftRecord[] };
  lineasAsignadas: string[];
  totalTurnos: number;
  proximoTurno?: ShiftRecord;
  alertasAsociadas?: SystemAlert[];
  esOperarioProductividad?: boolean;
  personalLinea?: LineTeammateRecord[];
}
