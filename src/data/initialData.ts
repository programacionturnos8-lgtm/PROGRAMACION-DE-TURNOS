import { Collaborator, ShiftEquivalence, ShiftRecord, SystemAlert } from '../types/shifts';

export const INITIAL_EQUIVALENCES: ShiftEquivalence[] = [
  {
    codigo: 'T1',
    descripcion: 'Turno Mañana',
    horario: '06:00 a 14:00',
    categoria: 'operativo'
  },
  {
    codigo: 'T2',
    descripcion: 'Turno Tarde',
    horario: '14:00 a 22:00',
    categoria: 'operativo'
  },
  {
    codigo: 'T3',
    descripcion: 'Turno Noche',
    horario: '22:00 a 06:00',
    categoria: 'operativo'
  },
  {
    codigo: 'T4',
    descripcion: 'Turno Intermedio / Apoyo',
    horario: '08:00 a 17:00',
    categoria: 'operativo'
  },
  {
    codigo: 'T5',
    descripcion: 'Turno Especial Fin de Semana',
    horario: '07:00 a 19:00',
    categoria: 'operativo'
  },
  {
    codigo: 'D',
    descripcion: 'Descanso Legal Semanal',
    horario: 'Día Libre / No Programado',
    categoria: 'descanso'
  },
  {
    codigo: 'VAC',
    descripcion: 'Vacaciones Programadas',
    horario: 'Periodo de Vacaciones',
    categoria: 'ausencia'
  },
  {
    codigo: 'CAP',
    descripcion: 'Capacitación y Seguridad Industrial (SST)',
    horario: '08:00 a 12:00',
    categoria: 'especial'
  }
];

const DEMO_BOSSES = {
  LINEA1: { id: 'coord-andres-felipe-corral', nombre: 'ANDRES FELIPE CORRAL', telefono: '3107757254' },
  LINEA2: { id: 'coord-diana-carolina-mejia', nombre: 'DIANA CAROLINA MEJIA', telefono: '3148829041' },
  LINEA3: { id: 'coord-carlos-alberto-mendoza', nombre: 'CARLOS ALBERTO MENDOZA', telefono: '3124567890' },
  LINEA4: { id: 'coord-paula-andrea-ruiz', nombre: 'PAULA ANDREA RUIZ', telefono: '3159041122' },
  LINEA5: { id: 'coord-jorge-ivan-restrepo', nombre: 'JORGE IVAN RESTREPO', telefono: '3186342099' }
};

export const INITIAL_COLLABORATORS: Collaborator[] = [
  {
    cedula: '1098765432',
    nombreCompleto: 'CARLOS ANDRES GONZALEZ PEREZ',
    cargoDefault: 'Operario de Envasado',
    funcionesDefault: 'Operarios de productividad - Alimentación de tolva, control de llenado y balanceo de línea',
    jefeDefault: { nombre: DEMO_BOSSES.LINEA1.nombre, telefono: DEMO_BOSSES.LINEA1.telefono }
  },
  {
    cedula: '1098765433',
    nombreCompleto: 'MARIA FERNANDA RODRIGUEZ SILVA',
    cargoDefault: 'Inspectora de Aseguramiento de Calidad',
    jefeDefault: { nombre: DEMO_BOSSES.LINEA4.nombre, telefono: DEMO_BOSSES.LINEA4.telefono }
  },
  {
    cedula: '1098765434',
    nombreCompleto: 'JUAN DAVID MARTINEZ CASTRO',
    cargoDefault: 'Operario de Empaque Secundario',
    jefeDefault: { nombre: DEMO_BOSSES.LINEA2.nombre, telefono: DEMO_BOSSES.LINEA2.telefono }
  },
  {
    cedula: '1098765435',
    nombreCompleto: 'LUISA PAOLA SANCHEZ VEGA',
    cargoDefault: 'Líder Técnico de Mezclado',
    jefeDefault: { nombre: DEMO_BOSSES.LINEA3.nombre, telefono: DEMO_BOSSES.LINEA3.telefono }
  },
  {
    cedula: '1098765436',
    nombreCompleto: 'JULIAN ANDRES MORALES DUARTE',
    cargoDefault: 'Técnico de Mantenimiento Electromecánico',
    jefeDefault: { nombre: DEMO_BOSSES.LINEA5.nombre, telefono: DEMO_BOSSES.LINEA5.telefono }
  },
  {
    cedula: '1098765442',
    nombreCompleto: 'ANDRES FELIPE MORALES DUARTE',
    cargoDefault: 'Técnico Electromecánico de Envasado',
    jefeDefault: { nombre: DEMO_BOSSES.LINEA1.nombre, telefono: DEMO_BOSSES.LINEA1.telefono }
  },
  {
    cedula: '1098765437',
    nombreCompleto: 'DIANA CAROLINA HERRERA RAMOS',
    cargoDefault: 'Auxiliar de Logística y Despachos',
    jefeDefault: { nombre: DEMO_BOSSES.LINEA2.nombre, telefono: DEMO_BOSSES.LINEA2.telefono }
  },
  {
    cedula: '1098765438',
    nombreCompleto: 'JORGE ENRIQUE TORRES LOPEZ',
    cargoDefault: 'Operador de Maquinaria Pesada',
    jefeDefault: { nombre: DEMO_BOSSES.LINEA3.nombre, telefono: DEMO_BOSSES.LINEA3.telefono }
  },
  {
    cedula: '1098765439',
    nombreCompleto: 'CAMILA ANDREA VARGAS MENDOZA',
    cargoDefault: 'Supervisora General de Turno',
    jefeDefault: { nombre: DEMO_BOSSES.LINEA1.nombre, telefono: DEMO_BOSSES.LINEA1.telefono }
  },
  {
    cedula: '1098765440',
    nombreCompleto: 'SANTIAGO JOSE RIVERA CORREA',
    cargoDefault: 'Operario de Formulación y Mezcla',
    jefeDefault: { nombre: DEMO_BOSSES.LINEA3.nombre, telefono: DEMO_BOSSES.LINEA3.telefono }
  },
  {
    cedula: '1098765441',
    nombreCompleto: 'VALENTINA OSPINA LONDOÑO',
    cargoDefault: 'Analista de Control de Mermas',
    jefeDefault: { nombre: DEMO_BOSSES.LINEA4.nombre, telefono: DEMO_BOSSES.LINEA4.telefono }
  }
];

export const INITIAL_SHIFTS: ShiftRecord[] = [
  // Programación para Carlos Andrés González Pérez (Cédula: 1098765432)
  {
    id: 's-101',
    nombreColaborador: 'CARLOS ANDRES GONZALEZ PEREZ',
    cargo: 'Operario de Envasado',
    funciones: 'Operarios de productividad - Alimentación de tolva, control de llenado y verificación de lote',
    coordinador: DEMO_BOSSES.LINEA1,
    fecha: '2026-11-10',
    linea: 'Línea 1 - Envasado Alta Velocidad',
    codigoTurno: 'T1',
    equivalencia: INITIAL_EQUIVALENCES[0]
  },
  {
    id: 's-102',
    nombreColaborador: 'CARLOS ANDRES GONZALEZ PEREZ',
    cargo: 'Operario de Envasado',
    funciones: 'Operarios de productividad - Alimentación de tolva, control de llenado y verificación de lote',
    coordinador: DEMO_BOSSES.LINEA1,
    fecha: '2026-11-11',
    linea: 'Línea 1 - Envasado Alta Velocidad',
    codigoTurno: 'T1',
    equivalencia: INITIAL_EQUIVALENCES[0]
  },
  {
    id: 's-103',
    nombreColaborador: 'CARLOS ANDRES GONZALEZ PEREZ',
    cargo: 'Operario de Empaque',
    funciones: 'Operarios de productividad - Armado de cajas, sellado térmico y paletizado',
    coordinador: DEMO_BOSSES.LINEA2,
    fecha: '2026-11-12',
    linea: 'Línea 2 - Empaque y Paletizado',
    codigoTurno: 'T2',
    equivalencia: INITIAL_EQUIVALENCES[1]
  },
  {
    id: 's-104',
    nombreColaborador: 'CARLOS ANDRES GONZALEZ PEREZ',
    cargo: 'Operario de Empaque',
    funciones: 'Operarios de productividad - Armado de cajas, sellado térmico y paletizado',
    coordinador: DEMO_BOSSES.LINEA2,
    fecha: '2026-11-13',
    linea: 'Línea 2 - Empaque y Paletizado',
    codigoTurno: 'T2',
    equivalencia: INITIAL_EQUIVALENCES[1]
  },
  {
    id: 's-105',
    nombreColaborador: 'CARLOS ANDRES GONZALEZ PEREZ',
    cargo: 'Operario de Envasado',
    funciones: 'Operarios de productividad - Limpieza de boquillas y arranque de línea',
    coordinador: DEMO_BOSSES.LINEA1,
    fecha: '2026-11-14',
    linea: 'Línea 1 - Envasado Alta Velocidad',
    codigoTurno: 'T1',
    equivalencia: INITIAL_EQUIVALENCES[0]
  },
  {
    id: 's-106',
    nombreColaborador: 'CARLOS ANDRES GONZALEZ PEREZ',
    cargo: 'Operario de Envasado',
    coordinador: DEMO_BOSSES.LINEA1,
    fecha: '2026-11-15',
    linea: 'Línea 1 - Envasado Alta Velocidad',
    codigoTurno: 'D',
    equivalencia: INITIAL_EQUIVALENCES[5]
  },
  {
    id: 's-107',
    nombreColaborador: 'CARLOS ANDRES GONZALEZ PEREZ',
    cargo: 'Operario de Envasado',
    funciones: 'Operarios de productividad - Control de llenado turno nocturno',
    coordinador: DEMO_BOSSES.LINEA1,
    fecha: '2026-11-16',
    linea: 'Línea 1 - Envasado Alta Velocidad',
    codigoTurno: 'T3',
    equivalencia: INITIAL_EQUIVALENCES[2]
  },
  {
    id: 's-108',
    nombreColaborador: 'CARLOS ANDRES GONZALEZ PEREZ',
    cargo: 'Operario de Envasado',
    funciones: 'Operarios de productividad - Control de llenado turno nocturno',
    coordinador: DEMO_BOSSES.LINEA1,
    fecha: '2026-11-17',
    linea: 'Línea 1 - Envasado Alta Velocidad',
    codigoTurno: 'T3',
    equivalencia: INITIAL_EQUIVALENCES[2]
  },
  {
    id: 's-109',
    nombreColaborador: 'CARLOS ANDRES GONZALEZ PEREZ',
    cargo: 'Operario de Envasado',
    coordinador: DEMO_BOSSES.LINEA3,
    fecha: '2026-11-18',
    linea: 'Línea 3 - Mezclado y Formulación',
    codigoTurno: 'T4',
    equivalencia: INITIAL_EQUIVALENCES[3]
  },

  // Programación para María Fernanda Rodríguez Silva (Cédula: 1098765433)
  {
    id: 's-201',
    nombreColaborador: 'MARIA FERNANDA RODRIGUEZ SILVA',
    cargo: 'Inspectora de Aseguramiento de Calidad',
    funciones: 'Muestreo de producto terminado y control de etiquetado',
    coordinador: DEMO_BOSSES.LINEA4,
    fecha: '2026-11-10',
    linea: 'Línea 4 - Laboratorio y Control de Calidad',
    codigoTurno: 'T1',
    equivalencia: INITIAL_EQUIVALENCES[0]
  },
  {
    id: 's-202',
    nombreColaborador: 'MARIA FERNANDA RODRIGUEZ SILVA',
    cargo: 'Inspectora de Aseguramiento de Calidad',
    funciones: 'Verificación de peso neto y registro de análisis físico-químico',
    coordinador: DEMO_BOSSES.LINEA4,
    fecha: '2026-11-11',
    linea: 'Línea 4 - Laboratorio y Control de Calidad',
    codigoTurno: 'T1',
    equivalencia: INITIAL_EQUIVALENCES[0]
  },
  {
    id: 's-203',
    nombreColaborador: 'MARIA FERNANDA RODRIGUEZ SILVA',
    cargo: 'Inspectora de Aseguramiento de Calidad',
    funciones: 'Inspección de envase y trazabilidad de lote',
    coordinador: DEMO_BOSSES.LINEA1,
    fecha: '2026-11-12',
    linea: 'Línea 1 - Envasado Alta Velocidad',
    codigoTurno: 'T2',
    equivalencia: INITIAL_EQUIVALENCES[1]
  },
  {
    id: 's-204',
    nombreColaborador: 'MARIA FERNANDA RODRIGUEZ SILVA',
    cargo: 'Inspectora de Aseguramiento de Calidad',
    funciones: 'Inspección de envase y trazabilidad de lote',
    coordinador: DEMO_BOSSES.LINEA1,
    fecha: '2026-11-13',
    linea: 'Línea 1 - Envasado Alta Velocidad',
    codigoTurno: 'T2',
    equivalencia: INITIAL_EQUIVALENCES[1]
  },
  {
    id: 's-205',
    nombreColaborador: 'MARIA FERNANDA RODRIGUEZ SILVA',
    cargo: 'Inspectora de Aseguramiento de Calidad',
    coordinador: DEMO_BOSSES.LINEA4,
    fecha: '2026-11-14',
    linea: 'Línea 4 - Laboratorio y Control de Calidad',
    codigoTurno: 'CAP',
    equivalencia: INITIAL_EQUIVALENCES[7]
  },
  {
    id: 's-206',
    nombreColaborador: 'MARIA FERNANDA RODRIGUEZ SILVA',
    cargo: 'Inspectora de Aseguramiento de Calidad',
    coordinador: DEMO_BOSSES.LINEA4,
    fecha: '2026-11-15',
    linea: 'Línea 4 - Laboratorio y Control de Calidad',
    codigoTurno: 'D',
    equivalencia: INITIAL_EQUIVALENCES[5]
  },

  // Programación para Juan David Martínez Castro (Cédula: 1098765434)
  {
    id: 's-301',
    nombreColaborador: 'JUAN DAVID MARTINEZ CASTRO',
    cargo: 'Operario de Empaque Secundario',
    funciones: 'Encajado y verificación de sellado térmico',
    coordinador: DEMO_BOSSES.LINEA2,
    fecha: '2026-11-10',
    linea: 'Línea 2 - Empaque y Paletizado',
    codigoTurno: 'T2',
    equivalencia: INITIAL_EQUIVALENCES[1]
  },
  {
    id: 's-302',
    nombreColaborador: 'JUAN DAVID MARTINEZ CASTRO',
    cargo: 'Operario de Empaque Secundario',
    funciones: 'Encajado y verificación de sellado térmico',
    coordinador: DEMO_BOSSES.LINEA2,
    fecha: '2026-11-11',
    linea: 'Línea 2 - Empaque y Paletizado',
    codigoTurno: 'T2',
    equivalencia: INITIAL_EQUIVALENCES[1]
  },
  {
    id: 's-303',
    nombreColaborador: 'JUAN DAVID MARTINEZ CASTRO',
    cargo: 'Operario de Empaque Secundario',
    funciones: 'Paletizado y embalaje final en Línea 2',
    coordinador: DEMO_BOSSES.LINEA2,
    fecha: '2026-11-12',
    linea: 'Línea 2 - Empaque y Paletizado',
    codigoTurno: 'T2',
    equivalencia: INITIAL_EQUIVALENCES[1]
  },
  {
    id: 's-304',
    nombreColaborador: 'JUAN DAVID MARTINEZ CASTRO',
    cargo: 'Operario de Empaque Secundario',
    coordinador: DEMO_BOSSES.LINEA3,
    fecha: '2026-11-13',
    linea: 'Línea 3 - Mezclado y Formulación',
    codigoTurno: 'T3',
    equivalencia: INITIAL_EQUIVALENCES[2]
  },
  {
    id: 's-305',
    nombreColaborador: 'JUAN DAVID MARTINEZ CASTRO',
    cargo: 'Operario de Empaque Secundario',
    coordinador: DEMO_BOSSES.LINEA5,
    fecha: '2026-11-14',
    linea: 'Línea 5 - Mantenimiento Preventivo',
    codigoTurno: 'T5',
    equivalencia: INITIAL_EQUIVALENCES[4]
  },

  // Programación para Luisa Paola Sánchez Vega (Cédula: 1098765435)
  {
    id: 's-401',
    nombreColaborador: 'LUISA PAOLA SANCHEZ VEGA',
    cargo: 'Líder Técnico de Mezclado',
    coordinador: DEMO_BOSSES.LINEA3,
    fecha: '2026-11-10',
    linea: 'Línea 3 - Mezclado y Formulación',
    codigoTurno: 'T3',
    equivalencia: INITIAL_EQUIVALENCES[2]
  },
  {
    id: 's-402',
    nombreColaborador: 'LUISA PAOLA SANCHEZ VEGA',
    cargo: 'Líder Técnico de Mezclado',
    coordinador: DEMO_BOSSES.LINEA3,
    fecha: '2026-11-11',
    linea: 'Línea 3 - Mezclado y Formulación',
    codigoTurno: 'T3',
    equivalencia: INITIAL_EQUIVALENCES[2]
  },
  {
    id: 's-403',
    nombreColaborador: 'LUISA PAOLA SANCHEZ VEGA',
    cargo: 'Líder Técnico de Mezclado',
    coordinador: DEMO_BOSSES.LINEA3,
    fecha: '2026-11-12',
    linea: 'Línea 3 - Mezclado y Formulación',
    codigoTurno: 'T3',
    equivalencia: INITIAL_EQUIVALENCES[2]
  },
  {
    id: 's-404',
    nombreColaborador: 'LUISA PAOLA SANCHEZ VEGA',
    cargo: 'Líder Técnico de Mezclado',
    coordinador: DEMO_BOSSES.LINEA3,
    fecha: '2026-11-13',
    linea: 'Línea 3 - Mezclado y Formulación',
    codigoTurno: 'D',
    equivalencia: INITIAL_EQUIVALENCES[5]
  },

  // Programación para Julián Andrés Morales Duarte (Cédula: 1098765436)
  {
    id: 's-501',
    cedula: '1098765436',
    nombreColaborador: 'JULIAN ANDRES MORALES DUARTE',
    cargo: 'Técnico de Mantenimiento Electromecánico',
    funciones: 'Inspección de tableros eléctricos, lubricación y ajuste preventivo',
    coordinador: DEMO_BOSSES.LINEA5,
    fecha: '2026-11-10',
    linea: 'Línea 5 - Mantenimiento Preventivo',
    codigoTurno: 'T4',
    equivalencia: INITIAL_EQUIVALENCES[3]
  },
  {
    id: 's-502',
    cedula: '1098765436',
    nombreColaborador: 'JULIAN ANDRES MORALES DUARTE',
    cargo: 'Técnico de Mantenimiento Electromecánico',
    funciones: 'Calibración de sensores y mantenimiento de bandas transportadoras',
    coordinador: DEMO_BOSSES.LINEA5,
    fecha: '2026-11-11',
    linea: 'Línea 5 - Mantenimiento Preventivo',
    codigoTurno: 'T4',
    equivalencia: INITIAL_EQUIVALENCES[3]
  },
  {
    id: 's-503',
    cedula: '1098765436',
    nombreColaborador: 'JULIAN ANDRES MORALES DUARTE',
    cargo: 'Técnico de Mantenimiento Electromecánico',
    funciones: 'Soporte técnico en arranque y cambio de formato en envasadora',
    coordinador: DEMO_BOSSES.LINEA1,
    fecha: '2026-11-12',
    linea: 'Línea 1 - Envasado Alta Velocidad',
    codigoTurno: 'T1',
    equivalencia: INITIAL_EQUIVALENCES[0]
  },
  {
    id: 's-504',
    cedula: '1098765436',
    nombreColaborador: 'JULIAN ANDRES MORALES DUARTE',
    cargo: 'Técnico de Mantenimiento Electromecánico',
    funciones: 'Revisión de bombas dosificadoras y válvulas neumáticas',
    coordinador: DEMO_BOSSES.LINEA1,
    fecha: '2026-11-13',
    linea: 'Línea 1 - Envasado Alta Velocidad',
    codigoTurno: 'T1',
    equivalencia: INITIAL_EQUIVALENCES[0]
  },
  {
    id: 's-505',
    cedula: '1098765436',
    nombreColaborador: 'JULIAN ANDRES MORALES DUARTE',
    cargo: 'Técnico de Mantenimiento Electromecánico',
    funciones: 'Ajuste de selladoras y revisión de paletizadora automática',
    coordinador: DEMO_BOSSES.LINEA2,
    fecha: '2026-11-14',
    linea: 'Línea 2 - Empaque y Paletizado',
    codigoTurno: 'T2',
    equivalencia: INITIAL_EQUIVALENCES[1]
  },
  {
    id: 's-506',
    cedula: '1098765436',
    nombreColaborador: 'JULIAN ANDRES MORALES DUARTE',
    cargo: 'Técnico de Mantenimiento Electromecánico',
    coordinador: DEMO_BOSSES.LINEA5,
    fecha: '2026-11-15',
    linea: 'Línea 5 - Mantenimiento Preventivo',
    codigoTurno: 'D',
    equivalencia: INITIAL_EQUIVALENCES[5]
  },
  {
    id: 's-507',
    cedula: '1098765436',
    nombreColaborador: 'JULIAN ANDRES MORALES DUARTE',
    cargo: 'Técnico de Mantenimiento Electromecánico',
    coordinador: DEMO_BOSSES.LINEA3,
    fecha: '2026-11-16',
    linea: 'Línea 3 - Mezclado y Formulación',
    codigoTurno: 'T3',
    equivalencia: INITIAL_EQUIVALENCES[2]
  },
  {
    id: 's-508',
    cedula: '1098765436',
    nombreColaborador: 'JULIAN ANDRES MORALES DUARTE',
    cargo: 'Técnico de Mantenimiento Electromecánico',
    coordinador: DEMO_BOSSES.LINEA3,
    fecha: '2026-11-17',
    linea: 'Línea 3 - Mezclado y Formulación',
    codigoTurno: 'T3',
    equivalencia: INITIAL_EQUIVALENCES[2]
  },
  {
    id: 's-509',
    cedula: '1098765436',
    nombreColaborador: 'JULIAN ANDRES MORALES DUARTE',
    cargo: 'Técnico de Mantenimiento Electromecánico',
    coordinador: DEMO_BOSSES.LINEA4,
    fecha: '2026-11-18',
    linea: 'Línea 4 - Laboratorio y Control de Calidad',
    codigoTurno: 'CAP',
    equivalencia: INITIAL_EQUIVALENCES[7]
  },

  // Programación para Andrés Felipe Morales Duarte (Cédula: 1098765442)
  {
    id: 's-601',
    cedula: '1098765442',
    nombreColaborador: 'ANDRES FELIPE MORALES DUARTE',
    cargo: 'Técnico Electromecánico de Envasado',
    funciones: 'Ajuste mecánico y soporte continuo en Línea 1',
    coordinador: DEMO_BOSSES.LINEA1,
    fecha: '2026-11-10',
    linea: 'Línea 1 - Envasado Alta Velocidad',
    codigoTurno: 'T1',
    equivalencia: INITIAL_EQUIVALENCES[0]
  },
  {
    id: 's-602',
    cedula: '1098765442',
    nombreColaborador: 'ANDRES FELIPE MORALES DUARTE',
    cargo: 'Técnico Electromecánico de Envasado',
    funciones: 'Ajuste mecánico y soporte continuo en Línea 1',
    coordinador: DEMO_BOSSES.LINEA1,
    fecha: '2026-11-11',
    linea: 'Línea 1 - Envasado Alta Velocidad',
    codigoTurno: 'T1',
    equivalencia: INITIAL_EQUIVALENCES[0]
  },

  // Programación adicional en Línea 1 para Camila Andrea Vargas Mendoza (Cédula: 1098765439)
  {
    id: 's-701',
    cedula: '1098765439',
    nombreColaborador: 'CAMILA ANDREA VARGAS MENDOZA',
    cargo: 'Supervisora General de Turno',
    funciones: 'Coordinación operativa y verificación de metas de producción',
    coordinador: DEMO_BOSSES.LINEA1,
    fecha: '2026-11-10',
    linea: 'Línea 1 - Envasado Alta Velocidad',
    codigoTurno: 'T1',
    equivalencia: INITIAL_EQUIVALENCES[0]
  }
];

export const INITIAL_ALERTS: SystemAlert[] = [
  {
    id: 'alt-info-1',
    tipo: 'formato_invalido',
    nivel: 'info',
    titulo: 'Sincronización de Archivos Activa',
    mensaje: 'El sistema tiene precargada la programación semanal y la tabla de equivalencias oficial de planta.',
    detalle: 'Puedes subir nuevos archivos Excel (.xlsx) de Colaboradores y Programación en la pestaña de Administración.',
    fechaRegistro: new Date().toISOString()
  }
];
