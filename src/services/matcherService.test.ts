import test from 'node:test';
import assert from 'node:assert/strict';
import * as XLSX from 'xlsx';
import {
  isProductivityOperatorText,
  isProductionOperatorText,
  isPreparationLeaderText,
  getLineTeamRole,
  getLineTeamRoleLabel,
  isCollaboratorProductivityOperator,
  buildLineRosterForCollaborator,
  queryShiftsByCedula,
  applyCoordinatorAssignmentsToCollaborators
} from './matcherService';
import {
  parseScheduleAndEquivalencesFile,
  parseUniversalExcelFile
} from './excelService';
import { INITIAL_COLLABORATORS, INITIAL_EQUIVALENCES, INITIAL_SHIFTS } from '../data/initialData';
import type { Collaborator, CoordinatorAssignment, ShiftEquivalence, ShiftRecord } from '../types/shifts';

function toArrayBuffer(uint8: Uint8Array): ArrayBuffer {
  return uint8.buffer.slice(uint8.byteOffset, uint8.byteOffset + uint8.byteLength) as ArrayBuffer;
}

test('isProductivityOperatorText recognizes singular, plural, accents, and rejects unrelated roles', () => {
  assert.equal(isProductivityOperatorText('Operarios de productividad - Envasado'), true);
  assert.equal(isProductivityOperatorText('Operario de productividad'), true);
  assert.equal(isProductivityOperatorText('OPERADORAS DE PRODUCTIVIDAD'), true);
  assert.equal(isProductivityOperatorText('Operaria en productividad'), true);
  assert.equal(isProductivityOperatorText('Técnico de Mantenimiento'), false);
  assert.equal(isProductivityOperatorText('Inspectora de Calidad'), false);
  assert.equal(isProductivityOperatorText(''), false);
});

test('queryShiftsByCedula enables line roster for productivity operators and hides it for non-productivity staff', () => {
  const equivMap = new Map<string, ShiftEquivalence>();
  INITIAL_EQUIVALENCES.forEach((e) => equivMap.set(e.codigo, e));

  const prodRes = queryShiftsByCedula('1098765432', INITIAL_COLLABORATORS, INITIAL_SHIFTS, equivMap, []);
  assert.ok(prodRes.result);
  assert.equal(prodRes.result.esOperarioProductividad, true);
  assert.ok(prodRes.result.personalLinea && prodRes.result.personalLinea.length > 0);
  // Ensure boss info with phone is resolved on Carlos's shifts
  const shiftsWithBoss = prodRes.result.turnos.filter((t) => Boolean(t.coordinador?.nombre && t.coordinador?.telefono));
  assert.equal(shiftsWithBoss.length, prodRes.result.turnos.length);
  // Ensure teammates on Línea 1 / Línea 2 appear and rest shifts ('D') are excluded
  assert.equal(prodRes.result.personalLinea.some((r) => r.codigoTurno === 'D'), false);
  assert.equal(
    prodRes.result.personalLinea.some((r) => r.nombreColaborador.includes('ANDRES FELIPE MORALES')),
    true
  );
  assert.equal(
    prodRes.result.personalLinea.some((r) => r.nombreColaborador.includes('JUAN DAVID MARTINEZ')),
    true
  );
  // Ensure LineTeammateRecord never carries a cedula property
  for (const item of prodRes.result.personalLinea) {
    assert.equal('cedula' in item, false);
  }

  const regularRes = queryShiftsByCedula('1098765436', INITIAL_COLLABORATORS, INITIAL_SHIFTS, equivMap, []);
  assert.ok(regularRes.result);
  assert.equal(regularRes.result.esOperarioProductividad, false);
  assert.deepEqual(regularRes.result.personalLinea, []);
  assert.ok(regularRes.result.turnos[0]?.coordinador?.nombre);
  assert.ok(regularRes.result.turnos[0]?.coordinador?.telefono);
});

test('queryShiftsByCedula applies jefeDefault fallback including fotoUrl and leaves unassigned workers without a boss', () => {
  const equivMap = new Map<string, ShiftEquivalence>();
  equivMap.set('T1', { codigo: 'T1', descripcion: 'Mañana', horario: '06:00 a 14:00', categoria: 'operativo' });

  const samplePhoto = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';
  const cols: Collaborator[] = [
    {
      cedula: '900111222',
      nombreCompleto: 'LAURA VALENTINA DIAZ',
      cargoDefault: 'Operaria',
      funcionesDefault: 'Operario de productividad',
      jefeDefault: { nombre: 'ANDRES FELIPE CORRAL', telefono: '3107757254', fotoUrl: samplePhoto }
    },
    {
      cedula: '900888777',
      nombreCompleto: 'SOFIA PEREZ',
      cargoDefault: 'Operaria',
      funcionesDefault: 'Empaque'
    }
  ];
  const shifts: ShiftRecord[] = [
    {
      id: 'sh-1',
      nombreColaborador: 'LAURA VALENTINA DIAZ',
      cedula: '900111222',
      cargo: 'Operaria',
      fecha: '2026-12-01',
      linea: 'Línea 1 - Envasado',
      codigoTurno: 'T1'
    },
    {
      id: 'sh-2',
      nombreColaborador: 'LAURA VALENTINA DIAZ',
      cedula: '900111222',
      cargo: 'Operaria',
      fecha: '2026-12-02',
      linea: 'Línea 1 - Envasado',
      codigoTurno: 'T1',
      coordinador: { id: 'coord-andres', nombre: 'ANDRES FELIPE CORRAL' }
    },
    {
      id: 'sh-teammate',
      nombreColaborador: 'PEDRO PABLO ROJAS',
      cedula: '900333444',
      cargo: 'Empaque',
      fecha: '2026-12-01',
      linea: 'Línea 1 - Envasado',
      codigoTurno: 'T1',
      coordinador: { id: 'coord-andres', nombre: 'ANDRES FELIPE CORRAL', telefono: '3107757254', fotoUrl: samplePhoto }
    },
    {
      id: 'sh-unassigned',
      nombreColaborador: 'SOFIA PEREZ',
      cedula: '900888777',
      cargo: 'Operaria',
      fecha: '2026-12-01',
      linea: 'Línea 1 - Envasado',
      codigoTurno: 'T1'
    }
  ];

  const q = queryShiftsByCedula('900111222', cols, shifts, equivMap, []);
  assert.ok(q.result);
  assert.equal(q.result.esOperarioProductividad, true);
  assert.equal(q.result.turnos[0].coordinador?.nombre, 'ANDRES FELIPE CORRAL');
  assert.equal(q.result.turnos[0].coordinador?.telefono, '3107757254');
  assert.equal(q.result.turnos[0].coordinador?.fotoUrl, samplePhoto);
  assert.equal(q.result.turnos[1].coordinador?.telefono, '3107757254');
  assert.equal(q.result.turnos[1].coordinador?.fotoUrl, samplePhoto);

  const qUnassigned = queryShiftsByCedula('900888777', cols, shifts, equivMap, []);
  assert.ok(qUnassigned.result);
  assert.equal(qUnassigned.result.colaborador.jefeDefault, undefined);
  assert.equal(qUnassigned.result.turnos[0].coordinador, undefined);

  const roster = buildLineRosterForCollaborator(cols[0], q.result.turnos, shifts, equivMap);
  assert.equal(roster.some((r) => r.nombreColaborador === 'PEDRO PABLO ROJAS' && r.esMismoTurno), true);
  assert.equal(isCollaboratorProductivityOperator(cols[0], q.result.turnos), true);
});

test('Excel parsers extract inline JEFE ASIGNADO / TELEFONO JEFE and separate coordinator sheet', async () => {
  const wb = XLSX.utils.book_new();
  const masterRows = [
    ['CEDULA', 'NOMBRE COMPLETO', 'CARGO HABITUAL', 'FUNCIONES', 'JEFE ASIGNADO', 'TELEFONO JEFE'],
    ['55512345', 'CARLA GOMEZ', 'Operaria', 'Operarios de productividad - Llenado', 'ANDRES CORRAL', '3107757254'],
    ['55599999', 'MATEO SILVA', 'Operario', 'Empaque', 'ANDRES CORRAL', '3107757254']
  ];
  const scheduleRows = [
    ['NOMBRE DEL COLABORADOR', 'CARGO', 'FUNCIONES', 'FECHA', 'LINEA DE PRODUCCION', 'TURNO'],
    ['CARLA GOMEZ', 'Operaria', 'Operarios de productividad - Llenado', '2026-12-10', 'Línea 1', 'T1'],
    ['MATEO SILVA', 'Operario', 'Empaque', '2026-12-10', 'Línea 1', 'T1']
  ];
  const coordRows = [
    ['AREA / LINEA', 'TURNO', 'JEFE ASIGNADO', 'TELEFONO'],
    ['Línea 1', 'T1', 'ANDRES CORRAL', '3107757254']
  ];
  const equivRows = [
    ['CODIGO', 'DESCRIPCION', 'HORARIO'],
    ['T1', 'Turno Mañana', '06:00 a 14:00']
  ];

  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(masterRows), 'Colaboradores');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(scheduleRows), 'Programacion');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(coordRows), 'Jefes_Asignados');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(equivRows), 'Tabla de equivalencias');

  const bytes = XLSX.write(wb, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer | Uint8Array;
  const buf = bytes instanceof Uint8Array ? toArrayBuffer(bytes) : bytes;

  const schedOnly = await parseScheduleAndEquivalencesFile(buf);
  assert.equal(schedOnly.shifts.length, 2);
  assert.equal(schedOnly.matchedCoordinatorsCount, 2);
  assert.equal(schedOnly.shifts[0].coordinador?.nombre, 'ANDRES CORRAL');
  assert.equal(schedOnly.shifts[0].coordinador?.telefono, '3107757254');

  const universal = await parseUniversalExcelFile(buf);
  assert.equal(universal.collaborators.length, 2);
  assert.equal(universal.collaborators[0].jefeDefault?.nombre, 'ANDRES CORRAL');
  assert.equal(universal.collaborators[0].jefeDefault?.telefono, '3107757254');
  assert.equal(universal.shifts[0].coordinador?.telefono, '3107757254');
});

test('Coordinadora asignado sheet cross-references by cedula, enriches photo/phone from directory, and clears unlisted workers', async () => {
  const samplePhotoUrl = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';
  const wb = XLSX.utils.book_new();
  const masterRows = [
    ['CEDULA', 'NOMBRE COMPLETO', 'CARGO HABITUAL', 'FUNCIONES', 'JEFE ASIGNADO'],
    ['100111222', 'CAMILA TORRES', 'Operaria', 'Operarios de productividad', 'JEFE ANTIGUO'],
    ['100333444', 'LUIS MENDOZA', 'Operario', 'Empaque', 'JEFE ANTIGUO']
  ];
  const scheduleRows = [
    ['NOMBRE DEL COLABORADOR', 'CARGO', 'FUNCIONES', 'FECHA', 'LINEA DE PRODUCCION', 'TURNO'],
    ['CAMILA TORRES', 'Operaria', 'Operarios de productividad', '2026-12-12', 'Línea 2', 'T1'],
    ['LUIS MENDOZA', 'Operario', 'Empaque', '2026-12-12', 'Línea 2', 'T1']
  ];
  // Cross-reference sheet maps ONLY 100111222 -> DIANA LOPEZ (omits 100333444!)
  const coordAsignadoRows = [
    ['CEDULA', 'NOMBRE TRABAJADOR', 'COORDINADORA ASIGNADA'],
    ['100111222', 'CAMILA TORRES', 'DIANA LOPEZ']
  ];
  // Sibling coordinator directory provides DIANA LOPEZ phone + photo URL
  const coordDirRows = [
    ['COORDINADORA', 'TELEFONO', 'FOTO'],
    ['DIANA LOPEZ', '3159998877', samplePhotoUrl]
  ];
  const equivRows = [
    ['CODIGO', 'DESCRIPCION', 'HORARIO'],
    ['T1', 'Turno Mañana', '06:00 a 14:00']
  ];

  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(masterRows), 'Colaboradores');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(scheduleRows), 'Programacion');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(coordAsignadoRows), 'Coordinadora asignado');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(coordDirRows), 'Programacion coordinadores');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(equivRows), 'Tabla de equivalencias');

  const bytes = XLSX.write(wb, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer | Uint8Array;
  const buf = bytes instanceof Uint8Array ? toArrayBuffer(bytes) : bytes;

  const universal = await parseUniversalExcelFile(buf);
  const camilaCol = universal.collaborators.find((c) => c.cedula === '100111222');
  const luisCol = universal.collaborators.find((c) => c.cedula === '100333444');
  assert.ok(camilaCol);
  assert.ok(luisCol);

  assert.equal(camilaCol.jefeDefault?.nombre, 'DIANA LOPEZ');
  assert.equal(camilaCol.jefeDefault?.telefono, '3159998877');
  assert.equal(camilaCol.jefeDefault?.fotoUrl, samplePhotoUrl);

  // Unlisted worker MUST NOT inherit stale 'JEFE ANTIGUO' or any coordinator fallback
  assert.equal(luisCol.jefeDefault, undefined);

  const camilaShift = universal.shifts.find((s) => s.nombreColaborador.includes('CAMILA'));
  const luisShift = universal.shifts.find((s) => s.nombreColaborador.includes('LUIS'));
  assert.ok(camilaShift);
  assert.ok(luisShift);
  assert.equal(camilaShift.coordinador?.nombre, 'DIANA LOPEZ');
  assert.equal(camilaShift.coordinador?.telefono, '3159998877');
  assert.equal(camilaShift.coordinador?.fotoUrl, samplePhotoUrl);
  assert.equal(luisShift.coordinador, undefined);

  // Verify applyCoordinatorAssignmentsToCollaborators directly as well
  const assignments: CoordinatorAssignment[] = [
    { cedulaTrabajador: '100111222', nombre: 'DIANA LOPEZ', telefono: '3159998877', fotoUrl: samplePhotoUrl }
  ];
  const updatedCols = applyCoordinatorAssignmentsToCollaborators(
    [
      { cedula: '100111222', nombreCompleto: 'CAMILA TORRES', jefeDefault: { nombre: 'VIEJO' } },
      { cedula: '100333444', nombreCompleto: 'LUIS MENDOZA', jefeDefault: { nombre: 'VIEJO' } }
    ],
    assignments
  );
  assert.equal(updatedCols[0].jefeDefault?.nombre, 'DIANA LOPEZ');
  assert.equal(updatedCols[0].jefeDefault?.fotoUrl, samplePhotoUrl);
  assert.equal(updatedCols[1].jefeDefault, undefined);
});

import JSZip from 'jszip';
import { applyCoordinatorsToShifts } from './matcherService';
import { parseMasterCollaboratorsFile } from './excelService';

async function attachPngDrawingToSheet(
  xlsxBuffer: ArrayBuffer,
  sheetNumber1Based: number,
  anchors: Array<{ row0: number; col0: number; mediaName: string; pngBytes: Uint8Array }>
): Promise<ArrayBuffer> {
  const zip = await JSZip.loadAsync(xlsxBuffer);
  const sheetXmlPath = `xl/worksheets/sheet${sheetNumber1Based}.xml`;
  const sheetRelsPath = `xl/worksheets/_rels/sheet${sheetNumber1Based}.xml.rels`;
  const drawingPath = `xl/drawings/drawing${sheetNumber1Based}.xml`;
  const drawingRelsPath = `xl/drawings/_rels/drawing${sheetNumber1Based}.xml.rels`;

  const relEntries: string[] = [];
  const anchorXmls: string[] = [];
  anchors.forEach((a, idx) => {
    const rId = `rId${idx + 1}`;
    zip.file(`xl/media/${a.mediaName}`, a.pngBytes);
    relEntries.push(
      `<Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${a.mediaName}"/>`
    );
    anchorXmls.push(`
      <xdr:twoCellAnchor>
        <xdr:from><xdr:col>${a.col0}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${a.row0}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
        <xdr:to><xdr:col>${a.col0 + 1}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${a.row0 + 1}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
        <xdr:pic>
          <xdr:nvPicPr><xdr:cNvPr id="${idx + 1}" name="Pic ${idx + 1}"/><xdr:cNvPicPr/></xdr:nvPicPr>
          <xdr:blipFill><a:blip r:embed="${rId}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>
          <xdr:spPr/>
        </xdr:pic>
        <xdr:clientData/>
      </xdr:twoCellAnchor>
    `);
  });

  zip.file(
    drawingRelsPath,
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${relEntries.join('')}</Relationships>`
  );
  zip.file(
    drawingPath,
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">${anchorXmls.join('')}</xdr:wsDr>`
  );
  zip.file(
    sheetRelsPath,
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing${sheetNumber1Based}.xml"/></Relationships>`
  );

  let sheetXml = await zip.file(sheetXmlPath)!.async('string');
  if (!sheetXml.includes('<drawing')) {
    sheetXml = sheetXml.replace('</worksheet>', '<drawing r:id="rId1"/></worksheet>');
    if (!sheetXml.includes('xmlns:r=')) {
      sheetXml = sheetXml.replace(
        '<worksheet ',
        '<worksheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
      );
    }
    zip.file(sheetXmlPath, sheetXml);
  }

  const contentTypesPath = '[Content_Types].xml';
  let ctXml = await zip.file(contentTypesPath)!.async('string');
  if (!ctXml.includes('Extension="png"')) {
    ctXml = ctXml.replace('</Types>', '<Default Extension="png" ContentType="image/png"/></Types>');
  }
  if (!ctXml.includes(`/xl/drawings/drawing${sheetNumber1Based}.xml`)) {
    ctXml = ctXml.replace(
      '</Types>',
      `<Override PartName="/xl/drawings/drawing${sheetNumber1Based}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>`
    );
  }
  zip.file(contentTypesPath, ctXml);

  const out = await zip.generateAsync({ type: 'arraybuffer' });
  return out;
}

test('Base de datos JEFE ASIGNADO merges photo & phone from informacion coordinadores and leaves NO TIENE JEFE / blanks unassigned', async () => {
  const pngBase64 = 'iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAYAAABytg0kAAAAEklEQVR42mP8z8BQzwAEjFAMAAYAAf+j6+UAAAAASUVORK5CYII=';
  const pngBytes = Uint8Array.from(Buffer.from(pngBase64, 'base64'));

  const wb = XLSX.utils.book_new();
  const baseDatosRows = [
    ['CEDULA', 'NOMBRE COMPLETO', 'CARGO', 'FUNCIONES', 'JEFE ASIGNADO'],
    ['100111222', 'CAMILA TORRES', 'Operaria', 'Operarios de productividad', 'DIANA LOPEZ'],
    ['100222333', 'MATEO ROJAS', 'Operario', 'Empaque', 'CARLOS'],
    ['100333444', 'LUIS MENDOZA', 'Operario', 'Empaque', 'NO TIENE JEFE'],
    ['100444555', 'VALENTINA GOMEZ', 'Operaria', 'Calidad', '']
  ];
  const infoCoordsRows = [
    ['CEDULA', 'COORDINADOR', 'NUMERO DE TELEFONO', 'FOTO'],
    ['43900111', 'DIANA LOPEZ', '3159998877', ''],
    ['71800222', 'CARLOS MENDOZA', '3204445566', '']
  ];
  const scheduleRows = [
    ['CEDULA', 'NOMBRE DEL COLABORADOR', 'CARGO', 'FUNCIONES', 'FECHA', 'LINEA DE PRODUCCION', 'TURNO'],
    ['100111222', 'CAMILA TORRES', 'Operaria', 'Operarios de productividad', '2026-12-16', 'Línea 1', 'T1'],
    ['100222333', 'MATEO ROJAS', 'Operario', 'Empaque', '2026-12-16', 'Línea 1', 'T1'],
    ['100333444', 'LUIS MENDOZA', 'Operario', 'Empaque', '2026-12-16', 'Línea 1', 'T1'],
    ['100444555', 'VALENTINA GOMEZ', 'Operaria', 'Calidad', '2026-12-16', 'Línea 1', 'T1']
  ];
  const equivRows = [
    ['CODIGO', 'DESCRIPCION', 'HORARIO'],
    ['T1', 'Turno Mañana', '06:00 a 14:00']
  ];

  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(baseDatosRows), 'Base de datos');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(infoCoordsRows), 'informacion coordinadores');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(scheduleRows), 'Programacion');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(equivRows), 'Tabla de equivalencias');

  const rawBytes = XLSX.write(wb, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer | Uint8Array;
  const rawBuf = rawBytes instanceof Uint8Array ? toArrayBuffer(rawBytes) : rawBytes;
  const bufWithImgs = await attachPngDrawingToSheet(rawBuf, 2, [
    { row0: 1, col0: 3, mediaName: 'diana.png', pngBytes },
    { row0: 2, col0: 3, mediaName: 'carlos.png', pngBytes }
  ]);

  const res = await parseUniversalExcelFile(bufWithImgs);
  assert.equal(res.hasMasterDatabase, true);
  assert.equal(res.trainingNotes.length, 0);
  assert.equal(res.coordinatorAssignments.length, 2);
  assert.equal(
    res.coordinatorAssignments.some((c) => /telefono|numero/i.test(c.nombre)),
    false
  );

  const camila = res.collaborators.find((c) => c.cedula === '100111222');
  const mateo = res.collaborators.find((c) => c.cedula === '100222333');
  const luis = res.collaborators.find((c) => c.cedula === '100333444');
  const valentina = res.collaborators.find((c) => c.cedula === '100444555');

  assert.equal(camila?.jefeDefault?.nombre, 'DIANA LOPEZ');
  assert.equal(camila?.jefeDefault?.telefono, '3159998877');
  assert.ok(camila?.jefeDefault?.fotoUrl?.startsWith('data:image/png;base64,'));

  // Shorthand "CARLOS" in Base de datos upgrades to full name "CARLOS MENDOZA" + phone + photo
  assert.equal(mateo?.jefeDefault?.nombre, 'CARLOS MENDOZA');
  assert.equal(mateo?.jefeDefault?.telefono, '3204445566');
  assert.ok(mateo?.jefeDefault?.fotoUrl?.startsWith('data:image/png;base64,'));

  // Placeholder "NO TIENE JEFE" and blank cells must stay unassigned
  assert.equal(luis?.jefeDefault, undefined);
  assert.equal(valentina?.jefeDefault, undefined);

  const camilaShift = res.shifts.find((s) => s.cedula === '100111222');
  const mateoShift = res.shifts.find((s) => s.cedula === '100222333');
  const luisShift = res.shifts.find((s) => s.cedula === '100333444');
  const valShift = res.shifts.find((s) => s.cedula === '100444555');

  assert.equal(camilaShift?.coordinador?.nombre, 'DIANA LOPEZ');
  assert.equal(camilaShift?.coordinador?.telefono, '3159998877');
  assert.ok(camilaShift?.coordinador?.fotoUrl?.startsWith('data:image/png;base64,'));

  assert.equal(mateoShift?.coordinador?.nombre, 'CARLOS MENDOZA');
  assert.equal(mateoShift?.coordinador?.telefono, '3204445566');
  assert.ok(mateoShift?.coordinador?.fotoUrl?.startsWith('data:image/png;base64,'));

  // informacion coordinadores must NEVER act as fallback boss on unassigned workers
  assert.equal(luisShift?.coordinador, undefined);
  assert.equal(valShift?.coordinador, undefined);

  // Also test two-file separation: Maestro parsed separately + directory-only schedule file
  const wbMaster = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wbMaster, XLSX.utils.aoa_to_sheet(baseDatosRows), 'Base de datos');
  const masterBytes = XLSX.write(wbMaster, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer | Uint8Array;
  const masterParsed = await parseMasterCollaboratorsFile(
    masterBytes instanceof Uint8Array ? toArrayBuffer(masterBytes) : masterBytes
  );
  assert.equal(masterParsed.collaborators.find((c) => c.cedula === '100333444')?.jefeDefault, undefined);

  const wbSched = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wbSched, XLSX.utils.aoa_to_sheet(scheduleRows), 'Programacion');
  XLSX.utils.book_append_sheet(wbSched, XLSX.utils.aoa_to_sheet(infoCoordsRows), 'informacion coordinadores');
  XLSX.utils.book_append_sheet(wbSched, XLSX.utils.aoa_to_sheet(equivRows), 'Tabla de equivalencias');
  const schedBytes = XLSX.write(wbSched, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer | Uint8Array;
  const schedWithImgs = await attachPngDrawingToSheet(
    schedBytes instanceof Uint8Array ? toArrayBuffer(schedBytes) : schedBytes,
    2,
    [{ row0: 1, col0: 3, mediaName: 'diana.png', pngBytes }]
  );
  const schedUniversal = await parseUniversalExcelFile(schedWithImgs);
  // Schedule-only universal file must report hasMasterDatabase=false so Base de datos isn't wiped
  assert.equal(schedUniversal.hasMasterDatabase, false);

  const crossCols = applyCoordinatorAssignmentsToCollaborators(
    masterParsed.collaborators,
    schedUniversal.coordinatorAssignments
  );
  const crossCamila = crossCols.find((c) => c.cedula === '100111222');
  const crossLuis = crossCols.find((c) => c.cedula === '100333444');
  assert.equal(crossCamila?.jefeDefault?.telefono, '3159998877');
  assert.ok(crossCamila?.jefeDefault?.fotoUrl?.startsWith('data:image/png;base64,'));
  assert.equal(crossLuis?.jefeDefault, undefined);

  const equivMap = new Map<string, ShiftEquivalence>([
    ['T1', { codigo: 'T1', descripcion: 'Mañana', horario: '06:00 a 14:00', categoria: 'operativo' }]
  ]);
  const crossShiftsInput: ShiftRecord[] = [
    {
      id: 's1',
      nombreColaborador: 'CAMILA TORRES',
      cedula: '100111222',
      cargo: 'Operaria',
      fecha: '2026-12-16',
      linea: 'Línea 1',
      codigoTurno: 'T1',
      coordinador: { id: 'c1', nombre: 'DIANA LOPEZ' }
    },
    {
      id: 's2',
      nombreColaborador: 'LUIS MENDOZA',
      cedula: '100333444',
      cargo: 'Operario',
      fecha: '2026-12-16',
      linea: 'Línea 1',
      codigoTurno: 'T1'
    }
  ];
  const { shifts: appliedShifts } = applyCoordinatorsToShifts(
    crossShiftsInput,
    schedUniversal.coordinatorAssignments,
    Array.from(equivMap.values())
  );
  assert.equal(appliedShifts[0].coordinador?.telefono, '3159998877');
  assert.ok(appliedShifts[0].coordinador?.fotoUrl?.startsWith('data:image/png;base64,'));
  assert.equal(appliedShifts[1].coordinador, undefined);
});

test('Base de datos TELEFONO DEL JEFE ASIGNADO ignores earlier worker TELEFONO column and keeps Base de datos phone priority', async () => {
  const pngBase64 = 'iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAYAAABytg0kAAAAEklEQVR42mP8z8BQzwAEjFAMAAYAAf+j6+UAAAAASUVORK5CYII=';
  const pngBytes = Uint8Array.from(Buffer.from(pngBase64, 'base64'));

  const wb = XLSX.utils.book_new();
  // Worker TELEFONO appears BEFORE JEFE ASIGNADO and TELEFONO DEL JEFE ASIGNADO (as numeric Excel value)
  const baseDatosRows: any[][] = [
    ['CEDULA', 'NOMBRE COMPLETO', 'TELEFONO', 'CARGO', 'FUNCIONES', 'JEFE ASIGNADO', 'TELEFONO DEL JEFE ASIGNADO'],
    ['200111222', 'ANDREA CASTRO', 3001110000, 'Operaria', 'Operario de produccion', 'DIANA LOPEZ', 3187776655],
    ['200333444', 'JORGE RAMIREZ', 3002220000, 'Líder de preparación', 'Supervisión de mezclas', 'CARLOS MENDOZA', '3145550099'],
    ['200555666', 'SOFIA BERNAL', 3003330000, 'Operaria', 'Operario productividad', 'NO TIENE JEFE', '']
  ];
  const infoCoordsRows = [
    ['COORDINADOR', 'NUMERO DE TELEFONO', 'FOTO'],
    ['DIANA LOPEZ', '3150000001', ''],
    ['CARLOS MENDOZA', '3200000002', '']
  ];
  const scheduleRows = [
    ['CEDULA', 'NOMBRE DEL COLABORADOR', 'CARGO', 'FUNCIONES', 'FECHA', 'LINEA DE PRODUCCION', 'TURNO'],
    ['200111222', 'ANDREA CASTRO', 'Operaria', 'Operario de produccion', '2026-12-17', 'Línea 1 - Envasado', 'T1'],
    ['200333444', 'JORGE RAMIREZ', 'Líder de preparación', 'Supervisión de mezclas', '2026-12-17', 'Preparación', 'T1'],
    ['200555666', 'SOFIA BERNAL', 'Operaria', 'Operario productividad', '2026-12-17', 'Línea 1 - Envasado', 'T1']
  ];
  const equivRows = [
    ['CODIGO', 'DESCRIPCION', 'HORARIO'],
    ['T1', 'Turno Mañana', '06:00 a 14:00']
  ];

  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(baseDatosRows), 'Base de datos');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(infoCoordsRows), 'informacion coordinadores');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(scheduleRows), 'Programacion');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(equivRows), 'Tabla de equivalencias');

  const rawBytes = XLSX.write(wb, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer | Uint8Array;
  const buf = await attachPngDrawingToSheet(
    rawBytes instanceof Uint8Array ? toArrayBuffer(rawBytes) : rawBytes,
    2,
    [
      { row0: 1, col0: 2, mediaName: 'diana.png', pngBytes },
      { row0: 2, col0: 2, mediaName: 'carlos.png', pngBytes }
    ]
  );

  const res = await parseUniversalExcelFile(buf);
  const andrea = res.collaborators.find((c) => c.cedula === '200111222');
  const jorge = res.collaborators.find((c) => c.cedula === '200333444');
  const sofia = res.collaborators.find((c) => c.cedula === '200555666');

  assert.equal(andrea?.jefeDefault?.nombre, 'DIANA LOPEZ');
  assert.equal(andrea?.jefeDefault?.telefono, '3187776655');
  assert.ok(andrea?.jefeDefault?.fotoUrl?.startsWith('data:image/png;base64,'));

  assert.equal(jorge?.jefeDefault?.nombre, 'CARLOS MENDOZA');
  assert.equal(jorge?.jefeDefault?.telefono, '3145550099');
  assert.ok(jorge?.jefeDefault?.fotoUrl?.startsWith('data:image/png;base64,'));

  assert.equal(sofia?.jefeDefault, undefined);

  const andreaShift = res.shifts.find((s) => s.cedula === '200111222');
  assert.equal(andreaShift?.coordinador?.nombre, 'DIANA LOPEZ');
  assert.equal(andreaShift?.coordinador?.telefono, '3187776655');
  assert.ok(andreaShift?.coordinador?.fotoUrl?.startsWith('data:image/png;base64,'));
});

test('operario de produccion (funciones) and lider de preparacion expose expected shift-scoped rosters without leaking other shifts or lines', () => {
  assert.equal(isProductionOperatorText('Operario de producción - Llenado'), true);
  assert.equal(isProductionOperatorText('Operario produccion'), true);
  assert.equal(isProductionOperatorText('Empaque secundario'), false);

  assert.equal(isPreparationLeaderText('Líder de preparación'), true);
  assert.equal(isPreparationLeaderText('LIDER PREPARACION'), true);
  assert.equal(isPreparationLeaderText('Líder de área de preparación'), true);
  assert.equal(isPreparationLeaderText('Lider turno preparacion'), true);
  assert.equal(isPreparationLeaderText('Auxiliar de líder de preparación'), false);
  assert.equal(isPreparationLeaderText('Operario de preparación'), false);
  assert.equal(isProductivityOperatorText('Operarios de área de productividad'), true);

  const equivMap = new Map<string, ShiftEquivalence>([
    ['T1', { codigo: 'T1', descripcion: 'Mañana', horario: '06:00 a 14:00', categoria: 'operativo' }],
    ['M', { codigo: 'M', descripcion: 'Turno Mañana', horario: '06:00 a 14:00', categoria: 'operativo' }],
    ['T2', { codigo: 'T2', descripcion: 'Tarde', horario: '14:00 a 22:00', categoria: 'operativo' }],
    ['D', { codigo: 'D', descripcion: 'Descanso', horario: 'Libre', categoria: 'descanso' }]
  ]);

  const cols: Collaborator[] = [
    {
      cedula: '300111',
      nombreCompleto: 'ELENA PRODUCCION',
      cargoDefault: 'Operaria de Planta',
      funcionesDefault: 'Operario de producción'
    },
    {
      cedula: '300222',
      nombreCompleto: 'MARIO EMPAQUE',
      cargoDefault: 'Operario de Producción',
      funcionesDefault: 'Sellado de cajas'
    },
    {
      cedula: '300333',
      nombreCompleto: 'CARLOS LIDER PREP',
      cargoDefault: 'Líder de preparación',
      funcionesDefault: 'Coordinación de mezclas'
    },
    {
      cedula: '300334',
      nombreCompleto: 'ANDREA LIDER T2',
      cargoDefault: 'Líder de área de preparación',
      funcionesDefault: 'Liderazgo turno preparación'
    },
    {
      cedula: '300444',
      nombreCompleto: 'LUISA PREP LIQUIDOS',
      cargoDefault: 'Operaria de Planta',
      funcionesDefault: 'Pesaje'
    },
    {
      cedula: '300445',
      nombreCompleto: 'SOFIA PREP T1',
      cargoDefault: 'Operaria de Planta',
      funcionesDefault: 'Dosificación'
    },
    {
      cedula: '300446',
      nombreCompleto: 'MATEO PREP M',
      cargoDefault: 'Operario de Planta',
      funcionesDefault: 'Alistamiento'
    },
    {
      cedula: '300555',
      nombreCompleto: 'DIEGO PREP SOLIDOS',
      cargoDefault: 'Auxiliar',
      funcionesDefault: 'Preparación de insumos'
    }
  ];

  const shifts: ShiftRecord[] = [
    {
      id: 'p1',
      cedula: '300111',
      nombreColaborador: 'ELENA PRODUCCION',
      cargo: 'Operaria de Planta',
      funciones: 'Operario de producción',
      fecha: '2026-12-18',
      linea: 'Línea 1 - Envasado',
      codigoTurno: 'T1'
    },
    {
      id: 'p2',
      cedula: '300222',
      nombreColaborador: 'MARIO EMPAQUE',
      cargo: 'Operario de Producción',
      funciones: 'Sellado de cajas',
      fecha: '2026-12-18',
      linea: 'Línea 1 - Envasado',
      codigoTurno: 'T1'
    },
    {
      id: 'pr-leader-1',
      cedula: '300333',
      nombreColaborador: 'CARLOS LIDER PREP',
      cargo: 'Operario',
      fecha: '2026-12-18',
      linea: 'Preparación',
      codigoTurno: 'T1'
    },
    {
      id: 'pr-leader-1-rest',
      cedula: '300333',
      nombreColaborador: 'CARLOS LIDER PREP',
      cargo: 'Operario',
      fecha: '2026-12-19',
      linea: 'Preparación',
      codigoTurno: 'D'
    },
    {
      id: 'pr-leader-2-d1',
      cedula: '300334',
      nombreColaborador: 'ANDREA LIDER T2',
      cargo: 'Líder de área de preparación',
      fecha: '2026-12-18',
      linea: 'Preparación Líquidos',
      codigoTurno: 'T2'
    },
    {
      id: 'pr-leader-2-d2',
      cedula: '300334',
      nombreColaborador: 'ANDREA LIDER T2',
      cargo: 'Líder de área de preparación',
      fecha: '2026-12-19',
      linea: 'Preparación',
      codigoTurno: 'T1'
    },
    {
      id: 'pr-t1',
      cedula: '300445',
      nombreColaborador: 'SOFIA PREP T1',
      cargo: 'Operaria de Planta',
      funciones: 'Dosificación',
      fecha: '2026-12-18',
      linea: 'Preparación Líquidos',
      codigoTurno: 'T1'
    },
    {
      id: 'pr-m',
      cedula: '300446',
      nombreColaborador: 'MATEO PREP M',
      cargo: 'Operario de Planta',
      funciones: 'Alistamiento',
      fecha: '2026-12-18',
      linea: 'Prep. Mezclas',
      codigoTurno: 'M'
    },
    {
      id: 'pr-liq',
      cedula: '300444',
      nombreColaborador: 'LUISA PREP LIQUIDOS',
      cargo: 'Operaria de Planta',
      funciones: 'Pesaje',
      fecha: '2026-12-18',
      linea: 'Preparación Líquidos',
      codigoTurno: 'T2'
    },
    {
      id: 'pr-sol',
      cedula: '300555',
      nombreColaborador: 'DIEGO PREP SOLIDOS',
      cargo: 'Auxiliar',
      funciones: 'Preparación de insumos',
      fecha: '2026-12-19',
      linea: 'Área de Mezclas',
      codigoTurno: 'T1'
    },
    {
      id: 'pr-rest',
      cedula: '300666',
      nombreColaborador: 'ANA DESCANSO PREP',
      cargo: 'Auxiliar',
      fecha: '2026-12-18',
      linea: 'Preparación Líquidos',
      codigoTurno: 'D'
    }
  ];

  // 1. Operario de producción (in funciones) gets button + sees Línea 1 teammate
  const qElena = queryShiftsByCedula('300111', cols, shifts, equivMap, []);
  assert.ok(qElena.result);
  assert.equal(qElena.result.esOperarioProductividad, true);
  assert.equal(getLineTeamRole(qElena.result.colaborador, qElena.result.turnos), 'operario_produccion');
  assert.equal(getLineTeamRoleLabel('operario_produccion'), 'Operario de producción');
  assert.equal(qElena.result.personalLinea?.some((r) => r.nombreColaborador === 'MARIO EMPAQUE'), true);
  assert.equal(qElena.result.personalLinea?.some((r) => r.nombreColaborador === 'LUISA PREP LIQUIDOS'), false);

  // 2. Worker with generic cargo 'Operario de Producción' but non-matching funciones does NOT get the button
  const qMario = queryShiftsByCedula('300222', cols, shifts, equivMap, []);
  assert.ok(qMario.result);
  assert.equal(qMario.result.esOperarioProductividad, false);
  assert.deepEqual(qMario.result.personalLinea, []);

  // 3. Líder de preparación (T1 el 18, D el 19) sees ONLY T1/equivalent 'M' Preparación workers on Dec 18
  const qLeader = queryShiftsByCedula('300333', cols, shifts, equivMap, []);
  assert.ok(qLeader.result);
  assert.equal(qLeader.result.esOperarioProductividad, true);
  assert.equal(getLineTeamRole(qLeader.result.colaborador, qLeader.result.turnos), 'lider_preparacion');
  assert.equal(getLineTeamRoleLabel('lider_preparacion'), 'Líder de preparación');
  // Generic 'Operario' cargo on shift should also be upgraded from collaborator cargoDefault
  assert.equal(qLeader.result.turnos[0].cargo, 'Líder de preparación');
  assert.equal(qLeader.result.personalLinea?.some((r) => r.nombreColaborador === 'SOFIA PREP T1'), true);
  assert.equal(qLeader.result.personalLinea?.some((r) => r.nombreColaborador === 'MATEO PREP M'), true);
  assert.equal(qLeader.result.personalLinea?.some((r) => r.nombreColaborador === 'LUISA PREP LIQUIDOS'), false);
  assert.equal(qLeader.result.personalLinea?.some((r) => r.nombreColaborador === 'DIEGO PREP SOLIDOS'), false);
  assert.equal(qLeader.result.personalLinea?.some((r) => r.nombreColaborador === 'ANA DESCANSO PREP'), false);
  assert.equal(qLeader.result.personalLinea?.some((r) => r.nombreColaborador === 'ELENA PRODUCCION'), false);
  for (const r of qLeader.result.personalLinea || []) {
    assert.equal('cedula' in r, false);
  }

  // 4. Second Líder (T2 on Dec 18, T1 on Dec 19) sees T2 Dec 18 + T1 Dec 19 Preparación workers, NOT T1 Dec 18
  const qLeader2 = queryShiftsByCedula('300334', cols, shifts, equivMap, []);
  assert.ok(qLeader2.result);
  assert.equal(qLeader2.result.esOperarioProductividad, true);
  assert.equal(qLeader2.result.personalLinea?.some((r) => r.nombreColaborador === 'LUISA PREP LIQUIDOS'), true);
  assert.equal(qLeader2.result.personalLinea?.some((r) => r.nombreColaborador === 'DIEGO PREP SOLIDOS'), true);
  assert.equal(qLeader2.result.personalLinea?.some((r) => r.nombreColaborador === 'SOFIA PREP T1'), false);
  assert.equal(qLeader2.result.personalLinea?.some((r) => r.nombreColaborador === 'CARLOS LIDER PREP'), false);
  assert.equal(
    qLeader2.result.personalLinea?.some((r) => r.nombreColaborador === 'ANDREA LIDER T2' && r.esColaboradorActual),
    true
  );
});

test('parseUniversalExcelFile parses Lideres de Preparacion sheet, stacked 2-row Preparacion sub-table, and enriches generic cargos', async () => {
  const wb = XLSX.utils.book_new();

  // Base de datos defines Líder de preparación and Operario de productividad
  const bdRows = [
    ['CEDULA', 'NOMBRE COMPLETO', 'CARGO', 'FUNCIONES'],
    ['500111', 'CARLOS LIDER UNO', 'Líder de preparación', 'Liderazgo turno preparación'],
    ['500222', 'LAURA LIDER DOS', 'Líder de preparación', 'Liderazgo turno preparación'],
    ['500333', 'SOFIA PESAJES', 'Operario', 'Pesaje en preparación'],
    ['500444', 'PEDRO MEZCLAS', 'Operario', 'Alistamiento de mezclas'],
    ['500555', 'VALERIA PRODUCTIVIDAD', 'Operario', 'Operario de productividad']
  ];
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(bdRows), 'Base de datos');

  // Hoja dedicada "Lideres de Preparacion" usando encabezado "LIDER" y hora/turno
  const liderSheetRows = [
    ['LIDER', 'AREA', 'FECHA', 'TURNO'],
    ['CARLOS LIDER UNO', 'Preparación', '18/12/2026', 'T1'],
    ['LAURA LIDER DOS', 'Preparación', '18/12/2026', 'T2']
  ];
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(liderSheetRows), 'Lideres de Preparacion');

  // Hoja Programacion con tabla principal Envasado y sub-tabla apilada 2-filas para Preparación (sin columna CEDULA)
  const progRows = [
    ['NOMBRE', 'CARGO', 'LINEA', '18/12/2026', '19/12/2026'],
    ['VALERIA PRODUCTIVIDAD', 'Operario', 'Línea 1 Envasado', 'T1', 'T1'],
    [],
    ['NOMBRE', 'CARGO', 'AREA', 'SEMANA', ''],
    ['', '', '', '18/12/2026', '19/12/2026'],
    ['', '', 'PREPARACION', '', ''],
    ['SOFIA PESAJES', 'Operario', '', 'T1', 'D'],
    ['PEDRO MEZCLAS', 'Operario', 'Preparación Líquidos', 'T2', 'T1']
  ];
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(progRows), 'Programacion');

  const equivRows = [
    ['CODIGO', 'DESCRIPCION', 'HORARIO', 'CATEGORIA'],
    ['T1', 'Mañana', '06:00 a 14:00', 'operativo'],
    ['T2', 'Tarde', '14:00 a 22:00', 'operativo'],
    ['D', 'Descanso', 'Libre', 'descanso']
  ];
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(equivRows), 'Equivalencias');

  const buf = XLSX.write(wb, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer;
  const parsed = await parseUniversalExcelFile(buf);

  const carlosShift = parsed.shifts.find((s) => s.cedula === '500111' && s.fecha === '2026-12-18');
  assert.ok(carlosShift, 'Should parse leader shift from Lideres de Preparacion sheet');
  assert.equal(carlosShift?.codigoTurno, 'T1');
  assert.equal(carlosShift?.cargo, 'Líder de preparación');

  const sofiaShift = parsed.shifts.find((s) => s.cedula === '500333' && s.fecha === '2026-12-18');
  assert.ok(sofiaShift, 'Should parse stacked 2-row Preparacion sub-table without CEDULA column');
  assert.equal(sofiaShift?.linea, 'PREPARACION');
  assert.equal(sofiaShift?.codigoTurno, 'T1');

  const equivMap = new Map<string, ShiftEquivalence>(
    parsed.equivalences.map((e) => [e.codigo.toUpperCase(), e])
  );
  const qCarlos = queryShiftsByCedula('500111', parsed.collaborators, parsed.shifts, equivMap, []);
  assert.ok(qCarlos.result);
  assert.equal(qCarlos.result.esOperarioProductividad, true);
  assert.equal(qCarlos.result.personalLinea?.some((r) => r.nombreColaborador === 'SOFIA PESAJES'), true);
  assert.equal(qCarlos.result.personalLinea?.some((r) => r.nombreColaborador === 'PEDRO MEZCLAS'), false);

  const qLaura = queryShiftsByCedula('500222', parsed.collaborators, parsed.shifts, equivMap, []);
  assert.ok(qLaura.result);
  assert.equal(qLaura.result.esOperarioProductividad, true);
  assert.equal(qLaura.result.personalLinea?.some((r) => r.nombreColaborador === 'PEDRO MEZCLAS'), true);
  assert.equal(qLaura.result.personalLinea?.some((r) => r.nombreColaborador === 'SOFIA PESAJES'), false);

  const qValeria = queryShiftsByCedula('500555', parsed.collaborators, parsed.shifts, equivMap, []);
  assert.ok(qValeria.result);
  assert.equal(qValeria.result.esOperarioProductividad, true);
  assert.equal(qValeria.result.turnos[0].linea, 'Línea 1 Envasado');
});

test('operario de productividad in cargo/standalone funciones and lider de preparacion variants with annotated shift codes resolve teammates', () => {
  assert.equal(isPreparationLeaderText('Líder de sala de preparación'), true);
  assert.equal(isPreparationLeaderText('Líder Prep.'), true);

  const equivMap = new Map<string, ShiftEquivalence>([
    ['T1', { codigo: 'T1', descripcion: 'Mañana', horario: '06:00 a 14:00', categoria: 'operativo' }],
    ['T2', { codigo: 'T2', descripcion: 'Tarde', horario: '14:00 a 22:00', categoria: 'operativo' }]
  ]);

  const cols: Collaborator[] = [
    {
      cedula: '700111',
      nombreCompleto: 'MARTA PRODUCTIVIDAD CARGO',
      cargoDefault: 'Operario de productividad',
      funcionesDefault: 'Control de rendimiento en máquina'
    },
    {
      cedula: '700222',
      nombreCompleto: 'JULIAN PRODUCTIVIDAD FUNC',
      cargoDefault: 'Operario',
      funcionesDefault: 'Productividad'
    },
    {
      cedula: '700333',
      nombreCompleto: 'ROSA SALA PREP LIDER',
      cargoDefault: 'Líder de sala de preparación',
      funcionesDefault: 'Supervisión de mezclas'
    },
    {
      cedula: '700444',
      nombreCompleto: 'ANDRES COMPANERO L1',
      cargoDefault: 'Operario',
      funcionesDefault: 'Empaque'
    },
    {
      cedula: '700555',
      nombreCompleto: 'PAULA PREP ANOTADA',
      cargoDefault: 'Operaria',
      funcionesDefault: 'Dosificación'
    },
    {
      cedula: '700666',
      nombreCompleto: 'KEVIN PREP OTRO TURNO',
      cargoDefault: 'Operario',
      funcionesDefault: 'Dosificación'
    }
  ];

  const shifts: ShiftRecord[] = [
    {
      id: 'c-1',
      cedula: '700111',
      nombreColaborador: 'MARTA PRODUCTIVIDAD CARGO',
      cargo: 'Operario de productividad',
      funciones: 'Control de rendimiento en máquina',
      fecha: '2026-12-21',
      linea: 'Línea 3 - Sachet',
      codigoTurno: 'T1'
    },
    {
      id: 'c-2',
      cedula: '700222',
      nombreColaborador: 'JULIAN PRODUCTIVIDAD FUNC',
      cargo: 'Operario',
      funciones: 'Productividad',
      fecha: '2026-12-21',
      linea: 'Línea 3 - Sachet',
      codigoTurno: 'T2'
    },
    {
      id: 'c-3',
      cedula: '700444',
      nombreColaborador: 'ANDRES COMPANERO L1',
      cargo: 'Operario',
      funciones: 'Empaque',
      fecha: '2026-12-21',
      linea: 'Línea 3 - Sachet',
      codigoTurno: 'T1'
    },
    {
      id: 'c-4',
      cedula: '700333',
      nombreColaborador: 'ROSA SALA PREP LIDER',
      cargo: 'Líder de sala de preparación',
      fecha: '2026-12-21',
      linea: 'Sala de Preparación',
      codigoTurno: 'T1 (PREP)'
    },
    {
      id: 'c-5',
      cedula: '700555',
      nombreColaborador: 'PAULA PREP ANOTADA',
      cargo: 'Operaria',
      fecha: '2026-12-21',
      linea: 'Preparación Salsas',
      codigoTurno: 'T1 (PREPARACION)'
    },
    {
      id: 'c-6',
      cedula: '700666',
      nombreColaborador: 'KEVIN PREP OTRO TURNO',
      cargo: 'Operario',
      fecha: '2026-12-21',
      linea: 'Preparación Salsas',
      codigoTurno: 'T2'
    }
  ];

  const qMarta = queryShiftsByCedula('700111', cols, shifts, equivMap, []);
  assert.ok(qMarta.result);
  assert.equal(qMarta.result.esOperarioProductividad, true);
  assert.equal(qMarta.result.personalLinea?.some((r) => r.nombreColaborador === 'ANDRES COMPANERO L1'), true);
  assert.equal(qMarta.result.personalLinea?.some((r) => r.nombreColaborador === 'JULIAN PRODUCTIVIDAD FUNC'), false);
  assert.equal(qMarta.result.personalLinea?.every((r) => r.esMismoTurno), true);

  const qJulian = queryShiftsByCedula('700222', cols, shifts, equivMap, []);
  assert.ok(qJulian.result);
  assert.equal(qJulian.result.esOperarioProductividad, true);
  assert.equal(qJulian.result.personalLinea?.some((r) => r.nombreColaborador === 'ANDRES COMPANERO L1'), false);
  assert.equal(qJulian.result.personalLinea?.some((r) => r.nombreColaborador === 'MARTA PRODUCTIVIDAD CARGO'), false);
  assert.equal(qJulian.result.personalLinea?.every((r) => r.esMismoTurno), true);

  const qRosa = queryShiftsByCedula('700333', cols, shifts, equivMap, []);
  assert.ok(qRosa.result);
  assert.equal(qRosa.result.esOperarioProductividad, true);
  assert.equal(qRosa.result.personalLinea?.some((r) => r.nombreColaborador === 'PAULA PREP ANOTADA'), true);
  assert.equal(qRosa.result.personalLinea?.some((r) => r.nombreColaborador === 'KEVIN PREP OTRO TURNO'), false);
  assert.equal(qRosa.result.personalLinea?.every((r) => r.esMismoTurno), true);
});

test('buildLineRosterForCollaborator preserves upcoming dates when total roster exceeds 250 items', () => {
  const equivMap = new Map<string, ShiftEquivalence>([
    ['T1', { codigo: 'T1', descripcion: 'Mañana', horario: '06:00 a 14:00', categoria: 'operativo' }]
  ]);

  const prodColab: Collaborator = {
    cedula: '800111',
    nombreCompleto: 'OPERARIO FUTURO',
    cargoDefault: 'Operario',
    funcionesDefault: 'Operario de productividad'
  };

  const colabShifts: ShiftRecord[] = [];
  const allShifts: ShiftRecord[] = [];

  // 26 días pasados * 10 compañeros = 260 registros pasados (excede 250) + 1 día futuro con compañero clave
  for (let day = 1; day <= 26; day++) {
    const fecha = `2026-11-${String(day).padStart(2, '0')}`;
    const myShift: ShiftRecord = {
      id: `past-me-${day}`,
      cedula: '800111',
      nombreColaborador: 'OPERARIO FUTURO',
      cargo: 'Operario',
      funciones: 'Operario de productividad',
      fecha,
      linea: 'Línea 1',
      codigoTurno: 'T1'
    };
    colabShifts.push(myShift);
    allShifts.push(myShift);

    for (let w = 1; w <= 9; w++) {
      allShifts.push({
        id: `past-mate-${day}-${w}`,
        cedula: `810${day}${w}`,
        nombreColaborador: `COMPANERO PASADO ${day}-${w}`,
        cargo: 'Operario',
        fecha,
        linea: 'Línea 1',
        codigoTurno: 'T1'
      });
    }
  }

  const futureShiftMe: ShiftRecord = {
    id: 'future-me',
    cedula: '800111',
    nombreColaborador: 'OPERARIO FUTURO',
    cargo: 'Operario',
    funciones: 'Operario de productividad',
    fecha: '2026-12-22',
    linea: 'Línea 1',
    codigoTurno: 'T1'
  };
  colabShifts.push(futureShiftMe);
  allShifts.push(futureShiftMe);
  allShifts.push({
    id: 'future-mate',
    cedula: '899999',
    nombreColaborador: 'COMPANERO ACTUAL HOY',
    cargo: 'Operario',
    fecha: '2026-12-22',
    linea: 'Línea 1',
    codigoTurno: 'T1'
  });

  const roster = buildLineRosterForCollaborator(
    prodColab,
    colabShifts,
    allShifts,
    equivMap,
    '2026-12-21'
  );
  assert.equal(roster.length, 250);
  assert.equal(
    roster.some((r) => r.fecha === '2026-12-22' && r.nombreColaborador === 'COMPANERO ACTUAL HOY'),
    true
  );
});

