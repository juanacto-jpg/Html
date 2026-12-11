import test from 'node:test';
import assert from 'node:assert/strict';
import {
  exportWorkbookToBuffer,
  parseExcelBuffer,
} from './excelEngine';
import {
  colIndexToLetter,
  colLetterToIndex,
  evaluateSheetFormulas,
  normalizeSheetRowIndices,
} from './formulaEngine';
import { generateSampleTemplateBuffer } from './sampleWorkbooks';

test('column letter and index conversions are symmetric', () => {
  assert.equal(colIndexToLetter(1), 'A');
  assert.equal(colIndexToLetter(27), 'AA');
  assert.equal(colLetterToIndex('A'), 1);
  assert.equal(colLetterToIndex('AA'), 27);
});

test('parses inspection Excel workbook with metadata, sections, formulas, and Data Validation dropdowns', async () => {
  const buf = await generateSampleTemplateBuffer('inspeccion');
  const app = await parseExcelBuffer(buf, 'planilla-inspeccion-mantenimiento.xlsx', 'template');

  assert.equal(app.sheets.length, 2);
  const main = app.sheets[0];
  assert.equal(main.name, 'Inspección Equipos');
  assert.equal(main.titleBanner, 'INFORME DE INSPECCIÓN TÉCNICA DE PLANTA');

  // Metadata header fields + Turno select options
  assert.equal(main.headerFields.length, 4);
  const turnoField = main.headerFields.find((f) => f.label === 'Turno');
  assert.ok(turnoField);
  assert.equal(turnoField.type, 'select');
  assert.deepEqual(turnoField.options, ['Mañana', 'Tarde', 'Noche']);

  // Columns and Data Validation options
  const estadoCol = main.columns.find((c) => c.label === 'Estado');
  assert.ok(estadoCol);
  assert.equal(estadoCol.type, 'select');
  assert.equal(estadoCol.optionSource, 'excel-dv');
  assert.deepEqual(estadoCol.options, ['Cumple', 'Observación', 'No Cumple', 'N/A']);

  const critCol = main.columns.find((c) => c.label === 'Criticidad');
  assert.ok(critCol);
  assert.deepEqual(critCol.options, ['Alta', 'Media', 'Baja']);

  // Ensure metadata validation in E3 (Turno) did NOT leak into table column E (Puntaje)
  const puntajeCol = main.columns.find((c) => c.label === 'Puntaje (0-100)');
  assert.ok(puntajeCol);
  assert.equal(puntajeCol.type, 'number');
  assert.deepEqual(puntajeCol.options, []);

  // Sections and Total row preserved
  const sectionRows = main.rows.filter((r) => r.kind === 'section');
  assert.equal(sectionRows.length, 3);
  const totalRows = main.rows.filter((r) => r.kind === 'total');
  assert.equal(totalRows.length, 1);
});

test('parses cross-sheet Data Validation catalog references', async () => {
  const buf = await generateSampleTemplateBuffer('calidad');
  const app = await parseExcelBuffer(buf, 'auditoria-calidad.xlsx', 'template');

  const mainSheet = app.sheets.find((s) => s.name === 'Auditoría Calidad');
  const catalogSheet = app.sheets.find((s) => s.name === 'Listas');
  assert.ok(mainSheet);
  assert.ok(catalogSheet);
  assert.equal(catalogSheet.isCatalogSheet, true);
  assert.equal(mainSheet.isCatalogSheet, false);

  const dictamenCol = mainSheet.columns.find((c) => c.label === 'Dictamen');
  assert.ok(dictamenCol);
  assert.equal(dictamenCol.type, 'select');
  assert.deepEqual(dictamenCol.options, [
    'Aprobado',
    'Con Observaciones',
    'Rechazado',
    'No Aplica',
  ]);
});

test('evaluates formulas live and updates totals when values change', async () => {
  const buf = await generateSampleTemplateBuffer('cotizacion');
  const app = await parseExcelBuffer(buf, 'cotizacion-materiales.xlsx', 'template');
  const sheet = app.sheets[0];

  const firstDataRow = sheet.rows.find((r) => r.kind === 'data');
  assert.ok(firstDataRow);
  // Modify quantity from 4 to 10 (price 145 => subtotal 1450)
  firstDataRow.cells.cantidad = 10;

  const recalculated = evaluateSheetFormulas(sheet);
  const updatedFirst = recalculated.rows.find((r) => r.id === firstDataRow.id);
  assert.equal(updatedFirst?.cells.subtotal, 1450);

  const totalRow = recalculated.rows.find((r) => r.kind === 'total');
  assert.ok(totalRow);
  // Original sum was 1681; adding 6 * 145 = 870 => 2551
  assert.equal(totalRow.cells.subtotal, 2551);
});

test('round-trips exported Excel (.xlsx) preserving sections, updated values, and dropdown options', async () => {
  const buf = await generateSampleTemplateBuffer('inspeccion');
  const app = await parseExcelBuffer(buf, 'planilla-inspeccion-mantenimiento.xlsx', 'template');

  // Modify a dropdown option value and add a new option to Criticidad
  const sheet0 = app.sheets[0];
  const critCol = sheet0.columns.find((c) => c.label === 'Criticidad');
  assert.ok(critCol);
  critCol.options = [...critCol.options, 'Crítica'];

  const firstData = sheet0.rows.find((r) => r.kind === 'data');
  assert.ok(firstData);
  firstData.cells[critCol.key] = 'Crítica';

  const normalized = normalizeSheetRowIndices(sheet0);
  const exportedBuf = await exportWorkbookToBuffer({
    ...app,
    sheets: [normalized, app.sheets[1]],
  });

  const reimported = await parseExcelBuffer(exportedBuf, 'roundtrip.xlsx', 'xlsx');
  const reSheet0 = reimported.sheets[0];

  const reCritCol = reSheet0.columns.find((c) => c.label === 'Criticidad');
  assert.ok(reCritCol);
  assert.equal(reCritCol.type, 'select');
  assert.deepEqual(reCritCol.options, ['Alta', 'Media', 'Baja', 'Crítica']);

  const reFirstData = reSheet0.rows.find((r) => r.kind === 'data');
  assert.equal(reFirstData?.cells[reCritCol.key], 'Crítica');
  assert.equal(reSheet0.rows.filter((r) => r.kind === 'section').length, 3);
});
