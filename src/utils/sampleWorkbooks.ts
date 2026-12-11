import ExcelJS from 'exceljs';
import type { WorkbookApp } from '../types/workbook';
import {
  addWorksheetDataValidation,
  parseExcelBuffer,
  toStrictArrayBuffer,
  triggerDownload,
} from './excelEngine';

const ExcelWorkbookCtor: typeof ExcelJS.Workbook =
  (ExcelJS as unknown as { Workbook?: typeof ExcelJS.Workbook; default?: { Workbook?: typeof ExcelJS.Workbook } })
    .Workbook ??
  (ExcelJS as unknown as { default?: { Workbook?: typeof ExcelJS.Workbook } }).default?.Workbook ??
  ExcelJS.Workbook;

export interface SampleTemplateInfo {
  id: 'inspeccion' | 'cotizacion' | 'calidad';
  title: string;
  subtitle: string;
  fileName: string;
  highlights: string[];
}

export const SAMPLE_TEMPLATES: SampleTemplateInfo[] = [
  {
    id: 'inspeccion',
    title: 'Inspección Técnica y Mantenimiento',
    subtitle: '2 hojas · Datos generales · 3 secciones · Listas Cumple/No Cumple',
    fileName: 'planilla-inspeccion-mantenimiento.xlsx',
    highlights: ['Listas desplegables', 'Secciones agrupadas', 'Conteo automático'],
  },
  {
    id: 'cotizacion',
    title: 'Cotización y Órdenes de Compra',
    subtitle: '2 hojas · Subtotales por ítem · IVA y Total con fórmulas',
    fileName: 'cotizacion-materiales.xlsx',
    highlights: ['Fórmulas =C*D y SUM', 'Formato moneda', 'Unidades y stock'],
  },
  {
    id: 'calidad',
    title: 'Control de Calidad y Auditoría',
    subtitle: '1 hoja · Catálogo cruzado de opciones · Prioridad y estado',
    fileName: 'auditoria-calidad.xlsx',
    highlights: ['Catálogo de opciones', 'Severidad y estado', 'Fechas y notas'],
  },
];

async function buildInspectionTemplateBuffer(): Promise<ArrayBuffer> {
  const wb = new ExcelWorkbookCtor();
  const ws = wb.addWorksheet('Inspección Equipos');

  ws.getCell('A1').value = 'INFORME DE INSPECCIÓN TÉCNICA DE PLANTA';
  ws.mergeCells('A1:F1');

  ws.getCell('A2').value = 'Proyecto:';
  ws.getCell('B2').value = 'Planta Procesadora Norte';
  ws.getCell('D2').value = 'Fecha:';
  ws.getCell('E2').value = '2026-12-09';

  ws.getCell('A3').value = 'Responsable:';
  ws.getCell('B3').value = 'Carlos Mendoza';
  ws.getCell('D3').value = 'Turno:';
  ws.getCell('E3').value = 'Mañana';
  addWorksheetDataValidation(ws, 'E3', {
    type: 'list',
    allowBlank: false,
    formulae: ['"Mañana,Tarde,Noche"'],
  });

  const headers = ['Ítem', 'Punto de control', 'Estado', 'Criticidad', 'Puntaje (0-100)', 'Observaciones'];
  headers.forEach((h, i) => {
    ws.getRow(5).getCell(i + 1).value = h;
  });

  // Section 1
  ws.getCell('A6').value = '1. Sistema Eléctrico y Tableros';
  ws.mergeCells('A6:F6');

  const rows: (string | number)[][] = [
    ['EL-01', 'Tensión nominal en tablero principal', 'Cumple', 'Alta', 98, 'Lectura estable en 380V'],
    ['EL-02', 'Puesta a tierra y protecciones diferenciales', 'Cumple', 'Alta', 100, 'Continuidad verificada'],
    ['EL-03', 'Rotulado de circuitos y diagramas unifilares', 'No Cumple', 'Media', 60, 'Falta etiqueta en alimentador #4'],
  ];
  rows.forEach((r, idx) => {
    const rowNum = 7 + idx;
    r.forEach((val, cIdx) => {
      ws.getRow(rowNum).getCell(cIdx + 1).value = val;
    });
  });

  // Section 2
  ws.getCell('A10').value = '2. Sistema Mecánico y Transmisión';
  ws.mergeCells('A10:F10');

  const rows2: (string | number)[][] = [
    ['MC-01', 'Alineación de acoples y vibración en bomba P-2', 'Cumple', 'Alta', 94, 'Dentro de tolerancia ISO'],
    ['MC-02', 'Nivel y estado de lubricante en reductor', 'Observación', 'Media', 78, 'Programar cambio en próximo paro'],
    ['MC-03', 'Tensión de correas transportadoras', 'Cumple', 'Baja', 92, 'Sin desgaste prematuro'],
  ];
  rows2.forEach((r, idx) => {
    const rowNum = 11 + idx;
    r.forEach((val, cIdx) => {
      ws.getRow(rowNum).getCell(cIdx + 1).value = val;
    });
  });

  // Section 3
  ws.getCell('A14').value = '3. Seguridad Operacional';
  ws.mergeCells('A14:F14');

  const rows3: (string | number)[][] = [
    ['SG-01', 'Paradas de emergencia accesibles y operativas', 'Cumple', 'Alta', 100, 'Probadas en sitio'],
    ['SG-02', 'Guardas de protección en partes móviles', 'N/A', 'Media', 100, 'Equipo encapsulado'],
  ];
  rows3.forEach((r, idx) => {
    const rowNum = 15 + idx;
    r.forEach((val, cIdx) => {
      ws.getRow(rowNum).getCell(cIdx + 1).value = val;
    });
  });

  // Total / Average row
  ws.getRow(17).getCell(1).value = 'PROMEDIO GENERAL';
  ws.getRow(17).getCell(3).value = { formula: 'COUNTIF(C7:C16,"Cumple")', result: 5 };
  ws.getRow(17).getCell(5).value = { formula: 'AVERAGE(E7:E16)', result: 90.25 };

  // Data Validations on table columns
  addWorksheetDataValidation(ws, 'C7:C16', {
    type: 'list',
    allowBlank: true,
    formulae: ['"Cumple,Observación,No Cumple,N/A"'],
  });
  addWorksheetDataValidation(ws, 'D7:D16', {
    type: 'list',
    allowBlank: true,
    formulae: ['"Alta,Media,Baja"'],
  });

  // Sheet 2: Plan de Acción
  const ws2 = wb.addWorksheet('Plan de Acción');
  ws2.getCell('A1').value = 'SEGUIMIENTO DE HALLAZGOS Y ACCIONES';
  ws2.mergeCells('A1:E1');
  ['Código', 'Acción Correctiva', 'Prioridad', 'Estado', 'Fecha Límite'].forEach((h, idx) => {
    ws2.getRow(3).getCell(idx + 1).value = h;
  });
  ws2.getRow(4).values = [
    'EL-03',
    'Instalar rotulado térmico en alimentador #4',
    'Media',
    'Pendiente',
    '2026-12-18',
  ];
  ws2.getRow(5).values = [
    'MC-02',
    'Reemplazar aceite sintético ISO VG 220 en reductor',
    'Media',
    'En Proceso',
    '2026-12-22',
  ];
  addWorksheetDataValidation(ws2, 'C4:C20', {
    type: 'list',
    allowBlank: true,
    formulae: ['"Alta,Media,Baja"'],
  });
  addWorksheetDataValidation(ws2, 'D4:D20', {
    type: 'list',
    allowBlank: true,
    formulae: ['"Pendiente,En Proceso,Resuelto"'],
  });

  const out = await wb.xlsx.writeBuffer();
  return toStrictArrayBuffer(out);
}

async function buildQuoteTemplateBuffer(): Promise<ArrayBuffer> {
  const wb = new ExcelWorkbookCtor();
  const ws = wb.addWorksheet('Detalle Cotización');

  ws.getCell('A1').value = 'COTIZACIÓN Y PEDIDO DE MATERIALES';
  ws.mergeCells('A1:F1');

  ws.getCell('A2').value = 'Cliente:';
  ws.getCell('B2').value = 'Constructora Pacífico S.A.';
  ws.getCell('D2').value = 'Moneda:';
  ws.getCell('E2').value = 'USD';
  addWorksheetDataValidation(ws, 'E2', {
    type: 'list',
    allowBlank: false,
    formulae: ['"USD,EUR,CLP,MXN"'],
  });

  ws.getCell('A3').value = 'Fecha Emisión:';
  ws.getCell('B3').value = '2026-12-09';
  ws.getCell('D3').value = 'Estado Oferta:';
  ws.getCell('E3').value = 'Enviada';
  addWorksheetDataValidation(ws, 'E3', {
    type: 'list',
    allowBlank: false,
    formulae: ['"Borrador,Enviada,Aprobada,Rechazada"'],
  });

  ['Descripción del Ítem', 'Unidad', 'Cantidad', 'Precio Unitario', 'Subtotal', 'Disponibilidad'].forEach(
    (h, i) => {
      ws.getRow(5).getCell(i + 1).value = h;
    },
  );

  ws.getCell('A6').value = 'Materiales Eléctricos';
  ws.mergeCells('A6:F6');

  const items1: [string, string, number, number, string, string][] = [
    ['Cable libre de halógeno 3x2.5mm (Rollo 100m)', 'Rollo', 4, 145, '=C7*D7', 'En Stock'],
    ['Interruptor termomagnético 3x32A', 'Unidad', 6, 38.5, '=C8*D8', 'En Stock'],
    ['Tablero metálico IP65 600x400x250mm', 'Unidad', 2, 210, '=C9*D9', 'Bajo Pedido'],
  ];

  items1.forEach(([desc, unit, qty, price, formula, stock], idx) => {
    const rNum = 7 + idx;
    const row = ws.getRow(rNum);
    row.getCell(1).value = desc;
    row.getCell(2).value = unit;
    row.getCell(3).value = qty;
    row.getCell(4).value = price;
    row.getCell(4).numFmt = '$#,##0.00';
    row.getCell(5).value = { formula: formula.slice(1), result: qty * price };
    row.getCell(5).numFmt = '$#,##0.00';
    row.getCell(6).value = stock;
  });

  ws.getCell('A10').value = 'Ferretería y Soportación';
  ws.mergeCells('A10:F10');

  const items2: [string, string, number, number, string, string][] = [
    ['Bandeja portacables galvanizada 200x50mm (3m)', 'Tramo', 15, 24, '=C11*D11', 'En Stock'],
    ['Kit pernos de anclaje expansivos M10', 'Caja', 5, 18, '=C12*D12', 'En Stock'],
  ];

  items2.forEach(([desc, unit, qty, price, formula, stock], idx) => {
    const rNum = 11 + idx;
    const row = ws.getRow(rNum);
    row.getCell(1).value = desc;
    row.getCell(2).value = unit;
    row.getCell(3).value = qty;
    row.getCell(4).value = price;
    row.getCell(4).numFmt = '$#,##0.00';
    row.getCell(5).value = { formula: formula.slice(1), result: qty * price };
    row.getCell(5).numFmt = '$#,##0.00';
    row.getCell(6).value = stock;
  });

  ws.getRow(13).getCell(1).value = 'TOTAL NETO';
  ws.getRow(13).getCell(3).value = { formula: 'SUM(C7:C12)', result: 32 };
  ws.getRow(13).getCell(5).value = { formula: 'SUM(E7:E12)', result: 1681 };
  ws.getRow(13).getCell(5).numFmt = '$#,##0.00';

  addWorksheetDataValidation(ws, 'B7:B12', {
    type: 'list',
    allowBlank: true,
    formulae: ['"Unidad,Rollo,Tramo,Caja,Metro,Servicio"'],
  });
  addWorksheetDataValidation(ws, 'F7:F12', {
    type: 'list',
    allowBlank: true,
    formulae: ['"En Stock,Bajo Pedido,Agotado"'],
  });

  const out = await wb.xlsx.writeBuffer();
  return toStrictArrayBuffer(out);
}

async function buildQualityTemplateBuffer(): Promise<ArrayBuffer> {
  const wb = new ExcelWorkbookCtor();
  const ws = wb.addWorksheet('Auditoría Calidad');
  const catalog = wb.addWorksheet('Listas');

  catalog.getCell('A1').value = 'Dictamen';
  ['Aprobado', 'Con Observaciones', 'Rechazado', 'No Aplica'].forEach((v, idx) => {
    catalog.getCell(idx + 2, 1).value = v;
  });
  catalog.getCell('B1').value = 'Severidad';
  ['Crítico', 'Mayor', 'Menor'].forEach((v, idx) => {
    catalog.getCell(idx + 2, 2).value = v;
  });

  ws.getCell('A1').value = 'LISTA DE VERIFICACIÓN — CONTROL DE CALIDAD';
  ws.mergeCells('A1:E1');

  ws.getCell('A2').value = 'Lote / Orden:';
  ws.getCell('B2').value = 'OT-2026-418';
  ws.getCell('D2').value = 'Auditor:';
  ws.getCell('E2').value = 'Elena Rojas';

  ['Requisito Verificado', 'Dictamen', 'Severidad', 'Fecha Revisión', 'Notas de Auditoría'].forEach(
    (h, idx) => {
      ws.getRow(4).getCell(idx + 1).value = h;
    },
  );

  const items = [
    ['Certificados de calibración vigentes en instrumentos', 'Aprobado', 'Crítico', '2026-12-09', 'Certificados al día hasta 2027'],
    ['Trazabilidad de lote de materia prima en recepción', 'Aprobado', 'Mayor', '2026-12-09', 'Guía de despacho adjunta'],
    ['Control dimensional en primera pieza de serie', 'Con Observaciones', 'Mayor', '2026-12-09', 'Desviación +0.05mm dentro de margen'],
    ['Embalaje y etiquetado final para despacho', 'Aprobado', 'Menor', '2026-12-09', 'Etiqueta código de barras legible'],
  ];

  items.forEach((rowVals, idx) => {
    rowVals.forEach((v, cIdx) => {
      ws.getRow(5 + idx).getCell(cIdx + 1).value = v;
    });
  });

  addWorksheetDataValidation(ws, 'B5:B15', {
    type: 'list',
    allowBlank: true,
    formulae: ['=Listas!$A$2:$A$5'],
  });
  addWorksheetDataValidation(ws, 'C5:C15', {
    type: 'list',
    allowBlank: true,
    formulae: ['=Listas!$B$2:$B$4'],
  });

  const out = await wb.xlsx.writeBuffer();
  return toStrictArrayBuffer(out);
}

export async function generateSampleTemplateBuffer(
  templateId: SampleTemplateInfo['id'],
): Promise<ArrayBuffer> {
  switch (templateId) {
    case 'inspeccion':
      return buildInspectionTemplateBuffer();
    case 'cotizacion':
      return buildQuoteTemplateBuffer();
    case 'calidad':
      return buildQualityTemplateBuffer();
  }
}

export async function loadSampleWorkbook(
  templateId: SampleTemplateInfo['id'],
): Promise<WorkbookApp> {
  const info = SAMPLE_TEMPLATES.find((t) => t.id === templateId) ?? SAMPLE_TEMPLATES[0];
  const buffer = await generateSampleTemplateBuffer(info.id);
  return parseExcelBuffer(buffer, info.fileName, 'template');
}

export async function downloadSampleExcelTemplate(
  templateId: SampleTemplateInfo['id'],
): Promise<void> {
  const info = SAMPLE_TEMPLATES.find((t) => t.id === templateId) ?? SAMPLE_TEMPLATES[0];
  const buffer = await generateSampleTemplateBuffer(info.id);
  const blob = new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  triggerDownload(blob, info.fileName);
}
