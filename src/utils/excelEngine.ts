import ExcelJS from 'exceljs';
import * as XLSX from 'xlsx';
import type {
  CellValue,
  ColumnSchema,
  FieldType,
  HeaderField,
  OptionSource,
  SheetRow,
  SheetSchema,
  SourceFormat,
  WorkbookApp,
} from '../types/workbook';
import {
  colIndexToLetter,
  colLetterToIndex,
  evaluateWorkbookFormulas,
  parseCellAddress,
} from './formulaEngine';

// Handle ESM/CJS interop safely across Vite browser bundle and Node tsx runner
const ExcelWorkbookCtor: typeof ExcelJS.Workbook =
  (ExcelJS as unknown as { Workbook?: typeof ExcelJS.Workbook; default?: { Workbook?: typeof ExcelJS.Workbook } })
    .Workbook ??
  (ExcelJS as unknown as { default?: { Workbook?: typeof ExcelJS.Workbook } }).default?.Workbook ??
  ExcelJS.Workbook;

export interface ExcelDataValidationRule {
  type?: string;
  allowBlank?: boolean;
  formulae?: unknown[];
}

export interface WorksheetWithDV extends ExcelJS.Worksheet {
  dataValidations?: {
    model?: Record<string, ExcelDataValidationRule>;
    add: (address: string, rule: ExcelDataValidationRule) => void;
  };
}

export function addWorksheetDataValidation(
  ws: ExcelJS.Worksheet,
  address: string,
  rule: ExcelDataValidationRule,
): void {
  const withDv = ws as WorksheetWithDV;
  withDv.dataValidations?.add(address, rule);
}

export function toStrictArrayBuffer(raw: unknown): ArrayBuffer {
  if (raw instanceof ArrayBuffer) return raw;
  const view = raw as Uint8Array;
  const copy = new Uint8Array(view.byteLength);
  copy.set(view);
  return copy.buffer;
}

function makeId(prefix: string, idx: number): string {
  return `${prefix}-${idx}-${Math.random().toString(36).slice(2, 7)}`;
}

function sanitizeKey(label: string, fallbackIndex: number): string {
  const base = label
    .trim()
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[^a-z0-9]+/g, '_')
    .replace(/^_+|_+$/g, '');
  return base || `col_${fallbackIndex}`;
}

function normalizeCellValue(raw: unknown): { value: CellValue; formula?: string } {
  if (raw === null || raw === undefined) return { value: null };

  if (raw instanceof Date) {
    if (Number.isNaN(raw.getTime())) return { value: null };
    return { value: raw.toISOString().slice(0, 10) };
  }

  if (typeof raw === 'object') {
    const obj = raw as Record<string, unknown>;
    if ('formula' in obj && typeof obj.formula === 'string') {
      const formula = obj.formula.startsWith('=') ? obj.formula : `=${obj.formula}`;
      const res = 'result' in obj ? normalizeCellValue(obj.result).value : null;
      return { value: res, formula };
    }
    if ('sharedFormula' in obj && typeof obj.sharedFormula === 'string') {
      const res = 'result' in obj ? normalizeCellValue(obj.result).value : null;
      return { value: res };
    }
    if ('richText' in obj && Array.isArray(obj.richText)) {
      const text = obj.richText
        .map((part) => (part && typeof part === 'object' && 'text' in part ? String((part as { text: unknown }).text) : ''))
        .join('');
      return { value: text };
    }
    if ('text' in obj && typeof obj.text === 'string') {
      return { value: obj.text };
    }
    if ('result' in obj) {
      return normalizeCellValue(obj.result);
    }
    return { value: String(raw) };
  }

  if (typeof raw === 'number') {
    return { value: Number.isFinite(raw) ? raw : null };
  }
  if (typeof raw === 'boolean') {
    return { value: raw };
  }
  if (typeof raw === 'string') {
    return { value: raw };
  }
  return { value: String(raw) };
}

function getWorksheetCellRaw(ws: ExcelJS.Worksheet, row: number, col: number): {
  value: CellValue;
  formula?: string;
  numFmt?: string;
  isBold?: boolean;
} {
  const cell = ws.getRow(row).getCell(col);
  // If cell is a merged slave cell, avoid duplicating the master cell text unless needed
  const master = cell.master;
  if (master && (Number(master.row) !== row || Number(master.col) !== col)) {
    return { value: null };
  }
  const normalized = normalizeCellValue(cell.value);
  return {
    value: normalized.value,
    formula: normalized.formula,
    numFmt: typeof cell.numFmt === 'string' ? cell.numFmt : undefined,
    isBold: Boolean(cell.font?.bold),
  };
}

interface RangeBounds {
  minCol: number;
  maxCol: number;
  minRow: number;
  maxRow: number;
}

function parseMergeBounds(mergeStr: string): RangeBounds | null {
  const parts = mergeStr.split(':');
  if (parts.length !== 2) return null;
  const start = parseCellAddress(parts[0]);
  const end = parseCellAddress(parts[1]);
  if (!start || !end) return null;
  return {
    minCol: Math.min(start.col, end.col),
    maxCol: Math.max(start.col, end.col),
    minRow: Math.min(start.row, end.row),
    maxRow: Math.max(start.row, end.row),
  };
}

function parseListOptionsFromValidation(
  formulae: unknown[] | undefined,
  currentSheet: ExcelJS.Worksheet,
  workbook: ExcelJS.Workbook,
): { options: string[]; referencedRange?: { sheetName: string; bounds: RangeBounds } } {
  if (!Array.isArray(formulae) || formulae.length === 0) return { options: [] };
  const rawFormula = String(formulae[0] ?? '').trim();
  if (!rawFormula) return { options: [] };

  // Case 1: Inline quoted comma-separated list, e.g. '"Cumple,No Cumple,N/A"'
  if (rawFormula.startsWith('"') && rawFormula.endsWith('"')) {
    const inner = rawFormula.slice(1, -1);
    const items = inner
      .split(/[,;]/)
      .map((s) => s.trim())
      .filter(Boolean);
    return { options: Array.from(new Set(items)) };
  }

  // Case 2: Range reference e.g. =Listas!$A$2:$A$8 or ='Opciones'!$B$2:$B$5 or =$G$2:$G$6
  const cleaned = rawFormula.startsWith('=') ? rawFormula.slice(1).trim() : rawFormula;
  const crossSheetMatch = cleaned.match(/^(?:'([^']+)'|([^!]+))!(.+)$/);
  let targetWs: ExcelJS.Worksheet | undefined = currentSheet;
  let rangePart = cleaned;

  if (crossSheetMatch) {
    const sheetName = (crossSheetMatch[1] || crossSheetMatch[2] || '').trim();
    rangePart = crossSheetMatch[3].trim();
    targetWs = workbook.worksheets.find(
      (w) => w.name.trim().toLowerCase() === sheetName.toLowerCase(),
    );
  }

  if (targetWs) {
    const rangeParts = rangePart.split(':');
    const start = parseCellAddress(rangeParts[0]);
    const end = parseCellAddress(rangeParts[1] ?? rangeParts[0]);
    if (start && end) {
      const bounds: RangeBounds = {
        minCol: Math.min(start.col, end.col),
        maxCol: Math.max(start.col, end.col),
        minRow: Math.min(start.row, end.row),
        maxRow: Math.max(start.row, end.row),
      };
      const items: string[] = [];
      for (let r = bounds.minRow; r <= bounds.maxRow; r += 1) {
        for (let c = bounds.minCol; c <= bounds.maxCol; c += 1) {
          const val = normalizeCellValue(targetWs.getRow(r).getCell(c).value).value;
          if (val !== null && val !== undefined && String(val).trim() !== '') {
            items.push(String(val).trim());
          }
        }
      }
      if (items.length > 0) {
        return {
          options: Array.from(new Set(items)),
          referencedRange: { sheetName: targetWs.name, bounds },
        };
      }
    }
  }

  // Case 3: Unquoted inline comma-separated fallback
  if (rawFormula.includes(',')) {
    const items = rawFormula
      .split(',')
      .map((s) => s.trim())
      .filter(Boolean);
    return { options: Array.from(new Set(items)) };
  }

  return { options: [] };
}

interface ValidationRangeRule {
  minCol: number;
  maxCol: number;
  minRow: number;
  maxRow: number;
  options: string[];
}

function collectSheetValidations(
  ws: ExcelJS.Worksheet,
  workbook: ExcelJS.Workbook,
): {
  cellOptions: Map<string, string[]>;
  rangeRules: ValidationRangeRule[];
  referencedCatalogSheets: Set<string>;
} {
  const cellOptions = new Map<string, string[]>();
  const rangeRules: ValidationRangeRule[] = [];
  const referencedCatalogSheets = new Set<string>();

  const model = (ws as WorksheetWithDV).dataValidations?.model;
  if (!model) return { cellOptions, rangeRules, referencedCatalogSheets };

  for (const [targetKey, rule] of Object.entries(model)) {
    if (!rule || rule.type !== 'list') continue;
    const { options, referencedRange } = parseListOptionsFromValidation(
      rule.formulae,
      ws,
      workbook,
    );
    if (options.length === 0) continue;

    if (referencedRange && referencedRange.sheetName !== ws.name) {
      referencedCatalogSheets.add(referencedRange.sheetName);
    }

    // Target key can be "D7", "D7:D25", or space-separated ranges like "D7:D10 D12:D20"
    const rangeTokens = targetKey.split(/\s+/).filter(Boolean);
    for (const token of rangeTokens) {
      if (token.includes(':')) {
        const bounds = parseMergeBounds(token);
        if (!bounds) continue;
        rangeRules.push({ ...bounds, options });
        const cappedMaxRow = Math.min(bounds.maxRow, Math.max(ws.rowCount + 20, 200));
        for (let c = bounds.minCol; c <= bounds.maxCol; c += 1) {
          for (let r = bounds.minRow; r <= cappedMaxRow; r += 1) {
            cellOptions.set(`${c}:${r}`, options);
          }
        }
      } else {
        const addr = parseCellAddress(token);
        if (!addr) continue;
        cellOptions.set(`${addr.col}:${addr.row}`, options);
        rangeRules.push({
          minCol: addr.col,
          maxCol: addr.col,
          minRow: addr.row,
          maxRow: addr.row,
          options,
        });
      }
    }
  }

  return { cellOptions, rangeRules, referencedCatalogSheets };
}

function inferFieldType(
  label: string,
  values: CellValue[],
  options: string[],
  hasFormulas: boolean,
  numFmt?: string,
): { type: FieldType; align: 'left' | 'center' | 'right' } {
  if (hasFormulas) {
    return { type: 'formula', align: 'right' };
  }
  if (options.length > 0) {
    return { type: 'select', align: 'left' };
  }

  const lowerLabel = label.toLowerCase();
  const fmt = (numFmt ?? '').toLowerCase();

  if (
    fmt.includes('$') ||
    fmt.includes('€') ||
    fmt.includes('£') ||
    /precio|costo|coste|monto|importe|total|subtotal|valor|tarifa|presupuesto|iva/i.test(lowerLabel)
  ) {
    return { type: 'currency', align: 'right' };
  }

  if (fmt.includes('%') || /porcentaje|%|tasa|avance|cumplimiento/i.test(lowerLabel)) {
    return { type: 'percent', align: 'right' };
  }

  if (/fecha|date|vencimiento|inicio|cierre|emisión|emision/i.test(lowerLabel)) {
    return { type: 'date', align: 'center' };
  }

  if (/observaci|comentario|nota|detalle|descripci|hallazgo|acción|accion/i.test(lowerLabel)) {
    return { type: 'textarea', align: 'left' };
  }

  const nonEmpty = values.filter((v) => v !== null && v !== undefined && String(v).trim() !== '');
  if (nonEmpty.length > 0) {
    const allBooleans = nonEmpty.every(
      (v) =>
        typeof v === 'boolean' ||
        ['true', 'false', 'sí', 'si', 'no'].includes(String(v).trim().toLowerCase()),
    );
    if (allBooleans) {
      return { type: 'boolean', align: 'center' };
    }

    const allDates = nonEmpty.every((v) => /^\d{4}-\d{2}-\d{2}$/.test(String(v).trim()));
    if (allDates) {
      return { type: 'date', align: 'center' };
    }

    const allNumbers = nonEmpty.every((v) => typeof v === 'number');
    if (allNumbers) {
      return { type: 'number', align: 'right' };
    }
  }

  if (/cantidad|cant\.|unidades|stock|puntaje|score|nota|peso|edad|horas|días|dias|nro|n°|#/i.test(lowerLabel)) {
    return { type: 'number', align: 'right' };
  }

  return { type: 'text', align: 'left' };
}

function maybeInferSelectOptions(
  label: string,
  values: CellValue[],
  currentType: FieldType,
): { options: string[]; source?: OptionSource } {
  if (currentType !== 'text') return { options: [] };
  if (/nombre|código|codigo|id|correo|email|teléfono|telefono|dirección|direccion|observaci|comentario|descripci|producto|ítem|item|actividad/i.test(label)) {
    return { options: [] };
  }

  const strings = values
    .map((v) => (v === null || v === undefined ? '' : String(v).trim()))
    .filter((s) => s.length > 0 && s.length <= 36);

  if (strings.length < 3) return { options: [] };
  const unique = Array.from(new Set(strings));
  // Infer dropdown only when values actually repeat (cardinality <= 6 and fewer unique than total)
  if (unique.length >= 2 && unique.length <= 6 && unique.length < strings.length) {
    return { options: unique, source: 'inferred' };
  }
  return { options: [] };
}

function detectTableHeaderRow(
  ws: ExcelJS.Worksheet,
  maxRow: number,
  maxCol: number,
  merges: RangeBounds[],
): number {
  let bestRow = 1;
  let bestScore = -1;
  const searchLimit = Math.min(maxRow, 25);

  for (let r = 1; r <= searchLimit; r += 1) {
    const rowValues: { col: number; val: CellValue; isBold?: boolean }[] = [];
    for (let c = 1; c <= maxCol; c += 1) {
      const cell = getWorksheetCellRaw(ws, r, c);
      if (cell.value !== null && cell.value !== undefined && String(cell.value).trim() !== '') {
        rowValues.push({ col: c, val: cell.value, isBold: cell.isBold });
      }
    }

    if (rowValues.length < 2) continue;

    // Skip rows that look like key-value metadata ("Proyecto:", "Planta Norte")
    const hasColonKeys = rowValues.some(
      (item) => typeof item.val === 'string' && item.val.trim().endsWith(':'),
    );
    if (hasColonKeys && rowValues.length <= 4) continue;

    // Check if cells are contiguous or mostly contiguous text strings
    const textCount = rowValues.filter((item) => typeof item.val === 'string').length;
    const boldCount = rowValues.filter((item) => item.isBold).length;
    const hasWideMerge = merges.some(
      (m) => m.minRow <= r && m.maxRow >= r && m.maxCol - m.minCol >= 2,
    );
    if (hasWideMerge && rowValues.length === 1) continue;

    // Check if there are rows below
    const hasRowsBelow = r < maxRow;
    const score =
      rowValues.length * 3 +
      textCount * 2 +
      boldCount * 2 +
      (hasRowsBelow ? 4 : 0) -
      r * 0.15;

    if (score > bestScore) {
      bestScore = score;
      bestRow = r;
    }
  }

  return bestRow;
}

function isTotalLikeRow(firstLabel: string, rowFormulas: Record<string, string>): boolean {
  const upper = firstLabel.trim().toUpperCase();
  if (/^(TOTAL|SUBTOTAL|GRAN TOTAL|PROMEDIO|AVERAGE|IVA|IMPUESTO|DESCUENTO|NETO|RESUMEN)\b/.test(upper)) {
    return true;
  }
  return Object.values(rowFormulas).some((f) =>
    /^\s*=?\s*(SUM|SUMA|AVERAGE|AVG|PROMEDIO|COUNT|CONTAR|COUNTA|COUNTIF|SUMIF)\s*\(/i.test(f),
  );
}

function parseWorksheetToSchema(
  ws: ExcelJS.Worksheet,
  workbook: ExcelJS.Workbook,
  sheetIdx: number,
  referencedCatalogSheets: Set<string>,
): SheetSchema {
  const mergesRaw = (ws.model?.merges ?? []) as string[];
  const merges = mergesRaw
    .map(parseMergeBounds)
    .filter((m): m is RangeBounds => m !== null);

  const maxRow = Math.max(ws.actualRowCount || 0, ws.rowCount || 0);
  const maxCol = Math.max(ws.actualColumnCount || 0, ws.columnCount || 0, 1);

  const { cellOptions, rangeRules } = collectSheetValidations(ws, workbook);

  const tableHeaderRowIndex =
    maxRow > 0 ? detectTableHeaderRow(ws, maxRow, maxCol, merges) : 1;

  // Detect title banner & metadata header fields above tableHeaderRowIndex
  let titleBanner: string | undefined;
  const headerFields: HeaderField[] = [];

  for (let r = 1; r < tableHeaderRowIndex; r += 1) {
    const nonEmpty: {
      col: number;
      value: CellValue;
      formula?: string;
      numFmt?: string;
    }[] = [];
    for (let c = 1; c <= maxCol; c += 1) {
      const cell = getWorksheetCellRaw(ws, r, c);
      if (cell.value !== null && cell.value !== undefined && String(cell.value).trim() !== '') {
        nonEmpty.push({ col: c, ...cell });
      }
    }
    if (nonEmpty.length === 0) continue;

    const isWideTitle =
      nonEmpty.length === 1 &&
      (r === 1 ||
        merges.some((m) => m.minRow <= r && m.maxRow >= r && m.maxCol - m.minCol >= 2));

    if (isWideTitle && !titleBanner) {
      titleBanner = String(nonEmpty[0].value).trim();
      continue;
    }

    // Parse key-value metadata pairs on the row
    for (let i = 0; i < nonEmpty.length; i += 1) {
      const current = nonEmpty[i];
      const next = nonEmpty[i + 1];
      const labelStr = String(current.value).trim();

      if (
        next &&
        next.col > current.col &&
        next.col - current.col <= 3 &&
        (labelStr.endsWith(':') || typeof current.value === 'string')
      ) {
        const cleanLabel = labelStr.replace(/:$/, '').trim();
        const opts = cellOptions.get(`${next.col}:${r}`) ?? [];
        const inferred = inferFieldType(
          cleanLabel,
          [next.value],
          opts,
          Boolean(next.formula),
          next.numFmt,
        );
        headerFields.push({
          id: makeId('hf', headerFields.length),
          label: cleanLabel,
          value: next.value,
          rowIndex: r,
          labelColIndex: current.col,
          valueColIndex: next.col,
          type: inferred.type,
          options: opts,
          optionSource: opts.length > 0 ? 'excel-dv' : undefined,
          formula: next.formula,
          numFmt: next.numFmt,
        });
        i += 1; // consume value cell
      } else if (labelStr.endsWith(':')) {
        const cleanLabel = labelStr.replace(/:$/, '').trim();
        const valCol = current.col + 1;
        const opts = cellOptions.get(`${valCol}:${r}`) ?? [];
        headerFields.push({
          id: makeId('hf', headerFields.length),
          label: cleanLabel,
          value: '',
          rowIndex: r,
          labelColIndex: current.col,
          valueColIndex: valCol,
          type: opts.length > 0 ? 'select' : 'text',
          options: opts,
          optionSource: opts.length > 0 ? 'excel-dv' : undefined,
        });
      }
    }
  }

  // Extract table columns from tableHeaderRowIndex
  const columns: ColumnSchema[] = [];
  const usedKeys = new Set<string>();

  for (let c = 1; c <= maxCol; c += 1) {
    const headerCell = getWorksheetCellRaw(ws, tableHeaderRowIndex, c);
    const labelText =
      headerCell.value !== null && headerCell.value !== undefined
        ? String(headerCell.value).trim()
        : '';

    // Check if this column has any data below tableHeaderRowIndex
    let hasDataBelow = false;
    for (let r = tableHeaderRowIndex + 1; r <= maxRow; r += 1) {
      const below = getWorksheetCellRaw(ws, r, c);
      if (below.value !== null && below.value !== undefined && String(below.value).trim() !== '') {
        hasDataBelow = true;
        break;
      }
      if (below.formula) {
        hasDataBelow = true;
        break;
      }
    }

    if (!labelText && !hasDataBelow) continue;
    const finalLabel = labelText || `Columna ${colIndexToLetter(c)}`;
    let key = sanitizeKey(finalLabel, c);
    let suffix = 2;
    while (usedKeys.has(key)) {
      key = `${sanitizeKey(finalLabel, c)}_${suffix}`;
      suffix += 1;
    }
    usedKeys.add(key);

    const wsCol = ws.getColumn(c);
    columns.push({
      id: makeId('col', c),
      key,
      colIndex: c,
      colLetter: colIndexToLetter(c),
      label: finalLabel,
      type: 'text',
      options: [],
      width: typeof wsCol.width === 'number' ? wsCol.width : undefined,
      align: 'left',
    });
  }

  // Extract rows below tableHeaderRowIndex
  const rows: SheetRow[] = [];
  for (let r = tableHeaderRowIndex + 1; r <= maxRow; r += 1) {
    const rowCells: Record<string, CellValue> = {};
    const rowFormulas: Record<string, string> = {};
    let nonEmptyCount = 0;
    let firstNonEmptyColKey: string | null = null;
    let firstNonEmptyText = '';

    for (const col of columns) {
      const raw = getWorksheetCellRaw(ws, r, col.colIndex);
      rowCells[col.key] = raw.value;
      if (raw.formula) {
        rowFormulas[col.key] = raw.formula;
      }
      if (
        (raw.value !== null && raw.value !== undefined && String(raw.value).trim() !== '') ||
        raw.formula
      ) {
        nonEmptyCount += 1;
        if (!firstNonEmptyColKey) {
          firstNonEmptyColKey = col.key;
          firstNonEmptyText = raw.value !== null && raw.value !== undefined ? String(raw.value).trim() : '';
        }
      }
    }

    if (nonEmptyCount === 0) continue;

    const isMergedSection = merges.some(
      (m) =>
        m.minRow <= r &&
        m.maxRow >= r &&
        columns.length >= 2 &&
        m.maxCol - m.minCol >= Math.max(1, Math.floor(columns.length / 2)),
    );

    const isTotal = isTotalLikeRow(firstNonEmptyText, rowFormulas);

    if (!isTotal && columns.length >= 3 && (isMergedSection || (nonEmptyCount === 1 && firstNonEmptyText.length > 0 && Object.keys(rowFormulas).length === 0))) {
      // If it's a single value in the first column with no formulas, treat as section header
      if (firstNonEmptyColKey === columns[0]?.key || isMergedSection) {
        rows.push({
          id: makeId('row', r),
          kind: 'section',
          sectionTitle: firstNonEmptyText,
          originalRowIndex: r,
          cells: {},
        });
        continue;
      }
    }

    rows.push({
      id: makeId('row', r),
      kind: isTotal ? 'total' : 'data',
      originalRowIndex: r,
      cells: rowCells,
      formulas: Object.keys(rowFormulas).length > 0 ? rowFormulas : undefined,
    });
  }

  // Enrich column schemas with Data Validation options, formula templates, number formats & inferred types
  const dataOnlyRows = rows.filter((r) => r.kind === 'data');
  for (const col of columns) {
    // Collect Excel Data Validation options strictly from rows at/below tableHeaderRowIndex
    let dvOptions: string[] = [];
    for (const r of dataOnlyRows) {
      const opts = cellOptions.get(`${col.colIndex}:${r.originalRowIndex}`);
      if (opts && opts.length > 0) {
        dvOptions = opts;
        break;
      }
    }
    if (dvOptions.length === 0) {
      const matchingRange = rangeRules.find(
        (rule) =>
          rule.minCol <= col.colIndex &&
          rule.maxCol >= col.colIndex &&
          rule.maxRow > tableHeaderRowIndex,
      );
      if (matchingRange) {
        dvOptions = matchingRange.options;
      }
    }

    // Collect sample values, formulas, and numFmt
    const colValues = dataOnlyRows.map((r) => r.cells[col.key] ?? null);
    let firstFormula: string | undefined;
    let firstNumFmt: string | undefined;

    for (const r of dataOnlyRows) {
      if (!firstFormula && r.formulas?.[col.key]) {
        firstFormula = r.formulas[col.key];
      }
      if (!firstNumFmt) {
        const cell = ws.getRow(r.originalRowIndex).getCell(col.colIndex);
        if (typeof cell.numFmt === 'string' && cell.numFmt !== 'General') {
          firstNumFmt = cell.numFmt;
        }
      }
    }

    const hasFormulas = Boolean(firstFormula);
    const inferred = inferFieldType(col.label, colValues, dvOptions, hasFormulas, firstNumFmt);
    col.type = inferred.type;
    col.align = inferred.align;
    col.numFmt = firstNumFmt;
    col.formulaTemplate = firstFormula;

    if (dvOptions.length > 0) {
      col.options = dvOptions;
      col.optionSource = 'excel-dv';
    } else {
      const inferredOpts = maybeInferSelectOptions(col.label, colValues, col.type);
      if (inferredOpts.options.length > 0) {
        col.type = 'select';
        col.options = inferredOpts.options;
        col.optionSource = inferredOpts.source;
      }
    }
  }

  const isCatalogSheet =
    referencedCatalogSheets.has(ws.name) ||
    ws.state === 'hidden' ||
    ws.state === 'veryHidden' ||
    /^_?(listas|opciones|catalogos?|lookup)$/i.test(ws.name.trim());

  return {
    id: makeId('sheet', sheetIdx),
    name: ws.name,
    isCatalogSheet,
    titleBanner,
    headerFields,
    tableHeaderRowIndex,
    columns,
    rows,
    colCount: columns.length,
    merges: mergesRaw,
  };
}

async function convertLegacyOrCsvToExcelJsWorkbook(
  buffer: ArrayBuffer,
  fileName: string,
): Promise<ExcelJS.Workbook> {
  const wb = new ExcelWorkbookCtor();
  const sheetWb = XLSX.read(buffer, { type: 'array', cellDates: true });

  for (const sheetName of sheetWb.SheetNames) {
    const srcSheet = sheetWb.Sheets[sheetName];
    const ws = wb.addWorksheet(sheetName);
    const aoa = XLSX.utils.sheet_to_json<unknown[]>(srcSheet, {
      header: 1,
      defval: null,
      raw: true,
    });
    aoa.forEach((rowArr, rIdx) => {
      const row = ws.getRow(rIdx + 1);
      rowArr.forEach((val, cIdx) => {
        row.getCell(cIdx + 1).value = val as ExcelJS.CellValue;
      });
    });

    const merges = srcSheet['!merges'] ?? [];
    for (const m of merges) {
      ws.mergeCells(m.s.r + 1, m.s.c + 1, m.e.r + 1, m.e.c + 1);
    }
  }

  if (wb.worksheets.length === 0) {
    const ws = wb.addWorksheet(fileName.replace(/\.[^.]+$/, '') || 'Hoja1');
    ws.getCell(1, 1).value = 'Sin datos';
  }
  return wb;
}

export async function parseExcelBuffer(
  buffer: ArrayBuffer,
  fileName: string,
  sourceFormat: SourceFormat = 'xlsx',
): Promise<WorkbookApp> {
  const ext = fileName.split('.').pop()?.toLowerCase() ?? '';
  let excelWb: ExcelJS.Workbook;

  if (ext === 'xls' || ext === 'csv' || sourceFormat === 'xls' || sourceFormat === 'csv') {
    excelWb = await convertLegacyOrCsvToExcelJsWorkbook(buffer, fileName);
  } else {
    excelWb = new ExcelWorkbookCtor();
    await excelWb.xlsx.load(buffer);
  }

  if (excelWb.worksheets.length === 0) {
    throw new Error('El archivo Excel no contiene hojas legibles.');
  }

  // First pass: find catalog sheets referenced by Data Validations across sheets
  const allReferencedCatalogs = new Set<string>();
  for (const ws of excelWb.worksheets) {
    const { referencedCatalogSheets } = collectSheetValidations(ws, excelWb);
    referencedCatalogSheets.forEach((name) => allReferencedCatalogs.add(name));
  }

  const sheets = excelWb.worksheets.map((ws, idx) =>
    parseWorksheetToSchema(ws, excelWb, idx, allReferencedCatalogs),
  );

  const evaluatedSheets = evaluateWorkbookFormulas(sheets);

  const cleanTitle =
    evaluatedSheets.find((s) => !s.isCatalogSheet && s.titleBanner)?.titleBanner ||
    fileName.replace(/\.(xlsx|xlsm|xls|csv)$/i, '') ||
    'Planilla Convertida';

  const now = Date.now();
  return {
    id: makeId('wb', now),
    fileName,
    title: cleanTitle,
    importedAt: now,
    updatedAt: now,
    sourceFormat,
    sheets: evaluatedSheets,
  };
}

export async function parseExcelFile(file: File): Promise<WorkbookApp> {
  const ext = file.name.split('.').pop()?.toLowerCase();
  const sourceFormat: SourceFormat =
    ext === 'xls' ? 'xls' : ext === 'csv' ? 'csv' : 'xlsx';
  const buffer = await file.arrayBuffer();
  return parseExcelBuffer(buffer, file.name, sourceFormat);
}

/**
 * Generates an Excel (.xlsx) ArrayBuffer preserving structure, metadata, sections,
 * formulas, styles, and native Data Validation dropdown lists.
 */
export async function exportWorkbookToBuffer(workbookApp: WorkbookApp): Promise<ArrayBuffer> {
  const wb = new ExcelWorkbookCtor();
  wb.creator = 'PlanillaApp';
  wb.created = new Date();
  wb.modified = new Date();

  const evaluatedSheets = evaluateWorkbookFormulas(workbookApp.sheets);

  // Prepare an auxiliary hidden _Opciones sheet for option lists > 250 chars (Excel inline limit is 255)
  const longLists: { colIdx: number; options: string[] }[] = [];
  const registerLongList = (options: string[]): string => {
    const joined = options.join(',');
    if (joined.length <= 240) {
      return `"${joined.replace(/"/g, '')}"`;
    }
    const existing = longLists.find(
      (l) => l.options.length === options.length && l.options.every((v, i) => v === options[i]),
    );
    const colIdx = existing ? existing.colIdx : longLists.length + 1;
    if (!existing) {
      longLists.push({ colIdx, options });
    }
    const letter = colIndexToLetter(colIdx);
    return `='_Opciones'!$${letter}$2:$${letter}$${options.length + 1}`;
  };

  for (const sheet of evaluatedSheets) {
    const safeName = sheet.name.slice(0, 31) || 'Hoja';
    const ws = wb.addWorksheet(safeName);
    const colCount = Math.max(sheet.columns.length, 2);

    // 1. Title banner if present
    if (sheet.titleBanner) {
      const titleRow = ws.getRow(1);
      titleRow.getCell(1).value = sheet.titleBanner;
      titleRow.getCell(1).font = { name: 'Calibri', size: 13, bold: true, color: { argb: 'FFFFFFFF' } };
      titleRow.getCell(1).fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FF0F172A' },
      };
      titleRow.getCell(1).alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
      titleRow.height = 28;
      ws.mergeCells(1, 1, 1, colCount);
    }

    // 2. Metadata header fields
    for (const field of sheet.headerFields) {
      const r = ws.getRow(field.rowIndex);
      const labelCell = r.getCell(field.labelColIndex);
      labelCell.value = `${field.label}:`;
      labelCell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF334155' } };
      labelCell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FFF1F5F9' },
      };
      labelCell.border = {
        top: { style: 'thin', color: { argb: 'FFCBD5E1' } },
        bottom: { style: 'thin', color: { argb: 'FFCBD5E1' } },
        left: { style: 'thin', color: { argb: 'FFCBD5E1' } },
        right: { style: 'thin', color: { argb: 'FFCBD5E1' } },
      };

      const valCell = r.getCell(field.valueColIndex);
      if (field.formula) {
        valCell.value = {
          formula: field.formula.replace(/^=/, ''),
          result: field.value as string | number | boolean | undefined,
        };
      } else {
        valCell.value = field.value as ExcelJS.CellValue;
      }
      valCell.font = { name: 'Calibri', size: 10, color: { argb: 'FF0F172A' } };
      valCell.border = {
        top: { style: 'thin', color: { argb: 'FFCBD5E1' } },
        bottom: { style: 'thin', color: { argb: 'FFCBD5E1' } },
        left: { style: 'thin', color: { argb: 'FFCBD5E1' } },
        right: { style: 'thin', color: { argb: 'FFCBD5E1' } },
      };

      if (field.type === 'select' && field.options.length > 0) {
        const dvFormula = registerLongList(field.options);
        const addr = `${colIndexToLetter(field.valueColIndex)}${field.rowIndex}`;
        addWorksheetDataValidation(ws, addr, {
          type: 'list',
          allowBlank: true,
          formulae: [dvFormula],
        });
      }
    }

    // 3. Table header row
    const headerRow = ws.getRow(sheet.tableHeaderRowIndex);
    headerRow.height = 24;
    sheet.columns.forEach((col, idx) => {
      const targetCol = col.colIndex || idx + 1;
      const cell = headerRow.getCell(targetCol);
      cell.value = col.label;
      cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
      cell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FF15803D' },
      };
      cell.alignment = { vertical: 'middle', horizontal: col.align, wrapText: true };
      cell.border = {
        top: { style: 'thin', color: { argb: 'FF14532D' } },
        bottom: { style: 'thin', color: { argb: 'FF14532D' } },
        left: { style: 'thin', color: { argb: 'FF166534' } },
        right: { style: 'thin', color: { argb: 'FF166534' } },
      };
    });

    // 4. Data, section, and total rows
    const dataRowIndices: number[] = [];
    for (const row of sheet.rows) {
      const wsRow = ws.getRow(row.originalRowIndex);

      if (row.kind === 'section') {
        const firstCol = sheet.columns[0]?.colIndex ?? 1;
        const lastCol = sheet.columns[sheet.columns.length - 1]?.colIndex ?? colCount;
        const cell = wsRow.getCell(firstCol);
        cell.value = row.sectionTitle ?? '';
        cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } };
        cell.fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: 'FFE2E8F0' },
        };
        cell.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
        wsRow.height = 21;
        if (lastCol > firstCol) {
          ws.mergeCells(row.originalRowIndex, firstCol, row.originalRowIndex, lastCol);
        }
        continue;
      }

      if (row.kind === 'data') {
        dataRowIndices.push(row.originalRowIndex);
      }

      const isTotal = row.kind === 'total';
      wsRow.height = isTotal ? 22 : 20;

      for (const col of sheet.columns) {
        const cell = wsRow.getCell(col.colIndex);
        const val = row.cells[col.key];
        const formula = row.formulas?.[col.key];

        if (formula) {
          cell.value = {
            formula: formula.replace(/^=/, ''),
            result: val as string | number | boolean | undefined,
          };
        } else {
          cell.value = (val ?? null) as ExcelJS.CellValue;
        }

        if (col.numFmt) {
          cell.numFmt = col.numFmt;
        } else if (col.type === 'currency') {
          cell.numFmt = '$#,##0.00';
        } else if (col.type === 'percent') {
          cell.numFmt = '0.0%';
        }

        cell.font = {
          name: 'Calibri',
          size: 10,
          bold: isTotal,
          color: { argb: 'FF0F172A' },
        };
        if (isTotal) {
          cell.fill = {
            type: 'pattern',
            pattern: 'solid',
            fgColor: { argb: 'FFF1F5F9' },
          };
        }
        cell.alignment = {
          vertical: 'middle',
          horizontal: col.align,
          wrapText: col.type === 'textarea' || col.type === 'text',
        };
        cell.border = {
          top: { style: isTotal ? 'medium' : 'thin', color: { argb: 'FFCBD5E1' } },
          bottom: { style: 'thin', color: { argb: 'FFCBD5E1' } },
          left: { style: 'thin', color: { argb: 'FFE2E8F0' } },
          right: { style: 'thin', color: { argb: 'FFE2E8F0' } },
        };
      }
    }

    // 5. Write native Excel Data Validations for select columns across all data rows (plus buffer rows)
    const minDataRow =
      dataRowIndices.length > 0 ? Math.min(...dataRowIndices) : sheet.tableHeaderRowIndex + 1;
    const maxDataRow =
      dataRowIndices.length > 0
        ? Math.max(...dataRowIndices) + 25
        : sheet.tableHeaderRowIndex + 30;

    for (const col of sheet.columns) {
      if (col.type === 'select' && col.options.length > 0) {
        const dvFormula = registerLongList(col.options);
        const letter = colIndexToLetter(col.colIndex);
        // Apply per data row so section rows don't get dropdown arrows
        const targetRows = dataRowIndices.length > 0 ? dataRowIndices : [];
        for (const rNum of targetRows) {
          addWorksheetDataValidation(ws, `${letter}${rNum}`, {
            type: 'list',
            allowBlank: true,
            formulae: [dvFormula],
          });
        }
        // Also apply to trailing empty rows for future data entry in Excel
        const lastExisting = dataRowIndices.length > 0 ? Math.max(...dataRowIndices) : minDataRow - 1;
        if (maxDataRow > lastExisting) {
          addWorksheetDataValidation(ws, `${letter}${lastExisting + 1}:${letter}${maxDataRow}`, {
            type: 'list',
            allowBlank: true,
            formulae: [dvFormula],
          });
        }
      }
    }

    // 6. Column widths
    for (const col of sheet.columns) {
      const wsCol = ws.getColumn(col.colIndex);
      if (col.width && col.width >= 8) {
        wsCol.width = Math.min(55, col.width);
      } else {
        let maxLen = col.label.length + 4;
        for (const r of sheet.rows) {
          const text = String(r.cells[col.key] ?? r.sectionTitle ?? '');
          if (text.length + 3 > maxLen) maxLen = text.length + 3;
        }
        wsCol.width = Math.max(12, Math.min(48, maxLen));
      }
    }

    // Freeze header row
    ws.views = [{ state: 'frozen', ySplit: sheet.tableHeaderRowIndex }];
  }

  // Write hidden _Opciones sheet if needed for long option lists
  if (longLists.length > 0) {
    const optWs = wb.addWorksheet('_Opciones', { state: 'veryHidden' });
    optWs.getCell(1, 1).value = 'Listas de Opciones';
    for (const list of longLists) {
      optWs.getCell(1, list.colIdx).value = `Lista ${list.colIdx}`;
      list.options.forEach((opt, idx) => {
        optWs.getCell(idx + 2, list.colIdx).value = opt;
      });
    }
  }

  const out = await wb.xlsx.writeBuffer();
  return toStrictArrayBuffer(out);
}

export function triggerDownload(blob: Blob, filename: string): void {
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement('a');
  anchor.href = url;
  anchor.download = filename;
  anchor.style.display = 'none';
  document.body.appendChild(anchor);
  anchor.click();
  document.body.removeChild(anchor);
  window.setTimeout(() => URL.revokeObjectURL(url), 1000);
}

export function sanitizeFilename(name: string): string {
  const cleaned = name
    .trim()
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[^a-z0-9]+/g, '-')
    .replace(/^-+|-+$/g, '');
  return cleaned || 'planilla';
}

export async function exportWorkbookToExcel(
  workbookApp: WorkbookApp,
): Promise<{ filename: string; sizeBytes: number }> {
  const buffer = await exportWorkbookToBuffer(workbookApp);
  const blob = new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const filename = `${sanitizeFilename(workbookApp.title)}-actualizado.xlsx`;
  triggerDownload(blob, filename);
  return { filename, sizeBytes: blob.size };
}
