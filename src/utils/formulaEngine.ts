import type { CellValue, ColumnSchema, SheetRow, SheetSchema } from '../types/workbook';

export function colIndexToLetter(colIndex1Based: number): string {
  let n = colIndex1Based;
  let result = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    result = String.fromCharCode(65 + rem) + result;
    n = Math.floor((n - 1) / 26);
  }
  return result || 'A';
}

export function colLetterToIndex(letters: string): number {
  const clean = letters.trim().toUpperCase();
  let sum = 0;
  for (let i = 0; i < clean.length; i += 1) {
    const code = clean.charCodeAt(i);
    if (code < 65 || code > 90) continue;
    sum = sum * 26 + (code - 64);
  }
  return sum;
}

export function parseCellAddress(ref: string): { col: number; row: number } | null {
  const match = ref.trim().replace(/\$/g, '').match(/^([A-Z]+)(\d+)$/i);
  if (!match) return null;
  return {
    col: colLetterToIndex(match[1]),
    row: Number(match[2]),
  };
}

function toNumeric(val: CellValue): number {
  if (typeof val === 'number') return Number.isFinite(val) ? val : 0;
  if (typeof val === 'boolean') return val ? 1 : 0;
  if (typeof val === 'string') {
    const trimmed = val.trim().replace(/[$,%\s]/g, '').replace(/,/g, '');
    if (!trimmed) return 0;
    const parsed = Number(trimmed);
    return Number.isFinite(parsed) ? parsed : 0;
  }
  return 0;
}

function isNonEmpty(val: CellValue): boolean {
  if (val === null || val === undefined) return false;
  if (typeof val === 'string') return val.trim().length > 0;
  return true;
}

function buildCellLookup(sheet: SheetSchema): Map<string, CellValue> {
  const map = new Map<string, CellValue>();
  const colByIndex = new Map<number, ColumnSchema>();
  for (const col of sheet.columns) {
    colByIndex.set(col.colIndex, col);
  }

  for (const field of sheet.headerFields) {
    const addr = `${colIndexToLetter(field.valueColIndex)}${field.rowIndex}`;
    map.set(addr, field.value);
  }

  for (const row of sheet.rows) {
    if (row.kind === 'section') {
      const firstCol = sheet.columns[0]?.colIndex ?? 1;
      map.set(`${colIndexToLetter(firstCol)}${row.originalRowIndex}`, row.sectionTitle ?? '');
      continue;
    }
    for (const [colIdx, col] of colByIndex.entries()) {
      const addr = `${colIndexToLetter(colIdx)}${row.originalRowIndex}`;
      map.set(addr, row.cells[col.key] ?? null);
    }
  }

  return map;
}

function expandRange(startRef: string, endRef: string, lookup: Map<string, CellValue>): CellValue[] {
  const start = parseCellAddress(startRef);
  const end = parseCellAddress(endRef);
  if (!start || !end) return [];

  const minCol = Math.min(start.col, end.col);
  const maxCol = Math.max(start.col, end.col);
  const minRow = Math.min(start.row, end.row);
  const maxRow = Math.max(start.row, end.row);

  const values: CellValue[] = [];
  for (let r = minRow; r <= maxRow; r += 1) {
    for (let c = minCol; c <= maxCol; c += 1) {
      const addr = `${colIndexToLetter(c)}${r}`;
      values.push(lookup.get(addr) ?? null);
    }
  }
  return values;
}

function splitTopLevelArgs(argStr: string): string[] {
  const args: string[] = [];
  let current = '';
  let depth = 0;
  let inQuotes = false;

  for (let i = 0; i < argStr.length; i += 1) {
    const ch = argStr[i];
    if (ch === '"') {
      inQuotes = !inQuotes;
      current += ch;
      continue;
    }
    if (!inQuotes) {
      if (ch === '(') depth += 1;
      else if (ch === ')') depth = Math.max(0, depth - 1);
      else if ((ch === ',' || ch === ';') && depth === 0) {
        args.push(current.trim());
        current = '';
        continue;
      }
    }
    current += ch;
  }
  if (current.trim() !== '') {
    args.push(current.trim());
  }
  return args;
}

function matchesCriterion(value: CellValue, criterionRaw: string): boolean {
  const crit = criterionRaw.trim().replace(/^"(.*)"$/, '$1');
  if (crit.startsWith('>=')) return toNumeric(value) >= Number(crit.slice(2));
  if (crit.startsWith('<=')) return toNumeric(value) <= Number(crit.slice(2));
  if (crit.startsWith('<>')) {
    return String(value ?? '').trim().toLowerCase() !== crit.slice(2).trim().toLowerCase();
  }
  if (crit.startsWith('>')) return toNumeric(value) > Number(crit.slice(1));
  if (crit.startsWith('<')) return toNumeric(value) < Number(crit.slice(1));
  return String(value ?? '').trim().toLowerCase() === crit.trim().toLowerCase();
}

function evaluateExpression(
  exprRaw: string,
  lookup: Map<string, CellValue>,
  allSheets?: ReadonlyArray<SheetSchema>,
  depth = 0,
): CellValue {
  if (depth > 10) return null;
  let expr = exprRaw.trim();
  if (expr.startsWith('=')) expr = expr.slice(1).trim();
  if (!expr) return null;

  // String literal
  if (/^"[^"]*"$/.test(expr)) {
    return expr.slice(1, -1);
  }

  // Handle cross-sheet cell references like Sheet2!B4 or 'Hoja 1'!C5
  if (allSheets && allSheets.length > 0) {
    expr = expr.replace(
      /(?:'([^']+)'|([A-Za-z0-9_ÁÉÍÓÚáéíóúÑñ]+))!\$?([A-Z]+)\$?(\d+)/g,
      (_full, quotedName, plainName, colL, rowN) => {
        const targetName = (quotedName || plainName || '').trim().toLowerCase();
        const targetSheet = allSheets.find((s) => s.name.trim().toLowerCase() === targetName);
        if (!targetSheet) return '0';
        const targetLookup = buildCellLookup(targetSheet);
        const val = targetLookup.get(`${colL.toUpperCase()}${rowN}`);
        if (typeof val === 'number') return String(val);
        if (typeof val === 'string') return `"${val.replace(/"/g, '')}"`;
        return '0';
      },
    );
  }

  // Evaluate functions recursively from innermost or top-level pattern
  const fnMatch = expr.match(/^([A-ZÁÉÍÓÚÑ_]+)\(([\s\S]*)\)$/i);
  if (fnMatch) {
    const fnName = fnMatch[1].toUpperCase();
    const args = splitTopLevelArgs(fnMatch[2]);

    const collectValues = (argList: string[]): CellValue[] => {
      const collected: CellValue[] = [];
      for (const arg of argList) {
        const rangeMatch = arg.trim().match(/^\$?([A-Z]+\d+)\s*:\s*\$?([A-Z]+\d+)$/i);
        if (rangeMatch) {
          collected.push(...expandRange(rangeMatch[1], rangeMatch[2], lookup));
        } else {
          collected.push(evaluateExpression(arg, lookup, allSheets, depth + 1));
        }
      }
      return collected;
    };

    if (fnName === 'SUM' || fnName === 'SUMA') {
      const vals = collectValues(args);
      return Number(vals.reduce<number>((acc, v) => acc + toNumeric(v), 0).toFixed(4));
    }

    if (fnName === 'AVERAGE' || fnName === 'AVG' || fnName === 'PROMEDIO') {
      const vals = collectValues(args).filter(
        (v) => typeof v === 'number' || (typeof v === 'string' && v.trim() !== '' && !Number.isNaN(Number(v))),
      );
      if (vals.length === 0) return 0;
      const sum = vals.reduce<number>((acc, v) => acc + toNumeric(v), 0);
      return Number((sum / vals.length).toFixed(4));
    }

    if (fnName === 'MIN') {
      const nums = collectValues(args)
        .filter((v) => isNonEmpty(v))
        .map((v) => toNumeric(v));
      return nums.length > 0 ? Math.min(...nums) : 0;
    }

    if (fnName === 'MAX') {
      const nums = collectValues(args)
        .filter((v) => isNonEmpty(v))
        .map((v) => toNumeric(v));
      return nums.length > 0 ? Math.max(...nums) : 0;
    }

    if (fnName === 'COUNT' || fnName === 'CONTAR') {
      return collectValues(args).filter(
        (v) => typeof v === 'number' || (typeof v === 'string' && v.trim() !== '' && !Number.isNaN(Number(v))),
      ).length;
    }

    if (fnName === 'COUNTA' || fnName === 'CONTARA') {
      return collectValues(args).filter((v) => isNonEmpty(v)).length;
    }

    if (fnName === 'COUNTIF' || fnName === 'CONTAR.SI') {
      if (args.length < 2) return 0;
      const rangeVals = collectValues([args[0]]);
      const critVal = evaluateExpression(args[1], lookup, allSheets, depth + 1);
      const critStr = critVal !== null && critVal !== undefined ? String(critVal) : args[1];
      return rangeVals.filter((v) => matchesCriterion(v, critStr)).length;
    }

    if (fnName === 'SUMIF' || fnName === 'SUMAR.SI') {
      if (args.length < 2) return 0;
      const rangeVals = collectValues([args[0]]);
      const sumVals = args[2] ? collectValues([args[2]]) : rangeVals;
      const critVal = evaluateExpression(args[1], lookup, allSheets, depth + 1);
      const critStr = critVal !== null && critVal !== undefined ? String(critVal) : args[1];
      let total = 0;
      for (let i = 0; i < rangeVals.length; i += 1) {
        if (matchesCriterion(rangeVals[i], critStr)) {
          total += toNumeric(sumVals[i] ?? 0);
        }
      }
      return Number(total.toFixed(4));
    }

    if (fnName === 'ROUND' || fnName === 'REDONDEAR') {
      const num = toNumeric(evaluateExpression(args[0] ?? '0', lookup, allSheets, depth + 1));
      const digits = Math.max(0, Math.round(toNumeric(evaluateExpression(args[1] ?? '0', lookup, allSheets, depth + 1))));
      const factor = 10 ** digits;
      return Math.round(num * factor) / factor;
    }

    if (fnName === 'IF' || fnName === 'SI') {
      if (args.length < 2) return null;
      const condRaw = args[0];
      const condPassed = evaluateCondition(condRaw, lookup, allSheets, depth + 1);
      const branch = condPassed ? args[1] : args[2] ?? '""';
      return evaluateExpression(branch, lookup, allSheets, depth + 1);
    }
  }

  // Evaluate nested functions inside arithmetic expressions e.g. =SUM(E7:E10)*0.19
  const withNestedFunctions = expr.replace(
    /\b(SUM|SUMA|AVERAGE|AVG|PROMEDIO|MIN|MAX|COUNT|CONTAR|COUNTA|CONTARA|COUNTIF|CONTAR\.SI|SUMIF|SUMAR\.SI|ROUND|REDONDEAR|IF|SI)\(([^()]*)\)/gi,
    (match) => {
      const val = evaluateExpression(match, lookup, allSheets, depth + 1);
      if (typeof val === 'number') return String(val);
      if (typeof val === 'string') return `"${val.replace(/"/g, '')}"`;
      return '0';
    },
  );

  if (withNestedFunctions !== expr) {
    return evaluateExpression(withNestedFunctions, lookup, allSheets, depth + 1);
  }

  // Replace cell references with their numeric/string values
  const substituted = expr.replace(/\$?([A-Z]+)\$?(\d+)/gi, (_m, colL, rowN) => {
    const val = lookup.get(`${colL.toUpperCase()}${rowN}`);
    if (typeof val === 'number') return String(val);
    if (typeof val === 'boolean') return val ? '1' : '0';
    if (typeof val === 'string') {
      const num = Number(val.trim());
      if (val.trim() !== '' && Number.isFinite(num)) return String(num);
      return `"${val.replace(/"/g, '')}"`;
    }
    return '0';
  });

  // Safe arithmetic evaluation (only digits, operators, decimals, parentheses, spaces)
  if (/^[0-9+\-*/().\s]+$/.test(substituted)) {
    try {
      const fn = new Function(`"use strict"; return (${substituted});`) as () => unknown;
      const res = fn();
      if (typeof res === 'number' && Number.isFinite(res)) {
        return Number(res.toFixed(4));
      }
      return 0;
    } catch {
      return 0;
    }
  }

  // Simple string concatenation with &
  if (substituted.includes('&')) {
    return substituted
      .split('&')
      .map((part) => part.trim().replace(/^"(.*)"$/, '$1'))
      .join('');
  }

  return substituted.replace(/^"(.*)"$/, '$1');
}

function evaluateCondition(
  condRaw: string,
  lookup: Map<string, CellValue>,
  allSheets: ReadonlyArray<SheetSchema> | undefined,
  depth: number,
): boolean {
  const ops = ['>=', '<=', '<>', '!=', '=', '>', '<'] as const;
  for (const op of ops) {
    const idx = condRaw.indexOf(op);
    if (idx > 0) {
      const left = evaluateExpression(condRaw.slice(0, idx), lookup, allSheets, depth + 1);
      const right = evaluateExpression(condRaw.slice(idx + op.length), lookup, allSheets, depth + 1);
      const lStr = String(left ?? '').trim().toLowerCase();
      const rStr = String(right ?? '').trim().toLowerCase();
      const lNum = toNumeric(left);
      const rNum = toNumeric(right);

      switch (op) {
        case '=':
          return lStr === rStr;
        case '<>':
        case '!=':
          return lStr !== rStr;
        case '>=':
          return lNum >= rNum;
        case '<=':
          return lNum <= rNum;
        case '>':
          return lNum > rNum;
        case '<':
          return lNum < rNum;
      }
    }
  }
  const val = evaluateExpression(condRaw, lookup, allSheets, depth + 1);
  return Boolean(val);
}

/**
 * Rewrites row-relative formula references when adding or duplicating rows
 * e.g. "=C7*D7" moved to row 11 becomes "=C11*D11".
 */
export function adaptRowFormula(formulaTemplate: string, targetRowIndex: number): string {
  const trimmed = formulaTemplate.trim();
  const normalized = trimmed.startsWith('=') ? trimmed : `=${trimmed}`;
  // Replace bare row numbers in cell refs without $ anchor on the row
  return normalized.replace(/(\$?[A-Z]+)(\d+)/gi, (full, colPart, _rowDigits, offset, source) => {
    // Check if the character right before rowDigits was '$' (absolute row)
    if (full.includes('$') && source[offset + colPart.length - 1] === '$') {
      return full;
    }
    return `${colPart}${targetRowIndex}`;
  });
}

/**
 * Re-evaluates all formula cells across a single sheet (two passes to resolve row formulas before totals).
 */
export function evaluateSheetFormulas(
  sheet: SheetSchema,
  allSheets?: ReadonlyArray<SheetSchema>,
): SheetSchema {
  let current: SheetSchema = {
    ...sheet,
    headerFields: sheet.headerFields.map((f) => ({ ...f })),
    rows: sheet.rows.map((r) => ({
      ...r,
      cells: { ...r.cells },
      formulas: r.formulas ? { ...r.formulas } : undefined,
    })),
  };

  for (let pass = 0; pass < 2; pass += 1) {
    const lookup = buildCellLookup(current);

    for (const field of current.headerFields) {
      if (field.formula) {
        field.value = evaluateExpression(field.formula, lookup, allSheets);
      }
    }

    for (const row of current.rows) {
      if (row.kind === 'section' || !row.formulas) continue;
      for (const [colKey, formula] of Object.entries(row.formulas)) {
        if (!formula) continue;
        const val = evaluateExpression(formula, lookup, allSheets);
        row.cells[colKey] = val;
        const col = current.columns.find((c) => c.key === colKey);
        if (col) {
          lookup.set(`${colIndexToLetter(col.colIndex)}${row.originalRowIndex}`, val);
        }
      }
    }
  }

  return current;
}

export function evaluateWorkbookFormulas(sheets: ReadonlyArray<SheetSchema>): SheetSchema[] {
  let next = sheets.map((s) => evaluateSheetFormulas(s, sheets));
  next = next.map((s) => evaluateSheetFormulas(s, next));
  return next;
}

/**
 * Renumbers originalRowIndex sequentially from tableHeaderRowIndex + 1 and adapts row formulas
 * when rows are added/deleted/reordered, also shifting aggregate SUM/AVERAGE ranges in total rows.
 */
export function normalizeSheetRowIndices(sheet: SheetSchema): SheetSchema {
  const startRow = sheet.tableHeaderRowIndex + 1;
  const dataRows = sheet.rows.filter((r) => r.kind !== 'total');
  const totalRows = sheet.rows.filter((r) => r.kind === 'total');

  const firstDataRowNum = startRow;
  const lastDataRowNum = startRow + Math.max(0, dataRows.length - 1);

  const reindexedData: SheetRow[] = dataRows.map((row, idx) => {
    const nextRowNum = startRow + idx;
    const nextFormulas = row.formulas ? { ...row.formulas } : undefined;
    if (nextFormulas) {
      for (const col of sheet.columns) {
        if (col.type === 'formula' && col.formulaTemplate) {
          nextFormulas[col.key] = adaptRowFormula(col.formulaTemplate, nextRowNum);
        } else if (nextFormulas[col.key]) {
          nextFormulas[col.key] = adaptRowFormula(nextFormulas[col.key], nextRowNum);
        }
      }
    }
    return {
      ...row,
      originalRowIndex: nextRowNum,
      formulas: nextFormulas,
    };
  });

  const reindexedTotals: SheetRow[] = totalRows.map((row, idx) => {
    const nextRowNum = startRow + dataRows.length + idx;
    const nextFormulas = row.formulas ? { ...row.formulas } : undefined;
    if (nextFormulas) {
      for (const [key, f] of Object.entries(nextFormulas)) {
        // Update column range references like SUM(E7:E12) to match current data bounds
        nextFormulas[key] = f.replace(
          /(\$?[A-Z]+)\$?\d+\s*:\s*(\$?[A-Z]+)\$?\d+/gi,
          (_m, c1, c2) => {
            if (dataRows.length === 0) return `${c1}${startRow}:${c2}${startRow}`;
            return `${c1}${firstDataRowNum}:${c2}${lastDataRowNum}`;
          },
        );
      }
    }
    return {
      ...row,
      originalRowIndex: nextRowNum,
      formulas: nextFormulas,
    };
  });

  return evaluateSheetFormulas({
    ...sheet,
    rows: [...reindexedData, ...reindexedTotals],
  });
}
