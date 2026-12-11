import { useMemo, useState } from 'react';
import { Copy, Plus, Search, Trash2 } from 'lucide-react';
import type { CellValue, ColumnSchema, SheetRow, SheetSchema } from '../types/workbook';
import { formatCellForDisplay } from '../utils/exportPdf';

interface AppFormViewProps {
  sheet: SheetSchema;
  onHeaderFieldChange: (fieldId: string, value: CellValue) => void;
  onCellChange: (rowId: string, colKey: string, value: CellValue) => void;
  onAddRow: (afterRowId?: string) => void;
  onDuplicateRow: (rowId: string) => void;
  onDeleteRow: (rowId: string) => void;
}

function getOptionSemanticClasses(option: string, selected: boolean): string {
  if (!selected) {
    return 'border-slate-200 bg-white text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-300 dark:hover:bg-slate-700';
  }
  const lower = option.trim().toLowerCase();
  if (/^(cumple|aprobado|resuelto|en stock|sí|si|ok|completado)$/.test(lower)) {
    return 'border-emerald-700 bg-emerald-700 text-white dark:border-emerald-500 dark:bg-emerald-600';
  }
  if (/^(no cumple|rechazado|agotado|crítica|critico|crítico|alta)$/.test(lower)) {
    return 'border-red-700 bg-red-700 text-white dark:border-red-500 dark:bg-red-600';
  }
  if (/^(observación|observacion|pendiente|en proceso|bajo pedido|media|con observaciones)$/.test(lower)) {
    return 'border-amber-600 bg-amber-600 text-white dark:border-amber-500 dark:bg-amber-600';
  }
  return 'border-slate-900 bg-slate-900 text-white dark:border-slate-100 dark:bg-slate-100 dark:text-slate-900';
}

function FieldInputControl({
  id,
  label,
  type,
  value,
  options,
  formula,
  onChange,
}: {
  id: string;
  label: string;
  type: ColumnSchema['type'];
  value: CellValue;
  options: string[];
  formula?: string;
  onChange: (nextVal: CellValue) => void;
}) {
  if (type === 'formula') {
    return (
      <div className="flex min-h-[42px] items-center justify-between rounded-lg border border-slate-200 bg-slate-50 px-3 py-2 text-sm dark:border-slate-800 dark:bg-slate-800/60">
        <span className="font-mono font-semibold text-slate-900 tabular-nums dark:text-slate-100">
          {formatCellForDisplay(value, { type })}
        </span>
        {formula && (
          <span
            title={`Fórmula: ${formula}`}
            className="font-mono text-xs text-slate-400 dark:text-slate-500"
          >
            {formula}
          </span>
        )}
      </div>
    );
  }

  if (type === 'select' && options.length > 0) {
    const currentStr = value === null || value === undefined ? '' : String(value);
    const useSegmented = options.length <= 4 && options.every((opt) => opt.length <= 18);

    if (useSegmented) {
      return (
        <div
          role="group"
          aria-label={label}
          className="flex flex-wrap gap-1.5"
        >
          {options.map((opt) => {
            const isSelected = currentStr === opt;
            return (
              <button
                key={opt}
                type="button"
                aria-pressed={isSelected}
                onClick={() => onChange(isSelected ? '' : opt)}
                className={`min-h-[38px] rounded-lg border px-3 py-1.5 text-xs font-medium transition-colors whitespace-nowrap ${getOptionSemanticClasses(
                  opt,
                  isSelected,
                )}`}
              >
                {opt}
              </button>
            );
          })}
        </div>
      );
    }

    return (
      <select
        id={id}
        value={currentStr}
        onChange={(e) => onChange(e.target.value)}
        className="min-h-[42px] w-full rounded-lg border border-slate-300 bg-white px-3 py-2 text-sm text-slate-900 focus:border-emerald-700 focus:outline-none dark:border-slate-700 dark:bg-slate-800 dark:text-slate-100"
      >
        <option value="">Seleccionar opción…</option>
        {options.map((opt) => (
          <option key={opt} value={opt}>
            {opt}
          </option>
        ))}
        {currentStr && !options.includes(currentStr) && (
          <option value={currentStr}>{currentStr}</option>
        )}
      </select>
    );
  }

  if (type === 'boolean') {
    const checked =
      value === true ||
      String(value ?? '')
        .trim()
        .toLowerCase() === 'sí' ||
      String(value ?? '')
        .trim()
        .toLowerCase() === 'si' ||
      String(value ?? '')
        .trim()
        .toLowerCase() === 'true';

    return (
      <div className="flex min-h-[42px] items-center">
        <button
          id={id}
          type="button"
          role="switch"
          aria-checked={checked}
          onClick={() => onChange(!checked)}
          className={`inline-flex min-h-[38px] items-center gap-2 rounded-lg border px-3.5 py-1.5 text-xs font-medium transition-colors ${
            checked
              ? 'border-emerald-700 bg-emerald-700 text-white dark:border-emerald-500 dark:bg-emerald-600'
              : 'border-slate-300 bg-white text-slate-700 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-300'
          }`}
        >
          {checked ? 'Sí' : 'No'}
        </button>
      </div>
    );
  }

  if (type === 'textarea') {
    return (
      <textarea
        id={id}
        rows={2}
        value={value === null || value === undefined ? '' : String(value)}
        onChange={(e) => onChange(e.target.value)}
        placeholder="Escribir detalle…"
        className="w-full rounded-lg border border-slate-300 bg-white px-3 py-2 text-sm text-slate-900 placeholder:text-slate-400 focus:border-emerald-700 focus:outline-none dark:border-slate-700 dark:bg-slate-800 dark:text-slate-100 dark:placeholder:text-slate-500"
      />
    );
  }

  if (type === 'number' || type === 'currency' || type === 'percent') {
    const numVal =
      typeof value === 'number'
        ? value
        : value === null || value === undefined || value === ''
          ? ''
          : Number(value);
    return (
      <input
        id={id}
        type="number"
        step="any"
        value={Number.isNaN(numVal) ? '' : numVal}
        onChange={(e) => {
          const raw = e.target.value;
          onChange(raw === '' ? null : Number(raw));
        }}
        className="min-h-[42px] w-full rounded-lg border border-slate-300 bg-white px-3 py-2 font-mono text-sm text-slate-900 tabular-nums focus:border-emerald-700 focus:outline-none dark:border-slate-700 dark:bg-slate-800 dark:text-slate-100"
      />
    );
  }

  if (type === 'date') {
    return (
      <input
        id={id}
        type="date"
        value={value === null || value === undefined ? '' : String(value).slice(0, 10)}
        onChange={(e) => onChange(e.target.value)}
        className="min-h-[42px] w-full rounded-lg border border-slate-300 bg-white px-3 py-2 text-sm text-slate-900 tabular-nums focus:border-emerald-700 focus:outline-none dark:border-slate-700 dark:bg-slate-800 dark:text-slate-100"
      />
    );
  }

  return (
    <input
      id={id}
      type="text"
      value={value === null || value === undefined ? '' : String(value)}
      onChange={(e) => onChange(e.target.value)}
      className="min-h-[42px] w-full rounded-lg border border-slate-300 bg-white px-3 py-2 text-sm text-slate-900 focus:border-emerald-700 focus:outline-none dark:border-slate-700 dark:bg-slate-800 dark:text-slate-100"
    />
  );
}

export function AppFormView({
  sheet,
  onHeaderFieldChange,
  onCellChange,
  onAddRow,
  onDuplicateRow,
  onDeleteRow,
}: AppFormViewProps) {
  const [searchTerm, setSearchTerm] = useState('');
  const [optionFilter, setOptionFilter] = useState<string>('ALL');

  const primarySelectCol = useMemo(
    () => sheet.columns.find((c) => c.type === 'select' && c.options.length > 0),
    [sheet.columns],
  );

  const dataRows = useMemo(
    () => sheet.rows.filter((r) => r.kind === 'data'),
    [sheet.rows],
  );
  const totalRows = useMemo(
    () => sheet.rows.filter((r) => r.kind === 'total'),
    [sheet.rows],
  );

  // Group data rows by their preceding section divider row
  const groupedSections = useMemo(() => {
    const groups: { title: string | null; rows: { row: SheetRow; displayIdx: number }[] }[] = [];
    let currentGroup: { title: string | null; rows: { row: SheetRow; displayIdx: number }[] } = {
      title: null,
      rows: [],
    };
    let dataCounter = 0;

    const query = searchTerm.trim().toLowerCase();

    for (const row of sheet.rows) {
      if (row.kind === 'section') {
        if (currentGroup.rows.length > 0 || currentGroup.title !== null) {
          groups.push(currentGroup);
        }
        currentGroup = { title: row.sectionTitle ?? 'Sección', rows: [] };
        continue;
      }
      if (row.kind !== 'data') continue;
      dataCounter += 1;

      if (optionFilter !== 'ALL' && primarySelectCol) {
        const val = String(row.cells[primarySelectCol.key] ?? '');
        if (val !== optionFilter) continue;
      }

      if (query) {
        const haystack = sheet.columns
          .map((col) => String(row.cells[col.key] ?? ''))
          .join(' ')
          .toLowerCase();
        if (!haystack.includes(query)) continue;
      }

      currentGroup.rows.push({ row, displayIdx: dataCounter });
    }

    if (currentGroup.rows.length > 0 || (currentGroup.title !== null && !query && optionFilter === 'ALL')) {
      groups.push(currentGroup);
    }
    return groups;
  }, [sheet.rows, sheet.columns, searchTerm, optionFilter, primarySelectCol]);

  // Option distribution counts for primary select column
  const optionBreakdown = useMemo(() => {
    if (!primarySelectCol) return [];
    return primarySelectCol.options.map((opt) => ({
      option: opt,
      count: dataRows.filter((r) => String(r.cells[primarySelectCol.key] ?? '') === opt).length,
    }));
  }, [primarySelectCol, dataRows]);

  return (
    <div className="space-y-6">
      {/* Metadata Header Fields */}
      {sheet.headerFields.length > 0 && (
        <section className="rounded-xl border border-slate-200 bg-white p-5 dark:border-slate-800 dark:bg-slate-900">
          <h2 className="font-display text-sm font-semibold text-slate-900 dark:text-slate-100">
            Datos generales de la planilla
          </h2>
          <div className="mt-4 grid grid-cols-1 gap-4 sm:grid-cols-2 xl:grid-cols-4">
            {sheet.headerFields.map((field) => (
              <div key={field.id} className="space-y-1.5">
                <label
                  htmlFor={`hf-${field.id}`}
                  className="block text-xs font-medium text-slate-600 dark:text-slate-400"
                >
                  {field.label}
                </label>
                <FieldInputControl
                  id={`hf-${field.id}`}
                  label={field.label}
                  type={field.type}
                  value={field.value}
                  options={field.options}
                  formula={field.formula}
                  onChange={(next) => onHeaderFieldChange(field.id, next)}
                />
              </div>
            ))}
          </div>
        </section>
      )}

      {/* Live Summary Strip */}
      {(optionBreakdown.length > 0 || totalRows.length > 0) && (
        <section className="flex flex-wrap items-center justify-between gap-4 rounded-xl border border-slate-200 bg-white px-5 py-3.5 text-xs text-slate-600 tabular-nums dark:border-slate-800 dark:bg-slate-900 dark:text-slate-400">
          <div className="flex flex-wrap items-center gap-x-4 gap-y-1">
            <span>
              Total registros:{' '}
              <strong className="font-semibold text-slate-900 dark:text-slate-100">
                {dataRows.length}
              </strong>
            </span>
            {optionBreakdown.map((item) => (
              <span key={item.option} className="flex items-center gap-1">
                <span aria-hidden="true" className="text-slate-300 dark:text-slate-700">
                  ·
                </span>
                <span>{item.option}:</span>
                <strong className="font-semibold text-slate-900 dark:text-slate-100">
                  {item.count}
                </strong>
              </span>
            ))}
          </div>

          {totalRows.length > 0 && (
            <div className="flex flex-wrap items-center gap-x-4 gap-y-1">
              {sheet.columns.map((col) => {
                const totalCell = totalRows[0]?.cells[col.key];
                if (
                  totalCell === null ||
                  totalCell === undefined ||
                  String(totalCell).trim() === '' ||
                  col.colIndex === sheet.columns[0]?.colIndex
                ) {
                  return null;
                }
                return (
                  <span key={col.id}>
                    {col.label}:{' '}
                    <strong className="font-mono font-semibold text-emerald-700 dark:text-emerald-400">
                      {formatCellForDisplay(totalCell, col)}
                    </strong>
                  </span>
                );
              })}
            </div>
          )}
        </section>
      )}

      {/* Filter & Add Record Toolbar */}
      <div className="flex flex-col gap-3 sm:flex-row sm:items-center sm:justify-between">
        <div className="flex flex-1 flex-col gap-2.5 sm:flex-row sm:items-center">
          <div className="relative flex-1 sm:max-w-xs">
            <Search className="pointer-events-none absolute top-1/2 left-3 h-4 w-4 -translate-y-1/2 text-slate-400" />
            <input
              type="search"
              aria-label="Buscar registros en la hoja"
              value={searchTerm}
              onChange={(e) => setSearchTerm(e.target.value)}
              placeholder="Buscar registros…"
              className="min-h-[40px] w-full rounded-lg border border-slate-300 bg-white pr-3 pl-9 text-sm text-slate-900 placeholder:text-slate-400 focus:border-emerald-700 focus:outline-none dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100"
            />
          </div>

          {primarySelectCol && (
            <div className="flex items-center gap-2">
              <label
                htmlFor="filter-primary-option"
                className="text-xs font-medium text-slate-600 whitespace-nowrap dark:text-slate-400"
              >
                {primarySelectCol.label}:
              </label>
              <select
                id="filter-primary-option"
                value={optionFilter}
                onChange={(e) => setOptionFilter(e.target.value)}
                className="min-h-[40px] rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-sm text-slate-900 focus:border-emerald-700 focus:outline-none dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100"
              >
                <option value="ALL">Todas ({dataRows.length})</option>
                {primarySelectCol.options.map((opt) => (
                  <option key={opt} value={opt}>
                    {opt}
                  </option>
                ))}
              </select>
            </div>
          )}
        </div>

        <button
          type="button"
          data-testid="add-record-btn"
          onClick={() => onAddRow()}
          className="inline-flex min-h-[40px] items-center justify-center gap-1.5 rounded-lg bg-emerald-700 px-4 py-2 text-xs font-semibold text-white transition-colors hover:bg-emerald-800 whitespace-nowrap shrink-0 dark:bg-emerald-600 dark:hover:bg-emerald-500"
        >
          <Plus className="h-4 w-4 shrink-0" />
          <span>Agregar registro</span>
        </button>
      </div>

      {/* Sectioned Records */}
      {groupedSections.length === 0 ? (
        <div className="rounded-xl border border-dashed border-slate-300 bg-white px-6 py-12 text-center dark:border-slate-700 dark:bg-slate-900">
          <p className="text-sm font-medium text-slate-700 dark:text-slate-300">
            {dataRows.length === 0
              ? 'Esta hoja no tiene registros todavía.'
              : 'No se encontraron registros con el filtro actual.'}
          </p>
          <button
            type="button"
            onClick={() => {
              if (dataRows.length === 0) {
                onAddRow();
              } else {
                setSearchTerm('');
                setOptionFilter('ALL');
              }
            }}
            className="mt-4 inline-flex min-h-[40px] items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-4 py-2 text-xs font-medium text-slate-800 hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-100"
          >
            {dataRows.length === 0 ? 'Agregar primer registro' : 'Limpiar filtros'}
          </button>
        </div>
      ) : (
        <div className="space-y-8">
          {groupedSections.map((group, gIdx) => (
            <section key={`${group.title ?? 'main'}-${gIdx}`} className="space-y-3">
              {group.title && (
                <div className="flex items-center justify-between border-b border-slate-200 pb-2 dark:border-slate-800">
                  <h3 className="font-display text-base font-semibold text-slate-900 dark:text-slate-100">
                    {group.title}
                  </h3>
                  <span className="font-mono text-xs text-slate-500 tabular-nums dark:text-slate-400">
                    {group.rows.length} {group.rows.length === 1 ? 'ítem' : 'ítems'}
                  </span>
                </div>
              )}

              <div className="space-y-3">
                {group.rows.map(({ row, displayIdx }) => (
                  <article
                    key={row.id}
                    data-testid={`app-record-${displayIdx}`}
                    className="rounded-xl border border-slate-200 bg-white p-4 sm:p-5 dark:border-slate-800 dark:bg-slate-900"
                  >
                    <div className="mb-3.5 flex items-center justify-between border-b border-slate-100 pb-2.5 dark:border-slate-800">
                      <span className="font-mono text-xs font-semibold text-slate-500 tabular-nums dark:text-slate-400">
                        Registro #{displayIdx} · Fila {row.originalRowIndex}
                      </span>
                      <div className="flex items-center gap-1.5">
                        <button
                          type="button"
                          onClick={() => onDuplicateRow(row.id)}
                          aria-label={`Duplicar registro ${displayIdx}`}
                          title="Duplicar registro"
                          className="inline-flex h-8 w-8 items-center justify-center rounded-md text-slate-500 transition-colors hover:bg-slate-100 hover:text-slate-900 dark:text-slate-400 dark:hover:bg-slate-800 dark:hover:text-slate-100"
                        >
                          <Copy className="h-3.5 w-3.5" />
                        </button>
                        <button
                          type="button"
                          onClick={() => onDeleteRow(row.id)}
                          aria-label={`Eliminar registro ${displayIdx}`}
                          title="Eliminar registro"
                          className="inline-flex h-8 w-8 items-center justify-center rounded-md text-slate-500 transition-colors hover:bg-red-50 hover:text-red-700 dark:text-slate-400 dark:hover:bg-red-950/50 dark:hover:text-red-300"
                        >
                          <Trash2 className="h-3.5 w-3.5" />
                        </button>
                      </div>
                    </div>

                    <div className="grid grid-cols-1 gap-4 md:grid-cols-2 xl:grid-cols-3">
                      {sheet.columns.map((col) => {
                        const isWide =
                          col.type === 'textarea' ||
                          (col.type === 'select' && col.options.length <= 4) ||
                          col.label.toLowerCase().includes('descrip') ||
                          col.label.toLowerCase().includes('punto');
                        return (
                          <div
                            key={col.id}
                            className={`space-y-1.5 ${isWide ? 'md:col-span-2 xl:col-span-2' : ''}`}
                          >
                            <label
                              htmlFor={`${row.id}-${col.key}`}
                              className="block text-xs font-medium text-slate-600 dark:text-slate-400"
                            >
                              {col.label}
                            </label>
                            <FieldInputControl
                              id={`${row.id}-${col.key}`}
                              label={`${col.label} (registro ${displayIdx})`}
                              type={col.type}
                              value={row.cells[col.key] ?? null}
                              options={col.options}
                              formula={row.formulas?.[col.key] ?? col.formulaTemplate}
                              onChange={(nextVal) => onCellChange(row.id, col.key, nextVal)}
                            />
                          </div>
                        );
                      })}
                    </div>
                  </article>
                ))}
              </div>
            </section>
          ))}
        </div>
      )}

      {/* Totals Summary Table */}
      {totalRows.length > 0 && (
        <section className="rounded-xl border border-slate-200 bg-slate-50 p-4 dark:border-slate-800 dark:bg-slate-900/70">
          <h3 className="font-display text-xs font-semibold text-slate-600 dark:text-slate-400">
            Totales y resúmenes de la hoja
          </h3>
          <div className="mt-3 space-y-2">
            {totalRows.map((tRow) => (
              <div
                key={tRow.id}
                className="grid grid-cols-2 gap-3 rounded-lg border border-slate-200 bg-white px-4 py-3 sm:grid-cols-3 lg:grid-cols-6 dark:border-slate-800 dark:bg-slate-900"
              >
                {sheet.columns.map((col) => {
                  const val = tRow.cells[col.key];
                  if (val === null || val === undefined || String(val).trim() === '') return null;
                  return (
                    <div key={col.id}>
                      <p className="text-xs text-slate-500 dark:text-slate-400">{col.label}</p>
                      <p className="mt-0.5 font-mono text-sm font-semibold text-slate-900 tabular-nums dark:text-slate-100">
                        {formatCellForDisplay(val, col)}
                      </p>
                    </div>
                  );
                })}
              </div>
            ))}
          </div>
        </section>
      )}
    </div>
  );
}
