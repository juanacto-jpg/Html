import { Plus, Trash2 } from 'lucide-react';
import type { CellValue, SheetSchema } from '../types/workbook';
import { formatCellForDisplay } from '../utils/exportPdf';

interface SpreadsheetGridViewProps {
  sheet: SheetSchema;
  onHeaderFieldChange: (fieldId: string, value: CellValue) => void;
  onCellChange: (rowId: string, colKey: string, value: CellValue) => void;
  onAddRow: () => void;
  onDeleteRow: (rowId: string) => void;
}

export function SpreadsheetGridView({
  sheet,
  onHeaderFieldChange,
  onCellChange,
  onAddRow,
  onDeleteRow,
}: SpreadsheetGridViewProps) {
  return (
    <div className="space-y-4">
      {/* Header Metadata Table */}
      {sheet.headerFields.length > 0 && (
        <div className="rounded-xl border border-slate-200 bg-white p-4 dark:border-slate-800 dark:bg-slate-900">
          <div className="grid grid-cols-1 gap-3 sm:grid-cols-2 lg:grid-cols-4">
            {sheet.headerFields.map((field) => (
              <div key={field.id} className="min-w-0 space-y-1">
                <label
                  htmlFor={`grid-hf-${field.id}`}
                  className="block text-xs font-semibold text-slate-600 dark:text-slate-400"
                >
                  {field.label}
                </label>
                {field.type === 'select' && field.options.length > 0 ? (
                  <select
                    id={`grid-hf-${field.id}`}
                    value={String(field.value ?? '')}
                    onChange={(e) => onHeaderFieldChange(field.id, e.target.value)}
                    className="min-h-[36px] w-full min-w-0 rounded-md border border-slate-300 bg-white px-2.5 py-1 text-xs text-slate-900 focus:border-emerald-700 focus:outline-none dark:border-slate-700 dark:bg-slate-800 dark:text-slate-100"
                  >
                    <option value="">Seleccionar…</option>
                    {field.options.map((opt) => (
                      <option key={opt} value={opt}>
                        {opt}
                      </option>
                    ))}
                  </select>
                ) : (
                  <input
                    id={`grid-hf-${field.id}`}
                    type={field.type === 'date' ? 'date' : 'text'}
                    value={field.value === null || field.value === undefined ? '' : String(field.value)}
                    onChange={(e) => onHeaderFieldChange(field.id, e.target.value)}
                    className="min-h-[36px] w-full min-w-0 rounded-md border border-slate-300 bg-white px-2.5 py-1 text-xs text-slate-900 focus:border-emerald-700 focus:outline-none dark:border-slate-700 dark:bg-slate-800 dark:text-slate-100"
                  />
                )}
              </div>
            ))}
          </div>
        </div>
      )}

      {/* Spreadsheet Table */}
      <div className="overflow-hidden rounded-xl border border-slate-200 bg-white dark:border-slate-800 dark:bg-slate-900">
        <div className="flex items-center justify-between border-b border-slate-200 px-4 py-2.5 dark:border-slate-800">
          <span className="text-xs font-medium text-slate-600 dark:text-slate-400">
            Vista tabular fiel a la estructura de Excel
          </span>
          <button
            type="button"
            onClick={onAddRow}
            className="inline-flex min-h-[34px] items-center gap-1 rounded-md bg-emerald-700 px-3 py-1 text-xs font-semibold text-white hover:bg-emerald-800 whitespace-nowrap dark:bg-emerald-600 dark:hover:bg-emerald-500"
          >
            <Plus className="h-3.5 w-3.5" />
            <span>Nueva fila</span>
          </button>
        </div>

        <div className="overflow-x-auto">
          <table className="w-full border-collapse text-left text-xs">
            <thead>
              <tr className="border-b border-slate-200 bg-slate-100/80 text-slate-500 dark:border-slate-800 dark:bg-slate-800/70 dark:text-slate-400">
                <th className="w-12 border-r border-slate-200 px-2 py-1.5 text-center font-mono font-medium dark:border-slate-800">
                  #
                </th>
                {sheet.columns.map((col) => (
                  <th
                    key={col.id}
                    className="border-r border-slate-200 px-3 py-1.5 text-center font-mono font-medium dark:border-slate-800"
                  >
                    {col.colLetter}
                  </th>
                ))}
                <th className="w-10 px-2 py-1.5" />
              </tr>
              <tr className="border-b border-slate-200 bg-emerald-800 text-white dark:border-slate-800 dark:bg-emerald-900">
                <th className="border-r border-emerald-700 px-2 py-2 text-center font-mono text-emerald-200">
                  {sheet.tableHeaderRowIndex}
                </th>
                {sheet.columns.map((col) => {
                  const isWideText = col.type === 'text' || col.type === 'textarea';
                  return (
                    <th
                      key={col.id}
                      className={`${isWideText ? 'min-w-[210px]' : 'min-w-[120px]'} border-r border-emerald-700 px-3 py-2 font-semibold ${
                        col.align === 'right'
                          ? 'text-right'
                          : col.align === 'center'
                            ? 'text-center'
                            : 'text-left'
                      }`}
                    >
                      {col.label}
                    </th>
                  );
                })}
                <th className="px-2 py-2 text-center font-normal text-emerald-200">Acc.</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-200 dark:divide-slate-800">
              {sheet.rows.map((row) => {
                if (row.kind === 'section') {
                  return (
                    <tr
                      key={row.id}
                      className="bg-slate-100 font-semibold text-slate-900 dark:bg-slate-800/90 dark:text-slate-100"
                    >
                      <td className="border-r border-slate-200 px-2 py-2 text-center font-mono text-slate-500 tabular-nums dark:border-slate-700 dark:text-slate-400">
                        {row.originalRowIndex}
                      </td>
                      <td
                        colSpan={sheet.columns.length + 1}
                        className="px-3 py-2 text-xs font-semibold"
                      >
                        {row.sectionTitle}
                      </td>
                    </tr>
                  );
                }

                const isTotal = row.kind === 'total';
                return (
                  <tr
                    key={row.id}
                    className={
                      isTotal
                        ? 'bg-slate-50 font-semibold text-slate-900 dark:bg-slate-800/50 dark:text-slate-100'
                        : 'hover:bg-slate-50/80 dark:hover:bg-slate-800/30'
                    }
                  >
                    <td className="border-r border-slate-200 px-2 py-2 text-center font-mono text-slate-400 tabular-nums dark:border-slate-800">
                      {row.originalRowIndex}
                    </td>
                    {sheet.columns.map((col) => {
                      const val = row.cells[col.key] ?? null;
                      const formula = row.formulas?.[col.key];

                      if (isTotal || col.type === 'formula' || formula) {
                        return (
                          <td
                            key={col.id}
                            title={formula ? `Fórmula: ${formula}` : undefined}
                            className={`border-r border-slate-200 px-3 py-2 font-mono tabular-nums dark:border-slate-800 ${
                              col.align === 'right'
                                ? 'text-right'
                                : col.align === 'center'
                                  ? 'text-center'
                                  : 'text-left'
                            }`}
                          >
                            {formatCellForDisplay(val, col)}
                          </td>
                        );
                      }

                      if (col.type === 'select' && col.options.length > 0) {
                        const strVal = val === null || val === undefined ? '' : String(val);
                        return (
                          <td
                            key={col.id}
                            className="border-r border-slate-200 p-1 dark:border-slate-800"
                          >
                            <select
                              aria-label={`${col.label} fila ${row.originalRowIndex}`}
                              value={strVal}
                              onChange={(e) => onCellChange(row.id, col.key, e.target.value)}
                              className="min-h-[34px] w-full rounded border border-transparent bg-transparent px-2 py-1 text-xs text-slate-900 focus:border-emerald-600 focus:bg-white focus:outline-none dark:text-slate-100 dark:focus:bg-slate-800"
                            >
                              <option value="">—</option>
                              {col.options.map((opt) => (
                                <option key={opt} value={opt}>
                                  {opt}
                                </option>
                              ))}
                              {strVal && !col.options.includes(strVal) && (
                                <option value={strVal}>{strVal}</option>
                              )}
                            </select>
                          </td>
                        );
                      }

                      return (
                        <td
                          key={col.id}
                          className="border-r border-slate-200 p-1 dark:border-slate-800"
                        >
                          <input
                            aria-label={`${col.label} fila ${row.originalRowIndex}`}
                            type={
                              col.type === 'number' || col.type === 'currency' || col.type === 'percent'
                                ? 'number'
                                : col.type === 'date'
                                  ? 'date'
                                  : 'text'
                            }
                            step="any"
                            value={val === null || val === undefined ? '' : String(val)}
                            onChange={(e) => {
                              const raw = e.target.value;
                              if (
                                col.type === 'number' ||
                                col.type === 'currency' ||
                                col.type === 'percent'
                              ) {
                                onCellChange(row.id, col.key, raw === '' ? null : Number(raw));
                              } else {
                                onCellChange(row.id, col.key, raw);
                              }
                            }}
                            className={`min-h-[34px] w-full rounded border border-transparent bg-transparent px-2 py-1 text-xs text-slate-900 focus:border-emerald-600 focus:bg-white focus:outline-none dark:text-slate-100 dark:focus:bg-slate-800 ${
                              col.align === 'right'
                                ? 'text-right font-mono tabular-nums'
                                : col.align === 'center'
                                  ? 'text-center tabular-nums'
                                  : 'text-left'
                            }`}
                          />
                        </td>
                      );
                    })}
                    <td className="px-2 py-1 text-center">
                      {!isTotal && (
                        <button
                          type="button"
                          onClick={() => onDeleteRow(row.id)}
                          aria-label={`Eliminar fila ${row.originalRowIndex}`}
                          className="inline-flex h-7 w-7 items-center justify-center rounded text-slate-400 hover:bg-red-50 hover:text-red-700 dark:hover:bg-red-950/50 dark:hover:text-red-300"
                        >
                          <Trash2 className="h-3.5 w-3.5" />
                        </button>
                      )}
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
}
