import { useState } from 'react';
import { ArrowDown, ArrowUp, Plus, X } from 'lucide-react';
import type { ColumnSchema, FieldType, SheetSchema } from '../types/workbook';

interface StructureOptionsViewProps {
  sheet: SheetSchema;
  onUpdateColumn: (colId: string, updater: (col: ColumnSchema) => ColumnSchema) => void;
  onAddColumn: (label: string, type: FieldType, options: string[]) => void;
  onRenameSection: (rowId: string, nextTitle: string) => void;
}

const FIELD_TYPE_LABELS: { value: FieldType; label: string }[] = [
  { value: 'text', label: 'Texto corto' },
  { value: 'textarea', label: 'Texto largo / Comentario' },
  { value: 'select', label: 'Lista de opciones (Dropdown)' },
  { value: 'boolean', label: 'Interruptor Sí / No' },
  { value: 'number', label: 'Número' },
  { value: 'currency', label: 'Moneda ($)' },
  { value: 'percent', label: 'Porcentaje (%)' },
  { value: 'date', label: 'Fecha' },
  { value: 'formula', label: 'Fórmula calculada' },
];

const SOURCE_LABELS: Record<NonNullable<ColumnSchema['optionSource']>, string> = {
  'excel-dv': 'Validación de datos Excel',
  inferred: 'Detectado en celdas',
  manual: 'Configurado en la app',
};

export function StructureOptionsView({
  sheet,
  onUpdateColumn,
  onAddColumn,
  onRenameSection,
}: StructureOptionsViewProps) {
  const [newOptionsByCol, setNewOptionsByCol] = useState<Record<string, string>>({});
  const [newColLabel, setNewColLabel] = useState('');
  const [newColType, setNewColType] = useState<FieldType>('select');
  const [newColOptionsText, setNewColOptionsText] = useState('');

  const sectionRows = sheet.rows.filter((r) => r.kind === 'section');

  function handleAddOptionToCol(col: ColumnSchema) {
    const raw = (newOptionsByCol[col.id] ?? '').trim();
    if (!raw) return;
    if (col.options.includes(raw)) {
      setNewOptionsByCol((prev) => ({ ...prev, [col.id]: '' }));
      return;
    }
    onUpdateColumn(col.id, (c) => ({
      ...c,
      type: 'select',
      options: [...c.options, raw],
      optionSource: c.optionSource ?? 'manual',
    }));
    setNewOptionsByCol((prev) => ({ ...prev, [col.id]: '' }));
  }

  function handleRemoveOption(col: ColumnSchema, optIndex: number) {
    onUpdateColumn(col.id, (c) => ({
      ...c,
      options: c.options.filter((_, i) => i !== optIndex),
    }));
  }

  function handleMoveOption(col: ColumnSchema, optIndex: number, dir: -1 | 1) {
    const targetIdx = optIndex + dir;
    if (targetIdx < 0 || targetIdx >= col.options.length) return;
    onUpdateColumn(col.id, (c) => {
      const next = [...c.options];
      const [item] = next.splice(optIndex, 1);
      next.splice(targetIdx, 0, item);
      return { ...c, options: next };
    });
  }

  function handleCreateColumn() {
    const clean = newColLabel.trim();
    if (!clean) return;
    const parsedOptions =
      newColType === 'select'
        ? newColOptionsText
            .split(/[,;\n]/)
            .map((s) => s.trim())
            .filter(Boolean)
        : [];
    onAddColumn(clean, newColType, Array.from(new Set(parsedOptions)));
    setNewColLabel('');
    setNewColOptionsText('');
  }

  return (
    <div className="space-y-8">
      {/* Columns & Options Schema */}
      <section className="space-y-4">
        <div className="flex flex-col gap-1 sm:flex-row sm:items-baseline sm:justify-between">
          <h2 className="font-display text-base font-semibold text-slate-900 dark:text-slate-100">
            Columnas y listas de opciones de «{sheet.name}»
          </h2>
          <p className="text-xs text-slate-500 dark:text-slate-400">
            Los cambios se reflejan en la app y en las validaciones del Excel exportado
          </p>
        </div>

        <div className="space-y-3">
          {sheet.columns.map((col) => (
            <div
              key={col.id}
              data-testid={`structure-col-${col.label}`}
              className="rounded-xl border border-slate-200 bg-white p-4 dark:border-slate-800 dark:bg-slate-900"
            >
              <div className="flex flex-col gap-4 lg:flex-row lg:items-start lg:justify-between">
                <div className="grid flex-1 grid-cols-1 gap-3 sm:grid-cols-2">
                  <div>
                    <label
                      htmlFor={`col-label-${col.id}`}
                      className="mb-1 block text-xs font-medium text-slate-600 dark:text-slate-400"
                    >
                      Nombre del campo (Columna {col.colLetter})
                    </label>
                    <input
                      id={`col-label-${col.id}`}
                      type="text"
                      value={col.label}
                      onChange={(e) =>
                        onUpdateColumn(col.id, (c) => ({ ...c, label: e.target.value }))
                      }
                      className="min-h-[38px] w-full rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-sm font-medium text-slate-900 focus:border-emerald-700 focus:outline-none dark:border-slate-700 dark:bg-slate-800 dark:text-slate-100"
                    />
                  </div>

                  <div>
                    <label
                      htmlFor={`col-type-${col.id}`}
                      className="mb-1 block text-xs font-medium text-slate-600 dark:text-slate-400"
                    >
                      Tipo de campo en la app
                      {col.optionSource ? ` · ${SOURCE_LABELS[col.optionSource]}` : ''}
                    </label>
                    <select
                      id={`col-type-${col.id}`}
                      value={col.type}
                      onChange={(e) => {
                        const nextType = e.target.value as FieldType;
                        onUpdateColumn(col.id, (c) => ({
                          ...c,
                          type: nextType,
                          align:
                            nextType === 'number' ||
                            nextType === 'currency' ||
                            nextType === 'percent' ||
                            nextType === 'formula'
                              ? 'right'
                              : nextType === 'date' || nextType === 'boolean'
                                ? 'center'
                                : 'left',
                        }));
                      }}
                      className="min-h-[38px] w-full rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-sm text-slate-900 focus:border-emerald-700 focus:outline-none dark:border-slate-700 dark:bg-slate-800 dark:text-slate-100"
                    >
                      {FIELD_TYPE_LABELS.map((t) => (
                        <option key={t.value} value={t.value}>
                          {t.label}
                        </option>
                      ))}
                    </select>
                  </div>
                </div>
              </div>

              {col.type === 'select' && (
                <div className="mt-4 border-t border-slate-100 pt-3.5 dark:border-slate-800">
                  <p className="text-xs font-medium text-slate-600 dark:text-slate-400">
                    Opciones del selector ({col.options.length})
                  </p>

                  {col.options.length > 0 && (
                    <div className="mt-2 divide-y divide-slate-100 rounded-lg border border-slate-200 dark:divide-slate-800 dark:border-slate-800">
                      {col.options.map((opt, idx) => (
                        <div
                          key={`${opt}-${idx}`}
                          className="flex items-center justify-between gap-2 px-3 py-1.5 text-xs"
                        >
                          <span className="font-medium text-slate-800 dark:text-slate-200">
                            {idx + 1}. {opt}
                          </span>
                          <div className="flex items-center gap-1">
                            <button
                              type="button"
                              disabled={idx === 0}
                              onClick={() => handleMoveOption(col, idx, -1)}
                              aria-label={`Subir opción ${opt}`}
                              className="inline-flex h-7 w-7 items-center justify-center rounded text-slate-500 hover:bg-slate-100 disabled:opacity-30 dark:hover:bg-slate-800"
                            >
                              <ArrowUp className="h-3.5 w-3.5" />
                            </button>
                            <button
                              type="button"
                              disabled={idx === col.options.length - 1}
                              onClick={() => handleMoveOption(col, idx, 1)}
                              aria-label={`Bajar opción ${opt}`}
                              className="inline-flex h-7 w-7 items-center justify-center rounded text-slate-500 hover:bg-slate-100 disabled:opacity-30 dark:hover:bg-slate-800"
                            >
                              <ArrowDown className="h-3.5 w-3.5" />
                            </button>
                            <button
                              type="button"
                              onClick={() => handleRemoveOption(col, idx)}
                              aria-label={`Quitar opción ${opt}`}
                              className="inline-flex h-7 w-7 items-center justify-center rounded text-slate-500 hover:bg-red-50 hover:text-red-700 dark:hover:bg-red-950/50 dark:hover:text-red-300"
                            >
                              <X className="h-3.5 w-3.5" />
                            </button>
                          </div>
                        </div>
                      ))}
                    </div>
                  )}

                  <div className="mt-2.5 flex items-center gap-2">
                    <input
                      type="text"
                      aria-label={`Nueva opción para ${col.label}`}
                      value={newOptionsByCol[col.id] ?? ''}
                      onChange={(e) =>
                        setNewOptionsByCol((prev) => ({ ...prev, [col.id]: e.target.value }))
                      }
                      onKeyDown={(e) => {
                        if (e.key === 'Enter') {
                          e.preventDefault();
                          handleAddOptionToCol(col);
                        }
                      }}
                      placeholder="Escribir nueva opción…"
                      className="min-h-[36px] flex-1 rounded-lg border border-slate-300 bg-white px-3 py-1 text-xs text-slate-900 focus:border-emerald-700 focus:outline-none dark:border-slate-700 dark:bg-slate-800 dark:text-slate-100"
                    />
                    <button
                      type="button"
                      onClick={() => handleAddOptionToCol(col)}
                      className="inline-flex min-h-[36px] items-center gap-1 rounded-lg border border-slate-300 bg-white px-3 py-1 text-xs font-medium text-slate-800 hover:bg-slate-50 whitespace-nowrap dark:border-slate-700 dark:bg-slate-800 dark:text-slate-100 dark:hover:bg-slate-700"
                    >
                      <Plus className="h-3.5 w-3.5" />
                      Agregar opción
                    </button>
                  </div>
                </div>
              )}
            </div>
          ))}
        </div>
      </section>

      {/* Sections Editor */}
      {sectionRows.length > 0 && (
        <section className="space-y-3 border-t border-slate-200 pt-6 dark:border-slate-800">
          <h2 className="font-display text-base font-semibold text-slate-900 dark:text-slate-100">
            Secciones detectadas en la planilla ({sectionRows.length})
          </h2>
          <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
            {sectionRows.map((sec, idx) => (
              <div
                key={sec.id}
                className="rounded-lg border border-slate-200 bg-white p-3 dark:border-slate-800 dark:bg-slate-900"
              >
                <label
                  htmlFor={`sec-${sec.id}`}
                  className="mb-1 block text-xs font-medium text-slate-500 dark:text-slate-400"
                >
                  Sección {idx + 1} (Fila {sec.originalRowIndex})
                </label>
                <input
                  id={`sec-${sec.id}`}
                  type="text"
                  value={sec.sectionTitle ?? ''}
                  onChange={(e) => onRenameSection(sec.id, e.target.value)}
                  className="min-h-[38px] w-full rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-sm text-slate-900 focus:border-emerald-700 focus:outline-none dark:border-slate-700 dark:bg-slate-800 dark:text-slate-100"
                />
              </div>
            ))}
          </div>
        </section>
      )}

      {/* Add New Column */}
      <section className="rounded-xl border border-slate-200 bg-white p-5 dark:border-slate-800 dark:bg-slate-900">
        <h2 className="font-display text-sm font-semibold text-slate-900 dark:text-slate-100">
          Agregar nueva columna a la planilla
        </h2>
        <div className="mt-3 grid grid-cols-1 gap-3 sm:grid-cols-3">
          <div>
            <label
              htmlFor="new-col-label"
              className="mb-1 block text-xs font-medium text-slate-600 dark:text-slate-400"
            >
              Nombre de columna
            </label>
            <input
              id="new-col-label"
              type="text"
              value={newColLabel}
              onChange={(e) => setNewColLabel(e.target.value)}
              placeholder="Ej. Responsable de cierre"
              className="min-h-[38px] w-full rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-sm text-slate-900 focus:border-emerald-700 focus:outline-none dark:border-slate-700 dark:bg-slate-800 dark:text-slate-100"
            />
          </div>

          <div>
            <label
              htmlFor="new-col-type"
              className="mb-1 block text-xs font-medium text-slate-600 dark:text-slate-400"
            >
              Tipo de campo
            </label>
            <select
              id="new-col-type"
              value={newColType}
              onChange={(e) => setNewColType(e.target.value as FieldType)}
              className="min-h-[38px] w-full rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-sm text-slate-900 focus:border-emerald-700 focus:outline-none dark:border-slate-700 dark:bg-slate-800 dark:text-slate-100"
            >
              {FIELD_TYPE_LABELS.filter((t) => t.value !== 'formula').map((t) => (
                <option key={t.value} value={t.value}>
                  {t.label}
                </option>
              ))}
            </select>
          </div>

          {newColType === 'select' && (
            <div>
              <label
                htmlFor="new-col-options"
                className="mb-1 block text-xs font-medium text-slate-600 dark:text-slate-400"
              >
                Opciones (separadas por coma)
              </label>
              <input
                id="new-col-options"
                type="text"
                value={newColOptionsText}
                onChange={(e) => setNewColOptionsText(e.target.value)}
                placeholder="Opción A, Opción B, Opción C"
                className="min-h-[38px] w-full rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-sm text-slate-900 focus:border-emerald-700 focus:outline-none dark:border-slate-700 dark:bg-slate-800 dark:text-slate-100"
              />
            </div>
          )}
        </div>
        <button
          type="button"
          onClick={handleCreateColumn}
          disabled={!newColLabel.trim()}
          className="mt-4 inline-flex min-h-[38px] items-center gap-1.5 rounded-lg bg-slate-900 px-4 py-2 text-xs font-semibold text-white transition-colors hover:bg-slate-800 disabled:opacity-45 whitespace-nowrap dark:bg-slate-100 dark:text-slate-900 dark:hover:bg-white"
        >
          <Plus className="h-3.5 w-3.5" />
          Añadir columna
        </button>
      </section>
    </div>
  );
}
