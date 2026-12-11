import { BookOpen, FileSpreadsheet, Plus } from 'lucide-react';
import type { SheetSchema } from '../types/workbook';

interface SheetSidebarProps {
  sheets: SheetSchema[];
  activeSheetId: string;
  onSelectSheet: (sheetId: string) => void;
  onAddSheet: () => void;
}

export function SheetSidebar({
  sheets,
  activeSheetId,
  onSelectSheet,
  onAddSheet,
}: SheetSidebarProps) {
  const operationalSheets = sheets.filter((s) => !s.isCatalogSheet);
  const catalogSheets = sheets.filter((s) => s.isCatalogSheet);

  const renderSheetItem = (sheet: SheetSchema, isCatalog: boolean) => {
    const isActive = sheet.id === activeSheetId;
    const dataCount = sheet.rows.filter((r) => r.kind === 'data').length;
    const selectCount = sheet.columns.filter((c) => c.type === 'select').length;

    return (
      <button
        key={sheet.id}
        type="button"
        data-testid={`sheet-tab-${sheet.name}`}
        onClick={() => onSelectSheet(sheet.id)}
        className={`flex w-full flex-col items-start rounded-lg px-3 py-2.5 text-left transition-colors ${
          isActive
            ? 'bg-emerald-50 text-emerald-900 dark:bg-emerald-950/50 dark:text-emerald-200'
            : 'text-slate-700 hover:bg-slate-100 dark:text-slate-300 dark:hover:bg-slate-800/70'
        }`}
      >
        <div className="flex w-full items-center gap-2">
          {isCatalog ? (
            <BookOpen className="h-4 w-4 shrink-0 text-slate-400" />
          ) : (
            <FileSpreadsheet
              className={`h-4 w-4 shrink-0 ${
                isActive ? 'text-emerald-700 dark:text-emerald-400' : 'text-slate-400'
              }`}
            />
          )}
          <span className="truncate text-sm font-medium">{sheet.name}</span>
        </div>
        <span className="mt-0.5 pl-6 text-xs text-slate-500 tabular-nums dark:text-slate-400">
          {dataCount} {dataCount === 1 ? 'registro' : 'registros'}
          {selectCount > 0 ? ` · ${selectCount} ${selectCount === 1 ? 'lista' : 'listas'}` : ''}
        </span>
      </button>
    );
  };

  return (
    <>
      {/* Mobile / Tablet Sheet Switcher */}
      <div className="border-b border-slate-200 bg-white px-4 py-3 lg:hidden dark:border-slate-800 dark:bg-slate-900">
        <div className="flex items-center gap-2">
          <label htmlFor="mobile-sheet-select" className="text-xs font-medium text-slate-600 shrink-0 dark:text-slate-400">
            Hoja activa:
          </label>
          <select
            id="mobile-sheet-select"
            value={activeSheetId}
            onChange={(e) => onSelectSheet(e.target.value)}
            className="min-h-[40px] flex-1 rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-sm font-medium text-slate-900 focus:border-emerald-700 focus:outline-none dark:border-slate-700 dark:bg-slate-800 dark:text-slate-100"
          >
            {operationalSheets.map((s) => (
              <option key={s.id} value={s.id}>
                {s.name} ({s.rows.filter((r) => r.kind === 'data').length} reg.)
              </option>
            ))}
            {catalogSheets.map((s) => (
              <option key={s.id} value={s.id}>
                Catálogo: {s.name}
              </option>
            ))}
          </select>
          <button
            type="button"
            onClick={onAddSheet}
            aria-label="Nueva hoja"
            className="inline-flex min-h-[40px] min-w-[40px] items-center justify-center rounded-lg border border-slate-200 bg-white text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200"
          >
            <Plus className="h-4 w-4" />
          </button>
        </div>
      </div>

      {/* Desktop 256px Sidebar */}
      <aside className="hidden w-64 shrink-0 border-r border-slate-200 bg-white lg:flex lg:flex-col dark:border-slate-800 dark:bg-slate-900">
        <div className="flex items-center justify-between border-b border-slate-200 px-4 py-3 dark:border-slate-800">
          <span className="text-xs font-semibold text-slate-600 dark:text-slate-400">
            Hojas del libro ({sheets.length})
          </span>
          <button
            type="button"
            onClick={onAddSheet}
            aria-label="Agregar nueva hoja"
            className="inline-flex h-8 items-center gap-1 rounded-md px-2 text-xs font-medium text-emerald-700 transition-colors hover:bg-emerald-50 whitespace-nowrap dark:text-emerald-400 dark:hover:bg-emerald-950/50"
          >
            <Plus className="h-3.5 w-3.5" />
            <span>Nueva</span>
          </button>
        </div>

        <nav aria-label="Hojas de la planilla" className="flex-1 space-y-1 overflow-y-auto p-3">
          {operationalSheets.map((s) => renderSheetItem(s, false))}

          {catalogSheets.length > 0 && (
            <div className="mt-4 border-t border-slate-200 pt-3 dark:border-slate-800">
              <p className="px-3 pb-1.5 text-xs font-medium text-slate-500 dark:text-slate-400">
                Catálogos de opciones
              </p>
              <div className="space-y-1">
                {catalogSheets.map((s) => renderSheetItem(s, true))}
              </div>
            </div>
          )}
        </nav>
      </aside>
    </>
  );
}
