import { FolderOpen, Trash2, X } from 'lucide-react';
import type { WorkbookApp } from '../types/workbook';
import { formatShortDateTime } from '../utils/workbookStorage';

interface SavedWorkbooksModalProps {
  isOpen: boolean;
  workbooks: WorkbookApp[];
  activeWorkbookId?: string;
  onClose: () => void;
  onSelectWorkbook: (wb: WorkbookApp) => void;
  onDeleteWorkbook: (id: string) => void;
}

export function SavedWorkbooksModal({
  isOpen,
  workbooks,
  activeWorkbookId,
  onClose,
  onSelectWorkbook,
  onDeleteWorkbook,
}: SavedWorkbooksModalProps) {
  if (!isOpen) return null;

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-labelledby="saved-modal-title"
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-950/50 p-4 backdrop-blur-xs"
    >
      <div className="flex max-h-[85vh] w-full max-w-lg flex-col rounded-xl border border-slate-200 bg-white shadow-xl dark:border-slate-800 dark:bg-slate-900">
        <div className="flex items-center justify-between border-b border-slate-200 px-5 py-4 dark:border-slate-800">
          <h2
            id="saved-modal-title"
            className="font-display text-base font-semibold text-slate-900 dark:text-slate-100"
          >
            Planillas guardadas ({workbooks.length})
          </h2>
          <button
            type="button"
            onClick={onClose}
            aria-label="Cerrar ventana de planillas guardadas"
            className="inline-flex h-9 w-9 items-center justify-center rounded-lg text-slate-500 hover:bg-slate-100 dark:text-slate-400 dark:hover:bg-slate-800"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="flex-1 overflow-y-auto p-4">
          {workbooks.length === 0 ? (
            <p className="py-10 text-center text-sm text-slate-500 dark:text-slate-400">
              Aún no has guardado ninguna planilla en este navegador.
            </p>
          ) : (
            <div className="divide-y divide-slate-200 rounded-lg border border-slate-200 dark:divide-slate-800 dark:border-slate-800">
              {workbooks.map((wb) => {
                const isCurrent = wb.id === activeWorkbookId;
                const sheetCount = wb.sheets.filter((s) => !s.isCatalogSheet).length;
                return (
                  <div
                    key={wb.id}
                    className="flex items-center justify-between gap-3 px-4 py-3"
                  >
                    <div className="min-w-0">
                      <p className="truncate text-sm font-medium text-slate-900 dark:text-slate-100">
                        {wb.title}
                        {isCurrent ? ' (Actual)' : ''}
                      </p>
                      <p className="text-xs text-slate-500 tabular-nums dark:text-slate-400">
                        {wb.fileName} · {sheetCount} {sheetCount === 1 ? 'hoja' : 'hojas'} ·{' '}
                        {formatShortDateTime(wb.updatedAt)}
                      </p>
                    </div>

                    <div className="flex items-center gap-2 shrink-0">
                      <button
                        type="button"
                        onClick={() => onSelectWorkbook(wb)}
                        className="inline-flex min-h-[36px] items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700"
                      >
                        <FolderOpen className="h-3.5 w-3.5" />
                        Abrir
                      </button>
                      <button
                        type="button"
                        onClick={() => onDeleteWorkbook(wb.id)}
                        aria-label={`Eliminar ${wb.title}`}
                        className="inline-flex min-h-[36px] min-w-[36px] items-center justify-center rounded-lg border border-slate-200 bg-white text-slate-500 hover:border-red-200 hover:bg-red-50 hover:text-red-700 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-400 dark:hover:border-red-900 dark:hover:bg-red-950/50 dark:hover:text-red-300"
                      >
                        <Trash2 className="h-4 w-4" />
                      </button>
                    </div>
                  </div>
                );
              })}
            </div>
          )}
        </div>
      </div>
    </div>
  );
}
