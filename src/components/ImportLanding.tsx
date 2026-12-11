import { useRef, useState } from 'react';
import { Download, FileSpreadsheet, FolderOpen, Trash2, Upload } from 'lucide-react';
import type { WorkbookApp } from '../types/workbook';
import { SAMPLE_TEMPLATES, type SampleTemplateInfo } from '../utils/sampleWorkbooks';
import { formatShortDateTime } from '../utils/workbookStorage';

interface ImportLandingProps {
  isLoading: boolean;
  errorMsg: string | null;
  savedWorkbooks: WorkbookApp[];
  onUploadFile: (file: File) => void;
  onLoadTemplate: (templateId: SampleTemplateInfo['id']) => void;
  onDownloadTemplate: (templateId: SampleTemplateInfo['id']) => void;
  onOpenSaved: (wb: WorkbookApp) => void;
  onDeleteSaved: (id: string) => void;
}

export function ImportLanding({
  isLoading,
  errorMsg,
  savedWorkbooks,
  onUploadFile,
  onLoadTemplate,
  onDownloadTemplate,
  onOpenSaved,
  onDeleteSaved,
}: ImportLandingProps) {
  const [isDragging, setIsDragging] = useState(false);
  const fileInputRef = useRef<HTMLInputElement | null>(null);

  function handleFiles(files: FileList | null) {
    if (!files || files.length === 0) return;
    onUploadFile(files[0]);
  }

  return (
    <div className="mx-auto max-w-5xl space-y-10 px-4 py-8 sm:px-6 sm:py-12">
      <input
        ref={fileInputRef}
        data-testid="excel-file-input"
        type="file"
        accept=".xlsx,.xlsm,.xls,.csv,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.ms-excel,text/csv"
        className="hidden"
        aria-hidden="true"
        onChange={(e) => {
          handleFiles(e.target.files);
          e.target.value = '';
        }}
      />

      {/* Hero & Upload Dropzone */}
      <section className="grid grid-cols-1 gap-8 lg:grid-cols-12 lg:items-stretch">
        <div className="flex flex-col justify-between space-y-5 lg:col-span-6">
          <div className="space-y-3">
            <p className="text-xs font-medium tracking-wide text-emerald-700 dark:text-emerald-400">
              Excel (.xlsx, .xls, .csv) · App interactiva · Exportación Excel y PDF
            </p>
            <h1 className="font-display text-3xl font-bold tracking-tight text-slate-900 sm:text-4xl [text-wrap:balance] dark:text-slate-100">
              Convierte cualquier planilla Excel en una aplicación con sus mismas opciones
            </h1>
            <p className="text-base leading-relaxed text-slate-600 dark:text-slate-300">
              Sube tu archivo Excel y mantén intactas todas sus hojas, encabezados, secciones,
              listas desplegables de validación y fórmulas. Completa o edita los datos desde la
              app y vuelve a exportar a Excel (.xlsx) o PDF listo para compartir.
            </p>
          </div>

          <div className="grid grid-cols-3 gap-4 border-t border-slate-200 pt-5 dark:border-slate-800">
            <div>
              <p className="font-display text-sm font-semibold text-slate-900 dark:text-slate-100">
                Listas nativas
              </p>
              <p className="mt-0.5 text-xs text-slate-600 dark:text-slate-400">
                Lee y conserva validaciones de datos y catálogos cruzados.
              </p>
            </div>
            <div>
              <p className="font-display text-sm font-semibold text-slate-900 dark:text-slate-100">
                Fórmulas vivas
              </p>
              <p className="mt-0.5 text-xs text-slate-600 dark:text-slate-400">
                Recalcula totales, promedios y conteos al instante.
              </p>
            </div>
            <div>
              <p className="font-display text-sm font-semibold text-slate-900 dark:text-slate-100">
                Ida y vuelta
              </p>
              <p className="mt-0.5 text-xs text-slate-600 dark:text-slate-400">
                Exporta a .xlsx con selectores y a PDF paginado.
              </p>
            </div>
          </div>
        </div>

        <div className="lg:col-span-6">
          <div
            onDragOver={(e) => {
              e.preventDefault();
              setIsDragging(true);
            }}
            onDragLeave={() => setIsDragging(false)}
            onDrop={(e) => {
              e.preventDefault();
              setIsDragging(false);
              handleFiles(e.dataTransfer.files);
            }}
            className={`flex h-full min-h-[280px] flex-col items-center justify-center rounded-xl border border-dashed p-8 text-center transition-colors ${
              isDragging
                ? 'border-emerald-600 bg-emerald-50/70 dark:border-emerald-400 dark:bg-emerald-950/30'
                : 'border-slate-300 bg-white dark:border-slate-700 dark:bg-slate-900'
            }`}
          >
            <div className="flex h-12 w-12 items-center justify-center rounded-lg bg-emerald-50 text-emerald-700 dark:bg-emerald-950/60 dark:text-emerald-400">
              <FileSpreadsheet className="h-6 w-6" />
            </div>
            <h2 className="mt-4 font-display text-lg font-semibold text-slate-900 dark:text-slate-100">
              Arrastra tu archivo Excel aquí
            </h2>
            <p className="mt-1.5 max-w-xs text-sm text-slate-600 dark:text-slate-400">
              Compatible con archivos .xlsx, .xlsm, .xls y .csv con múltiples hojas y listas de
              opciones.
            </p>
            <button
              type="button"
              data-testid="upload-excel-cta"
              disabled={isLoading}
              onClick={() => fileInputRef.current?.click()}
              className="mt-5 inline-flex min-h-[44px] items-center gap-2 rounded-lg bg-emerald-700 px-5 py-2.5 text-sm font-semibold text-white transition-colors hover:bg-emerald-800 disabled:opacity-50 whitespace-nowrap dark:bg-emerald-600 dark:hover:bg-emerald-500"
            >
              <Upload className="h-4 w-4 shrink-0" />
              <span>{isLoading ? 'Procesando planilla…' : 'Seleccionar archivo Excel'}</span>
            </button>
          </div>
        </div>
      </section>

      {errorMsg && (
        <div
          role="alert"
          className="rounded-lg border border-red-200 bg-red-50 px-4 py-3 text-sm text-red-800 dark:border-red-900/60 dark:bg-red-950/50 dark:text-red-200"
        >
          {errorMsg}
        </div>
      )}

      {/* Sample Excel Templates */}
      <section className="space-y-4">
        <div className="flex flex-col gap-1 sm:flex-row sm:items-baseline sm:justify-between">
          <h2 className="font-display text-lg font-semibold text-slate-900 dark:text-slate-100">
            01. Probar con plantillas Excel reales
          </h2>
          <p className="text-xs text-slate-500 dark:text-slate-400">
            Cada plantilla es un libro .xlsx real con validaciones, secciones y fórmulas
          </p>
        </div>

        <div className="grid grid-cols-1 gap-4 md:grid-cols-3">
          {SAMPLE_TEMPLATES.map((tpl) => (
            <div
              key={tpl.id}
              className="flex flex-col justify-between rounded-xl border border-slate-200 bg-white p-5 dark:border-slate-800 dark:bg-slate-900"
            >
              <div className="space-y-2">
                <h3 className="font-display text-base font-semibold text-slate-900 dark:text-slate-100">
                  {tpl.title}
                </h3>
                <p className="text-xs text-slate-600 dark:text-slate-400">{tpl.subtitle}</p>
                <p className="pt-1 text-xs text-slate-500 dark:text-slate-400">
                  {tpl.highlights.join(' · ')}
                </p>
              </div>

              <div className="mt-5 flex items-center gap-2 border-t border-slate-100 pt-4 dark:border-slate-800">
                <button
                  type="button"
                  data-testid={`load-template-${tpl.id}`}
                  disabled={isLoading}
                  onClick={() => onLoadTemplate(tpl.id)}
                  className="inline-flex min-h-[40px] flex-1 items-center justify-center rounded-lg bg-slate-900 px-3 py-2 text-xs font-semibold text-white transition-colors hover:bg-slate-800 disabled:opacity-50 whitespace-nowrap dark:bg-slate-100 dark:text-slate-900 dark:hover:bg-white"
                >
                  Convertir en app
                </button>
                <button
                  type="button"
                  disabled={isLoading}
                  onClick={() => onDownloadTemplate(tpl.id)}
                  aria-label={`Descargar plantilla ${tpl.title}`}
                  title="Descargar archivo .xlsx original"
                  className="inline-flex min-h-[40px] items-center justify-center rounded-lg border border-slate-200 bg-white px-3 py-2 text-xs font-medium text-slate-700 transition-colors hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700"
                >
                  <Download className="h-4 w-4" />
                </button>
              </div>
            </div>
          ))}
        </div>
      </section>

      {/* Saved Workbooks */}
      {savedWorkbooks.length > 0 && (
        <section className="space-y-3 border-t border-slate-200 pt-8 dark:border-slate-800">
          <h2 className="font-display text-lg font-semibold text-slate-900 dark:text-slate-100">
            02. Planillas guardadas recientemente
          </h2>
          <div className="divide-y divide-slate-200 rounded-xl border border-slate-200 bg-white dark:divide-slate-800 dark:border-slate-800 dark:bg-slate-900">
            {savedWorkbooks.map((wb) => {
              const sheetCount = wb.sheets.filter((s) => !s.isCatalogSheet).length;
              return (
                <div
                  key={wb.id}
                  className="flex flex-col gap-3 px-4 py-3.5 sm:flex-row sm:items-center sm:justify-between"
                >
                  <div className="min-w-0">
                    <p className="truncate font-medium text-slate-900 dark:text-slate-100">
                      {wb.title}
                    </p>
                    <p className="text-xs text-slate-500 tabular-nums dark:text-slate-400">
                      {wb.fileName} · {sheetCount} {sheetCount === 1 ? 'hoja' : 'hojas'} ·{' '}
                      {formatShortDateTime(wb.updatedAt)}
                    </p>
                  </div>
                  <div className="flex items-center gap-2 shrink-0">
                    <button
                      type="button"
                      onClick={() => onOpenSaved(wb)}
                      className="inline-flex min-h-[38px] items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 transition-colors hover:bg-slate-50 whitespace-nowrap dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700"
                    >
                      <FolderOpen className="h-3.5 w-3.5" />
                      Abrir app
                    </button>
                    <button
                      type="button"
                      onClick={() => onDeleteSaved(wb.id)}
                      aria-label={`Eliminar planilla guardada ${wb.title}`}
                      className="inline-flex min-h-[38px] min-w-[38px] items-center justify-center rounded-lg border border-slate-200 bg-white text-slate-500 transition-colors hover:border-red-200 hover:bg-red-50 hover:text-red-700 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-400 dark:hover:border-red-900 dark:hover:bg-red-950/50 dark:hover:text-red-300"
                    >
                      <Trash2 className="h-4 w-4" />
                    </button>
                  </div>
                </div>
              );
            })}
          </div>
        </section>
      )}
    </div>
  );
}
