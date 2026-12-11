import { useEffect, useMemo, useRef, useState } from 'react';
import {
  Check,
  FileDown,
  FileSpreadsheet,
  FolderOpen,
  LayoutGrid,
  Moon,
  Save,
  SlidersHorizontal,
  Sun,
  Table,
  Upload,
} from 'lucide-react';
import type {
  CellValue,
  ColumnSchema,
  FieldType,
  PdfExportScope,
  SheetRow,
  SheetSchema,
  WorkbookApp,
  WorkspaceViewMode,
} from './types/workbook';
import { useThemeMode } from './hooks/useThemeMode';
import {
  exportWorkbookToExcel,
  parseExcelFile,
} from './utils/excelEngine';
import { exportWorkbookToPdf } from './utils/exportPdf';
import {
  adaptRowFormula,
  colIndexToLetter,
  evaluateWorkbookFormulas,
  normalizeSheetRowIndices,
} from './utils/formulaEngine';
import {
  downloadSampleExcelTemplate,
  loadSampleWorkbook,
  type SampleTemplateInfo,
} from './utils/sampleWorkbooks';
import {
  deleteSavedWorkbook,
  formatShortDateTime,
  loadActiveWorkbook,
  loadSavedWorkbooks,
  saveActiveWorkbook,
  upsertSavedWorkbook,
} from './utils/workbookStorage';
import { ImportLanding } from './components/ImportLanding';
import { SheetSidebar } from './components/SheetSidebar';
import { AppFormView } from './components/AppFormView';
import { SpreadsheetGridView } from './components/SpreadsheetGridView';
import { StructureOptionsView } from './components/StructureOptionsView';
import { SavedWorkbooksModal } from './components/SavedWorkbooksModal';

export default function App() {
  const { themeMode, setThemeMode } = useThemeMode();
  const [workbook, setWorkbook] = useState<WorkbookApp | null>(() => loadActiveWorkbook());
  const [savedWorkbooks, setSavedWorkbooks] = useState<WorkbookApp[]>(() => loadSavedWorkbooks());
  const [activeSheetId, setActiveSheetId] = useState<string>('');
  const [viewMode, setViewMode] = useState<WorkspaceViewMode>('app');
  const [isLoading, setIsLoading] = useState(false);
  const [isExporting, setIsExporting] = useState<'excel' | 'pdf' | null>(null);
  const [pdfScope, setPdfScope] = useState<PdfExportScope>('all-sheets');
  const [errorMsg, setErrorMsg] = useState<string | null>(null);
  const [statusMsg, setStatusMsg] = useState<string | null>(null);
  const [justSaved, setJustSaved] = useState(false);
  const [savedModalOpen, setSavedModalOpen] = useState(false);

  const headerFileInputRef = useRef<HTMLInputElement | null>(null);

  // Keep activeSheetId synced with loaded workbook
  useEffect(() => {
    if (!workbook) {
      setActiveSheetId('');
      return;
    }
    const stillExists = workbook.sheets.some((s) => s.id === activeSheetId);
    if (!stillExists) {
      const firstMain = workbook.sheets.find((s) => !s.isCatalogSheet) ?? workbook.sheets[0];
      setActiveSheetId(firstMain?.id ?? '');
    }
  }, [workbook, activeSheetId]);

  // Persist active workbook to localStorage
  useEffect(() => {
    saveActiveWorkbook(workbook);
  }, [workbook]);

  const activeSheet = useMemo(() => {
    if (!workbook) return null;
    return workbook.sheets.find((s) => s.id === activeSheetId) ?? workbook.sheets[0] ?? null;
  }, [workbook, activeSheetId]);

  function applyWorkbookUpdate(updater: (prev: WorkbookApp) => WorkbookApp) {
    setWorkbook((prev) => {
      if (!prev) return prev;
      const updated = updater(prev);
      const recalculatedSheets = evaluateWorkbookFormulas(updated.sheets);
      return {
        ...updated,
        updatedAt: Date.now(),
        sheets: recalculatedSheets,
      };
    });
  }

  function updateActiveSheet(updater: (sheet: SheetSchema) => SheetSchema) {
    if (!activeSheet) return;
    applyWorkbookUpdate((prev) => ({
      ...prev,
      sheets: prev.sheets.map((s) => (s.id === activeSheet.id ? updater(s) : s)),
    }));
  }

  async function handleUploadFile(file: File) {
    setIsLoading(true);
    setErrorMsg(null);
    setStatusMsg(null);
    try {
      const parsed = await parseExcelFile(file);
      setWorkbook(parsed);
      const firstMain = parsed.sheets.find((s) => !s.isCatalogSheet) ?? parsed.sheets[0];
      setActiveSheetId(firstMain?.id ?? '');
      setViewMode('app');
      const totalOptions = parsed.sheets.reduce(
        (acc, s) => acc + s.columns.filter((c) => c.type === 'select').length,
        0,
      );
      setStatusMsg(
        `Planilla «${parsed.title}» convertida (${parsed.sheets.length} ${parsed.sheets.length === 1 ? 'hoja' : 'hojas'}, ${totalOptions} listas de opciones detectadas).`,
      );
    } catch (err) {
      setErrorMsg(
        err instanceof Error
          ? err.message
          : 'No se pudo leer el archivo. Verifica que sea un Excel (.xlsx, .xls) o CSV válido.',
      );
    } finally {
      setIsLoading(false);
    }
  }

  async function handleLoadTemplate(templateId: SampleTemplateInfo['id']) {
    setIsLoading(true);
    setErrorMsg(null);
    setStatusMsg(null);
    try {
      const loaded = await loadSampleWorkbook(templateId);
      setWorkbook(loaded);
      const firstMain = loaded.sheets.find((s) => !s.isCatalogSheet) ?? loaded.sheets[0];
      setActiveSheetId(firstMain?.id ?? '');
      setViewMode('app');
      setStatusMsg(`Plantilla «${loaded.title}» abierta y lista para editar o exportar.`);
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : 'Error al cargar la plantilla.');
    } finally {
      setIsLoading(false);
    }
  }

  async function handleDownloadTemplate(templateId: SampleTemplateInfo['id']) {
    try {
      await downloadSampleExcelTemplate(templateId);
    } catch {
      setErrorMsg('No se pudo descargar la plantilla de ejemplo.');
    }
  }

  function handleHeaderFieldChange(fieldId: string, value: CellValue) {
    updateActiveSheet((sheet) => ({
      ...sheet,
      headerFields: sheet.headerFields.map((f) => (f.id === fieldId ? { ...f, value } : f)),
    }));
  }

  function handleCellChange(rowId: string, colKey: string, value: CellValue) {
    updateActiveSheet((sheet) => ({
      ...sheet,
      rows: sheet.rows.map((r) =>
        r.id === rowId
          ? {
              ...r,
              cells: {
                ...r.cells,
                [colKey]: value,
              },
            }
          : r,
      ),
    }));
  }

  function handleAddRow(afterRowId?: string) {
    updateActiveSheet((sheet) => {
      const newCells: Record<string, CellValue> = {};
      const newFormulas: Record<string, string> = {};
      const tempRowIdx = sheet.tableHeaderRowIndex + sheet.rows.length + 1;

      for (const col of sheet.columns) {
        if (col.type === 'formula' && col.formulaTemplate) {
          newFormulas[col.key] = adaptRowFormula(col.formulaTemplate, tempRowIdx);
          newCells[col.key] = 0;
        } else {
          newCells[col.key] = col.type === 'number' || col.type === 'currency' ? 0 : '';
        }
      }

      const newRow: SheetRow = {
        id: `row-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
        kind: 'data',
        originalRowIndex: tempRowIdx,
        cells: newCells,
        formulas: Object.keys(newFormulas).length > 0 ? newFormulas : undefined,
      };

      const totalIdx = sheet.rows.findIndex((r) => r.kind === 'total');
      const nextRows = [...sheet.rows];
      if (afterRowId) {
        const idx = nextRows.findIndex((r) => r.id === afterRowId);
        if (idx >= 0) {
          nextRows.splice(idx + 1, 0, newRow);
        } else {
          nextRows.push(newRow);
        }
      } else if (totalIdx >= 0) {
        nextRows.splice(totalIdx, 0, newRow);
      } else {
        nextRows.push(newRow);
      }

      return normalizeSheetRowIndices({
        ...sheet,
        rows: nextRows,
      });
    });
  }

  function handleDuplicateRow(rowId: string) {
    updateActiveSheet((sheet) => {
      const idx = sheet.rows.findIndex((r) => r.id === rowId);
      if (idx === -1) return sheet;
      const source = sheet.rows[idx];
      const copy: SheetRow = {
        ...source,
        id: `row-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
        cells: { ...source.cells },
        formulas: source.formulas ? { ...source.formulas } : undefined,
      };
      const nextRows = [...sheet.rows];
      nextRows.splice(idx + 1, 0, copy);
      return normalizeSheetRowIndices({
        ...sheet,
        rows: nextRows,
      });
    });
  }

  function handleDeleteRow(rowId: string) {
    updateActiveSheet((sheet) =>
      normalizeSheetRowIndices({
        ...sheet,
        rows: sheet.rows.filter((r) => r.id !== rowId),
      }),
    );
  }

  function handleUpdateColumn(colId: string, updater: (col: ColumnSchema) => ColumnSchema) {
    updateActiveSheet((sheet) => ({
      ...sheet,
      columns: sheet.columns.map((c) => (c.id === colId ? updater(c) : c)),
    }));
  }

  function handleAddColumn(label: string, type: FieldType, options: string[]) {
    updateActiveSheet((sheet) => {
      const maxColIdx = sheet.columns.reduce((max, c) => Math.max(max, c.colIndex), 0);
      const nextColIdx = maxColIdx + 1;
      const baseKey = label
        .trim()
        .toLowerCase()
        .normalize('NFD')
        .replace(/[\u0300-\u036f]/g, '')
        .replace(/[^a-z0-9]+/g, '_')
        .replace(/^_+|_+$/g, '');
      let key = baseKey || `col_${nextColIdx}`;
      while (sheet.columns.some((c) => c.key === key)) {
        key = `${key}_2`;
      }

      const newCol: ColumnSchema = {
        id: `col-${Date.now()}`,
        key,
        colIndex: nextColIdx,
        colLetter: colIndexToLetter(nextColIdx),
        label,
        type,
        options,
        optionSource: options.length > 0 ? 'manual' : undefined,
        align:
          type === 'number' || type === 'currency' || type === 'percent'
            ? 'right'
            : type === 'date' || type === 'boolean'
              ? 'center'
              : 'left',
      };

      return {
        ...sheet,
        colCount: sheet.columns.length + 1,
        columns: [...sheet.columns, newCol],
        rows: sheet.rows.map((r) =>
          r.kind === 'data'
            ? {
                ...r,
                cells: {
                  ...r.cells,
                  [key]: type === 'number' || type === 'currency' ? 0 : '',
                },
              }
            : r,
        ),
      };
    });
  }

  function handleRenameSection(rowId: string, nextTitle: string) {
    updateActiveSheet((sheet) => ({
      ...sheet,
      rows: sheet.rows.map((r) => (r.id === rowId ? { ...r, sectionTitle: nextTitle } : r)),
    }));
  }

  function handleAddSheet() {
    if (!workbook) return;
    const count = workbook.sheets.length + 1;
    const newSheetId = `sheet-${Date.now()}`;
    const newSheet: SheetSchema = {
      id: newSheetId,
      name: `Hoja ${count}`,
      isCatalogSheet: false,
      headerFields: [],
      tableHeaderRowIndex: 1,
      columns: [
        {
          id: `col-${Date.now()}-1`,
          key: 'elemento',
          colIndex: 1,
          colLetter: 'A',
          label: 'Elemento',
          type: 'text',
          options: [],
          align: 'left',
        },
        {
          id: `col-${Date.now()}-2`,
          key: 'estado',
          colIndex: 2,
          colLetter: 'B',
          label: 'Estado',
          type: 'select',
          options: ['Pendiente', 'En Proceso', 'Completado'],
          optionSource: 'manual',
          align: 'left',
        },
        {
          id: `col-${Date.now()}-3`,
          key: 'notas',
          colIndex: 3,
          colLetter: 'C',
          label: 'Observaciones',
          type: 'textarea',
          options: [],
          align: 'left',
        },
      ],
      rows: [
        {
          id: `row-${Date.now()}-1`,
          kind: 'data',
          originalRowIndex: 2,
          cells: { elemento: 'Nuevo ítem', estado: 'Pendiente', notas: '' },
        },
      ],
      colCount: 3,
      merges: [],
    };
    setWorkbook((prev) =>
      prev
        ? {
            ...prev,
            updatedAt: Date.now(),
            sheets: [...prev.sheets, newSheet],
          }
        : prev,
    );
    setActiveSheetId(newSheetId);
  }

  function handleSaveWorkbook() {
    if (!workbook) return;
    const nextList = upsertSavedWorkbook(workbook);
    setSavedWorkbooks(nextList);
    setJustSaved(true);
    window.setTimeout(() => setJustSaved(false), 2000);
    setStatusMsg(`Planilla «${workbook.title}» guardada en este navegador.`);
  }

  async function handleExportExcel() {
    if (!workbook) return;
    setIsExporting('excel');
    setErrorMsg(null);
    try {
      const res = await exportWorkbookToExcel(workbook);
      setStatusMsg(`Excel exportado con estructura y listas desplegables: ${res.filename}`);
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : 'Error al exportar el archivo Excel.');
    } finally {
      setIsExporting(null);
    }
  }

  function handleExportPdf() {
    if (!workbook) return;
    setIsExporting('pdf');
    setErrorMsg(null);
    try {
      const res = exportWorkbookToPdf(workbook, pdfScope, activeSheet?.id);
      setStatusMsg(
        `PDF exportado (${res.pageCount} ${res.pageCount === 1 ? 'página' : 'páginas'}): ${res.filename}`,
      );
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : 'Error al generar el PDF.');
    } finally {
      setIsExporting(null);
    }
  }

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 transition-colors dark:bg-slate-950 dark:text-slate-100">
      <input
        ref={headerFileInputRef}
        type="file"
        accept=".xlsx,.xlsm,.xls,.csv,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.ms-excel,text/csv"
        className="hidden"
        aria-hidden="true"
        onChange={(e) => {
          const picked = e.target.files?.[0];
          e.target.value = '';
          if (picked) void handleUploadFile(picked);
        }}
      />

      {/* Top Bar Contract: 3 zones separated by gap-8 */}
      <header className="border-b border-slate-200 bg-white dark:border-slate-800 dark:bg-slate-900">
        <div className="mx-auto flex h-14 max-w-[1440px] items-center justify-between gap-8 px-4 sm:px-6">
          <button
            type="button"
            onClick={() => {
              setWorkbook(null);
              setErrorMsg(null);
              setStatusMsg(null);
            }}
            className="font-display text-lg font-bold tracking-tight text-slate-900 whitespace-nowrap shrink-0 dark:text-slate-100"
          >
            PlanillaApp
          </button>

          <nav
            aria-label="Navegación principal"
            className="hidden items-center gap-6 text-sm font-medium text-slate-600 md:flex dark:text-slate-300"
          >
            <button
              type="button"
              onClick={() => setWorkbook(null)}
              className="hover:text-slate-900 hover:underline whitespace-nowrap shrink-0 dark:hover:text-white"
            >
              Inicio
            </button>
            {workbook && (
              <>
                <button
                  type="button"
                  onClick={() => setViewMode('app')}
                  className={`whitespace-nowrap shrink-0 hover:text-slate-900 dark:hover:text-white ${
                    viewMode === 'app' ? 'text-emerald-700 underline dark:text-emerald-400' : ''
                  }`}
                >
                  Vista App
                </button>
                <button
                  type="button"
                  onClick={() => setViewMode('grid')}
                  className={`whitespace-nowrap shrink-0 hover:text-slate-900 dark:hover:text-white ${
                    viewMode === 'grid' ? 'text-emerald-700 underline dark:text-emerald-400' : ''
                  }`}
                >
                  Vista Planilla
                </button>
                <button
                  type="button"
                  onClick={() => setViewMode('structure')}
                  className={`whitespace-nowrap shrink-0 hover:text-slate-900 dark:hover:text-white ${
                    viewMode === 'structure'
                      ? 'text-emerald-700 underline dark:text-emerald-400'
                      : ''
                  }`}
                >
                  Opciones
                </button>
              </>
            )}
            <button
              type="button"
              onClick={() => setSavedModalOpen(true)}
              className="hover:text-slate-900 hover:underline whitespace-nowrap shrink-0 dark:hover:text-white"
            >
              Guardadas ({savedWorkbooks.length})
            </button>
          </nav>

          <div className="flex items-center gap-3 shrink-0">
            <button
              type="button"
              data-testid="header-upload-btn"
              onClick={() => headerFileInputRef.current?.click()}
              className="inline-flex min-h-[38px] items-center gap-1.5 rounded-lg bg-emerald-700 px-4 py-1.5 text-xs font-semibold text-white transition-colors hover:bg-emerald-800 whitespace-nowrap shrink-0 dark:bg-emerald-600 dark:hover:bg-emerald-500"
            >
              <Upload className="h-3.5 w-3.5 shrink-0" />
              <span>Cargar Excel</span>
            </button>
          </div>
        </div>
      </header>

      {!workbook ? (
        <main>
          <ImportLanding
            isLoading={isLoading}
            errorMsg={errorMsg}
            savedWorkbooks={savedWorkbooks}
            onUploadFile={(file) => {
              void handleUploadFile(file);
            }}
            onLoadTemplate={(id) => {
              void handleLoadTemplate(id);
            }}
            onDownloadTemplate={(id) => {
              void handleDownloadTemplate(id);
            }}
            onOpenSaved={(wb) => {
              setWorkbook(wb);
              const firstMain = wb.sheets.find((s) => !s.isCatalogSheet) ?? wb.sheets[0];
              setActiveSheetId(firstMain?.id ?? '');
              setViewMode('app');
            }}
            onDeleteSaved={(id) => {
              setSavedWorkbooks(deleteSavedWorkbook(id));
            }}
          />
        </main>
      ) : (
        <div className="mx-auto max-w-[1440px]">
          {/* Workspace Toolbar */}
          <div className="border-b border-slate-200 bg-white px-4 py-4 sm:px-6 dark:border-slate-800 dark:bg-slate-900">
            <div className="flex flex-col gap-4 xl:flex-row xl:items-center xl:justify-between">
              <div className="min-w-0 flex-1 space-y-1">
                <div className="flex flex-wrap items-center gap-2">
                  <label htmlFor="workbook-title-input" className="sr-only">
                    Título de la aplicación
                  </label>
                  <input
                    id="workbook-title-input"
                    type="text"
                    value={workbook.title}
                    onChange={(e) =>
                      setWorkbook((prev) =>
                        prev ? { ...prev, title: e.target.value, updatedAt: Date.now() } : prev,
                      )
                    }
                    className="w-full min-w-0 rounded-md border border-transparent bg-transparent px-1.5 py-0.5 font-display text-lg font-bold tracking-tight text-slate-900 hover:border-slate-200 focus:border-emerald-700 focus:bg-slate-50 focus:outline-none sm:text-xl dark:text-slate-100 dark:hover:border-slate-700 dark:focus:bg-slate-800"
                  />
                </div>
                <p className="px-1.5 text-xs text-slate-500 tabular-nums dark:text-slate-400">
                  Archivo: {workbook.fileName} · {workbook.sheets.length}{' '}
                  {workbook.sheets.length === 1 ? 'hoja' : 'hojas'} · Actualizado{' '}
                  {formatShortDateTime(workbook.updatedAt)}
                </p>
              </div>

              {/* View Mode Switcher + Export & Save Controls */}
              <div className="flex flex-wrap items-center gap-2.5">
                <div
                  role="group"
                  aria-label="Modo de visualización"
                  className="inline-flex rounded-lg bg-slate-100 p-1 dark:bg-slate-800"
                >
                  {(
                    [
                      { id: 'app', label: 'Vista App', Icon: LayoutGrid },
                      { id: 'grid', label: 'Vista Planilla', Icon: Table },
                      { id: 'structure', label: 'Opciones', Icon: SlidersHorizontal },
                    ] as const
                  ).map(({ id, label, Icon }) => {
                    const active = viewMode === id;
                    return (
                      <button
                        key={id}
                        type="button"
                        data-testid={`mode-tab-${id}`}
                        aria-pressed={active}
                        onClick={() => setViewMode(id)}
                        className={`inline-flex min-h-[36px] items-center gap-1.5 rounded-md px-3 py-1.5 text-xs font-medium transition-colors whitespace-nowrap shrink-0 ${
                          active
                            ? 'bg-white text-slate-900 shadow-xs dark:bg-slate-700 dark:text-white'
                            : 'text-slate-600 hover:text-slate-900 dark:text-slate-300 dark:hover:text-white'
                        }`}
                      >
                        <Icon className="h-3.5 w-3.5 shrink-0" />
                        <span>{label}</span>
                      </button>
                    );
                  })}
                </div>

                <button
                  type="button"
                  data-testid="save-workbook-btn"
                  onClick={handleSaveWorkbook}
                  className="inline-flex min-h-[38px] items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 transition-colors hover:bg-slate-50 whitespace-nowrap shrink-0 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700"
                >
                  {justSaved ? (
                    <Check className="h-3.5 w-3.5 text-emerald-600" />
                  ) : (
                    <Save className="h-3.5 w-3.5" />
                  )}
                  <span>{justSaved ? 'Guardado' : 'Guardar'}</span>
                </button>

                <button
                  type="button"
                  onClick={() => setSavedModalOpen(true)}
                  className="inline-flex min-h-[38px] items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 transition-colors hover:bg-slate-50 whitespace-nowrap shrink-0 md:hidden dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200"
                >
                  <FolderOpen className="h-3.5 w-3.5" />
                  <span>({savedWorkbooks.length})</span>
                </button>

                <button
                  type="button"
                  data-testid="export-excel-btn"
                  disabled={isExporting !== null}
                  onClick={() => {
                    void handleExportExcel();
                  }}
                  className="inline-flex min-h-[38px] items-center gap-1.5 rounded-lg bg-emerald-700 px-3.5 py-1.5 text-xs font-semibold text-white transition-colors hover:bg-emerald-800 disabled:opacity-50 whitespace-nowrap shrink-0 dark:bg-emerald-600 dark:hover:bg-emerald-500"
                >
                  <FileSpreadsheet className="h-3.5 w-3.5 shrink-0" />
                  <span>{isExporting === 'excel' ? 'Exportando…' : 'Exportar Excel'}</span>
                </button>

                <div className="flex items-center overflow-hidden rounded-lg border border-slate-300 bg-white dark:border-slate-700 dark:bg-slate-800">
                  <button
                    type="button"
                    data-testid="export-pdf-btn"
                    disabled={isExporting !== null}
                    onClick={handleExportPdf}
                    className="inline-flex min-h-[36px] items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-slate-900 transition-colors hover:bg-slate-50 disabled:opacity-50 whitespace-nowrap shrink-0 dark:text-slate-100 dark:hover:bg-slate-700"
                  >
                    <FileDown className="h-3.5 w-3.5 shrink-0 text-red-600 dark:text-red-400" />
                    <span>{isExporting === 'pdf' ? 'Generando…' : 'Exportar PDF'}</span>
                  </button>
                  <label htmlFor="pdf-scope-select" className="sr-only">
                    Alcance de exportación PDF
                  </label>
                  <select
                    id="pdf-scope-select"
                    value={pdfScope}
                    onChange={(e) => setPdfScope(e.target.value as PdfExportScope)}
                    className="min-h-[36px] border-l border-slate-200 bg-slate-50 px-2 py-1 text-xs text-slate-700 focus:outline-none dark:border-slate-700 dark:bg-slate-900 dark:text-slate-300"
                  >
                    <option value="all-sheets">Todas las hojas</option>
                    <option value="active-sheet">Solo hoja activa</option>
                  </select>
                </div>

                <button
                  type="button"
                  onClick={() => setThemeMode(themeMode === 'dark' ? 'light' : 'dark')}
                  aria-label={themeMode === 'dark' ? 'Cambiar a tema claro' : 'Cambiar a tema oscuro'}
                  className="inline-flex min-h-[38px] min-w-[38px] items-center justify-center rounded-lg border border-slate-200 bg-white text-slate-600 transition-colors hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-300 dark:hover:bg-slate-700"
                >
                  {themeMode === 'dark' ? (
                    <Sun className="h-4 w-4" />
                  ) : (
                    <Moon className="h-4 w-4" />
                  )}
                </button>
              </div>
            </div>

            {(statusMsg || errorMsg) && (
              <div
                role="status"
                className={`mt-3 rounded-lg border px-3.5 py-2 text-xs font-medium ${
                  errorMsg
                    ? 'border-red-200 bg-red-50 text-red-800 dark:border-red-900/60 dark:bg-red-950/50 dark:text-red-200'
                    : 'border-emerald-200 bg-emerald-50 text-emerald-900 dark:border-emerald-900/60 dark:bg-emerald-950/50 dark:text-emerald-200'
                }`}
              >
                {errorMsg || statusMsg}
              </div>
            )}
          </div>

          {/* Sidebar + Active Sheet Workspace */}
          <div className="flex min-h-[calc(100vh-140px)] flex-col lg:flex-row">
            <SheetSidebar
              sheets={workbook.sheets}
              activeSheetId={activeSheet?.id ?? ''}
              onSelectSheet={(id) => setActiveSheetId(id)}
              onAddSheet={handleAddSheet}
            />

            <main className="min-w-0 flex-1 p-4 sm:p-6">
              {activeSheet && (
                <div className="space-y-5">
                  <div className="flex flex-col gap-1 border-b border-slate-200 pb-3 sm:flex-row sm:items-baseline sm:justify-between dark:border-slate-800">
                    <div>
                      <h1 className="font-display text-lg font-bold text-slate-900 dark:text-slate-100">
                        {activeSheet.titleBanner || activeSheet.name}
                      </h1>
                      <p className="text-xs text-slate-500 tabular-nums dark:text-slate-400">
                        Hoja: {activeSheet.name} · {activeSheet.columns.length} campos ·{' '}
                        {activeSheet.rows.filter((r) => r.kind === 'data').length} registros ·{' '}
                        {activeSheet.columns.filter((c) => c.type === 'select').length} listas de
                        opciones
                      </p>
                    </div>
                  </div>

                  {viewMode === 'app' && (
                    <AppFormView
                      sheet={activeSheet}
                      onHeaderFieldChange={handleHeaderFieldChange}
                      onCellChange={handleCellChange}
                      onAddRow={handleAddRow}
                      onDuplicateRow={handleDuplicateRow}
                      onDeleteRow={handleDeleteRow}
                    />
                  )}

                  {viewMode === 'grid' && (
                    <SpreadsheetGridView
                      sheet={activeSheet}
                      onHeaderFieldChange={handleHeaderFieldChange}
                      onCellChange={handleCellChange}
                      onAddRow={() => handleAddRow()}
                      onDeleteRow={handleDeleteRow}
                    />
                  )}

                  {viewMode === 'structure' && (
                    <StructureOptionsView
                      sheet={activeSheet}
                      onUpdateColumn={handleUpdateColumn}
                      onAddColumn={handleAddColumn}
                      onRenameSection={handleRenameSection}
                    />
                  )}
                </div>
              )}
            </main>
          </div>
        </div>
      )}

      <SavedWorkbooksModal
        isOpen={savedModalOpen}
        workbooks={savedWorkbooks}
        activeWorkbookId={workbook?.id}
        onClose={() => setSavedModalOpen(false)}
        onSelectWorkbook={(wb) => {
          setWorkbook(wb);
          const firstMain = wb.sheets.find((s) => !s.isCatalogSheet) ?? wb.sheets[0];
          setActiveSheetId(firstMain?.id ?? '');
          setSavedModalOpen(false);
          setViewMode('app');
        }}
        onDeleteWorkbook={(id) => {
          setSavedWorkbooks(deleteSavedWorkbook(id));
        }}
      />
    </div>
  );
}
