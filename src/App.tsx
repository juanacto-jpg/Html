import { useMemo, useRef, useState } from 'react';
import { Camera, ImagePlus, Layers, LayoutGrid, Trash2 } from 'lucide-react';
import type { CameraAspectRatio, LayoutMode, PhotoItem } from './types/photo';
import {
  computeCompressionSavingsPercent,
  formatBytes,
  paginatePhotos,
} from './utils/pageLayout';
import { createSamplePhotoBatch, processImageFile } from './utils/imageProcessor';
import { exportPagesToPdf } from './utils/exportPdf';
import { exportPagesToWord } from './utils/exportWord';
import { INGEMAN_LOGO_URL } from './utils/logoLoader';
import { CameraModal } from './components/CameraModal';
import { PhotoEditorCard } from './components/PhotoEditorCard';
import { PagePreviewSheet } from './components/PagePreviewSheet';
import { FixedBottomBar } from './components/FixedBottomBar';

export default function App() {
  const [photos, setPhotos] = useState<PhotoItem[]>([]);
  const [reportTitle, setReportTitle] = useState('Informe Fotográfico');
  const [layoutMode, setLayoutMode] = useState<LayoutMode>('auto');
  const [mobileView, setMobileView] = useState<'editor' | 'preview'>('editor');
  const [isProcessingImages, setIsProcessingImages] = useState(false);
  const [exportingType, setExportingType] = useState<'pdf' | 'word' | null>(null);
  const [cameraModalOpen, setCameraModalOpen] = useState(false);
  const [cameraAspectRatio, setCameraAspectRatio] = useState<CameraAspectRatio>('3:4');
  const [feedbackMsg, setFeedbackMsg] = useState<{
    tone: 'info' | 'error';
    text: string;
  } | null>(null);

  const galleryInputRef = useRef<HTMLInputElement | null>(null);
  const cameraInputRef = useRef<HTMLInputElement | null>(null);

  const pages = useMemo(() => paginatePhotos(photos, layoutMode), [photos, layoutMode]);

  const totals = useMemo(() => {
    const original = photos.reduce((acc, item) => acc + item.originalBytes, 0);
    const compressed = photos.reduce((acc, item) => acc + item.compressedBytes, 0);
    const savedPct = computeCompressionSavingsPercent(original, compressed);
    const count3x4 = pages.filter((p) => p.format === '3x4').length;
    const count3x3 = pages.filter((p) => p.format === '3x3').length;
    return { original, compressed, savedPct, count3x4, count3x3 };
  }, [photos, pages]);

  async function handleFilesSelected(
    fileList: FileList | null,
    source: 'camera' | 'gallery',
  ) {
    if (!fileList || fileList.length === 0) return;

    setIsProcessingImages(true);
    setFeedbackMsg(null);
    try {
      const files = Array.from(fileList).filter((f) => f.type.startsWith('image/') || !f.type);
      const processed: PhotoItem[] = [];
      for (const file of files) {
        const appliedRatio: CameraAspectRatio =
          source === 'camera' ? cameraAspectRatio : 'original';
        const item = await processImageFile(file, source, '', appliedRatio);
        processed.push(item);
      }
      setPhotos((prev) => [...prev, ...processed]);
      if (processed.length > 0) {
        setFeedbackMsg({
          tone: 'info',
          text: `${processed.length} ${processed.length === 1 ? 'imagen cargada' : 'imágenes cargadas'} y comprimidas al 60% manteniendo su relación de aspecto.`,
        });
      }
    } catch (err) {
      setFeedbackMsg({
        tone: 'error',
        text: err instanceof Error ? err.message : 'No se pudieron procesar las imágenes.',
      });
    } finally {
      setIsProcessingImages(false);
    }
  }

  async function handleCaptureBlob(blob: Blob, appliedAspectRatio: CameraAspectRatio = 'original') {
    setIsProcessingImages(true);
    setFeedbackMsg(null);
    try {
      const item = await processImageFile(blob, 'camera', '', appliedAspectRatio);
      setPhotos((prev) => [...prev, item]);
      setFeedbackMsg({
        tone: 'info',
        text: `Fotografía capturada (${cameraAspectRatio === 'original' ? 'Original' : cameraAspectRatio}) y comprimida al 60%.`,
      });
    } catch (err) {
      setFeedbackMsg({
        tone: 'error',
        text: err instanceof Error ? err.message : 'Error al procesar la captura.',
      });
    } finally {
      setIsProcessingImages(false);
    }
  }

  async function handleLoadSampleBatch() {
    setIsProcessingImages(true);
    setFeedbackMsg(null);
    try {
      const sampleItems = await createSamplePhotoBatch();
      setPhotos(sampleItems);
      setFeedbackMsg({
        tone: 'info',
        text: '12 fotografías de ejemplo cargadas (4:3, 3:4, 1:1 y 16:9) comprimidas al 60%.',
      });
    } catch {
      setFeedbackMsg({
        tone: 'error',
        text: 'No se pudieron generar las imágenes de ejemplo.',
      });
    } finally {
      setIsProcessingImages(false);
    }
  }

  function handleCameraAction() {
    setCameraModalOpen(true);
  }

  function handleCommentChange(id: string, comment: string) {
    setPhotos((prev) => prev.map((item) => (item.id === id ? { ...item, comment } : item)));
  }

  function handleMovePhoto(id: string, direction: 'up' | 'down') {
    setPhotos((prev) => {
      const idx = prev.findIndex((p) => p.id === id);
      if (idx === -1) return prev;
      const targetIdx = direction === 'up' ? idx - 1 : idx + 1;
      if (targetIdx < 0 || targetIdx >= prev.length) return prev;
      const copy = [...prev];
      const [moved] = copy.splice(idx, 1);
      copy.splice(targetIdx, 0, moved);
      return copy;
    });
  }

  function handleDeletePhoto(id: string) {
    setPhotos((prev) => prev.filter((item) => item.id !== id));
  }

  async function handleExportPdf() {
    if (pages.length === 0) return;
    setExportingType('pdf');
    setFeedbackMsg(null);
    try {
      const result = await exportPagesToPdf(pages, reportTitle);
      setFeedbackMsg({
        tone: 'info',
        text: `PDF exportado: ${result.filename} (${formatBytes(result.sizeBytes)}).`,
      });
    } catch (err) {
      setFeedbackMsg({
        tone: 'error',
        text: err instanceof Error ? err.message : 'Error al generar el archivo PDF.',
      });
    } finally {
      setExportingType(null);
    }
  }

  async function handleExportWord() {
    if (pages.length === 0) return;
    setExportingType('word');
    setFeedbackMsg(null);
    try {
      const result = await exportPagesToWord(pages, reportTitle);
      setFeedbackMsg({
        tone: 'info',
        text: `Documento Word exportado: ${result.filename} (${formatBytes(result.sizeBytes)}).`,
      });
    } catch (err) {
      setFeedbackMsg({
        tone: 'error',
        text: err instanceof Error ? err.message : 'Error al generar el archivo Word.',
      });
    } finally {
      setExportingType(null);
    }
  }

  // Precompute starting image index per page for accurate #numbering
  const pageStartIndices = useMemo(() => {
    const starts: number[] = [];
    let running = 0;
    for (const p of pages) {
      starts.push(running);
      running += p.items.length;
    }
    return starts;
  }, [pages]);

  return (
    <div className="min-h-screen bg-stone-50 pb-24 text-stone-900">
      {/* Hidden native inputs for Camera and Gallery */}
      <input
        ref={cameraInputRef}
        type="file"
        accept="image/*"
        capture="environment"
        className="hidden"
        aria-hidden="true"
        onChange={(e) => {
          void handleFilesSelected(e.target.files, 'camera');
          e.target.value = '';
        }}
      />
      <input
        ref={galleryInputRef}
        type="file"
        accept="image/*"
        multiple
        className="hidden"
        aria-hidden="true"
        onChange={(e) => {
          void handleFilesSelected(e.target.files, 'gallery');
          e.target.value = '';
        }}
      />

      {/* Clean Top Bar (3 zones, non-sticky to leave maximum mobile viewport room) */}
      <header className="border-b border-stone-200 bg-white">
        <div className="mx-auto flex h-14 max-w-6xl items-center justify-between gap-8 px-4 sm:px-6">
          <a
            href="#inicio"
            aria-label="Ingeman — FotoPliego"
            className="flex items-center gap-3 whitespace-nowrap shrink-0"
          >
            <img
              src={INGEMAN_LOGO_URL}
              alt="Ingeman — Mantenimiento Industrial"
              className="h-9 w-auto object-contain"
            />
            <span className="font-display text-base font-bold tracking-tight text-[#1B2A4A]">
              FotoPliego
            </span>
          </a>

          <nav className="hidden items-center gap-6 text-sm font-medium text-stone-600 md:flex">
            <a href="#configuracion" className="hover:text-stone-900 whitespace-nowrap shrink-0">
              Configuración
            </a>
            <a href="#editor" className="hover:text-stone-900 whitespace-nowrap shrink-0">
              Imágenes y comentarios
            </a>
            <a href="#vista-paginas" className="hover:text-stone-900 whitespace-nowrap shrink-0">
              Vista de páginas
            </a>
          </nav>

          <div className="flex items-center gap-3 shrink-0">
            {photos.length > 0 ? (
              <button
                type="button"
                onClick={() => {
                  setPhotos([]);
                  setFeedbackMsg(null);
                }}
                className="inline-flex min-h-[40px] items-center gap-1.5 rounded-lg border border-stone-200 bg-white px-3 py-1.5 text-xs font-medium text-stone-700 transition-colors hover:bg-stone-100 whitespace-nowrap shrink-0"
              >
                <Trash2 className="h-3.5 w-3.5" />
                Vaciar lista
              </button>
            ) : (
              <button
                type="button"
                onClick={handleLoadSampleBatch}
                disabled={isProcessingImages}
                className="inline-flex min-h-[40px] items-center gap-1.5 rounded-lg bg-stone-900 px-3.5 py-1.5 text-xs font-medium text-white transition-colors hover:bg-stone-800 disabled:opacity-50 whitespace-nowrap shrink-0"
              >
                <LayoutGrid className="h-3.5 w-3.5" />
                Cargar ejemplo
              </button>
            )}
          </div>
        </div>
      </header>

      <main id="inicio" className="mx-auto max-w-6xl px-4 pt-6 sm:px-6 sm:pt-8">
        {/* Document Controls & Format Toolbar */}
        <section
          id="configuracion"
          className="rounded-2xl border border-stone-200 bg-white p-4 sm:p-6"
        >
          <div className="flex flex-col gap-5 lg:flex-row lg:items-end lg:justify-between">
            <div className="min-w-0 flex-1 space-y-1.5">
              <h1 className="font-display text-xl font-bold tracking-tight text-stone-900 sm:text-2xl">
                Láminas fotográficas adaptables 3×4 y 3×3
              </h1>
              <p className="text-sm text-stone-600">
                Cada imagen conserva su relación de aspecto original, se comprime al 60% sin perder
                nitidez y ajusta la página a 3×4 o 3×3 según la extensión de los comentarios.
              </p>
            </div>

            <div className="flex flex-col gap-3 sm:flex-row sm:items-end">
              <div className="sm:w-60">
                <label
                  htmlFor="report-title-input"
                  className="mb-1 block text-xs font-medium text-stone-700"
                >
                  Título del documento
                </label>
                <input
                  id="report-title-input"
                  type="text"
                  value={reportTitle}
                  onChange={(e) => setReportTitle(e.target.value)}
                  placeholder="Informe Fotográfico"
                  className="w-full rounded-lg border border-stone-300 bg-stone-50/70 px-3 py-2 text-sm text-stone-900 focus:border-blue-700 focus:bg-white focus:outline-none"
                />
              </div>

              <div>
                <span className="mb-1 block text-xs font-medium text-stone-700">
                  Formato de página
                </span>
                <div
                  role="group"
                  aria-label="Selector de formato de página"
                  className="inline-flex rounded-lg bg-stone-100 p-1"
                >
                  {(
                    [
                      { id: 'auto', label: 'Auto (3×4 / 3×3)' },
                      { id: '3x4', label: '3×4' },
                      { id: '3x3', label: '3×3' },
                    ] as const
                  ).map((option) => (
                    <button
                      key={option.id}
                      type="button"
                      onClick={() => setLayoutMode(option.id)}
                      className={`min-h-[36px] rounded-md px-3 py-1.5 text-xs font-medium transition-colors whitespace-nowrap shrink-0 ${
                        layoutMode === option.id
                          ? 'bg-white text-stone-900 shadow-xs'
                          : 'text-stone-600 hover:text-stone-900'
                      }`}
                    >
                      {option.label}
                    </button>
                  ))}
                </div>
              </div>
            </div>
          </div>

          {/* Unboxed summary line */}
          <div className="mt-4 flex flex-wrap items-center gap-x-3 gap-y-1 border-t border-stone-100 pt-3 text-xs text-stone-600 tabular-nums">
            <span>
              <strong className="font-semibold text-stone-900">{photos.length}</strong>{' '}
              {photos.length === 1 ? 'imagen' : 'imágenes'}
            </span>
            <span aria-hidden="true">·</span>
            <span>
              <strong className="font-semibold text-stone-900">{pages.length}</strong>{' '}
              {pages.length === 1 ? 'página' : 'páginas'}
              {pages.length > 0
                ? ` (${totals.count3x4} en 3×4, ${totals.count3x3} en 3×3)`
                : ''}
            </span>
            <span aria-hidden="true">·</span>
            <span>Compresión JPEG 60%</span>
            {photos.length > 0 && (
              <>
                <span aria-hidden="true">·</span>
                <span>
                  Peso total: <strong className="text-stone-900">{formatBytes(totals.compressed)}</strong>
                  {totals.savedPct > 0 ? ` (-${totals.savedPct}%)` : ''}
                </span>
              </>
            )}
          </div>

          {feedbackMsg && (
            <div
              role="status"
              className={`mt-3 rounded-lg border px-3.5 py-2.5 text-xs font-medium ${
                feedbackMsg.tone === 'error'
                  ? 'border-red-200 bg-red-50 text-red-800'
                  : 'border-blue-200 bg-blue-50 text-blue-900'
              }`}
            >
              {feedbackMsg.text}
            </div>
          )}
        </section>

        {photos.length === 0 ? (
          /* Clean Empty State */
          <section className="mt-6 rounded-2xl border border-dashed border-stone-300 bg-white px-6 py-14 text-center sm:py-20">
            <div className="mx-auto max-w-md space-y-4">
              <div className="mx-auto flex h-12 w-12 items-center justify-center rounded-xl bg-stone-100 text-stone-700">
                <Layers className="h-6 w-6" />
              </div>
              <h2 className="font-display text-lg font-semibold text-stone-900">
                Carga tus primeras fotografías
              </h2>
              <p className="text-sm text-stone-600">
                Usa los botones fijos inferiores de <strong>Cámara</strong> o{' '}
                <strong>Galería</strong> para añadir fotos, escribir sus comentarios y exportarlas en
                láminas 3×4 o 3×3 a PDF y Word.
              </p>
              <div className="flex flex-wrap items-center justify-center gap-3 pt-2">
                <button
                  type="button"
                  onClick={handleCameraAction}
                  disabled={isProcessingImages}
                  className="inline-flex min-h-[44px] items-center gap-2 rounded-xl bg-blue-700 px-4 py-2 text-sm font-medium text-white transition-colors hover:bg-blue-800 whitespace-nowrap"
                >
                  <Camera className="h-4 w-4" />
                  Desde cámara
                </button>
                <button
                  type="button"
                  onClick={() => galleryInputRef.current?.click()}
                  disabled={isProcessingImages}
                  className="inline-flex min-h-[44px] items-center gap-2 rounded-xl border border-stone-300 bg-white px-4 py-2 text-sm font-medium text-stone-800 transition-colors hover:bg-stone-50 whitespace-nowrap"
                >
                  <ImagePlus className="h-4 w-4" />
                  Desde galería
                </button>
                <button
                  type="button"
                  onClick={handleLoadSampleBatch}
                  disabled={isProcessingImages}
                  className="inline-flex min-h-[44px] items-center gap-2 rounded-xl border border-stone-200 bg-stone-100 px-4 py-2 text-sm font-medium text-stone-700 transition-colors hover:bg-stone-200 whitespace-nowrap"
                >
                  <LayoutGrid className="h-4 w-4" />
                  Probar con 12 fotos
                </button>
              </div>
            </div>
          </section>
        ) : (
          <>
            {/* Mobile view switcher (< lg) */}
            <div className="mt-5 flex rounded-xl bg-stone-200/70 p-1 lg:hidden">
              <button
                type="button"
                onClick={() => setMobileView('editor')}
                className={`min-h-[40px] flex-1 rounded-lg px-3 py-1.5 text-xs font-semibold transition-colors whitespace-nowrap ${
                  mobileView === 'editor'
                    ? 'bg-white text-stone-900 shadow-xs'
                    : 'text-stone-600'
                }`}
              >
                Imágenes y comentarios ({photos.length})
              </button>
              <button
                type="button"
                onClick={() => setMobileView('preview')}
                className={`min-h-[40px] flex-1 rounded-lg px-3 py-1.5 text-xs font-semibold transition-colors whitespace-nowrap ${
                  mobileView === 'preview'
                    ? 'bg-white text-stone-900 shadow-xs'
                    : 'text-stone-600'
                }`}
              >
                Vista de páginas ({pages.length})
              </button>
            </div>

            <div className="mt-6 grid grid-cols-1 gap-8 lg:grid-cols-12 lg:items-start">
              {/* Photo list & comment editors */}
              <section
                id="editor"
                className={`space-y-3 lg:col-span-5 ${
                  mobileView === 'editor' ? 'block' : 'hidden lg:block'
                }`}
              >
                <div className="flex items-center justify-between">
                  <h2 className="font-display text-base font-semibold text-stone-900">
                    Imágenes cargadas y comentarios
                  </h2>
                  <span className="font-mono text-xs text-stone-500 tabular-nums">
                    {photos.length} {photos.length === 1 ? 'elemento' : 'elementos'}
                  </span>
                </div>

                <div className="space-y-3">
                  {photos.map((photo, idx) => (
                    <PhotoEditorCard
                      key={photo.id}
                      photo={photo}
                      index={idx}
                      total={photos.length}
                      onCommentChange={handleCommentChange}
                      onMove={handleMovePhoto}
                      onDelete={handleDeletePhoto}
                    />
                  ))}
                </div>
              </section>

              {/* Live paginated A4 preview */}
              <section
                id="vista-paginas"
                className={`space-y-5 lg:col-span-7 ${
                  mobileView === 'preview' ? 'block' : 'hidden lg:block'
                }`}
              >
                <div className="flex items-center justify-between">
                  <h2 className="font-display text-base font-semibold text-stone-900">
                    Vista previa del documento (3×4 / 3×3)
                  </h2>
                  <span className="font-mono text-xs text-stone-500 tabular-nums">
                    {pages.length} {pages.length === 1 ? 'hoja A4' : 'hojas A4'}
                  </span>
                </div>

                <div className="space-y-6">
                  {pages.map((page, idx) => (
                    <PagePreviewSheet
                      key={`page-${page.pageNumber}-${page.format}`}
                      page={page}
                      totalPages={pages.length}
                      reportTitle={reportTitle}
                      startIndex={pageStartIndices[idx] ?? 0}
                    />
                  ))}
                </div>
              </section>
            </div>
          </>
        )}
      </main>

      <FixedBottomBar
        hasPhotos={photos.length > 0}
        isProcessingImages={isProcessingImages}
        exportingType={exportingType}
        onCameraClick={handleCameraAction}
        onGalleryClick={() => galleryInputRef.current?.click()}
        onExportPdf={handleExportPdf}
        onExportWord={handleExportWord}
      />

      <CameraModal
        isOpen={cameraModalOpen}
        aspectRatio={cameraAspectRatio}
        onAspectRatioChange={setCameraAspectRatio}
        onClose={() => setCameraModalOpen(false)}
        onCaptureBlob={handleCaptureBlob}
        onFallbackNativeInput={() => cameraInputRef.current?.click()}
      />
    </div>
  );
}
