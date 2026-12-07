import { Camera, FileDown, FileText, ImagePlus, Loader2 } from 'lucide-react';

interface FixedBottomBarProps {
  hasPhotos: boolean;
  isProcessingImages: boolean;
  exportingType: 'pdf' | 'word' | null;
  onCameraClick: () => void;
  onGalleryClick: () => void;
  onExportPdf: () => void;
  onExportWord: () => void;
}

export function FixedBottomBar({
  hasPhotos,
  isProcessingImages,
  exportingType,
  onCameraClick,
  onGalleryClick,
  onExportPdf,
  onExportWord,
}: FixedBottomBarProps) {
  const isExportDisabled = !hasPhotos || isProcessingImages || exportingType !== null;

  return (
    <nav
      aria-label="Acciones principales fijas"
      data-testid="fixed-bottom-bar"
      className="fixed bottom-0 left-0 right-0 z-40 border-t border-stone-200 bg-white/95 backdrop-blur-md"
    >
      <div className="mx-auto grid max-w-6xl grid-cols-4 gap-2 px-3 py-2 sm:gap-3 sm:px-6">
        <button
          type="button"
          onClick={onCameraClick}
          disabled={isProcessingImages}
          aria-label="Cargar imagen desde cámara"
          className="flex min-h-[44px] items-center justify-center gap-2 rounded-xl bg-blue-700 px-2 py-2 text-xs font-semibold text-white transition-colors hover:bg-blue-800 active:scale-[0.98] disabled:opacity-50 sm:px-4 sm:text-sm whitespace-nowrap shrink-0 focus-visible:outline-2 focus-visible:outline-blue-700"
        >
          <Camera className="h-4 w-4 shrink-0" />
          <span>Cámara</span>
        </button>

        <button
          type="button"
          onClick={onGalleryClick}
          disabled={isProcessingImages}
          aria-label="Cargar imágenes desde galería"
          className="flex min-h-[44px] items-center justify-center gap-2 rounded-xl border border-stone-300 bg-stone-900 px-2 py-2 text-xs font-semibold text-white transition-colors hover:bg-stone-800 active:scale-[0.98] disabled:opacity-50 sm:px-4 sm:text-sm whitespace-nowrap shrink-0 focus-visible:outline-2 focus-visible:outline-blue-700"
        >
          <ImagePlus className="h-4 w-4 shrink-0" />
          <span>Galería</span>
        </button>

        <button
          type="button"
          onClick={onExportPdf}
          disabled={isExportDisabled}
          aria-label="Exportar a PDF"
          className="flex min-h-[44px] items-center justify-center gap-2 rounded-xl border border-red-200 bg-red-700 px-2 py-2 text-xs font-semibold text-white transition-colors hover:bg-red-800 active:scale-[0.98] disabled:border-stone-200 disabled:bg-stone-200 disabled:text-stone-400 sm:px-4 sm:text-sm whitespace-nowrap shrink-0 focus-visible:outline-2 focus-visible:outline-blue-700"
        >
          {exportingType === 'pdf' ? (
            <Loader2 className="h-4 w-4 shrink-0 animate-spin" />
          ) : (
            <FileDown className="h-4 w-4 shrink-0" />
          )}
          <span>PDF</span>
        </button>

        <button
          type="button"
          onClick={onExportWord}
          disabled={isExportDisabled}
          aria-label="Exportar a Word"
          className="flex min-h-[44px] items-center justify-center gap-2 rounded-xl border border-sky-200 bg-sky-700 px-2 py-2 text-xs font-semibold text-white transition-colors hover:bg-sky-800 active:scale-[0.98] disabled:border-stone-200 disabled:bg-stone-200 disabled:text-stone-400 sm:px-4 sm:text-sm whitespace-nowrap shrink-0 focus-visible:outline-2 focus-visible:outline-blue-700"
        >
          {exportingType === 'word' ? (
            <Loader2 className="h-4 w-4 shrink-0 animate-spin" />
          ) : (
            <FileText className="h-4 w-4 shrink-0" />
          )}
          <span>Word</span>
        </button>
      </div>
    </nav>
  );
}
