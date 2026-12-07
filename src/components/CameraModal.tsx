import { useEffect, useMemo, useRef, useState } from 'react';
import { Camera, FolderOpen, Grid3X3, RefreshCw, SlidersHorizontal, X } from 'lucide-react';
import type { CameraAspectRatio } from '../types/photo';
import { computeCenterCropRect, fitInsideBox, parseCameraAspectRatio } from '../utils/pageLayout';

interface CameraModalProps {
  isOpen: boolean;
  aspectRatio: CameraAspectRatio;
  onAspectRatioChange: (ratio: CameraAspectRatio) => void;
  onClose: () => void;
  onCaptureBlob: (blob: Blob, appliedAspectRatio: CameraAspectRatio) => Promise<void>;
  onFallbackNativeInput: () => void;
}

const ASPECT_OPTIONS: ReadonlyArray<{
  id: CameraAspectRatio;
  label: string;
  hint: string;
}> = [
  { id: '3:4', label: '3:4', hint: 'Vertical' },
  { id: '1:1', label: '1:1', hint: 'Cuadrada' },
  { id: '9:16', label: '9:16', hint: 'Completa' },
  { id: '4:3', label: '4:3', hint: 'Clásica' },
  { id: '16:9', label: '16:9', hint: 'Panorámica' },
  { id: 'original', label: 'Original', hint: 'Sensor' },
];

export function CameraModal({
  isOpen,
  aspectRatio,
  onAspectRatioChange,
  onClose,
  onCaptureBlob,
  onFallbackNativeInput,
}: CameraModalProps) {
  const videoRef = useRef<HTMLVideoElement | null>(null);
  const streamRef = useRef<MediaStream | null>(null);
  const stageRef = useRef<HTMLDivElement | null>(null);

  const [facingMode, setFacingMode] = useState<'environment' | 'user'>('environment');
  const [showSettings, setShowSettings] = useState(true);
  const [showGrid, setShowGrid] = useState(true);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);
  const [isCapturing, setIsCapturing] = useState(false);
  const [hasStream, setHasStream] = useState(false);
  const [videoDims, setVideoDims] = useState<{ width: number; height: number }>({
    width: 1280,
    height: 720,
  });
  const [stageSize, setStageSize] = useState<{ width: number; height: number }>({
    width: 360,
    height: 480,
  });

  useEffect(() => {
    if (!isOpen) return;

    const stageEl = stageRef.current;
    if (!stageEl) return;

    const updateSize = () => {
      const rect = stageEl.getBoundingClientRect();
      // Leave room for stage padding (24px total on mobile, 40px on larger viewports)
      const pad = rect.width < 640 ? 24 : 40;
      setStageSize({
        width: Math.max(120, Math.floor(rect.width - pad)),
        height: Math.max(120, Math.floor(rect.height - pad)),
      });
    };

    updateSize();
    const observer = new ResizeObserver(updateSize);
    observer.observe(stageEl);

    return () => observer.disconnect();
  }, [isOpen, showSettings]);

  useEffect(() => {
    if (!isOpen) {
      return;
    }

    let cancelled = false;
    setErrorMsg(null);
    setHasStream(false);

    async function startCamera() {
      if (!navigator.mediaDevices || !navigator.mediaDevices.getUserMedia) {
        setErrorMsg(
          'Este navegador no permite vista previa en vivo. Selecciona el aspecto arriba y usa la cámara nativa o archivo.',
        );
        return;
      }

      try {
        const stream = await navigator.mediaDevices.getUserMedia({
          video: {
            facingMode: { ideal: facingMode },
            width: { ideal: 1920 },
            height: { ideal: 1080 },
          },
          audio: false,
        });

        if (cancelled) {
          stream.getTracks().forEach((t) => t.stop());
          return;
        }

        streamRef.current = stream;
        const video = videoRef.current;
        if (video) {
          video.srcObject = stream;
          const handleMetadata = () => {
            if (video.videoWidth > 0 && video.videoHeight > 0) {
              setVideoDims({ width: video.videoWidth, height: video.videoHeight });
            }
          };
          video.addEventListener('loadedmetadata', handleMetadata, { once: true });
          await video.play().catch(() => {});
          if (video.videoWidth > 0 && video.videoHeight > 0) {
            setVideoDims({ width: video.videoWidth, height: video.videoHeight });
          }
          setHasStream(true);
        }
      } catch {
        if (!cancelled) {
          setHasStream(false);
          setErrorMsg(
            'No se pudo activar la cámara en vivo. Puedes ajustar la relación de aspecto aquí y usar la cámara nativa o archivo.',
          );
        }
      }
    }

    startCamera();

    return () => {
      cancelled = true;
      setHasStream(false);
      if (streamRef.current) {
        streamRef.current.getTracks().forEach((t) => t.stop());
        streamRef.current = null;
      }
    };
  }, [isOpen, facingMode]);

  const frameDimensions = useMemo(() => {
    const parsedRatio = parseCameraAspectRatio(aspectRatio);
    const ratio =
      parsedRatio ?? (videoDims.width > 0 && videoDims.height > 0 ? videoDims.width / videoDims.height : 4 / 3);
    const fit = fitInsideBox(ratio * 1000, 1000, stageSize.width, stageSize.height);
    return {
      width: Math.max(120, Math.round(fit.width)),
      height: Math.max(120, Math.round(fit.height)),
    };
  }, [aspectRatio, videoDims.width, videoDims.height, stageSize.width, stageSize.height]);

  const expectedCrop = useMemo(
    () => computeCenterCropRect(videoDims.width, videoDims.height, aspectRatio),
    [videoDims.width, videoDims.height, aspectRatio],
  );

  if (!isOpen) {
    return null;
  }

  async function handleTakePhoto() {
    const video = videoRef.current;
    if (!video || !video.videoWidth || !video.videoHeight) {
      return;
    }

    setIsCapturing(true);
    try {
      const crop = computeCenterCropRect(video.videoWidth, video.videoHeight, aspectRatio);
      const canvas = document.createElement('canvas');
      canvas.width = crop.width;
      canvas.height = crop.height;
      const ctx = canvas.getContext('2d');
      if (!ctx) return;

      if (facingMode === 'user') {
        ctx.translate(canvas.width, 0);
        ctx.scale(-1, 1);
      }

      ctx.drawImage(
        video,
        crop.x,
        crop.y,
        crop.width,
        crop.height,
        0,
        0,
        canvas.width,
        canvas.height,
      );

      const blob = await new Promise<Blob | null>((resolve) =>
        canvas.toBlob((b) => resolve(b), 'image/jpeg', 0.92),
      );
      if (blob) {
        await onCaptureBlob(blob, 'original');
        onClose();
      }
    } finally {
      setIsCapturing(false);
    }
  }

  const activeAspectLabel =
    ASPECT_OPTIONS.find((item) => item.id === aspectRatio)?.label ?? '3:4';

  return (
    <div
      data-testid="fullscreen-camera-modal"
      className="fixed inset-0 z-50 flex flex-col bg-stone-950 text-white"
      role="dialog"
      aria-modal="true"
      aria-labelledby="camera-modal-title"
    >
      {/* Top Full-Screen Camera Bar */}
      <header className="flex shrink-0 items-center justify-between gap-3 border-b border-white/10 bg-stone-950/95 px-4 py-2.5 sm:px-6">
        <div className="flex min-w-0 items-center gap-3">
          <div className="flex h-9 w-9 shrink-0 items-center justify-center rounded-lg bg-blue-600/20 text-blue-400">
            <Camera className="h-4 w-4" />
          </div>
          <div className="min-w-0">
            <div className="flex items-center gap-2">
              <h2 id="camera-modal-title" className="truncate text-sm font-semibold text-white">
                Cámara
              </h2>
              <span
                data-testid="camera-active-aspect-badge"
                className="rounded bg-blue-600/25 px-1.5 py-0.5 font-mono text-[11px] font-semibold text-blue-300 tabular-nums"
              >
                {activeAspectLabel}
              </span>
            </div>
            <p className="truncate font-mono text-[11px] text-stone-400 tabular-nums">
              {hasStream
                ? `${expectedCrop.width}×${expectedCrop.height} px · 60%`
                : `${activeAspectLabel} · JPEG 60%`}
            </p>
          </div>
        </div>

        <div className="flex shrink-0 items-center gap-2">
          <button
            type="button"
            onClick={() => setShowSettings((prev) => !prev)}
            aria-expanded={showSettings}
            className={`inline-flex min-h-[40px] items-center gap-1.5 rounded-lg border px-3 py-1.5 text-xs font-medium transition-colors whitespace-nowrap shrink-0 ${
              showSettings
                ? 'border-blue-500/60 bg-blue-600/20 text-blue-200'
                : 'border-white/15 bg-white/5 text-stone-200 hover:bg-white/10'
            }`}
          >
            <SlidersHorizontal className="h-3.5 w-3.5" />
            Configuración
          </button>

          <button
            type="button"
            onClick={onClose}
            aria-label="Cerrar cámara"
            className="flex min-h-[40px] min-w-[40px] items-center justify-center rounded-lg border border-white/15 bg-white/5 text-stone-300 transition-colors hover:bg-white/15 hover:text-white focus-visible:outline-2 focus-visible:outline-blue-500"
          >
            <X className="h-5 w-5" />
          </button>
        </div>
      </header>

      {/* Configuration Panel (visible by default so user can immediately switch 3:4, 1:1, 9:16, etc.) */}
      {showSettings && (
        <section
          data-testid="camera-config-panel"
          aria-label="Configuración de cámara"
          className="shrink-0 border-b border-white/10 bg-stone-900/95 px-4 py-3 sm:px-6"
        >
          <div className="mx-auto flex max-w-4xl flex-col gap-3 sm:flex-row sm:items-center sm:justify-between">
            <div className="space-y-1.5">
              <span className="block text-[11px] font-medium uppercase tracking-wider text-stone-400">
                Relación de aspecto de la fotografía
              </span>
              <div
                role="group"
                aria-label="Relación de aspecto de la fotografía"
                className="flex flex-wrap items-center gap-1.5"
              >
                {ASPECT_OPTIONS.map((option) => {
                  const isActive = aspectRatio === option.id;
                  return (
                    <button
                      key={option.id}
                      type="button"
                      data-testid={`camera-aspect-${option.id}`}
                      aria-pressed={isActive}
                      onClick={() => onAspectRatioChange(option.id)}
                      className={`inline-flex min-h-[38px] items-center gap-1.5 rounded-lg px-3 py-1.5 text-xs font-semibold transition-colors whitespace-nowrap shrink-0 ${
                        isActive
                          ? 'bg-blue-600 text-white shadow-xs ring-1 ring-blue-400'
                          : 'bg-stone-800 text-stone-200 hover:bg-stone-700'
                      }`}
                    >
                      <span className="font-mono tabular-nums">{option.label}</span>
                      <span
                        className={`text-[10px] font-normal ${
                          isActive ? 'text-blue-100' : 'text-stone-400'
                        }`}
                      >
                        {option.hint}
                      </span>
                    </button>
                  );
                })}
              </div>
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <button
                type="button"
                onClick={() =>
                  setFacingMode((prev) => (prev === 'environment' ? 'user' : 'environment'))
                }
                className="inline-flex min-h-[38px] items-center gap-1.5 rounded-lg border border-white/15 bg-stone-800 px-3 py-1.5 text-xs font-medium text-stone-200 transition-colors hover:bg-stone-700 whitespace-nowrap shrink-0"
              >
                <RefreshCw className="h-3.5 w-3.5" />
                Lente: {facingMode === 'environment' ? 'Trasera' : 'Frontal'}
              </button>

              <button
                type="button"
                aria-pressed={showGrid}
                onClick={() => setShowGrid((prev) => !prev)}
                className={`inline-flex min-h-[38px] items-center gap-1.5 rounded-lg border px-3 py-1.5 text-xs font-medium transition-colors whitespace-nowrap shrink-0 ${
                  showGrid
                    ? 'border-blue-500/60 bg-blue-600/20 text-blue-200'
                    : 'border-white/15 bg-stone-800 text-stone-300 hover:bg-stone-700'
                }`}
              >
                <Grid3X3 className="h-3.5 w-3.5" />
                Cuadrícula
              </button>
            </div>
          </div>
        </section>
      )}

      {/* Full-Screen Live Viewfinder Stage */}
      <div
        ref={stageRef}
        className="relative flex min-h-0 flex-1 items-center justify-center overflow-hidden bg-black p-3 sm:p-5"
      >
        <div
          data-testid="camera-viewfinder-frame"
          data-aspect={aspectRatio}
          style={{
            width: `${frameDimensions.width}px`,
            height: `${frameDimensions.height}px`,
          }}
          className="relative overflow-hidden rounded-xl border border-white/25 bg-stone-900 shadow-2xl transition-[width,height] duration-200"
        >
          {errorMsg ? (
            <div className="flex h-full w-full flex-col items-center justify-center p-3 text-center sm:p-5">
              <Camera className="mb-2.5 h-7 w-7 shrink-0 text-stone-400" />
              <p className="max-w-xs text-[11px] leading-relaxed text-stone-300 sm:text-sm">
                {errorMsg}
              </p>
              <button
                type="button"
                onClick={() => {
                  onClose();
                  onFallbackNativeInput();
                }}
                className="mt-3.5 inline-flex min-h-[40px] max-w-full items-center justify-center gap-1.5 rounded-xl bg-blue-600 px-3 py-2 text-center text-xs font-semibold leading-tight text-white transition-colors hover:bg-blue-700 sm:px-4 sm:text-sm"
              >
                <FolderOpen className="h-4 w-4 shrink-0" />
                <span>Cámara nativa ({activeAspectLabel})</span>
              </button>
            </div>
          ) : (
            <>
              <video
                ref={videoRef}
                playsInline
                muted
                className={`h-full w-full object-cover ${facingMode === 'user' ? 'scale-x-[-1]' : ''}`}
              />

              {/* Rule-of-thirds composition grid */}
              {showGrid && (
                <div
                  aria-hidden="true"
                  className="pointer-events-none absolute inset-0 grid grid-cols-3 grid-rows-3"
                >
                  <div className="border-r border-b border-white/20" />
                  <div className="border-r border-b border-white/20" />
                  <div className="border-b border-white/20" />
                  <div className="border-r border-b border-white/20" />
                  <div className="border-r border-b border-white/20" />
                  <div className="border-b border-white/20" />
                  <div className="border-r border-white/20" />
                  <div className="border-r border-white/20" />
                  <div />
                </div>
              )}

              {/* Framing badge */}
              <div className="pointer-events-none absolute top-2.5 left-2.5 rounded bg-black/60 px-2 py-0.5 font-mono text-[11px] font-semibold text-white backdrop-blur-xs tabular-nums">
                {activeAspectLabel}
              </div>
            </>
          )}
        </div>
      </div>

      {/* Bottom Shutter & Action Bar */}
      <footer className="shrink-0 border-t border-white/10 bg-stone-950/95 px-4 py-3.5 sm:px-6">
        <div className="mx-auto flex max-w-xl items-center justify-between gap-4">
          <button
            type="button"
            onClick={() => {
              onClose();
              onFallbackNativeInput();
            }}
            className="inline-flex min-h-[44px] items-center gap-2 rounded-xl border border-white/15 bg-stone-900 px-3.5 py-2 text-xs font-medium text-stone-200 transition-colors hover:bg-stone-800 whitespace-nowrap sm:text-sm"
          >
            <FolderOpen className="h-4 w-4" />
            Archivo
          </button>

          <button
            type="button"
            onClick={handleTakePhoto}
            disabled={!hasStream || isCapturing}
            aria-label="Tomar foto"
            className="group relative flex h-16 w-16 shrink-0 items-center justify-center rounded-full border-4 border-white bg-white/15 transition-transform active:scale-95 disabled:cursor-not-allowed disabled:opacity-40"
          >
            <span className="h-12 w-12 rounded-full bg-white transition-transform group-hover:scale-95" />
          </button>

          <button
            type="button"
            onClick={() =>
              setFacingMode((prev) => (prev === 'environment' ? 'user' : 'environment'))
            }
            className="inline-flex min-h-[44px] items-center gap-2 rounded-xl border border-white/15 bg-stone-900 px-3.5 py-2 text-xs font-medium text-stone-200 transition-colors hover:bg-stone-800 whitespace-nowrap sm:text-sm"
          >
            <RefreshCw className="h-4 w-4" />
            Lente
          </button>
        </div>
      </footer>
    </div>
  );
}
