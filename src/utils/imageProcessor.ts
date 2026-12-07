import type { CameraAspectRatio, PhotoItem } from '../types/photo';
import { COMPRESSION_QUALITY, computeCenterCropRect } from './pageLayout';

const MAX_DIMENSION_PX = 1920;

function createId(): string {
  if (typeof crypto !== 'undefined' && typeof crypto.randomUUID === 'function') {
    return crypto.randomUUID();
  }
  return `photo-${Date.now()}-${Math.random().toString(36).slice(2, 9)}`;
}

async function loadImageElement(sourceUrl: string): Promise<HTMLImageElement> {
  return new Promise((resolve, reject) => {
    const img = new Image();
    img.onload = () => resolve(img);
    img.onerror = () => reject(new Error('No se pudo decodificar la imagen'));
    img.src = sourceUrl;
  });
}

function canvasToBlob(canvas: HTMLCanvasElement, quality: number): Promise<Blob> {
  return new Promise((resolve, reject) => {
    canvas.toBlob(
      (blob) => {
        if (!blob) {
          reject(new Error('Error al comprimir la imagen'));
          return;
        }
        resolve(blob);
      },
      'image/jpeg',
      quality,
    );
  });
}

function blobToDataUrl(blob: Blob): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => {
      if (typeof reader.result === 'string') {
        resolve(reader.result);
      } else {
        reject(new Error('No se pudo leer la imagen comprimida'));
      }
    };
    reader.onerror = () => reject(new Error('Error leyendo datos de imagen'));
    reader.readAsDataURL(blob);
  });
}

/**
 * Compresses an uploaded image file/blob at 60% JPEG quality while keeping
 * crisp visual clarity and preserving its exact natural aspect ratio.
 */
export async function processImageFile(
  file: Blob & { name?: string },
  source: 'camera' | 'gallery' | 'sample',
  initialComment = '',
  targetAspectRatio: CameraAspectRatio = 'original',
): Promise<PhotoItem> {
  const objectUrl = URL.createObjectURL(file);

  try {
    const img = await loadImageElement(objectUrl);
    const naturalWidth = img.naturalWidth || img.width;
    const naturalHeight = img.naturalHeight || img.height;

    if (!naturalWidth || !naturalHeight) {
      throw new Error('Dimensiones de imagen inválidas');
    }

    const crop = computeCenterCropRect(naturalWidth, naturalHeight, targetAspectRatio);

    // Preserve exact target aspect ratio; cap only oversized multi-megapixel images
    const longestSide = Math.max(crop.width, crop.height);
    const scale = longestSide > MAX_DIMENSION_PX ? MAX_DIMENSION_PX / longestSide : 1;
    const targetWidth = Math.max(1, Math.round(crop.width * scale));
    const targetHeight = Math.max(1, Math.round(crop.height * scale));

    const canvas = document.createElement('canvas');
    canvas.width = targetWidth;
    canvas.height = targetHeight;

    const ctx = canvas.getContext('2d');
    if (!ctx) {
      throw new Error('No se pudo inicializar el lienzo de compresión');
    }

    // Fill white background so transparent PNGs convert cleanly to JPEG
    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(0, 0, targetWidth, targetHeight);
    ctx.imageSmoothingEnabled = true;
    ctx.imageSmoothingQuality = 'high';
    ctx.drawImage(
      img,
      crop.x,
      crop.y,
      crop.width,
      crop.height,
      0,
      0,
      targetWidth,
      targetHeight,
    );

    const compressedBlob = await canvasToBlob(canvas, COMPRESSION_QUALITY);
    const dataUrl = await blobToDataUrl(compressedBlob);

    const fileName =
      typeof file.name === 'string' && file.name.trim().length > 0
        ? file.name
        : `foto-${new Date().toISOString().slice(11, 19).replace(/:/g, '')}.jpg`;

    return {
      id: createId(),
      name: fileName,
      dataUrl,
      width: targetWidth,
      height: targetHeight,
      aspectRatio: targetWidth / targetHeight,
      originalBytes: file.size || compressedBlob.size,
      compressedBytes: compressedBlob.size,
      comment: initialComment,
      source,
      createdAt: Date.now(),
    };
  } finally {
    URL.revokeObjectURL(objectUrl);
  }
}

/**
 * Generates 12 deterministic sample photos with varied aspect ratios
 * (landscape 16:9, portrait 3:4, square 1:1, classic 4:3) compressed at 60%
 * so users can preview the 3x4 / 3x3 layout and test exports immediately.
 */
export async function createSamplePhotoBatch(): Promise<PhotoItem[]> {
  const specs: Array<{
    title: string;
    w: number;
    h: number;
    palette: [string, string, string];
    comment: string;
  }> = [
    {
      title: 'Fachada Norte',
      w: 1200,
      h: 900,
      palette: ['#1E3A5F', '#4B79A1', '#E8EEF5'],
      comment: 'Vista general de fachada norte (4:3).',
    },
    {
      title: 'Columna Estructural',
      w: 900,
      h: 1200,
      palette: ['#2C3E50', '#607D8B', '#ECEFF1'],
      comment: 'Detalle vertical de refuerzo en columna (3:4).',
    },
    {
      title: 'Tablero Principal',
      w: 1000,
      h: 1000,
      palette: ['#1B4332', '#40916C', '#E9F5EE'],
      comment: 'Inspección de tablero eléctrico (1:1).',
    },
    {
      title: 'Panorámica Cubierta',
      w: 1280,
      h: 720,
      palette: ['#3B2F2F', '#8D6E63', '#F5EFEA'],
      comment: 'Vista panorámica de cubierta metálica (16:9).',
    },
    {
      title: 'Acceso Vehicular',
      w: 1200,
      h: 900,
      palette: ['#2D3748', '#718096', '#EDF2F7'],
      comment: 'Señalética instalada en acceso.',
    },
    {
      title: 'Ducto Ventilación',
      w: 900,
      h: 1200,
      palette: ['#1F2937', '#4B5563', '#F3F4F6'],
      comment: 'Anclaje superior revisado.',
    },
    {
      title: 'Válvula Sector B',
      w: 1000,
      h: 1000,
      palette: ['#312E81', '#6366F1', '#EEF2FF'],
      comment: 'Prueba de presión conforme.',
    },
    {
      title: 'Canaleta Perimetral',
      w: 1280,
      h: 720,
      palette: ['#0F766E', '#14B8A6', '#F0FDFA'],
      comment: 'Limpieza de drenaje completada.',
    },
    {
      title: 'Escala Emergencia',
      w: 900,
      h: 1200,
      palette: ['#7C2D12', '#EA580C', '#FFF7ED'],
      comment: 'Pasamanos nivelados y fijados.',
    },
    {
      title: 'Sala Bombas',
      w: 1200,
      h: 900,
      palette: ['#334155', '#64748B', '#F8FAFC'],
      comment: 'Manómetros calibrados.',
    },
    {
      title: 'Junta Dilatación',
      w: 1280,
      h: 720,
      palette: ['#4C1D95', '#8B5CF6', '#F5F3FF'],
      comment: 'Sellado elastomérico aplicado.',
    },
    {
      title: 'Luminaria Patio',
      w: 1000,
      h: 1000,
      palette: ['#1E293B', '#0284C7', '#F0F9FF'],
      comment: 'Encendido nocturno verificado.',
    },
  ];

  const items: PhotoItem[] = [];

  for (let i = 0; i < specs.length; i += 1) {
    const spec = specs[i];
    const canvas = document.createElement('canvas');
    canvas.width = spec.w;
    canvas.height = spec.h;
    const ctx = canvas.getContext('2d');
    if (!ctx) continue;

    // Rich architectural gradient + geometric pattern to exercise real JPEG compression
    const grad = ctx.createLinearGradient(0, 0, spec.w, spec.h);
    grad.addColorStop(0, spec.palette[0]);
    grad.addColorStop(0.6, spec.palette[1]);
    grad.addColorStop(1, spec.palette[2]);
    ctx.fillStyle = grad;
    ctx.fillRect(0, 0, spec.w, spec.h);

    // Subtle blueprint grid lines
    ctx.strokeStyle = 'rgba(255,255,255,0.14)';
    ctx.lineWidth = 2;
    const step = 80;
    for (let x = step; x < spec.w; x += step) {
      ctx.beginPath();
      ctx.moveTo(x, 0);
      ctx.lineTo(x, spec.h);
      ctx.stroke();
    }
    for (let y = step; y < spec.h; y += step) {
      ctx.beginPath();
      ctx.moveTo(0, y);
      ctx.lineTo(spec.w, y);
      ctx.stroke();
    }

    // Center badge
    ctx.fillStyle = 'rgba(15, 23, 42, 0.55)';
    const boxW = Math.min(spec.w * 0.72, 540);
    const boxH = 140;
    const boxX = (spec.w - boxW) / 2;
    const boxY = (spec.h - boxH) / 2;
    ctx.fillRect(boxX, boxY, boxW, boxH);

    ctx.fillStyle = '#FFFFFF';
    ctx.font = 'bold 42px sans-serif';
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';
    ctx.fillText(spec.title, spec.w / 2, spec.h / 2 - 18);

    ctx.fillStyle = 'rgba(255,255,255,0.82)';
    ctx.font = '500 24px monospace';
    ctx.fillText(`${spec.w} × ${spec.h} px`, spec.w / 2, spec.h / 2 + 28);

    // First generate uncompressed-like PNG size baseline, then process at 60% JPEG
    const pngBlob = await new Promise<Blob>((resolve, reject) => {
      canvas.toBlob((b) => (b ? resolve(b) : reject(new Error('Sample blob failed'))), 'image/png');
    });
    const namedFile = Object.assign(pngBlob, {
      name: `${String(i + 1).padStart(2, '0')}_${spec.title.toLowerCase().replace(/\s+/g, '_')}.jpg`,
    });

    const processed = await processImageFile(namedFile, 'sample', spec.comment);
    items.push(processed);
  }

  return items;
}
