import type { CameraAspectRatio, LayoutMode, LayoutPage, PhotoItem } from '../types/photo';

export const CHARS_PER_COLUMN_LINE = 36;
export const MAX_LINES_FOR_3X4 = 2;
export const MAX_CHARS_FOR_3X4 = 72;
export const MAX_LINES_FOR_3X3 = 6;
export const COMPRESSION_QUALITY = 0.6;

export interface BoxFitResult {
  width: number;
  height: number;
  offsetX: number;
  offsetY: number;
}

/**
 * Scales source dimensions to fit cleanly inside a target bounding box
 * while preserving the exact original aspect ratio (never stretches or crops).
 */
export function fitInsideBox(
  srcWidth: number,
  srcHeight: number,
  maxWidth: number,
  maxHeight: number,
): BoxFitResult {
  if (srcWidth <= 0 || srcHeight <= 0 || maxWidth <= 0 || maxHeight <= 0) {
    return { width: 0, height: 0, offsetX: 0, offsetY: 0 };
  }

  const scale = Math.min(maxWidth / srcWidth, maxHeight / srcHeight);
  const width = srcWidth * scale;
  const height = srcHeight * scale;
  const offsetX = (maxWidth - width) / 2;
  const offsetY = (maxHeight - height) / 2;

  return { width, height, offsetX, offsetY };
}

export interface CropRect {
  x: number;
  y: number;
  width: number;
  height: number;
}

/**
 * Converts a camera aspect preset into a numeric width/height ratio,
 * or null when preserving the natural sensor ratio.
 */
export function parseCameraAspectRatio(preset: CameraAspectRatio): number | null {
  switch (preset) {
    case '3:4':
      return 3 / 4;
    case '1:1':
      return 1;
    case '9:16':
      return 9 / 16;
    case '4:3':
      return 4 / 3;
    case '16:9':
      return 16 / 9;
    case 'original':
    default:
      return null;
  }
}

/**
 * Computes a centered crop rectangle matching the requested camera aspect ratio
 * without stretching or distorting pixels.
 */
export function computeCenterCropRect(
  srcWidth: number,
  srcHeight: number,
  preset: CameraAspectRatio,
): CropRect {
  if (srcWidth <= 0 || srcHeight <= 0) {
    return { x: 0, y: 0, width: 0, height: 0 };
  }

  const targetRatio = parseCameraAspectRatio(preset);
  if (targetRatio === null) {
    return { x: 0, y: 0, width: srcWidth, height: srcHeight };
  }

  const srcRatio = srcWidth / srcHeight;
  if (Math.abs(srcRatio - targetRatio) < 1e-4) {
    return { x: 0, y: 0, width: srcWidth, height: srcHeight };
  }

  if (srcRatio > targetRatio) {
    const cropWidth = Math.max(1, Math.round(srcHeight * targetRatio));
    const x = Math.max(0, Math.round((srcWidth - cropWidth) / 2));
    return { x, y: 0, width: cropWidth, height: srcHeight };
  }

  const cropHeight = Math.max(1, Math.round(srcWidth / targetRatio));
  const y = Math.max(0, Math.round((srcHeight - cropHeight) / 2));
  return { x: 0, y, width: srcWidth, height: cropHeight };
}

/**
 * Estimates how many wrapped visual lines a comment will occupy inside one
 * column of the 3-column A4 page grid.
 */
export function estimateCommentLines(
  comment: string,
  charsPerLine: number = CHARS_PER_COLUMN_LINE,
): number {
  const trimmed = comment.trim();
  if (!trimmed) {
    return 0;
  }

  const safeWidth = Math.max(8, charsPerLine);
  const paragraphs = trimmed.split(/\r?\n/);
  let totalLines = 0;

  for (const paragraph of paragraphs) {
    const clean = paragraph.trim();
    if (!clean) {
      totalLines += 1;
      continue;
    }

    const words = clean.split(/\s+/);
    let currentLineLength = 0;
    let paragraphLines = 1;

    for (const word of words) {
      if (word.length > safeWidth) {
        if (currentLineLength > 0) {
          paragraphLines += 1;
          currentLineLength = 0;
        }
        const extraLines = Math.floor((word.length - 1) / safeWidth);
        paragraphLines += extraLines;
        currentLineLength = word.length % safeWidth || safeWidth;
        continue;
      }

      if (currentLineLength === 0) {
        currentLineLength = word.length;
      } else if (currentLineLength + 1 + word.length <= safeWidth) {
        currentLineLength += 1 + word.length;
      } else {
        paragraphLines += 1;
        currentLineLength = word.length;
      }
    }

    totalLines += paragraphLines;
  }

  return totalLines;
}

/**
 * Determines whether a single photo's comment fits comfortably in a 3x4 cell.
 */
export function commentFitsInThreeByFour(comment: string): boolean {
  const trimmed = comment.trim();
  if (!trimmed) {
    return true;
  }
  if (trimmed.length > MAX_CHARS_FOR_3X4) {
    return false;
  }
  return estimateCommentLines(trimmed) <= MAX_LINES_FOR_3X4;
}

/**
 * Checks if a candidate slice of photos (up to 12) can all fit on a 3x4 page.
 */
export function canFitInThreeByFour(items: ReadonlyArray<PhotoItem>): boolean {
  return items.every((item) => commentFitsInThreeByFour(item.comment));
}

/**
 * Splits photos into A4 pages.
 * In 'auto' mode, each page uses 3x4 (12 photos) if comments allow,
 * otherwise falls back to 3x3 (9 photos) so comments and images fit legibly.
 */
export function paginatePhotos(
  photos: ReadonlyArray<PhotoItem>,
  mode: LayoutMode = 'auto',
): LayoutPage[] {
  if (photos.length === 0) {
    return [];
  }

  const pages: LayoutPage[] = [];
  let cursor = 0;
  let pageNumber = 1;

  while (cursor < photos.length) {
    if (mode === '3x4') {
      const items = photos.slice(cursor, cursor + 12);
      pages.push({
        pageNumber,
        format: '3x4',
        columns: 3,
        rows: 4,
        capacity: 12,
        items,
        reason: 'manual-3x4',
      });
      cursor += items.length;
      pageNumber += 1;
      continue;
    }

    if (mode === '3x3') {
      const items = photos.slice(cursor, cursor + 9);
      pages.push({
        pageNumber,
        format: '3x3',
        columns: 3,
        rows: 3,
        capacity: 9,
        items,
        reason: 'manual-3x3',
      });
      cursor += items.length;
      pageNumber += 1;
      continue;
    }

    const candidateTwelve = photos.slice(cursor, cursor + 12);
    if (canFitInThreeByFour(candidateTwelve)) {
      pages.push({
        pageNumber,
        format: '3x4',
        columns: 3,
        rows: 4,
        capacity: 12,
        items: candidateTwelve,
        reason: 'fits-3x4',
      });
      cursor += candidateTwelve.length;
    } else {
      const candidateNine = photos.slice(cursor, cursor + 9);
      pages.push({
        pageNumber,
        format: '3x3',
        columns: 3,
        rows: 3,
        capacity: 9,
        items: candidateNine,
        reason: 'comments-require-3x3',
      });
      cursor += candidateNine.length;
    }

    pageNumber += 1;
  }

  return pages;
}

/**
 * Formats byte count into a human-readable KB / MB string.
 */
export function formatBytes(bytes: number): string {
  if (bytes <= 0) return '0 KB';
  if (bytes < 1024) return `${bytes} B`;
  const kb = bytes / 1024;
  if (kb < 1024) return `${Math.round(kb)} KB`;
  return `${(kb / 1024).toFixed(2)} MB`;
}

/**
 * Computes percentage size savings after compression.
 */
export function computeCompressionSavingsPercent(
  originalBytes: number,
  compressedBytes: number,
): number {
  if (originalBytes <= 0) return 0;
  const saved = ((originalBytes - compressedBytes) / originalBytes) * 100;
  return Math.max(0, Math.round(saved));
}
