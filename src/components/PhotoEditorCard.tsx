import { ArrowDown, ArrowUp, Trash2 } from 'lucide-react';
import type { PhotoItem } from '../types/photo';
import {
  commentFitsInThreeByFour,
  computeCompressionSavingsPercent,
  estimateCommentLines,
  formatBytes,
} from '../utils/pageLayout';

interface PhotoEditorCardProps {
  photo: PhotoItem;
  index: number;
  total: number;
  onCommentChange: (id: string, comment: string) => void;
  onMove: (id: string, direction: 'up' | 'down') => void;
  onDelete: (id: string) => void;
}

export function PhotoEditorCard({
  photo,
  index,
  total,
  onCommentChange,
  onMove,
  onDelete,
}: PhotoEditorCardProps) {
  const fits3x4 = commentFitsInThreeByFour(photo.comment);
  const estimatedLines = estimateCommentLines(photo.comment);
  const savedPct = computeCompressionSavingsPercent(photo.originalBytes, photo.compressedBytes);
  const textareaId = `comment-${photo.id}`;

  return (
    <article
      data-testid={`photo-card-${index + 1}`}
      className="rounded-xl border border-stone-200 bg-white p-4 transition-colors hover:border-stone-300"
    >
      <div className="flex flex-col gap-3.5 sm:flex-row sm:items-start">
        {/* Preserves original aspect ratio inside neutral bounding container */}
        <div className="flex h-32 w-full shrink-0 items-center justify-center overflow-hidden rounded-lg border border-stone-200 bg-stone-100 p-1.5 sm:h-28 sm:w-32">
          <img
            src={photo.dataUrl}
            alt={photo.comment.trim() || `Fotografía ${index + 1}: ${photo.name}`}
            referrerPolicy="no-referrer"
            className="max-h-full max-w-full object-contain"
          />
        </div>

        <div className="min-w-0 flex-1 space-y-2">
          <div className="flex items-start justify-between gap-2">
            <div className="min-w-0">
              <div className="flex items-center gap-1.5 text-sm font-semibold text-stone-900">
                <span className="shrink-0 font-mono tabular-nums text-blue-700">#{index + 1}</span>
                <span className="truncate">{photo.name}</span>
              </div>
              <p className="mt-0.5 truncate font-mono text-xs text-stone-500 tabular-nums">
                {photo.width}×{photo.height} · {formatBytes(photo.compressedBytes)}
                {savedPct > 0 ? ` (-${savedPct}%)` : ''}
              </p>
            </div>

            <div className="flex shrink-0 items-center gap-0.5">
              <button
                type="button"
                onClick={() => onMove(photo.id, 'up')}
                disabled={index === 0}
                aria-label={`Subir foto ${index + 1}`}
                className="flex min-h-[40px] min-w-[40px] items-center justify-center rounded-lg text-stone-500 transition-colors hover:bg-stone-100 hover:text-stone-900 disabled:opacity-30 disabled:hover:bg-transparent focus-visible:outline-2 focus-visible:outline-blue-700"
              >
                <ArrowUp className="h-4 w-4" />
              </button>
              <button
                type="button"
                onClick={() => onMove(photo.id, 'down')}
                disabled={index === total - 1}
                aria-label={`Bajar foto ${index + 1}`}
                className="flex min-h-[40px] min-w-[40px] items-center justify-center rounded-lg text-stone-500 transition-colors hover:bg-stone-100 hover:text-stone-900 disabled:opacity-30 disabled:hover:bg-transparent focus-visible:outline-2 focus-visible:outline-blue-700"
              >
                <ArrowDown className="h-4 w-4" />
              </button>
              <button
                type="button"
                onClick={() => onDelete(photo.id)}
                aria-label={`Eliminar foto ${index + 1}`}
                className="flex min-h-[40px] min-w-[40px] items-center justify-center rounded-lg text-stone-500 transition-colors hover:bg-red-50 hover:text-red-700 focus-visible:outline-2 focus-visible:outline-blue-700"
              >
                <Trash2 className="h-4 w-4" />
              </button>
            </div>
          </div>

          <div>
            <div className="mb-1 flex items-center justify-between gap-2">
              <label htmlFor={textareaId} className="text-xs font-medium text-stone-700 whitespace-nowrap">
                Comentario
              </label>
              <span
                className={`font-mono text-[11px] tabular-nums whitespace-nowrap ${
                  fits3x4 ? 'text-stone-500' : 'font-medium text-amber-700'
                }`}
              >
                {fits3x4
                  ? `3×4 (${photo.comment.trim().length}/72)`
                  : `Ajusta a 3×3 (${estimatedLines} lín.)`}
              </span>
            </div>
            <textarea
              id={textareaId}
              rows={fits3x4 ? 2 : Math.min(6, Math.max(3, estimatedLines))}
              value={photo.comment}
              onChange={(e) => onCommentChange(photo.id, e.target.value)}
              placeholder="Añade una observación para esta foto..."
              className="w-full resize-y rounded-lg border border-stone-300 bg-stone-50/70 px-3 py-2 text-sm text-stone-900 placeholder:text-stone-400 focus:border-blue-700 focus:bg-white focus:outline-none"
            />
          </div>
        </div>
      </div>
    </article>
  );
}
