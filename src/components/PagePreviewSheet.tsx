import type { LayoutPage } from '../types/photo';
import { INGEMAN_LOGO_URL } from '../utils/logoLoader';

interface PagePreviewSheetProps {
  page: LayoutPage;
  totalPages: number;
  reportTitle: string;
  startIndex: number;
}

export function PagePreviewSheet({
  page,
  totalPages,
  reportTitle,
  startIndex,
}: PagePreviewSheetProps) {
  const isThreeByFour = page.format === '3x4';
  const gridRowsClass = isThreeByFour ? 'grid-rows-4' : 'grid-rows-3';

  const dateLabel = new Date().toLocaleDateString('es-ES', {
    day: '2-digit',
    month: '2-digit',
    year: 'numeric',
  });

  const reasonLabel =
    page.reason === 'comments-require-3x3'
      ? '3×3 automático (comentarios extensos)'
      : page.reason === 'manual-3x3'
        ? '3×3 manual (9 espacios)'
        : page.reason === 'manual-3x4'
          ? '3×4 manual (12 espacios)'
          : '3×4 automático (12 espacios)';

  return (
    <section
      data-testid={`preview-page-${page.pageNumber}`}
      data-format={page.format}
      aria-label={`Página ${page.pageNumber} en formato ${page.format}`}
      className="space-y-2"
    >
      <div className="flex flex-wrap items-center justify-between gap-2 px-0.5 text-xs text-stone-600">
        <span className="font-semibold text-stone-900 tabular-nums">
          Página {page.pageNumber} de {totalPages}
        </span>
        <span className="font-mono tabular-nums text-stone-500">
          {reasonLabel} · {page.items.length} {page.items.length === 1 ? 'imagen' : 'imágenes'}
        </span>
      </div>

      {/* A4 portrait sheet (210:297 proportion) */}
      <div className="flex aspect-[210/297] w-full flex-col rounded-xl border border-stone-200 bg-white p-4 shadow-sm sm:p-6">
        <div className="mb-3 flex items-center justify-between gap-4 border-b-2 border-[#E87722] pb-2">
          <img
            src={INGEMAN_LOGO_URL}
            alt="Ingeman — Mantenimiento Industrial"
            className="h-7 w-auto shrink-0 object-contain sm:h-9"
          />
          <h3 className="truncate text-right text-xs font-bold text-[#1B2A4A] sm:text-sm">
            {reportTitle.trim() || 'Informe Fotográfico'}
          </h3>
        </div>

        <div className={`grid min-h-0 flex-1 grid-cols-3 gap-2.5 sm:gap-3 ${gridRowsClass}`}>
          {page.items.map((item, idx) => {
            const absoluteNumber = startIndex + idx + 1;
            const trimmedComment = item.comment.trim();
            return (
              <div
                key={item.id}
                className="flex min-h-0 flex-col rounded-md border border-stone-200 bg-white p-1.5"
              >
                <div className="flex min-h-0 flex-1 items-center justify-center overflow-hidden rounded bg-stone-50 p-1">
                  <img
                    src={item.dataUrl}
                    alt={trimmedComment || `Imagen ${absoluteNumber}`}
                    referrerPolicy="no-referrer"
                    className="max-h-full max-w-full object-contain"
                  />
                </div>
                <p
                  className={`mt-1.5 text-[10px] leading-[1.28] text-stone-700 ${
                    isThreeByFour ? 'line-clamp-2' : 'line-clamp-6'
                  }`}
                >
                  <span className="font-mono font-semibold text-stone-500 tabular-nums">
                    #{absoluteNumber}
                  </span>
                  {trimmedComment ? (
                    <>
                      {' '}
                      <span>{trimmedComment}</span>
                    </>
                  ) : null}
                </p>
              </div>
            );
          })}
        </div>

        <div className="mt-2.5 flex items-center justify-between border-t border-stone-100 pt-1.5 font-mono text-[10px] text-stone-500 tabular-nums">
          <span>
            Página {page.pageNumber} de {totalPages}
          </span>
          <span>{dateLabel}</span>
        </div>
      </div>
    </section>
  );
}
