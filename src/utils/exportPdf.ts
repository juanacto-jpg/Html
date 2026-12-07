import { jsPDF } from 'jspdf';
import type { LayoutPage } from '../types/photo';
import { fitInsideBox } from './pageLayout';
import { loadIngemanLogo } from './logoLoader';

export function triggerBlobDownload(blob: Blob, filename: string): void {
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement('a');
  anchor.href = url;
  anchor.download = filename;
  anchor.style.display = 'none';
  document.body.appendChild(anchor);
  anchor.click();
  document.body.removeChild(anchor);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

export function sanitizeFilenameBase(title: string): string {
  const cleaned = title
    .trim()
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[^a-z0-9]+/g, '-')
    .replace(/^-+|-+$/g, '');
  return cleaned || 'informe-fotografico';
}

export async function exportPagesToPdf(
  pages: ReadonlyArray<LayoutPage>,
  reportTitle: string,
): Promise<{ filename: string; sizeBytes: number }> {
  if (pages.length === 0) {
    throw new Error('No hay imágenes para exportar a PDF.');
  }

  const doc = new jsPDF({
    orientation: 'portrait',
    unit: 'mm',
    format: 'a4',
    compress: true,
  });

  let logo: Awaited<ReturnType<typeof loadIngemanLogo>> | null = null;
  try {
    logo = await loadIngemanLogo();
  } catch {
    logo = null;
  }

  const pageWidth = 210;
  const pageHeight = 297;
  const marginX = 12;
  const headerTopY = 9;
  const gridTopY = 23;
  const footerY = pageHeight - 9;
  const usableWidth = pageWidth - marginX * 2; // 186mm
  const usableHeight = footerY - 6 - gridTopY; // 259mm

  const colGap = 4;
  const rowGap = 4;
  const colWidth = (usableWidth - colGap * 2) / 3;

  const cleanTitle = reportTitle.trim() || 'Informe Fotográfico';
  const dateLabel = new Date().toLocaleDateString('es-ES', {
    day: '2-digit',
    month: '2-digit',
    year: 'numeric',
  });

  let runningIndex = 1;

  pages.forEach((page, pageIdx) => {
    if (pageIdx > 0) {
      doc.addPage('a4', 'portrait');
    }

    // Header with Ingeman logo on top-left
    if (logo) {
      const logoFit = fitInsideBox(logo.width, logo.height, 20, 10.5);
      doc.addImage(
        logo.dataUrl,
        'PNG',
        marginX,
        headerTopY,
        logoFit.width,
        logoFit.height,
      );
    }

    doc.setFont('helvetica', 'bold');
    doc.setFontSize(12);
    doc.setTextColor(27, 42, 74);
    doc.text(cleanTitle, pageWidth - marginX, headerTopY + 6.5, { align: 'right' });

    doc.setDrawColor(232, 119, 34);
    doc.setLineWidth(0.5);
    doc.line(marginX, gridTopY - 2.5, pageWidth - marginX, gridTopY - 2.5);

    const rows = page.rows;
    const rowHeight = (usableHeight - rowGap * (rows - 1)) / rows;
    const cellPad = 2;
    const maxImgW = colWidth - cellPad * 2;
    const maxImgH = page.format === '3x4' ? rowHeight - 16 : rowHeight - 28;

    page.items.forEach((item, itemIdx) => {
      const col = itemIdx % 3;
      const row = Math.floor(itemIdx / 3);
      const cellX = marginX + col * (colWidth + colGap);
      const cellY = gridTopY + row * (rowHeight + rowGap);

      // Subtle card border
      doc.setFillColor(255, 255, 255);
      doc.setDrawColor(226, 232, 240);
      doc.setLineWidth(0.25);
      doc.roundedRect(cellX, cellY, colWidth, rowHeight, 1.5, 1.5, 'FD');

      // Neutral letterbox canvas behind image to preserve aspect ratio visibly
      const imgAreaX = cellX + cellPad;
      const imgAreaY = cellY + cellPad;
      doc.setFillColor(248, 250, 252);
      doc.rect(imgAreaX, imgAreaY, maxImgW, maxImgH, 'F');

      const fit = fitInsideBox(item.width, item.height, maxImgW, maxImgH);
      if (fit.width > 0 && fit.height > 0) {
        doc.addImage(
          item.dataUrl,
          'JPEG',
          imgAreaX + fit.offsetX,
          imgAreaY + fit.offsetY,
          fit.width,
          fit.height,
          undefined,
          'MEDIUM',
        );
      }

      // Caption / Comment below image
      const textTopY = imgAreaY + maxImgH + 3.6;
      const maxTextWidth = colWidth - cellPad * 2;
      const comment = item.comment.trim();

      doc.setFont('helvetica', 'bold');
      doc.setFontSize(7.5);
      doc.setTextColor(71, 85, 105);
      const indexLabel = `#${runningIndex}`;

      if (comment) {
        doc.setFont('helvetica', 'normal');
        doc.setFontSize(page.format === '3x4' ? 7.5 : 8);
        doc.setTextColor(30, 41, 59);
        const fullText = `${indexLabel} · ${comment}`;
        const lines = doc.splitTextToSize(fullText, maxTextWidth) as string[];
        const maxLines = page.format === '3x4' ? 3 : 6;
        const visibleLines = lines.slice(0, maxLines);
        doc.text(visibleLines, imgAreaX, textTopY, {
          lineHeightFactor: 1.25,
        });
      } else {
        doc.text(indexLabel, imgAreaX, textTopY);
      }

      runningIndex += 1;
    });

    // Footer: page number on left, date on bottom-right
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(8);
    doc.setTextColor(100, 116, 139);
    doc.text(`Página ${page.pageNumber} de ${pages.length}`, marginX, footerY);
    doc.text(dateLabel, pageWidth - marginX, footerY, {
      align: 'right',
    });
  });

  const blob = doc.output('blob');
  const filename = `${sanitizeFilenameBase(cleanTitle)}.pdf`;
  triggerBlobDownload(blob, filename);

  return { filename, sizeBytes: blob.size };
}
