import { jsPDF } from 'jspdf';
import autoTable from 'jspdf-autotable';
import type { CellValue, ColumnSchema, PdfExportScope, SheetSchema, WorkbookApp } from '../types/workbook';
import { evaluateWorkbookFormulas } from './formulaEngine';
import { sanitizeFilename, triggerDownload } from './excelEngine';

export function formatCellForDisplay(value: CellValue, col?: Pick<ColumnSchema, 'type' | 'numFmt'>): string {
  if (value === null || value === undefined) return '';
  if (typeof value === 'boolean') return value ? 'Sí' : 'No';

  if (typeof value === 'number') {
    if (col?.type === 'currency') {
      return new Intl.NumberFormat('es-CL', {
        style: 'currency',
        currency: 'USD',
        minimumFractionDigits: 2,
        maximumFractionDigits: 2,
      }).format(value);
    }
    if (col?.type === 'percent') {
      const pct = Math.abs(value) <= 1 ? value * 100 : value;
      return `${pct.toFixed(1)}%`;
    }
    return new Intl.NumberFormat('es-ES', {
      maximumFractionDigits: 2,
    }).format(value);
  }

  return String(value);
}

export function exportWorkbookToPdf(
  workbookApp: WorkbookApp,
  scope: PdfExportScope = 'all-sheets',
  activeSheetId?: string,
): { filename: string; sizeBytes: number; pageCount: number } {
  const evaluatedSheets = evaluateWorkbookFormulas(workbookApp.sheets).filter(
    (s) => !s.isCatalogSheet,
  );

  const targetSheets: SheetSchema[] =
    scope === 'active-sheet' && activeSheetId
      ? evaluatedSheets.filter((s) => s.id === activeSheetId)
      : evaluatedSheets;

  const sheetsToPrint = targetSheets.length > 0 ? targetSheets : evaluatedSheets;
  if (sheetsToPrint.length === 0) {
    throw new Error('No hay hojas con datos para exportar a PDF.');
  }

  const maxCols = Math.max(...sheetsToPrint.map((s) => s.columns.length), 1);
  const orientation: 'portrait' | 'landscape' = maxCols > 6 ? 'landscape' : 'portrait';

  const doc = new jsPDF({
    orientation,
    unit: 'mm',
    format: 'a4',
    compress: true,
  });

  const dateLabel = new Date().toLocaleDateString('es-ES', {
    day: '2-digit',
    month: '2-digit',
    year: 'numeric',
  });

  sheetsToPrint.forEach((sheet, sheetIdx) => {
    if (sheetIdx > 0) {
      doc.addPage('a4', orientation);
    }

    const pageWidth = doc.internal.pageSize.getWidth();
    const marginX = 12;
    let cursorY = 14;

    // Document & Sheet Title
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(13);
    doc.setTextColor(15, 23, 42);
    doc.text(sheet.titleBanner || workbookApp.title, marginX, cursorY);

    doc.setFont('helvetica', 'normal');
    doc.setFontSize(9);
    doc.setTextColor(71, 85, 105);
    doc.text(`Hoja: ${sheet.name}`, marginX, cursorY + 5);
    doc.text(`Exportado: ${dateLabel}`, pageWidth - marginX, cursorY, { align: 'right' });

    cursorY += 8;
    doc.setDrawColor(21, 128, 61);
    doc.setLineWidth(0.5);
    doc.line(marginX, cursorY, pageWidth - marginX, cursorY);
    cursorY += 5;

    // Metadata Header Fields block (2 pairs per row)
    if (sheet.headerFields.length > 0) {
      const metaBody: string[][] = [];
      for (let i = 0; i < sheet.headerFields.length; i += 2) {
        const f1 = sheet.headerFields[i];
        const f2 = sheet.headerFields[i + 1];
        metaBody.push([
          f1.label,
          formatCellForDisplay(f1.value, f1),
          f2 ? f2.label : '',
          f2 ? formatCellForDisplay(f2.value, f2) : '',
        ]);
      }

      autoTable(doc, {
        startY: cursorY,
        margin: { left: marginX, right: marginX },
        body: metaBody,
        theme: 'grid',
        styles: {
          fontSize: 8.5,
          cellPadding: 2.2,
          textColor: [15, 23, 42],
          lineColor: [203, 213, 225],
          lineWidth: 0.2,
        },
        columnStyles: {
          0: { fontStyle: 'bold', fillColor: [241, 245, 249], cellWidth: 34 },
          1: { cellWidth: 'auto' },
          2: { fontStyle: 'bold', fillColor: [241, 245, 249], cellWidth: 34 },
          3: { cellWidth: 'auto' },
        },
      });

      const lastMetaY = (doc as unknown as { lastAutoTable?: { finalY?: number } }).lastAutoTable?.finalY;
      cursorY = (lastMetaY ?? cursorY + 12) + 5;
    }

    // Main Table with preserved Section rows & Total rows
    if (sheet.columns.length > 0) {
      const head = [sheet.columns.map((c) => c.label)];
      const body = sheet.rows.map((row) => {
        if (row.kind === 'section') {
          return [
            {
              content: row.sectionTitle ?? '',
              colSpan: sheet.columns.length,
              styles: {
                fillColor: [226, 232, 240] as [number, number, number],
                textColor: [15, 23, 42] as [number, number, number],
                fontStyle: 'bold' as const,
                halign: 'left' as const,
              },
            },
          ];
        }

        const isTotal = row.kind === 'total';
        return sheet.columns.map((col) => ({
          content: formatCellForDisplay(row.cells[col.key] ?? null, col),
          styles: {
            halign: col.align,
            fontStyle: isTotal ? ('bold' as const) : ('normal' as const),
            fillColor: isTotal
              ? ([241, 245, 249] as [number, number, number])
              : undefined,
          },
        }));
      });

      autoTable(doc, {
        startY: cursorY,
        margin: { left: marginX, right: marginX, bottom: 16 },
        head,
        body,
        theme: 'grid',
        headStyles: {
          fillColor: [21, 128, 61],
          textColor: [255, 255, 255],
          fontStyle: 'bold',
          fontSize: 8.5,
          cellPadding: 2.5,
        },
        styles: {
          fontSize: 8,
          cellPadding: 2.2,
          textColor: [15, 23, 42],
          lineColor: [203, 213, 225],
          lineWidth: 0.2,
          overflow: 'linebreak',
        },
        alternateRowStyles: {
          fillColor: [248, 250, 252],
        },
      });
    }
  });

  // Add page numbers on all pages
  const totalPages = doc.getNumberOfPages();
  for (let p = 1; p <= totalPages; p += 1) {
    doc.setPage(p);
    const pw = doc.internal.pageSize.getWidth();
    const ph = doc.internal.pageSize.getHeight();
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(8);
    doc.setTextColor(100, 116, 139);
    doc.text(workbookApp.title, 12, ph - 8);
    doc.text(`Página ${p} de ${totalPages}`, pw - 12, ph - 8, { align: 'right' });
  }

  const blob = doc.output('blob');
  const filename = `${sanitizeFilename(workbookApp.title)}.pdf`;
  triggerDownload(blob, filename);

  return { filename, sizeBytes: blob.size, pageCount: totalPages };
}
