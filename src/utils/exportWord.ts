import {
  AlignmentType,
  BorderStyle,
  Document,
  ImageRun,
  Packer,
  Paragraph,
  Table,
  TableCell,
  TableRow,
  TextRun,
  VerticalAlign,
  WidthType,
} from 'docx';
import type { LayoutPage } from '../types/photo';
import { fitInsideBox } from './pageLayout';
import { sanitizeFilenameBase, triggerBlobDownload } from './exportPdf';
import { loadIngemanLogo } from './logoLoader';

function dataUrlToUint8Array(dataUrl: string): Uint8Array {
  const parts = dataUrl.split(',');
  const base64 = parts.length > 1 ? parts[1] : parts[0];
  const binary = atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i += 1) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes;
}

const CELL_BORDER = {
  style: BorderStyle.SINGLE,
  size: 4,
  color: 'CBD5E1',
};

export async function exportPagesToWord(
  pages: ReadonlyArray<LayoutPage>,
  reportTitle: string,
): Promise<{ filename: string; sizeBytes: number }> {
  if (pages.length === 0) {
    throw new Error('No hay imágenes para exportar a Word.');
  }

  let logo: Awaited<ReturnType<typeof loadIngemanLogo>> | null = null;
  try {
    logo = await loadIngemanLogo();
  } catch {
    logo = null;
  }

  const cleanTitle = reportTitle.trim() || 'Informe Fotográfico';
  const dateLabel = new Date().toLocaleDateString('es-ES', {
    day: '2-digit',
    month: '2-digit',
    year: 'numeric',
  });

  const children: Array<Paragraph | Table> = [];
  let runningIndex = 1;

  const noBorder = { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' };
  const orangeBottomBorder = { style: BorderStyle.SINGLE, size: 12, color: 'E87722' };

  pages.forEach((page, pageIdx) => {
    if (pageIdx > 0) {
      children.push(
        new Paragraph({
          pageBreakBefore: true,
          spacing: { before: 0, after: 0 },
          children: [],
        }),
      );
    }

    const logoFit = logo ? fitInsideBox(logo.width, logo.height, 74, 42) : null;

    children.push(
      new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        rows: [
          new TableRow({
            cantSplit: true,
            children: [
              new TableCell({
                width: { size: 22, type: WidthType.PERCENTAGE },
                verticalAlign: VerticalAlign.CENTER,
                margins: { top: 0, bottom: 70, left: 0, right: 80 },
                borders: {
                  top: noBorder,
                  left: noBorder,
                  right: noBorder,
                  bottom: orangeBottomBorder,
                },
                children: [
                  new Paragraph({
                    alignment: AlignmentType.LEFT,
                    spacing: { before: 0, after: 0 },
                    children:
                      logo && logoFit
                        ? [
                            new ImageRun({
                              type: 'png',
                              data: logo.bytes,
                              transformation: {
                                width: Math.round(logoFit.width),
                                height: Math.round(logoFit.height),
                              },
                            }),
                          ]
                        : [],
                  }),
                ],
              }),
              new TableCell({
                width: { size: 78, type: WidthType.PERCENTAGE },
                verticalAlign: VerticalAlign.CENTER,
                margins: { top: 0, bottom: 70, left: 80, right: 0 },
                borders: {
                  top: noBorder,
                  left: noBorder,
                  right: noBorder,
                  bottom: orangeBottomBorder,
                },
                children: [
                  new Paragraph({
                    alignment: AlignmentType.RIGHT,
                    spacing: { before: 0, after: 0 },
                    children: [
                      new TextRun({
                        text: cleanTitle,
                        bold: true,
                        size: 24,
                        font: 'Calibri',
                        color: '1B2A4A',
                      }),
                    ],
                  }),
                ],
              }),
            ],
          }),
        ],
      }),
    );

    children.push(
      new Paragraph({
        spacing: { before: 0, after: 80 },
        children: [],
      }),
    );

    const maxImgWidthPx = 192;
    const maxImgHeightPx = page.format === '3x4' ? 132 : 168;
    const tableRows: TableRow[] = [];

    for (let r = 0; r < page.rows; r += 1) {
      const rowSlice = page.items.slice(r * 3, r * 3 + 3);
      if (rowSlice.length === 0) break;

      const rowCells: TableCell[] = [];

      for (let c = 0; c < 3; c += 1) {
        const item = rowSlice[c];

        if (!item) {
          rowCells.push(
            new TableCell({
              width: { size: 33.33, type: WidthType.PERCENTAGE },
              borders: {
                top: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
                bottom: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
                left: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
                right: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
              },
              children: [new Paragraph({ text: '' })],
            }),
          );
          continue;
        }

        const fit = fitInsideBox(item.width, item.height, maxImgWidthPx, maxImgHeightPx);
        const imageBytes = dataUrlToUint8Array(item.dataUrl);
        const commentText = item.comment.trim();
        const photoNum = runningIndex;
        runningIndex += 1;

        rowCells.push(
          new TableCell({
            width: { size: 33.33, type: WidthType.PERCENTAGE },
            verticalAlign: VerticalAlign.TOP,
            margins: { top: 80, bottom: 80, left: 90, right: 90 },
            borders: {
              top: CELL_BORDER,
              bottom: CELL_BORDER,
              left: CELL_BORDER,
              right: CELL_BORDER,
            },
            children: [
              new Paragraph({
                alignment: AlignmentType.CENTER,
                spacing: { before: 0, after: 70 },
                children: [
                  new ImageRun({
                    type: 'jpg',
                    data: imageBytes,
                    transformation: {
                      width: Math.max(1, Math.round(fit.width)),
                      height: Math.max(1, Math.round(fit.height)),
                    },
                  }),
                ],
              }),
              new Paragraph({
                alignment: AlignmentType.LEFT,
                spacing: { before: 20, after: 0 },
                children: commentText
                  ? [
                      new TextRun({
                        text: `#${photoNum} · `,
                        bold: true,
                        size: 16,
                        font: 'Calibri',
                        color: '475569',
                      }),
                      new TextRun({
                        text: commentText,
                        size: page.format === '3x4' ? 16 : 17,
                        font: 'Calibri',
                        color: '1E293B',
                      }),
                    ]
                  : [
                      new TextRun({
                        text: `#${photoNum}`,
                        bold: true,
                        size: 16,
                        font: 'Calibri',
                        color: '475569',
                      }),
                    ],
              }),
            ],
          }),
        );
      }

      tableRows.push(
        new TableRow({
          cantSplit: true,
          children: rowCells,
        }),
      );
    }

    children.push(
      new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        rows: tableRows,
      }),
    );

    children.push(
      new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        rows: [
          new TableRow({
            cantSplit: true,
            children: [
              new TableCell({
                width: { size: 50, type: WidthType.PERCENTAGE },
                margins: { top: 80, bottom: 0, left: 0, right: 0 },
                borders: {
                  top: noBorder,
                  bottom: noBorder,
                  left: noBorder,
                  right: noBorder,
                },
                children: [
                  new Paragraph({
                    alignment: AlignmentType.LEFT,
                    spacing: { before: 0, after: 0 },
                    children: [
                      new TextRun({
                        text: `Página ${page.pageNumber} de ${pages.length}`,
                        size: 16,
                        font: 'Calibri',
                        color: '64748B',
                      }),
                    ],
                  }),
                ],
              }),
              new TableCell({
                width: { size: 50, type: WidthType.PERCENTAGE },
                margins: { top: 80, bottom: 0, left: 0, right: 0 },
                borders: {
                  top: noBorder,
                  bottom: noBorder,
                  left: noBorder,
                  right: noBorder,
                },
                children: [
                  new Paragraph({
                    alignment: AlignmentType.RIGHT,
                    spacing: { before: 0, after: 0 },
                    children: [
                      new TextRun({
                        text: dateLabel,
                        size: 16,
                        font: 'Calibri',
                        color: '64748B',
                      }),
                    ],
                  }),
                ],
              }),
            ],
          }),
        ],
      }),
    );
  });

  const wordDoc = new Document({
    sections: [
      {
        properties: {
          page: {
            size: {
              width: 11906,
              height: 16838,
            },
            margin: {
              top: 567,
              bottom: 567,
              left: 680,
              right: 680,
            },
          },
        },
        children,
      },
    ],
  });

  const blob = await Packer.toBlob(wordDoc);
  const filename = `${sanitizeFilenameBase(cleanTitle)}.docx`;
  triggerBlobDownload(blob, filename);

  return { filename, sizeBytes: blob.size };
}
