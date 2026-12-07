import test from 'node:test';
import assert from 'node:assert/strict';
import type { PhotoItem } from '../types/photo';
import {
  COMPRESSION_QUALITY,
  commentFitsInThreeByFour,
  computeCenterCropRect,
  computeCompressionSavingsPercent,
  estimateCommentLines,
  fitInsideBox,
  paginatePhotos,
  parseCameraAspectRatio,
} from './pageLayout';

function makePhoto(id: number, comment = '', w = 1600, h = 900): PhotoItem {
  return {
    id: `p-${id}`,
    name: `foto-${id}.jpg`,
    dataUrl: 'data:image/jpeg;base64,',
    width: w,
    height: h,
    aspectRatio: w / h,
    originalBytes: 500_000,
    compressedBytes: 180_000,
    comment,
    source: 'gallery',
    createdAt: id,
  };
}

test('compression quality constant is locked to 60%', () => {
  assert.equal(COMPRESSION_QUALITY, 0.6);
});

test('fitInsideBox preserves exact aspect ratio for landscape, portrait, and square images', () => {
  // Landscape 16:9 inside square 100x100 box
  const landscape = fitInsideBox(1600, 900, 100, 100);
  assert.equal(landscape.width, 100);
  assert.equal(landscape.height, 56.25);
  assert.equal(landscape.offsetX, 0);
  assert.equal(landscape.offsetY, 21.875);
  assert.ok(Math.abs(landscape.width / landscape.height - 16 / 9) < 1e-9);

  // Portrait 3:4 inside wide 120x80 box
  const portrait = fitInsideBox(900, 1200, 120, 80);
  assert.equal(portrait.height, 80);
  assert.equal(portrait.width, 60);
  assert.equal(portrait.offsetX, 30);
  assert.equal(portrait.offsetY, 0);
  assert.ok(Math.abs(portrait.width / portrait.height - 3 / 4) < 1e-9);

  // Invalid dimensions yield zeroed box safely
  const empty = fitInsideBox(0, 100, 50, 50);
  assert.deepEqual(empty, { width: 0, height: 0, offsetX: 0, offsetY: 0 });
});

test('estimateCommentLines handles empty, wrapped, and multi-line comments', () => {
  assert.equal(estimateCommentLines('   '), 0);
  assert.equal(estimateCommentLines('Comentario corto'), 1);
  assert.equal(estimateCommentLines('Línea 1\nLínea 2\nLínea 3'), 3);
  assert.equal(
    estimateCommentLines('Este comentario es suficientemente largo como para envolverse en dos líneas completas.', 36),
    3,
  );
});

test('commentFitsInThreeByFour accepts short comments and rejects long or 3-line comments', () => {
  assert.equal(commentFitsInThreeByFour(''), true);
  assert.equal(commentFitsInThreeByFour('Detalle de fachada norte en buen estado.'), true);
  assert.equal(commentFitsInThreeByFour('Línea 1\nLínea 2'), true);
  assert.equal(commentFitsInThreeByFour('Línea 1\nLínea 2\nLínea 3'), false);
  assert.equal(
    commentFitsInThreeByFour(
      'Observación técnica extensa: se detecta fisura longitudinal en el muro norte que requiere sellado estructural inmediato.',
    ),
    false,
  );
});

test('paginatePhotos uses 3x4 (12 items) when all comments allow it', () => {
  const photos = Array.from({ length: 12 }, (_, idx) =>
    makePhoto(idx + 1, `Foto ${idx + 1}: revisión conforme.`),
  );

  const pages = paginatePhotos(photos, 'auto');
  assert.equal(pages.length, 1);
  assert.equal(pages[0].format, '3x4');
  assert.equal(pages[0].rows, 4);
  assert.equal(pages[0].columns, 3);
  assert.equal(pages[0].items.length, 12);
  assert.equal(pages[0].reason, 'fits-3x4');
});

test('paginatePhotos automatically switches to 3x3 (9 items) when comments overflow 3x4', () => {
  const photos = Array.from({ length: 12 }, (_, idx) =>
    makePhoto(
      idx + 1,
      idx === 2
        ? 'Comentario detallado de inspección: se observa desgaste en el recubrimiento exterior y requiere mantenimiento preventivo en la próxima visita.'
        : `Nota breve ${idx + 1}`,
    ),
  );

  const pages = paginatePhotos(photos, 'auto');
  assert.equal(pages.length, 2);
  assert.equal(pages[0].format, '3x3');
  assert.equal(pages[0].rows, 3);
  assert.equal(pages[0].items.length, 9);
  assert.equal(pages[0].reason, 'comments-require-3x3');

  // Remaining 3 photos have brief comments, so page 2 returns to 3x4 capacity
  assert.equal(pages[1].format, '3x4');
  assert.equal(pages[1].items.length, 3);
  assert.equal(pages[1].reason, 'fits-3x4');
});

test('paginatePhotos respects manual 3x4 and 3x3 overrides', () => {
  const photos = Array.from({ length: 12 }, (_, idx) =>
    makePhoto(idx + 1, 'Comentario largo\nsegunda línea\ntercera línea'),
  );

  const forced3x4 = paginatePhotos(photos, '3x4');
  assert.equal(forced3x4.length, 1);
  assert.equal(forced3x4[0].format, '3x4');
  assert.equal(forced3x4[0].reason, 'manual-3x4');

  const forced3x3 = paginatePhotos(photos, '3x3');
  assert.equal(forced3x3.length, 2);
  assert.equal(forced3x3[0].format, '3x3');
  assert.equal(forced3x3[0].items.length, 9);
  assert.equal(forced3x3[1].items.length, 3);
});

test('computeCompressionSavingsPercent calculates reduction cleanly', () => {
  assert.equal(computeCompressionSavingsPercent(1000, 400), 60);
  assert.equal(computeCompressionSavingsPercent(500, 600), 0);
  assert.equal(computeCompressionSavingsPercent(0, 100), 0);
});

test('parseCameraAspectRatio and computeCenterCropRect handle 3:4, 1:1, 9:16, 4:3, 16:9, and original', () => {
  assert.equal(parseCameraAspectRatio('original'), null);
  assert.equal(parseCameraAspectRatio('3:4'), 0.75);
  assert.equal(parseCameraAspectRatio('1:1'), 1);
  assert.equal(parseCameraAspectRatio('9:16'), 9 / 16);

  // 16:9 landscape sensor cropped to 3:4, 1:1, and 9:16
  const crop3x4 = computeCenterCropRect(1280, 720, '3:4');
  assert.deepEqual(crop3x4, { x: 370, y: 0, width: 540, height: 720 });
  assert.ok(Math.abs(crop3x4.width / crop3x4.height - 3 / 4) < 1e-4);

  const crop1x1 = computeCenterCropRect(1280, 720, '1:1');
  assert.deepEqual(crop1x1, { x: 280, y: 0, width: 720, height: 720 });

  const crop9x16 = computeCenterCropRect(1280, 720, '9:16');
  assert.deepEqual(crop9x16, { x: 438, y: 0, width: 405, height: 720 });
  assert.ok(Math.abs(crop9x16.width / crop9x16.height - 9 / 16) < 1e-3);

  // Portrait sensor (1080x1920) cropped to 3:4 and 1:1
  const portraitTo3x4 = computeCenterCropRect(1080, 1920, '3:4');
  assert.deepEqual(portraitTo3x4, { x: 0, y: 240, width: 1080, height: 1440 });

  const keepOriginal = computeCenterCropRect(1200, 900, 'original');
  assert.deepEqual(keepOriginal, { x: 0, y: 0, width: 1200, height: 900 });
});
