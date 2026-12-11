import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { PDFDocument } from 'pdf-lib';
import {
  applyDragDeltaToBatchCrop,
  assessPhotoSlotAspectMismatch,
  calculateBatchPhotoPrintLayout,
  cloneBatchCrop,
  cloneBatchEnhance,
  computeBatchSlotCapacity,
  computeCanvasDrawGeometry,
  computeEffectivePhotoRotationDeg,
  computeSlotFrameInsetsMm,
  computeVisualCropWindowMm,
  DEFAULT_BATCH_CROP,
  DEFAULT_BATCH_ENHANCE,
  DEFAULT_BATCH_PHOTO_PRINT_OPTIONS,
  generateBatchPhotoPrintPdfBytes,
  getEffectivePhotoEnhance,
  hasActiveEnhance,
  hasCustomCrop,
  PHOTO_PRINT_PAPERS,
  PHOTO_PRINT_SIZES,
  recommendMarginForPaperAndSize,
  serializeBatchCropKey,
  serializeBatchEnhanceKey,
  type BatchPhotoPrintOptions,
  type BatchPrintPhotoItem,
} from './photoPrintBatch';
import { mmToPoints } from '../photoGeometry';

const SAMPLE_PNG_1X1 =
  'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';

function makePhoto(
  id: string,
  width: number,
  height: number,
  copies = 1,
  rotationDeg: 0 | 90 | 180 | 270 = 0
): BatchPrintPhotoItem {
  return {
    id,
    name: `${id}.png`,
    dataUrl: SAMPLE_PNG_1X1,
    width,
    height,
    copies,
    rotationDeg,
  };
}

describe('photoPrintBatch — Photo sizes & paper inheritance', () => {
  it('defines all 5 requested print sizes: 4x6, 5x7, 6x9, 10x15, 13x18 cm', () => {
    const ids = PHOTO_PRINT_SIZES.map((s) => s.id);
    assert.deepEqual(ids, ['4x6', '5x7', '6x9', '10x15', '13x18']);
    assert.equal(PHOTO_PRINT_SIZES[0].widthMm, 40);
    assert.equal(PHOTO_PRINT_SIZES[0].heightMm, 60);
    assert.equal(PHOTO_PRINT_SIZES[1].widthMm, 50);
    assert.equal(PHOTO_PRINT_SIZES[1].heightMm, 70);
    assert.equal(PHOTO_PRINT_SIZES[2].widthMm, 60);
    assert.equal(PHOTO_PRINT_SIZES[2].heightMm, 90);
    assert.equal(PHOTO_PRINT_SIZES[3].widthMm, 100);
    assert.equal(PHOTO_PRINT_SIZES[3].heightMm, 150);
    assert.equal(PHOTO_PRINT_SIZES[4].widthMm, 130);
    assert.equal(PHOTO_PRINT_SIZES[4].heightMm, 180);
  });

  it('inherits PhotoBooth paper sizes and adds 13x18cm and A3', () => {
    assert.equal(PHOTO_PRINT_PAPERS.A4.widthMm, 210);
    assert.equal(PHOTO_PRINT_PAPERS.A4.heightMm, 297);
    assert.equal(PHOTO_PRINT_PAPERS['10x15cm'].widthMm, 100);
    assert.equal(PHOTO_PRINT_PAPERS['10x15cm'].heightMm, 150);
    assert.equal(PHOTO_PRINT_PAPERS['13x18cm'].widthMm, 130);
    assert.equal(PHOTO_PRINT_PAPERS['13x18cm'].heightMm, 180);
    assert.equal(PHOTO_PRINT_PAPERS.A3.widthMm, 297);
    assert.equal(PHOTO_PRINT_PAPERS.A3.heightMm, 420);
  });
});

describe('photoPrintBatch — Optimal grid capacities on A4 & photo papers', () => {
  it('computes optimal capacities on A4 portrait (5mm margin, 2mm gap, autoRotateGrid)', () => {
    const expected: Record<'4x6' | '5x7' | '6x9' | '10x15' | '13x18', number> = {
      '4x6': 18,
      '5x7': 12,
      '6x9': 9,
      '10x15': 2,
      '13x18': 2,
    };

    for (const [sizeId, cap] of Object.entries(expected) as Array<
      ['4x6' | '5x7' | '6x9' | '10x15' | '13x18', number]
    >) {
      const res = computeBatchSlotCapacity({
        paperId: 'A4',
        sizeId,
        orientation: 'portrait',
        marginMm: 5,
        gapMm: 2,
        autoRotateGrid: true,
      });
      assert.equal(res.capacityPerPage, cap, `Expected ${cap} per A4 for ${sizeId}`);
    }
  });

  it('auto-recommends borderless 0mm margin when matching photo size to photo paper', () => {
    const r1 = recommendMarginForPaperAndSize('10x15cm', '10x15', 5);
    assert.equal(r1.marginMm, 0);
    assert.equal(r1.autoBorderless, true);

    const r2 = recommendMarginForPaperAndSize('13x18cm', '13x18', 5);
    assert.equal(r2.marginMm, 0);
    assert.equal(r2.autoBorderless, true);

    const r3 = recommendMarginForPaperAndSize('A4', '10x15', 5);
    assert.equal(r3.marginMm, 5);
    assert.equal(r3.autoBorderless, false);
  });

  it('fits 1 photo cleanly on exact-match 10x15cm and 13x18cm papers at 0mm margin', () => {
    const cap1015 = computeBatchSlotCapacity({
      paperId: '10x15cm',
      sizeId: '10x15',
      orientation: 'portrait',
      marginMm: 0,
      gapMm: 0,
      autoRotateGrid: true,
    });
    assert.equal(cap1015.capacityPerPage, 1);

    const cap1318 = computeBatchSlotCapacity({
      paperId: '13x18cm',
      sizeId: '13x18',
      orientation: 'portrait',
      marginMm: 0,
      gapMm: 0,
      autoRotateGrid: true,
    });
    assert.equal(cap1318.capacityPerPage, 1);
  });
});

describe('photoPrintBatch — Polaroid (Pola) frame & Lighting/Beauty state', () => {
  it('computes tall white bottom chin for Polaroid frame aligned to rotated photo bottom', () => {
    const upright = computeSlotFrameInsetsMm({
      slotWidthMm: 60,
      slotHeightMm: 90,
      frameStyle: 'pola',
      effectiveRotationDeg: 0,
    });
    assert.equal(upright.isPolaroid, true);
    assert.equal(upright.hasFrame, true);
    assert.ok(upright.bottomMm > upright.topMm * 3);
    assert.equal(upright.leftMm, upright.rightMm);
    assert.equal(upright.leftMm, upright.topMm);

    const rot90 = computeSlotFrameInsetsMm({
      slotWidthMm: 150,
      slotHeightMm: 100,
      frameStyle: 'pola',
      effectiveRotationDeg: 90,
    });
    assert.ok(rot90.leftMm > rot90.rightMm * 3);
    assert.equal(rot90.topMm, rot90.bottomMm);

    const rot180 = computeSlotFrameInsetsMm({
      slotWidthMm: 60,
      slotHeightMm: 90,
      frameStyle: 'pola',
      effectiveRotationDeg: 180,
    });
    assert.ok(rot180.topMm > rot180.bottomMm * 3);

    const rot270 = computeSlotFrameInsetsMm({
      slotWidthMm: 150,
      slotHeightMm: 100,
      frameStyle: 'pola',
      effectiveRotationDeg: 270,
    });
    assert.ok(rot270.rightMm > rot270.leftMm * 3);
  });

  it('resolves per-photo lighting/beauty overrides vs global settings cleanly', () => {
    assert.equal(hasActiveEnhance(DEFAULT_BATCH_ENHANCE), false);
    assert.equal(serializeBatchEnhanceKey(DEFAULT_BATCH_ENHANCE), 'orig');

    const global = cloneBatchEnhance();
    global.lighting.brightness = 18;
    global.beauty.intensity = 40;
    assert.equal(hasActiveEnhance(global), true);

    const custom = cloneBatchEnhance();
    custom.lighting.contrast = 25;
    custom.beauty.lipColor = 55;

    const photoDefault = makePhoto('p1', 900, 600);
    const photoCustom = { ...makePhoto('p2', 600, 900), customEnhance: custom };

    assert.equal(getEffectivePhotoEnhance(photoDefault, global).lighting.brightness, 18);
    assert.equal(getEffectivePhotoEnhance(photoCustom, global).lighting.contrast, 25);
    assert.equal(getEffectivePhotoEnhance(photoCustom, global).beauty.lipColor, 55);
    assert.notEqual(serializeBatchEnhanceKey(global), serializeBatchEnhanceKey(custom));
  });
});

describe('photoPrintBatch — Aspect mismatch detection & manual crop/alignment', () => {
  it('flags mismatched aspect ratios (16:9 or 1:1 on 2:3 print) and approves exact 2:3 match', () => {
    // 16:9 photo (1280x720) in 10x15 (150x100) slot -> mismatch ~18.5%, crop sides
    const wide = assessPhotoSlotAspectMismatch({
      photoWidth: 1280,
      photoHeight: 720,
      userRotationDeg: 0,
      slotWidthMm: 150,
      slotHeightMm: 100,
      frameStyle: 'none',
      innerBorderMm: 0,
      autoMatchPhotoOrientation: true,
    });
    assert.equal(wide.isMismatch, true);
    assert.equal(wide.direction, 'crop-sides');
    assert.ok(wide.cropLossPercent >= 14 && wide.cropLossPercent <= 20);

    // 1:1 square photo (800x800) in 6x9 (60x90) slot -> mismatch ~33%, crop sides
    const square = assessPhotoSlotAspectMismatch({
      photoWidth: 800,
      photoHeight: 800,
      userRotationDeg: 0,
      slotWidthMm: 60,
      slotHeightMm: 90,
      frameStyle: 'none',
      innerBorderMm: 0,
      autoMatchPhotoOrientation: true,
    });
    assert.equal(square.isMismatch, true);
    assert.ok(square.cropLossPercent >= 30);

    // Exact 2:3 photo (600x900) in 6x9 (60x90) slot -> matches cleanly
    const exact = assessPhotoSlotAspectMismatch({
      photoWidth: 600,
      photoHeight: 900,
      userRotationDeg: 0,
      slotWidthMm: 60,
      slotHeightMm: 90,
      frameStyle: 'none',
      innerBorderMm: 0,
      autoMatchPhotoOrientation: true,
    });
    assert.equal(exact.isMismatch, false);
    assert.equal(exact.direction, 'match');
  });

  it('computes visual crop window preserving Polaroid tall chin at bottom', () => {
    const win = computeVisualCropWindowMm({
      photoWidth: 1280,
      photoHeight: 720,
      userRotationDeg: 0,
      slotWidthMm: 60,
      slotHeightMm: 90,
      frameStyle: 'pola',
      innerBorderMm: 0,
      autoMatchPhotoOrientation: true,
    });
    assert.equal(win.isPolaroid, true);
    assert.equal(win.cardWidthMm, 90);
    assert.equal(win.cardHeightMm, 60);
    assert.ok(win.insetsVisual.bottomMm > win.insetsVisual.topMm * 2.5);
  });

  it('applies 1:1 drag deltas to panX/panY with clamping and honors flipHorizontal', () => {
    assert.equal(hasCustomCrop(DEFAULT_BATCH_CROP), false);
    assert.equal(serializeBatchCropKey(DEFAULT_BATCH_CROP), 'nocrop');

    // 1600x800 image inside 200x200 square window -> horizontal freedom exists
    const draggedRight = applyDragDeltaToBatchCrop({
      crop: cloneBatchCrop({ zoom: 1, panX: 0, panY: 0 }),
      deltaXPx: 50,
      deltaYPx: 0,
      windowWidthPx: 200,
      windowHeightPx: 200,
      sourceWidth: 1600,
      sourceHeight: 800,
    });
    assert.equal(hasCustomCrop(draggedRight), true);
    assert.ok(draggedRight.panX > 0.4 && draggedRight.panX <= 1);
    assert.equal(draggedRight.panY, 0);

    // Huge drag clamps safely to +1
    const clamped = applyDragDeltaToBatchCrop({
      crop: draggedRight,
      deltaXPx: 5000,
      deltaYPx: 0,
      windowWidthPx: 200,
      windowHeightPx: 200,
      sourceWidth: 1600,
      sourceHeight: 800,
    });
    assert.equal(clamped.panX, 1);

    // Flipped horizontal reverses panX direction
    const flipped = applyDragDeltaToBatchCrop({
      crop: cloneBatchCrop({ zoom: 1, panX: 0, panY: 0, flipHorizontal: true }),
      deltaXPx: 50,
      deltaYPx: 0,
      windowWidthPx: 200,
      windowHeightPx: 200,
      sourceWidth: 1600,
      sourceHeight: 800,
    });
    assert.ok(flipped.panX < -0.4);
  });
});

describe('photoPrintBatch — Bulk imposition, orientation & Polaroid PDF export', () => {
  it('auto-paginates 25 mixed photos across multiple A4 pages with zero overlap and strict margin bounds', () => {
    const items: BatchPrintPhotoItem[] = [];
    for (let i = 0; i < 10; i++) {
      items.push(
        makePhoto(
          `img-${i}`,
          i % 2 === 0 ? 1600 : 1200,
          i % 2 === 0 ? 1200 : 1600,
          i < 5 ? 3 : 2
        )
      );
    }

    const options: BatchPhotoPrintOptions = {
      ...DEFAULT_BATCH_PHOTO_PRINT_OPTIONS,
      sizeId: '6x9',
      paperId: 'A4',
      marginMm: 5,
      gapMm: 2,
    };

    const layout = calculateBatchPhotoPrintLayout(items, options);
    assert.equal(layout.fits, true);
    assert.equal(layout.totalPhotos, 25);
    assert.equal(layout.capacityPerPage, 9);
    assert.equal(layout.totalPages, 3);
    assert.equal(layout.pages[0].slots.length, 9);
    assert.equal(layout.pages[1].slots.length, 9);
    assert.equal(layout.pages[2].slots.length, 7);

    for (const page of layout.pages) {
      for (const s of page.slots) {
        assert.ok(s.xMm >= options.marginMm - 0.01);
        assert.ok(s.yMm >= options.marginMm - 0.01);
        assert.ok(s.xMm + s.widthMm <= page.paperWidthMm - options.marginMm + 0.01);
        assert.ok(s.yMm + s.heightMm <= page.paperHeightMm - options.marginMm + 0.01);
      }
      for (let a = 0; a < page.slots.length; a++) {
        for (let b = a + 1; b < page.slots.length; b++) {
          const sa = page.slots[a];
          const sb = page.slots[b];
          const overlapX = sa.xMm < sb.xMm + sb.widthMm - 0.01 && sa.xMm + sa.widthMm > sb.xMm + 0.01;
          const overlapY = sa.yMm < sb.yMm + sb.heightMm - 0.01 && sa.yMm + sa.heightMm > sb.yMm + 0.01;
          assert.equal(overlapX && overlapY, false, 'Slots must never overlap');
        }
      }
    }
  });

  it('auto-matches photo orientation to slot orientation when autoMatchPhotoOrientation is enabled', () => {
    assert.equal(
      computeEffectivePhotoRotationDeg({
        photoWidth: 1200,
        photoHeight: 800,
        userRotationDeg: 0,
        slotWidthMm: 150,
        slotHeightMm: 100,
        autoMatchPhotoOrientation: true,
      }),
      0
    );

    assert.equal(
      computeEffectivePhotoRotationDeg({
        photoWidth: 800,
        photoHeight: 1200,
        userRotationDeg: 0,
        slotWidthMm: 150,
        slotHeightMm: 100,
        autoMatchPhotoOrientation: true,
      }),
      90
    );

    assert.equal(
      computeEffectivePhotoRotationDeg({
        photoWidth: 800,
        photoHeight: 1200,
        userRotationDeg: 180,
        slotWidthMm: 150,
        slotHeightMm: 100,
        autoMatchPhotoOrientation: false,
      }),
      180
    );
  });

  it('computes cover and contain canvas draw geometries without distortion', () => {
    const cover = computeCanvasDrawGeometry(1600, 900, 1000, 1000, 'cover');
    assert.equal(cover.dw, 1000);
    assert.equal(cover.dh, 1000);
    assert.equal(cover.sw, 900);
    assert.equal(cover.sh, 900);

    const contain = computeCanvasDrawGeometry(1600, 800, 1000, 1000, 'contain');
    assert.equal(contain.dw, 1000);
    assert.equal(contain.dh, 500);
    assert.equal(contain.dx, 0);
    assert.equal(contain.dy, 250);
  });

  it('exports a valid multi-page exact-mm PDF with Polaroid frames & custom crop via pdf-lib', async () => {
    const items = [
      {
        ...makePhoto('a', 1280, 720, 2),
        crop: cloneBatchCrop({ zoom: 1.35, panX: 0.4, panY: -0.2, fineRotationDeg: 2.5, customized: true }),
      },
      makePhoto('b', 600, 900, 2),
      makePhoto('c', 900, 600, 1),
    ];
    const options: BatchPhotoPrintOptions = {
      ...DEFAULT_BATCH_PHOTO_PRINT_OPTIONS,
      sizeId: '10x15',
      paperId: 'A4',
      frameStyle: 'pola',
    };
    const layout = calculateBatchPhotoPrintLayout(items, options);
    assert.equal(layout.totalPages, 3);

    const pdfBytes = await generateBatchPhotoPrintPdfBytes(items, layout, options);
    assert.ok(pdfBytes.byteLength > 500);

    const parsed = await PDFDocument.load(pdfBytes);
    assert.equal(parsed.getPageCount(), 3);
    const { width, height } = parsed.getPage(0).getSize();
    assert.ok(Math.abs(width - mmToPoints(210)) < 0.5);
    assert.ok(Math.abs(height - mmToPoints(297)) < 0.5);
  });
});
