import test from 'node:test';
import assert from 'node:assert/strict';
import {
  A4_PAPER_PX,
  computeEffectiveScale,
  computeFitScale,
  computePageBreaks,
  computeScaledBoxSize,
  mmToCssPx,
  ptToCssPx,
  stepPreviewScale,
} from './paperPreview';

test('A4 physical CSS pixel geometry and NĐ 30 margins convert accurately at 96 DPI', () => {
  assert.equal(A4_PAPER_PX.widthPx, 794);
  assert.equal(A4_PAPER_PX.heightPx, 1123);
  assert.equal(mmToCssPx(30), 113); // Lề trái NĐ 30
  assert.equal(mmToCssPx(20), 76); // Lề trên/dưới/phải NĐ 30
  assert.equal(ptToCssPx(14), 18.67);
});

test('computeFitScale scales A4 proportionally on mobile and caps at 100% on wide desktop', () => {
  // Mobile 390px viewport (~358px container inside page padding)
  const mobileFit = computeFitScale(358, A4_PAPER_PX.widthPx, 16);
  assert.ok(mobileFit > 0.4 && mobileFit < 0.46, `Expected ~0.43, got ${mobileFit}`);

  // Desktop wide container (960px) caps at 1.0 (true A4 size)
  const desktopFit = computeFitScale(960, A4_PAPER_PX.widthPx, 24);
  assert.equal(desktopFit, 1);
});

test('computeEffectiveScale switches cleanly between fit, actual 100%, and custom zoom', () => {
  assert.equal(computeEffectiveScale('fit', 0.43, 1.25), 0.43);
  assert.equal(computeEffectiveScale('actual', 0.43, 1.25), 1);
  assert.equal(computeEffectiveScale('custom', 0.43, 1.25), 1.25);
  assert.equal(stepPreviewScale(1, 'in'), 1.15);
  assert.equal(stepPreviewScale(0.3, 'out'), 0.25); // clamped at MIN_PREVIEW_SCALE
});

test('computeScaledBoxSize matches exact scaled dimensions with no overflow or ghost space', () => {
  const box = computeScaledBoxSize(794, 1123, 0.43);
  assert.equal(box.width, Math.ceil(794 * 0.43));
  assert.equal(box.height, Math.ceil(1123 * 0.43));
});

test('computePageBreaks accurately detects single-page and multi-page A4 boundaries', () => {
  const onePage = computePageBreaks(1123, 1123);
  assert.equal(onePage.pageCount, 1);
  assert.deepEqual(onePage.breakOffsetsPx, []);

  // Subpixel rounding tolerance (+4px should still count as 1 page)
  const slightRounding = computePageBreaks(1127, 1123);
  assert.equal(slightRounding.pageCount, 1);

  const twoPages = computePageBreaks(1580, 1123);
  assert.equal(twoPages.pageCount, 2);
  assert.deepEqual(twoPages.breakOffsetsPx, [1123]);

  const threePages = computePageBreaks(2600, 1123);
  assert.equal(threePages.pageCount, 3);
  assert.deepEqual(threePages.breakOffsetsPx, [1123, 2246]);
});
