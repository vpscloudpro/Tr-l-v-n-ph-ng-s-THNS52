import test from 'node:test';
import assert from 'node:assert/strict';
import {
  applyPaperSizeWithAutoFill,
  calculatePrintLayout,
  computePaperPreviewBox,
} from './printLayout';
import {
  COMBO_PHOTO_SIZE_ID,
  DEFAULT_PRINT_LAYOUT,
  PAPER_SIZES,
  PHOTO_SIZE_PRESETS,
} from './constants';

test('Paper dimensions distinguish A6 from 4x6 inch and 10x15 cm', () => {
  assert.equal(PAPER_SIZES.A6.widthMm, 105);
  assert.equal(PAPER_SIZES.A6.heightMm, 148);
  assert.equal(PAPER_SIZES['4x6in'].widthMm, 101.6);
  assert.equal(PAPER_SIZES['10x15cm'].widthMm, 100);
  assert.notEqual(PAPER_SIZES.A6.widthMm, PAPER_SIZES['4x6in'].widthMm);
});

test('A6 portrait fits 3x4 cm photos with 5mm margin and 2mm gap inside safe printable bounds', () => {
  const result = calculatePrintLayout({
    photoSize: { widthMm: 30, heightMm: 40 },
    layout: {
      paperId: 'A6',
      orientation: 'portrait',
      quantity: 9,
      autoRotatePhoto: true,
      rotatePhoto90: false,
      marginMm: 5,
      gapXMm: 2,
      gapYMm: 2,
      showCutMarks: true,
    },
  });

  assert.equal(result.fits, true);
  // Printable: 95 x 138 mm. 3x3 of 30x40 with 2mm gap = 94 x 124 mm (9 photos/page)
  assert.equal(result.capacityPerPage, 9);
  assert.equal(result.totalPages, 1);

  for (const photo of result.pages[0].photos) {
    assert.ok(photo.xMm >= 5 - 1e-6);
    assert.ok(photo.yMm >= 5 - 1e-6);
    assert.ok(photo.xMm + photo.widthMm <= 105 - 5 + 1e-6);
    assert.ok(photo.yMm + photo.heightMm <= 148 - 5 + 1e-6);
  }
});

test('Multiple pages paginate correctly when quantity exceeds single sheet capacity', () => {
  const result = calculatePrintLayout({
    photoSize: { widthMm: 40, heightMm: 60 },
    layout: {
      paperId: 'A6',
      orientation: 'portrait',
      quantity: 10,
      autoRotatePhoto: true,
      rotatePhoto90: false,
      marginMm: 5,
      gapXMm: 2,
      gapYMm: 2,
      showCutMarks: true,
    },
  });

  assert.equal(result.fits, true);
  assert.equal(result.capacityPerPage, 4);
  assert.equal(result.totalPages, 3);
  assert.equal(result.pages[0].photos.length, 4);
  assert.equal(result.pages[1].photos.length, 4);
  assert.equal(result.pages[2].photos.length, 2);
});

test('A5 and A4 paper layouts compute maximum capacities accurately without clipping', () => {
  const a5 = calculatePrintLayout({
    photoSize: { widthMm: 30, heightMm: 40 },
    layout: {
      paperId: 'A5',
      orientation: 'portrait',
      quantity: 20,
      autoRotatePhoto: true,
      rotatePhoto90: false,
      marginMm: 5,
      gapXMm: 2,
      gapYMm: 2,
      showCutMarks: true,
    },
  });
  assert.equal(a5.fits, true);
  assert.ok(a5.capacityPerPage >= 16);

  const a4 = calculatePrintLayout({
    photoSize: { widthMm: 30, heightMm: 40 },
    layout: {
      paperId: 'A4',
      orientation: 'portrait',
      quantity: 40,
      autoRotatePhoto: true,
      rotatePhoto90: false,
      marginMm: 5,
      gapXMm: 2,
      gapYMm: 2,
      showCutMarks: true,
    },
  });
  assert.equal(a4.fits, true);
  assert.ok(a4.capacityPerPage >= 36);
});

test('computePaperPreviewBox preserves exact aspect ratios (never square) and scales A6 < A5 < A4', () => {
  const a6Portrait = computePaperPreviewBox({
    paperWidthMm: 105,
    paperHeightMm: 148,
    maxWidthPx: 320,
    maxHeightPx: 340,
  });
  const a6Landscape = computePaperPreviewBox({
    paperWidthMm: 148,
    paperHeightMm: 105,
    maxWidthPx: 320,
    maxHeightPx: 340,
  });
  const p10x15 = computePaperPreviewBox({
    paperWidthMm: 100,
    paperHeightMm: 150,
    maxWidthPx: 320,
    maxHeightPx: 340,
  });
  const a5Portrait = computePaperPreviewBox({
    paperWidthMm: 148,
    paperHeightMm: 210,
    maxWidthPx: 320,
    maxHeightPx: 340,
  });
  const a4Portrait = computePaperPreviewBox({
    paperWidthMm: 210,
    paperHeightMm: 297,
    maxWidthPx: 320,
    maxHeightPx: 340,
  });

  // Portrait papers are strictly taller than wide (~0.709 for A6, ~0.667 for 10x15)
  assert.ok(a6Portrait.widthPx < a6Portrait.heightPx);
  assert.ok(Math.abs(a6Portrait.widthPx / a6Portrait.heightPx - 105 / 148) < 0.015);
  assert.ok(Math.abs(p10x15.widthPx / p10x15.heightPx - 100 / 150) < 0.015);

  // Landscape paper is strictly wider than tall (~1.41)
  assert.ok(a6Landscape.widthPx > a6Landscape.heightPx);
  assert.ok(Math.abs(a6Landscape.widthPx / a6Landscape.heightPx - 148 / 105) < 0.015);

  // Physical footprint visibly grows from A6 -> A5 -> A4
  assert.ok(a6Portrait.heightPx < a5Portrait.heightPx);
  assert.ok(a5Portrait.heightPx < a4Portrait.heightPx);
});

test('applyPaperSizeWithAutoFill automatically increases and decreases quantity to fill 1 page', () => {
  const photo3x4 = { widthMm: 30, heightMm: 40 };
  const baseLayout = {
    paperId: 'A6' as const,
    orientation: 'portrait' as const,
    quantity: 4,
    autoRotatePhoto: true,
    rotatePhoto90: false,
    marginMm: 5,
    gapXMm: 2,
    gapYMm: 2,
    showCutMarks: true,
  };

  // Selecting A6 auto-fills to 9 photos (1 full A6 page)
  const onA6 = applyPaperSizeWithAutoFill({ paperId: 'A6', photoSize: photo3x4, layout: baseLayout });
  assert.equal(onA6.paperId, 'A6');
  assert.equal(onA6.quantity, 9);

  // Switching up to A4 auto-increases to full A4 1-page capacity (> 36)
  const onA4 = applyPaperSizeWithAutoFill({ paperId: 'A4', photoSize: photo3x4, layout: onA6 });
  assert.equal(onA4.paperId, 'A4');
  assert.ok(onA4.quantity >= 36);
  const a4Check = calculatePrintLayout({ photoSize: photo3x4, layout: onA4 });
  assert.equal(a4Check.totalPages, 1);
  assert.equal(onA4.quantity, a4Check.capacityPerPage);

  // Switching down to A5 auto-decreases to full A5 1-page capacity
  const onA5 = applyPaperSizeWithAutoFill({ paperId: 'A5', photoSize: photo3x4, layout: onA4 });
  assert.equal(onA5.paperId, 'A5');
  assert.ok(onA5.quantity < onA4.quantity && onA5.quantity > onA6.quantity);
  const a5Check = calculatePrintLayout({ photoSize: photo3x4, layout: onA5 });
  assert.equal(a5Check.totalPages, 1);
  assert.equal(onA5.quantity, a5Check.capacityPerPage);

  // Switching back down to A6 auto-decreases back to 9 photos (1 page)
  const backToA6 = applyPaperSizeWithAutoFill({ paperId: 'A6', photoSize: photo3x4, layout: onA5 });
  assert.equal(backToA6.quantity, 9);
});

test('Default print layout gaps are 0.5mm and Hộ chiếu Việt Nam is replaced by Bộ ảnh thẻ', () => {
  assert.equal(DEFAULT_PRINT_LAYOUT.gapXMm, 0.5);
  assert.equal(DEFAULT_PRINT_LAYOUT.gapYMm, 0.5);

  assert.equal(
    PHOTO_SIZE_PRESETS.some((p) => p.id === 'vn-passport' || p.name.includes('Hộ chiếu')),
    false
  );
  const combo = PHOTO_SIZE_PRESETS.find((p) => p.id === COMBO_PHOTO_SIZE_ID);
  assert.ok(combo);
  assert.equal(combo.name, 'Bộ ảnh thẻ');
  assert.equal(combo.category, 'combo');
});

test('Bộ ảnh thẻ places 2 horizontal 4x6 + 3x4 on A6/10x15/4x6in and 4 (or 2) horizontal 4x6 + 3x4 on A5/A4 without overlap', () => {
  const combo = PHOTO_SIZE_PRESETS.find((p) => p.id === COMBO_PHOTO_SIZE_ID)!;

  const assertNoOverlapAndInBounds = (
    res: ReturnType<typeof calculatePrintLayout>,
    marginMm: number
  ) => {
    assert.equal(res.fits, true);
    assert.equal(res.isCombo, true);
    const photos = res.pages[0].photos;
    for (let i = 0; i < photos.length; i++) {
      const a = photos[i];
      assert.ok(a.xMm >= marginMm - 1e-4, `xMm=${a.xMm} < margin=${marginMm}`);
      assert.ok(a.yMm >= marginMm - 1e-4, `yMm=${a.yMm} < margin=${marginMm}`);
      assert.ok(a.xMm + a.widthMm <= res.paperWidthMm - marginMm + 1e-4);
      assert.ok(a.yMm + a.heightMm <= res.paperHeightMm - marginMm + 1e-4);
      if (a.sizeLabel === '4×6') {
        assert.equal(a.widthMm, 60);
        assert.equal(a.heightMm, 40);
        assert.equal(a.rotated90, true);
      } else {
        assert.equal(a.sizeLabel, '3×4');
        assert.equal(a.widthMm, 30);
        assert.equal(a.heightMm, 40);
        assert.equal(a.rotated90, false);
      }
      for (let j = i + 1; j < photos.length; j++) {
        const b = photos[j];
        const separated =
          a.xMm + a.widthMm <= b.xMm + 1e-4 ||
          b.xMm + b.widthMm <= a.xMm + 1e-4 ||
          a.yMm + a.heightMm <= b.yMm + 1e-4 ||
          b.yMm + b.heightMm <= a.yMm + 1e-4;
        assert.ok(separated, `Photos ${i} and ${j} overlap`);
      }
    }
  };

  // Small sheets: A6, 10x15cm, 4x6in -> at least 2 horizontal 4x6 + 3x4 photos
  for (const pid of ['A6', '10x15cm', '4x6in'] as const) {
    const auto = applyPaperSizeWithAutoFill({
      paperId: pid,
      photoSize: combo,
      layout: DEFAULT_PRINT_LAYOUT,
    });
    assert.equal(auto.combo4x6Count, 2);
    const res = calculatePrintLayout({ photoSize: combo, layout: auto });
    assertNoOverlapAndInBounds(res, auto.marginMm);
    assert.equal(res.combo4x6CountPerPage, 2);
    assert.ok((res.combo3x4CountPerPage ?? 0) >= 2);
    assert.deepEqual(res.supportedCombo4x6Counts, [2]);
  }

  // Larger sheets: A5, A4 -> auto-defaults to 4 horizontal 4x6 + 3x4, and also supports 2 horizontal 4x6
  for (const pid of ['A5', 'A4'] as const) {
    const auto4 = applyPaperSizeWithAutoFill({
      paperId: pid,
      photoSize: combo,
      layout: DEFAULT_PRINT_LAYOUT,
    });
    assert.equal(auto4.combo4x6Count, 4);
    const res4 = calculatePrintLayout({ photoSize: combo, layout: auto4 });
    assertNoOverlapAndInBounds(res4, auto4.marginMm);
    assert.equal(res4.combo4x6CountPerPage, 4);
    assert.ok((res4.combo3x4CountPerPage ?? 0) >= 8);
    assert.deepEqual(res4.supportedCombo4x6Counts, [2, 4]);

    const auto2 = applyPaperSizeWithAutoFill({
      paperId: pid,
      photoSize: combo,
      layout: auto4,
      combo4x6Count: 2,
    });
    assert.equal(auto2.combo4x6Count, 2);
    const res2 = calculatePrintLayout({ photoSize: combo, layout: auto2 });
    assertNoOverlapAndInBounds(res2, auto2.marginMm);
    assert.equal(res2.combo4x6CountPerPage, 2);
    assert.ok((res2.combo3x4CountPerPage ?? 0) > (res4.combo3x4CountPerPage ?? 0));
  }
});
