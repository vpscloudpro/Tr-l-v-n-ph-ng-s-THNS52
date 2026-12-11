import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import {
  applyOutfitDragDelta,
  applyOutfitHandleDelta,
  clampOutfitOverlayTransform,
  computeOutfitDrawRect,
  DEFAULT_OUTFIT_OVERLAY_TRANSFORM,
  getOutfitOverlayById,
  getOutfitOverlayDataUrl,
  getOutfitOverlaysByGender,
  OUTFIT_ASSET_ASPECT,
  OUTFIT_OVERLAY_CATALOG,
} from './outfitOverlays';

test('Outfit catalog provides distinct men and women collections backed by real PNG files', () => {
  const male = getOutfitOverlaysByGender('male');
  const female = getOutfitOverlaysByGender('female');

  assert.ok(male.length >= 5, 'Men collection should have at least 5 real photographic outfits');
  assert.ok(female.length >= 5, 'Women collection should have at least 5 real photographic outfits');
  assert.equal(male.length + female.length, OUTFIT_OVERLAY_CATALOG.length);

  for (const item of OUTFIT_OVERLAY_CATALOG) {
    assert.ok(getOutfitOverlayById(item.id));
    const url = getOutfitOverlayDataUrl(item.id);
    assert.ok(url !== null && url.startsWith('/outfits/') && url.endsWith('.png'), `Expected PNG path for ${item.id}`);

    const filePath = path.resolve(process.cwd(), 'public', url.replace(/^\//, ''));
    assert.ok(fs.existsSync(filePath), `PNG asset must exist on disk: ${filePath}`);
    const header = fs.readFileSync(filePath).subarray(0, 8);
    // Verify genuine PNG signature (89 50 4E 47 0D 0A 1A 0A)
    assert.deepEqual(
      Array.from(header),
      [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a],
      `Asset ${item.id} must be a genuine PNG file`
    );
  }

  // Legacy saved IDs resolve cleanly to real photographic garments
  assert.equal(getOutfitOverlayById('men-white-shirt')?.id, 'men-white-shirt-tie');
  assert.equal(getOutfitOverlayById('women-white-shirt')?.id, 'women-black-blazer');
});

test('clampOutfitOverlayTransform enforces safe geometric bounds', () => {
  const clamped = clampOutfitOverlayTransform({
    offsetX: 5,
    offsetY: -5,
    scale: 10,
    widthScale: 0.1,
    heightScale: 5,
    rotationDeg: 90,
  });

  assert.equal(clamped.offsetX, 0.45);
  assert.equal(clamped.offsetY, -0.35);
  assert.equal(clamped.scale, 1.6);
  assert.equal(clamped.widthScale, 0.75);
  assert.equal(clamped.heightScale, 1.35);
  assert.equal(clamped.rotationDeg, 15);
});

test('applyOutfitDragDelta and applyOutfitHandleDelta adjust position, uniform scale, and shoulder width', () => {
  const moved = applyOutfitDragDelta(DEFAULT_OUTFIT_OVERLAY_TRANSFORM, 0.12, -0.08);
  assert.equal(moved.offsetX, 0.12);
  assert.equal(moved.offsetY, -0.08);

  const scaledUp = applyOutfitHandleDelta(DEFAULT_OUTFIT_OVERLAY_TRANSFORM, 'scale-se', 0.2, 0.2);
  assert.ok(scaledUp.scale > 1.2);

  const widenedRight = applyOutfitHandleDelta(DEFAULT_OUTFIT_OVERLAY_TRANSFORM, 'width-e', 0.15, 0);
  assert.ok(widenedRight.widthScale > 1.15);

  const widenedLeft = applyOutfitHandleDelta(DEFAULT_OUTFIT_OVERLAY_TRANSFORM, 'width-w', -0.15, 0);
  assert.ok(widenedLeft.widthScale > 1.15);
});

test('computeOutfitDrawRect preserves photographic aspect ratio and anchors collar at neck zone', () => {
  const base = computeOutfitDrawRect(300, 400, DEFAULT_OUTFIT_OVERLAY_TRANSFORM);
  assert.equal(base.cx, 150);
  assert.ok(base.cy > 320);
  assert.ok(base.drawW > 300);
  assert.ok(Math.abs(base.drawW / base.drawH - OUTFIT_ASSET_ASPECT) < 0.01);
  assert.ok(base.frameWidthPct > 50 && base.frameHeightPct > 25);

  const shifted = computeOutfitDrawRect(300, 400, {
    ...DEFAULT_OUTFIT_OVERLAY_TRANSFORM,
    offsetX: 0.1,
    offsetY: -0.1,
    scale: 1.2,
    rotationDeg: 5,
  });
  assert.ok(shifted.cx > base.cx);
  assert.ok(shifted.cy < base.cy);
  assert.ok(shifted.drawW > base.drawW);
  assert.ok(shifted.rotationRad > 0);
});
