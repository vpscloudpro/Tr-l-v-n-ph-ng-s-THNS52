import test from 'node:test';
import assert from 'node:assert/strict';
import {
  assessSourceResolution,
  computeAutoCenterTransform,
  computeCoverCropRect,
  describeFlipMode,
  getFlipScale,
  mapPreviewPointToMaskPoint,
  mmToPixels,
  mmToPoints,
  pointsToMm,
} from './photoGeometry';

test('mmToPoints and pointsToMm convert accurately at 72 pt/in', () => {
  const a6W = mmToPoints(105);
  const a6H = mmToPoints(148);
  assert.ok(Math.abs(a6W - 297.6378) < 0.01);
  assert.ok(Math.abs(a6H - 419.5275) < 0.01);
  assert.ok(Math.abs(pointsToMm(a6W) - 105) < 0.001);
});

test('mmToPixels computes 300 DPI dimensions for 3x4 cm and 4x6 cm', () => {
  assert.equal(mmToPixels(30, 300), 354);
  assert.equal(mmToPixels(40, 300), 472);
  assert.equal(mmToPixels(60, 300), 709);
});

test('computeCoverCropRect preserves exact target aspect ratio without stretching', () => {
  // 16:9 landscape photo cropped to 3:4 portrait ID photo
  const rect = computeCoverCropRect(1920, 1080, 3 / 4, 1, 0, 0);
  const aspect = rect.sw / rect.sh;
  assert.ok(Math.abs(aspect - 0.75) < 0.0001);
  assert.ok(rect.sx >= 0 && rect.sy >= 0);
  assert.ok(rect.sx + rect.sw <= 1920 + 0.01);
  assert.ok(rect.sy + rect.sh <= 1080 + 0.01);
});

test('computeAutoCenterTransform straightens head and zooms toward face box', () => {
  const transform = computeAutoCenterTransform(
    {
      faceCount: 1,
      faceBox: { x: 0.35, y: 0.25, width: 0.3, height: 0.3 },
      rollDegrees: 4.5,
      lightingScore: 0.8,
      statusCode: 'straighten',
      message: 'Giữ đầu thẳng',
      engine: 'local-analyzer',
    },
    1200,
    1600,
    0.75
  );
  assert.equal(transform.rotationDeg, -4.5);
  assert.equal(transform.flipHorizontal, false);
  assert.equal(transform.flipVertical, false);
  assert.ok(transform.zoom > 1.2);
});

test('flip helpers compute exact scale, mask mapping, labels, and mirrored roll sign', () => {
  assert.deepEqual(getFlipScale(false, false), { scaleX: 1, scaleY: 1 });
  assert.deepEqual(getFlipScale(true, false), { scaleX: -1, scaleY: 1 });
  assert.deepEqual(getFlipScale(true, true), { scaleX: -1, scaleY: -1 });

  const mapped = mapPreviewPointToMaskPoint(0.2, 0.3, true, true);
  assert.ok(Math.abs(mapped.x - 0.8) < 1e-6);
  assert.ok(Math.abs(mapped.y - 0.7) < 1e-6);

  assert.equal(describeFlipMode(false, false), 'Ảnh gốc');
  assert.equal(describeFlipMode(true, false), 'Lật ngang (đổi chiều)');
  assert.equal(describeFlipMode(false, true), 'Lật dọc (lộn ngược)');
  assert.equal(describeFlipMode(true, true), 'Lật ngang & dọc');

  const mirroredAuto = computeAutoCenterTransform(
    {
      faceCount: 1,
      faceBox: { x: 0.35, y: 0.25, width: 0.3, height: 0.3 },
      rollDegrees: 4.5,
      lightingScore: 0.8,
      statusCode: 'straighten',
      message: 'Giữ đầu thẳng',
      engine: 'local-analyzer',
    },
    1200,
    1600,
    0.75,
    true,
    { flipHorizontal: true, flipVertical: false }
  );
  assert.equal(mirroredAuto.flipHorizontal, true);
  assert.equal(mirroredAuto.flipVertical, false);
  assert.equal(mirroredAuto.rotationDeg, 4.5);
});

test('assessSourceResolution flags low-DPI crops and approves >= 300 DPI', () => {
  const highRes = assessSourceResolution(1200, 1600, 30, 40);
  assert.equal(highRes.isLowResolution, false);
  assert.equal(highRes.level, 'good');

  const lowRes = assessSourceResolution(150, 200, 30, 40);
  assert.equal(lowRes.isLowResolution, true);
  assert.equal(lowRes.level, 'low');
});
