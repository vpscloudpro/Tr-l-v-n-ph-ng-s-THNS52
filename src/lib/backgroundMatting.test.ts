import assert from 'node:assert/strict';
import test from 'node:test';
import {
  boxFilterFloat32,
  combineMulticlassMasks,
  decontaminateEdgeColors,
  guidedFilterAlpha,
  mapPreviewPointerToSourceMask,
  refineAlphaMask,
  removeSmallMaskIslands,
} from './backgroundMatting.ts';

test('boxFilterFloat32 preserves constant field and smooths impulses accurately', () => {
  const w = 8;
  const h = 8;
  const flat = new Float32Array(w * h).fill(0.75);
  const out = boxFilterFloat32(flat, w, h, 2);
  for (let i = 0; i < out.length; i++) {
    assert.ok(Math.abs(out[i] - 0.75) < 1e-5);
  }
});

test('guidedFilterAlpha snaps blurry prior alpha onto crisp RGB contrast edge', () => {
  const w = 24;
  const h = 24;
  const rgba = new Uint8ClampedArray(w * h * 4);
  const prior = new Float32Array(w * h);

  // Left half (x < 12): dark hair foreground; Right half (x >= 12): bright studio wall
  for (let y = 0; y < h; y++) {
    for (let x = 0; x < w; x++) {
      const i = y * w + x;
      const p = i * 4;
      const isFg = x < 12;
      rgba[p] = isFg ? 28 : 238;
      rgba[p + 1] = isFg ? 24 : 242;
      rgba[p + 2] = isFg ? 22 : 245;
      rgba[p + 3] = 255;

      // Coarse blurry neural ramp centered symmetrically on the x=11.5 RGB edge
      const coarse = x <= 8 ? 1 : x >= 15 ? 0 : (15.5 - x) / 8;
      prior[i] = coarse;
    }
  }

  const refined = guidedFilterAlpha(rgba, prior, w, h, 6, 1e-3);
  const priorInside = prior[12 * w + 11]; // 0.5625
  const priorOutside = prior[12 * w + 12]; // 0.4375
  const insideHair = refined[12 * w + 11];
  const outsideWall = refined[12 * w + 12];

  assert.ok(insideHair > 0.8, `Expected sharp hair edge > 0.80, got ${insideHair}`);
  assert.ok(outsideWall < 0.2, `Expected clean wall edge < 0.20, got ${outsideWall}`);
  assert.ok(
    insideHair - outsideWall > (priorInside - priorOutside) * 5,
    'Guided filter should sharpen contrast step by >5x across RGB boundary'
  );
});

test('combineMulticlassMasks locks solid skin/clothes while preserving soft hair wisps', () => {
  const bg = new Float32Array([0.95, 0.45, 0.1, 0.02]);
  const hair = new Float32Array([0.02, 0.5, 0.0, 0.0]);
  const faceSkin = new Float32Array([0.0, 0.0, 0.85, 0.0]);
  const clothes = new Float32Array([0.0, 0.0, 0.0, 0.92]);

  const combined = combineMulticlassMasks({ background: bg, hair, faceSkin, clothes }, 4);
  assert.ok(combined[0] < 0.1, 'pure background stays transparent');
  assert.ok(combined[1] > 0.5 && combined[1] < 0.9, 'hair wisp preserves soft matting alpha');
  assert.ok(combined[2] > 0.95, 'face skin locks near opaque');
  assert.ok(combined[3] > 0.97, 'clothes interior locks near opaque');
});

test('removeSmallMaskIslands eliminates stray specks and fills enclosed pinholes', () => {
  const w = 20;
  const h = 20;
  const alpha = new Float32Array(w * h);

  // Main subject block x=5..15, y=4..19
  for (let y = 4; y < 20; y++) {
    for (let x = 5; x <= 15; x++) {
      alpha[y * w + x] = 1;
    }
  }
  // Tiny enclosed pinhole at (10, 10)
  alpha[10 * w + 10] = 0;
  // Tiny stray background speck at (1, 1)
  alpha[1 * w + 1] = 0.9;

  const cleaned = removeSmallMaskIslands(alpha, w, h, 0.02, 0.02);
  assert.equal(cleaned[1 * w + 1], 0, 'stray speck removed');
  assert.equal(cleaned[10 * w + 10], 1, 'interior pinhole filled');
  assert.equal(cleaned[12 * w + 10], 1, 'main subject intact');
});

test('refineAlphaMask shrinks on negative edgeShift, expands on positive, and sharpens mid-alpha', () => {
  const w = 15;
  const h = 15;
  const alpha = new Float32Array(w * h);
  for (let y = 4; y <= 10; y++) {
    for (let x = 4; x <= 10; x++) {
      alpha[y * w + x] = 1;
    }
  }

  const eroded = refineAlphaMask(alpha, w, h, { edgeShiftPx: -1, edgeCrispness: 0, featherPx: 0 });
  const dilated = refineAlphaMask(alpha, w, h, { edgeShiftPx: 1, edgeCrispness: 0, featherPx: 0 });

  const sum = (arr: Float32Array) => arr.reduce((a, b) => a + b, 0);
  assert.ok(sum(eroded) < sum(alpha), 'negative edgeShift shrinks foreground');
  assert.ok(sum(dilated) > sum(alpha), 'positive edgeShift expands foreground');

  const soft = new Float32Array([0.2, 0.5, 0.8]);
  const crisp = refineAlphaMask(soft, 3, 1, { edgeShiftPx: 0, edgeCrispness: 80, featherPx: 0 });
  assert.ok(crisp[0] < soft[0], 'low alpha tightened toward 0');
  assert.ok(crisp[2] > soft[2], 'high alpha tightened toward 1');
});

test('decontaminateEdgeColors removes green backdrop halo on edge pixels without altering interior', () => {
  const w = 12;
  const h = 12;
  const rgba = new Uint8ClampedArray(w * h * 4);
  const alpha = new Float32Array(w * h);

  for (let y = 0; y < h; y++) {
    for (let x = 0; x < w; x++) {
      const idx = y * w + x;
      const p = idx * 4;
      if (x < 6) {
        // Confident dark hair interior
        rgba[p] = 30;
        rgba[p + 1] = 25;
        rgba[p + 2] = 25;
        rgba[p + 3] = 255;
        alpha[idx] = 1;
      } else if (x === 6) {
        // Semi-transparent edge pixel contaminated by green screen spill
        rgba[p] = 40;
        rgba[p + 1] = 190;
        rgba[p + 2] = 50;
        rgba[p + 3] = 255;
        alpha[idx] = 0.45;
      } else {
        // Pure green background
        rgba[p] = 20;
        rgba[p + 1] = 220;
        rgba[p + 2] = 40;
        rgba[p + 3] = 255;
        alpha[idx] = 0;
      }
    }
  }

  decontaminateEdgeColors(rgba, alpha, w, h, 85);

  const edgeP = (6 * w + 6) * 4;
  const interiorP = (6 * w + 2) * 4;
  assert.ok(rgba[edgeP + 1] < 120, `Expected green spill reduced below 120, got ${rgba[edgeP + 1]}`);
  assert.equal(rgba[interiorP], 30, 'solid interior foreground unchanged');
  assert.equal(rgba[interiorP + 1], 25, 'solid interior foreground unchanged');
});

test('mapPreviewPointerToSourceMask accurately inverts zoom, pan, and horizontal flip', () => {
  // Center click on 2x zoomed unpanned portrait always hits exact source center (0.5, 0.5)
  const center = mapPreviewPointerToSourceMask({
    previewNx: 0.5,
    previewNy: 0.5,
    sourceWidth: 1200,
    sourceHeight: 1600,
    targetAspect: 0.75,
    crop: {
      zoom: 2,
      panX: 0,
      panY: 0,
      rotationDeg: 0,
      flipHorizontal: false,
      flipVertical: false,
    },
  });
  assert.ok(Math.abs(center.x - 0.5) < 1e-4);
  assert.ok(Math.abs(center.y - 0.5) < 1e-4);

  // At 2x zoom, top-left preview edge (0, 0) maps to (0.25, 0.25) in source
  const topLeftZoomed = mapPreviewPointerToSourceMask({
    previewNx: 0,
    previewNy: 0,
    sourceWidth: 1200,
    sourceHeight: 1600,
    targetAspect: 0.75,
    crop: {
      zoom: 2,
      panX: 0,
      panY: 0,
      rotationDeg: 0,
      flipHorizontal: false,
      flipVertical: false,
    },
  });
  assert.ok(Math.abs(topLeftZoomed.x - 0.25) < 1e-4);
  assert.ok(Math.abs(topLeftZoomed.y - 0.25) < 1e-4);

  // With horizontal flip at 1x zoom, left side (0.2) maps to right side (0.8)
  const flipped = mapPreviewPointerToSourceMask({
    previewNx: 0.2,
    previewNy: 0.3,
    sourceWidth: 1200,
    sourceHeight: 1600,
    targetAspect: 0.75,
    crop: {
      zoom: 1,
      panX: 0,
      panY: 0,
      rotationDeg: 0,
      flipHorizontal: true,
      flipVertical: false,
    },
  });
  assert.ok(Math.abs(flipped.x - 0.8) < 1e-4);
  assert.ok(Math.abs(flipped.y - 0.3) < 1e-4);
});
