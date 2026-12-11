import assert from 'node:assert/strict';
import { describe, it } from 'node:test';
import { applyBeautyMakeupToPixels, detectPortraitFaceRoi } from './beautyMakeup';
import { normalizeLoadedProject } from './projectSerializer';
import type { FaceMakeupLandmarks } from '../types/photobooth';

/**
 * Generates a synthetic 160x200 RGBA ID-photo portrait buffer with:
 * - Solid studio blue backdrop (31, 111, 214)
 * - Centered oval skin face (218, 178, 152) from x=40..120, y=36..140
 * - Left & right muted eyebrows around y=62..68 (128, 108, 96)
 * - Pale pinkish lips around y=114..122, x=66..94 (214, 150, 146)
 * - Small bright white teeth strip in the very middle of lips (242, 240, 238)
 */
function createSyntheticPortrait(width = 160, height = 200) {
  const data = new Uint8ClampedArray(width * height * 4);
  const cx = width * 0.5;
  const cy = height * 0.44;
  const rx = width * 0.26;
  const ry = height * 0.27;

  for (let y = 0; y < height; y++) {
    for (let x = 0; x < width; x++) {
      const idx = (y * width + x) * 4;
      const dx = (x - cx) / rx;
      const dy = (y - cy) / ry;

      if (dx * dx + dy * dy <= 1) {
        // Skin tone
        data[idx] = 218;
        data[idx + 1] = 178;
        data[idx + 2] = 152;
        data[idx + 3] = 255;
      } else {
        // Studio blue background
        data[idx] = 31;
        data[idx + 1] = 111;
        data[idx + 2] = 214;
        data[idx + 3] = 255;
      }
    }
  }

  const paintRect = (
    x0: number,
    y0: number,
    x1: number,
    y1: number,
    r: number,
    g: number,
    b: number
  ) => {
    for (let y = y0; y <= y1; y++) {
      for (let x = x0; x <= x1; x++) {
        const idx = (y * width + x) * 4;
        data[idx] = r;
        data[idx + 1] = g;
        data[idx + 2] = b;
      }
    }
  };

  // Left & right eyebrows (upper face: ~28% down the face)
  paintRect(54, 62, 72, 67, 128, 108, 96);
  paintRect(88, 62, 106, 67, 128, 108, 96);

  // Lips (lower face: ~77% down the face)
  paintRect(66, 114, 94, 123, 214, 150, 146);
  // Bright white teeth center highlight
  paintRect(75, 118, 85, 119, 242, 240, 238);

  const landmarks: FaceMakeupLandmarks = {
    outerLips: [
      { x: 66 / width, y: 118 / height },
      { x: 74 / width, y: 114 / height },
      { x: 86 / width, y: 114 / height },
      { x: 94 / width, y: 118 / height },
      { x: 86 / width, y: 123 / height },
      { x: 74 / width, y: 123 / height },
    ],
    innerLips: [
      { x: 74 / width, y: 118 / height },
      { x: 86 / width, y: 118 / height },
      { x: 86 / width, y: 120 / height },
      { x: 74 / width, y: 120 / height },
    ],
    leftEyebrow: [
      { x: 54 / width, y: 62 / height },
      { x: 72 / width, y: 62 / height },
      { x: 72 / width, y: 67 / height },
      { x: 54 / width, y: 67 / height },
    ],
    rightEyebrow: [
      { x: 88 / width, y: 62 / height },
      { x: 106 / width, y: 62 / height },
      { x: 106 / width, y: 67 / height },
      { x: 88 / width, y: 67 / height },
    ],
  };

  return { data, width, height, landmarks };
}

function getRgb(data: Uint8ClampedArray, width: number, x: number, y: number) {
  const i = (y * width + x) * 4;
  return { r: data[i], g: data[i + 1], b: data[i + 2] };
}

describe('beautyMakeup', () => {
  it('is an exact no-op when lipColor and eyebrowColor are both 0', () => {
    const { data, width, height, landmarks } = createSyntheticPortrait();
    const before = new Uint8ClampedArray(data);

    const stats = applyBeautyMakeupToPixels(
      data,
      width,
      height,
      { intensity: 0, lipColor: 0, eyebrowColor: 0 },
      landmarks
    );

    assert.equal(stats.lipPixelsModified, 0);
    assert.equal(stats.eyebrowPixelsModified, 0);
    assert.deepEqual(data, before);
  });

  it('tints lips and deepens eyebrows accurately with MediaPipe landmarks while protecting teeth, cheeks, and backdrop', () => {
    const { data, width, height, landmarks } = createSyntheticPortrait();

    const lipBefore = getRgb(data, width, 80, 116);
    const browBefore = getRgb(data, width, 63, 64);
    const cheekBefore = getRgb(data, width, 54, 92);
    const bgBefore = getRgb(data, width, 10, 10);
    const toothBefore = getRgb(data, width, 80, 118);

    const stats = applyBeautyMakeupToPixels(
      data,
      width,
      height,
      {
        intensity: 0,
        lipColor: 75,
        lipTone: 'classic-red',
        eyebrowColor: 80,
        eyebrowTone: 'natural-black',
      },
      landmarks
    );

    assert.ok(stats.lipPixelsModified > 50, 'should modify lip pixels');
    assert.ok(stats.eyebrowPixelsModified > 50, 'should modify eyebrow pixels');

    const lipAfter = getRgb(data, width, 80, 116);
    const browAfter = getRgb(data, width, 63, 64);
    const cheekAfter = getRgb(data, width, 54, 92);
    const bgAfter = getRgb(data, width, 10, 10);
    const toothAfter = getRgb(data, width, 80, 118);

    // Classic red lip tint reduces green/blue relative to red (stronger red chroma)
    assert.ok(
      lipAfter.r - lipAfter.g > lipBefore.r - lipBefore.g + 12,
      `expected lip redness delta to increase: before=${JSON.stringify(lipBefore)}, after=${JSON.stringify(lipAfter)}`
    );

    // Eyebrow becomes noticeably darker
    const browLumBefore = 0.299 * browBefore.r + 0.587 * browBefore.g + 0.114 * browBefore.b;
    const browLumAfter = 0.299 * browAfter.r + 0.587 * browAfter.g + 0.114 * browAfter.b;
    assert.ok(
      browLumAfter < browLumBefore - 18,
      `expected eyebrow luminance to drop: before=${browLumBefore}, after=${browLumAfter}`
    );

    // Cheek skin, studio backdrop, and white teeth remain protected
    assert.deepEqual(cheekAfter, cheekBefore);
    assert.deepEqual(bgAfter, bgBefore);
    assert.deepEqual(toothAfter, toothBefore);
  });

  it('detects face ROI and tints lips & eyebrows via local pixel fallback when landmarks are null', () => {
    const { data, width, height } = createSyntheticPortrait();
    const roi = detectPortraitFaceRoi(data, width, height);
    assert.equal(roi.detected, true);

    const lipBefore = getRgb(data, width, 80, 116);
    const browBefore = getRgb(data, width, 96, 64);
    const bgBefore = getRgb(data, width, 8, 8);
    const foreheadBefore = getRgb(data, width, 80, 48);

    const stats = applyBeautyMakeupToPixels(
      data,
      width,
      height,
      {
        intensity: 0,
        lipColor: 70,
        lipTone: 'natural-rose',
        eyebrowColor: 70,
        eyebrowTone: 'dark-brown',
      },
      null
    );

    assert.ok(stats.lipPixelsModified > 30, 'local fallback should modify lip region');
    assert.ok(stats.eyebrowPixelsModified > 30, 'local fallback should modify brow regions');

    const lipAfter = getRgb(data, width, 80, 116);
    const browAfter = getRgb(data, width, 96, 64);
    const bgAfter = getRgb(data, width, 8, 8);
    const foreheadAfter = getRgb(data, width, 80, 48);

    assert.ok(lipAfter.r - lipAfter.g > lipBefore.r - lipBefore.g + 6);
    assert.ok(browAfter.r < browBefore.r - 10);
    assert.deepEqual(bgAfter, bgBefore);
    assert.deepEqual(foreheadAfter, foreheadBefore);
  });

  it('preserves backward compatibility when loading legacy projects without lip/eyebrow beauty fields', () => {
    const legacy = {
      id: 'proj_legacy_beauty',
      name: 'Ảnh cũ',
      sourceImage: {
        id: 'src_1',
        dataUrl: 'data:image/png;base64,abc',
        width: 400,
        height: 500,
        mimeType: 'image/png',
        fileName: 'old.png',
        capturedAt: 1000,
        sourceType: 'upload',
      },
      editState: {
        beauty: { intensity: 35 },
      },
    };

    const normalized = normalizeLoadedProject(legacy);
    assert.ok(normalized);
    assert.equal(normalized.editState.beauty.intensity, 35);
    assert.equal(normalized.editState.beauty.lipColor, 0);
    assert.equal(normalized.editState.beauty.eyebrowColor, 0);
    assert.equal(normalized.editState.beauty.lipTone, 'natural-rose');
    assert.equal(normalized.editState.beauty.eyebrowTone, 'natural-black');
  });
});
