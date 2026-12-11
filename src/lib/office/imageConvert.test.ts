import test from 'node:test';
import assert from 'node:assert/strict';
import {
  buildConvertedFileName,
  calculateTargetDimensions,
  computeCompressionRatioPercent,
  formatFileSize,
} from './imageConvert';

test('formatFileSize formats bytes, KB, and MB cleanly', () => {
  assert.equal(formatFileSize(512), '512 B');
  assert.equal(formatFileSize(2048), '2.0 KB');
  assert.equal(formatFileSize(1.5 * 1024 * 1024), '1.50 MB');
});

test('calculateTargetDimensions preserves aspect ratio and avoids upscaling', () => {
  assert.deepEqual(calculateTargetDimensions(2400, 1200, 1200, 1200, true), {
    width: 1200,
    height: 600,
  });
  assert.deepEqual(calculateTargetDimensions(800, 600, 1920, 1920, true), {
    width: 800,
    height: 600,
  });
  assert.deepEqual(calculateTargetDimensions(1000, 500, 600, 600, false), {
    width: 600,
    height: 600,
  });
});

test('buildConvertedFileName replaces extension cleanly', () => {
  assert.equal(buildConvertedFileName('photo.profile.png', 'jpeg'), 'photo.profile.jpg');
  assert.equal(buildConvertedFileName('banner', 'webp'), 'banner.webp');
  assert.equal(buildConvertedFileName('scan.jpg', 'bmp'), 'scan.bmp');
});

test('computeCompressionRatioPercent calculates savings accurately', () => {
  assert.equal(computeCompressionRatioPercent(1000, 350), 65);
  assert.equal(computeCompressionRatioPercent(1000, 1200), -20);
  assert.equal(computeCompressionRatioPercent(0, 500), 0);
});
