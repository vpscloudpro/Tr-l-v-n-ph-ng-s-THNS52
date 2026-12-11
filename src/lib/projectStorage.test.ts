import test from 'node:test';
import assert from 'node:assert/strict';
import {
  computeCalibrationFromMeasurements,
  createNewProject,
  duplicateProjectRecord,
  normalizeLoadedProject,
} from './projectSerializer';
import { DEFAULT_APP_SETTINGS } from './constants';

test('Project creation, normalization, and duplication preserve required fields', () => {
  const project = createNewProject(
    {
      id: 'src_1',
      dataUrl: 'data:image/png;base64,AAAA',
      width: 1200,
      height: 1600,
      mimeType: 'image/png',
      fileName: 'portrait.png',
      capturedAt: 1700000000000,
      sourceType: 'camera',
    },
    DEFAULT_APP_SETTINGS,
    'Hồ sơ 3x4'
  );

  assert.equal(project.version, 1);
  assert.equal(project.photoSize.id, '3x4');
  assert.equal(project.printLayout.paperId, 'A6');
  assert.equal(project.printLayout.gapXMm, 0.5);
  assert.equal(project.printLayout.gapYMm, 0.5);

  const serialized = JSON.parse(JSON.stringify(project));
  const restored = normalizeLoadedProject(serialized);
  assert.ok(restored);
  assert.equal(restored.name, 'Hồ sơ 3x4');
  assert.equal(restored.sourceImage.width, 1200);

  // Legacy vn-passport migrates cleanly to Bộ ảnh thẻ
  const legacyRaw = {
    ...serialized,
    photoSize: {
      id: 'vn-passport',
      name: 'Hộ chiếu Việt Nam',
      category: 'passport',
      widthMm: 40,
      heightMm: 60,
      note: 'old',
    },
  };
  const migrated = normalizeLoadedProject(legacyRaw);
  assert.ok(migrated);
  assert.equal(migrated.photoSize.id, 'combo-3x4-4x6');
  assert.equal(migrated.photoSize.name, 'Bộ ảnh thẻ');

  const copy = duplicateProjectRecord(restored);
  assert.notEqual(copy.id, restored.id);
  assert.equal(copy.name, 'Hồ sơ 3x4 (Bản sao)');
});

test('Calibration math computes safe scaleX/scaleY from ruler and 30x40 box measurements', () => {
  const cal = computeCalibrationFromMeasurements({
    measured100MmX: 98,
    measured30MmW: 29.4,
    measured40MmH: 39.2,
    offsetXMm: 1.5,
    offsetYMm: -0.5,
  });

  assert.ok(cal.scaleX > 1.01 && cal.scaleX < 1.03);
  assert.ok(cal.scaleY > 1.01 && cal.scaleY < 1.03);
  assert.equal(cal.offsetXMm, 1.5);
  assert.equal(cal.offsetYMm, -0.5);
});
