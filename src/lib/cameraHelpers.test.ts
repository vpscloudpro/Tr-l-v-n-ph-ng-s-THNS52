import test from 'node:test';
import assert from 'node:assert/strict';
import {
  buildCameraConstraints,
  buildCameraDeviceOptions,
  DEFAULT_CAMERA_MIRROR,
  inferCameraFacingFromLabel,
  pickNextCameraTarget,
  shouldMirrorCameraFrame,
} from './cameraHelpers';

test('Camera capture defaults to non-mirrored (unflipped) orientation', () => {
  assert.equal(DEFAULT_CAMERA_MIRROR, false);
  assert.equal(shouldMirrorCameraFrame(DEFAULT_CAMERA_MIRROR), false);
  assert.equal(shouldMirrorCameraFrame(true), true);
});

test('inferCameraFacingFromLabel distinguishes front and rear mobile lenses', () => {
  assert.equal(inferCameraFacingFromLabel('Front Camera'), 'user');
  assert.equal(inferCameraFacingFromLabel('camera2 1, facing front'), 'user');
  assert.equal(inferCameraFacingFromLabel('Back Triple Camera'), 'environment');
  assert.equal(inferCameraFacingFromLabel('camera2 0, facing back'), 'environment');
  assert.equal(inferCameraFacingFromLabel('USB Webcam'), 'unknown');
});

test('buildCameraConstraints prioritizes exact facingMode or exact deviceId with safe fallbacks', () => {
  const byFacing = buildCameraConstraints({ facing: 'environment' });
  assert.equal(byFacing.length, 4);
  assert.deepEqual(
    (byFacing[0].video as MediaTrackConstraints).facingMode,
    { exact: 'environment' }
  );
  assert.deepEqual(
    (byFacing[1].video as MediaTrackConstraints).facingMode,
    { ideal: 'environment' }
  );

  const byDevice = buildCameraConstraints({ facing: 'user', deviceId: 'cam-front-1' });
  assert.equal(byDevice.length, 3);
  assert.deepEqual(
    (byDevice[0].video as MediaTrackConstraints).deviceId,
    { exact: 'cam-front-1' }
  );
});

test('buildCameraDeviceOptions and pickNextCameraTarget switch reliably on multi-camera phones', () => {
  const devices = buildCameraDeviceOptions([
    { kind: 'audioinput', deviceId: 'mic-1', label: 'Mic' },
    { kind: 'videoinput', deviceId: 'cam-front', label: 'Front Camera' },
    { kind: 'videoinput', deviceId: 'cam-back-wide', label: 'Back Wide Camera' },
    { kind: 'videoinput', deviceId: 'cam-back-tele', label: 'Back Tele Camera' },
  ]);

  assert.equal(devices.length, 3);
  assert.equal(devices[0].inferredFacing, 'user');
  assert.equal(devices[1].inferredFacing, 'environment');

  // Switching from front -> picks rear camera
  const toRear = pickNextCameraTarget({
    currentFacing: 'user',
    currentDeviceId: 'cam-front',
    devices,
  });
  assert.equal(toRear.facing, 'environment');
  assert.equal(toRear.deviceId, 'cam-back-wide');

  // Switching from rear -> picks front camera
  const toFront = pickNextCameraTarget({
    currentFacing: 'environment',
    currentDeviceId: 'cam-back-wide',
    devices,
  });
  assert.equal(toFront.facing, 'user');
  assert.equal(toFront.deviceId, 'cam-front');

  // When no devices are enumerated yet, still toggles facingMode cleanly
  const fallback = pickNextCameraTarget({
    currentFacing: 'user',
    devices: [],
  });
  assert.equal(fallback.facing, 'environment');
  assert.equal(fallback.deviceId, undefined);
});
