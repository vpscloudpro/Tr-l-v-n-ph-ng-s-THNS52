import assert from 'node:assert/strict';
import test from 'node:test';
import { isBenignTfliteInfoLog, withMutedTfliteInfoLogs } from './mediapipeLogGuard.ts';

test('isBenignTfliteInfoLog matches only TFLite INFO stderr diagnostics', () => {
  assert.equal(
    isBenignTfliteInfoLog(['INFO: Created TensorFlow Lite XNNPACK delegate for CPU.']),
    true
  );
  assert.equal(
    isBenignTfliteInfoLog(['INFO: Initialized TensorFlow Lite runtime.']),
    true
  );
  assert.equal(isBenignTfliteInfoLog(['ERROR: Failed to load WASM model']), false);
  assert.equal(isBenignTfliteInfoLog([new Error('Real failure')]), false);
});

test('withMutedTfliteInfoLogs redirects benign TFLite INFO logs and preserves real errors', async () => {
  const realErrors: unknown[][] = [];
  const infoLogs: unknown[][] = [];
  const origError = console.error;
  const origInfo = console.info;

  console.error = (...args: unknown[]) => {
    realErrors.push(args);
  };
  console.info = (...args: unknown[]) => {
    infoLogs.push(args);
  };

  try {
    await withMutedTfliteInfoLogs(async () => {
      console.error('INFO: Created TensorFlow Lite XNNPACK delegate for CPU.');
      console.error('Real runtime error');
    });
    // Restored after completion
    console.error('INFO: Created TensorFlow Lite XNNPACK delegate for CPU.');
  } finally {
    console.error = origError;
    console.info = origInfo;
  }

  assert.equal(infoLogs.length, 1);
  assert.equal(realErrors.length, 2);
  assert.equal(realErrors[0][0], 'Real runtime error');
});
