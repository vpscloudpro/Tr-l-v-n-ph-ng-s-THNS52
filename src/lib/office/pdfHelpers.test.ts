import test from 'node:test';
import assert from 'node:assert/strict';
import { PDFDocument } from 'pdf-lib';
import {
  createSampleOfficePdfBytes,
  groupTextItemsToTable,
  mergePdfBytesList,
  parsePageRanges,
  splitPdfBytes,
} from './pdfHelpers';

test('parsePageRanges parses single pages, ranges, reversed ranges, and deduplicates', () => {
  assert.deepEqual(parsePageRanges('1, 3-5, 2', 10), [1, 2, 3, 4, 5]);
  assert.deepEqual(parsePageRanges('5-3, 5, 99', 6), [3, 4, 5]);
  assert.deepEqual(parsePageRanges('', 5), []);
  assert.deepEqual(parsePageRanges('abc', 5), []);
});

test('groupTextItemsToTable groups PDF text coordinates into rows and distinct columns', () => {
  const rows = groupTextItemsToTable([
    { str: 'STT', x: 40, y: 700, width: 20, height: 10 },
    { str: 'Hang muc', x: 100, y: 700, width: 50, height: 10 },
    { str: 'So tien', x: 300, y: 699, width: 40, height: 10 },
    { str: '1', x: 40, y: 670, width: 8, height: 10 },
    { str: 'Giay in', x: 100, y: 670, width: 40, height: 10 },
    { str: 'A4', x: 144, y: 670, width: 15, height: 10 },
    { str: '180000', x: 300, y: 670, width: 42, height: 10 },
  ]);

  assert.equal(rows.length, 2);
  assert.deepEqual(rows[0], ['STT', 'Hang muc', 'So tien']);
  assert.deepEqual(rows[1], ['1', 'Giay in A4', '180000']);
});

test('createSampleOfficePdfBytes, splitPdfBytes, and mergePdfBytesList round-trip cleanly', async () => {
  const sample = await createSampleOfficePdfBytes();
  const loadedSample = await PDFDocument.load(sample);
  assert.equal(loadedSample.getPageCount(), 2);

  const page1Only = await splitPdfBytes(sample, [1]);
  const loadedSplit = await PDFDocument.load(page1Only);
  assert.equal(loadedSplit.getPageCount(), 1);

  const merged = await mergePdfBytesList([sample, page1Only]);
  const loadedMerged = await PDFDocument.load(merged);
  assert.equal(loadedMerged.getPageCount(), 3);
});
