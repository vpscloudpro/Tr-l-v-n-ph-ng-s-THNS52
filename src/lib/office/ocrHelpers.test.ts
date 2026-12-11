import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { PDFDict, PDFDocument, PDFName } from 'pdf-lib';
import {
  buildSearchablePdfFromScannedPages,
  cleanupOcrText,
  computeOcrTextStats,
  exportOcrPagesToDocx,
  exportOcrTablesToXlsx,
  extractStructuredMetadataFromOcr,
  mapNormalizedBboxToPdfRect,
  mergePagesOcrText,
  normalizeOcrResult,
} from './ocrHelpers';

// Valid 1x1 white PNG for fast deterministic Searchable PDF tests
const TINY_PNG_BYTES = Uint8Array.from(
  Buffer.from(
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8/5+hHgAHggJ/PchI7wAAAABJRU5ErkJggg==',
    'base64'
  )
);

test('normalizeOcrResult sanitizes blocks, clamps bboxes, deduplicates keyFields, and keeps tables', () => {
  const result = normalizeOcrResult(
    {
      fullText: 'BIÊN BẢN BÀN GIAO\r\n\r\n\r\nSố: 12/BB-THNS52',
      language: 'Tiếng Việt',
      documentType: 'Biên bản bàn giao',
      suggestedTitle: 'Biên bản bàn giao hồ sơ',
      confidence: 108,
      blocks: [
        { text: 'BIÊN BẢN BÀN GIAO', type: 'HEADING', bbox: [-10, 50, 120, 950] },
        { text: '   ', type: 'paragraph', bbox: [100, 100, 200, 200] },
        { text: 'Số: 12/BB-THNS52', type: 'unknown_type', bbox: [300, 200, 200, 100] }, // invalid inverted bbox
      ],
      tables: [
        {
          title: 'Danh mục hồ sơ',
          headers: ['STT', 'Tên tài liệu', 'Số lượng'],
          rows: [
            ['1', 'Hóa đơn GTGT', '25 tờ'],
            ['', '', ''],
          ],
        },
      ],
      keyFields: [
        { label: 'Số hiệu', value: '12/BB-THNS52' },
        { label: 'số hiệu', value: '12/bb-thns52' }, // duplicate
        { label: 'Bên giao', value: 'Phòng Hành chính' },
      ],
    },
    'ai',
    1700000000000
  );

  assert.equal(result.confidence, 100);
  assert.equal(result.engine, 'ai');
  assert.equal(result.fullText, 'BIÊN BẢN BÀN GIAO\n\nSố: 12/BB-THNS52');
  assert.equal(result.blocks.length, 2);
  assert.equal(result.blocks[0].type, 'heading');
  assert.deepEqual(result.blocks[0].bbox, [0, 50, 120, 950]);
  assert.equal(result.blocks[1].type, 'paragraph');
  assert.equal(result.blocks[1].bbox, undefined);
  assert.equal(result.tables.length, 1);
  assert.equal(result.tables[0].rows.length, 1);
  assert.equal(result.keyFields.length, 2);
});

test('mapNormalizedBboxToPdfRect flips Y axis from top-down image to bottom-up PDF coordinates', () => {
  const imageRect = { x: 20, y: 40, width: 500, height: 800 };
  // Top strip: yMin=100, xMin=200, yMax=200, xMax=800
  const mapped = mapNormalizedBboxToPdfRect([100, 200, 200, 800], imageRect);
  assert.ok(Math.abs(mapped.x - 120) < 1e-6); // 20 + 0.2*500
  assert.ok(Math.abs(mapped.width - 300) < 1e-6); // 0.6*500
  assert.ok(Math.abs(mapped.height - 80) < 1e-6); // 0.1*800
  assert.ok(Math.abs(mapped.y - 680) < 1e-6); // 40 + 0.8*800
});

test('cleanupOcrText rejoins accidental soft line breaks while preserving headings and numbered items', () => {
  const messy = [
    'BIÊN BẢN BÀN GIAO',
    'Hôm nay tại văn phòng công ty hai bên tiến hành',
    'bàn giao đầy đủ hồ sơ tài chính quý IV.',
    '1. Tập hóa đơn đầu vào (25 tờ)',
    '2. Phiếu thu, phiếu chi tháng 11',
  ].join('\n');

  const cleaned = cleanupOcrText(messy);
  assert.equal(
    cleaned,
    [
      'BIÊN BẢN BÀN GIAO',
      'Hôm nay tại văn phòng công ty hai bên tiến hành bàn giao đầy đủ hồ sơ tài chính quý IV.',
      '1. Tập hóa đơn đầu vào (25 tờ)',
      '2. Phiếu thu, phiếu chi tháng 11',
    ].join('\n')
  );
});

test('computeOcrTextStats and mergePagesOcrText handle multi-page Vietnamese text accurately', () => {
  const stats = computeOcrTextStats('Cộng hòa Xã hội\nChủ nghĩa Việt Nam');
  assert.equal(stats.words, 8);
  assert.equal(stats.lines, 2);
  assert.ok(stats.chars > 25);

  const merged = mergePagesOcrText([
    { name: 'Trang 1', ocrText: 'Nội dung trang một' },
    { name: 'Trang 2', ocrText: 'Nội dung trang hai' },
  ]);
  assert.match(merged, /--- Trang 1: Trang 1 ---/);
  assert.match(merged, /--- Trang 2: Trang 2 ---/);
});

test('buildSearchablePdfFromScannedPages embeds real Vietnamese Unicode text layer over scanned images', async () => {
  const fontPath = path.resolve(process.cwd(), 'public/fonts/DejaVuSans.ttf');
  const fontBytes = new Uint8Array(fs.readFileSync(fontPath));

  const ocr = normalizeOcrResult(
    {
      fullText: 'BIÊN BẢN BÀN GIAO HỒ SƠ\nBên giao: Phòng Hành chính - Quản trị THNS52',
      documentType: 'Biên bản',
      confidence: 97,
      blocks: [
        { text: 'BIÊN BẢN BÀN GIAO HỒ SƠ', type: 'heading', bbox: [80, 100, 140, 900] },
        {
          text: 'Bên giao: Phòng Hành chính - Quản trị THNS52',
          type: 'paragraph',
          bbox: [200, 100, 260, 900],
        },
      ],
      tables: [],
      keyFields: [],
    },
    'ai'
  );

  const pdfBytes = await buildSearchablePdfFromScannedPages(
    [{ imageBytes: TINY_PNG_BYTES, imageType: 'png', ocr }],
    fontBytes
  );

  assert.ok(pdfBytes.byteLength > 2000, 'Searchable PDF with embedded subsetted font should be > 2KB');
  const loaded = await PDFDocument.load(pdfBytes);
  assert.equal(loaded.getPageCount(), 1);
  // Confirm embedded Unicode font dictionary exists in page Resources -> Font
  const page = loaded.getPage(0);
  const resources = page.node.Resources();
  const fonts = resources?.lookup(PDFName.of('Font'), PDFDict);
  assert.ok(fonts && fonts.keys().length >= 1, 'Expected embedded Unicode font in PDF page Resources');
});

test('exportOcrPagesToDocx and exportOcrTablesToXlsx produce valid Office Open XML ZIP archives', async () => {
  const ocr = normalizeOcrResult(
    {
      fullText: 'BÁO CÁO NGHIỆM THU\n1. Hoàn thành kiểm kê tài sản.',
      documentType: 'Báo cáo',
      confidence: 95,
      blocks: [],
      tables: [
        {
          title: 'Bảng kê thiết bị',
          headers: ['STT', 'Thiết bị', 'Số lượng'],
          rows: [
            ['1', 'Máy scan A4', '02'],
            ['2', 'Máy in laser', '03'],
          ],
        },
      ],
      keyFields: [],
    },
    'ai'
  );

  const docxBlob = await exportOcrPagesToDocx('Báo cáo nghiệm thu', [{ name: 'Trang 1', ocr }]);
  const docxBytes = new Uint8Array(await docxBlob.arrayBuffer());
  assert.equal(docxBytes[0], 0x50); // 'P'
  assert.equal(docxBytes[1], 0x4b); // 'K' (ZIP)
  assert.ok(docxBytes.byteLength > 1500);

  const xlsxBlob = exportOcrTablesToXlsx(ocr.tables);
  const xlsxBytes = new Uint8Array(await xlsxBlob.arrayBuffer());
  assert.equal(xlsxBytes[0], 0x50);
  assert.equal(xlsxBytes[1], 0x4b);
  assert.ok(xlsxBytes.byteLength > 1500);
});

test('extractStructuredMetadataFromOcr detects Vietnamese doc type, key fields, and aligned tables', () => {
  const sampleText = [
    'BẢNG KÊ CHỨNG TỪ BÀN GIAO (TRANG 2)',
    'Kèm theo Biên bản số: BB-2026/THNS52 · Ngày 22/11/2026',
    'Người lập bảng: Nguyễn Minh Quân',
    'Người kiểm tra: Trần Thị Thu Hà',
  ].join('\n');

  const wordLines = [
    [
      { text: 'STT', x0: 100, y0: 250, x1: 140, y1: 270 },
      { text: 'Loại', x0: 210, y0: 250, x1: 250, y1: 270 },
      { text: 'chứng', x0: 258, y0: 250, x1: 310, y1: 270 },
      { text: 'từ', x0: 318, y0: 250, x1: 340, y1: 270 },
      { text: 'Số', x0: 560, y0: 250, x1: 585, y1: 270 },
      { text: 'lượng', x0: 593, y0: 250, x1: 645, y1: 270 },
      { text: 'Ghi', x0: 740, y0: 250, x1: 770, y1: 270 },
      { text: 'chú', x0: 778, y0: 250, x1: 810, y1: 270 },
    ],
    [
      { text: '01', x0: 100, y0: 310, x1: 130, y1: 330 },
      { text: 'Hóa', x0: 210, y0: 310, x1: 245, y1: 330 },
      { text: 'đơn', x0: 253, y0: 310, x1: 290, y1: 330 },
      { text: '25', x0: 560, y0: 310, x1: 585, y1: 330 },
      { text: 'tờ', x0: 593, y0: 310, x1: 615, y1: 330 },
      { text: 'Bản', x0: 740, y0: 310, x1: 775, y1: 330 },
      { text: 'gốc', x0: 782, y0: 310, x1: 815, y1: 330 },
    ],
    [
      { text: '02', x0: 100, y0: 370, x1: 130, y1: 390 },
      { text: 'Phiếu', x0: 210, y0: 370, x1: 255, y1: 390 },
      { text: 'thu', x0: 263, y0: 370, x1: 295, y1: 390 },
      { text: '14', x0: 560, y0: 370, x1: 585, y1: 390 },
      { text: 'bộ', x0: 593, y0: 370, x1: 615, y1: 390 },
      { text: 'Đã', x0: 740, y0: 370, x1: 765, y1: 390 },
      { text: 'ký', x0: 773, y0: 370, x1: 795, y1: 390 },
    ],
  ];

  const extracted = extractStructuredMetadataFromOcr(sampleText, wordLines);
  assert.equal(extracted.documentType, 'Bảng kê / Danh sách');
  assert.equal(extracted.suggestedTitle, 'BẢNG KÊ CHỨNG TỪ BÀN GIAO');
  assert.ok(extracted.keyFields.some((f) => f.label === 'Số hiệu' && f.value === 'BB-2026/THNS52'));
  assert.ok(extracted.keyFields.some((f) => f.label === 'Người lập bảng' && f.value === 'Nguyễn Minh Quân'));
  assert.equal(extracted.tables.length, 1);
  assert.deepEqual(extracted.tables[0].headers, ['STT', 'Loại chứng từ', 'Số lượng', 'Ghi chú']);
  assert.equal(extracted.tables[0].rows.length, 2);
});
