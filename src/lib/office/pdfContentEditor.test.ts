import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import * as pdfjsLib from 'pdfjs-dist/legacy/build/pdf.mjs';
import { createSampleOfficePdfBytes } from './pdfHelpers';
import {
  FONT_VARIANT_PUBLIC_PATHS,
  applyRealPdfTextEdits,
  buildEditableTextBlocks,
  removeMatchedTextFromContentStream,
  type PdfRealTextEdit,
  type PdfUnicodeFontVariant,
} from './pdfContentEditor';

async function nodeFontLoader(variant: PdfUnicodeFontVariant): Promise<Uint8Array | null> {
  const rel = FONT_VARIANT_PUBLIC_PATHS[variant].replace(/^\//, '');
  const fullPath = path.resolve(process.cwd(), 'public', rel);
  if (!fs.existsSync(fullPath)) return null;
  return new Uint8Array(fs.readFileSync(fullPath));
}

async function extractTextItemsWithPdfJs(bytes: Uint8Array, pageNumber = 1) {
  const copy = new Uint8Array(bytes.length);
  copy.set(bytes);
  const loadingTask = pdfjsLib.getDocument({
    data: copy,
    useSystemFonts: false,
    disableFontFace: true,
  });
  const doc = await loadingTask.promise;
  const page = await doc.getPage(pageNumber);
  const vp = page.getViewport({ scale: 1.0 });
  const content = await page.getTextContent();
  const items = content.items
    .filter((it): it is Extract<typeof it, { str: string }> => 'str' in it && it.str.trim().length > 0)
    .map((it) => {
      const t = it.transform;
      const size = Math.hypot(t[0] ?? 0, t[1] ?? 0) || it.height || 12;
      return {
        str: it.str,
        x: t[4] ?? 0,
        y: t[5] ?? 0,
        width: it.width || it.str.length * size * 0.5,
        height: size,
        fontName: it.fontName,
        fontSizePt: size,
      };
    });
  await loadingTask.destroy();
  return { items, width: vp.width, height: vp.height };
}

test('buildEditableTextBlocks merges kerning runs and splits table columns into separate editable blocks', () => {
  const blocks = buildEditableTextBlocks(
    [
      // Split kerning phrase on same baseline
      { str: 'Giay in ', x: 100, y: 608, width: 34, height: 10, fontSizePt: 10 },
      { str: 'A4 Double A', x: 134, y: 608, width: 52, height: 10, fontSizePt: 10 },
      // Separate table column far to the right
      { str: 'Ram', x: 285, y: 608, width: 22, height: 10, fontSizePt: 10 },
      { str: '1,800,000', x: 440, y: 608, width: 46, height: 10, fontSizePt: 10, bold: true },
    ],
    1,
    595.28,
    841.89
  );

  assert.equal(blocks.length, 3);
  assert.equal(blocks[0].originalText, 'Giay in A4 Double A');
  assert.equal(blocks[1].originalText, 'Ram');
  assert.equal(blocks[2].originalText, '1,800,000');
  assert.equal(blocks[2].bold, true);
});

test('removeMatchedTextFromContentStream surgically removes matched Tj/TJ/quote operators while preserving graphics and other text', () => {
  const stream = [
    'q 0 0.62 0.56 rg 42 748 511 54 re f Q',
    'BT /F1 16 Tf 1 0 0 1 58 774 Tm (OLD HEADER TITLE) Tj ET',
    'BT /F2 11 Tf 14 TL 42 700 Td (Keep Line One) Tj (Remove Line Two) \' (Keep Line Three) \' ET',
  ].join('\n');

  const targets: PdfRealTextEdit[] = [
    {
      blockId: 'b1',
      pageNumber: 1,
      originalText: 'OLD HEADER TITLE',
      newText: 'NEW HEADER',
      x: 58,
      y: 774,
      width: 150,
      height: 16,
      fontFamily: 'Arial',
      fontSizePt: 16,
      bold: true,
      italic: false,
      colorHex: '#FFFFFF',
      bgColorHex: '#009E8F',
      spans: [{ str: 'OLD HEADER TITLE', x: 58, y: 774, width: 150, height: 16 }],
    },
    {
      blockId: 'b2',
      pageNumber: 1,
      originalText: 'Remove Line Two',
      newText: '',
      x: 42,
      y: 686,
      width: 100,
      height: 11,
      fontFamily: 'Arial',
      fontSizePt: 11,
      bold: false,
      italic: false,
      colorHex: '#000000',
      bgColorHex: '#FFFFFF',
      spans: [{ str: 'Remove Line Two', x: 42, y: 686, width: 100, height: 11 }],
    },
  ];

  const result = removeMatchedTextFromContentStream(stream, targets);
  assert.equal(result.matchedBlockIds.has('b1'), true);
  assert.equal(result.matchedBlockIds.has('b2'), true);
  // Teal banner rectangle stays intact
  assert.ok(result.modifiedStream.includes('0 0.62 0.56 rg 42 748 511 54 re f'));
  // Removed text is gone
  assert.equal(result.modifiedStream.includes('OLD HEADER TITLE'), false);
  assert.equal(result.modifiedStream.includes('Remove Line Two'), false);
  // Untouched lines and line-advance T* remain intact
  assert.ok(result.modifiedStream.includes('(Keep Line One) Tj'));
  assert.ok(result.modifiedStream.includes('T* (Keep Line Three) \''));
});

test('applyRealPdfTextEdits truly replaces and deletes PDF text with selectable Vietnamese Unicode vector text', async () => {
  const sampleBytes = await createSampleOfficePdfBytes();
  const extractedBefore = await extractTextItemsWithPdfJs(sampleBytes, 1);
  const blocks = buildEditableTextBlocks(
    extractedBefore.items,
    1,
    extractedBefore.width,
    extractedBefore.height
  );

  const headerBlock = blocks.find((b) => b.originalText.includes('BAO CAO KE HOACH QUY IV'));
  const totalBlock = blocks.find((b) => b.originalText.includes('7,100,000 VND'));
  const footerBlock = blocks.find((b) => b.originalText.includes('Trang 1 / 2'));

  assert.ok(headerBlock, 'Header block must be extracted from sample PDF');
  assert.ok(totalBlock, 'Total block must be extracted from sample PDF');
  assert.ok(footerBlock, 'Footer block must be extracted from sample PDF');

  const edits: PdfRealTextEdit[] = [
    {
      blockId: headerBlock.id,
      pageNumber: 1,
      originalText: headerBlock.originalText,
      newText: 'BÁO CÁO KẾ HOẠCH QUÝ IV — ĐÃ CẬP NHẬT',
      x: headerBlock.x,
      y: headerBlock.y,
      width: headerBlock.width,
      height: headerBlock.height,
      fontFamily: 'Arial',
      fontSizePt: headerBlock.fontSizePt,
      bold: true,
      italic: false,
      colorHex: '#FFFFFF',
      bgColorHex: '#009E8F',
      spans: headerBlock.spans,
    },
    {
      blockId: totalBlock.id,
      pageNumber: 1,
      originalText: totalBlock.originalText,
      newText: '8,500,000 VNĐ',
      x: totalBlock.x,
      y: totalBlock.y,
      width: totalBlock.width,
      height: totalBlock.height,
      fontFamily: 'Arial',
      fontSizePt: totalBlock.fontSizePt,
      bold: true,
      italic: false,
      colorHex: '#008575',
      bgColorHex: '#FFFFFF',
      spans: totalBlock.spans,
    },
    {
      blockId: footerBlock.id,
      pageNumber: 1,
      originalText: footerBlock.originalText,
      newText: '', // Delete footer text completely
      x: footerBlock.x,
      y: footerBlock.y,
      width: footerBlock.width,
      height: footerBlock.height,
      fontFamily: 'Arial',
      fontSizePt: footerBlock.fontSizePt,
      bold: false,
      italic: false,
      colorHex: '#738A8F',
      bgColorHex: '#FFFFFF',
      spans: footerBlock.spans,
    },
  ];

  const applied = await applyRealPdfTextEdits(sampleBytes, edits, [], nodeFontLoader);
  assert.equal(applied.streamRemovedCount, 3, 'All 3 real text blocks must be surgically removed in-stream');
  assert.equal(applied.fallbackPatchedCount, 0, 'Zero opaque whiteout patches needed');
  assert.equal(applied.editedCount, 2);
  assert.equal(applied.deletedCount, 1);

  // Re-extract text from the saved PDF using pdf.js to prove real selectable vector text!
  const extractedAfter = await extractTextItemsWithPdfJs(applied.bytes, 1);
  const fullTextAfter = extractedAfter.items.map((i) => i.str).join(' ');

  assert.ok(
    fullTextAfter.includes('BÁO CÁO KẾ HOẠCH QUÝ IV — ĐÃ CẬP NHẬT'),
    `Expected Vietnamese replacement header in PDF text layer, got: ${fullTextAfter}`
  );
  assert.ok(
    fullTextAfter.includes('8,500,000 VNĐ'),
    'Expected Vietnamese replacement total in PDF text layer'
  );
  assert.equal(
    fullTextAfter.includes('BAO CAO KE HOACH QUY IV'),
    false,
    'Old header text must be completely gone from PDF text layer (no ghost text)'
  );
  assert.equal(
    fullTextAfter.includes('7,100,000 VND'),
    false,
    'Old total text must be completely gone from PDF text layer'
  );
  assert.equal(
    fullTextAfter.includes('Trang 1 / 2'),
    false,
    'Deleted footer text must be completely gone from PDF text layer'
  );
  assert.ok(
    fullTextAfter.includes('Giay in A4 Double A 80gsm'),
    'Untouched table text must remain intact'
  );
});
