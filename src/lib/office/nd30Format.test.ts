import test from 'node:test';
import assert from 'node:assert/strict';
import {
  ND30_SPEC,
  buildStyledPdfLines,
  cmToTwips,
  detectPdfFontMetadata,
  formatNd30LocationDate,
  mmToTwips,
  parseAdminBodyLine,
  ptToHalfPt,
  validateNd30Document,
} from './nd30Format.ts';

test('ND30_SPEC defines official Nghị định 30/2020/NĐ-CP margins, font, and sizes', () => {
  assert.equal(ND30_SPEC.fontFamily, 'Times New Roman');
  assert.equal(ND30_SPEC.paperA4Mm.width, 210);
  assert.equal(ND30_SPEC.paperA4Mm.height, 297);
  // Lề trái 30-35mm, trên/dưới 20-25mm, phải 15-20mm
  assert.ok(ND30_SPEC.marginsMm.left >= 30 && ND30_SPEC.marginsMm.left <= 35);
  assert.ok(ND30_SPEC.marginsMm.top >= 20 && ND30_SPEC.marginsMm.top <= 25);
  assert.ok(ND30_SPEC.marginsMm.bottom >= 20 && ND30_SPEC.marginsMm.bottom <= 25);
  assert.ok(ND30_SPEC.marginsMm.right >= 15 && ND30_SPEC.marginsMm.right <= 20);
  assert.equal(ptToHalfPt(14), 28);
  assert.equal(mmToTwips(30), 1701);
  assert.equal(cmToTwips(1.27), 720);
});

test('formatNd30LocationDate zero-pads days 1-9 and months 1-2 only per NĐ 30/2020/NĐ-CP', () => {
  assert.equal(
    formatNd30LocationDate('Hà Nội', new Date(2026, 0, 5)),
    'Hà Nội, ngày 05 tháng 01 năm 2026'
  );
  assert.equal(
    formatNd30LocationDate('TP. Hồ Chí Minh', new Date(2026, 1, 9)),
    'TP. Hồ Chí Minh, ngày 09 tháng 02 năm 2026'
  );
  assert.equal(
    formatNd30LocationDate('Đà Nẵng', new Date(2026, 2, 15)),
    'Đà Nẵng, ngày 15 tháng 3 năm 2026'
  );
  assert.equal(
    formatNd30LocationDate('TP. Hồ Chí Minh', new Date(2026, 10, 22)),
    'TP. Hồ Chí Minh, ngày 22 tháng 11 năm 2026'
  );
});

test('validateNd30Document checks required elements and flags missing fields', () => {
  const valid = validateNd30Document({
    organization: 'CÔNG TY TNHH VĂN PHÒNG THNS52',
    docNumber: '12/TB-THNS52',
    locationDate: 'TP. Hồ Chí Minh, ngày 22 tháng 11 năm 2026',
    title: 'THÔNG BÁO',
    bodyText: 'Nội dung thông báo.',
    signerTitle: 'GIÁM ĐỐC',
    signerName: 'Nguyễn Hoàng Minh',
    bodyFontSizePt: 14,
  });
  assert.equal(valid.compliant, true);
  assert.equal(valid.issues.length, 0);

  const invalid = validateNd30Document({
    organization: '',
    docNumber: '123',
    locationDate: '22/11/2026',
    title: '',
    bodyText: '',
    signerTitle: '',
    signerName: '',
    bodyFontSizePt: 14,
  });
  assert.equal(invalid.compliant, false);
  assert.ok(invalid.issues.length >= 4);
});

test('parseAdminBodyLine detects chapters, articles, roman headings, and salutations', () => {
  const ch = parseAdminBodyLine('CHƯƠNG I');
  assert.equal(ch.role, 'chapter');
  assert.equal(ch.centered, true);
  assert.equal(ch.bold, true);

  const art = parseAdminBodyLine('Điều 1. Quy định về văn thư lưu trữ');
  assert.equal(art.role, 'article');
  assert.equal(art.bold, true);
  assert.equal(art.indent, true);

  const sal = parseAdminBodyLine('Kính gửi: Ban Giám đốc');
  assert.equal(sal.role, 'salutation');
  assert.equal(sal.leadBold, 'Kính gửi:');
  assert.equal(sal.restText, 'Ban Giám đốc');
});

test('detectPdfFontMetadata extracts font family, pt size, bold, and italic accurately', () => {
  const tnrBoldItalic = detectPdfFontMetadata('BCDFEE+TimesNewRomanPS-BoldItalicMT', 'serif', 14.2);
  assert.equal(tnrBoldItalic.family, 'Times New Roman');
  assert.equal(tnrBoldItalic.bold, true);
  assert.equal(tnrBoldItalic.italic, true);
  assert.equal(tnrBoldItalic.fontSizePt, 14);

  const arialRegular = detectPdfFontMetadata('Helvetica', 'sans-serif', 11);
  assert.equal(arialRegular.family, 'Arial');
  assert.equal(arialRegular.bold, false);
  assert.equal(arialRegular.italic, false);
  assert.equal(arialRegular.fontSizePt, 11);
});

test('buildStyledPdfLines groups PDF items with alignment, heading detection, and typography summary', () => {
  const { lines, summary } = buildStyledPdfLines(
    [
      {
        str: 'QUYẾT ĐỊNH',
        x: 245,
        y: 720,
        width: 105,
        height: 16,
        fontFamily: 'Times New Roman',
        fontSizePt: 16,
        bold: true,
        italic: false,
      },
      {
        str: 'Căn cứ chức năng nhiệm vụ của đơn vị.',
        x: 85,
        y: 680,
        width: 240,
        height: 13,
        fontFamily: 'Times New Roman',
        fontSizePt: 13,
        bold: false,
        italic: true,
      },
      {
        str: 'Điều 1. Ban hành quy chế làm việc mới cho toàn bộ các phòng ban.',
        x: 85,
        y: 650,
        width: 390,
        height: 13,
        fontFamily: 'Times New Roman',
        fontSizePt: 13,
        bold: false,
        italic: false,
      },
    ],
    595.28
  );

  assert.equal(lines.length, 3);
  assert.equal(lines[0].alignment, 'center');
  assert.equal(lines[0].isHeading, true);
  assert.equal(lines[1].italic, true);
  assert.equal(summary.bodySizePt, 13);
  assert.equal(summary.maxSizePt, 16);
  assert.equal(summary.hasBold, true);
  assert.equal(summary.hasItalic, true);
  assert.deepEqual(summary.detectedFonts, ['Times New Roman']);
});
