import assert from 'node:assert/strict';
import test from 'node:test';
import JSZip from 'jszip';
import { PDFDocument } from 'pdf-lib';
import { parseAdminBodyLine } from './nd30Format';
import { exportAdminDocumentToDocx, exportListTableToDocx } from './officeExports';
import type { SpreadsheetCell, SpreadsheetMerge } from './officeImporters';
import {
  insertSpreadsheetColumn,
  insertSpreadsheetRow,
  removeSpreadsheetColumn,
  removeSpreadsheetRow,
  toggleRowDividerBorder,
} from './officeTableHelpers';
import { applyRealPdfTextEdits, type PdfLineInsertion } from './pdfContentEditor';
import {
  exportRichDocumentToDocx,
  richDocumentToHtml,
  type RichWordDocument,
} from './richDocModel';

test('parseAdminBodyLine recognizes solid, double, and dashed divider tokens', () => {
  const solid = parseAdminBodyLine('---');
  assert.equal(solid.role, 'divider');
  assert.equal(solid.dividerStyle, 'solid');

  const dbl = parseAdminBodyLine('====');
  assert.equal(dbl.role, 'divider');
  assert.equal(dbl.dividerStyle, 'double');

  const dashed = parseAdminBodyLine('- - -');
  assert.equal(dashed.role, 'divider');
  assert.equal(dashed.dividerStyle, 'dashed');

  const dotted = parseAdminBodyLine('.....');
  assert.equal(dotted.role, 'divider');
  assert.equal(dotted.dividerStyle, 'dashed');
});

test('exportAdminDocumentToDocx emits real paragraph bottom border XML for divider lines', async () => {
  const blob = await exportAdminDocumentToDocx({
    organization: 'UBND PHƯỜNG BẾN NGHÉ',
    docNumber: '12/TB-UBND',
    locationDate: 'TP. Hồ Chí Minh, ngày 01 tháng 12 năm 2026',
    title: 'THÔNG BÁO',
    docAbstract: 'Về lịch làm việc',
    bodyText: 'Đoạn một.\n---\nĐoạn hai.\n===\nĐoạn ba.',
    bodyFontSizePt: 14,
  });

  const zip = await JSZip.loadAsync(await blob.arrayBuffer());
  const xml = await zip.file('word/document.xml')?.async('string');
  assert.ok(xml, 'word/document.xml should exist');
  assert.ok(xml.includes('<w:pBdr>'), 'exported NĐ 30 docx should include paragraph border XML');
  assert.ok(xml.includes('w:val="double"'), 'double divider should use w:val="double"');
});

test('RichDividerBlock serializes to selectable HTML and exports to .docx with border XML', async () => {
  const doc: RichWordDocument = {
    fileName: 'divider_test.docx',
    title: 'Test Divider',
    sourceFormat: 'docx',
    marginsMm: { top: 20, right: 20, bottom: 20, left: 30 },
    defaultFontFamily: 'Times New Roman',
    defaultFontSizePt: 14,
    detectedFonts: ['Times New Roman'],
    detectedSizePt: 14,
    isNd30Like: false,
    blocks: [
      {
        type: 'paragraph',
        id: 'p1',
        runs: [{ text: 'Phần trên' }],
      },
      {
        type: 'divider',
        id: 'd1',
        style: 'dashed',
        widthPercent: 80,
        thicknessPt: 2,
        color: '009E8F',
      },
      {
        type: 'paragraph',
        id: 'p2',
        runs: [{ text: 'Phần dưới' }],
      },
    ],
  };

  const html = richDocumentToHtml(doc);
  assert.ok(html.includes('data-word-divider="true"'));
  assert.ok(html.includes('data-line-style="dashed"'));
  assert.ok(html.includes('width:80%'));

  const blob = await exportRichDocumentToDocx(doc);
  const zip = await JSZip.loadAsync(await blob.arrayBuffer());
  const xml = await zip.file('word/document.xml')?.async('string');
  assert.ok(xml && xml.includes('<w:pBdr>'));
  assert.ok(xml.includes('w:val="dashed"'));
});

test('applyRealPdfTextEdits embeds horizontal (solid/dashed/double) and vertical vector lines', async () => {
  const srcPdf = await PDFDocument.create();
  srcPdf.addPage([595, 842]);
  const srcBytes = await srcPdf.save();

  const lines: PdfLineInsertion[] = [
    {
      id: 'l1',
      pageNumber: 1,
      orientation: 'horizontal',
      xRatio: 0.1,
      yRatio: 0.25,
      lengthRatio: 0.8,
      thicknessPt: 1.5,
      style: 'solid',
      colorHex: '#000000',
    },
    {
      id: 'l2',
      pageNumber: 1,
      orientation: 'horizontal',
      xRatio: 0.15,
      yRatio: 0.4,
      lengthRatio: 0.7,
      thicknessPt: 2,
      style: 'dashed',
      colorHex: '#009E8F',
    },
    {
      id: 'l3',
      pageNumber: 1,
      orientation: 'horizontal',
      xRatio: 0.1,
      yRatio: 0.55,
      lengthRatio: 0.8,
      thicknessPt: 1.5,
      style: 'double',
      colorHex: '#1E293B',
    },
    {
      id: 'l4',
      pageNumber: 1,
      orientation: 'vertical',
      xRatio: 0.5,
      yRatio: 0.15,
      lengthRatio: 0.6,
      thicknessPt: 1.5,
      style: 'solid',
      colorHex: '#DC2626',
    },
  ];

  const result = await applyRealPdfTextEdits(srcBytes, [], [], undefined, [], lines);
  assert.equal(result.insertedLinesCount, 4);
  assert.ok(result.bytes.length > srcBytes.length);

  const reloaded = await PDFDocument.load(result.bytes);
  assert.equal(reloaded.getPageCount(), 1);
});

test('officeTableHelpers safely increases and decreases rows/columns while adjusting merges', () => {
  const grid: SpreadsheetCell[][] = [
    [{ value: 'STT', bold: true }, { value: 'Tên', bold: true }, { value: 'Ghi chú', bold: true }],
    [{ value: '1' }, { value: 'An' }, { value: '' }],
    [{ value: '2' }, { value: 'Bình' }, { value: '' }],
  ];
  const merges: SpreadsheetMerge[] = [{ sRow: 2, sCol: 1, eRow: 2, eCol: 2 }];

  const addedRow = insertSpreadsheetRow(grid, 0, 3, merges);
  assert.equal(addedRow.grid.length, 4);
  assert.deepEqual(addedRow.merges, [{ sRow: 3, sCol: 1, eRow: 3, eCol: 2 }]);
  assert.equal(addedRow.nextSelected.row, 1);

  const removedRow = removeSpreadsheetRow(addedRow.grid, 1, 1, addedRow.merges);
  assert.equal(removedRow.grid.length, 3);
  assert.deepEqual(removedRow.merges, [{ sRow: 2, sCol: 1, eRow: 2, eCol: 2 }]);

  const addedCol = insertSpreadsheetColumn(removedRow.grid, 0, 3, removedRow.merges);
  assert.equal(addedCol.grid[0].length, 4);
  assert.equal(addedCol.grid[0][1].value, 'Cột 4');
  assert.deepEqual(addedCol.merges, [{ sRow: 2, sCol: 2, eRow: 2, eCol: 3 }]);

  const removedCol = removeSpreadsheetColumn(addedCol.grid, 1, 0, 4, addedCol.merges);
  assert.equal(removedCol.grid[0].length, 3);
  assert.deepEqual(removedCol.merges, [{ sRow: 2, sCol: 1, eRow: 2, eCol: 2 }]);

  // Minimum 1x1 guard
  const oneCell: SpreadsheetCell[][] = [[{ value: 'Only' }]];
  assert.equal(removeSpreadsheetRow(oneCell, 0, 0).grid.length, 1);
  assert.equal(removeSpreadsheetColumn(oneCell, 0, 0, 1).grid[0].length, 1);
});

test('toggleRowDividerBorder toggles bottom/double/dashed row divider styles cleanly', () => {
  const grid: SpreadsheetCell[][] = [
    [{ value: 'A' }, { value: 'B' }],
    [{ value: '1' }, { value: '2' }],
  ];

  const withSolid = toggleRowDividerBorder(grid, 1, 2, 'bottom');
  assert.equal(withSolid[1][0].borderStyle, 'bottom');
  assert.equal(withSolid[1][1].borderStyle, 'bottom');

  const toggledOff = toggleRowDividerBorder(withSolid, 1, 2, 'bottom');
  assert.equal(toggledOff[1][0].borderStyle, undefined);
  assert.equal(toggledOff[1][1].borderStyle, undefined);

  const withDouble = toggleRowDividerBorder(toggledOff, 1, 2, 'bottom-double');
  assert.equal(withDouble[1][0].borderStyle, 'bottom-double');
});

test('exportListTableToDocx preserves row divider borders in exported Word table', async () => {
  const blob = await exportListTableToDocx(
    'BẢNG TỔNG HỢP',
    ['Mục', 'Giá trị'],
    [
      ['Doanh thu', '100'],
      ['Tổng cộng', '100'],
    ],
    [],
    ['bottom-dashed', 'bottom-double']
  );

  const zip = await JSZip.loadAsync(await blob.arrayBuffer());
  const xml = await zip.file('word/document.xml')?.async('string');
  assert.ok(xml);
  assert.ok(xml.includes('w:val="dashed"'));
  assert.ok(xml.includes('w:val="double"'));
});
