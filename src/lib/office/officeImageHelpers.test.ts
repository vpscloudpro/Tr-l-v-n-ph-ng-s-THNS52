import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import * as XLSX from 'xlsx';
import { PDFDict, PDFDocument, PDFName } from 'pdf-lib';
import {
  computeAspectHeight,
  computeFittedImageBox,
  decodeImageDataUrl,
  extractImagesFromXlsxBytes,
  type SpreadsheetImageItem,
} from './officeImageHelpers';
import { createSampleOfficePdfBytes } from './pdfHelpers';
import { applyRealPdfTextEdits, type PdfImageInsertion } from './pdfContentEditor';
import { exportRichDocumentToDocx, type RichWordDocument } from './richDocModel';
import {
  exportWorkbookSheetsWithImagesToXlsxBlob,
  importOfficeFileFromBytes,
  type ImportedSpreadsheetSheet,
} from './officeImporters';
import { exportListTableToDocx } from './officeExports';

// Valid 1x1 red PNG base64
const SAMPLE_PNG_DATA_URL =
  'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';

test('decodeImageDataUrl and aspect-ratio fitting helpers work accurately', () => {
  const decoded = decodeImageDataUrl(SAMPLE_PNG_DATA_URL);
  assert.ok(decoded, 'PNG data URL must decode');
  assert.equal(decoded.mime, 'image/png');
  assert.equal(decoded.ext, 'png');
  assert.ok(decoded.bytes.length > 20);
  // PNG magic header: 0x89 0x50 0x4E 0x47
  assert.equal(decoded.bytes[0], 0x89);
  assert.equal(decoded.bytes[1], 0x50);

  assert.equal(decodeImageDataUrl('not-an-image'), null);

  const fitted = computeFittedImageBox(1600, 800, 400, 400);
  assert.deepEqual(fitted, { width: 400, height: 200 });

  const small = computeFittedImageBox(200, 100, 400, 400);
  assert.deepEqual(small, { width: 200, height: 100 });

  assert.equal(computeAspectHeight(300, 600, 400), 200);
});

test('applyRealPdfTextEdits embeds real PNG image XObjects onto PDF page', async () => {
  const samplePdf = await createSampleOfficePdfBytes();
  const imageInsertions: PdfImageInsertion[] = [
    {
      id: 'img-1',
      pageNumber: 1,
      name: 'logo-test.png',
      dataUrl: SAMPLE_PNG_DATA_URL,
      xRatio: 0.65,
      yRatio: 0.72,
      widthRatio: 0.25,
      heightRatio: 0.14,
      opacity: 0.9,
    },
  ];

  const result = await applyRealPdfTextEdits(
    samplePdf,
    [],
    [],
    async () => null,
    imageInsertions
  );

  assert.equal(result.insertedImagesCount, 1);
  assert.ok(result.bytes.length > samplePdf.length, 'PDF with embedded image should be larger');

  // Verify the output PDF loads cleanly and contains an XObject on page 1
  const reloaded = await PDFDocument.load(result.bytes);
  const page1 = reloaded.getPages()[0];
  const resources = page1.node.lookupMaybe(PDFName.of('Resources'), PDFDict);
  const xObjects = resources?.lookupMaybe(PDFName.of('XObject'), PDFDict);
  assert.ok(xObjects && xObjects.entries().length > 0, 'Page 1 must contain embedded Image XObject');
});

test('exportRichDocumentToDocx embeds uploaded PNG images into word/media', async () => {
  const doc: RichWordDocument = {
    fileName: 'Bao_cao_kem_anh.docx',
    title: 'Báo cáo kèm ảnh',
    sourceFormat: 'docx',
    defaultFontFamily: 'Times New Roman',
    defaultFontSizePt: 14,
    marginsMm: { top: 20, right: 20, bottom: 20, left: 30 },
    detectedFonts: ['Times New Roman'],
    detectedSizePt: 14,
    isNd30Like: false,
    blocks: [
      {
        type: 'paragraph',
        id: 'p-1',
        align: 'center',
        runs: [{ text: 'BÁO CÁO MINH HỌA', bold: true }],
      },
      {
        type: 'image',
        id: 'img-1',
        dataUrl: SAMPLE_PNG_DATA_URL,
        widthPx: 320,
        heightPx: 200,
        align: 'center',
        alt: 'minh-hoa.png',
      },
    ],
  };

  const blob = await exportRichDocumentToDocx(doc);
  const bytes = new Uint8Array(await blob.arrayBuffer());
  const zip = await JSZip.loadAsync(bytes);

  const mediaFiles = Object.keys(zip.files).filter((f) => f.startsWith('word/media/'));
  assert.ok(mediaFiles.length >= 1, 'DOCX must contain embedded image in word/media/');

  const documentXml = await zip.file('word/document.xml')?.async('string');
  assert.ok(documentXml && documentXml.includes('blip'), 'word/document.xml must reference embedded image blip');
});

test('exportWorkbookSheetsWithImagesToXlsxBlob injects valid OOXML drawings and round-trips on re-import', async () => {
  const sheetImage: SpreadsheetImageItem = {
    id: 'excel-img-1',
    name: 'chu-ky.png',
    dataUrl: SAMPLE_PNG_DATA_URL,
    anchorRow: 2,
    anchorCol: 1,
    widthPx: 240,
    heightPx: 140,
  };

  const sheets: ImportedSpreadsheetSheet[] = [
    {
      id: 'sheet-1',
      name: 'BangGia',
      headers: ['STT', 'San pham', 'Gia'],
      rows: [
        ['1', 'Giay A4', '85000'],
        ['2', 'But bi', '5000'],
      ],
      grid: [
        [{ value: 'STT', bold: true }, { value: 'San pham', bold: true }, { value: 'Gia', bold: true }],
        [{ value: '1' }, { value: 'Giay A4' }, { value: '85000' }],
        [{ value: '2' }, { value: 'But bi' }, { value: '5000' }],
        [{ value: '' }, { value: 'Tong' }, { value: '90000', formula: '=SUM(C2:C3)' }],
      ],
      images: [sheetImage],
    },
  ];

  const blob = await exportWorkbookSheetsWithImagesToXlsxBlob(sheets);
  const xlsxBytes = new Uint8Array(await blob.arrayBuffer());

  // 1. Inspect raw OOXML ZIP structure
  const zip = await JSZip.loadAsync(xlsxBytes);
  assert.ok(zip.file('xl/media/image1.png'), 'Must contain xl/media/image1.png');
  assert.ok(zip.file('xl/drawings/drawing1.xml'), 'Must contain xl/drawings/drawing1.xml');
  assert.ok(zip.file('xl/drawings/_rels/drawing1.xml.rels'), 'Must contain drawing rels');
  assert.ok(zip.file('xl/worksheets/_rels/sheet1.xml.rels'), 'Must contain sheet1 rels');

  const sheetXml = await zip.file('xl/worksheets/sheet1.xml')?.async('string');
  assert.ok(sheetXml?.includes('<drawing r:id="rIdDrawing1"/>'), 'sheet1.xml must link drawing');

  const contentTypes = await zip.file('[Content_Types].xml')?.async('string');
  assert.ok(contentTypes?.includes('Extension="png"'), '[Content_Types].xml must declare png');
  assert.ok(
    contentTypes?.includes('/xl/drawings/drawing1.xml'),
    '[Content_Types].xml must declare drawing1.xml override'
  );

  // 2. Verify SheetJS still reads every cell & formula without error
  const wbRead = XLSX.read(xlsxBytes, { type: 'array', cellFormula: true });
  assert.equal(wbRead.SheetNames[0], 'BangGia');
  assert.equal(wbRead.Sheets.BangGia.B2?.v, 'Giay A4');
  assert.equal(wbRead.Sheets.BangGia.C4?.f, 'SUM(C2:C3)');

  // 3. Verify round-trip extraction via extractImagesFromXlsxBytes AND importOfficeFileFromBytes
  const extractedMap = await extractImagesFromXlsxBytes(xlsxBytes);
  const sheet0Imgs = extractedMap.get(0);
  assert.ok(sheet0Imgs && sheet0Imgs.length === 1, 'Should extract 1 image on sheet 0');
  assert.equal(sheet0Imgs[0].anchorRow, 2);
  assert.equal(sheet0Imgs[0].anchorCol, 1);
  assert.equal(sheet0Imgs[0].widthPx, 240);
  assert.equal(sheet0Imgs[0].heightPx, 140);
  assert.equal(sheet0Imgs[0].name, 'chu-ky.png');

  const reimported = await importOfficeFileFromBytes(xlsxBytes, 'BangGia.xlsx');
  assert.equal(reimported.kind, 'spreadsheet');
  assert.equal(reimported.workbook.sheets[0].images?.length, 1);
});

test('exportListTableToDocx includes attached spreadsheet images in Word export', async () => {
  const blob = await exportListTableToDocx(
    'Bảng kê',
    ['STT', 'Tên'],
    [['1', 'Mục A']],
    [
      {
        id: 'img-a',
        name: 'anh.png',
        dataUrl: SAMPLE_PNG_DATA_URL,
        anchorRow: 0,
        anchorCol: 0,
        widthPx: 200,
        heightPx: 120,
      },
    ]
  );
  const zip = await JSZip.loadAsync(new Uint8Array(await blob.arrayBuffer()));
  const media = Object.keys(zip.files).filter((f) => f.startsWith('word/media/'));
  assert.equal(media.length, 1);
});
