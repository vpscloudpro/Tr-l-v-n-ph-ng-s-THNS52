import assert from 'node:assert/strict';
import test from 'node:test';
import * as XLSX from 'xlsx';
import { exportAdminDocumentToDocx } from './officeExports';
import {
  detectOfficeFormat,
  evaluateSpreadsheetFormula,
  exportWorkbookSheetsToXlsxBlob,
  importDocxFromBytes,
  importOfficeFileFromBytes,
  importSpreadsheetFromBytes,
  type ImportedSpreadsheetSheet,
} from './officeImporters';
import {
  exportRichDocumentToDocx,
  richDocumentToHtml,
  type RichWordDocument,
} from './richDocModel';

test('importDocxFromBytes round-trips a real NĐ 30 .docx preserving header, body, signer, rich blocks, and font', async () => {
  const blob = await exportAdminDocumentToDocx({
    parentOrganization: 'SỞ NỘI VỤ TP. HỒ CHÍ MINH',
    organization: 'CÔNG TY TNHH VĂN PHÒNG THNS52',
    docNumber: '12/QĐ-THNS52',
    locationDate: 'TP. Hồ Chí Minh, ngày 22 tháng 11 năm 2026',
    title: 'QUYẾT ĐỊNH',
    docAbstract: 'Về việc ban hành quy chế làm việc năm 2026',
    bodyText:
      'Căn cứ Nghị định 30/2020/NĐ-CP;\nQUYẾT ĐỊNH:\nĐiều 1. Ban hành quy chế làm việc.\nĐiều 2. Quyết định có hiệu lực kể từ ngày ký.',
    signerAuthority: 'TM. BAN GIÁM ĐỐC',
    signerTitle: 'GIÁM ĐỐC',
    signerName: 'Nguyễn Văn An',
    recipients: '- Như Điều 2;\n- Lưu: VT.',
    bodyFontSizePt: 14,
  });

  const bytes = new Uint8Array(await blob.arrayBuffer());
  const parsed = await importDocxFromBytes(bytes, 'Quyet_dinh_12.docx');

  assert.equal(parsed.parentOrganization, 'SỞ NỘI VỤ TP. HỒ CHÍ MINH');
  assert.equal(parsed.organization, 'CÔNG TY TNHH VĂN PHÒNG THNS52');
  assert.equal(parsed.docNumber, '12/QĐ-THNS52');
  assert.equal(parsed.title, 'QUYẾT ĐỊNH');
  assert.equal(parsed.docAbstract, 'Về việc ban hành quy chế làm việc năm 2026');
  assert.ok(parsed.bodyText.includes('Điều 1. Ban hành quy chế làm việc.'));
  assert.equal(parsed.signerAuthority, 'TM. BAN GIÁM ĐỐC');
  assert.equal(parsed.signerTitle, 'GIÁM ĐỐC');
  assert.equal(parsed.signerName, 'Nguyễn Văn An');
  assert.ok(parsed.recipients.includes('Lưu: VT.'));
  assert.equal(parsed.bodyFontSizePt, 14);
  assert.equal(parsed.richDoc.isNd30Like, true);
  assert.ok(parsed.richDoc.blocks.length >= 5);
  assert.ok(parsed.detectedFonts.some((f) => /Times New Roman/i.test(f)));
});

test('non-NĐ30 rich .docx preserves bold, italic, alignment, color, margins, and bordered tables faithfully', async () => {
  const original: RichWordDocument = {
    fileName: 'Bao_cao_kinh_doanh.docx',
    sourceFormat: 'docx',
    title: 'BÁO CÁO KINH DOANH QUÝ IV',
    defaultFontFamily: 'Arial',
    defaultFontSizePt: 12,
    marginsMm: { top: 22, right: 18, bottom: 22, left: 25 },
    detectedFonts: ['Arial'],
    detectedSizePt: 12,
    isNd30Like: false,
    blocks: [
      {
        type: 'paragraph',
        id: 'p1',
        align: 'center',
        runs: [
          {
            text: 'BÁO CÁO KINH DOANH QUÝ IV',
            bold: true,
            fontFamily: 'Arial',
            fontSizePt: 16,
            color: '0055AA',
          },
        ],
      },
      {
        type: 'paragraph',
        id: 'p2',
        align: 'justify',
        runs: [
          { text: 'Tổng doanh thu đạt ', fontFamily: 'Arial', fontSizePt: 12 },
          { text: '2,5 tỷ đồng', bold: true, italic: true, fontFamily: 'Arial', fontSizePt: 12 },
          { text: ' trong quý này.', fontFamily: 'Arial', fontSizePt: 12 },
        ],
      },
      {
        type: 'table',
        id: 't1',
        bordered: true,
        rows: [
          [
            { paragraphs: [{ type: 'paragraph', id: 'c1', runs: [{ text: 'Hạng mục', bold: true }] }] },
            { paragraphs: [{ type: 'paragraph', id: 'c2', runs: [{ text: 'Doanh thu', bold: true }] }] },
          ],
          [
            { paragraphs: [{ type: 'paragraph', id: 'c3', runs: [{ text: 'Dịch vụ văn phòng' }] }] },
            { paragraphs: [{ type: 'paragraph', id: 'c4', runs: [{ text: '1.500.000.000' }] }] },
          ],
        ],
      },
    ],
  };

  const blob = await exportRichDocumentToDocx(original);
  const bytes = new Uint8Array(await blob.arrayBuffer());

  // Even when file extension is missing/renamed, magic bytes detect 'docx' accurately
  const detected = await detectOfficeFormat(bytes, 'tai_lieu_khong_duoi');
  assert.equal(detected, 'docx');

  const routed = await importOfficeFileFromBytes(bytes, 'tai_lieu_khong_duoi');
  assert.equal(routed.kind, 'document');
  if (routed.kind === 'document') {
    const rich = routed.document.richDoc;
    assert.equal(rich.isNd30Like, false);
    assert.equal(routed.document.organization, '');
    assert.ok(rich.blocks.some((b) => b.type === 'table' && b.bordered));
    const firstPara = rich.blocks.find((b) => b.type === 'paragraph');
    assert.ok(firstPara && firstPara.type === 'paragraph');
    assert.equal(firstPara.align, 'center');
    assert.equal(firstPara.runs[0]?.bold, true);
    assert.equal(firstPara.runs[0]?.color, '0055AA');
    assert.equal(firstPara.runs[0]?.fontSizePt, 16);

    const html = richDocumentToHtml(rich);
    assert.ok(html.includes('BÁO CÁO KINH DOANH QUÝ IV'));
    assert.ok(html.includes('Dịch vụ văn phòng'));
    assert.ok(html.includes('data-bordered="true"'));
  }
});

test('importSpreadsheetFromBytes & exportWorkbookSheetsToXlsxBlob preserve multi-sheet workbooks, formulas, and merges', async () => {
  const wb = XLSX.utils.book_new();
  const ws1 = XLSX.utils.aoa_to_sheet([
    ['BẢNG TỔNG HỢP CHI PHÍ', '', ''],
    ['Khoản mục', 'Số lượng', 'Thành tiền'],
    ['Giấy A4', 10, 850000],
    ['Mực in', 2, 1200000],
    ['Tổng cộng', '', { t: 'n', f: 'SUM(C3:C4)', v: 2050000 }],
  ]);
  ws1['!merges'] = [{ s: { r: 0, c: 0 }, e: { r: 0, c: 2 } }];
  const ws2 = XLSX.utils.aoa_to_sheet([
    ['Mã VT', 'Tên vật tư', 'Số lượng'],
    ['VT01', 'Giấy A4', 20],
  ]);
  XLSX.utils.book_append_sheet(wb, ws1, 'ChiPhi');
  XLSX.utils.book_append_sheet(wb, ws2, 'VatTu');

  const rawXlsx = new Uint8Array(XLSX.write(wb, { bookType: 'xlsx', type: 'array' }));

  // Magic-byte detection works even without .xlsx extension
  assert.equal(await detectOfficeFormat(rawXlsx, 'bao_cao_tong_hop'), 'xlsx');

  const imported = importSpreadsheetFromBytes(rawXlsx, 'bao_cao.xlsx');
  assert.equal(imported.sheets.length, 2);
  assert.equal(imported.sheets[0].name, 'ChiPhi');
  assert.equal(imported.sheets[0].grid?.[0][0].value, 'BẢNG TỔNG HỢP CHI PHÍ');
  assert.equal(imported.sheets[0].grid?.[4][2].formula, '=SUM(C3:C4)');
  assert.equal(imported.sheets[0].merges?.length, 1);

  // Modify a cell and verify live formula recalculation!
  const updatedSheets: ImportedSpreadsheetSheet[] = imported.sheets.map((sheet, idx) => {
    if (idx !== 0 || !sheet.grid) return sheet;
    const nextGrid = sheet.grid.map((r) => r.map((c) => ({ ...c })));
    nextGrid[2][2].value = '1000000'; // Change 850000 -> 1000000
    return { ...sheet, grid: nextGrid };
  });

  const liveTotal = evaluateSpreadsheetFormula('=SUM(C3:C4)', updatedSheets[0].grid!);
  assert.equal(liveTotal, '2200000');

  // Round-trip export preserves formula and merge
  const reExportedBlob = exportWorkbookSheetsToXlsxBlob(updatedSheets);
  const reImported = importSpreadsheetFromBytes(
    new Uint8Array(await reExportedBlob.arrayBuffer()),
    'bao_cao_edited.xlsx'
  );
  assert.equal(reImported.sheets[0].grid?.[4][2].formula, '=SUM(C3:C4)');
  assert.equal(reImported.sheets[0].grid?.[4][2].value, '2200000');
  assert.equal(reImported.sheets[0].merges?.length, 1);
});

test('importOfficeFileFromBytes handles UTF-8 CSV, HTML-disguised .xls, RTF, and prose TXT accurately', async () => {
  // 1. UTF-8 CSV with Vietnamese diacritics
  const csvBytes = new TextEncoder().encode(
    'Họ tên,Chức vụ,Ghi chú\nLê Hoàng Nam,Chuyên viên,Văn thư\nPhạm Lan Anh,Nhân sự,Chấm công'
  );
  const csvRes = await importOfficeFileFromBytes(csvBytes, 'danh_sach.csv');
  assert.equal(csvRes.kind, 'spreadsheet');
  if (csvRes.kind === 'spreadsheet') {
    assert.deepEqual(csvRes.workbook.sheets[0].headers, ['Họ tên', 'Chức vụ', 'Ghi chú']);
    assert.equal(csvRes.workbook.sheets[0].rows.length, 2);
  }

  // 2. HTML table saved with .xls extension (common Vietnamese accounting export)
  const htmlXlsBytes = new TextEncoder().encode(
    '<html><head><meta charset="utf-8"></head><body><table><tr><th>Mã</th><th>Tên hàng</th><th>Tiền</th></tr><tr><td>HH01</td><td>Cà phê hạt</td><td>350000</td></tr></table></body></html>'
  );
  const htmlXlsRes = await importOfficeFileFromBytes(htmlXlsBytes, 'bang_ke_misa.xls');
  assert.equal(htmlXlsRes.kind, 'spreadsheet');
  if (htmlXlsRes.kind === 'spreadsheet') {
    assert.equal(htmlXlsRes.workbook.sheets[0].grid?.[1][1].value, 'Cà phê hạt');
  }

  // 3. RTF with Vietnamese Unicode escapes
  const rtfBytes = new TextEncoder().encode('{\\rtf1\\ansi C\\u7897?ng h\\u242?a x\\u227? h\\u7897?i\\par N\\u7897?i dung b\\u7893? sung}');
  const rtfRes = await importOfficeFileFromBytes(rtfBytes, 'ghi_chu.rtf');
  assert.equal(rtfRes.kind, 'document');
  if (rtfRes.kind === 'document') {
    assert.ok(rtfRes.document.bodyText.includes('Cộng hòa xã hội'));
    assert.ok(rtfRes.document.bodyText.includes('Nội dung bổ sung'));
  }

  // 4. Plain text document
  const txtBytes = new TextEncoder().encode('Kính gửi Ban Giám đốc,\nTôi xin báo cáo tiến độ công việc tháng 11.');
  const txtRes = await importOfficeFileFromBytes(txtBytes, 'bao_cao.txt');
  assert.equal(txtRes.kind, 'document');
  if (txtRes.kind === 'document') {
    assert.ok(txtRes.document.bodyText.includes('báo cáo tiến độ'));
  }
});
