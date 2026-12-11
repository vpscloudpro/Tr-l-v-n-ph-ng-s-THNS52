import { PDFDocument, StandardFonts, rgb } from 'pdf-lib';
import type { ExtractedTextItem } from '../../types/office';

/**
 * Parses a human page range specification such as "1-3, 5, 7-8" into sorted unique 1-based page numbers.
 */
export function parsePageRanges(input: string, maxPage: number): number[] {
  if (!input.trim() || maxPage < 1) return [];
  const pages = new Set<number>();
  const tokens = input
    .split(/[,;\s]+/)
    .map((t) => t.trim())
    .filter(Boolean);

  for (const token of tokens) {
    if (token.includes('-')) {
      const [rawStart, rawEnd] = token.split('-').map((s) => Number.parseInt(s.trim(), 10));
      if (!Number.isFinite(rawStart) || !Number.isFinite(rawEnd)) continue;
      const start = Math.max(1, Math.min(maxPage, Math.min(rawStart, rawEnd)));
      const end = Math.max(1, Math.min(maxPage, Math.max(rawStart, rawEnd)));
      for (let p = start; p <= end; p++) {
        pages.add(p);
      }
    } else {
      const page = Number.parseInt(token, 10);
      if (Number.isFinite(page) && page >= 1 && page <= maxPage) {
        pages.add(page);
      }
    }
  }

  return Array.from(pages).sort((a, b) => a - b);
}

/**
 * Groups positioned PDF text items into structured table rows and columns for Excel/CSV conversion.
 */
export function groupTextItemsToTable(
  items: ExtractedTextItem[],
  rowTolerance = 6
): string[][] {
  const cleaned = items
    .map((item) => ({ ...item, str: item.str.trim() }))
    .filter((item) => item.str.length > 0);

  if (cleaned.length === 0) return [];

  // PDF coordinates usually have Y increasing upward, so sort descending by Y
  const sorted = [...cleaned].sort((a, b) => {
    if (Math.abs(b.y - a.y) > rowTolerance) return b.y - a.y;
    return a.x - b.x;
  });

  const rows: Array<{ y: number; items: ExtractedTextItem[] }> = [];
  for (const item of sorted) {
    const existingRow = rows.find((r) => Math.abs(r.y - item.y) <= rowTolerance);
    if (existingRow) {
      existingRow.items.push(item);
    } else {
      rows.push({ y: item.y, items: [item] });
    }
  }

  return rows.map((row) => {
    const ordered = [...row.items].sort((a, b) => a.x - b.x);
    const cells: string[] = [];
    for (let i = 0; i < ordered.length; i++) {
      const cur = ordered[i];
      if (i === 0) {
        cells.push(cur.str);
      } else {
        const prev = ordered[i - 1];
        const prevRight = prev.x + (prev.width || prev.str.length * 5);
        const gap = cur.x - prevRight;
        // Merge adjacent words belonging to the same column, split distinct table cells
        if (gap < 18) {
          cells[cells.length - 1] = `${cells[cells.length - 1]} ${cur.str}`.trim();
        } else {
          cells.push(cur.str);
        }
      }
    }
    return cells;
  });
}

/**
 * Extracts selected 1-based page numbers from a PDF byte buffer into a new PDF document.
 */
export async function splitPdfBytes(
  sourceBytes: Uint8Array,
  pageNumbers1Based: number[]
): Promise<Uint8Array> {
  const srcDoc = await PDFDocument.load(sourceBytes);
  const totalPages = srcDoc.getPageCount();
  const validZeroBased = pageNumbers1Based
    .filter((p) => p >= 1 && p <= totalPages)
    .map((p) => p - 1);

  if (validZeroBased.length === 0) {
    throw new Error('Không có trang hợp lệ nào được chọn để tách.');
  }

  const outDoc = await PDFDocument.create();
  const copiedPages = await outDoc.copyPages(srcDoc, validZeroBased);
  for (const page of copiedPages) {
    outDoc.addPage(page);
  }
  return outDoc.save();
}

/**
 * Merges multiple PDF byte buffers sequentially into a single PDF document.
 */
export async function mergePdfBytesList(filesBytes: Uint8Array[]): Promise<Uint8Array> {
  if (filesBytes.length === 0) {
    throw new Error('Cần ít nhất 1 tệp PDF để ghép.');
  }
  const merged = await PDFDocument.create();
  for (const bytes of filesBytes) {
    const doc = await PDFDocument.load(bytes);
    const indices = doc.getPageIndices();
    const copied = await merged.copyPages(doc, indices);
    for (const page of copied) {
      merged.addPage(page);
    }
  }
  return merged.save();
}

/**
 * Builds a clean 2-page sample A4 PDF document (with tabular budget data) so users can immediately
 * test viewing, splitting, converting to Word/Excel/Images, annotating text, and compressing.
 */
export async function createSampleOfficePdfBytes(): Promise<Uint8Array> {
  const pdfDoc = await PDFDocument.create();
  const fontBold = await pdfDoc.embedFont(StandardFonts.HelveticaBold);
  const fontRegular = await pdfDoc.embedFont(StandardFonts.Helvetica);

  // Page 1: Executive Report & Structured Table
  const page1 = pdfDoc.addPage([595.28, 841.89]);
  page1.drawRectangle({
    x: 42,
    y: 748,
    width: 511,
    height: 54,
    color: rgb(0, 0.62, 0.56),
  });
  page1.drawText('OFFICE THNS52 - BAO CAO KE HOACH QUY IV', {
    x: 58,
    y: 774,
    size: 16,
    font: fontBold,
    color: rgb(1, 1, 1),
  });
  page1.drawText('Tai lieu mau de thu nghiem Xem, Tach, Chuyen Word/Excel, Sua Text & Nen PDF', {
    x: 58,
    y: 757,
    size: 9.5,
    font: fontRegular,
    color: rgb(0.9, 0.98, 0.97),
  });

  page1.drawText('1. Tom tat hoat dong van phong', {
    x: 42,
    y: 716,
    size: 13,
    font: fontBold,
    color: rgb(0.08, 0.17, 0.19),
  });
  page1.drawText(
    'Phong Hanh chinh tong hop danh muc mua sam thiet bi va van phong pham thang 11.',
    {
      x: 42,
      y: 694,
      size: 10.5,
      font: fontRegular,
      color: rgb(0.22, 0.3, 0.33),
    }
  );
  page1.drawText(
    'Cac hang muc duoi day co the trich xuat tu dong sang bang tinh Excel (.xlsx) hoac Word (.docx).',
    {
      x: 42,
      y: 678,
      size: 10.5,
      font: fontRegular,
      color: rgb(0.22, 0.3, 0.33),
    }
  );

  const tableHeaders = [
    { text: 'STT', x: 48 },
    { text: 'Hang muc', x: 100 },
    { text: 'Don vi', x: 285 },
    { text: 'So luong', x: 360 },
    { text: 'Thanh tien (VND)', x: 440 },
  ];

  page1.drawRectangle({
    x: 42,
    y: 632,
    width: 511,
    height: 24,
    color: rgb(0.92, 0.96, 0.96),
  });
  for (const h of tableHeaders) {
    page1.drawText(h.text, {
      x: h.x,
      y: 640,
      size: 10,
      font: fontBold,
      color: rgb(0.08, 0.17, 0.19),
    });
  }

  const rows = [
    ['01', 'Giay in A4 Double A 80gsm', 'Ram', '20', '1,800,000'],
    ['02', 'Muc in laser HP 85A', 'Hop', '4', '2,400,000'],
    ['03', 'Bia ho so kep tai lieu', 'Cai', '50', '750,000'],
    ['04', 'But bi xanh cao cap', 'Hop', '10', '650,000'],
    ['05', 'Dich vu bao tri may photocopy', 'Goi', '1', '1,500,000'],
  ];

  let y = 608;
  for (const row of rows) {
    page1.drawLine({
      start: { x: 42, y: y - 8 },
      end: { x: 553, y: y - 8 },
      thickness: 0.5,
      color: rgb(0.84, 0.9, 0.9),
    });
    page1.drawText(row[0], { x: 48, y, size: 10, font: fontRegular, color: rgb(0.15, 0.2, 0.22) });
    page1.drawText(row[1], { x: 100, y, size: 10, font: fontRegular, color: rgb(0.15, 0.2, 0.22) });
    page1.drawText(row[2], { x: 285, y, size: 10, font: fontRegular, color: rgb(0.15, 0.2, 0.22) });
    page1.drawText(row[3], { x: 360, y, size: 10, font: fontRegular, color: rgb(0.15, 0.2, 0.22) });
    page1.drawText(row[4], { x: 440, y, size: 10, font: fontBold, color: rgb(0.08, 0.17, 0.19) });
    y -= 26;
  }

  page1.drawText('Tong cong du toan:', {
    x: 310,
    y: y - 16,
    size: 11,
    font: fontBold,
    color: rgb(0.08, 0.17, 0.19),
  });
  page1.drawText('7,100,000 VND', {
    x: 440,
    y: y - 16,
    size: 11,
    font: fontBold,
    color: rgb(0, 0.52, 0.46),
  });

  page1.drawText('Trang 1 / 2 - Office THNS52', {
    x: 42,
    y: 42,
    size: 9,
    font: fontRegular,
    color: rgb(0.45, 0.54, 0.56),
  });

  // Page 2: Notes & Approval Sign-off
  const page2 = pdfDoc.addPage([595.28, 841.89]);
  page2.drawText('2. Ghi chu phe duyet & Lich ban giao', {
    x: 42,
    y: 770,
    size: 14,
    font: fontBold,
    color: rgb(0.08, 0.17, 0.19),
  });
  page2.drawText('- Thoi gian giao hang du kien: Truoc ngay 28/11/2026.', {
    x: 42,
    y: 740,
    size: 11,
    font: fontRegular,
    color: rgb(0.2, 0.28, 0.3),
  });
  page2.drawText('- Dia diem nhan hang: Van phong Trung tam THNS52, Tang 5.', {
    x: 42,
    y: 718,
    size: 11,
    font: fontRegular,
    color: rgb(0.2, 0.28, 0.3),
  });
  page2.drawText('- Chung tu kem theo: Hoa don GTGT, Phieu xuat kho va Bien ban nghiem thu.', {
    x: 42,
    y: 696,
    size: 11,
    font: fontRegular,
    color: rgb(0.2, 0.28, 0.3),
  });

  page2.drawRectangle({
    x: 42,
    y: 560,
    width: 230,
    height: 92,
    borderColor: rgb(0.82, 0.89, 0.88),
    borderWidth: 1,
    color: rgb(0.97, 0.99, 0.99),
  });
  page2.drawText('NGUOI LAP DE XUAT', {
    x: 92,
    y: 632,
    size: 10,
    font: fontBold,
    color: rgb(0.08, 0.17, 0.19),
  });
  page2.drawText('(Ky va ghi ro ho ten)', {
    x: 102,
    y: 616,
    size: 9,
    font: fontRegular,
    color: rgb(0.45, 0.54, 0.56),
  });

  page2.drawRectangle({
    x: 323,
    y: 560,
    width: 230,
    height: 92,
    borderColor: rgb(0.82, 0.89, 0.88),
    borderWidth: 1,
    color: rgb(0.97, 0.99, 0.99),
  });
  page2.drawText('TRUONG PHONG DUYET', {
    x: 374,
    y: 632,
    size: 10,
    font: fontBold,
    color: rgb(0.08, 0.17, 0.19),
  });
  page2.drawText('(Ky va ghi ro ho ten)', {
    x: 386,
    y: 616,
    size: 9,
    font: fontRegular,
    color: rgb(0.45, 0.54, 0.56),
  });

  page2.drawText('Trang 2 / 2 - Office THNS52', {
    x: 42,
    y: 42,
    size: 9,
    font: fontRegular,
    color: rgb(0.45, 0.54, 0.56),
  });

  return pdfDoc.save();
}
