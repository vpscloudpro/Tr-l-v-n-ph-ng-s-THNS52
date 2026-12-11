import {
  AlignmentType,
  BorderStyle,
  Document,
  Header,
  Packer,
  PageNumber,
  Paragraph,
  Table,
  TableCell,
  TableRow,
  TextRun,
  WidthType,
} from 'docx';
import { PDFDocument, rgb } from 'pdf-lib';
import fontkit from '@pdf-lib/fontkit';
import * as XLSX from 'xlsx';
import type {
  OcrBlockType,
  OcrEngineMode,
  OcrExtractedTable,
  OcrKeyField,
  OcrPageResult,
  OcrTextBlock,
} from '../../types/office';
import { ND30_SPEC, mmToTwips, ptToHalfPt } from './nd30Format';

const VALID_BLOCK_TYPES: ReadonlySet<OcrBlockType> = new Set([
  'heading',
  'paragraph',
  'list',
  'table',
  'stamp',
  'metadata',
]);

export interface ImageDrawRect {
  x: number;
  y: number;
  width: number;
  height: number;
}

export interface PdfMappedRect {
  x: number;
  y: number;
  width: number;
  height: number;
}

export interface SearchablePdfPageInput {
  imageBytes: Uint8Array;
  imageType: 'png' | 'jpeg';
  ocr?: OcrPageResult;
}

export interface OcrDocxPageInput {
  name: string;
  ocr?: OcrPageResult;
}

function clamp(val: number, min: number, max: number): number {
  return Math.min(max, Math.max(min, val));
}

function sanitizeBbox(raw: unknown): [number, number, number, number] | undefined {
  if (!Array.isArray(raw) || raw.length !== 4) return undefined;
  const nums = raw.map((v) => Number(v));
  if (nums.some((n) => !Number.isFinite(n))) return undefined;
  const yMin = clamp(Math.round(nums[0]), 0, 1000);
  const xMin = clamp(Math.round(nums[1]), 0, 1000);
  const yMax = clamp(Math.round(nums[2]), 0, 1000);
  const xMax = clamp(Math.round(nums[3]), 0, 1000);
  if (yMax <= yMin || xMax <= xMin) return undefined;
  return [yMin, xMin, yMax, xMax];
}

/**
 * Normalizes raw OCR response (from Gemini Vision or Tesseract offline engine)
 * into a strict, clean OcrPageResult.
 */
export function normalizeOcrResult(
  raw: unknown,
  engine: OcrEngineMode,
  now = Date.now()
): OcrPageResult {
  const obj = (raw && typeof raw === 'object' ? raw : {}) as Record<string, unknown>;

  const rawBlocks = Array.isArray(obj.blocks) ? obj.blocks : [];
  const blocks: OcrTextBlock[] = [];
  rawBlocks.forEach((item, idx) => {
    if (!item || typeof item !== 'object') return;
    const rec = item as Record<string, unknown>;
    const text = typeof rec.text === 'string' ? rec.text.replace(/\r\n/g, '\n').trim() : '';
    if (!text) return;
    const rawType = typeof rec.type === 'string' ? rec.type.toLowerCase().trim() : 'paragraph';
    const type: OcrBlockType = VALID_BLOCK_TYPES.has(rawType as OcrBlockType)
      ? (rawType as OcrBlockType)
      : 'paragraph';
    const bbox = sanitizeBbox(rec.bbox);
    blocks.push({
      id: `blk-${idx + 1}`,
      text,
      type,
      bbox,
    });
  });

  const rawTables = Array.isArray(obj.tables) ? obj.tables : [];
  const tables: OcrExtractedTable[] = [];
  rawTables.forEach((item, idx) => {
    if (!item || typeof item !== 'object') return;
    const rec = item as Record<string, unknown>;
    const headers = Array.isArray(rec.headers)
      ? rec.headers.map((h) => String(h ?? '').trim())
      : [];
    const rows = Array.isArray(rec.rows)
      ? rec.rows
          .filter((r) => Array.isArray(r))
          .map((r) => (r as unknown[]).map((c) => String(c ?? '').trim()))
          .filter((r) => r.some((cell) => cell.length > 0))
      : [];
    if (headers.some((h) => h.length > 0) || rows.length > 0) {
      tables.push({
        title:
          typeof rec.title === 'string' && rec.title.trim()
            ? rec.title.trim()
            : `Bảng ${idx + 1}`,
        headers,
        rows,
      });
    }
  });

  const rawFields = Array.isArray(obj.keyFields) ? obj.keyFields : [];
  const keyFields: OcrKeyField[] = [];
  const seenKeys = new Set<string>();
  rawFields.forEach((item) => {
    if (!item || typeof item !== 'object') return;
    const rec = item as Record<string, unknown>;
    const label = typeof rec.label === 'string' ? rec.label.trim() : '';
    const value = typeof rec.value === 'string' ? rec.value.trim() : '';
    if (!label || !value) return;
    const dedupeKey = `${label.toLowerCase()}::${value.toLowerCase()}`;
    if (seenKeys.has(dedupeKey)) return;
    seenKeys.add(dedupeKey);
    keyFields.push({ label, value });
  });

  const rawFullText = typeof obj.fullText === 'string' ? obj.fullText : '';
  const cleanedFullText = rawFullText
    .replace(/\r\n/g, '\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim();

  const fullText = cleanedFullText || blocks.map((b) => b.text).join('\n');

  const rawConfidence = Number(obj.confidence);
  const confidence = Number.isFinite(rawConfidence)
    ? clamp(Math.round(rawConfidence), 0, 100)
    : fullText.length > 0
      ? 90
      : 0;

  const language =
    typeof obj.language === 'string' && obj.language.trim()
      ? obj.language.trim()
      : 'Tiếng Việt';

  const documentType =
    typeof obj.documentType === 'string' && obj.documentType.trim()
      ? obj.documentType.trim()
      : 'Tài liệu văn phòng';

  const suggestedTitle =
    typeof obj.suggestedTitle === 'string' && obj.suggestedTitle.trim()
      ? obj.suggestedTitle.trim()
      : '';

  return {
    fullText,
    language,
    documentType,
    suggestedTitle,
    confidence,
    engine,
    processedAt: now,
    blocks,
    tables,
    keyFields,
  };
}

export interface OcrWordBox {
  text: string;
  x0: number; // normalized 0..1000
  y0: number; // normalized 0..1000
  x1: number; // normalized 0..1000
  y1: number; // normalized 0..1000
}

/**
 * Extracts Vietnamese document type, suggested title, key-value fields, and multi-column tables
 * deterministically from real OCR text & word bounding boxes (used for on-device offline OCR).
 */
export function extractStructuredMetadataFromOcr(
  fullText: string,
  wordLines: OcrWordBox[][] = []
): {
  documentType: string;
  suggestedTitle: string;
  keyFields: OcrKeyField[];
  tables: OcrExtractedTable[];
} {
  const lines = fullText
    .split('\n')
    .map((l) => l.trim())
    .filter(Boolean);

  const classifyText = (source: string): string | null => {
    const u = source.toUpperCase();
    if (/BẢNG KÊ|BANG KE|DANH SÁCH|DANH SACH/.test(u)) return 'Bảng kê / Danh sách';
    if (/BIÊN BẢN|BIEN BAN/.test(u)) return 'Biên bản bàn giao';
    if (/HÓA ĐƠN|HOA DON|PHIẾU THU|PHIEU THU|PHIẾU CHI|PHIEU CHI/.test(u))
      return 'Hóa đơn / Chứng từ';
    if (/QUYẾT ĐỊNH|QUYET DINH/.test(u)) return 'Quyết định hành chính';
    if (/HỢP ĐỒNG|HOP DONG/.test(u)) return 'Hợp đồng';
    if (/THÔNG BÁO|THONG BAO/.test(u)) return 'Thông báo';
    if (/BÁO CÁO|BAO CAO/.test(u)) return 'Báo cáo';
    return null;
  };

  // Prioritize the main title/heading line so "Kèm theo Biên bản..." never overrides "BẢNG KÊ..."
  const documentType =
    classifyText(lines.slice(0, 1).join(' ')) ??
    classifyText(fullText) ??
    'Tài liệu văn phòng';

  // Suggested title from the first meaningful heading-like line
  const headingCandidate = lines.find(
    (l) => l.length >= 8 && l.length <= 90 && !/^Số[:\s]/i.test(l)
  );
  const suggestedTitle = headingCandidate
    ? headingCandidate.replace(/\s*\(TRANG\s*\d+\)\s*$/i, '').trim()
    : '';

  // Extract Label: Value key fields
  const keyFields: OcrKeyField[] = [];
  const seen = new Set<string>();
  const pushField = (label: string, value: string) => {
    const cleanLabel = label.replace(/^[•\-*.\d\s]+/, '').trim();
    const cleanVal = value.trim();
    if (!cleanLabel || !cleanVal || cleanLabel.length > 36 || cleanVal.length > 160) return;
    const key = `${cleanLabel.toLowerCase()}::${cleanVal.toLowerCase()}`;
    if (seen.has(key)) return;
    seen.add(key);
    keyFields.push({ label: cleanLabel, value: cleanVal });
  };

  for (const line of lines) {
    // Handle combined "Số: ... · Ngày ..." lines
    const docNumMatch = line.match(/(?:Số|Sô)\s*[:.]\s*([^\s·|,;]+)/i);
    if (docNumMatch) {
      pushField('Số hiệu', docNumMatch[1]);
    }
    const dateMatch = line.match(
      /Ng[àa]y\s+(\d{1,2}\s*(?:th[áa]ng\s*\d{1,2}\s*n[ăa]m\s*\d{4}|\/\d{1,2}\/\d{2,4}))/i
    );
    if (dateMatch) {
      pushField('Ngày lập', dateMatch[1].replace(/\s+/g, ' '));
    }

    // Standard "Label: Value" line
    const kvMatch = line.match(/^([^:]{2,34}):\s*(.{2,})$/);
    if (kvMatch) {
      const label = kvMatch[1].trim();
      const val = kvMatch[2].trim();
      if (!/^(số|sô)$/i.test(label) && !/^danh mục/i.test(label)) {
        pushField(label, val);
      }
    }
  }

  // Reconstruct structured tables from aligned horizontal gaps in wordLines
  const tables: OcrExtractedTable[] = [];
  const segmentedRows: string[][] = [];

  for (const words of wordLines) {
    if (words.length < 3) {
      if (segmentedRows.length >= 3) {
        tables.push({
          title: tables.length === 0 ? 'Bảng trích xuất từ trang scan' : `Bảng ${tables.length + 1}`,
          headers: segmentedRows[0],
          rows: segmentedRows.slice(1),
        });
      }
      segmentedRows.length = 0;
      continue;
    }

    const sorted = [...words].sort((a, b) => a.x0 - b.x0);
    const cells: string[] = [];
    let currentCell = sorted[0].text;
    let prevRight = sorted[0].x1;

    for (let i = 1; i < sorted.length; i++) {
      const w = sorted[i];
      const gap = w.x0 - prevRight;
      // Wide gap (>= 3.6% of page width) separates table columns
      if (gap >= 36) {
        cells.push(currentCell.trim());
        currentCell = w.text;
      } else {
        currentCell = `${currentCell} ${w.text}`;
      }
      prevRight = Math.max(prevRight, w.x1);
    }
    if (currentCell.trim()) cells.push(currentCell.trim());

    if (cells.length >= 3) {
      segmentedRows.push(cells);
    } else {
      if (segmentedRows.length >= 3) {
        tables.push({
          title: tables.length === 0 ? 'Bảng trích xuất từ trang scan' : `Bảng ${tables.length + 1}`,
          headers: segmentedRows[0],
          rows: segmentedRows.slice(1),
        });
      }
      segmentedRows.length = 0;
    }
  }

  if (segmentedRows.length >= 3) {
    tables.push({
      title: tables.length === 0 ? 'Bảng trích xuất từ trang scan' : `Bảng ${tables.length + 1}`,
      headers: segmentedRows[0],
      rows: segmentedRows.slice(1),
    });
  }

  return {
    documentType,
    suggestedTitle,
    keyFields,
    tables,
  };
}

/**
 * Cleans noisy OCR line breaks and extra spaces while preserving paragraphs and numbered lists.
 */
export function cleanupOcrText(text: string): string {
  const normalized = text
    .replace(/\r\n/g, '\n')
    .replace(/[ \t]+/g, ' ')
    .replace(/ *\n */g, '\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim();

  const lines = normalized.split('\n');
  const out: string[] = [];
  for (let i = 0; i < lines.length; i++) {
    const line = lines[i].trim();
    if (!line) {
      if (out.length > 0 && out[out.length - 1] !== '') {
        out.push('');
      }
      continue;
    }
    const prev = out.length > 0 ? out[out.length - 1] : '';
    const isListOrHeading =
      /^(\d+[.)]|[-•+*]|[IVXLCDM]+\.|Điều\s+\d+|Khoản\s+\d+|Chương\s+[IVX\d]+|Bên\s+|Số:|Ngày\s+|Căn cứ)/i.test(
        line
      ) ||
      (line === line.toUpperCase() && line.length >= 4);
    const prevEndsSentence = /[.!?:;)]$/.test(prev);
    const prevIsHeading = prev.length > 0 && prev === prev.toUpperCase() && prev.length >= 4;

    if (prev && !prevEndsSentence && !prevIsHeading && !isListOrHeading && prev.length > 28) {
      out[out.length - 1] = `${prev} ${line}`;
    } else {
      out.push(line);
    }
  }
  return out.join('\n').trim();
}

export function computeOcrTextStats(text: string): {
  words: number;
  chars: number;
  lines: number;
} {
  const trimmed = text.trim();
  if (!trimmed) return { words: 0, chars: 0, lines: 0 };
  const words = trimmed.split(/\s+/).filter(Boolean).length;
  const lines = trimmed
    .split('\n')
    .map((l) => l.trim())
    .filter(Boolean).length;
  return {
    words,
    chars: trimmed.length,
    lines,
  };
}

export function mergePagesOcrText(
  pages: Array<{ name: string; ocrText?: string }>
): string {
  const sections: string[] = [];
  pages.forEach((p, idx) => {
    const txt = (p.ocrText ?? '').trim();
    if (!txt) return;
    if (pages.length > 1) {
      sections.push(`--- Trang ${idx + 1}: ${p.name} ---\n${txt}`);
    } else {
      sections.push(txt);
    }
  });
  return sections.join('\n\n');
}

/**
 * Maps a normalized top-down OCR bounding box [yMin, xMin, yMax, xMax] (0..1000)
 * into bottom-up PDF page points inside the image's drawn rectangle.
 */
export function mapNormalizedBboxToPdfRect(
  bbox: [number, number, number, number],
  imageRect: ImageDrawRect
): PdfMappedRect {
  const [yMin, xMin, yMax, xMax] = bbox;
  const leftFrac = clamp(xMin / 1000, 0, 1);
  const rightFrac = clamp(xMax / 1000, 0, 1);
  const topFrac = clamp(yMin / 1000, 0, 1);
  const bottomFrac = clamp(yMax / 1000, 0, 1);

  const width = Math.max(4, (rightFrac - leftFrac) * imageRect.width);
  const height = Math.max(6, (bottomFrac - topFrac) * imageRect.height);
  const x = imageRect.x + leftFrac * imageRect.width;
  // Convert top-down image coordinate to bottom-up PDF Y coordinate
  const y = imageRect.y + (1 - bottomFrac) * imageRect.height;

  return { x, y, width, height };
}

/**
 * Builds a true Searchable A4 PDF:
 * Each page renders the crisp scanned image AND overlays an invisible (opacity: 0)
 * embedded Unicode Vietnamese text layer (DejaVuSans.ttf via fontkit) aligned to the OCR blocks,
 * allowing text search (Ctrl+F), text selection, and copy-paste in any PDF viewer.
 */
export async function buildSearchablePdfFromScannedPages(
  pages: SearchablePdfPageInput[],
  unicodeFontBytes?: Uint8Array,
  marginPt = 0
): Promise<Uint8Array> {
  if (pages.length === 0) {
    throw new Error('Không có trang scan nào để xuất PDF.');
  }

  const pdfDoc = await PDFDocument.create();
  pdfDoc.setCreator('Office THNS52 Scan & OCR');
  pdfDoc.setProducer('Office THNS52 Searchable PDF Engine');

  let embeddedFont = null;
  if (unicodeFontBytes && unicodeFontBytes.byteLength > 0) {
    pdfDoc.registerFontkit(fontkit);
    embeddedFont = await pdfDoc.embedFont(unicodeFontBytes, { subset: true });
  }

  const A4_W = 595.28;
  const A4_H = 841.89;

  for (const input of pages) {
    const img =
      input.imageType === 'png'
        ? await pdfDoc.embedPng(input.imageBytes)
        : await pdfDoc.embedJpg(input.imageBytes);

    const maxW = A4_W - marginPt * 2;
    const maxH = A4_H - marginPt * 2;
    const scale = Math.min(maxW / img.width, maxH / img.height);
    const drawW = img.width * scale;
    const drawH = img.height * scale;
    const drawX = (A4_W - drawW) / 2;
    const drawY = (A4_H - drawH) / 2;

    const page = pdfDoc.addPage([A4_W, A4_H]);
    page.drawImage(img, {
      x: drawX,
      y: drawY,
      width: drawW,
      height: drawH,
    });

    if (!embeddedFont || !input.ocr) continue;

    const imageRect: ImageDrawRect = { x: drawX, y: drawY, width: drawW, height: drawH };
    const blocksWithBox = input.ocr.blocks.filter((b) => b.bbox && b.text.trim().length > 0);

    if (blocksWithBox.length > 0) {
      for (const blk of blocksWithBox) {
        if (!blk.bbox) continue;
        const rect = mapNormalizedBboxToPdfRect(blk.bbox, imageRect);
        const lines = blk.text
          .split('\n')
          .map((l) => l.trim())
          .filter(Boolean);
        if (lines.length === 0) continue;

        const lineStep = rect.height / lines.length;
        const baseSize = clamp(lineStep * 0.78, 6, 22);

        lines.forEach((line, lineIdx) => {
          let fontSize = baseSize;
          try {
            const measured = embeddedFont.widthOfTextAtSize(line, fontSize);
            if (measured > rect.width && measured > 0) {
              fontSize = clamp(fontSize * (rect.width / measured), 5, baseSize);
            }
            const baselineY = clamp(
              rect.y + rect.height - (lineIdx + 0.85) * lineStep,
              4,
              A4_H - 4
            );
            page.drawText(line, {
              x: clamp(rect.x, 4, A4_W - 12),
              y: baselineY,
              size: fontSize,
              font: embeddedFont,
              color: rgb(0, 0, 0),
              opacity: 0,
            });
          } catch {
            // Skip characters unsupported by font subset without aborting export
          }
        });
      }
    } else if (input.ocr.fullText.trim()) {
      // Fallback distribution when blocks don't include coordinates
      const lines = input.ocr.fullText
        .split('\n')
        .map((l) => l.trim())
        .filter(Boolean);
      const topY = drawY + drawH - 36;
      const usableH = Math.max(100, drawH - 72);
      const lineStep = Math.min(18, usableH / Math.max(1, lines.length));
      const fontSize = clamp(lineStep * 0.72, 6, 12);

      lines.forEach((line, idx) => {
        const y = topY - idx * lineStep;
        if (y < drawY + 12) return;
        try {
          page.drawText(line, {
            x: drawX + 28,
            y,
            size: fontSize,
            font: embeddedFont,
            color: rgb(0, 0, 0),
            opacity: 0,
          });
        } catch {
          // Ignore unencodable glyph
        }
      });
    }
  }

  return pdfDoc.save();
}

/**
 * Exports recognized OCR text and detected tables across one or more scanned pages
 * into a clean Vietnamese A4 Word (.docx) document using Times New Roman.
 */
export async function exportOcrPagesToDocx(
  docTitle: string,
  pages: OcrDocxPageInput[]
): Promise<Blob> {
  const TNR = ND30_SPEC.fontFamily;
  const lineSpacing240 = Math.round(240 * ND30_SPEC.lineSpacingMultiple);
  const children: Array<Paragraph | Table> = [];

  if (docTitle.trim()) {
    children.push(
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { after: 200 },
        children: [
          new TextRun({
            text: docTitle.trim().toUpperCase(),
            font: TNR,
            bold: true,
            size: ptToHalfPt(14),
            color: '000000',
          }),
        ],
      })
    );
  }

  pages.forEach((page, pageIdx) => {
    const ocr = page.ocr;
    if (!ocr || !ocr.fullText.trim()) return;

    if (pages.length > 1) {
      children.push(
        new Paragraph({
          spacing: { before: pageIdx > 0 ? 240 : 60, after: 100 },
          children: [
            new TextRun({
              text: `Trang ${pageIdx + 1} — ${page.name}`,
              font: TNR,
              bold: true,
              italics: true,
              size: ptToHalfPt(12),
              color: '475569',
            }),
          ],
        })
      );
    }

    const lines = ocr.fullText.split('\n');
    for (const rawLine of lines) {
      const line = rawLine.trim();
      if (!line) continue;
      const isHeading = line === line.toUpperCase() && line.length >= 4 && line.length <= 90;
      children.push(
        new Paragraph({
          alignment: isHeading ? AlignmentType.CENTER : AlignmentType.BOTH,
          spacing: { before: isHeading ? 120 : 0, after: 100, line: lineSpacing240 },
          children: [
            new TextRun({
              text: line,
              font: TNR,
              bold: isHeading,
              size: ptToHalfPt(isHeading ? 14 : 13),
              color: '000000',
            }),
          ],
        })
      );
    }

    // Append structured Word tables if OCR detected tables
    ocr.tables.forEach((tbl) => {
      if (tbl.headers.length === 0 && tbl.rows.length === 0) return;
      const colCount = Math.max(
        tbl.headers.length,
        ...tbl.rows.map((r) => r.length),
        1
      );
      const tableRows: TableRow[] = [];

      if (tbl.headers.length > 0) {
        tableRows.push(
          new TableRow({
            tableHeader: true,
            children: Array.from({ length: colCount }).map((_, cIdx) =>
              new TableCell({
                shading: { fill: 'F1F5F9' },
                children: [
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    spacing: { before: 50, after: 50 },
                    children: [
                      new TextRun({
                        text: tbl.headers[cIdx] ?? '',
                        font: TNR,
                        bold: true,
                        size: ptToHalfPt(12),
                        color: '000000',
                      }),
                    ],
                  }),
                ],
              })
            ),
          })
        );
      }

      tbl.rows.forEach((row) => {
        tableRows.push(
          new TableRow({
            children: Array.from({ length: colCount }).map((_, cIdx) =>
              new TableCell({
                children: [
                  new Paragraph({
                    spacing: { before: 40, after: 40 },
                    children: [
                      new TextRun({
                        text: row[cIdx] ?? '',
                        font: TNR,
                        size: ptToHalfPt(12),
                        color: '000000',
                      }),
                    ],
                  }),
                ],
              })
            ),
          })
        );
      });

      children.push(
        new Paragraph({
          spacing: { before: 160, after: 80 },
          children: [
            new TextRun({
              text: tbl.title || 'Bảng trích xuất OCR',
              font: TNR,
              bold: true,
              size: ptToHalfPt(12),
              color: '000000',
            }),
          ],
        }),
        new Table({
          width: { size: 100, type: WidthType.PERCENTAGE },
          borders: {
            top: { style: BorderStyle.SINGLE, size: 1, color: '000000' },
            bottom: { style: BorderStyle.SINGLE, size: 1, color: '000000' },
            left: { style: BorderStyle.SINGLE, size: 1, color: '000000' },
            right: { style: BorderStyle.SINGLE, size: 1, color: '000000' },
            insideHorizontal: { style: BorderStyle.SINGLE, size: 1, color: '64748B' },
            insideVertical: { style: BorderStyle.SINGLE, size: 1, color: '64748B' },
          },
          rows: tableRows,
        })
      );
    });
  });

  if (children.length === 0) {
    children.push(
      new Paragraph({
        children: [
          new TextRun({
            text: '(Chưa có nội dung OCR)',
            font: TNR,
            size: ptToHalfPt(13),
          }),
        ],
      })
    );
  }

  const doc = new Document({
    styles: {
      default: {
        document: {
          run: { font: TNR, size: ptToHalfPt(13), color: '000000' },
        },
      },
    },
    sections: [
      {
        properties: {
          titlePage: true,
          page: {
            size: {
              width: mmToTwips(ND30_SPEC.paperA4Mm.width),
              height: mmToTwips(ND30_SPEC.paperA4Mm.height),
            },
            margin: {
              top: mmToTwips(ND30_SPEC.marginsMm.top),
              bottom: mmToTwips(ND30_SPEC.marginsMm.bottom),
              left: mmToTwips(ND30_SPEC.marginsMm.left),
              right: mmToTwips(ND30_SPEC.marginsMm.right),
            },
          },
        },
        headers: {
          first: new Header({ children: [] }),
          default: new Header({
            children: [
              new Paragraph({
                alignment: AlignmentType.CENTER,
                children: [
                  new TextRun({
                    children: [PageNumber.CURRENT],
                    font: TNR,
                    size: ptToHalfPt(13),
                    color: '000000',
                  }),
                ],
              }),
            ],
          }),
        },
        children,
      },
    ],
  });

  return Packer.toBlob(doc);
}

/**
 * Exports all OCR-extracted tables across scanned pages into a multi-sheet Excel (.xlsx) workbook.
 */
export function exportOcrTablesToXlsx(tables: OcrExtractedTable[]): Blob {
  if (tables.length === 0) {
    throw new Error('Không có bảng biểu nào được trích xuất từ OCR.');
  }
  const wb = XLSX.utils.book_new();
  tables.forEach((tbl, idx) => {
    const aoa: string[][] = [];
    if (tbl.headers.length > 0) aoa.push(tbl.headers);
    aoa.push(...tbl.rows);
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    const colCount = Math.max(tbl.headers.length, ...tbl.rows.map((r) => r.length), 1);
    ws['!cols'] = Array.from({ length: colCount }).map((_, cIdx) => {
      const maxLen = Math.max(
        (tbl.headers[cIdx] ?? '').length,
        ...tbl.rows.map((r) => String(r[cIdx] ?? '').length)
      );
      return { wch: Math.min(48, Math.max(10, maxLen + 4)) };
    });
    const safeSheet = `${idx + 1}_${(tbl.title || 'Bang').replace(/[\\/?*[\]:]/g, '_')}`.slice(0, 31);
    XLSX.utils.book_append_sheet(wb, ws, safeSheet);
  });
  const out = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
  return new Blob([out], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
}

/**
 * Converts a browser data URL (`data:image/jpeg;base64,...`) into raw Uint8Array bytes.
 */
export function dataUrlToImageBytes(dataUrl: string): {
  bytes: Uint8Array;
  imageType: 'png' | 'jpeg';
} {
  const match = dataUrl.match(/^data:(image\/(?:png|jpeg|jpg));base64,(.+)$/i);
  if (!match) {
    throw new Error('Định dạng ảnh scan không hợp lệ để tạo PDF.');
  }
  const imageType: 'png' | 'jpeg' = match[1].toLowerCase().includes('png') ? 'png' : 'jpeg';
  const base64 = match[2];
  const binary = atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return { bytes, imageType };
}
