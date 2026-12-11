import * as pdfjsLib from 'pdfjs-dist';
import pdfWorkerUrl from 'pdfjs-dist/build/pdf.worker.min.mjs?url';
import { PDFDocument } from 'pdf-lib';
import {
  AlignmentType,
  Document,
  Header,
  Packer,
  PageNumber,
  Paragraph,
  TextRun,
} from 'docx';
import * as XLSX from 'xlsx';
import JSZip from 'jszip';
import type {
  ExtractedTextItem,
  PdfAnnotationFontFamily,
  PdfTextAnnotation,
  PdfTypographySummary,
  StyledPdfLine,
} from '../../types/office';
import { groupTextItemsToTable } from './pdfHelpers';
import {
  buildEditableTextBlocks,
  type EditablePdfTextBlock,
} from './pdfContentEditor';
import {
  ND30_SPEC,
  buildStyledPdfLines,
  cmToTwips,
  detectPdfFontMetadata,
  mmToTwips,
  ptToHalfPt,
} from './nd30Format';

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfWorkerUrl;

export type LoadedPdfDocument = pdfjsLib.PDFDocumentProxy;

export async function loadPdfFromBytes(bytes: Uint8Array): Promise<LoadedPdfDocument> {
  const copy = new Uint8Array(bytes.length);
  copy.set(bytes);
  const task = pdfjsLib.getDocument({ data: copy });
  return task.promise;
}

const activeCanvasRenderTasks = new WeakMap<HTMLCanvasElement, pdfjsLib.RenderTask>();
const activeCanvasRenderTokens = new WeakMap<HTMLCanvasElement, number>();

export async function renderPdfPageToCanvas(
  pdfDoc: LoadedPdfDocument,
  pageNumber: number,
  canvas: HTMLCanvasElement,
  scale = 1.4
): Promise<{ width: number; height: number }> {
  const token = (activeCanvasRenderTokens.get(canvas) ?? 0) + 1;
  activeCanvasRenderTokens.set(canvas, token);

  const prevTask = activeCanvasRenderTasks.get(canvas);
  if (prevTask) {
    try {
      prevTask.cancel();
      await prevTask.promise;
    } catch {
      // Expected RenderingCancelledException from superseded render
    }
  }

  // If another newer render already started while waiting for cancellation, exit silently
  if (activeCanvasRenderTokens.get(canvas) !== token) {
    return { width: canvas.width, height: canvas.height };
  }

  const page = await pdfDoc.getPage(pageNumber);
  if (activeCanvasRenderTokens.get(canvas) !== token) {
    return { width: canvas.width, height: canvas.height };
  }

  const viewport = page.getViewport({ scale });
  canvas.width = Math.max(1, Math.floor(viewport.width));
  canvas.height = Math.max(1, Math.floor(viewport.height));

  const ctx = canvas.getContext('2d');
  if (!ctx) throw new Error('Không thể khởi tạo Canvas 2D để hiển thị trang PDF.');

  ctx.setTransform(1, 0, 0, 1, 0, 0);
  ctx.fillStyle = '#FFFFFF';
  ctx.fillRect(0, 0, canvas.width, canvas.height);

  const renderTask = page.render({
    canvasContext: ctx,
    canvas,
    viewport,
  });
  activeCanvasRenderTasks.set(canvas, renderTask);

  try {
    await renderTask.promise;
  } catch (err) {
    if (
      err &&
      typeof err === 'object' &&
      'name' in err &&
      (err as { name?: string }).name === 'RenderingCancelledException'
    ) {
      return { width: canvas.width, height: canvas.height };
    }
    throw err;
  } finally {
    if (activeCanvasRenderTasks.get(canvas) === renderTask) {
      activeCanvasRenderTasks.delete(canvas);
    }
  }

  return { width: canvas.width, height: canvas.height };
}

export async function renderPdfPageToDataUrl(
  pdfDoc: LoadedPdfDocument,
  pageNumber: number,
  format: 'image/png' | 'image/jpeg' = 'image/png',
  quality = 0.92,
  scale = 2.0
): Promise<string> {
  const canvas = document.createElement('canvas');
  await renderPdfPageToCanvas(pdfDoc, pageNumber, canvas, scale);
  return canvas.toDataURL(format, quality);
}

export interface PdfExtractedContent {
  pagesText: string[];
  tablesByPage: string[][][];
  styledPages: StyledPdfLine[][];
  editableBlocksByPage: EditablePdfTextBlock[][];
  typography: PdfTypographySummary;
}

export async function extractPdfContent(
  pdfDoc: LoadedPdfDocument
): Promise<PdfExtractedContent> {
  const pagesText: string[] = [];
  const tablesByPage: string[][][] = [];
  const styledPages: StyledPdfLine[][] = [];
  const editableBlocksByPage: EditablePdfTextBlock[][] = [];

  const allFonts = new Set<string>();
  let minSizePt = Number.POSITIVE_INFINITY;
  let maxSizePt = 0;
  const sizeCounts = new Map<number, number>();
  let hasBold = false;
  let hasItalic = false;

  for (let p = 1; p <= pdfDoc.numPages; p++) {
    const page = await pdfDoc.getPage(p);
    const viewport = page.getViewport({ scale: 1.0 });
    const textContent = await page.getTextContent();
    const styles = textContent.styles ?? {};

    const items: ExtractedTextItem[] = [];
    for (const raw of textContent.items) {
      if (!('str' in raw)) continue;
      const str = raw.str;
      if (!str || !str.trim()) continue;
      const transform = raw.transform;
      const computedHeight = Math.hypot(transform[0] ?? 0, transform[1] ?? 0) || raw.height || 12;
      const styleObj = raw.fontName ? styles[raw.fontName] : undefined;
      const meta = detectPdfFontMetadata(raw.fontName, styleObj?.fontFamily, computedHeight);

      allFonts.add(meta.family);
      minSizePt = Math.min(minSizePt, meta.fontSizePt);
      maxSizePt = Math.max(maxSizePt, meta.fontSizePt);
      if (meta.bold) hasBold = true;
      if (meta.italic) hasItalic = true;
      const rounded = Math.round(meta.fontSizePt);
      sizeCounts.set(rounded, (sizeCounts.get(rounded) ?? 0) + str.trim().length);

      items.push({
        str,
        x: transform[4] ?? 0,
        y: transform[5] ?? 0,
        width: raw.width ?? str.length * (meta.fontSizePt * 0.5),
        height: meta.fontSizePt,
        fontName: raw.fontName,
        fontFamily: meta.family,
        fontSizePt: meta.fontSizePt,
        bold: meta.bold,
        italic: meta.italic,
      });
    }

    const tableRows = groupTextItemsToTable(items, 6);
    const { lines } = buildStyledPdfLines(items, viewport.width, 4.5);
    const editableBlocks = buildEditableTextBlocks(items, p, viewport.width, viewport.height);

    tablesByPage.push(tableRows);
    styledPages.push(lines);
    editableBlocksByPage.push(editableBlocks);
    pagesText.push(lines.map((l) => l.text).join('\n'));
  }

  let bodySizePt = 13;
  let maxWeight = -1;
  for (const [sz, w] of sizeCounts.entries()) {
    if (w > maxWeight) {
      maxWeight = w;
      bodySizePt = sz;
    }
  }

  return {
    pagesText,
    tablesByPage,
    styledPages,
    editableBlocksByPage,
    typography: {
      detectedFonts: Array.from(allFonts),
      minSizePt: Number.isFinite(minSizePt) ? minSizePt : 0,
      maxSizePt,
      bodySizePt,
      hasBold,
      hasItalic,
    },
  };
}

function rgbToHex(r: number, g: number, b: number): string {
  const clamp = (n: number) => Math.max(0, Math.min(255, Math.round(n)));
  return `#${[clamp(r), clamp(g), clamp(b)]
    .map((v) => v.toString(16).padStart(2, '0'))
    .join('')
    .toUpperCase()}`;
}

function median(values: number[]): number {
  if (values.length === 0) return 0;
  const sorted = [...values].sort((a, b) => a - b);
  return sorted[Math.floor(sorted.length / 2)];
}

/**
 * Samples the actual rendered PDF canvas pixels around and inside each extracted text block
 * to accurately detect its original foreground ink color (e.g. white on a colored banner)
 * and local background color (never guessing white on colored headers).
 */
export function sampleBlockColorsFromCanvas(
  canvas: HTMLCanvasElement,
  blocks: EditablePdfTextBlock[],
  pageWidthPt: number,
  pageHeightPt: number
): Record<string, { textColorHex: string; bgColorHex: string }> {
  const result: Record<string, { textColorHex: string; bgColorHex: string }> = {};
  if (blocks.length === 0 || canvas.width < 2 || canvas.height < 2) return result;

  const ctx = canvas.getContext('2d', { willReadFrequently: true });
  if (!ctx) return result;

  const scaleX = canvas.width / Math.max(1, pageWidthPt);
  const scaleY = canvas.height / Math.max(1, pageHeightPt);

  let imageData: ImageData;
  try {
    imageData = ctx.getImageData(0, 0, canvas.width, canvas.height);
  } catch {
    return result;
  }
  const data = imageData.data;
  const w = canvas.width;
  const h = canvas.height;

  const getPixel = (px: number, py: number) => {
    const cx = Math.max(0, Math.min(w - 1, px));
    const cy = Math.max(0, Math.min(h - 1, py));
    const idx = (cy * w + cx) * 4;
    return [data[idx], data[idx + 1], data[idx + 2]] as const;
  };

  for (const block of blocks) {
    const x0 = Math.max(0, Math.floor(block.x * scaleX));
    const x1 = Math.min(w - 1, Math.ceil((block.x + block.width) * scaleX));
    const y0 = Math.max(
      0,
      Math.floor((pageHeightPt - (block.y + block.height * 0.92)) * scaleY)
    );
    const y1 = Math.min(
      h - 1,
      Math.ceil((pageHeightPt - (block.y - block.height * 0.22)) * scaleY)
    );

    // 1. Sample perimeter pixels just outside the text box to determine local background color
    const bgR: number[] = [];
    const bgG: number[] = [];
    const bgB: number[] = [];
    const xStep = Math.max(1, Math.floor((x1 - x0) / 16));
    const topRing = Math.max(0, y0 - 3);
    const botRing = Math.min(h - 1, y1 + 3);
    for (let x = x0; x <= x1; x += xStep) {
      const [r1, g1, b1] = getPixel(x, topRing);
      const [r2, g2, b2] = getPixel(x, botRing);
      bgR.push(r1, r2);
      bgG.push(g1, g2);
      bgB.push(b1, b2);
    }
    const leftRing = Math.max(0, x0 - 3);
    const rightRing = Math.min(w - 1, x1 + 3);
    const midY = Math.round((y0 + y1) / 2);
    const [rl, gl, bl] = getPixel(leftRing, midY);
    const [rr, gr, br] = getPixel(rightRing, midY);
    bgR.push(rl, rr);
    bgG.push(gl, gr);
    bgB.push(bl, br);

    const medBgR = median(bgR);
    const medBgG = median(bgG);
    const medBgB = median(bgB);
    const bgColorHex = rgbToHex(medBgR, medBgG, medBgB);

    // 2. Sample highest-contrast ink pixels inside the box for real foreground text color
    const candidates: Array<{ dist: number; r: number; g: number; b: number }> = [];
    const scanStepX = Math.max(1, Math.floor((x1 - x0) / 60));
    const scanStepY = Math.max(1, Math.floor((y1 - y0) / 18));
    for (let py = y0; py <= y1; py += scanStepY) {
      for (let px = x0; px <= x1; px += scanStepX) {
        const [r, g, b] = getPixel(px, py);
        const dist = Math.hypot(r - medBgR, g - medBgG, b - medBgB);
        if (dist > 45) {
          candidates.push({ dist, r, g, b });
        }
      }
    }

    let textColorHex: string;
    if (candidates.length >= 3) {
      candidates.sort((a, b) => b.dist - a.dist);
      const core = candidates.slice(0, Math.max(3, Math.floor(candidates.length * 0.35)));
      textColorHex = rgbToHex(
        median(core.map((c) => c.r)),
        median(core.map((c) => c.g)),
        median(core.map((c) => c.b))
      );
    } else {
      const bgLum = 0.299 * medBgR + 0.587 * medBgG + 0.114 * medBgB;
      textColorHex = bgLum < 135 ? '#FFFFFF' : '#152B30';
    }

    result[block.id] = { textColorHex, bgColorHex };
  }

  return result;
}

export async function exportPdfPagesToImagesZip(
  pdfDoc: LoadedPdfDocument,
  pageNumbers: number[],
  format: 'png' | 'jpeg',
  scale: number,
  baseName: string
): Promise<Blob> {
  const zip = new JSZip();
  const mime = format === 'jpeg' ? 'image/jpeg' : 'image/png';
  const ext = format === 'jpeg' ? 'jpg' : 'png';

  for (const pageNum of pageNumbers) {
    const dataUrl = await renderPdfPageToDataUrl(pdfDoc, pageNum, mime, 0.92, scale);
    const base64 = dataUrl.split(',')[1] ?? '';
    zip.file(`${baseName}_trang_${String(pageNum).padStart(2, '0')}.${ext}`, base64, {
      base64: true,
    });
  }

  return zip.generateAsync({ type: 'blob' });
}

export type PdfToWordFormatMode = 'preserve' | 'nd30';

/**
 * Chuyển PDF sang Word (.docx):
 * - mode 'preserve': Giữ nguyên font chữ, cỡ chữ (pt), đậm, nghiêng và căn lề nhận diện từ PDF.
 * - mode 'nd30': Chuẩn hóa theo Nghị định 30/2020/NĐ-CP (Times New Roman, 14pt, A4, lề 30-20-20-20mm, đánh số trang ẩn trang 1).
 */
export async function exportExtractedPdfToDocx(
  title: string,
  pagesText: string[],
  styledPages?: StyledPdfLine[][],
  mode: PdfToWordFormatMode = 'preserve'
): Promise<Blob> {
  const useNd30 = mode === 'nd30';
  const children: Paragraph[] = [];
  const totalPages = Math.max(pagesText.length, styledPages?.length ?? 0);

  for (let pIdx = 0; pIdx < totalPages; pIdx++) {
    const styledLines = styledPages?.[pIdx];
    const fallbackLines = (pagesText[pIdx] ?? '')
      .split('\n')
      .map((t) => t.trim())
      .filter(Boolean);

    if (pIdx > 0) {
      children.push(
        new Paragraph({
          pageBreakBefore: true,
          spacing: { after: 0 },
          children: [],
        })
      );
    }

    if (styledLines && styledLines.length > 0) {
      for (const line of styledLines) {
        const align =
          line.alignment === 'center'
            ? AlignmentType.CENTER
            : line.alignment === 'right'
              ? AlignmentType.RIGHT
              : useNd30
                ? AlignmentType.BOTH
                : AlignmentType.LEFT;

        const outFont = useNd30 ? ND30_SPEC.fontFamily : line.fontFamily;
        const outSizePt = useNd30 ? (line.isHeading ? 14 : 14) : line.fontSizePt;

        children.push(
          new Paragraph({
            alignment: align,
            indent:
              useNd30 && align === AlignmentType.BOTH && !line.isHeading
                ? { firstLine: cmToTwips(ND30_SPEC.firstLineIndentCm) }
                : undefined,
            spacing: {
              after: useNd30 ? 120 : 80,
              line: useNd30 ? Math.round(240 * ND30_SPEC.lineSpacingMultiple) : 260,
            },
            children: [
              new TextRun({
                text: line.text,
                font: outFont,
                bold: line.bold,
                italics: line.italic,
                size: ptToHalfPt(outSizePt),
                color: '000000',
              }),
            ],
          })
        );
      }
    } else if (fallbackLines.length > 0) {
      for (const line of fallbackLines) {
        children.push(
          new Paragraph({
            alignment: useNd30 ? AlignmentType.BOTH : AlignmentType.LEFT,
            spacing: { after: 120 },
            children: [
              new TextRun({
                text: line,
                font: ND30_SPEC.fontFamily,
                size: ptToHalfPt(useNd30 ? 14 : 13),
                color: '000000',
              }),
            ],
          })
        );
      }
    } else {
      children.push(
        new Paragraph({
          children: [
            new TextRun({
              text: `(Trang ${pIdx + 1}: Không có lớp văn bản chọn được — có thể là trang ảnh scan)`,
              font: ND30_SPEC.fontFamily,
              italics: true,
              size: ptToHalfPt(12),
              color: '64748B',
            }),
          ],
        })
      );
    }
  }

  if (children.length === 0) {
    children.push(
      new Paragraph({
        children: [
          new TextRun({
            text: title,
            font: ND30_SPEC.fontFamily,
            bold: true,
            size: ptToHalfPt(14),
          }),
        ],
      })
    );
  }

  const doc = new Document({
    styles: {
      default: {
        document: {
          run: {
            font: ND30_SPEC.fontFamily,
            size: ptToHalfPt(useNd30 ? 14 : 13),
            color: '000000',
          },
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
            margin: useNd30
              ? {
                  top: mmToTwips(ND30_SPEC.marginsMm.top),
                  bottom: mmToTwips(ND30_SPEC.marginsMm.bottom),
                  left: mmToTwips(ND30_SPEC.marginsMm.left),
                  right: mmToTwips(ND30_SPEC.marginsMm.right),
                }
              : {
                  top: mmToTwips(20),
                  bottom: mmToTwips(20),
                  left: mmToTwips(25),
                  right: mmToTwips(20),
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
                    font: ND30_SPEC.fontFamily,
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

export function exportTablesToExcelBlob(tablesByPage: string[][][]): Blob {
  const workbook = XLSX.utils.book_new();
  let addedSheet = false;

  tablesByPage.forEach((rows, idx) => {
    const safeRows = rows.length > 0 ? rows : [['(Không có dữ liệu bảng ở trang này)']];
    const sheet = XLSX.utils.aoa_to_sheet(safeRows);
    const maxCols = Math.max(1, ...safeRows.map((r) => r.length));
    sheet['!cols'] = Array.from({ length: maxCols }, (_, colIdx) => {
      const len = Math.max(8, ...safeRows.map((r) => String(r[colIdx] ?? '').length));
      return { wch: Math.min(48, len + 3) };
    });
    XLSX.utils.book_append_sheet(workbook, sheet, `Trang_${idx + 1}`);
    addedSheet = true;
  });

  if (!addedSheet) {
    const emptySheet = XLSX.utils.aoa_to_sheet([['Không có dữ liệu']]);
    XLSX.utils.book_append_sheet(workbook, emptySheet, 'Du_lieu');
  }

  const out = XLSX.write(workbook, { bookType: 'xlsx', type: 'array' });
  return new Blob([out], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
}

function resolveAnnotationFontStack(family?: PdfAnnotationFontFamily): string {
  if (family === 'Arial') return 'Arial, Helvetica, sans-serif';
  if (family === 'Be Vietnam Pro') return '"Be Vietnam Pro", Arial, sans-serif';
  return ND30_SPEC.webFontStack;
}

function renderAnnotationToPngDataUrl(
  annotation: PdfTextAnnotation,
  pageWidthPt: number,
  pageHeightPt: number
): { dataUrl: string; widthPt: number; heightPt: number } {
  const scale = 3; // crisp 216+ DPI Vietnamese Unicode text stamp
  const fontPt = Math.max(8, Math.min(48, annotation.fontSize || 14));
  const lines = annotation.text.split('\n');
  const lineHeight = fontPt * 1.32;

  const boxW = Math.max(96, Math.round(annotation.boxWidthRatio * pageWidthPt));
  const minBoxH = Math.ceil(lines.length * lineHeight + 10);
  const boxH = Math.max(minBoxH, Math.round(annotation.boxHeightRatio * pageHeightPt));

  const canvas = document.createElement('canvas');
  canvas.width = boxW * scale;
  canvas.height = boxH * scale;
  const ctx = canvas.getContext('2d');
  if (!ctx) throw new Error('Không thể khởi tạo Canvas để tạo chữ trên PDF.');

  ctx.scale(scale, scale);

  if (annotation.whiteout) {
    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(0, 0, boxW, boxH);
  }

  const stylePrefix = `${annotation.italic ? 'italic ' : ''}${annotation.bold ? '700' : '400'}`;
  ctx.font = `${stylePrefix} ${fontPt}px ${resolveAnnotationFontStack(annotation.fontFamily)}`;
  ctx.fillStyle = annotation.color || '#000000';
  ctx.textBaseline = 'top';

  lines.forEach((line, idx) => {
    ctx.fillText(line, 4, 4 + idx * lineHeight, boxW - 8);
  });

  return {
    dataUrl: canvas.toDataURL('image/png'),
    widthPt: boxW,
    heightPt: boxH,
  };
}

/**
 * Applies Vietnamese-safe text overlays and whiteout replacements onto a PDF document.
 */
export async function applyAnnotationsToPdfBytes(
  sourceBytes: Uint8Array,
  annotations: PdfTextAnnotation[]
): Promise<Uint8Array> {
  const pdfDoc = await PDFDocument.load(sourceBytes);
  const pages = pdfDoc.getPages();

  for (const ann of annotations) {
    const page = pages[ann.pageNumber - 1];
    if (!page || !ann.text.trim()) continue;
    const { width, height } = page.getSize();
    const rendered = renderAnnotationToPngDataUrl(ann, width, height);
    const pngBytes = await fetch(rendered.dataUrl).then((r) => r.arrayBuffer());
    const embeddedPng = await pdfDoc.embedPng(pngBytes);

    const x = Math.max(0, Math.min(width - rendered.widthPt, ann.xRatio * width));
    const yTop = ann.yRatio * height;
    const yBottom = Math.max(0, height - yTop - rendered.heightPt);

    page.drawImage(embeddedPng, {
      x,
      y: yBottom,
      width: rendered.widthPt,
      height: rendered.heightPt,
    });
  }

  return pdfDoc.save();
}

/**
 * Compresses a PDF by rasterizing each page into an optimized JPEG stream at the target scale & quality.
 */
export async function compressPdfDocument(
  pdfDoc: LoadedPdfDocument,
  dpiScale: number,
  jpegQuality: number,
  onProgress?: (current: number, total: number) => void
): Promise<Uint8Array> {
  const outDoc = await PDFDocument.create();
  const total = pdfDoc.numPages;

  for (let p = 1; p <= total; p++) {
    onProgress?.(p, total);
    const srcPage = await pdfDoc.getPage(p);
    const baseViewport = srcPage.getViewport({ scale: 1.0 });
    const dataUrl = await renderPdfPageToDataUrl(
      pdfDoc,
      p,
      'image/jpeg',
      jpegQuality,
      dpiScale
    );
    const jpgBytes = await fetch(dataUrl).then((r) => r.arrayBuffer());
    const jpgImage = await outDoc.embedJpg(jpgBytes);

    const outPage = outDoc.addPage([baseViewport.width, baseViewport.height]);
    outPage.drawImage(jpgImage, {
      x: 0,
      y: 0,
      width: baseViewport.width,
      height: baseViewport.height,
    });
  }

  return outDoc.save({ useObjectStreams: true });
}
