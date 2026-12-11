import { PDFDocument, rgb, StandardFonts, degrees, type PDFImage } from 'pdf-lib';
import { isComboPhotoSize } from '../../lib/constants';
import { mmToPoints } from '../../lib/photoGeometry';
import type { PrintAdapter, PrintAdapterResult, PrintJobPayload } from './printAdapter';

function dataUrlToUint8Array(dataUrl: string): { bytes: Uint8Array; isPng: boolean } {
  const isPng = dataUrl.startsWith('data:image/png');
  const base64 = dataUrl.split(',')[1] ?? '';
  const binary = atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return { bytes, isPng };
}

async function rotateImageDataUrl90(dataUrl: string): Promise<string> {
  const img = new Image();
  img.src = dataUrl;
  await new Promise<void>((resolve, reject) => {
    img.onload = () => resolve();
    img.onerror = () => reject(new Error('Không thể xoay ảnh cho bố cục in.'));
  });
  const canvas = document.createElement('canvas');
  canvas.width = img.naturalHeight;
  canvas.height = img.naturalWidth;
  const ctx = canvas.getContext('2d');
  if (!ctx) throw new Error('Không thể khởi tạo canvas.');
  ctx.translate(canvas.width / 2, canvas.height / 2);
  ctx.rotate(Math.PI / 2);
  ctx.drawImage(img, -img.naturalWidth / 2, -img.naturalHeight / 2);
  return canvas.toDataURL('image/jpeg', 0.96);
}

/**
 * Generates an exact-mm PDF using pdf-lib with zero automatic scaling, headers, or watermarks.
 */
export async function generatePrintPdfBytes(job: PrintJobPayload): Promise<Uint8Array> {
  const { layoutResult, layout, photoDataUrl, photoDataUrls } = job;
  if (!layoutResult.fits || layoutResult.pages.length === 0) {
    throw new Error(
      layoutResult.errorMessage || 'Bố cục hiện tại không vừa vùng in an toàn của khổ giấy.'
    );
  }

  const pdfDoc = await PDFDocument.create();
  const embeddedCache = new Map<string, PDFImage>();

  const getEmbeddedImageForSlot = async (
    sizeLabel: string | undefined,
    rotated90: boolean
  ): Promise<PDFImage> => {
    const cacheKey = `${sizeLabel ?? 'default'}:${rotated90 ? 'rot90' : 'upright'}`;
    const cached = embeddedCache.get(cacheKey);
    if (cached) return cached;

    const baseDataUrl = (sizeLabel && photoDataUrls?.[sizeLabel]) || photoDataUrl;
    const activeDataUrl = rotated90 ? await rotateImageDataUrl90(baseDataUrl) : baseDataUrl;
    const { bytes, isPng } = dataUrlToUint8Array(activeDataUrl);
    const embedded = isPng ? await pdfDoc.embedPng(bytes) : await pdfDoc.embedJpg(bytes);
    embeddedCache.set(cacheKey, embedded);
    return embedded;
  };

  const pageWidthPt = mmToPoints(layoutResult.paperWidthMm);
  const pageHeightPt = mmToPoints(layoutResult.paperHeightMm);

  for (const pageModel of layoutResult.pages) {
    const page = pdfDoc.addPage([pageWidthPt, pageHeightPt]);

    for (const placed of pageModel.photos) {
      const xPt = mmToPoints(placed.xMm);
      const wPt = mmToPoints(placed.widthMm);
      const hPt = mmToPoints(placed.heightMm);
      // PDF coordinate origin is bottom-left
      const yPt = pageHeightPt - mmToPoints(placed.yMm) - hPt;
      const embeddedImage = await getEmbeddedImageForSlot(placed.sizeLabel, placed.rotated90);

      page.drawImage(embeddedImage, {
        x: xPt,
        y: yPt,
        width: wPt,
        height: hPt,
      });

      if (layout.showCutMarks) {
        const markLen = mmToPoints(2.2);
        const strokeColor = rgb(0.45, 0.5, 0.52);
        const thickness = 0.45;

        // Top-left corner marks
        page.drawLine({
          start: { x: xPt - markLen, y: yPt + hPt },
          end: { x: xPt, y: yPt + hPt },
          thickness,
          color: strokeColor,
        });
        page.drawLine({
          start: { x: xPt, y: yPt + hPt },
          end: { x: xPt, y: yPt + hPt + markLen },
          thickness,
          color: strokeColor,
        });

        // Top-right corner marks
        page.drawLine({
          start: { x: xPt + wPt, y: yPt + hPt },
          end: { x: xPt + wPt + markLen, y: yPt + hPt },
          thickness,
          color: strokeColor,
        });
        page.drawLine({
          start: { x: xPt + wPt, y: yPt + hPt },
          end: { x: xPt + wPt, y: yPt + hPt + markLen },
          thickness,
          color: strokeColor,
        });

        // Bottom-left corner marks
        page.drawLine({
          start: { x: xPt - markLen, y: yPt },
          end: { x: xPt, y: yPt },
          thickness,
          color: strokeColor,
        });
        page.drawLine({
          start: { x: xPt, y: yPt - markLen },
          end: { x: xPt, y: yPt },
          thickness,
          color: strokeColor,
        });

        // Bottom-right corner marks
        page.drawLine({
          start: { x: xPt + wPt, y: yPt },
          end: { x: xPt + wPt + markLen, y: yPt },
          thickness,
          color: strokeColor,
        });
        page.drawLine({
          start: { x: xPt + wPt, y: yPt - markLen },
          end: { x: xPt + wPt, y: yPt },
          thickness,
          color: strokeColor,
        });
      }
    }
  }

  return await pdfDoc.save();
}

/**
 * Generates an exact 1:1 Print Calibration PDF with a 100mm ruler, 30x40mm square, and 5mm margin ticks.
 */
export async function generateCalibrationPdfBytes(paperId: 'A6' | 'A5' | 'A4' = 'A6'): Promise<Uint8Array> {
  const dims =
    paperId === 'A4'
      ? { w: 210, h: 297 }
      : paperId === 'A5'
        ? { w: 148, h: 210 }
        : { w: 105, h: 148 };

  const pdfDoc = await PDFDocument.create();
  const font = await pdfDoc.embedFont(StandardFonts.Helvetica);
  const wPt = mmToPoints(dims.w);
  const hPt = mmToPoints(dims.h);
  const page = pdfDoc.addPage([wPt, hPt]);

  const black = rgb(0.1, 0.15, 0.18);
  const teal = rgb(0, 0.62, 0.56);

  // 5mm safe margin dashed-like border ticks
  const mPt = mmToPoints(5);
  page.drawRectangle({
    x: mPt,
    y: mPt,
    width: wPt - mPt * 2,
    height: hPt - mPt * 2,
    borderColor: rgb(0.75, 0.82, 0.82),
    borderWidth: 0.6,
  });

  // Title
  page.drawText(`CALIBRATION ${paperId} (${dims.w}x${dims.h} mm)`, {
    x: mmToPoints(10),
    y: hPt - mmToPoints(14),
    size: 9,
    font,
    color: black,
  });

  // Horizontal 100mm ruler (or 85mm if A6? Wait: A6 width is 105mm, 100mm fits cleanly from x=2.5mm to x=102.5mm, OR draw vertically along 148mm height AND horizontally!)
  // Drawing 100mm ruler horizontally centered (x = (dims.w - 100)/2) fits on A6 (2.5mm..102.5mm) and A5/A4 cleanly!
  const rulerStartX = mmToPoints((dims.w - 100) / 2);
  const rulerY = hPt - mmToPoints(30);
  page.drawLine({
    start: { x: rulerStartX, y: rulerY },
    end: { x: rulerStartX + mmToPoints(100), y: rulerY },
    thickness: 1,
    color: black,
  });
  for (let mm = 0; mm <= 100; mm += 5) {
    const tickH = mm % 10 === 0 ? mmToPoints(3.5) : mmToPoints(2);
    const tx = rulerStartX + mmToPoints(mm);
    page.drawLine({
      start: { x: tx, y: rulerY },
      end: { x: tx, y: rulerY + tickH },
      thickness: mm % 10 === 0 ? 0.9 : 0.5,
      color: black,
    });
    if (mm % 20 === 0) {
      page.drawText(`${mm}`, {
        x: tx - 3,
        y: rulerY + mmToPoints(4.5),
        size: 6.5,
        font,
        color: black,
      });
    }
  }
  page.drawText('100 mm Ruler (Horizontal)', {
    x: rulerStartX,
    y: rulerY - mmToPoints(5),
    size: 7.5,
    font,
    color: black,
  });

  // 30 x 40 mm reference rectangle centered horizontally
  const boxW = mmToPoints(30);
  const boxH = mmToPoints(40);
  const boxX = (wPt - boxW) / 2;
  const boxY = mmToPoints(24);
  page.drawRectangle({
    x: boxX,
    y: boxY,
    width: boxW,
    height: boxH,
    borderColor: teal,
    borderWidth: 1.2,
  });
  page.drawText('30 x 40 mm', {
    x: boxX + mmToPoints(5),
    y: boxY + boxH / 2 - 3,
    size: 8.5,
    font,
    color: teal,
  });

  // Vertical 100mm reference bar on right side for Y-axis check
  const vX = wPt - mmToPoints(14);
  const vY = mmToPoints(18);
  page.drawLine({
    start: { x: vX, y: vY },
    end: { x: vX, y: vY + mmToPoints(100) },
    thickness: 0.9,
    color: black,
  });
  for (let mm = 0; mm <= 100; mm += 10) {
    const ty = vY + mmToPoints(mm);
    page.drawLine({
      start: { x: vX - mmToPoints(2.5), y: ty },
      end: { x: vX, y: ty },
      thickness: 0.7,
      color: black,
    });
  }
  page.drawText('100 mm (V)', {
    x: vX - mmToPoints(3),
    y: vY + mmToPoints(102),
    size: 6.5,
    font,
    color: black,
    rotate: degrees(0),
  });

  return await pdfDoc.save();
}

export class PdfExportAdapter implements PrintAdapter {
  readonly id = 'pdf-export';
  readonly name = 'Xuất PDF chuẩn mm';

  isAvailable(): boolean {
    return typeof Blob !== 'undefined' && typeof URL !== 'undefined';
  }

  async execute(job: PrintJobPayload): Promise<PrintAdapterResult> {
    try {
      const pdfBytes = await generatePrintPdfBytes(job);
      const blob = new Blob([pdfBytes as unknown as BlobPart], { type: 'application/pdf' });
      const blobUrl = URL.createObjectURL(blob);
      const safeName = job.projectName.replace(/[^a-zA-Z0-9_-]+/g, '_') || 'anh_the';
      const sizeSlug = isComboPhotoSize(job.photoSize)
        ? 'bo_anh_the_3x4_4x6'
        : `${job.photoSize.widthMm}x${job.photoSize.heightMm}mm`;
      const fileName = `${safeName}_${job.layout.paperId}_${sizeSlug}.pdf`;

      const anchor = document.createElement('a');
      anchor.href = blobUrl;
      anchor.download = fileName;
      document.body.appendChild(anchor);
      anchor.click();
      document.body.removeChild(anchor);

      return {
        status: 'exported',
        fileName,
        blobUrl,
        message: `Đã tạo tệp PDF (${job.layoutResult.totalPages} trang khổ ${job.layout.paperId}).`,
      };
    } catch (err) {
      throw new Error(
        err instanceof Error
          ? err.message
          : 'Không thể tạo tệp PDF. Vui lòng thử lại hoặc giảm số lượng ảnh.'
      );
    }
  }
}
