import { PDFDocument } from 'pdf-lib';
import type {
  InvitationFrameId,
  InvitationImageElement,
  InvitationSideDesign,
  InvitationTextElement,
  PrintableCardDesign,
} from '../../types/office';
import {
  computeInvitationFontScale,
  getInvitationPaperDimensions,
} from './invitationEngine';

export function resolveBackgroundImageSrc(
  side: InvitationSideDesign,
  assetMap: Record<string, string>
): string | null {
  if (side.backgroundPresetId === 'custom' && side.customBackgroundUrl) {
    return side.customBackgroundUrl;
  }
  return assetMap[side.backgroundPresetId] ?? null;
}

function loadImage(src: string): Promise<HTMLImageElement> {
  return new Promise((resolve, reject) => {
    const img = new Image();
    img.crossOrigin = 'anonymous';
    img.onload = () => resolve(img);
    img.onerror = (err) => reject(err);
    img.src = src;
  });
}

function drawRoundedRectPath(
  ctx: CanvasRenderingContext2D,
  x: number,
  y: number,
  w: number,
  h: number,
  r: number
): void {
  const radius = Math.max(0, Math.min(r, w / 2, h / 2));
  ctx.beginPath();
  ctx.moveTo(x + radius, y);
  ctx.lineTo(x + w - radius, y);
  ctx.quadraticCurveTo(x + w, y, x + w, y + radius);
  ctx.lineTo(x + w, y + h - radius);
  ctx.quadraticCurveTo(x + w, y + h, x + w - radius, y + h);
  ctx.lineTo(x + radius, y + h);
  ctx.quadraticCurveTo(x, y + h, x, y + h - radius);
  ctx.lineTo(x, y + radius);
  ctx.quadraticCurveTo(x, y, x + radius, y);
  ctx.closePath();
}

function drawCoverImage(
  ctx: CanvasRenderingContext2D,
  img: HTMLImageElement,
  dx: number,
  dy: number,
  dw: number,
  dh: number
): void {
  const imgRatio = img.naturalWidth / Math.max(1, img.naturalHeight);
  const boxRatio = dw / Math.max(1, dh);
  let sx = 0;
  let sy = 0;
  let sw = img.naturalWidth;
  let sh = img.naturalHeight;

  if (imgRatio > boxRatio) {
    sw = img.naturalHeight * boxRatio;
    sx = (img.naturalWidth - sw) / 2;
  } else {
    sh = img.naturalWidth / boxRatio;
    sy = (img.naturalHeight - sh) / 2;
  }
  ctx.drawImage(img, sx, sy, sw, sh, dx, dy, dw, dh);
}

function drawContainImage(
  ctx: CanvasRenderingContext2D,
  img: HTMLImageElement,
  dx: number,
  dy: number,
  dw: number,
  dh: number
): void {
  const imgRatio = img.naturalWidth / Math.max(1, img.naturalHeight);
  const boxRatio = dw / Math.max(1, dh);
  let tw = dw;
  let th = dh;
  if (imgRatio > boxRatio) {
    th = dw / imgRatio;
  } else {
    tw = dh * imgRatio;
  }
  const tx = dx + (dw - tw) / 2;
  const ty = dy + (dh - th) / 2;
  ctx.drawImage(img, tx, ty, tw, th);
}

function drawInvitationFrameOnCanvas(
  ctx: CanvasRenderingContext2D,
  frameId: InvitationFrameId,
  color: string,
  w: number,
  h: number
): void {
  if (frameId === 'none') return;
  const m = Math.min(w, h) * 0.042;
  const strokeThin = Math.max(1.5, Math.min(w, h) * 0.0028);
  const strokeThick = Math.max(3, Math.min(w, h) * 0.0062);

  ctx.save();
  ctx.strokeStyle = color;
  ctx.fillStyle = color;

  if (frameId === 'classic-double') {
    ctx.lineWidth = strokeThick;
    ctx.strokeRect(m, m, w - m * 2, h - m * 2);
    ctx.lineWidth = strokeThin;
    const m2 = m + strokeThick * 2.1;
    ctx.strokeRect(m2, m2, w - m2 * 2, h - m2 * 2);
  } else if (frameId === 'modern-minimal') {
    ctx.lineWidth = strokeThin * 1.4;
    ctx.strokeRect(m, m, w - m * 2, h - m * 2);
    const tick = Math.min(w, h) * 0.055;
    ctx.lineWidth = strokeThick * 1.1;
    // Top-left & bottom-right L accents
    ctx.beginPath();
    ctx.moveTo(m, m + tick);
    ctx.lineTo(m, m);
    ctx.lineTo(m + tick, m);
    ctx.moveTo(w - m - tick, h - m);
    ctx.lineTo(w - m, h - m);
    ctx.lineTo(w - m, h - m - tick);
    ctx.stroke();
  } else if (frameId === 'trong-dong-corner') {
    ctx.lineWidth = strokeThick * 0.9;
    ctx.strokeRect(m, m, w - m * 2, h - m * 2);
    const m2 = m + strokeThick * 2.4;
    ctx.lineWidth = strokeThin;
    ctx.setLineDash([strokeThick * 2, strokeThick * 1.2]);
    ctx.strokeRect(m2, m2, w - m2 * 2, h - m2 * 2);
    ctx.setLineDash([]);
    const cs = Math.min(w, h) * 0.065;
    const corners: Array<[number, number, number, number]> = [
      [m, m, 1, 1],
      [w - m, m, -1, 1],
      [m, h - m, 1, -1],
      [w - m, h - m, -1, -1],
    ];
    ctx.lineWidth = strokeThick * 0.8;
    for (const [cx, cy, sx, sy] of corners) {
      ctx.beginPath();
      ctx.moveTo(cx + sx * cs, cy);
      ctx.lineTo(cx, cy);
      ctx.lineTo(cx, cy + sy * cs);
      ctx.moveTo(cx + sx * cs * 0.6, cy + sy * cs * 0.25);
      ctx.lineTo(cx + sx * cs * 0.25, cy + sy * cs * 0.25);
      ctx.lineTo(cx + sx * cs * 0.25, cy + sy * cs * 0.6);
      ctx.stroke();
    }
  } else if (frameId === 'royal-ornate') {
    ctx.lineWidth = strokeThick;
    ctx.strokeRect(m, m, w - m * 2, h - m * 2);
    const m2 = m + strokeThick * 2.3;
    ctx.lineWidth = strokeThin;
    ctx.strokeRect(m2, m2, w - m2 * 2, h - m2 * 2);
    const r = Math.min(w, h) * 0.036;
    const pts: Array<[number, number]> = [
      [m2, m2],
      [w - m2, m2],
      [m2, h - m2],
      [w - m2, h - m2],
    ];
    for (const [px, py] of pts) {
      ctx.beginPath();
      ctx.arc(px, py, r * 0.45, 0, Math.PI * 2);
      ctx.stroke();
      ctx.beginPath();
      ctx.arc(px, py, r * 0.2, 0, Math.PI * 2);
      ctx.fill();
    }
  } else if (frameId === 'festive-gold') {
    const cut = Math.min(w, h) * 0.045;
    const drawOctagon = (pad: number, lw: number) => {
      ctx.lineWidth = lw;
      ctx.beginPath();
      ctx.moveTo(pad + cut, pad);
      ctx.lineTo(w - pad - cut, pad);
      ctx.lineTo(w - pad, pad + cut);
      ctx.lineTo(w - pad, h - pad - cut);
      ctx.lineTo(w - pad - cut, h - pad);
      ctx.lineTo(pad + cut, h - pad);
      ctx.lineTo(pad, h - pad - cut);
      ctx.lineTo(pad, pad + cut);
      ctx.closePath();
      ctx.stroke();
    };
    drawOctagon(m, strokeThick * 0.9);
    drawOctagon(m + strokeThick * 2.2, strokeThin);
  }

  ctx.restore();
}

function wrapParagraphLines(
  ctx: CanvasRenderingContext2D,
  paragraph: string,
  maxWidth: number
): string[] {
  if (!paragraph) return [''];
  const words = paragraph.split(' ');
  const lines: string[] = [];
  let current = '';

  for (const word of words) {
    const candidate = current ? `${current} ${word}` : word;
    if (ctx.measureText(candidate).width <= maxWidth || !current) {
      current = candidate;
    } else {
      lines.push(current);
      current = word;
    }
  }
  if (current) lines.push(current);
  return lines;
}

function drawTextElementOnCanvas(
  ctx: CanvasRenderingContext2D,
  el: InvitationTextElement,
  w: number,
  h: number
): void {
  const bx = (el.x / 100) * w;
  const by = (el.y / 100) * h;
  const bw = (el.width / 100) * w;
  const bh = (el.height / 100) * h;
  const scaleFactor = computeInvitationFontScale(w, h);
  const fontSizePx = Math.max(8, el.fontSize * scaleFactor);
  const padX = 6 * scaleFactor;
  const padY = 4 * scaleFactor;

  ctx.save();
  ctx.globalAlpha = el.opacity;
  if (el.rotation !== 0) {
    ctx.translate(bx + bw / 2, by + bh / 2);
    ctx.rotate((el.rotation * Math.PI) / 180);
    ctx.translate(-(bx + bw / 2), -(by + bh / 2));
  }

  if (el.backgroundColor && el.backgroundColor !== 'transparent') {
    ctx.fillStyle = el.backgroundColor;
    drawRoundedRectPath(ctx, bx, by, bw, bh, (el.borderRadius ?? 6) * scaleFactor);
    ctx.fill();
  }

  const fontStyleStr = el.fontStyle === 'italic' ? 'italic' : 'normal';
  const fontWeightStr = el.fontWeight === 'bold' ? '700' : '400';
  ctx.font = `${fontStyleStr} ${fontWeightStr} ${fontSizePx}px "${el.fontFamily}", sans-serif`;
  ctx.fillStyle = el.color;
  ctx.textBaseline = 'top';
  ctx.textAlign = el.textAlign;

  const usableW = Math.max(20, bw - padX * 2);
  const paragraphs = el.text.split('\n');
  const lines: string[] = [];
  for (const p of paragraphs) {
    lines.push(...wrapParagraphLines(ctx, p, usableW));
  }

  const lineH = fontSizePx * el.lineHeight;
  let anchorX = bx + padX;
  if (el.textAlign === 'center') anchorX = bx + bw / 2;
  if (el.textAlign === 'right') anchorX = bx + bw - padX;

  let cursorY = by + padY;
  for (const line of lines) {
    ctx.fillText(line, anchorX, cursorY);
    if (el.textDecoration === 'underline' && line.trim()) {
      const m = ctx.measureText(line);
      let ux = anchorX;
      if (el.textAlign === 'center') ux = anchorX - m.width / 2;
      if (el.textAlign === 'right') ux = anchorX - m.width;
      ctx.fillRect(ux, cursorY + fontSizePx * 1.05, m.width, Math.max(1, fontSizePx * 0.06));
    }
    cursorY += lineH;
  }

  ctx.restore();
}

async function drawImageElementOnCanvas(
  ctx: CanvasRenderingContext2D,
  el: InvitationImageElement,
  w: number,
  h: number
): Promise<void> {
  const bx = (el.x / 100) * w;
  const by = (el.y / 100) * h;
  const bw = (el.width / 100) * w;
  const bh = (el.height / 100) * h;

  try {
    const loaded = await loadImage(el.src);
    ctx.save();
    ctx.globalAlpha = el.opacity;
    if (el.rotation !== 0) {
      ctx.translate(bx + bw / 2, by + bh / 2);
      ctx.rotate((el.rotation * Math.PI) / 180);
      ctx.translate(-(bx + bw / 2), -(by + bh / 2));
    }
    if (el.borderRadius > 0) {
      const rPx = (el.borderRadius / 100) * Math.min(bw, bh);
      drawRoundedRectPath(ctx, bx, by, bw, bh, rPx);
      ctx.clip();
    }
    if (el.objectFit === 'cover') {
      drawCoverImage(ctx, loaded, bx, by, bw, bh);
    } else {
      drawContainImage(ctx, loaded, bx, by, bw, bh);
    }
    ctx.restore();
  } catch {
    // Skip broken image gracefully
  }
}

export async function renderInvitationSideToDataUrl(
  side: InvitationSideDesign,
  widthPx: number,
  heightPx: number,
  assetMap: Record<string, string>
): Promise<string> {
  if (typeof document !== 'undefined' && 'fonts' in document) {
    try {
      await document.fonts.ready;
    } catch {
      // Ignore font loading errors
    }
  }

  const canvas = document.createElement('canvas');
  canvas.width = widthPx;
  canvas.height = heightPx;
  const ctx = canvas.getContext('2d');
  if (!ctx) throw new Error('Không thể khởi tạo canvas xuất thiệp');

  // 1. Base color / paper gradient
  ctx.fillStyle = side.backgroundColor || '#FFFFFF';
  ctx.fillRect(0, 0, widthPx, heightPx);

  const presetId = side.backgroundPresetId;
  if (presetId === 'bg-festive-red') {
    const grad = ctx.createLinearGradient(0, 0, widthPx, heightPx);
    grad.addColorStop(0, '#8F1B22');
    grad.addColorStop(0.55, '#6A1016');
    grad.addColorStop(1, '#4F0A10');
    ctx.fillStyle = grad;
    ctx.fillRect(0, 0, widthPx, heightPx);
  } else if (presetId === 'bg-ivory-cream' || presetId === 'cert-bg-parchment') {
    const grad = ctx.createLinearGradient(0, 0, 0, heightPx);
    grad.addColorStop(0, '#FDFBF4');
    grad.addColorStop(1, '#F5ECD8');
    ctx.fillStyle = grad;
    ctx.fillRect(0, 0, widthPx, heightPx);
  } else if (presetId === 'bg-teal-clean') {
    const grad = ctx.createLinearGradient(0, 0, widthPx, heightPx);
    grad.addColorStop(0, '#FFFFFF');
    grad.addColorStop(1, '#E7F4F2');
    ctx.fillStyle = grad;
    ctx.fillRect(0, 0, widthPx, heightPx);
  } else if (presetId === 'bg-champagne-gold') {
    const grad = ctx.createLinearGradient(0, 0, widthPx, heightPx);
    grad.addColorStop(0, '#FFFDF8');
    grad.addColorStop(1, '#F5E6C8');
    ctx.fillStyle = grad;
    ctx.fillRect(0, 0, widthPx, heightPx);
  } else if (presetId === 'cert-bg-royal-navy') {
    const grad = ctx.createLinearGradient(0, 0, widthPx, heightPx);
    grad.addColorStop(0, '#132645');
    grad.addColorStop(0.55, '#0D1C34');
    grad.addColorStop(1, '#091426');
    ctx.fillStyle = grad;
    ctx.fillRect(0, 0, widthPx, heightPx);
  } else if (presetId === 'cert-bg-emerald-classic') {
    const grad = ctx.createLinearGradient(0, 0, widthPx, heightPx);
    grad.addColorStop(0, '#F5FAF6');
    grad.addColorStop(1, '#E5F2EA');
    ctx.fillStyle = grad;
    ctx.fillRect(0, 0, widthPx, heightPx);
  }

  // 2. Background image (supports custom dragged/resized backgroundTransform)
  const bgSrc = resolveBackgroundImageSrc(side, assetMap);
  if (bgSrc) {
    try {
      const bgImg = await loadImage(bgSrc);
      ctx.save();
      ctx.globalAlpha = side.backgroundOpacity;
      const bgBox = side.backgroundTransform;
      const dx = bgBox ? (bgBox.x / 100) * widthPx : 0;
      const dy = bgBox ? (bgBox.y / 100) * heightPx : 0;
      const dw = bgBox ? (bgBox.width / 100) * widthPx : widthPx;
      const dh = bgBox ? (bgBox.height / 100) * heightPx : heightPx;
      const fit = bgBox?.objectFit ?? 'cover';

      if (fit === 'fill') {
        ctx.drawImage(bgImg, dx, dy, dw, dh);
      } else if (fit === 'contain') {
        drawContainImage(ctx, bgImg, dx, dy, dw, dh);
      } else {
        drawCoverImage(ctx, bgImg, dx, dy, dw, dh);
      }
      ctx.restore();
    } catch {
      // Fallback gracefully to base color
    }
  }

  // 3. Soft contrast overlay
  if (side.overlayOpacity > 0) {
    ctx.save();
    ctx.globalAlpha = side.overlayOpacity;
    ctx.fillStyle = side.overlayColor || '#FFFFFF';
    ctx.fillRect(0, 0, widthPx, heightPx);
    ctx.restore();
  }

  // 4. Decorative Frame
  drawInvitationFrameOnCanvas(ctx, side.frameId, side.frameColor, widthPx, heightPx);

  // 5. Elements in zIndex order
  const sorted = [...side.elements].sort((a, b) => a.zIndex - b.zIndex);
  for (const el of sorted) {
    if (el.type === 'image') {
      await drawImageElementOnCanvas(ctx, el, widthPx, heightPx);
    } else {
      drawTextElementOnCanvas(ctx, el, widthPx, heightPx);
    }
  }

  return canvas.toDataURL('image/png', 1);
}

export async function exportInvitationToPngPages(
  design: PrintableCardDesign,
  assetMap: Record<string, string>,
  maxEdgePx = 1800
): Promise<Array<{ label: string; dataUrl: string }>> {
  const dims = getInvitationPaperDimensions(design.paperSize, design.orientation);
  const scale = Math.min(1, maxEdgePx / Math.max(dims.exportWidthPx300, dims.exportHeightPx300));
  const w = Math.max(600, Math.round(dims.exportWidthPx300 * scale));
  const h = Math.max(600, Math.round(dims.exportHeightPx300 * scale));

  const frontUrl = await renderInvitationSideToDataUrl(design.front, w, h, assetMap);
  const pages = [{ label: 'mat-truoc', dataUrl: frontUrl }];

  if (design.sideMode === 'double') {
    const backUrl = await renderInvitationSideToDataUrl(design.back, w, h, assetMap);
    pages.push({ label: 'mat-sau', dataUrl: backUrl });
  }

  return pages;
}

function dataUrlToBytes(dataUrl: string): Uint8Array {
  const base64 = dataUrl.split(',')[1] ?? '';
  const binary = atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes;
}

export async function buildInvitationPdfBytes(
  design: PrintableCardDesign,
  pngDataUrls: string[]
): Promise<Uint8Array> {
  const dims = getInvitationPaperDimensions(design.paperSize, design.orientation);
  const mmToPt = 72 / 25.4;
  const pageW = dims.widthMm * mmToPt;
  const pageH = dims.heightMm * mmToPt;

  const pdfDoc = await PDFDocument.create();
  pdfDoc.setTitle(design.title || 'Ấn phẩm Office THNS52');
  pdfDoc.setCreator('Office THNS52');

  for (const dataUrl of pngDataUrls) {
    const pngBytes = dataUrlToBytes(dataUrl);
    const embedded = await pdfDoc.embedPng(pngBytes);
    const page = pdfDoc.addPage([pageW, pageH]);
    page.drawImage(embedded, { x: 0, y: 0, width: pageW, height: pageH });
  }

  return pdfDoc.save();
}

export function buildInvitationPrintHtml(
  design: PrintableCardDesign,
  pngDataUrls: string[]
): string {
  const dims = getInvitationPaperDimensions(design.paperSize, design.orientation);
  const pagesHtml = pngDataUrls
    .map(
      (url, idx) => `
      <div style="
        width: ${dims.widthMm}mm;
        height: ${dims.heightMm}mm;
        margin: 0;
        padding: 0;
        overflow: hidden;
        background: #ffffff;
        page-break-after: ${idx < pngDataUrls.length - 1 ? 'always' : 'auto'};
        break-after: ${idx < pngDataUrls.length - 1 ? 'page' : 'auto'};
      ">
        <img src="${url}" alt="Thiệp mời trang ${idx + 1}" style="width: 100%; height: 100%; object-fit: fill; display: block;" />
      </div>
    `
    )
    .join('');

  return `
    <style>
      @page {
        size: ${dims.widthMm}mm ${dims.heightMm}mm;
        margin: 0;
      }
    </style>
    ${pagesHtml}
  `;
}
