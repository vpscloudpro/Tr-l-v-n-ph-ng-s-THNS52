import { decontaminateEdgeColors, refineAlphaMask } from './backgroundMatting';
import { applyBeautyMakeupToPixels } from './beautyMakeup';
import { computeOutfitDrawRect, loadOutfitOverlayImage } from './outfitOverlays';
import { computeCoverCropRect, getFlipScale, mmToPixels } from './photoGeometry';
import { detectFaceMakeupLandmarks } from '../features/face-detection/faceDetector';
import type {
  BeautySettings,
  FaceMakeupLandmarks,
  LightingAdjustments,
  PhotoEditState,
  PhotoSize,
  SourceImage,
} from '../types/photobooth';

const makeupLandmarkCache = new Map<string, FaceMakeupLandmarks | null>();

function buildMakeupCacheKey(
  sourceId: string,
  editState: PhotoEditState,
  photoSize: PhotoSize
): string {
  const { crop, useAiOutfitResult, outfit } = editState;
  const srcVariant =
    useAiOutfitResult && outfit.appliedImageDataUrl ? `ai:${outfit.appliedAt ?? 1}` : 'orig';
  return [
    sourceId,
    srcVariant,
    `${photoSize.widthMm}x${photoSize.heightMm}`,
    crop.zoom.toFixed(3),
    crop.rotationDeg.toFixed(2),
    crop.flipHorizontal ? 'fh1' : 'fh0',
    crop.flipVertical ? 'fv1' : 'fv0',
    crop.panX.toFixed(3),
    crop.panY.toFixed(3),
  ].join('|');
}

async function getCachedMakeupLandmarks(
  cacheKey: string,
  canvas: HTMLCanvasElement
): Promise<FaceMakeupLandmarks | null> {
  if (makeupLandmarkCache.has(cacheKey)) {
    return makeupLandmarkCache.get(cacheKey) ?? null;
  }
  const landmarks = await detectFaceMakeupLandmarks(canvas);
  if (makeupLandmarkCache.size >= 16) {
    const oldestKey = makeupLandmarkCache.keys().next().value;
    if (oldestKey !== undefined) {
      makeupLandmarkCache.delete(oldestKey);
    }
  }
  makeupLandmarkCache.set(cacheKey, landmarks);
  return landmarks;
}

export function loadHtmlImage(src: string): Promise<HTMLImageElement> {
  return new Promise((resolve, reject) => {
    const img = new Image();
    img.crossOrigin = 'anonymous';
    img.onload = () => resolve(img);
    img.onerror = () => reject(new Error('Không thể giải mã tệp ảnh. Ảnh có thể bị hỏng hoặc sai định dạng.'));
    img.src = src;
  });
}

export async function fileToSourceImage(
  file: File,
  sourceType: 'camera' | 'upload'
): Promise<SourceImage> {
  if (!file.type.startsWith('image/')) {
    throw new Error('Tệp đã chọn không phải là ảnh hợp lệ (PNG, JPEG, WebP).');
  }
  if (file.size === 0) {
    throw new Error('Tệp ảnh rỗng hoặc bị hỏng.');
  }

  const dataUrl = await new Promise<string>((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => {
      if (typeof reader.result === 'string') {
        resolve(reader.result);
      } else {
        reject(new Error('Không thể đọc dữ liệu ảnh.'));
      }
    };
    reader.onerror = () => reject(new Error('Lỗi đọc tệp ảnh từ thiết bị.'));
    reader.readAsDataURL(file);
  });

  const img = await loadHtmlImage(dataUrl);
  if (img.naturalWidth < 100 || img.naturalHeight < 100) {
    throw new Error('Kích thước ảnh quá nhỏ (tối thiểu 100×100 px). Vui lòng chọn ảnh rõ nét hơn.');
  }

  // Cap stored source to max 2400px on longest edge to keep mobile RAM & IndexedDB safe while preserving >300 DPI for ID photos
  const maxDim = 2400;
  let finalDataUrl = dataUrl;
  let finalW = img.naturalWidth;
  let finalH = img.naturalHeight;

  if (Math.max(finalW, finalH) > maxDim) {
    const scale = maxDim / Math.max(finalW, finalH);
    finalW = Math.round(finalW * scale);
    finalH = Math.round(finalH * scale);
    const canvas = document.createElement('canvas');
    canvas.width = finalW;
    canvas.height = finalH;
    const ctx = canvas.getContext('2d');
    if (ctx) {
      ctx.imageSmoothingEnabled = true;
      ctx.imageSmoothingQuality = 'high';
      ctx.drawImage(img, 0, 0, finalW, finalH);
      finalDataUrl = canvas.toDataURL('image/jpeg', 0.94);
    }
  }

  return {
    id: `src_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`,
    dataUrl: finalDataUrl,
    width: finalW,
    height: finalH,
    mimeType: file.type || 'image/jpeg',
    fileName: file.name || 'portrait.jpg',
    capturedAt: Date.now(),
    sourceType,
  };
}

function clampByte(v: number): number {
  return v < 0 ? 0 : v > 255 ? 255 : v;
}

/**
 * Applies real pixel-level lighting, color, and natural skin beauty enhancements.
 * Beauty mode keeps eyes, eyebrows, lips, and edges crisp using local edge-preserving smoothing.
 */
export function applyPixelAdjustments(
  imageData: ImageData,
  lighting: LightingAdjustments,
  beauty: BeautySettings,
  landmarks?: FaceMakeupLandmarks | null
): void {
  const { data, width, height } = imageData;
  const beautyIntensity = beauty.intensity ?? 0;

  const hasLightingChange =
    lighting.brightness !== 0 ||
    lighting.contrast !== 0 ||
    lighting.exposure !== 0 ||
    lighting.saturation !== 0 ||
    lighting.temperature !== 0 ||
    lighting.highlights !== 0 ||
    lighting.shadows !== 0;

  if (hasLightingChange) {
    const brightnessOffset = lighting.brightness * 1.4;
    const exposureMult = Math.pow(2, lighting.exposure / 45);
    const contrastFactor =
      (259 * (lighting.contrast * 1.6 + 255)) / (255 * (259 - lighting.contrast * 1.6));
    const satMult = 1 + lighting.saturation / 60;
    const tempShift = lighting.temperature * 0.7;
    const hlShift = lighting.highlights * 0.65;
    const shShift = lighting.shadows * 0.85;

    for (let i = 0; i < data.length; i += 4) {
      let r = data[i];
      let g = data[i + 1];
      let b = data[i + 2];

      // Exposure
      r *= exposureMult;
      g *= exposureMult;
      b *= exposureMult;

      // Brightness
      r += brightnessOffset;
      g += brightnessOffset;
      b += brightnessOffset;

      // Highlights & Shadows by luminance
      const lum = (0.299 * r + 0.587 * g + 0.114 * b) / 255;
      if (shShift !== 0 && lum < 0.5) {
        const weight = (0.5 - lum) * 2;
        const delta = shShift * weight;
        r += delta;
        g += delta;
        b += delta;
      }
      if (hlShift !== 0 && lum > 0.5) {
        const weight = (lum - 0.5) * 2;
        const delta = hlShift * weight;
        r += delta;
        g += delta;
        b += delta;
      }

      // Contrast
      r = contrastFactor * (r - 128) + 128;
      g = contrastFactor * (g - 128) + 128;
      b = contrastFactor * (b - 128) + 128;

      // Temperature (warm/cool)
      r += tempShift;
      b -= tempShift;

      // Saturation
      if (satMult !== 1) {
        const gray = 0.299 * r + 0.587 * g + 0.114 * b;
        r = gray + (r - gray) * satMult;
        g = gray + (g - gray) * satMult;
        b = gray + (b - gray) * satMult;
      }

      data[i] = clampByte(r);
      data[i + 1] = clampByte(g);
      data[i + 2] = clampByte(b);
    }
  }

  // Natural beauty: edge-preserving bilateral-like smoothing capped at natural 42% blend,
  // preserving facial features (eyes, nose, hair, mouth edges) and lighting consistency.
  if (beautyIntensity > 0) {
    const clamped = Math.max(0, Math.min(100, beautyIntensity));
    const maxBlend = (clamped / 100) * 0.42;
    const toneLift = (clamped / 100) * 6;
    const copy = new Uint8ClampedArray(data);
    const rangeThreshold = 26;

    for (let y = 1; y < height - 1; y++) {
      for (let x = 1; x < width - 1; x++) {
        const idx = (y * width + x) * 4;
        const r0 = copy[idx];
        const g0 = copy[idx + 1];
        const b0 = copy[idx + 2];

        // Skin-likelihood check in RGB space so background & clothes/eyes stay untouched
        const isSkin =
          r0 > 75 &&
          g0 > 45 &&
          b0 > 30 &&
          r0 > g0 &&
          r0 > b0 &&
          Math.abs(r0 - g0) > 10;

        if (!isSkin) continue;

        let sumR = 0;
        let sumG = 0;
        let sumB = 0;
        let wSum = 0;

        for (let dy = -1; dy <= 1; dy++) {
          for (let dx = -1; dx <= 1; dx++) {
            const nIdx = ((y + dy) * width + (x + dx)) * 4;
            const nr = copy[nIdx];
            const ng = copy[nIdx + 1];
            const nb = copy[nIdx + 2];
            const diff = Math.abs(nr - r0) + Math.abs(ng - g0) + Math.abs(nb - b0);
            if (diff < rangeThreshold * 3) {
              const w = 1 - diff / (rangeThreshold * 3.2);
              sumR += nr * w;
              sumG += ng * w;
              sumB += nb * w;
              wSum += w;
            }
          }
        }

        if (wSum > 0) {
          const avgR = sumR / wSum + toneLift * 0.6;
          const avgG = sumG / wSum + toneLift * 0.55;
          const avgB = sumB / wSum + toneLift * 0.45;

          data[idx] = clampByte(r0 * (1 - maxBlend) + avgR * maxBlend);
          data[idx + 1] = clampByte(g0 * (1 - maxBlend) + avgG * maxBlend);
          data[idx + 2] = clampByte(b0 * (1 - maxBlend) + avgB * maxBlend);
        }
      }
    }
  }

  // Natural lip color & eyebrow color enhancement (runs after skin smoothing, before sharpening)
  if ((beauty.lipColor ?? 0) > 0 || (beauty.eyebrowColor ?? 0) > 0) {
    applyBeautyMakeupToPixels(data, width, height, beauty, landmarks);
  }

  // Sharpness (3x3 unsharp mask)
  if (lighting.sharpness > 0) {
    const amount = (lighting.sharpness / 100) * 0.55;
    const srcCopy = new Uint8ClampedArray(data);
    for (let y = 1; y < height - 1; y++) {
      for (let x = 1; x < width - 1; x++) {
        const idx = (y * width + x) * 4;
        const top = ((y - 1) * width + x) * 4;
        const bot = ((y + 1) * width + x) * 4;
        const lft = (y * width + (x - 1)) * 4;
        const rgt = (y * width + (x + 1)) * 4;

        for (let c = 0; c < 3; c++) {
          const center = srcCopy[idx + c];
          const avg =
            (srcCopy[top + c] + srcCopy[bot + c] + srcCopy[lft + c] + srcCopy[rgt + c]) * 0.25;
          data[idx + c] = clampByte(center + (center - avg) * amount);
        }
      }
    }
  }
}

export interface RenderPhotoOptions {
  sourceImage: SourceImage;
  editState: PhotoEditState;
  photoSize: PhotoSize;
  /** Output pixel width (preview ~480px, export 300 DPI) */
  targetWidthPx?: number;
  /** Ignore edits to render raw cropped comparison */
  rawOriginalOnly?: boolean;
  /** Show translucent rubylith tint over removed background for detailed mask inspection */
  showMaskOverlay?: boolean;
}

export async function renderEditedPortraitToCanvas(
  options: RenderPhotoOptions
): Promise<HTMLCanvasElement> {
  const {
    sourceImage,
    editState,
    photoSize,
    rawOriginalOnly = false,
    showMaskOverlay = false,
  } = options;

  const targetAspect = Math.max(0.2, photoSize.widthMm / Math.max(1, photoSize.heightMm));
  const fullW = mmToPixels(photoSize.widthMm, 300);
  const outW = options.targetWidthPx ?? fullW;
  const outH = Math.max(1, Math.round(outW / targetAspect));

  // If user chose to use AI outfit result and it exists, draw it as the active portrait source
  const activeSrc =
    !rawOriginalOnly && editState.useAiOutfitResult && editState.outfit.appliedImageDataUrl
      ? editState.outfit.appliedImageDataUrl
      : sourceImage.dataUrl;

  const img = await loadHtmlImage(activeSrc);

  // Step 1: Prepare foreground source (with high-detail edge refinement & halo decontamination)
  // Scale working buffer cleanly: responsive during 460px preview, full native fidelity on 300 DPI export.
  const bgEnabled =
    !rawOriginalOnly && editState.background.enabled && Boolean(editState.background.maskDataUrl);
  const maxWorkSide = bgEnabled
    ? Math.min(Math.max(img.naturalWidth, img.naturalHeight), Math.max(outW * 2, 1024))
    : Math.max(img.naturalWidth, img.naturalHeight);
  const workScale = Math.min(1, maxWorkSide / Math.max(1, Math.max(img.naturalWidth, img.naturalHeight)));
  const workW = Math.max(1, Math.round(img.naturalWidth * workScale));
  const workH = Math.max(1, Math.round(img.naturalHeight * workScale));

  const fgCanvas = document.createElement('canvas');
  fgCanvas.width = workW;
  fgCanvas.height = workH;
  const fgCtx = fgCanvas.getContext('2d', { willReadFrequently: true });
  if (!fgCtx) throw new Error('Không thể khởi tạo bộ xử lý Canvas.');
  fgCtx.imageSmoothingEnabled = true;
  fgCtx.imageSmoothingQuality = 'high';
  fgCtx.drawImage(img, 0, 0, workW, workH);

  if (bgEnabled && editState.background.maskDataUrl) {
    const maskImg = await loadHtmlImage(editState.background.maskDataUrl);
    const maskCanvas = document.createElement('canvas');
    maskCanvas.width = workW;
    maskCanvas.height = workH;
    const maskCtx = maskCanvas.getContext('2d', { willReadFrequently: true });
    if (maskCtx) {
      maskCtx.imageSmoothingEnabled = true;
      maskCtx.imageSmoothingQuality = 'high';
      maskCtx.drawImage(maskImg, 0, 0, workW, workH);

      const maskPixels = maskCtx.getImageData(0, 0, workW, workH).data;
      const fgImageData = fgCtx.getImageData(0, 0, workW, workH);
      const fgPixels = fgImageData.data;
      const totalPx = workW * workH;

      const rawAlpha = new Float32Array(totalPx);
      for (let i = 0; i < totalPx; i++) {
        rawAlpha[i] = maskPixels[i * 4 + 3] / 255;
      }

      // Normalize pixel-unit sliders relative to a 720px reference so preview & 300 DPI export match identically
      const resFactor = Math.max(0.5, Math.min(2.5, Math.max(workW, workH) / 720));
      const edgeShiftPx = (editState.background.edgeShiftPx ?? 0) * resFactor;
      const edgeCrispness = editState.background.edgeCrispness ?? 55;
      const featherPx = (editState.background.featherPx ?? 1.5) * resFactor;
      const decontaminate = editState.background.decontaminate ?? 70;

      const refinedAlpha = refineAlphaMask(rawAlpha, workW, workH, {
        edgeShiftPx,
        edgeCrispness,
        featherPx,
      });

      if (showMaskOverlay) {
        // Rubylith mask inspection view: keep original photo visible and tint removed background crimson
        for (let i = 0; i < totalPx; i++) {
          const bgWeight = 1 - refinedAlpha[i];
          if (bgWeight > 0.02) {
            const p = i * 4;
            const tint = bgWeight * 0.56;
            fgPixels[p] = clampByte(fgPixels[p] * (1 - tint) + 225 * tint);
            fgPixels[p + 1] = clampByte(fgPixels[p + 1] * (1 - tint) + 36 * tint);
            fgPixels[p + 2] = clampByte(fgPixels[p + 2] * (1 - tint) + 56 * tint);
          }
          fgPixels[i * 4 + 3] = 255;
        }
      } else {
        // Remove old backdrop color bleed from hair & shoulder boundary pixels before applying alpha
        if (decontaminate > 0) {
          decontaminateEdgeColors(fgPixels, refinedAlpha, workW, workH, decontaminate);
        }
        for (let i = 0; i < totalPx; i++) {
          fgPixels[i * 4 + 3] = clampByte(Math.round(refinedAlpha[i] * 255));
        }
      }

      fgCtx.putImageData(fgImageData, 0, 0);
    }
  }

  // Step 2: Compose transformed portrait onto target aspect canvas
  const outCanvas = document.createElement('canvas');
  outCanvas.width = outW;
  outCanvas.height = outH;
  const ctx = outCanvas.getContext('2d', { willReadFrequently: true });
  if (!ctx) throw new Error('Không thể khởi tạo canvas đầu ra.');

  ctx.imageSmoothingEnabled = true;
  ctx.imageSmoothingQuality = 'high';

  // Background fill (chosen background color when enabled, else neutral white)
  ctx.fillStyle = bgEnabled && !showMaskOverlay ? editState.background.color : '#FFFFFF';
  ctx.fillRect(0, 0, outW, outH);

  const crop = computeCoverCropRect(
    workW,
    workH,
    targetAspect,
    rawOriginalOnly ? 1 : editState.crop.zoom,
    rawOriginalOnly ? 0 : editState.crop.panX,
    rawOriginalOnly ? 0 : editState.crop.panY
  );

  // Draw rotated around output center while scaling uniformly (zero aspect distortion)
  const rad = rawOriginalOnly ? 0 : (editState.crop.rotationDeg * Math.PI) / 180;
  // Slightly expand scale when rotated so corners don't expose gaps unless user zooms out
  const absSin = Math.abs(Math.sin(rad));
  const absCos = Math.abs(Math.cos(rad));
  const rotationCoverScale =
    rad === 0
      ? 1
      : Math.max((outW * absCos + outH * absSin) / outW, (outW * absSin + outH * absCos) / outH);

  const { scaleX, scaleY } = rawOriginalOnly
    ? { scaleX: 1 as const, scaleY: 1 as const }
    : getFlipScale(editState.crop.flipHorizontal, editState.crop.flipVertical);

  ctx.save();
  ctx.translate(outW / 2, outH / 2);
  ctx.rotate(rad);
  ctx.scale(rotationCoverScale * scaleX, rotationCoverScale * scaleY);
  ctx.drawImage(fgCanvas, crop.sx, crop.sy, crop.sw, crop.sh, -outW / 2, -outH / 2, outW, outH);
  ctx.restore();

  // Step 3: Apply real lighting, color, sharpness, natural skin beauty, and lip/eyebrow makeup pixels
  if (!rawOriginalOnly) {
    const needsMakeup =
      (editState.beauty.lipColor ?? 0) > 0 || (editState.beauty.eyebrowColor ?? 0) > 0;
    let makeupLandmarks: FaceMakeupLandmarks | null = null;
    if (needsMakeup) {
      const cacheKey = buildMakeupCacheKey(sourceImage.id, editState, photoSize);
      makeupLandmarks = await getCachedMakeupLandmarks(cacheKey, outCanvas);
    }
    const imgData = ctx.getImageData(0, 0, outW, outH);
    applyPixelAdjustments(imgData, editState.lighting, editState.beauty, makeupLandmarks);
    ctx.putImageData(imgData, 0, 0);
  }

  // Step 4: Composite draggable non-AI outfit overlay layer onto portrait when enabled
  if (
    !rawOriginalOnly &&
    !editState.useAiOutfitResult &&
    editState.outfit.overlayEnabled &&
    editState.outfit.overlayPresetId
  ) {
    try {
      const outfitImg = await loadOutfitOverlayImage(editState.outfit.overlayPresetId);
      const rect = computeOutfitDrawRect(outW, outH, editState.outfit.overlayTransform);
      ctx.save();
      ctx.imageSmoothingEnabled = true;
      ctx.imageSmoothingQuality = 'high';
      ctx.translate(rect.cx, rect.cy);
      ctx.rotate(rect.rotationRad);
      ctx.drawImage(outfitImg, -rect.drawW / 2, -rect.drawH / 2, rect.drawW, rect.drawH);
      ctx.restore();
    } catch {
      // Non-fatal fallback if overlay fails to load
    }
  }

  return outCanvas;
}

export async function renderPortraitDataUrl(
  options: RenderPhotoOptions,
  format: 'image/png' | 'image/jpeg' = 'image/jpeg',
  quality: number = 0.94
): Promise<string> {
  const canvas = await renderEditedPortraitToCanvas(options);
  return canvas.toDataURL(format, quality);
}

export async function createThumbnailDataUrl(
  sourceImage: SourceImage,
  editState: PhotoEditState,
  photoSize: PhotoSize
): Promise<string> {
  const canvas = await renderEditedPortraitToCanvas({
    sourceImage,
    editState,
    photoSize,
    targetWidthPx: 220,
  });
  return canvas.toDataURL('image/jpeg', 0.82);
}
