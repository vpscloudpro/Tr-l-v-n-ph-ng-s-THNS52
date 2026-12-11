import { FilesetResolver, ImageSegmenter } from '@mediapipe/tasks-vision';
import {
  combineMulticlassMasks,
  guidedFilterAlpha,
  removeSmallMaskIslands,
} from '../../lib/backgroundMatting';
import { loadHtmlImage } from '../../lib/imageProcessor';
import {
  withMutedTfliteInfoLogs,
  withMutedTfliteInfoLogsSync,
} from '../../lib/mediapipeLogGuard';

interface LoadedSegmenter {
  segmenter: ImageSegmenter;
  kind: 'mediapipe-multiclass' | 'mediapipe';
}

let segmenterPromise: Promise<LoadedSegmenter | null> | null = null;

async function getImageSegmenter(): Promise<LoadedSegmenter | null> {
  if (segmenterPromise) return segmenterPromise;

  segmenterPromise = withMutedTfliteInfoLogs(async () => {
    try {
      const vision = await FilesetResolver.forVisionTasks('/mediapipe/wasm');

      // Prefer 6-class selfie_multiclass_256x256 (background, hair, body-skin, face-skin, clothes, accessories)
      // because separating hair from solid face/clothes yields drastically sharper hair strands & collars.
      try {
        const multiclass = await ImageSegmenter.createFromOptions(vision, {
          baseOptions: {
            modelAssetPath:
              'https://storage.googleapis.com/mediapipe-models/image_segmenter/selfie_multiclass_256x256/float32/latest/selfie_multiclass_256x256.tflite',
            delegate: 'CPU',
          },
          runningMode: 'IMAGE',
          outputCategoryMask: false,
          outputConfidenceMasks: true,
        });
        return { segmenter: multiclass, kind: 'mediapipe-multiclass' };
      } catch {
        // Fallback to standard single-class selfie_segmenter if multiclass model cannot be fetched
        const binary = await ImageSegmenter.createFromOptions(vision, {
          baseOptions: {
            modelAssetPath:
              'https://storage.googleapis.com/mediapipe-models/image_segmenter/selfie_segmenter/float16/latest/selfie_segmenter.tflite',
            delegate: 'CPU',
          },
          runningMode: 'IMAGE',
          outputCategoryMask: false,
          outputConfidenceMasks: true,
        });
        return { segmenter: binary, kind: 'mediapipe' };
      }
    } catch {
      return null;
    }
  });

  return segmenterPromise;
}

/**
 * Resamples a Float32 mask cleanly via bilinear interpolation when its dimensions
 * differ from target (w x h).
 */
function resampleMaskBilinear(
  src: Float32Array,
  srcW: number,
  srcH: number,
  dstW: number,
  dstH: number
): Float32Array {
  if (srcW === dstW && srcH === dstH && src.length >= dstW * dstH) {
    return src.subarray(0, dstW * dstH);
  }
  const dst = new Float32Array(dstW * dstH);
  const scaleX = srcW / Math.max(1, dstW);
  const scaleY = srcH / Math.max(1, dstH);

  for (let y = 0; y < dstH; y++) {
    const sy = Math.min(srcH - 1, Math.max(0, (y + 0.5) * scaleY - 0.5));
    const y0 = Math.floor(sy);
    const y1 = Math.min(srcH - 1, y0 + 1);
    const fy = sy - y0;

    for (let x = 0; x < dstW; x++) {
      const sx = Math.min(srcW - 1, Math.max(0, (x + 0.5) * scaleX - 0.5));
      const x0 = Math.floor(sx);
      const x1 = Math.min(srcW - 1, x0 + 1);
      const fx = sx - x0;

      const v00 = src[y0 * srcW + x0];
      const v10 = src[y0 * srcW + x1];
      const v01 = src[y1 * srcW + x0];
      const v11 = src[y1 * srcW + x1];

      const top = v00 + (v10 - v00) * fx;
      const bot = v01 + (v11 - v01) * fx;
      dst[y * dstW + x] = top + (bot - top) * fy;
    }
  }
  return dst;
}

/**
 * Upgraded local browser portrait foreground segmentation fallback (offline / no WASM).
 * Uses multi-zone border backdrop swatches + border-connected BFS flood fill so interior
 * white shirts and bright skin are never falsely punched out, followed by guided matting.
 */
function runLocalPortraitMatting(
  rgba: Uint8ClampedArray,
  w: number,
  h: number
): Float32Array {
  // Sample 5 regional backdrop swatches along the border to handle wall lighting gradients
  const zones: Array<{ sumR: number; sumG: number; sumB: number; count: number }> = [
    { sumR: 0, sumG: 0, sumB: 0, count: 0 }, // top-left
    { sumR: 0, sumG: 0, sumB: 0, count: 0 }, // top-center
    { sumR: 0, sumG: 0, sumB: 0, count: 0 }, // top-right
    { sumR: 0, sumG: 0, sumB: 0, count: 0 }, // left-mid
    { sumR: 0, sumG: 0, sumB: 0, count: 0 }, // right-mid
  ];

  const pushZone = (zoneIdx: number, x: number, y: number) => {
    const p = (y * w + x) * 4;
    zones[zoneIdx].sumR += rgba[p];
    zones[zoneIdx].sumG += rgba[p + 1];
    zones[zoneIdx].sumB += rgba[p + 2];
    zones[zoneIdx].count++;
  };

  for (let x = 0; x < w; x += 2) {
    const z = x < w * 0.33 ? 0 : x < w * 0.67 ? 1 : 2;
    pushZone(z, x, 0);
    pushZone(z, x, Math.min(h - 1, 2));
  }
  for (let y = 0; y < Math.floor(h * 0.65); y += 2) {
    pushZone(3, 0, y);
    pushZone(3, Math.min(w - 1, 2), y);
    pushZone(4, w - 1, y);
    pushZone(4, Math.max(0, w - 3), y);
  }

  const swatches: Array<[number, number, number]> = zones
    .filter((z) => z.count > 0)
    .map((z) => [z.sumR / z.count, z.sumG / z.count, z.sumB / z.count]);

  const minSwatchDist = (r: number, g: number, b: number): number => {
    let best = 999;
    for (let k = 0; k < swatches.length; k++) {
      const [sr, sg, sb] = swatches[k];
      const d = Math.hypot(r - sr, g - sg, b - sb);
      if (d < best) best = d;
    }
    return best;
  };

  // Measure border color variance to auto-tune threshold
  let devSum = 0;
  let devCount = 0;
  for (let x = 0; x < w; x += 3) {
    const p = x * 4;
    devSum += minSwatchDist(rgba[p], rgba[p + 1], rgba[p + 2]);
    devCount++;
  }
  const avgDev = devSum / Math.max(1, devCount);
  const floodThreshold = Math.max(22, Math.min(54, avgDev * 2.1 + 18));

  // Border-connected BFS flood fill to find true background pixels connected to edges
  const n = w * h;
  const bgProb = new Float32Array(n);
  const visited = new Uint8Array(n);
  const queue = new Int32Array(n);
  let head = 0;
  let tail = 0;

  const trySeed = (x: number, y: number) => {
    const idx = y * w + x;
    if (visited[idx]) return;
    const p = idx * 4;
    const r = rgba[p];
    const g = rgba[p + 1];
    const b = rgba[p + 2];
    if (minSwatchDist(r, g, b) <= floodThreshold * 1.25) {
      visited[idx] = 1;
      bgProb[idx] = 1;
      queue[tail++] = idx;
    }
  };

  for (let x = 0; x < w; x++) trySeed(x, 0);
  for (let y = 0; y < Math.floor(h * 0.72); y++) {
    trySeed(0, y);
    trySeed(w - 1, y);
  }

  const isSkinTone = (r: number, g: number, b: number): boolean => {
    const cb = 128 - 0.168736 * r - 0.331264 * g + 0.5 * b;
    const cr = 128 + 0.5 * r - 0.418688 * g - 0.081312 * b;
    return cb >= 77 && cb <= 127 && cr >= 133 && cr <= 175 && r > 60;
  };

  while (head < tail) {
    const curr = queue[head++];
    const cx = curr % w;
    const cy = (curr - cx) / w;
    const cp = curr * 4;
    const cr = rgba[cp];
    const cg = rgba[cp + 1];
    const cb = rgba[cp + 2];

    const neighbors = [
      cx > 0 ? curr - 1 : -1,
      cx + 1 < w ? curr + 1 : -1,
      cy > 0 ? curr - w : -1,
      cy + 1 < h ? curr + w : -1,
    ];

    for (let k = 0; k < 4; k++) {
      const nb = neighbors[k];
      if (nb < 0 || visited[nb]) continue;
      const nx = (nb % w) / w;
      const ny = ((nb - (nb % w)) / w) / h;

      const np = nb * 4;
      const nr = rgba[np];
      const ng = rgba[np + 1];
      const nbVal = rgba[np + 2];

      // Protect face/neck skin inside central portrait zone
      const headDist = Math.hypot((nx - 0.5) / 0.24, (ny - 0.36) / 0.26);
      if (headDist < 1.15 && isSkinTone(nr, ng, nbVal)) continue;

      const localStep = Math.hypot(nr - cr, ng - cg, nbVal - cb);
      const swatchDist = minSwatchDist(nr, ng, nbVal);

      // Allow smooth background continuation while stopping sharply at real hair/shoulder edges
      if (swatchDist <= floodThreshold && localStep <= Math.max(24, floodThreshold * 0.72)) {
        visited[nb] = 1;
        bgProb[nb] = 1;
        queue[tail++] = nb;
      }
    }
  }

  // Convert flood-fill background map into smooth foreground probability prior
  const alpha = new Float32Array(n);
  for (let i = 0; i < n; i++) {
    if (bgProb[i] > 0.5) {
      alpha[i] = 0;
    } else {
      const p = i * 4;
      const dist = minSwatchDist(rgba[p], rgba[p + 1], rgba[p + 2]);
      const x = i % w;
      const y = (i - x) / w;
      const nx = x / w;
      const ny = y / h;
      const inCore =
        Math.hypot((nx - 0.5) / 0.26, (ny - 0.38) / 0.28) < 0.9 ||
        (ny > 0.56 && Math.hypot((nx - 0.5) / 0.44, (ny - 0.9) / 0.36) < 0.92);
      if (inCore) {
        alpha[i] = 1;
      } else {
        alpha[i] = Math.max(0.25, Math.min(1, dist / Math.max(12, floodThreshold)));
      }
    }
  }

  return alpha;
}

export interface SegmentationResult {
  maskDataUrl: string;
  method: 'mediapipe-multiclass' | 'mediapipe' | 'local-matting';
  width: number;
  height: number;
}

export interface GeneratePortraitMaskOptions {
  /** 'high' uses 1024px resolution + 3-channel Color Guided Filter + island cleanup; 'fast' uses 512px */
  detailMode?: 'high' | 'fast';
}

export async function generatePortraitMask(
  sourceDataUrl: string,
  options: GeneratePortraitMaskOptions = {}
): Promise<SegmentationResult> {
  const detailMode = options.detailMode ?? 'high';
  const img = await loadHtmlImage(sourceDataUrl);

  // High-detail mode operates at up to 1024px (4x more mask pixels than legacy 512px)
  // so hair strands, eyeglass rims, ears, and shirt collars are captured cleanly.
  const maxSide = detailMode === 'high' ? 1024 : 512;
  const scale = Math.min(1, maxSide / Math.max(img.naturalWidth, img.naturalHeight));
  const w = Math.max(64, Math.round(img.naturalWidth * scale));
  const h = Math.max(64, Math.round(img.naturalHeight * scale));

  const workCanvas = document.createElement('canvas');
  workCanvas.width = w;
  workCanvas.height = h;
  const workCtx = workCanvas.getContext('2d', { willReadFrequently: true });
  if (!workCtx) throw new Error('Không thể khởi tạo canvas tách nền.');
  workCtx.imageSmoothingEnabled = true;
  workCtx.imageSmoothingQuality = 'high';
  workCtx.drawImage(img, 0, 0, w, h);

  const workPixels = workCtx.getImageData(0, 0, w, h).data;
  let priorAlpha: Float32Array | null = null;
  let method: 'mediapipe-multiclass' | 'mediapipe' | 'local-matting' = 'local-matting';

  const loaded = await getImageSegmenter();
  if (loaded) {
    try {
      const segResult = withMutedTfliteInfoLogsSync(() => loaded.segmenter.segment(workCanvas));
      const masks = segResult.confidenceMasks ?? [];

      if (loaded.kind === 'mediapipe-multiclass' && masks.length >= 5) {
        const readMask = (idx: number): Float32Array | undefined => {
          const m = masks[idx];
          if (!m) return undefined;
          return resampleMaskBilinear(m.getAsFloat32Array(), m.width, m.height, w, h);
        };
        const bg = readMask(0);
        if (bg) {
          priorAlpha = combineMulticlassMasks(
            {
              background: bg,
              hair: readMask(1),
              bodySkin: readMask(2),
              faceSkin: readMask(3),
              clothes: readMask(4),
              others: readMask(5),
            },
            w * h
          );
          method = 'mediapipe-multiclass';
        }
      } else if (masks[0]) {
        const raw = resampleMaskBilinear(
          masks[0].getAsFloat32Array(),
          masks[0].width,
          masks[0].height,
          w,
          h
        );
        const mapped = new Float32Array(w * h);
        for (let i = 0; i < w * h; i++) {
          // Soft continuous confidence preservation so Guided Filter resolves fine hair strands
          mapped[i] = Math.max(0, Math.min(1, (raw[i] - 0.12) / 0.52));
        }
        priorAlpha = mapped;
        method = 'mediapipe';
      }

      segResult.close();
    } catch {
      priorAlpha = null;
    }
  }

  if (!priorAlpha) {
    priorAlpha = runLocalPortraitMatting(workPixels, w, h);
    method = 'local-matting';
  }

  // Edge-Aware Color Guided Filter: aligns coarse 256px neural mask boundaries
  // directly onto exact 1024px RGB edges (hair wisps, ears, glasses, collars).
  const guideRadius = detailMode === 'high' ? Math.max(5, Math.round(Math.max(w, h) / 140)) : 4;
  const guideEps = detailMode === 'high' ? 8e-4 : 2e-3;
  let refinedAlpha = guidedFilterAlpha(workPixels, priorAlpha, w, h, guideRadius, guideEps);

  // Protect core face/neck skin pixels inside central portrait head zone against rare wall-match dropouts
  for (let y = Math.floor(h * 0.12); y < Math.floor(h * 0.7); y++) {
    for (let x = Math.floor(w * 0.24); x < Math.floor(w * 0.76); x++) {
      const i = y * w + x;
      if (priorAlpha[i] > 0.45) {
        const p = i * 4;
        const r = workPixels[p];
        const g = workPixels[p + 1];
        const b = workPixels[p + 2];
        const cb = 128 - 0.168736 * r - 0.331264 * g + 0.5 * b;
        const cr = 128 + 0.5 * r - 0.418688 * g - 0.081312 * b;
        if (cb >= 77 && cb <= 127 && cr >= 133 && cr <= 175 && r > 60) {
          refinedAlpha[i] = Math.max(refinedAlpha[i], 0.98);
        }
      }
    }
  }

  // Remove stray detached background specks and fill tiny interior pinholes
  refinedAlpha = removeSmallMaskIslands(refinedAlpha, w, h);

  const maskCanvas = document.createElement('canvas');
  maskCanvas.width = w;
  maskCanvas.height = h;
  const maskCtx = maskCanvas.getContext('2d');
  if (!maskCtx) throw new Error('Không thể tạo mặt nạ tách nền.');

  const outData = maskCtx.createImageData(w, h);
  for (let i = 0; i < w * h; i++) {
    const p = i * 4;
    outData.data[p] = 255;
    outData.data[p + 1] = 255;
    outData.data[p + 2] = 255;
    outData.data[p + 3] = Math.max(0, Math.min(255, Math.round(refinedAlpha[i] * 255)));
  }
  maskCtx.putImageData(outData, 0, 0);

  return {
    maskDataUrl: maskCanvas.toDataURL('image/png'),
    method,
    width: w,
    height: h,
  };
}
