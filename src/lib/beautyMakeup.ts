import { EYEBROW_TONE_PRESETS, LIP_TONE_PRESETS } from './constants';
import type {
  BeautySettings,
  EyebrowToneId,
  FaceMakeupLandmarks,
  LipToneId,
  NormalizedPoint,
} from '../types/photobooth';

export interface PixelRect {
  x0: number;
  y0: number;
  x1: number;
  y1: number;
}

export interface PortraitFaceRoi {
  faceBox: PixelRect;
  mouthBox: PixelRect;
  leftBrowBox: PixelRect;
  rightBrowBox: PixelRect;
  skinRef: {
    r: number;
    g: number;
    b: number;
    lum: number;
    cr: number;
    rgDelta: number;
  };
  detected: boolean;
}

export interface MakeupApplyStats {
  lipPixelsModified: number;
  eyebrowPixelsModified: number;
}

function clampByte(v: number): number {
  return v < 0 ? 0 : v > 255 ? 255 : Math.round(v);
}

function clampInt(v: number, min: number, max: number): number {
  return v < min ? min : v > max ? max : v;
}

function clamp01(v: number): number {
  return v < 0 ? 0 : v > 1 ? 1 : v;
}

function smoothstep(edge0: number, edge1: number, x: number): number {
  if (edge1 <= edge0) return x >= edge1 ? 1 : 0;
  const t = clamp01((x - edge0) / (edge1 - edge0));
  return t * t * (3 - 2 * t);
}

function getLipToneRgb(tone?: LipToneId): [number, number, number] {
  return (LIP_TONE_PRESETS.find((p) => p.id === tone) ?? LIP_TONE_PRESETS[0]).rgb;
}

function getEyebrowToneRgb(tone?: EyebrowToneId): [number, number, number] {
  return (EYEBROW_TONE_PRESETS.find((p) => p.id === tone) ?? EYEBROW_TONE_PRESETS[0]).rgb;
}

function isSkinPixel(r: number, g: number, b: number): boolean {
  if (r < 62 || g < 38 || b < 24) return false;
  if (r <= g || r <= b) return false;
  const cb = 128 - 0.168736 * r - 0.331264 * g + 0.5 * b;
  const cr = 128 + 0.5 * r - 0.418688 * g - 0.081312 * b;
  return cb >= 75 && cb <= 128 && cr >= 132 && cr <= 178;
}

/**
 * Pure separable 2-pass box blur over a small local mask region (rw x rh) for soft feathered edges.
 */
function featherMaskRegion(
  mask: Float32Array,
  rw: number,
  rh: number,
  radius: number
): Float32Array {
  const r = Math.max(0, Math.min(12, Math.round(radius)));
  if (r === 0 || rw <= 1 || rh <= 1) return mask;

  const temp = new Float32Array(rw * rh);
  const out = new Float32Array(rw * rh);

  // Horizontal pass
  for (let y = 0; y < rh; y++) {
    const rowOff = y * rw;
    let sum = 0;
    let count = 0;
    for (let x = 0; x <= Math.min(rw - 1, r); x++) {
      sum += mask[rowOff + x];
      count++;
    }
    for (let x = 0; x < rw; x++) {
      temp[rowOff + x] = count > 0 ? sum / count : 0;
      const addIdx = x + r + 1;
      if (addIdx < rw) {
        sum += mask[rowOff + addIdx];
        count++;
      }
      const remIdx = x - r;
      if (remIdx >= 0) {
        sum -= mask[rowOff + remIdx];
        count--;
      }
    }
  }

  // Vertical pass
  for (let x = 0; x < rw; x++) {
    let sum = 0;
    let count = 0;
    for (let y = 0; y <= Math.min(rh - 1, r); y++) {
      sum += temp[y * rw + x];
      count++;
    }
    for (let y = 0; y < rh; y++) {
      out[y * rw + x] = count > 0 ? sum / count : 0;
      const addIdx = y + r + 1;
      if (addIdx < rh) {
        sum += temp[addIdx * rw + x];
        count++;
      }
      const remIdx = y - r;
      if (remIdx >= 0) {
        sum -= temp[remIdx * rw + x];
        count--;
      }
    }
  }

  return out;
}

function pointInPolygon(px: number, py: number, poly: Array<{ x: number; y: number }>): boolean {
  let inside = false;
  for (let i = 0, j = poly.length - 1; i < poly.length; j = i++) {
    const xi = poly[i].x;
    const yi = poly[i].y;
    const xj = poly[j].x;
    const yj = poly[j].y;

    const intersect =
      yi > py !== yj > py && px < ((xj - xi) * (py - yi)) / (yj - yi + 1e-9) + xi;
    if (intersect) inside = !inside;
  }
  return inside;
}

function toPixelPolygon(
  points: NormalizedPoint[],
  width: number,
  height: number
): Array<{ x: number; y: number }> {
  return points.map((pt) => ({
    x: pt.x * width,
    y: pt.y * height,
  }));
}

function computePolygonBounds(
  poly: Array<{ x: number; y: number }>,
  width: number,
  height: number,
  padPx: number
): PixelRect {
  let minX = width;
  let minY = height;
  let maxX = 0;
  let maxY = 0;
  for (const pt of poly) {
    if (pt.x < minX) minX = pt.x;
    if (pt.x > maxX) maxX = pt.x;
    if (pt.y < minY) minY = pt.y;
    if (pt.y > maxY) maxY = pt.y;
  }
  return {
    x0: clampInt(Math.floor(minX - padPx), 0, width - 1),
    y0: clampInt(Math.floor(minY - padPx), 0, height - 1),
    x1: clampInt(Math.ceil(maxX + padPx), 0, width - 1),
    y1: clampInt(Math.ceil(maxY + padPx), 0, height - 1),
  };
}

/**
 * Deterministic local face & feature ROI estimator on cropped ID portrait buffers.
 * Used cleanly whenever MediaPipe 468-point landmarks are unavailable (offline / headless / fallback).
 */
export function detectPortraitFaceRoi(
  data: Uint8ClampedArray,
  width: number,
  height: number
): PortraitFaceRoi {
  const startY = Math.floor(height * 0.08);
  const endY = Math.floor(height * 0.78);
  const startX = Math.floor(width * 0.14);
  const endX = Math.floor(width * 0.86);

  const rowCounts = new Uint32Array(height);
  const colCounts = new Uint32Array(width);
  let totalSkin = 0;
  let sumR = 0;
  let sumG = 0;
  let sumB = 0;

  for (let y = startY; y < endY; y++) {
    for (let x = startX; x < endX; x++) {
      const idx = (y * width + x) * 4;
      const r = data[idx];
      const g = data[idx + 1];
      const b = data[idx + 2];
      if (isSkinPixel(r, g, b)) {
        rowCounts[y]++;
        colCounts[x]++;
        totalSkin++;
        sumR += r;
        sumG += g;
        sumB += b;
      }
    }
  }

  const area = Math.max(1, (endY - startY) * (endX - startX));
  const detected = totalSkin / area >= 0.04;

  let fx0: number;
  let fx1: number;
  let fy0: number;
  let fy1: number;

  if (detected) {
    // Use robust 5%..95% horizontal and 3%..90% vertical skin percentiles to ignore collar/neck outliers
    const xLowTarget = totalSkin * 0.05;
    const xHighTarget = totalSkin * 0.95;
    let accX = 0;
    fx0 = startX;
    fx1 = endX - 1;
    let foundX0 = false;
    for (let x = startX; x < endX; x++) {
      accX += colCounts[x];
      if (!foundX0 && accX >= xLowTarget) {
        fx0 = x;
        foundX0 = true;
      }
      if (accX >= xHighTarget) {
        fx1 = x;
        break;
      }
    }

    // Find top of face and trim narrow neck rows below chin
    const maxRowSkin = Math.max(1, ...Array.from(rowCounts.slice(startY, endY)));
    const faceRowThreshold = Math.max(4, Math.floor(maxRowSkin * 0.34));
    fy0 = startY;
    fy1 = endY - 1;

    for (let y = startY; y < endY; y++) {
      if (rowCounts[y] >= faceRowThreshold) {
        fy0 = y;
        break;
      }
    }

    // Walk downwards from upper-middle face to detect chin boundary before narrow neck starts
    const peakY = (() => {
      let bestY = Math.floor((startY + endY) * 0.45);
      let bestVal = 0;
      for (let y = fy0; y < endY; y++) {
        if (rowCounts[y] > bestVal) {
          bestVal = rowCounts[y];
          bestY = y;
        }
      }
      return bestY;
    })();

    fy1 = peakY;
    for (let y = peakY; y < endY; y++) {
      if (rowCounts[y] >= faceRowThreshold) {
        fy1 = y;
      } else if (y > peakY + (fx1 - fx0) * 0.25) {
        break;
      }
    }

    // Keep reasonable portrait aspect proportions for face height vs width
    const rawW = Math.max(20, fx1 - fx0);
    const rawH = Math.max(24, fy1 - fy0);
    const expectedH = Math.round(rawW * 1.32);
    if (rawH > expectedH * 1.28) {
      fy1 = clampInt(fy0 + expectedH, fy0 + 20, height - 1);
    } else if (rawH < rawW * 0.95) {
      fy1 = clampInt(fy0 + Math.round(rawW * 1.18), fy0 + 20, height - 1);
    }
  } else {
    // Standard centered ID-photo fallback proportions
    fx0 = Math.floor(width * 0.28);
    fx1 = Math.floor(width * 0.72);
    fy0 = Math.floor(height * 0.18);
    fy1 = Math.floor(height * 0.66);
  }

  const faceW = Math.max(16, fx1 - fx0);
  const faceH = Math.max(20, fy1 - fy0);
  const cx = (fx0 + fx1) * 0.5;

  const avgR = totalSkin > 0 ? sumR / totalSkin : 210;
  const avgG = totalSkin > 0 ? sumG / totalSkin : 168;
  const avgB = totalSkin > 0 ? sumB / totalSkin : 145;
  const avgLum = 0.299 * avgR + 0.587 * avgG + 0.114 * avgB;
  const avgCr = 128 + 0.5 * avgR - 0.418688 * avgG - 0.081312 * avgB;

  const mouthBox: PixelRect = {
    x0: clampInt(Math.floor(cx - faceW * 0.27), 0, width - 1),
    x1: clampInt(Math.ceil(cx + faceW * 0.27), 0, width - 1),
    y0: clampInt(Math.floor(fy0 + faceH * 0.66), 0, height - 1),
    y1: clampInt(Math.ceil(fy0 + faceH * 0.9), 0, height - 1),
  };

  const leftBrowBox: PixelRect = {
    x0: clampInt(Math.floor(cx - faceW * 0.37), 0, width - 1),
    x1: clampInt(Math.ceil(cx - faceW * 0.04), 0, width - 1),
    y0: clampInt(Math.floor(fy0 + faceH * 0.18), 0, height - 1),
    y1: clampInt(Math.ceil(fy0 + faceH * 0.36), 0, height - 1),
  };

  const rightBrowBox: PixelRect = {
    x0: clampInt(Math.floor(cx + faceW * 0.04), 0, width - 1),
    x1: clampInt(Math.ceil(cx + faceW * 0.37), 0, width - 1),
    y0: clampInt(Math.floor(fy0 + faceH * 0.18), 0, height - 1),
    y1: clampInt(Math.ceil(fy0 + faceH * 0.36), 0, height - 1),
  };

  return {
    faceBox: { x0: fx0, y0: fy0, x1: fx1, y1: fy1 },
    mouthBox,
    leftBrowBox,
    rightBrowBox,
    skinRef: {
      r: avgR,
      g: avgG,
      b: avgB,
      lum: avgLum,
      cr: avgCr,
      rgDelta: avgR - avgG,
    },
    detected,
  };
}

function blendLipPixel(
  data: Uint8ClampedArray,
  idx: number,
  weight: number,
  intensity01: number,
  targetRgb: [number, number, number]
): void {
  const r = data[idx];
  const g = data[idx + 1];
  const b = data[idx + 2];

  const lum = 0.299 * r + 0.587 * g + 0.114 * b;
  const maxC = Math.max(r, g, b);
  const minC = Math.min(r, g, b);
  const sat = maxC > 0 ? (maxC - minC) / maxC : 0;

  // Protect bright white teeth & deep mouth cavity inside lips
  if (lum > 218 && sat < 0.12) return;
  if (lum < 22) return;

  const [tr, tg, tb] = targetRgb;
  const targetLum = Math.max(24, 0.299 * tr + 0.587 * tg + 0.114 * tb);

  // Preserve lip highlights & subtle crease shading by mixing luminance-matched color + multiply
  const lumRatio = Math.max(0.55, Math.min(1.42, (lum * 0.92) / targetLum));
  const colorR = Math.min(255, tr * lumRatio);
  const colorG = Math.min(255, tg * lumRatio);
  const colorB = Math.min(255, tb * lumRatio);

  const multR = (r * tr) / 235;
  const multG = (g * tg) / 235;
  const multB = (b * tb) / 235;

  const blendedR = colorR * 0.56 + multR * 0.44;
  const blendedG = colorG * 0.56 + multG * 0.44;
  const blendedB = colorB * 0.56 + multB * 0.44;

  // Cap max opacity at 0.66 so even 100% slider looks like natural realistic lip color
  const alpha = clamp01(weight * intensity01 * 0.66);
  data[idx] = clampByte(r * (1 - alpha) + blendedR * alpha);
  data[idx + 1] = clampByte(g * (1 - alpha) + blendedG * alpha);
  data[idx + 2] = clampByte(b * (1 - alpha) + blendedB * alpha);
}

function blendEyebrowPixel(
  data: Uint8ClampedArray,
  idx: number,
  weight: number,
  intensity01: number,
  targetRgb: [number, number, number]
): void {
  const r = data[idx];
  const g = data[idx + 1];
  const b = data[idx + 2];

  const [tr, tg, tb] = targetRgb;

  // Multiply-heavy dark tint keeps hair strand contrast crisp without flat painted strokes
  const multR = (r * (tr + 42)) / 255;
  const multG = (g * (tg + 42)) / 255;
  const multB = (b * (tb + 42)) / 255;

  const targetMixR = tr * 0.48 + multR * 0.52;
  const targetMixG = tg * 0.48 + multG * 0.52;
  const targetMixB = tb * 0.48 + multB * 0.52;

  // Cap at 0.78 so eyebrows deepen naturally while preserving individual hair texture
  const alpha = clamp01(weight * intensity01 * 0.78);
  data[idx] = clampByte(r * (1 - alpha) + targetMixR * alpha);
  data[idx + 1] = clampByte(g * (1 - alpha) + targetMixG * alpha);
  data[idx + 2] = clampByte(b * (1 - alpha) + targetMixB * alpha);
}

function applyLipTintWithLandmarks(
  data: Uint8ClampedArray,
  width: number,
  height: number,
  intensity01: number,
  targetRgb: [number, number, number],
  landmarks: FaceMakeupLandmarks
): number {
  if (landmarks.outerLips.length < 3) return 0;
  const outerPoly = toPixelPolygon(landmarks.outerLips, width, height);
  const innerPoly =
    landmarks.innerLips.length >= 3 ? toPixelPolygon(landmarks.innerLips, width, height) : [];

  const rawBounds = computePolygonBounds(outerPoly, width, height, 0);
  const mouthH = Math.max(4, rawBounds.y1 - rawBounds.y0);
  const featherPx = Math.max(1, Math.min(6, Math.round(mouthH * 0.14)));
  const bounds = computePolygonBounds(outerPoly, width, height, featherPx + 2);

  // Measure whether mouth is visibly open so closed lips do not create a pale gap along the center line
  let innerHeight = 0;
  if (innerPoly.length >= 3) {
    const innerBounds = computePolygonBounds(innerPoly, width, height, 0);
    innerHeight = innerBounds.y1 - innerBounds.y0;
  }
  const mouthOpen = innerHeight > mouthH * 0.22;

  const rw = bounds.x1 - bounds.x0 + 1;
  const rh = bounds.y1 - bounds.y0 + 1;
  const mask = new Float32Array(rw * rh);

  for (let ly = 0; ly < rh; ly++) {
    const py = bounds.y0 + ly + 0.5;
    for (let lx = 0; lx < rw; lx++) {
      const px = bounds.x0 + lx + 0.5;
      if (!pointInPolygon(px, py, outerPoly)) continue;
      if (mouthOpen && innerPoly.length >= 3 && pointInPolygon(px, py, innerPoly)) {
        continue;
      }
      mask[ly * rw + lx] = 1;
    }
  }

  const feathered = featherMaskRegion(mask, rw, rh, featherPx);
  let modified = 0;

  for (let ly = 0; ly < rh; ly++) {
    const y = bounds.y0 + ly;
    for (let lx = 0; lx < rw; lx++) {
      const w = feathered[ly * rw + lx];
      if (w <= 0.03) continue;
      const x = bounds.x0 + lx;
      blendLipPixel(data, (y * width + x) * 4, w, intensity01, targetRgb);
      modified++;
    }
  }

  return modified;
}

function applySingleEyebrowWithLandmarks(
  data: Uint8ClampedArray,
  width: number,
  height: number,
  intensity01: number,
  targetRgb: [number, number, number],
  browPoints: NormalizedPoint[]
): number {
  if (browPoints.length < 3) return 0;
  const poly = toPixelPolygon(browPoints, width, height);
  const rawBounds = computePolygonBounds(poly, width, height, 0);
  const browH = Math.max(3, rawBounds.y1 - rawBounds.y0);
  const featherPx = Math.max(1, Math.min(5, Math.round(browH * 0.24)));
  const bounds = computePolygonBounds(poly, width, height, featherPx + 2);

  // Sample local forehead skin luminance just above the eyebrow to weight real brow hairs vs skin
  const sampleY0 = clampInt(rawBounds.y0 - Math.max(4, Math.round(browH * 1.1)), 0, height - 1);
  const sampleY1 = clampInt(rawBounds.y0 - 2, 0, height - 1);
  let skinLumSum = 0;
  let skinLumCount = 0;
  for (let y = sampleY0; y <= sampleY1; y++) {
    for (let x = rawBounds.x0; x <= rawBounds.x1; x++) {
      const idx = (y * width + x) * 4;
      const r = data[idx];
      const g = data[idx + 1];
      const b = data[idx + 2];
      if (isSkinPixel(r, g, b)) {
        skinLumSum += 0.299 * r + 0.587 * g + 0.114 * b;
        skinLumCount++;
      }
    }
  }
  const refSkinLum = skinLumCount > 0 ? skinLumSum / skinLumCount : 175;

  const rw = bounds.x1 - bounds.x0 + 1;
  const rh = bounds.y1 - bounds.y0 + 1;
  const mask = new Float32Array(rw * rh);

  for (let ly = 0; ly < rh; ly++) {
    const py = bounds.y0 + ly + 0.5;
    for (let lx = 0; lx < rw; lx++) {
      const px = bounds.x0 + lx + 0.5;
      if (pointInPolygon(px, py, poly)) {
        mask[ly * rw + lx] = 1;
      }
    }
  }

  const feathered = featherMaskRegion(mask, rw, rh, featherPx);
  let modified = 0;

  for (let ly = 0; ly < rh; ly++) {
    const y = bounds.y0 + ly;
    for (let lx = 0; lx < rw; lx++) {
      const polyW = feathered[ly * rw + lx];
      if (polyW <= 0.03) continue;
      const x = bounds.x0 + lx;
      const idx = (y * width + x) * 4;
      const lum = 0.299 * data[idx] + 0.587 * data[idx + 1] + 0.114 * data[idx + 2];
      // Darker brow hairs receive full definition; skin gaps between hairs get gentle soft fill
      const hairAffinity = 0.45 + 0.55 * smoothstep(-6, 36, refSkinLum - lum);
      blendEyebrowPixel(data, idx, polyW * hairAffinity, intensity01, targetRgb);
      modified++;
    }
  }

  return modified;
}

function applyLipTintLocalFallback(
  data: Uint8ClampedArray,
  width: number,
  height: number,
  intensity01: number,
  targetRgb: [number, number, number],
  roi: PortraitFaceRoi
): number {
  const box = roi.mouthBox;
  const rw = box.x1 - box.x0 + 1;
  const rh = box.y1 - box.y0 + 1;
  if (rw < 6 || rh < 4) return 0;

  // Sample local cheek/chin skin around the outer edges of mouthBox for accurate lip-vs-skin contrast
  let localCrSum = 0;
  let localRgSum = 0;
  let localCount = 0;
  for (let y = box.y0; y <= box.y1; y++) {
    for (let x = box.x0; x <= box.x1; x++) {
      const nx = (x - box.x0) / Math.max(1, rw - 1);
      const ny = (y - box.y0) / Math.max(1, rh - 1);
      const isBorder = nx < 0.16 || nx > 0.84 || ny < 0.16 || ny > 0.84;
      if (!isBorder) continue;
      const idx = (y * width + x) * 4;
      const r = data[idx];
      const g = data[idx + 1];
      const b = data[idx + 2];
      if (isSkinPixel(r, g, b)) {
        localCrSum += 128 + 0.5 * r - 0.418688 * g - 0.081312 * b;
        localRgSum += r - g;
        localCount++;
      }
    }
  }

  const skinCr = localCount >= 8 ? localCrSum / localCount : roi.skinRef.cr;
  const skinRg = localCount >= 8 ? localRgSum / localCount : roi.skinRef.rgDelta;

  const rawScore = new Float32Array(rw * rh);
  let scoreSum = 0;
  let cxSum = 0;
  let cySum = 0;

  for (let ly = 0; ly < rh; ly++) {
    const y = box.y0 + ly;
    const ny = ((ly + 0.5) / rh - 0.5) * 2;
    for (let lx = 0; lx < rw; lx++) {
      const x = box.x0 + lx;
      const nx = ((lx + 0.5) / rw - 0.5) * 2;
      const ellipseDist = nx * nx + ny * ny;
      if (ellipseDist > 1.05) continue;

      const idx = (y * width + x) * 4;
      const r = data[idx];
      const g = data[idx + 1];
      const b = data[idx + 2];
      const lum = 0.299 * r + 0.587 * g + 0.114 * b;
      const maxC = Math.max(r, g, b);
      const minC = Math.min(r, g, b);
      const sat = maxC > 0 ? (maxC - minC) / maxC : 0;

      // Exclude teeth, deep shadow, and non-warm pixels (blue/white background)
      if (lum > 218 && sat < 0.13) continue;
      if (lum < 26 || r <= g + 4 || r <= b + 4) continue;

      const cr = 128 + 0.5 * r - 0.418688 * g - 0.081312 * b;
      const crBoost = smoothstep(2.5, 13.5, cr - skinCr);
      const rgBoost = smoothstep(5, 22, r - g - skinRg);
      const redness = Math.max(crBoost, rgBoost * 0.9);

      const spatialPrior = 1 - smoothstep(0.55, 1.05, ellipseDist);
      const score = redness * spatialPrior;
      if (score > 0.05) {
        rawScore[ly * rw + lx] = score;
        scoreSum += score;
        cxSum += lx * score;
        cySum += ly * score;
      }
    }
  }

  if (scoreSum < 2) return 0;

  // Refine around detected lip centroid so stray cheek redness doesn't get tinted
  const lipCx = cxSum / scoreSum;
  const lipCy = cySum / scoreSum;
  const radX = Math.max(4, rw * 0.44);
  const radY = Math.max(3, rh * 0.36);

  const mask = new Float32Array(rw * rh);
  for (let ly = 0; ly < rh; ly++) {
    const dy = (ly - lipCy) / radY;
    for (let lx = 0; lx < rw; lx++) {
      const s = rawScore[ly * rw + lx];
      if (s <= 0) continue;
      const dx = (lx - lipCx) / radX;
      const d2 = dx * dx + dy * dy;
      const centerWeight = 1 - smoothstep(0.65, 1.25, d2);
      mask[ly * rw + lx] = s * centerWeight;
    }
  }

  const featherPx = Math.max(1, Math.min(4, Math.round(rh * 0.08)));
  const feathered = featherMaskRegion(mask, rw, rh, featherPx);
  let modified = 0;

  for (let ly = 0; ly < rh; ly++) {
    const y = box.y0 + ly;
    for (let lx = 0; lx < rw; lx++) {
      const w = feathered[ly * rw + lx];
      if (w <= 0.04) continue;
      const x = box.x0 + lx;
      blendLipPixel(data, (y * width + x) * 4, w, intensity01, targetRgb);
      modified++;
    }
  }

  return modified;
}

function applyBrowBoxLocalFallback(
  data: Uint8ClampedArray,
  width: number,
  height: number,
  intensity01: number,
  targetRgb: [number, number, number],
  box: PixelRect,
  fallbackSkinLum: number
): number {
  const rw = box.x1 - box.x0 + 1;
  const rh = box.y1 - box.y0 + 1;
  if (rw < 6 || rh < 4) return 0;

  // Measure local forehead skin luminance just above the brow ROI
  const sampleY0 = clampInt(box.y0 - Math.max(4, Math.round(rh * 0.45)), 0, height - 1);
  const sampleY1 = clampInt(box.y0 - 1, 0, height - 1);
  let skinLumSum = 0;
  let skinLumCount = 0;
  for (let y = sampleY0; y <= sampleY1; y++) {
    for (let x = box.x0; x <= box.x1; x++) {
      const idx = (y * width + x) * 4;
      const r = data[idx];
      const g = data[idx + 1];
      const b = data[idx + 2];
      if (isSkinPixel(r, g, b)) {
        skinLumSum += 0.299 * r + 0.587 * g + 0.114 * b;
        skinLumCount++;
      }
    }
  }
  const refLum = skinLumCount >= 6 ? skinLumSum / skinLumCount : fallbackSkinLum;

  const mask = new Float32Array(rw * rh);
  for (let ly = 0; ly < rh; ly++) {
    const y = box.y0 + ly;
    const ny = ((ly + 0.5) / rh - 0.5) * 2;
    for (let lx = 0; lx < rw; lx++) {
      const x = box.x0 + lx;
      const nx = ((lx + 0.5) / rw - 0.5) * 2;
      // Soft horizontal brow band prior (tapers cleanly at left/right tails & top/bottom)
      const bandDist = nx * nx * 0.85 + ny * ny * 1.15;
      if (bandDist > 1.1) continue;

      const idx = (y * width + x) * 4;
      const r = data[idx];
      const g = data[idx + 1];
      const b = data[idx + 2];
      const lum = 0.299 * r + 0.587 * g + 0.114 * b;

      // Target brow hair pixels noticeably darker than forehead skin
      const darkness = smoothstep(20, 65, refLum - lum);
      if (darkness <= 0.04) continue;

      const spatialPrior = 1 - smoothstep(0.55, 1.1, bandDist);
      mask[ly * rw + lx] = darkness * spatialPrior;
    }
  }

  const featherPx = Math.max(1, Math.min(3, Math.round(rh * 0.1)));
  const feathered = featherMaskRegion(mask, rw, rh, featherPx);
  let modified = 0;

  for (let ly = 0; ly < rh; ly++) {
    const y = box.y0 + ly;
    for (let lx = 0; lx < rw; lx++) {
      const w = feathered[ly * rw + lx];
      if (w <= 0.04) continue;
      const x = box.x0 + lx;
      blendEyebrowPixel(data, (y * width + x) * 4, w, intensity01, targetRgb);
      modified++;
    }
  }

  return modified;
}

/**
 * Applies natural, luminance-preserving lip color & eyebrow color enhancements in-place
 * onto an RGBA portrait buffer. Uses exact MediaPipe polygons when provided, with an
 * automatic local skin-face pixel fallback when offline or unavailable.
 */
export function applyBeautyMakeupToPixels(
  data: Uint8ClampedArray,
  width: number,
  height: number,
  beauty: BeautySettings,
  landmarks?: FaceMakeupLandmarks | null
): MakeupApplyStats {
  const lipIntensity = Math.max(0, Math.min(100, beauty.lipColor ?? 0)) / 100;
  const browIntensity = Math.max(0, Math.min(100, beauty.eyebrowColor ?? 0)) / 100;

  if (lipIntensity <= 0 && browIntensity <= 0) {
    return { lipPixelsModified: 0, eyebrowPixelsModified: 0 };
  }

  let lipPixelsModified = 0;
  let eyebrowPixelsModified = 0;
  let cachedRoi: PortraitFaceRoi | null = null;
  const getRoi = () => {
    if (!cachedRoi) {
      cachedRoi = detectPortraitFaceRoi(data, width, height);
    }
    return cachedRoi;
  };

  if (lipIntensity > 0) {
    const lipRgb = getLipToneRgb(beauty.lipTone);
    if (landmarks && landmarks.outerLips.length >= 3) {
      lipPixelsModified = applyLipTintWithLandmarks(
        data,
        width,
        height,
        lipIntensity,
        lipRgb,
        landmarks
      );
    } else {
      lipPixelsModified = applyLipTintLocalFallback(
        data,
        width,
        height,
        lipIntensity,
        lipRgb,
        getRoi()
      );
    }
  }

  if (browIntensity > 0) {
    const browRgb = getEyebrowToneRgb(beauty.eyebrowTone);
    if (
      landmarks &&
      landmarks.leftEyebrow.length >= 3 &&
      landmarks.rightEyebrow.length >= 3
    ) {
      eyebrowPixelsModified += applySingleEyebrowWithLandmarks(
        data,
        width,
        height,
        browIntensity,
        browRgb,
        landmarks.leftEyebrow
      );
      eyebrowPixelsModified += applySingleEyebrowWithLandmarks(
        data,
        width,
        height,
        browIntensity,
        browRgb,
        landmarks.rightEyebrow
      );
    } else {
      const roi = getRoi();
      eyebrowPixelsModified += applyBrowBoxLocalFallback(
        data,
        width,
        height,
        browIntensity,
        browRgb,
        roi.leftBrowBox,
        roi.skinRef.lum
      );
      eyebrowPixelsModified += applyBrowBoxLocalFallback(
        data,
        width,
        height,
        browIntensity,
        browRgb,
        roi.rightBrowBox,
        roi.skinRef.lum
      );
    }
  }

  return { lipPixelsModified, eyebrowPixelsModified };
}
