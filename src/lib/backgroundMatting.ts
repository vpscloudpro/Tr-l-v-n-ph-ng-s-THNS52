import { computeCoverCropRect, getFlipScale } from './photoGeometry';
import type { CropTransform } from '../types/photobooth';

function clamp01(v: number): number {
  return v < 0 ? 0 : v > 1 ? 1 : v;
}

function clampByte(v: number): number {
  return v < 0 ? 0 : v > 255 ? 255 : Math.round(v);
}

/**
 * Fast O(N) separable box filter on a Float32Array (2D image of width x height).
 * Exact mean over the clamped window [x-r..x+r] x [y-r..y+r].
 */
export function boxFilterFloat32(
  src: Float32Array,
  width: number,
  height: number,
  radius: number
): Float32Array {
  const r = Math.max(0, Math.floor(radius));
  if (r === 0 || width <= 0 || height <= 0) {
    return new Float32Array(src);
  }

  const temp = new Float32Array(width * height);
  const dst = new Float32Array(width * height);

  // Horizontal pass
  for (let y = 0; y < height; y++) {
    const rowOff = y * width;
    let sum = 0;
    const initEnd = Math.min(width - 1, r);
    for (let x = 0; x <= initEnd; x++) {
      sum += src[rowOff + x];
    }
    for (let x = 0; x < width; x++) {
      const left = Math.max(0, x - r);
      const right = Math.min(width - 1, x + r);
      temp[rowOff + x] = sum / (right - left + 1);

      const nextRight = x + r + 1;
      if (nextRight < width) sum += src[rowOff + nextRight];
      const dropLeft = x - r;
      if (dropLeft >= 0) sum -= src[rowOff + dropLeft];
    }
  }

  // Vertical pass
  for (let x = 0; x < width; x++) {
    let sum = 0;
    const initEnd = Math.min(height - 1, r);
    for (let y = 0; y <= initEnd; y++) {
      sum += temp[y * width + x];
    }
    for (let y = 0; y < height; y++) {
      const top = Math.max(0, y - r);
      const bot = Math.min(height - 1, y + r);
      dst[y * width + x] = sum / (bot - top + 1);

      const nextBot = y + r + 1;
      if (nextBot < height) sum += temp[nextBot * width + x];
      const dropTop = y - r;
      if (dropTop >= 0) sum -= temp[dropTop * width + x];
    }
  }

  return dst;
}

/**
 * Full 3-channel Color Guided Image Filter (He et al., ECCV 2010 / TPAMI 2013).
 * Uses the high-resolution RGB portrait as guidance to snap a coarse neural segmentation
 * probability map onto fine hair strands, ear contours, eyeglasses, and shirt collars.
 */
export function guidedFilterAlpha(
  rgba: Uint8ClampedArray,
  priorAlpha: Float32Array,
  width: number,
  height: number,
  radius: number = 6,
  eps: number = 1e-3
): Float32Array {
  const n = width * height;
  if (n === 0) return new Float32Array(0);

  const I_r = new Float32Array(n);
  const I_g = new Float32Array(n);
  const I_b = new Float32Array(n);

  for (let i = 0; i < n; i++) {
    const p = i * 4;
    I_r[i] = rgba[p] / 255;
    I_g[i] = rgba[p + 1] / 255;
    I_b[i] = rgba[p + 2] / 255;
  }

  const meanR = boxFilterFloat32(I_r, width, height, radius);
  const meanG = boxFilterFloat32(I_g, width, height, radius);
  const meanB = boxFilterFloat32(I_b, width, height, radius);
  const meanP = boxFilterFloat32(priorAlpha, width, height, radius);

  const prodRR = new Float32Array(n);
  const prodRG = new Float32Array(n);
  const prodRB = new Float32Array(n);
  const prodGG = new Float32Array(n);
  const prodGB = new Float32Array(n);
  const prodBB = new Float32Array(n);
  const prodRP = new Float32Array(n);
  const prodGP = new Float32Array(n);
  const prodBP = new Float32Array(n);

  for (let i = 0; i < n; i++) {
    const r = I_r[i];
    const g = I_g[i];
    const b = I_b[i];
    const p = priorAlpha[i];
    prodRR[i] = r * r;
    prodRG[i] = r * g;
    prodRB[i] = r * b;
    prodGG[i] = g * g;
    prodGB[i] = g * b;
    prodBB[i] = b * b;
    prodRP[i] = r * p;
    prodGP[i] = g * p;
    prodBP[i] = b * p;
  }

  const meanRR = boxFilterFloat32(prodRR, width, height, radius);
  const meanRG = boxFilterFloat32(prodRG, width, height, radius);
  const meanRB = boxFilterFloat32(prodRB, width, height, radius);
  const meanGG = boxFilterFloat32(prodGG, width, height, radius);
  const meanGB = boxFilterFloat32(prodGB, width, height, radius);
  const meanBB = boxFilterFloat32(prodBB, width, height, radius);
  const meanRP = boxFilterFloat32(prodRP, width, height, radius);
  const meanGP = boxFilterFloat32(prodGP, width, height, radius);
  const meanBP = boxFilterFloat32(prodBP, width, height, radius);

  const aR = new Float32Array(n);
  const aG = new Float32Array(n);
  const aB = new Float32Array(n);
  const bCoeff = new Float32Array(n);

  for (let i = 0; i < n; i++) {
    const mR = meanR[i];
    const mG = meanG[i];
    const mB = meanB[i];
    const mP = meanP[i];

    // 3x3 symmetric covariance matrix Sigma + eps * I
    const sRR = meanRR[i] - mR * mR + eps;
    const sRG = meanRG[i] - mR * mG;
    const sRB = meanRB[i] - mR * mB;
    const sGG = meanGG[i] - mG * mG + eps;
    const sGB = meanGB[i] - mG * mB;
    const sBB = meanBB[i] - mB * mB + eps;

    const covRP = meanRP[i] - mR * mP;
    const covGP = meanGP[i] - mG * mP;
    const covBP = meanBP[i] - mB * mP;

    // Cofactors of symmetric 3x3 matrix
    const c00 = sGG * sBB - sGB * sGB;
    const c01 = -(sRG * sBB - sGB * sRB);
    const c02 = sRG * sGB - sGG * sRB;
    const c11 = sRR * sBB - sRB * sRB;
    const c12 = -(sRR * sGB - sRG * sRB);
    const c22 = sRR * sGG - sRG * sRG;

    const det = sRR * c00 + sRG * c01 + sRB * c02;
    const invDet = Math.abs(det) > 1e-12 ? 1 / det : 0;

    const ar = (c00 * covRP + c01 * covGP + c02 * covBP) * invDet;
    const ag = (c01 * covRP + c11 * covGP + c12 * covBP) * invDet;
    const ab = (c02 * covRP + c12 * covGP + c22 * covBP) * invDet;

    aR[i] = ar;
    aG[i] = ag;
    aB[i] = ab;
    bCoeff[i] = mP - ar * mR - ag * mG - ab * mB;
  }

  const meanAR = boxFilterFloat32(aR, width, height, radius);
  const meanAG = boxFilterFloat32(aG, width, height, radius);
  const meanAB = boxFilterFloat32(aB, width, height, radius);
  const meanBC = boxFilterFloat32(bCoeff, width, height, radius);

  const out = new Float32Array(n);
  for (let i = 0; i < n; i++) {
    out[i] = clamp01(meanAR[i] * I_r[i] + meanAG[i] * I_g[i] + meanAB[i] * I_b[i] + meanBC[i]);
  }
  return out;
}

/**
 * Combines MediaPipe selfie_multiclass_256x256 confidence masks:
 * [0: background, 1: hair, 2: body-skin, 3: face-skin, 4: clothes, 5: accessories/others]
 * Preserves soft hair wisps while keeping face, skin, and clothes crisp & hole-free.
 */
export function combineMulticlassMasks(
  masks: {
    background: Float32Array;
    hair?: Float32Array;
    bodySkin?: Float32Array;
    faceSkin?: Float32Array;
    clothes?: Float32Array;
    others?: Float32Array;
  },
  length: number
): Float32Array {
  const out = new Float32Array(length);
  const { background, hair, bodySkin, faceSkin, clothes, others } = masks;

  for (let i = 0; i < length; i++) {
    const bg = background[i] ?? 0;
    const hairP = hair ? hair[i] : 0;
    const skinP = (faceSkin ? faceSkin[i] : 0) + (bodySkin ? bodySkin[i] : 0);
    const clothesP = clothes ? clothes[i] : 0;
    const otherP = others ? others[i] : 0;

    // Strong foreground confidence for solid anatomy & attire
    const coreFg = clamp01(skinP + clothesP + otherP);
    // Natural foreground total (1 - bg)
    const invBg = clamp01(1 - bg);

    if (coreFg >= 0.55) {
      // Solid face/neck/clothes interior: lock crisp opacity
      out[i] = Math.max(invBg, clamp01((coreFg - 0.35) / 0.35));
    } else if (hairP >= 0.08) {
      // Hair strands zone: preserve fractional hair matting detail without clipping wisps
      const hairBoost = clamp01(hairP * 1.15 + coreFg);
      out[i] = clamp01(Math.max(invBg, hairBoost));
    } else {
      // Pure transition / background zone
      out[i] = invBg;
    }
  }

  return out;
}

/**
 * Removes detached stray foreground specks (noise islands) and fills tiny enclosed
 * background pinholes inside the subject using 4-connected BFS flood fill.
 */
export function removeSmallMaskIslands(
  alpha: Float32Array,
  width: number,
  height: number,
  minFgFraction: number = 0.004,
  maxHoleFraction: number = 0.045
): Float32Array {
  const n = width * height;
  if (n === 0) return new Float32Array(0);

  const out = new Float32Array(alpha);
  const visited = new Uint8Array(n);
  const queue = new Int32Array(n);

  const minFgPixels = Math.max(12, Math.floor(n * minFgFraction));
  const maxHolePixels = Math.max(12, Math.floor(n * maxHoleFraction));

  // Pass 1: Remove detached tiny foreground islands (keep main subject & large parts)
  const fgComponents: Array<{ pixels: number[]; size: number }> = [];
  for (let i = 0; i < n; i++) {
    if (visited[i] || out[i] < 0.35) continue;
    let head = 0;
    let tail = 0;
    queue[tail++] = i;
    visited[i] = 1;
    const pixels: number[] = [];

    while (head < tail) {
      const curr = queue[head++];
      pixels.push(curr);
      const x = curr % width;
      const y = (curr - x) / width;

      if (x > 0) {
        const nb = curr - 1;
        if (!visited[nb] && out[nb] >= 0.35) {
          visited[nb] = 1;
          queue[tail++] = nb;
        }
      }
      if (x + 1 < width) {
        const nb = curr + 1;
        if (!visited[nb] && out[nb] >= 0.35) {
          visited[nb] = 1;
          queue[tail++] = nb;
        }
      }
      if (y > 0) {
        const nb = curr - width;
        if (!visited[nb] && out[nb] >= 0.35) {
          visited[nb] = 1;
          queue[tail++] = nb;
        }
      }
      if (y + 1 < height) {
        const nb = curr + width;
        if (!visited[nb] && out[nb] >= 0.35) {
          visited[nb] = 1;
          queue[tail++] = nb;
        }
      }
    }

    fgComponents.push({ pixels, size: pixels.length });
  }

  let largestFg = 0;
  for (const comp of fgComponents) {
    if (comp.size > largestFg) largestFg = comp.size;
  }

  for (const comp of fgComponents) {
    if (comp.size < minFgPixels && comp.size < largestFg * 0.25) {
      for (const p of comp.pixels) {
        out[p] = 0;
      }
    }
  }

  // Pass 2: Fill enclosed interior background holes NOT touching top/left/right backdrop borders
  // (protects white shirt collars between dark lapels, bright eyeglasses, and specular reflections)
  visited.fill(0);
  for (let i = 0; i < n; i++) {
    if (visited[i] || out[i] >= 0.5) continue;
    let head = 0;
    let tail = 0;
    queue[tail++] = i;
    visited[i] = 1;
    const pixels: number[] = [];
    let touchesBackdropBorder = false;

    while (head < tail) {
      const curr = queue[head++];
      pixels.push(curr);
      const x = curr % width;
      const y = (curr - x) / width;
      if (x === 0 || x === width - 1 || y === 0) {
        touchesBackdropBorder = true;
      }

      if (x > 0) {
        const nb = curr - 1;
        if (!visited[nb] && out[nb] < 0.5) {
          visited[nb] = 1;
          queue[tail++] = nb;
        }
      }
      if (x + 1 < width) {
        const nb = curr + 1;
        if (!visited[nb] && out[nb] < 0.5) {
          visited[nb] = 1;
          queue[tail++] = nb;
        }
      }
      if (y > 0) {
        const nb = curr - width;
        if (!visited[nb] && out[nb] < 0.5) {
          visited[nb] = 1;
          queue[tail++] = nb;
        }
      }
      if (y + 1 < height) {
        const nb = curr + width;
        if (!visited[nb] && out[nb] < 0.5) {
          visited[nb] = 1;
          queue[tail++] = nb;
        }
      }
    }

    if (!touchesBackdropBorder && pixels.length <= maxHolePixels) {
      for (const p of pixels) {
        out[p] = 1;
      }
    }
  }

  return out;
}

/**
 * Separable 1-pass min (erode) or max (dilate) filter of integer radius.
 */
function morphFilterFloat32(
  src: Float32Array,
  width: number,
  height: number,
  radius: number,
  mode: 'erode' | 'dilate'
): Float32Array {
  const r = Math.max(0, Math.floor(radius));
  if (r === 0) return new Float32Array(src);

  const temp = new Float32Array(width * height);
  const dst = new Float32Array(width * height);
  const isErode = mode === 'erode';

  for (let y = 0; y < height; y++) {
    const rowOff = y * width;
    for (let x = 0; x < width; x++) {
      const x0 = Math.max(0, x - r);
      const x1 = Math.min(width - 1, x + r);
      let best = src[rowOff + x0];
      for (let k = x0 + 1; k <= x1; k++) {
        const v = src[rowOff + k];
        if (isErode ? v < best : v > best) best = v;
      }
      temp[rowOff + x] = best;
    }
  }

  for (let y = 0; y < height; y++) {
    const y0 = Math.max(0, y - r);
    const y1 = Math.min(height - 1, y + r);
    for (let x = 0; x < width; x++) {
      let best = temp[y0 * width + x];
      for (let k = y0 + 1; k <= y1; k++) {
        const v = temp[k * width + x];
        if (isErode ? v < best : v > best) best = v;
      }
      dst[y * width + x] = best;
    }
  }

  return dst;
}

export interface AlphaRefinementOptions {
  /** -3..+3 px: negative chokes edge to remove halo, positive expands to keep thin hair */
  edgeShiftPx: number;
  /** 0..100: tightens fuzzy transition into crisp studio edge */
  edgeCrispness: number;
  /** 0..8 px: subtle edge anti-aliasing / hair feathering */
  featherPx: number;
}

/**
 * Applies non-destructive morphological edge shift, edge crispness curve,
 * and smooth Gaussian-like feathering directly on the alpha channel [0..1].
 */
export function refineAlphaMask(
  alpha: Float32Array,
  width: number,
  height: number,
  options: AlphaRefinementOptions
): Float32Array {
  let current: Float32Array = new Float32Array(alpha);

  // 1. Morphological Edge Shift (supports fractional sub-pixel blending)
  const shift = Math.max(-4, Math.min(4, options.edgeShiftPx));
  if (Math.abs(shift) > 0.05) {
    const mode = shift < 0 ? 'erode' : 'dilate';
    const absShift = Math.abs(shift);
    const ceilR = Math.ceil(absShift);
    const floorR = Math.floor(absShift);
    const frac = absShift - floorR;

    const base = floorR > 0 ? morphFilterFloat32(current, width, height, floorR, mode) : current;
    if (frac > 0.01) {
      const next = morphFilterFloat32(current, width, height, ceilR, mode);
      const blended = new Float32Array(current.length);
      for (let i = 0; i < current.length; i++) {
        blended[i] = base[i] * (1 - frac) + next[i] * frac;
      }
      current = blended;
    } else {
      current = base;
    }
  }

  // 2. Edge Crispness (S-curve contrast around 0.5 preserving smooth anti-aliasing)
  const crisp = Math.max(0, Math.min(100, options.edgeCrispness));
  if (crisp > 0) {
    // Gain from 1.0 (crisp=0) up to 3.4 (crisp=100)
    const gain = 1 + (crisp / 100) * 2.4;
    for (let i = 0; i < current.length; i++) {
      const a = current[i];
      if (a <= 0.005) {
        current[i] = 0;
      } else if (a >= 0.995) {
        current[i] = 1;
      } else {
        const centered = (a - 0.5) * gain + 0.5;
        current[i] = clamp01(centered);
      }
    }
  }

  // 3. Smooth feathering (two-pass box filter approximates Gaussian cleanly without canvas artifacts)
  const feather = Math.max(0, Math.min(10, options.featherPx));
  if (feather > 0.15) {
    const r = Math.max(1, Math.round(feather));
    const pass1 = boxFilterFloat32(current, width, height, r);
    const pass2 = boxFilterFloat32(pass1, width, height, Math.max(1, Math.floor(r * 0.65)));
    const frac = Math.min(1, feather / r);
    if (frac < 0.99) {
      for (let i = 0; i < current.length; i++) {
        current[i] = current[i] * (1 - frac) + pass2[i] * frac;
      }
    } else {
      current = pass2;
    }
  }

  return current;
}

/**
 * Foreground Color Decontamination (Edge Spill / Halo Removal).
 * Semi-transparent edge pixels (hair strands, ears, shoulders) contain blended color from
 * the original backdrop. This estimates pure nearby foreground RGB from confident foreground
 * pixels (alpha >= 0.94) and blends boundary pixels toward it, eliminating color halos.
 */
export function decontaminateEdgeColors(
  rgba: Uint8ClampedArray,
  alpha: Float32Array,
  width: number,
  height: number,
  strengthPercent: number
): void {
  const strength = clamp01(strengthPercent / 100);
  if (strength <= 0.01) return;

  const src = new Uint8ClampedArray(rgba);
  // 8-direction multi-ring offsets (radius 2 and 4) for fast local foreground sampling
  const offsets: Array<[number, number, number]> = [
    [-2, 0, 1.0],
    [2, 0, 1.0],
    [0, -2, 1.0],
    [0, 2, 1.0],
    [-2, -2, 0.85],
    [2, -2, 0.85],
    [-2, 2, 0.85],
    [2, 2, 0.85],
    [-4, 0, 0.55],
    [4, 0, 0.55],
    [0, -4, 0.55],
    [0, 4, 0.55],
    [-4, -4, 0.4],
    [4, -4, 0.4],
    [-4, 4, 0.4],
    [4, 4, 0.4],
  ];

  for (let y = 0; y < height; y++) {
    for (let x = 0; x < width; x++) {
      const idx = y * width + x;
      const a = alpha[idx];
      // Only touch semi-transparent transition pixels; keep solid interior & pure background untouched
      if (a <= 0.02 || a >= 0.94) continue;

      let sumR = 0;
      let sumG = 0;
      let sumB = 0;
      let wSum = 0;

      for (let k = 0; k < offsets.length; k++) {
        const [dx, dy, spatialW] = offsets[k];
        const nx = x + dx;
        const ny = y + dy;
        if (nx < 0 || nx >= width || ny < 0 || ny >= height) continue;
        const nIdx = ny * width + nx;
        const na = alpha[nIdx];
        if (na < 0.9) continue;

        const w = spatialW * na * na;
        const np = nIdx * 4;
        sumR += src[np] * w;
        sumG += src[np + 1] * w;
        sumB += src[np + 2] * w;
        wSum += w;
      }

      if (wSum > 0) {
        const pureR = sumR / wSum;
        const pureG = sumG / wSum;
        const pureB = sumB / wSum;

        // Stronger correction for lower-alpha outer fringe where old background bleed is highest
        const mix = clamp01((1 - a) * 1.15 * strength);
        const p = idx * 4;
        rgba[p] = clampByte(src[p] * (1 - mix) + pureR * mix);
        rgba[p + 1] = clampByte(src[p + 1] * (1 - mix) + pureG * mix);
        rgba[p + 2] = clampByte(src[p + 2] * (1 - mix) + pureB * mix);
      }
    }
  }
}

/**
 * Exact inverse mapping from normalized preview canvas point (nx, ny in [0..1])
 * back to normalized source/mask coordinates [0..1], accounting for flip, rotation,
 * zoom, pan, and target aspect ratio cover crop.
 */
export function mapPreviewPointerToSourceMask(params: {
  previewNx: number;
  previewNy: number;
  sourceWidth: number;
  sourceHeight: number;
  targetAspect: number;
  crop: Pick<
    CropTransform,
    'zoom' | 'panX' | 'panY' | 'rotationDeg' | 'flipHorizontal' | 'flipVertical'
  >;
}): { x: number; y: number } {
  const { previewNx, previewNy, sourceWidth, sourceHeight, targetAspect, crop } = params;

  const rad = (crop.rotationDeg * Math.PI) / 180;
  const absSin = Math.abs(Math.sin(rad));
  const absCos = Math.abs(Math.cos(rad));
  // Compute rotationCoverScale using normalized aspect-matched box (width = targetAspect, height = 1)
  const wNorm = Math.max(0.2, targetAspect);
  const hNorm = 1;
  const rotationCoverScale =
    rad === 0
      ? 1
      : Math.max(
          (wNorm * absCos + hNorm * absSin) / wNorm,
          (wNorm * absSin + hNorm * absCos) / hNorm
        );

  const { scaleX, scaleY } = getFlipScale(crop.flipHorizontal, crop.flipVertical);

  // Center coordinates in aspect-proportional space
  const dx = (previewNx - 0.5) * wNorm;
  const dy = (previewNy - 0.5) * hNorm;

  // Inverse of: rotate(rad) -> scale(rotationCoverScale * scaleX, rotationCoverScale * scaleY)
  // Forward maps local (lx, ly) -> scaled (lx * sX, ly * sY) -> rotated by +rad
  // Inverse rotates by -rad first, then divides by (rotationCoverScale * scaleX / scaleY)
  const cosNeg = Math.cos(-rad);
  const sinNeg = Math.sin(-rad);
  const unrotX = dx * cosNeg - dy * sinNeg;
  const unrotY = dx * sinNeg + dy * cosNeg;

  const localNx = unrotX / (rotationCoverScale * scaleX * wNorm) + 0.5;
  const localNy = unrotY / (rotationCoverScale * scaleY * hNorm) + 0.5;

  const coverCrop = computeCoverCropRect(
    sourceWidth,
    sourceHeight,
    targetAspect,
    crop.zoom,
    crop.panX,
    crop.panY
  );

  const srcX = coverCrop.sx + localNx * coverCrop.sw;
  const srcY = coverCrop.sy + localNy * coverCrop.sh;

  return {
    x: clamp01(srcX / Math.max(1, sourceWidth)),
    y: clamp01(srcY / Math.max(1, sourceHeight)),
  };
}
