import type { CropTransform, FaceAnalysisResult } from '../types/photobooth';

export const POINTS_PER_INCH = 72;
export const MM_PER_INCH = 25.4;
export const PRINT_DPI = 300;
export const MIN_ACCEPTABLE_DPI = 180;

export function mmToPoints(mm: number): number {
  return (mm * POINTS_PER_INCH) / MM_PER_INCH;
}

export function pointsToMm(points: number): number {
  return (points * MM_PER_INCH) / POINTS_PER_INCH;
}

export function mmToPixels(mm: number, dpi: number = PRINT_DPI): number {
  return Math.round((mm / MM_PER_INCH) * dpi);
}

export interface CropRectPx {
  sx: number;
  sy: number;
  sw: number;
  sh: number;
}

/**
 * Computes source rectangle inside an image of (sourceW, sourceH) matching targetAspect (width / height)
 * without stretching the subject's proportions.
 */
export function computeCoverCropRect(
  sourceW: number,
  sourceH: number,
  targetAspect: number,
  zoom: number,
  panX: number,
  panY: number
): CropRectPx {
  const safeZoom = Math.max(1, Math.min(4, zoom));
  const safeAspect = Math.max(0.1, targetAspect);
  const srcAspect = sourceW / Math.max(1, sourceH);

  let baseW: number;
  let baseH: number;
  if (srcAspect > safeAspect) {
    baseH = sourceH;
    baseW = baseH * safeAspect;
  } else {
    baseW = sourceW;
    baseH = baseW / safeAspect;
  }

  const sw = baseW / safeZoom;
  const sh = baseH / safeZoom;

  const maxOffsetX = Math.max(0, (sourceW - sw) / 2);
  const maxOffsetY = Math.max(0, (sourceH - sh) / 2);

  // panX / panY in [-1, 1] shift the crop window
  const clampedPanX = Math.max(-1, Math.min(1, panX));
  const clampedPanY = Math.max(-1, Math.min(1, panY));

  const centerX = sourceW / 2 - clampedPanX * maxOffsetX;
  const centerY = sourceH / 2 - clampedPanY * maxOffsetY;

  const sx = Math.max(0, Math.min(sourceW - sw, centerX - sw / 2));
  const sy = Math.max(0, Math.min(sourceH - sh, centerY - sh / 2));

  return { sx, sy, sw, sh };
}

export function getFlipScale(
  flipHorizontal: boolean = false,
  flipVertical: boolean = false
): { scaleX: 1 | -1; scaleY: 1 | -1 } {
  return {
    scaleX: flipHorizontal ? -1 : 1,
    scaleY: flipVertical ? -1 : 1,
  };
}

export function mapPreviewPointToMaskPoint(
  nx: number,
  ny: number,
  flipHorizontal: boolean = false,
  flipVertical: boolean = false
): { x: number; y: number } {
  const clampedX = Math.max(0, Math.min(1, nx));
  const clampedY = Math.max(0, Math.min(1, ny));
  return {
    x: flipHorizontal ? 1 - clampedX : clampedX,
    y: flipVertical ? 1 - clampedY : clampedY,
  };
}

export function describeFlipMode(
  flipHorizontal: boolean = false,
  flipVertical: boolean = false
): string {
  if (flipHorizontal && flipVertical) return 'Lật ngang & dọc';
  if (flipHorizontal) return 'Lật ngang (đổi chiều)';
  if (flipVertical) return 'Lật dọc (lộn ngược)';
  return 'Ảnh gốc';
}

/**
 * Computes a natural auto-center & straighten CropTransform from detected face landmarks/box.
 */
export function computeAutoCenterTransform(
  face: FaceAnalysisResult,
  sourceW: number,
  sourceH: number,
  targetAspect: number,
  showGuides: boolean = true,
  flipOptions: { flipHorizontal?: boolean; flipVertical?: boolean } = {}
): CropTransform {
  const flipHorizontal = Boolean(flipOptions.flipHorizontal);
  const flipVertical = Boolean(flipOptions.flipVertical);

  if (!face.faceBox || face.faceCount === 0) {
    return {
      zoom: 1,
      rotationDeg: 0,
      flipHorizontal,
      flipVertical,
      panX: 0,
      panY: 0,
      showGuides,
    };
  }

  // Straighten head slightly using eye roll, bounded safely to [-15, 15] deg.
  // An odd number of mirror flips inverts the perceived roll direction.
  const { scaleX, scaleY } = getFlipScale(flipHorizontal, flipVertical);
  const rollSign = scaleX * scaleY === -1 ? 1 : -1;
  const rotationDeg = Math.max(
    -15,
    Math.min(15, Number((rollSign * face.rollDegrees).toFixed(1)))
  );

  // Ideal ID photo framing: face box height occupies ~52% of output height
  const baseCrop = computeCoverCropRect(sourceW, sourceH, targetAspect, 1, 0, 0);
  const faceHeightPx = face.faceBox.height * sourceH;
  const desiredFaceRatio = 0.50;
  const rawZoom = (baseCrop.sh * desiredFaceRatio) / Math.max(1, faceHeightPx);
  const zoom = Number(Math.max(1, Math.min(2.4, rawZoom)).toFixed(2));

  const zoomedCrop = computeCoverCropRect(sourceW, sourceH, targetAspect, zoom, 0, 0);
  const maxOffsetX = Math.max(1, (sourceW - zoomedCrop.sw) / 2);
  const maxOffsetY = Math.max(1, (sourceH - zoomedCrop.sh) / 2);

  // Target center of face slightly above frame center (eye line ~44% from top)
  const faceCenterX = (face.faceBox.x + face.faceBox.width / 2) * sourceW;
  const faceCenterY = (face.faceBox.y + face.faceBox.height * 0.45) * sourceH;
  const desiredCenterY = faceCenterY + zoomedCrop.sh * 0.04;

  const deltaX = sourceW / 2 - faceCenterX;
  const deltaY = sourceH / 2 - desiredCenterY;

  const panX = Number(Math.max(-1, Math.min(1, deltaX / maxOffsetX)).toFixed(3));
  const panY = Number(Math.max(-1, Math.min(1, deltaY / maxOffsetY)).toFixed(3));

  return {
    zoom,
    rotationDeg,
    flipHorizontal,
    flipVertical,
    panX,
    panY,
    showGuides,
  };
}

export interface ResolutionAssessment {
  effectiveDpi: number;
  targetWidthPx: number;
  targetHeightPx: number;
  isLowResolution: boolean;
  level: 'good' | 'acceptable' | 'low';
  message: string;
}

export function assessSourceResolution(
  cropWidthPx: number,
  cropHeightPx: number,
  targetWidthMm: number,
  targetHeightMm: number
): ResolutionAssessment {
  const targetWidthPx = mmToPixels(targetWidthMm, PRINT_DPI);
  const targetHeightPx = mmToPixels(targetHeightMm, PRINT_DPI);

  const dpiX = (cropWidthPx * MM_PER_INCH) / Math.max(1, targetWidthMm);
  const dpiY = (cropHeightPx * MM_PER_INCH) / Math.max(1, targetHeightMm);
  const effectiveDpi = Math.round(Math.min(dpiX, dpiY));

  if (effectiveDpi >= 260) {
    return {
      effectiveDpi,
      targetWidthPx,
      targetHeightPx,
      isLowResolution: false,
      level: 'good',
      message: `Độ phân giải đạt chuẩn in sắc nét (${effectiveDpi} DPI).`,
    };
  }
  if (effectiveDpi >= MIN_ACCEPTABLE_DPI) {
    return {
      effectiveDpi,
      targetWidthPx,
      targetHeightPx,
      isLowResolution: false,
      level: 'acceptable',
      message: `Độ phân giải ở mức khá (${effectiveDpi} DPI), đủ in ảnh thẻ kích thước này.`,
    };
  }
  return {
    effectiveDpi,
    targetWidthPx,
    targetHeightPx,
    isLowResolution: true,
    level: 'low',
    message: `Ảnh nguồn hoặc vùng cắt có độ phân giải thấp (${effectiveDpi} DPI < ${MIN_ACCEPTABLE_DPI} DPI). Nên chụp lại gần hơn hoặc chọn ảnh gốc rõ nét hơn để tránh vỡ hạt khi in.`,
  };
}
