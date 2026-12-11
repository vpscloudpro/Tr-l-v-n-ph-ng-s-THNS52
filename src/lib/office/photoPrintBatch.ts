import { PDFDocument, rgb, degrees, type PDFImage } from 'pdf-lib';
import { DEFAULT_BEAUTY, PAPER_SIZES } from '../constants';
import { applyPixelAdjustments } from '../imageProcessor';
import {
  computeCoverCropRect,
  getFlipScale,
  mmToPixels,
  mmToPoints,
  PRINT_DPI,
} from '../photoGeometry';
import { getOrientedPaperDimensions } from '../printLayout';
import type {
  BeautySettings,
  FaceMakeupLandmarks,
  LightingAdjustments,
  PaperId,
  PrintCalibrationSettings,
} from '../../types/photobooth';

export type BatchPhotoSizeId = '4x6' | '5x7' | '6x9' | '10x15' | '13x18';
export type BatchPhotoPaperId = PaperId | '13x18cm' | 'A3';
export type BatchPhotoFitMode = 'cover' | 'contain';
export type BatchPhotoFrameStyle = 'none' | 'border-2' | 'border-4' | 'pola';
export type QuarterRotationDeg = 0 | 90 | 180 | 270;

export interface BatchPhotoEnhanceSettings {
  lighting: LightingAdjustments;
  beauty: BeautySettings;
}

export interface BatchPhotoCropState {
  /** Zoom scale >= 1 (1..4) relative to cover fit */
  zoom: number;
  /** Horizontal pan offset in [-1, 1] (+1 shifts image right, showing left edge) */
  panX: number;
  /** Vertical pan offset in [-1, 1] (+1 shifts image down, showing top edge) */
  panY: number;
  /** Fine straighten rotation in degrees (-15..15) */
  fineRotationDeg: number;
  /** Horizontal flip */
  flipHorizontal: boolean;
  /** Whether the user has manually aligned/cropped this photo */
  customized?: boolean;
}

export const DEFAULT_BATCH_CROP: BatchPhotoCropState = {
  zoom: 1,
  panX: 0,
  panY: 0,
  fineRotationDeg: 0,
  flipHorizontal: false,
  customized: false,
};

export function cloneBatchCrop(
  src?: Partial<BatchPhotoCropState> | null
): BatchPhotoCropState {
  return {
    zoom: Number(Math.max(1, Math.min(4, src?.zoom ?? 1)).toFixed(3)),
    panX: Number(Math.max(-1, Math.min(1, src?.panX ?? 0)).toFixed(4)),
    panY: Number(Math.max(-1, Math.min(1, src?.panY ?? 0)).toFixed(4)),
    fineRotationDeg: Number(Math.max(-15, Math.min(15, src?.fineRotationDeg ?? 0)).toFixed(1)),
    flipHorizontal: Boolean(src?.flipHorizontal),
    customized: Boolean(src?.customized),
  };
}

export function hasCustomCrop(crop?: Partial<BatchPhotoCropState> | null): boolean {
  if (!crop) return false;
  return (
    Boolean(crop.customized) ||
    (crop.zoom ?? 1) > 1.001 ||
    Math.abs(crop.panX ?? 0) > 0.001 ||
    Math.abs(crop.panY ?? 0) > 0.001 ||
    Math.abs(crop.fineRotationDeg ?? 0) > 0.05 ||
    Boolean(crop.flipHorizontal)
  );
}

export function serializeBatchCropKey(crop?: Partial<BatchPhotoCropState> | null): string {
  if (!crop || !hasCustomCrop(crop)) return 'nocrop';
  const c = cloneBatchCrop(crop);
  return `${c.zoom}:${c.panX}:${c.panY}:${c.fineRotationDeg}:${c.flipHorizontal ? 1 : 0}`;
}

export const DEFAULT_BATCH_LIGHTING: LightingAdjustments = {
  brightness: 0,
  contrast: 0,
  exposure: 0,
  saturation: 0,
  temperature: 0,
  highlights: 0,
  shadows: 0,
  sharpness: 0,
};

export const DEFAULT_BATCH_ENHANCE: BatchPhotoEnhanceSettings = {
  lighting: { ...DEFAULT_BATCH_LIGHTING },
  beauty: { ...DEFAULT_BEAUTY },
};

export function cloneBatchEnhance(
  src: BatchPhotoEnhanceSettings = DEFAULT_BATCH_ENHANCE
): BatchPhotoEnhanceSettings {
  return {
    lighting: { ...src.lighting },
    beauty: { ...src.beauty },
  };
}

export function hasActiveEnhance(enhance?: BatchPhotoEnhanceSettings | null): boolean {
  if (!enhance) return false;
  const { lighting, beauty } = enhance;
  return (
    lighting.brightness !== 0 ||
    lighting.contrast !== 0 ||
    lighting.exposure !== 0 ||
    lighting.saturation !== 0 ||
    lighting.temperature !== 0 ||
    lighting.highlights !== 0 ||
    lighting.shadows !== 0 ||
    lighting.sharpness !== 0 ||
    (beauty.intensity ?? 0) > 0 ||
    (beauty.lipColor ?? 0) > 0 ||
    (beauty.eyebrowColor ?? 0) > 0
  );
}

export function serializeBatchEnhanceKey(enhance?: BatchPhotoEnhanceSettings | null): string {
  if (!enhance || !hasActiveEnhance(enhance)) return 'orig';
  const { lighting: l, beauty: b } = enhance;
  return [
    l.brightness,
    l.contrast,
    l.exposure,
    l.saturation,
    l.temperature,
    l.highlights,
    l.shadows,
    l.sharpness,
    b.intensity,
    b.lipColor,
    b.lipTone,
    b.eyebrowColor,
    b.eyebrowTone,
  ].join(':');
}

export interface BatchPhotoSizeSpec {
  id: BatchPhotoSizeId;
  name: string;
  shortName: string;
  widthMm: number;
  heightMm: number;
  note: string;
}

export interface BatchPhotoPaperSpec {
  id: BatchPhotoPaperId;
  name: string;
  shortName: string;
  widthMm: number;
  heightMm: number;
  description: string;
  inheritedFromPhotobooth: boolean;
}

export interface BatchPrintPhotoItem {
  id: string;
  name: string;
  dataUrl: string;
  width: number;
  height: number;
  copies: number;
  rotationDeg: QuarterRotationDeg;
  fileSize?: number;
  /** Optional per-photo lighting & beauty override (falls back to global enhance when undefined) */
  customEnhance?: BatchPhotoEnhanceSettings;
  /** Optional manual alignment & crop state for photos whose aspect ratio differs from print size */
  crop?: BatchPhotoCropState;
}

export interface BatchPhotoPrintOptions {
  sizeId: BatchPhotoSizeId;
  paperId: BatchPhotoPaperId;
  orientation: 'portrait' | 'landscape';
  autoRotateGrid: boolean;
  autoMatchPhotoOrientation: boolean;
  fitMode: BatchPhotoFitMode;
  frameStyle: BatchPhotoFrameStyle;
  marginMm: number;
  gapMm: number;
  innerBorderMm: number;
  showCutMarks: boolean;
}

export interface SlotFrameInsetsMm {
  topMm: number;
  rightMm: number;
  bottomMm: number;
  leftMm: number;
  hasFrame: boolean;
  isPolaroid: boolean;
}

export interface AspectMismatchAssessment {
  photoAspect: number;
  targetAspect: number;
  mismatchRatio: number;
  cropLossPercent: number;
  isMismatch: boolean;
  direction: 'match' | 'crop-sides' | 'crop-top-bottom';
}

export interface BatchPlacedPhotoSlot {
  slotIndex: number;
  pageIndex: number;
  row: number;
  col: number;
  photoId: string;
  photoIndex: number;
  copyIndex: number;
  photoName: string;
  xMm: number;
  yMm: number;
  widthMm: number;
  heightMm: number;
  gridRotated90: boolean;
  effectiveRotationDeg: QuarterRotationDeg;
}

export interface BatchPhotoPrintPage {
  pageIndex: number;
  paperWidthMm: number;
  paperHeightMm: number;
  printableWidthMm: number;
  printableHeightMm: number;
  rows: number;
  cols: number;
  slots: BatchPlacedPhotoSlot[];
}

export interface BatchPhotoPrintLayoutResult {
  paperWidthMm: number;
  paperHeightMm: number;
  slotWidthMm: number;
  slotHeightMm: number;
  gridRotated90: boolean;
  colsPerPage: number;
  rowsPerPage: number;
  capacityPerPage: number;
  totalPhotos: number;
  totalPages: number;
  pages: BatchPhotoPrintPage[];
  fits: boolean;
  errorMessage?: string;
}

export interface PreparedSlotVisual {
  dataUrl: string;
  /** True when slot effectiveRotationDeg and inner crop framing are already baked into dataUrl */
  bakedSlotTransform: boolean;
}

export const PHOTO_PRINT_SIZES: BatchPhotoSizeSpec[] = [
  {
    id: '4x6',
    name: '4×6 cm',
    shortName: '4×6',
    widthMm: 40,
    heightMm: 60,
    note: 'Ảnh thẻ lớn, ảnh ví, hồ sơ',
  },
  {
    id: '5x7',
    name: '5×7 cm',
    shortName: '5×7',
    widthMm: 50,
    heightMm: 70,
    note: 'Ảnh mini để bàn, ảnh lưu niệm nhỏ',
  },
  {
    id: '6x9',
    name: '6×9 cm',
    shortName: '6×9',
    widthMm: 60,
    heightMm: 90,
    note: 'Ảnh ví, album bỏ túi, Polaroid gọn',
  },
  {
    id: '10x15',
    name: '10×15 cm',
    shortName: '10×15',
    widthMm: 100,
    heightMm: 150,
    note: 'Chuẩn 4R (CP1) · Ảnh gia đình, du lịch phổ biến nhất',
  },
  {
    id: '13x18',
    name: '13×18 cm',
    shortName: '13×18',
    widthMm: 130,
    heightMm: 180,
    note: 'Chuẩn 5R (CP2) · Ảnh để khung, chân dung, sự kiện',
  },
];

export const PHOTO_PRINT_SIZE_MAP: Record<BatchPhotoSizeId, BatchPhotoSizeSpec> =
  PHOTO_PRINT_SIZES.reduce(
    (acc, item) => {
      acc[item.id] = item;
      return acc;
    },
    {} as Record<BatchPhotoSizeId, BatchPhotoSizeSpec>
  );

export const PHOTO_PRINT_PAPERS: Record<BatchPhotoPaperId, BatchPhotoPaperSpec> = {
  A4: {
    id: 'A4',
    name: PAPER_SIZES.A4.name,
    shortName: 'A4',
    widthMm: PAPER_SIZES.A4.widthMm,
    heightMm: PAPER_SIZES.A4.heightMm,
    description: '210 × 297 mm · Dàn nhiều ảnh 4×6 đến 13×18 trên 1 tờ',
    inheritedFromPhotobooth: true,
  },
  A5: {
    id: 'A5',
    name: PAPER_SIZES.A5.name,
    shortName: 'A5',
    widthMm: PAPER_SIZES.A5.widthMm,
    heightMm: PAPER_SIZES.A5.heightMm,
    description: '148 × 210 mm · Phù hợp in 1 ảnh 10×15/13×18 hoặc nhiều ảnh nhỏ',
    inheritedFromPhotobooth: true,
  },
  A6: {
    id: 'A6',
    name: PAPER_SIZES.A6.name,
    shortName: 'A6',
    widthMm: PAPER_SIZES.A6.widthMm,
    heightMm: PAPER_SIZES.A6.heightMm,
    description: '105 × 148 mm · Giấy ảnh cỡ nhỏ / bưu thiếp',
    inheritedFromPhotobooth: true,
  },
  '10x15cm': {
    id: '10x15cm',
    name: PAPER_SIZES['10x15cm'].name,
    shortName: '10×15',
    widthMm: PAPER_SIZES['10x15cm'].widthMm,
    heightMm: PAPER_SIZES['10x15cm'].heightMm,
    description: '100 × 150 mm · Giấy ảnh CP1 / 4R (khớp tràn lề ảnh 10×15)',
    inheritedFromPhotobooth: true,
  },
  '4x6in': {
    id: '4x6in',
    name: PAPER_SIZES['4x6in'].name,
    shortName: '4×6"',
    widthMm: PAPER_SIZES['4x6in'].widthMm,
    heightMm: PAPER_SIZES['4x6in'].heightMm,
    description: '101.6 × 152.4 mm · Giấy ảnh 4×6 inch chuẩn máy in ảnh mini',
    inheritedFromPhotobooth: true,
  },
  '13x18cm': {
    id: '13x18cm',
    name: 'Khổ 13×18 cm',
    shortName: '13×18',
    widthMm: 130,
    heightMm: 180,
    description: '130 × 180 mm · Giấy ảnh CP2 / 5R (khớp tràn lề ảnh 13×18)',
    inheritedFromPhotobooth: false,
  },
  A3: {
    id: 'A3',
    name: 'Khổ A3',
    shortName: 'A3',
    widthMm: 297,
    heightMm: 420,
    description: '297 × 420 mm · Dàn số lượng lớn (tối đa 4 ảnh 13×18 hoặc 8 ảnh 10×15)',
    inheritedFromPhotobooth: false,
  },
};

export const PHOTO_PRINT_PAPER_ORDER: BatchPhotoPaperId[] = [
  'A4',
  'A5',
  'A6',
  '10x15cm',
  '4x6in',
  '13x18cm',
  'A3',
];

export const DEFAULT_BATCH_PHOTO_PRINT_OPTIONS: BatchPhotoPrintOptions = {
  sizeId: '10x15',
  paperId: 'A4',
  orientation: 'portrait',
  autoRotateGrid: true,
  autoMatchPhotoOrientation: true,
  fitMode: 'cover',
  frameStyle: 'none',
  marginMm: 5,
  gapMm: 2,
  innerBorderMm: 0,
  showCutMarks: true,
};

export function getPhotoPrintSize(id: BatchPhotoSizeId): BatchPhotoSizeSpec {
  return PHOTO_PRINT_SIZE_MAP[id] ?? PHOTO_PRINT_SIZE_MAP['10x15'];
}

export function getPhotoPrintPaper(id: BatchPhotoPaperId): BatchPhotoPaperSpec {
  return PHOTO_PRINT_PAPERS[id] ?? PHOTO_PRINT_PAPERS.A4;
}

export function getEffectivePhotoEnhance(
  photo: Pick<BatchPrintPhotoItem, 'customEnhance'>,
  globalEnhance?: BatchPhotoEnhanceSettings | null
): BatchPhotoEnhanceSettings {
  if (photo.customEnhance) {
    return photo.customEnhance;
  }
  return globalEnhance ?? DEFAULT_BATCH_ENHANCE;
}

export function normalizeQuarterRotation(deg: number): QuarterRotationDeg {
  const normalized = ((Math.round(deg / 90) * 90) % 360 + 360) % 360;
  if (normalized === 90 || normalized === 180 || normalized === 270) {
    return normalized;
  }
  return 0;
}

/**
 * Computes exact physical white frame insets (top, right, bottom, left in mm) for a placed slot.
 */
export function computeSlotFrameInsetsMm(params: {
  slotWidthMm: number;
  slotHeightMm: number;
  frameStyle?: BatchPhotoFrameStyle;
  innerBorderMm?: number;
  effectiveRotationDeg?: QuarterRotationDeg;
}): SlotFrameInsetsMm {
  const safeW = Math.max(1, params.slotWidthMm);
  const safeH = Math.max(1, params.slotHeightMm);
  const style: BatchPhotoFrameStyle =
    params.frameStyle ??
    ((params.innerBorderMm ?? 0) >= 4
      ? 'border-4'
      : (params.innerBorderMm ?? 0) > 0
        ? 'border-2'
        : 'none');

  if (style === 'none') {
    const legacy = Math.min(Math.min(safeW, safeH) * 0.2, Math.max(0, params.innerBorderMm ?? 0));
    if (legacy > 0) {
      return {
        topMm: legacy,
        rightMm: legacy,
        bottomMm: legacy,
        leftMm: legacy,
        hasFrame: true,
        isPolaroid: false,
      };
    }
    return { topMm: 0, rightMm: 0, bottomMm: 0, leftMm: 0, hasFrame: false, isPolaroid: false };
  }

  if (style === 'border-2' || style === 'border-4') {
    const raw = style === 'border-4' ? 4 : 2;
    const clamped = Number(Math.min(Math.min(safeW, safeH) * 0.2, raw).toFixed(3));
    return {
      topMm: clamped,
      rightMm: clamped,
      bottomMm: clamped,
      leftMm: clamped,
      hasFrame: true,
      isPolaroid: false,
    };
  }

  const rot = normalizeQuarterRotation(params.effectiveRotationDeg ?? 0);
  const isSideways = rot === 90 || rot === 270;
  const visualW = isSideways ? safeH : safeW;
  const visualH = isSideways ? safeW : safeH;

  const sideMm = Number(
    Math.max(2.5, Math.min(9, Math.min(visualW, visualH) * 0.065)).toFixed(3)
  );
  const chinMm = Number(
    Math.max(9, Math.min(36, visualH * 0.22)).toFixed(3)
  );

  if (rot === 90) {
    return {
      topMm: sideMm,
      rightMm: sideMm,
      bottomMm: sideMm,
      leftMm: chinMm,
      hasFrame: true,
      isPolaroid: true,
    };
  }
  if (rot === 180) {
    return {
      topMm: chinMm,
      rightMm: sideMm,
      bottomMm: sideMm,
      leftMm: sideMm,
      hasFrame: true,
      isPolaroid: true,
    };
  }
  if (rot === 270) {
    return {
      topMm: sideMm,
      rightMm: chinMm,
      bottomMm: sideMm,
      leftMm: sideMm,
      hasFrame: true,
      isPolaroid: true,
    };
  }
  return {
    topMm: sideMm,
    rightMm: sideMm,
    bottomMm: chinMm,
    leftMm: sideMm,
    hasFrame: true,
    isPolaroid: true,
  };
}

export function computeEffectivePhotoRotationDeg(params: {
  photoWidth: number;
  photoHeight: number;
  userRotationDeg: QuarterRotationDeg;
  slotWidthMm: number;
  slotHeightMm: number;
  autoMatchPhotoOrientation: boolean;
}): QuarterRotationDeg {
  const baseRot = normalizeQuarterRotation(params.userRotationDeg);
  if (!params.autoMatchPhotoOrientation) {
    return baseRot;
  }

  const swapSource = baseRot === 90 || baseRot === 270;
  const effW = swapSource ? Math.max(1, params.photoHeight) : Math.max(1, params.photoWidth);
  const effH = swapSource ? Math.max(1, params.photoWidth) : Math.max(1, params.photoHeight);

  const photoRatio = Math.max(effW, effH) / Math.min(effW, effH);
  const slotRatio =
    Math.max(params.slotWidthMm, params.slotHeightMm) /
    Math.max(0.01, Math.min(params.slotWidthMm, params.slotHeightMm));

  if (photoRatio <= 1.05 || slotRatio <= 1.05) {
    return baseRot;
  }

  const photoIsLandscape = effW > effH;
  const slotIsLandscape = params.slotWidthMm > params.slotHeightMm;

  if (photoIsLandscape !== slotIsLandscape) {
    return normalizeQuarterRotation(baseRot + 90);
  }
  return baseRot;
}

/**
 * Computes the visual inner photo window dimensions (upright in user's viewing orientation)
 * and detects whether the source photo's aspect ratio differs from the target print frame.
 */
export function assessPhotoSlotAspectMismatch(params: {
  photoWidth: number;
  photoHeight: number;
  userRotationDeg: QuarterRotationDeg;
  slotWidthMm: number;
  slotHeightMm: number;
  frameStyle: BatchPhotoFrameStyle;
  innerBorderMm: number;
  autoMatchPhotoOrientation: boolean;
}): AspectMismatchAssessment {
  const effectiveRot = computeEffectivePhotoRotationDeg({
    photoWidth: params.photoWidth,
    photoHeight: params.photoHeight,
    userRotationDeg: params.userRotationDeg,
    slotWidthMm: params.slotWidthMm,
    slotHeightMm: params.slotHeightMm,
    autoMatchPhotoOrientation: params.autoMatchPhotoOrientation,
  });

  const insets = computeSlotFrameInsetsMm({
    slotWidthMm: params.slotWidthMm,
    slotHeightMm: params.slotHeightMm,
    frameStyle: params.frameStyle,
    innerBorderMm: params.innerBorderMm,
    effectiveRotationDeg: effectiveRot,
  });

  const innerSlotW = Math.max(1, params.slotWidthMm - insets.leftMm - insets.rightMm);
  const innerSlotH = Math.max(1, params.slotHeightMm - insets.topMm - insets.bottomMm);

  // Express both source and target window in the photo's upright viewing orientation
  const userSwap = params.userRotationDeg === 90 || params.userRotationDeg === 270;
  const viewPhotoW = userSwap ? Math.max(1, params.photoHeight) : Math.max(1, params.photoWidth);
  const viewPhotoH = userSwap ? Math.max(1, params.photoWidth) : Math.max(1, params.photoHeight);

  const autoExtraRot = normalizeQuarterRotation(effectiveRot - params.userRotationDeg);
  const windowSwap = autoExtraRot === 90 || autoExtraRot === 270;
  const viewWinW = windowSwap ? innerSlotH : innerSlotW;
  const viewWinH = windowSwap ? innerSlotW : innerSlotH;

  const photoAspect = viewPhotoW / viewPhotoH;
  const targetAspect = viewWinW / viewWinH;
  const mismatchRatio = Math.max(photoAspect / targetAspect, targetAspect / photoAspect);
  const cropLossPercent = Math.max(0, Math.round((1 - 1 / mismatchRatio) * 100));
  const isMismatch = mismatchRatio > 1.05;

  const direction: AspectMismatchAssessment['direction'] = !isMismatch
    ? 'match'
    : photoAspect > targetAspect
      ? 'crop-sides'
      : 'crop-top-bottom';

  return {
    photoAspect: Number(photoAspect.toFixed(3)),
    targetAspect: Number(targetAspect.toFixed(3)),
    mismatchRatio: Number(mismatchRatio.toFixed(3)),
    cropLossPercent,
    isMismatch,
    direction,
  };
}

/**
 * Computes the upright photo window aspect ratio (width / height as seen by the user holding
 * the photo right-side-up) for the manual interactive crop editor.
 */
export function computeVisualCropWindowMm(params: {
  photoWidth: number;
  photoHeight: number;
  userRotationDeg: QuarterRotationDeg;
  slotWidthMm: number;
  slotHeightMm: number;
  frameStyle: BatchPhotoFrameStyle;
  innerBorderMm: number;
  autoMatchPhotoOrientation: boolean;
}): {
  cardWidthMm: number;
  cardHeightMm: number;
  windowWidthMm: number;
  windowHeightMm: number;
  insetsVisual: { topMm: number; rightMm: number; bottomMm: number; leftMm: number };
  isPolaroid: boolean;
  hasFrame: boolean;
} {
  const effectiveRot = computeEffectivePhotoRotationDeg({
    photoWidth: params.photoWidth,
    photoHeight: params.photoHeight,
    userRotationDeg: params.userRotationDeg,
    slotWidthMm: params.slotWidthMm,
    slotHeightMm: params.slotHeightMm,
    autoMatchPhotoOrientation: params.autoMatchPhotoOrientation,
  });

  const autoExtraRot = normalizeQuarterRotation(effectiveRot - params.userRotationDeg);
  const swapCard = autoExtraRot === 90 || autoExtraRot === 270;
  const cardWidthMm = swapCard ? params.slotHeightMm : params.slotWidthMm;
  const cardHeightMm = swapCard ? params.slotWidthMm : params.slotHeightMm;

  // In visual upright orientation, the photo's bottom is ALWAYS the bottom edge (effectiveRotationDeg = 0)
  const visualInsets = computeSlotFrameInsetsMm({
    slotWidthMm: cardWidthMm,
    slotHeightMm: cardHeightMm,
    frameStyle: params.frameStyle,
    innerBorderMm: params.innerBorderMm,
    effectiveRotationDeg: 0,
  });

  return {
    cardWidthMm,
    cardHeightMm,
    windowWidthMm: Math.max(1, cardWidthMm - visualInsets.leftMm - visualInsets.rightMm),
    windowHeightMm: Math.max(1, cardHeightMm - visualInsets.topMm - visualInsets.bottomMm),
    insetsVisual: {
      topMm: visualInsets.topMm,
      rightMm: visualInsets.rightMm,
      bottomMm: visualInsets.bottomMm,
      leftMm: visualInsets.leftMm,
    },
    isPolaroid: visualInsets.isPolaroid,
    hasFrame: visualInsets.hasFrame,
  };
}

/**
 * Pure 1:1 pointer drag math for the interactive manual crop editor.
 * Dragging the pointer right/down shifts the photo right/down by exact pixel displacement.
 */
export function applyDragDeltaToBatchCrop(params: {
  crop: BatchPhotoCropState;
  deltaXPx: number;
  deltaYPx: number;
  windowWidthPx: number;
  windowHeightPx: number;
  sourceWidth: number;
  sourceHeight: number;
}): BatchPhotoCropState {
  const safeWinW = Math.max(1, params.windowWidthPx);
  const safeWinH = Math.max(1, params.windowHeightPx);
  const safeSrcW = Math.max(1, params.sourceWidth);
  const safeSrcH = Math.max(1, params.sourceHeight);
  const targetAspect = safeWinW / safeWinH;

  const rect = computeCoverCropRect(
    safeSrcW,
    safeSrcH,
    targetAspect,
    params.crop.zoom,
    params.crop.panX,
    params.crop.panY
  );

  const scale = safeWinW / Math.max(1, rect.sw);
  const maxOffsetX = Math.max(0, (safeSrcW - rect.sw) / 2);
  const maxOffsetY = Math.max(0, (safeSrcH - rect.sh) / 2);

  // Flip horizontal inverts horizontal drag delta relative to source image coordinates
  const dragSignX = params.crop.flipHorizontal ? -1 : 1;

  const nextPanX =
    maxOffsetX > 0.5
      ? params.crop.panX + (dragSignX * params.deltaXPx) / (scale * maxOffsetX)
      : 0;
  const nextPanY =
    maxOffsetY > 0.5
      ? params.crop.panY + params.deltaYPx / (scale * maxOffsetY)
      : 0;

  return cloneBatchCrop({
    ...params.crop,
    panX: nextPanX,
    panY: nextPanY,
    customized: true,
  });
}

function computeGridFit(
  printableW: number,
  printableH: number,
  itemW: number,
  itemH: number,
  gap: number
): { cols: number; rows: number } {
  if (itemW <= 0 || itemH <= 0 || printableW + 1e-5 < itemW || printableH + 1e-5 < itemH) {
    return { cols: 0, rows: 0 };
  }
  const cols = Math.floor((printableW + gap + 1e-5) / (itemW + gap));
  const rows = Math.floor((printableH + gap + 1e-5) / (itemH + gap));
  return { cols: Math.max(0, cols), rows: Math.max(0, rows) };
}

export function recommendMarginForPaperAndSize(
  paperId: BatchPhotoPaperId,
  sizeId: BatchPhotoSizeId,
  currentMarginMm: number
): { marginMm: number; autoBorderless: boolean } {
  const paper = getPhotoPrintPaper(paperId);
  const size = getPhotoPrintSize(sizeId);
  const pMin = Math.min(paper.widthMm, paper.heightMm);
  const pMax = Math.max(paper.widthMm, paper.heightMm);
  const sMin = Math.min(size.widthMm, size.heightMm);
  const sMax = Math.max(size.widthMm, size.heightMm);

  const fitsWithCurrentMargin =
    pMin - currentMarginMm * 2 + 1e-5 >= sMin && pMax - currentMarginMm * 2 + 1e-5 >= sMax;
  if (fitsWithCurrentMargin) {
    return { marginMm: currentMarginMm, autoBorderless: false };
  }

  const fitsBorderless = pMin + 1e-5 >= sMin && pMax + 1e-5 >= sMax;
  if (fitsBorderless) {
    return { marginMm: 0, autoBorderless: true };
  }

  return { marginMm: currentMarginMm, autoBorderless: false };
}

export function computeBatchSlotCapacity(params: {
  paperId: BatchPhotoPaperId;
  sizeId: BatchPhotoSizeId;
  orientation: 'portrait' | 'landscape';
  marginMm: number;
  gapMm: number;
  autoRotateGrid: boolean;
  calibration?: PrintCalibrationSettings;
}): {
  cols: number;
  rows: number;
  capacityPerPage: number;
  gridRotated90: boolean;
  slotWidthMm: number;
  slotHeightMm: number;
  paperWidthMm: number;
  paperHeightMm: number;
} {
  const paper = getPhotoPrintPaper(params.paperId);
  const size = getPhotoPrintSize(params.sizeId);
  const { widthMm: paperWidthMm, heightMm: paperHeightMm } = getOrientedPaperDimensions(
    paper,
    params.orientation
  );

  const scaleX =
    params.calibration?.scaleX &&
    params.calibration.scaleX > 0.5 &&
    params.calibration.scaleX < 1.5
      ? params.calibration.scaleX
      : 1;
  const scaleY =
    params.calibration?.scaleY &&
    params.calibration.scaleY > 0.5 &&
    params.calibration.scaleY < 1.5
      ? params.calibration.scaleY
      : 1;

  const marginMm = Math.max(0, params.marginMm);
  const gapMm = Math.max(0, params.gapMm);
  const printableW = Math.max(0, paperWidthMm - marginMm * 2);
  const printableH = Math.max(0, paperHeightMm - marginMm * 2);

  const normalW = size.widthMm * scaleX;
  const normalH = size.heightMm * scaleY;
  const rotW = size.heightMm * scaleX;
  const rotH = size.widthMm * scaleY;

  const normalFit = computeGridFit(printableW, printableH, normalW, normalH, gapMm);
  const rotatedFit = computeGridFit(printableW, printableH, rotW, rotH, gapMm);

  const normalCap = normalFit.cols * normalFit.rows;
  const rotCap = rotatedFit.cols * rotatedFit.rows;

  const useRotated = params.autoRotateGrid && rotCap > normalCap;
  const chosenFit = useRotated ? rotatedFit : normalFit;
  const slotWidthMm = Number((useRotated ? rotW : normalW).toFixed(3));
  const slotHeightMm = Number((useRotated ? rotH : normalH).toFixed(3));

  return {
    cols: chosenFit.cols,
    rows: chosenFit.rows,
    capacityPerPage: chosenFit.cols * chosenFit.rows,
    gridRotated90: useRotated,
    slotWidthMm,
    slotHeightMm,
    paperWidthMm,
    paperHeightMm,
  };
}

export function calculateBatchPhotoPrintLayout(
  items: BatchPrintPhotoItem[],
  options: BatchPhotoPrintOptions,
  calibration?: PrintCalibrationSettings
): BatchPhotoPrintLayoutResult {
  const cap = computeBatchSlotCapacity({
    paperId: options.paperId,
    sizeId: options.sizeId,
    orientation: options.orientation,
    marginMm: options.marginMm,
    gapMm: options.gapMm,
    autoRotateGrid: options.autoRotateGrid,
    calibration,
  });

  const marginMm = Math.max(0, options.marginMm);
  const gapMm = Math.max(0, options.gapMm);
  const offsetX = calibration?.offsetXMm ?? 0;
  const offsetY = calibration?.offsetYMm ?? 0;
  const printableWidthMm = Math.max(0, cap.paperWidthMm - marginMm * 2);
  const printableHeightMm = Math.max(0, cap.paperHeightMm - marginMm * 2);

  const expanded: Array<{
    photo: BatchPrintPhotoItem;
    photoIndex: number;
    copyIndex: number;
  }> = [];

  items.forEach((photo, photoIndex) => {
    const copies = Math.max(0, Math.min(200, Math.floor(photo.copies)));
    for (let c = 0; c < copies; c++) {
      expanded.push({ photo, photoIndex, copyIndex: c });
    }
  });

  if (cap.capacityPerPage <= 0) {
    return {
      paperWidthMm: cap.paperWidthMm,
      paperHeightMm: cap.paperHeightMm,
      slotWidthMm: cap.slotWidthMm,
      slotHeightMm: cap.slotHeightMm,
      gridRotated90: cap.gridRotated90,
      colsPerPage: 0,
      rowsPerPage: 0,
      capacityPerPage: 0,
      totalPhotos: expanded.length,
      totalPages: 0,
      pages: [],
      fits: false,
      errorMessage: `Khổ ảnh ${getPhotoPrintSize(options.sizeId).name} không vừa khổ giấy ${getPhotoPrintPaper(options.paperId).shortName} với lề ${marginMm} mm. Hãy giảm lề về 0 mm hoặc chọn khổ giấy lớn hơn (A5, A4, A3).`,
    };
  }

  if (expanded.length === 0) {
    return {
      paperWidthMm: cap.paperWidthMm,
      paperHeightMm: cap.paperHeightMm,
      slotWidthMm: cap.slotWidthMm,
      slotHeightMm: cap.slotHeightMm,
      gridRotated90: cap.gridRotated90,
      colsPerPage: cap.cols,
      rowsPerPage: cap.rows,
      capacityPerPage: cap.capacityPerPage,
      totalPhotos: 0,
      totalPages: 0,
      pages: [],
      fits: true,
    };
  }

  const totalPages = Math.ceil(expanded.length / cap.capacityPerPage);
  const pages: BatchPhotoPrintPage[] = [];

  for (let pageIndex = 0; pageIndex < totalPages; pageIndex++) {
    const startIdx = pageIndex * cap.capacityPerPage;
    const pageEntries = expanded.slice(startIdx, startIdx + cap.capacityPerPage);
    const countOnPage = pageEntries.length;

    const usedCols = Math.min(cap.cols, countOnPage);
    const usedRows = Math.ceil(countOnPage / cap.cols);

    const gridW = usedCols * cap.slotWidthMm + Math.max(0, usedCols - 1) * gapMm;
    const gridH = usedRows * cap.slotHeightMm + Math.max(0, usedRows - 1) * gapMm;

    const rawStartX = marginMm + (printableWidthMm - gridW) / 2 + offsetX;
    const rawStartY = marginMm + (printableHeightMm - gridH) / 2 + offsetY;

    const startX = Math.max(marginMm, Math.min(cap.paperWidthMm - marginMm - gridW, rawStartX));
    const startY = Math.max(marginMm, Math.min(cap.paperHeightMm - marginMm - gridH, rawStartY));

    const slots: BatchPlacedPhotoSlot[] = pageEntries.map((entry, i) => {
      const row = Math.floor(i / cap.cols);
      const col = i % cap.cols;

      const itemsInThisRow =
        row === usedRows - 1 ? countOnPage - row * cap.cols : usedCols;
      const rowWidth = itemsInThisRow * cap.slotWidthMm + Math.max(0, itemsInThisRow - 1) * gapMm;
      const rowStartX = marginMm + (printableWidthMm - rowWidth) / 2 + offsetX;
      const clampedRowStartX = Math.max(
        marginMm,
        Math.min(cap.paperWidthMm - marginMm - rowWidth, rowStartX)
      );

      const xMm =
        (usedRows === 1 || itemsInThisRow < usedCols ? clampedRowStartX : startX) +
        col * (cap.slotWidthMm + gapMm);
      const yMm = startY + row * (cap.slotHeightMm + gapMm);

      const effectiveRotationDeg = computeEffectivePhotoRotationDeg({
        photoWidth: entry.photo.width,
        photoHeight: entry.photo.height,
        userRotationDeg: entry.photo.rotationDeg,
        slotWidthMm: cap.slotWidthMm,
        slotHeightMm: cap.slotHeightMm,
        autoMatchPhotoOrientation: options.autoMatchPhotoOrientation,
      });

      return {
        slotIndex: startIdx + i,
        pageIndex,
        row,
        col,
        photoId: entry.photo.id,
        photoIndex: entry.photoIndex,
        copyIndex: entry.copyIndex,
        photoName: entry.photo.name,
        xMm: Number(xMm.toFixed(3)),
        yMm: Number(yMm.toFixed(3)),
        widthMm: cap.slotWidthMm,
        heightMm: cap.slotHeightMm,
        gridRotated90: cap.gridRotated90,
        effectiveRotationDeg,
      };
    });

    pages.push({
      pageIndex,
      paperWidthMm: cap.paperWidthMm,
      paperHeightMm: cap.paperHeightMm,
      printableWidthMm,
      printableHeightMm,
      rows: usedRows,
      cols: usedCols,
      slots,
    });
  }

  return {
    paperWidthMm: cap.paperWidthMm,
    paperHeightMm: cap.paperHeightMm,
    slotWidthMm: cap.slotWidthMm,
    slotHeightMm: cap.slotHeightMm,
    gridRotated90: cap.gridRotated90,
    colsPerPage: cap.cols,
    rowsPerPage: cap.rows,
    capacityPerPage: cap.capacityPerPage,
    totalPhotos: expanded.length,
    totalPages,
    pages,
    fits: true,
  };
}

export interface CanvasDrawGeometry {
  sx: number;
  sy: number;
  sw: number;
  sh: number;
  dx: number;
  dy: number;
  dw: number;
  dh: number;
}

export function computeCanvasDrawGeometry(
  srcW: number,
  srcH: number,
  dstW: number,
  dstH: number,
  fitMode: BatchPhotoFitMode,
  crop?: Partial<BatchPhotoCropState> | null
): CanvasDrawGeometry {
  const safeSrcW = Math.max(1, srcW);
  const safeSrcH = Math.max(1, srcH);
  const safeDstW = Math.max(1, dstW);
  const safeDstH = Math.max(1, dstH);

  // When manual crop is active or fitMode is 'cover', apply exact cover crop rect with zoom & pan
  if (fitMode === 'cover' || hasCustomCrop(crop)) {
    const c = cloneBatchCrop(crop);
    const cropRect = computeCoverCropRect(
      safeSrcW,
      safeSrcH,
      safeDstW / safeDstH,
      c.zoom,
      c.panX,
      c.panY
    );
    return {
      sx: cropRect.sx,
      sy: cropRect.sy,
      sw: cropRect.sw,
      sh: cropRect.sh,
      dx: 0,
      dy: 0,
      dw: safeDstW,
      dh: safeDstH,
    };
  }

  const scale = Math.min(safeDstW / safeSrcW, safeDstH / safeSrcH);
  const dw = safeSrcW * scale;
  const dh = safeSrcH * scale;
  return {
    sx: 0,
    sy: 0,
    sw: safeSrcW,
    sh: safeSrcH,
    dx: (safeDstW - dw) / 2,
    dy: (safeDstH - dh) / 2,
    dw,
    dh,
  };
}

function dataUrlToBytes(dataUrl: string): { bytes: Uint8Array; isPng: boolean } {
  const isPng = dataUrl.startsWith('data:image/png');
  const base64 = dataUrl.split(',')[1] ?? '';
  if (typeof Buffer !== 'undefined') {
    return { bytes: new Uint8Array(Buffer.from(base64, 'base64')), isPng };
  }
  const binary = atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return { bytes, isPng };
}

export async function loadImageElement(src: string): Promise<HTMLImageElement> {
  return await new Promise<HTMLImageElement>((resolve, reject) => {
    const img = new Image();
    img.onload = () => resolve(img);
    img.onerror = () => reject(new Error('Không thể đọc dữ liệu ảnh để xử lý.'));
    img.src = src;
  });
}

export function renderRotatedPhotoCanvas(
  source: HTMLImageElement | HTMLCanvasElement,
  rotationDeg: QuarterRotationDeg
): HTMLCanvasElement {
  const w =
    source instanceof HTMLImageElement ? source.naturalWidth || source.width || 1 : source.width;
  const h =
    source instanceof HTMLImageElement ? source.naturalHeight || source.height || 1 : source.height;
  const swap = rotationDeg === 90 || rotationDeg === 270;
  const canvas = document.createElement('canvas');
  canvas.width = swap ? h : w;
  canvas.height = swap ? w : h;
  const ctx = canvas.getContext('2d');
  if (!ctx) {
    throw new Error('Trình duyệt không hỗ trợ Canvas 2D để xử lý ảnh.');
  }
  ctx.save();
  ctx.translate(canvas.width / 2, canvas.height / 2);
  ctx.rotate((rotationDeg * Math.PI) / 180);
  ctx.drawImage(source, -w / 2, -h / 2, w, h);
  ctx.restore();
  return canvas;
}

/**
 * Draws an upright (user-rotated) photo into a target window canvas using exact manual crop
 * (zoom, panX, panY, fineRotationDeg, flipHorizontal) or contain fit.
 */
function renderCroppedUprightWindowCanvas(params: {
  uprightSource: HTMLImageElement | HTMLCanvasElement;
  windowWidthPx: number;
  windowHeightPx: number;
  fitMode: BatchPhotoFitMode;
  crop?: Partial<BatchPhotoCropState> | null;
}): HTMLCanvasElement {
  const outW = Math.max(20, Math.round(params.windowWidthPx));
  const outH = Math.max(20, Math.round(params.windowHeightPx));
  const srcW =
    params.uprightSource instanceof HTMLImageElement
      ? params.uprightSource.naturalWidth || params.uprightSource.width || 1
      : params.uprightSource.width;
  const srcH =
    params.uprightSource instanceof HTMLImageElement
      ? params.uprightSource.naturalHeight || params.uprightSource.height || 1
      : params.uprightSource.height;

  const canvas = document.createElement('canvas');
  canvas.width = outW;
  canvas.height = outH;
  const ctx = canvas.getContext('2d');
  if (!ctx) throw new Error('Không thể khởi tạo Canvas crop ảnh.');

  ctx.fillStyle = '#FFFFFF';
  ctx.fillRect(0, 0, outW, outH);
  ctx.imageSmoothingEnabled = true;
  ctx.imageSmoothingQuality = 'high';

  const c = cloneBatchCrop(params.crop);
  const geom = computeCanvasDrawGeometry(srcW, srcH, outW, outH, params.fitMode, c);

  const rad = (c.fineRotationDeg * Math.PI) / 180;
  const absSin = Math.abs(Math.sin(rad));
  const absCos = Math.abs(Math.cos(rad));
  const rotCoverScale =
    rad === 0
      ? 1
      : Math.max((outW * absCos + outH * absSin) / outW, (outW * absSin + outH * absCos) / outH);
  const { scaleX, scaleY } = getFlipScale(c.flipHorizontal, false);

  ctx.save();
  ctx.translate(outW / 2, outH / 2);
  if (rad !== 0) ctx.rotate(rad);
  if (rotCoverScale !== 1 || scaleX !== 1 || scaleY !== 1) {
    ctx.scale(rotCoverScale * scaleX, rotCoverScale * scaleY);
  }
  ctx.drawImage(
    params.uprightSource,
    geom.sx,
    geom.sy,
    geom.sw,
    geom.sh,
    geom.dx - outW / 2,
    geom.dy - outH / 2,
    geom.dw,
    geom.dh
  );
  ctx.restore();

  return canvas;
}

/**
 * Renders the exact inner photo window for a placed slot:
 * 1) applies userRotationDeg -> 2) applies lighting & beauty -> 3) applies manual crop in upright view
 * -> 4) applies autoExtraRot (effectiveRotationDeg - userRotationDeg) so the result drops straight into the slot!
 */
export async function renderSlotWindowCanvas(params: {
  photo: BatchPrintPhotoItem;
  enhance: BatchPhotoEnhanceSettings;
  slotWidthMm: number;
  slotHeightMm: number;
  effectiveRotationDeg: QuarterRotationDeg;
  fitMode: BatchPhotoFitMode;
  frameStyle: BatchPhotoFrameStyle;
  innerBorderMm: number;
  targetMaxSidePx: number;
  landmarks?: FaceMakeupLandmarks | null;
}): Promise<HTMLCanvasElement> {
  const insets = computeSlotFrameInsetsMm({
    slotWidthMm: params.slotWidthMm,
    slotHeightMm: params.slotHeightMm,
    frameStyle: params.frameStyle,
    innerBorderMm: params.innerBorderMm,
    effectiveRotationDeg: params.effectiveRotationDeg,
  });

  const innerSlotW = Math.max(1, params.slotWidthMm - insets.leftMm - insets.rightMm);
  const innerSlotH = Math.max(1, params.slotHeightMm - insets.topMm - insets.bottomMm);

  const autoExtraRot = normalizeQuarterRotation(
    params.effectiveRotationDeg - params.photo.rotationDeg
  );
  const swapForView = autoExtraRot === 90 || autoExtraRot === 270;
  const viewWinW = swapForView ? innerSlotH : innerSlotW;
  const viewWinH = swapForView ? innerSlotW : innerSlotH;

  const scaleToPx = params.targetMaxSidePx / Math.max(viewWinW, viewWinH);
  const winPxW = Math.max(24, Math.round(viewWinW * scaleToPx));
  const winPxH = Math.max(24, Math.round(viewWinH * scaleToPx));

  const img = await loadImageElement(params.photo.dataUrl);
  const uprightRaw: HTMLImageElement | HTMLCanvasElement =
    params.photo.rotationDeg === 0
      ? img
      : renderRotatedPhotoCanvas(img, params.photo.rotationDeg);

  // Crop first at target output resolution so pixel lighting/beauty runs only on visible pixels (fast & crisp!)
  const croppedUpright = renderCroppedUprightWindowCanvas({
    uprightSource: uprightRaw,
    windowWidthPx: winPxW,
    windowHeightPx: winPxH,
    fitMode: params.fitMode,
    crop: params.photo.crop,
  });

  if (hasActiveEnhance(params.enhance)) {
    const ctx = croppedUpright.getContext('2d', { willReadFrequently: true });
    if (ctx) {
      const imgData = ctx.getImageData(0, 0, croppedUpright.width, croppedUpright.height);
      applyPixelAdjustments(
        imgData,
        params.enhance.lighting,
        params.enhance.beauty,
        params.landmarks ?? null
      );
      ctx.putImageData(imgData, 0, 0);
    }
  }

  return autoExtraRot === 0
    ? croppedUpright
    : renderRotatedPhotoCanvas(croppedUpright, autoExtraRot);
}

/**
 * Renders an enhanced photo canvas using PhotoBooth's exact pixel lighting & beauty engine.
 */
export async function renderEnhancedPhotoCanvas(
  sourceDataUrl: string,
  enhance: BatchPhotoEnhanceSettings,
  maxSidePx: number = 1400,
  landmarks?: FaceMakeupLandmarks | null
): Promise<HTMLCanvasElement> {
  const img = await loadImageElement(sourceDataUrl);
  const natW = img.naturalWidth || img.width || 1;
  const natH = img.naturalHeight || img.height || 1;
  const scale = Math.min(1, maxSidePx / Math.max(1, Math.max(natW, natH)));
  const outW = Math.max(1, Math.round(natW * scale));
  const outH = Math.max(1, Math.round(natH * scale));

  const canvas = document.createElement('canvas');
  canvas.width = outW;
  canvas.height = outH;
  const ctx = canvas.getContext('2d', { willReadFrequently: true });
  if (!ctx) throw new Error('Không thể khởi tạo Canvas xử lý ảnh.');
  ctx.imageSmoothingEnabled = true;
  ctx.imageSmoothingQuality = 'high';
  ctx.drawImage(img, 0, 0, outW, outH);

  if (hasActiveEnhance(enhance)) {
    const imgData = ctx.getImageData(0, 0, outW, outH);
    applyPixelAdjustments(imgData, enhance.lighting, enhance.beauty, landmarks ?? null);
    ctx.putImageData(imgData, 0, 0);
  }

  return canvas;
}

export async function renderEnhancedPhotoDataUrl(
  sourceDataUrl: string,
  enhance: BatchPhotoEnhanceSettings,
  maxSidePx: number = 900,
  quality: number = 0.92
): Promise<string> {
  if (!hasActiveEnhance(enhance)) return sourceDataUrl;
  const canvas = await renderEnhancedPhotoCanvas(sourceDataUrl, enhance, maxSidePx);
  return canvas.toDataURL('image/jpeg', quality);
}

async function renderFramedSlotDataUrl(params: {
  photo: BatchPrintPhotoItem;
  enhance: BatchPhotoEnhanceSettings;
  slotWidthMm: number;
  slotHeightMm: number;
  rotationDeg: QuarterRotationDeg;
  fitMode: BatchPhotoFitMode;
  frameStyle: BatchPhotoFrameStyle;
  innerBorderMm: number;
  dpi: number;
}): Promise<string> {
  const outW = Math.max(40, Math.min(2400, mmToPixels(params.slotWidthMm, params.dpi)));
  const outH = Math.max(40, Math.min(2400, mmToPixels(params.slotHeightMm, params.dpi)));

  const insets = computeSlotFrameInsetsMm({
    slotWidthMm: params.slotWidthMm,
    slotHeightMm: params.slotHeightMm,
    frameStyle: params.frameStyle,
    innerBorderMm: params.innerBorderMm,
    effectiveRotationDeg: params.rotationDeg,
  });

  const topPx = mmToPixels(insets.topMm, params.dpi);
  const rightPx = mmToPixels(insets.rightMm, params.dpi);
  const bottomPx = mmToPixels(insets.bottomMm, params.dpi);
  const leftPx = mmToPixels(insets.leftMm, params.dpi);

  const innerW = Math.max(10, outW - leftPx - rightPx);
  const innerH = Math.max(10, outH - topPx - bottomPx);

  const slotWindowCanvas = await renderSlotWindowCanvas({
    photo: params.photo,
    enhance: params.enhance,
    slotWidthMm: params.slotWidthMm,
    slotHeightMm: params.slotHeightMm,
    effectiveRotationDeg: params.rotationDeg,
    fitMode: params.fitMode,
    frameStyle: params.frameStyle,
    innerBorderMm: params.innerBorderMm,
    targetMaxSidePx: Math.max(innerW, innerH),
  });

  const canvas = document.createElement('canvas');
  canvas.width = outW;
  canvas.height = outH;
  const ctx = canvas.getContext('2d');
  if (!ctx) throw new Error('Không thể khởi tạo Canvas xuất ảnh.');

  ctx.fillStyle = '#FFFFFF';
  ctx.fillRect(0, 0, outW, outH);

  ctx.imageSmoothingEnabled = true;
  ctx.imageSmoothingQuality = 'high';
  ctx.drawImage(slotWindowCanvas, 0, 0, slotWindowCanvas.width, slotWindowCanvas.height, leftPx, topPx, innerW, innerH);

  if (insets.isPolaroid) {
    ctx.strokeStyle = 'rgba(15, 23, 42, 0.14)';
    ctx.lineWidth = Math.max(1, Math.round(params.dpi / 260));
    ctx.strokeRect(leftPx + 0.5, topPx + 0.5, innerW - 1, innerH - 1);
  }

  return canvas.toDataURL('image/jpeg', 0.94);
}

/**
 * Generates an exact-mm multi-page PDF for bulk photo printing using pdf-lib.
 */
export async function generateBatchPhotoPrintPdfBytes(
  items: BatchPrintPhotoItem[],
  layoutResult: BatchPhotoPrintLayoutResult,
  options: BatchPhotoPrintOptions,
  globalEnhance?: BatchPhotoEnhanceSettings
): Promise<Uint8Array> {
  if (!layoutResult.fits || layoutResult.pages.length === 0) {
    throw new Error(
      layoutResult.errorMessage || 'Chưa có ảnh hợp lệ để xuất PDF dàn trang.'
    );
  }

  const itemById = new Map(items.map((item) => [item.id, item]));
  const pdfDoc = await PDFDocument.create();
  const embeddedCache = new Map<string, PDFImage>();
  const hasBrowserCanvas = typeof document !== 'undefined' && typeof Image !== 'undefined';

  const exportDpi = items.length > 40 ? 220 : PRINT_DPI;

  const pageWidthPt = mmToPoints(layoutResult.paperWidthMm);
  const pageHeightPt = mmToPoints(layoutResult.paperHeightMm);

  for (const pageModel of layoutResult.pages) {
    const page = pdfDoc.addPage([pageWidthPt, pageHeightPt]);

    for (const slot of pageModel.slots) {
      const item = itemById.get(slot.photoId);
      if (!item) continue;

      const xPt = mmToPoints(slot.xMm);
      const wPt = mmToPoints(slot.widthMm);
      const hPt = mmToPoints(slot.heightMm);
      const yPt = pageHeightPt - mmToPoints(slot.yMm) - hPt;

      const effectiveEnhance = getEffectivePhotoEnhance(item, globalEnhance);
      const enhanceKey = serializeBatchEnhanceKey(effectiveEnhance);
      const cropKey = serializeBatchCropKey(item.crop);
      const insets = computeSlotFrameInsetsMm({
        slotWidthMm: slot.widthMm,
        slotHeightMm: slot.heightMm,
        frameStyle: options.frameStyle,
        innerBorderMm: options.innerBorderMm,
        effectiveRotationDeg: slot.effectiveRotationDeg,
      });

      const cacheKey = `${item.id}:${slot.effectiveRotationDeg}:${slot.widthMm}x${slot.heightMm}:${options.fitMode}:${options.frameStyle}:${options.innerBorderMm}:${enhanceKey}:${cropKey}`;
      let embedded = embeddedCache.get(cacheKey);

      if (!embedded) {
        if (hasBrowserCanvas) {
          const renderedUrl = await renderFramedSlotDataUrl({
            photo: item,
            enhance: effectiveEnhance,
            slotWidthMm: slot.widthMm,
            slotHeightMm: slot.heightMm,
            rotationDeg: slot.effectiveRotationDeg,
            fitMode: options.fitMode,
            frameStyle: options.frameStyle,
            innerBorderMm: options.innerBorderMm,
            dpi: exportDpi,
          });
          const { bytes, isPng } = dataUrlToBytes(renderedUrl);
          embedded = isPng ? await pdfDoc.embedPng(bytes) : await pdfDoc.embedJpg(bytes);
        } else {
          const { bytes, isPng } = dataUrlToBytes(item.dataUrl);
          embedded = isPng ? await pdfDoc.embedPng(bytes) : await pdfDoc.embedJpg(bytes);
        }
        embeddedCache.set(cacheKey, embedded);
      }

      if (hasBrowserCanvas) {
        page.drawImage(embedded, {
          x: xPt,
          y: yPt,
          width: wPt,
          height: hPt,
        });
      } else {
        if (insets.hasFrame) {
          page.drawRectangle({
            x: xPt,
            y: yPt,
            width: wPt,
            height: hPt,
            color: rgb(1, 1, 1),
          });
        }
        page.drawImage(embedded, {
          x: xPt + mmToPoints(insets.leftMm),
          y: yPt + mmToPoints(insets.bottomMm),
          width: Math.max(1, wPt - mmToPoints(insets.leftMm + insets.rightMm)),
          height: Math.max(1, hPt - mmToPoints(insets.topMm + insets.bottomMm)),
          rotate: degrees(0),
        });
      }

      if (insets.hasFrame) {
        page.drawRectangle({
          x: xPt,
          y: yPt,
          width: wPt,
          height: hPt,
          borderColor: rgb(0.82, 0.87, 0.87),
          borderWidth: 0.4,
        });
      }

      if (options.showCutMarks) {
        const markLen = mmToPoints(2.2);
        const strokeColor = rgb(0.42, 0.48, 0.5);
        const thickness = 0.45;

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
 * Renders one full laid-out sheet page to a 300 DPI HTMLCanvasElement for PNG/JPG or ZIP export.
 */
export async function renderBatchPhotoPrintPageCanvas(
  page: BatchPhotoPrintPage,
  itemById: Map<string, BatchPrintPhotoItem>,
  options: BatchPhotoPrintOptions,
  dpi: number = PRINT_DPI,
  globalEnhance?: BatchPhotoEnhanceSettings
): Promise<HTMLCanvasElement> {
  const widthPx = mmToPixels(page.paperWidthMm, dpi);
  const heightPx = mmToPixels(page.paperHeightMm, dpi);
  const canvas = document.createElement('canvas');
  canvas.width = widthPx;
  canvas.height = heightPx;
  const ctx = canvas.getContext('2d');
  if (!ctx) throw new Error('Không thể tạo canvas xuất trang ảnh.');

  ctx.fillStyle = '#FFFFFF';
  ctx.fillRect(0, 0, widthPx, heightPx);

  const slotWindowCache = new Map<string, HTMLCanvasElement>();

  for (const slot of page.slots) {
    const item = itemById.get(slot.photoId);
    if (!item) continue;

    const effectiveEnhance = getEffectivePhotoEnhance(item, globalEnhance);
    const xPx = mmToPixels(slot.xMm, dpi);
    const yPx = mmToPixels(slot.yMm, dpi);
    const wPx = mmToPixels(slot.widthMm, dpi);
    const hPx = mmToPixels(slot.heightMm, dpi);

    const insets = computeSlotFrameInsetsMm({
      slotWidthMm: slot.widthMm,
      slotHeightMm: slot.heightMm,
      frameStyle: options.frameStyle,
      innerBorderMm: options.innerBorderMm,
      effectiveRotationDeg: slot.effectiveRotationDeg,
    });
    const topPx = mmToPixels(insets.topMm, dpi);
    const rightPx = mmToPixels(insets.rightMm, dpi);
    const bottomPx = mmToPixels(insets.bottomMm, dpi);
    const leftPx = mmToPixels(insets.leftMm, dpi);

    const innerW = Math.max(10, wPx - leftPx - rightPx);
    const innerH = Math.max(10, hPx - topPx - bottomPx);

    const cacheKey = `${item.id}:${slot.effectiveRotationDeg}:${innerW}x${innerH}:${serializeBatchEnhanceKey(effectiveEnhance)}:${serializeBatchCropKey(item.crop)}:${options.fitMode}`;
    let slotWindow = slotWindowCache.get(cacheKey);
    if (!slotWindow) {
      slotWindow = await renderSlotWindowCanvas({
        photo: item,
        enhance: effectiveEnhance,
        slotWidthMm: slot.widthMm,
        slotHeightMm: slot.heightMm,
        effectiveRotationDeg: slot.effectiveRotationDeg,
        fitMode: options.fitMode,
        frameStyle: options.frameStyle,
        innerBorderMm: options.innerBorderMm,
        targetMaxSidePx: Math.max(innerW, innerH),
      });
      slotWindowCache.set(cacheKey, slotWindow);
    }

    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(xPx, yPx, wPx, hPx);

    ctx.imageSmoothingEnabled = true;
    ctx.imageSmoothingQuality = 'high';
    ctx.drawImage(
      slotWindow,
      0,
      0,
      slotWindow.width,
      slotWindow.height,
      xPx + leftPx,
      yPx + topPx,
      innerW,
      innerH
    );

    if (insets.isPolaroid) {
      ctx.strokeStyle = 'rgba(15, 23, 42, 0.14)';
      ctx.lineWidth = Math.max(1, Math.round(dpi / 260));
      ctx.strokeRect(xPx + leftPx + 0.5, yPx + topPx + 0.5, innerW - 1, innerH - 1);
    }

    if (insets.hasFrame) {
      ctx.strokeStyle = '#D2DCDC';
      ctx.lineWidth = Math.max(1, Math.round(dpi / 220));
      ctx.strokeRect(xPx + 0.5, yPx + 0.5, wPx - 1, hPx - 1);
    }

    if (options.showCutMarks) {
      const markLen = mmToPixels(2.2, dpi);
      ctx.strokeStyle = '#64748B';
      ctx.lineWidth = Math.max(1, Math.round(dpi / 240));
      ctx.beginPath();
      ctx.moveTo(xPx - markLen, yPx);
      ctx.lineTo(xPx, yPx);
      ctx.moveTo(xPx, yPx - markLen);
      ctx.lineTo(xPx, yPx);
      ctx.moveTo(xPx + wPx, yPx);
      ctx.lineTo(xPx + wPx + markLen, yPx);
      ctx.moveTo(xPx + wPx, yPx - markLen);
      ctx.lineTo(xPx + wPx, yPx);
      ctx.moveTo(xPx - markLen, yPx + hPx);
      ctx.lineTo(xPx, yPx + hPx);
      ctx.moveTo(xPx, yPx + hPx);
      ctx.lineTo(xPx, yPx + hPx + markLen);
      ctx.moveTo(xPx + wPx, yPx + hPx);
      ctx.lineTo(xPx + wPx + markLen, yPx + hPx);
      ctx.moveTo(xPx + wPx, yPx + hPx);
      ctx.lineTo(xPx + wPx, yPx + hPx + markLen);
      ctx.stroke();
    }
  }

  return canvas;
}

export function createDemoPhotoBatch(): BatchPrintPhotoItem[] {
  const specs: Array<{
    name: string;
    subtitle: string;
    width: number;
    height: number;
    bgA: string;
    bgB: string;
    accent: string;
  }> = [
    {
      name: '01_Du_lich_Da_Lat_16x9.jpg',
      subtitle: 'Đà Lạt 16:9',
      width: 1280,
      height: 720,
      bgA: '#0E5A5E',
      bgB: '#7AD0C6',
      accent: '#FDE68A',
    },
    {
      name: '02_Chan_dung_Gia_dinh.jpg',
      subtitle: 'Gia đình',
      width: 600,
      height: 900,
      bgA: '#1E3A5F',
      bgB: '#60A5FA',
      accent: '#FEF3C7',
    },
    {
      name: '03_Hoang_hon_Bien_Vuong.jpg',
      subtitle: 'Biển 1:1',
      width: 800,
      height: 800,
      bgA: '#9A3412',
      bgB: '#FB923C',
      accent: '#FEF08A',
    },
    {
      name: '04_Ky_yeu_Su_kien.jpg',
      subtitle: 'Kỷ yếu',
      width: 600,
      height: 900,
      bgA: '#14532D',
      bgB: '#4ADE80',
      accent: '#ECFDF5',
    },
    {
      name: '05_Hoi_nghi_Co_quan.jpg',
      subtitle: 'Hội nghị',
      width: 900,
      height: 600,
      bgA: '#312E81',
      bgB: '#818CF8',
      accent: '#E0E7FF',
    },
    {
      name: '06_Anh_Studio_Ky_niem.jpg',
      subtitle: 'Studio',
      width: 600,
      height: 900,
      bgA: '#701A75',
      bgB: '#E879F9',
      accent: '#FDF4FF',
    },
  ];

  return specs.map((spec, idx) => {
    const canvas = document.createElement('canvas');
    canvas.width = spec.width;
    canvas.height = spec.height;
    const ctx = canvas.getContext('2d');
    if (ctx) {
      const grad = ctx.createLinearGradient(0, 0, spec.width, spec.height);
      grad.addColorStop(0, spec.bgA);
      grad.addColorStop(1, spec.bgB);
      ctx.fillStyle = grad;
      ctx.fillRect(0, 0, spec.width, spec.height);

      ctx.fillStyle = spec.accent;
      ctx.globalAlpha = 0.85;
      ctx.beginPath();
      ctx.arc(
        spec.width * 0.72,
        spec.height * 0.28,
        Math.min(spec.width, spec.height) * 0.14,
        0,
        Math.PI * 2
      );
      ctx.fill();

      ctx.globalAlpha = 0.35;
      ctx.fillStyle = '#0F172A';
      ctx.beginPath();
      ctx.moveTo(0, spec.height);
      ctx.lineTo(spec.width * 0.32, spec.height * 0.56);
      ctx.lineTo(spec.width * 0.65, spec.height * 0.72);
      ctx.lineTo(spec.width, spec.height * 0.48);
      ctx.lineTo(spec.width, spec.height);
      ctx.closePath();
      ctx.fill();

      ctx.globalAlpha = 0.25;
      ctx.fillStyle = '#FFFFFF';
      ctx.beginPath();
      ctx.arc(
        spec.width * 0.28,
        spec.height * 0.42,
        Math.min(spec.width, spec.height) * 0.12,
        0,
        Math.PI * 2
      );
      ctx.fill();

      ctx.globalAlpha = 1;
      ctx.fillStyle = 'rgba(15, 23, 42, 0.45)';
      ctx.fillRect(0, spec.height - 92, spec.width, 92);
      ctx.fillStyle = '#FFFFFF';
      ctx.font = 'bold 34px sans-serif';
      ctx.fillText(`#${idx + 1} · ${spec.subtitle}`, 28, spec.height - 34);
    }

    const dataUrl = canvas.toDataURL('image/jpeg', 0.9);
    return {
      id: `demo-photo-${idx + 1}-${Date.now()}`,
      name: spec.name,
      dataUrl,
      width: spec.width,
      height: spec.height,
      copies: 1,
      rotationDeg: 0,
      fileSize: Math.round(dataUrl.length * 0.75),
    };
  });
}
