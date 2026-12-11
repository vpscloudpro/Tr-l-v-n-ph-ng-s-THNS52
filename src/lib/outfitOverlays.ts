import type { OutfitGender, OutfitOverlayTransform } from '../types/photobooth';

export interface OutfitOverlayPreset {
  id: string;
  gender: OutfitGender;
  name: string;
  description: string;
  promptDetail: string;
  /** Local root-relative path to a real studio photographic transparent PNG cutout (900×640) */
  imageUrl: string;
}

export const OUTFIT_ASSET_WIDTH = 900;
export const OUTFIT_ASSET_HEIGHT = 640;
export const OUTFIT_ASSET_ASPECT = OUTFIT_ASSET_WIDTH / OUTFIT_ASSET_HEIGHT;

export const DEFAULT_OUTFIT_OVERLAY_TRANSFORM: OutfitOverlayTransform = {
  offsetX: 0,
  offsetY: 0,
  scale: 1,
  widthScale: 1,
  heightScale: 1,
  rotationDeg: 0,
};

export const OUTFIT_OVERLAY_CATALOG: OutfitOverlayPreset[] = [
  // === TRANG PHỤC NAM (Ảnh chụp thực tế tách nền PNG) ===
  {
    id: 'men-black-vest-tie',
    gender: 'male',
    name: 'Vest đen cà vạt xanh',
    description: 'Vest đen, sơ mi trắng, cà vạt kẻ xanh',
    promptDetail:
      'tailored men black formal suit jacket over crisp white collared shirt and dark navy striped silk tie',
    imageUrl: '/outfits/men-black-vest-tie.png',
  },
  {
    id: 'men-navy-vest-tie',
    gender: 'male',
    name: 'Vest xanh navy nam',
    description: 'Vest xanh than, sơ mi trắng, cà vạt tối',
    promptDetail:
      'tailored men dark navy blue formal suit over crisp white dress shirt and solid navy silk tie',
    imageUrl: '/outfits/men-navy-vest-tie.png',
  },
  {
    id: 'men-black-vest-open',
    gender: 'male',
    name: 'Vest xanh than',
    description: 'Sơ mi xanh nhạt, cà vạt chấm bi',
    promptDetail:
      'tailored men dark charcoal-navy suit jacket over light blue dress shirt and dotted dark tie',
    imageUrl: '/outfits/men-black-vest-open.png',
  },
  {
    id: 'men-gray-vest',
    gender: 'male',
    name: 'Vest xám cà vạt đỏ',
    description: 'Vest xám than, sơ mi trắng, cà vạt đỏ',
    promptDetail:
      'tailored men charcoal gray formal suit jacket over white dress shirt and red silk tie',
    imageUrl: '/outfits/men-gray-vest.png',
  },
  {
    id: 'men-white-shirt-tie',
    gender: 'male',
    name: 'Sơ mi trắng cà vạt',
    description: 'Sơ mi trắng cổ bẻ, cà vạt kẻ bạc',
    promptDetail:
      'crisp formal men white collared dress shirt with silver diagonal-striped silk tie',
    imageUrl: '/outfits/men-white-shirt-tie.png',
  },
  {
    id: 'men-blue-shirt',
    gender: 'male',
    name: 'Sơ mi xanh nhạt',
    description: 'Sơ mi oxford xanh công sở, không cà vạt',
    promptDetail:
      'crisp light sky-blue men formal button-down oxford collared dress shirt, neatly ironed',
    imageUrl: '/outfits/men-blue-shirt.png',
  },

  // === TRANG PHỤC NỮ (Ảnh chụp thực tế tách nền PNG) ===
  {
    id: 'women-black-blazer',
    gender: 'female',
    name: 'Vest đen nữ',
    description: 'Blazer đen ôm dáng + sơ mi trắng',
    promptDetail:
      'fitted women black formal blazer jacket over crisp white collared open V-neck blouse',
    imageUrl: '/outfits/women-black-blazer.png',
  },
  {
    id: 'women-navy-blazer',
    gender: 'female',
    name: 'Vest xanh đen nữ',
    description: 'Blazer xanh than + cổ sơ mi trắng',
    promptDetail:
      'tailored women dark navy blue formal blazer with crisp white open pointed shirt collar',
    imageUrl: '/outfits/women-navy-blazer.png',
  },
  {
    id: 'women-cobalt-blazer',
    gender: 'female',
    name: 'Blazer xanh coban',
    description: 'Blazer xanh công sở cổ V thanh lịch',
    promptDetail:
      'tailored women cobalt blue office blazer jacket with clean open V-neckline',
    imageUrl: '/outfits/women-cobalt-blazer.png',
  },
  {
    id: 'women-charcoal-blazer',
    gender: 'female',
    name: 'Blazer đen cổ V',
    description: 'Blazer đen tối giản, vai gọn thanh thoát',
    promptDetail:
      'minimalist fitted women dark charcoal-black tailored office blazer with clean V-neckline',
    imageUrl: '/outfits/women-charcoal-blazer.png',
  },
  {
    id: 'women-plaid-blazer',
    gender: 'female',
    name: 'Blazer sơ mi kẻ',
    description: 'Blazer đen phối sơ mi kẻ lịch sự',
    promptDetail:
      'tailored dark blazer over neat collared plaid button-down office shirt',
    imageUrl: '/outfits/women-plaid-blazer.png',
  },
];

/** Backwards-compatible mapping for older saved IndexedDB projects that stored previous IDs */
const LEGACY_OUTFIT_ID_ALIASES: Record<string, string> = {
  'men-white-shirt': 'men-white-shirt-tie',
  'women-white-shirt': 'women-black-blazer',
  'women-beige-blazer': 'women-cobalt-blazer',
  'women-ao-dai-white': 'women-navy-blazer',
};

export function getOutfitOverlaysByGender(gender: OutfitGender): OutfitOverlayPreset[] {
  return OUTFIT_OVERLAY_CATALOG.filter((item) => item.gender === gender);
}

export function getOutfitOverlayById(id: string | null | undefined): OutfitOverlayPreset | undefined {
  if (!id) return undefined;
  const resolvedId = LEGACY_OUTFIT_ID_ALIASES[id] ?? id;
  return OUTFIT_OVERLAY_CATALOG.find((item) => item.id === resolvedId);
}

function clamp(v: number, min: number, max: number): number {
  return Math.max(min, Math.min(max, v));
}

export function clampOutfitOverlayTransform(
  t: Partial<OutfitOverlayTransform> | null | undefined
): OutfitOverlayTransform {
  return {
    offsetX: Number(clamp(t?.offsetX ?? 0, -0.45, 0.45).toFixed(4)),
    offsetY: Number(clamp(t?.offsetY ?? 0, -0.35, 0.35).toFixed(4)),
    scale: Number(clamp(t?.scale ?? 1, 0.6, 1.6).toFixed(3)),
    widthScale: Number(clamp(t?.widthScale ?? 1, 0.75, 1.35).toFixed(3)),
    heightScale: Number(clamp(t?.heightScale ?? 1, 0.75, 1.35).toFixed(3)),
    rotationDeg: Number(clamp(t?.rotationDeg ?? 0, -15, 15).toFixed(1)),
  };
}

export interface OutfitDrawRect {
  cx: number;
  cy: number;
  drawW: number;
  drawH: number;
  rotationRad: number;
  /** Visual bounding box percentages for the interactive editor frame */
  frameLeftPct: number;
  frameTopPct: number;
  frameWidthPct: number;
  frameHeightPct: number;
}

/**
 * Pure placement geometry shared between Canvas 2D compositing and interactive handles.
 * Preserves the exact 900×640 aspect ratio of the real photographic garment cutouts so
 * fabric, lapels, and collars never stretch, anchoring the collar right at neck height (~58% down)
 * while extending the torso cleanly past the bottom edge of the ID photo.
 */
export function computeOutfitDrawRect(
  canvasWidth: number,
  canvasHeight: number,
  rawTransform: OutfitOverlayTransform
): OutfitDrawRect {
  const t = clampOutfitOverlayTransform(rawTransform);

  // Preserve real photographic garment aspect ratio (900×640)
  const baseW = canvasWidth * 1.16;
  const baseH = baseW / OUTFIT_ASSET_ASPECT;

  const drawW = baseW * t.scale * t.widthScale;
  const drawH = baseH * t.scale * t.heightScale;

  // Anchor collar opening near y = 58% of portrait height so shoulders sit naturally and cover casual attire
  const cx = canvasWidth * (0.5 + t.offsetX);
  const cy = canvasHeight * (0.58 + t.offsetY) + baseH * 0.5;

  // Interactive handle frame hugs the visible shoulder & collar region and stays inside canvas bounds
  // so all 4 corner resize handles and 2 shoulder-width handles remain fully accessible.
  const visibleLeft = Math.max(4, cx - drawW * 0.44);
  const visibleRight = Math.min(canvasWidth - 4, cx + drawW * 0.44);
  const visibleTop = Math.max(4, cy - drawH * 0.46);
  const visibleBottom = Math.min(canvasHeight - 6, cy + drawH * 0.22);
  const visibleW = Math.max(canvasWidth * 0.24, visibleRight - visibleLeft);
  const visibleH = Math.max(canvasHeight * 0.18, visibleBottom - visibleTop);

  return {
    cx,
    cy,
    drawW,
    drawH,
    rotationRad: (t.rotationDeg * Math.PI) / 180,
    frameLeftPct: (visibleLeft / Math.max(1, canvasWidth)) * 100,
    frameTopPct: (visibleTop / Math.max(1, canvasHeight)) * 100,
    frameWidthPct: (visibleW / Math.max(1, canvasWidth)) * 100,
    frameHeightPct: (visibleH / Math.max(1, canvasHeight)) * 100,
  };
}

export function applyOutfitDragDelta(
  current: OutfitOverlayTransform,
  dxFraction: number,
  dyFraction: number
): OutfitOverlayTransform {
  return clampOutfitOverlayTransform({
    ...current,
    offsetX: current.offsetX + dxFraction,
    offsetY: current.offsetY + dyFraction,
  });
}

export type OutfitHandleMode =
  | 'move'
  | 'scale-nw'
  | 'scale-ne'
  | 'scale-sw'
  | 'scale-se'
  | 'width-w'
  | 'width-e';

export function applyOutfitHandleDelta(
  start: OutfitOverlayTransform,
  mode: OutfitHandleMode,
  totalDxFraction: number,
  totalDyFraction: number
): OutfitOverlayTransform {
  if (mode === 'move') {
    return applyOutfitDragDelta(start, totalDxFraction, totalDyFraction);
  }

  if (mode === 'width-e') {
    return clampOutfitOverlayTransform({
      ...start,
      widthScale: start.widthScale + totalDxFraction * 1.4,
    });
  }

  if (mode === 'width-w') {
    return clampOutfitOverlayTransform({
      ...start,
      widthScale: start.widthScale - totalDxFraction * 1.4,
    });
  }

  // Corner handles adjust uniform scale intuitively away from center
  const signX = mode === 'scale-ne' || mode === 'scale-se' ? 1 : -1;
  const signY = mode === 'scale-sw' || mode === 'scale-se' ? 1 : -1;
  const radialDelta = (totalDxFraction * signX + totalDyFraction * signY) * 0.75;

  return clampOutfitOverlayTransform({
    ...start,
    scale: start.scale + radialDelta,
  });
}

const imageCache = new Map<string, Promise<HTMLImageElement>>();

/** Returns the local real photographic PNG URL for thumbnails and Canvas compositing */
export function getOutfitOverlayDataUrl(presetId: string): string | null {
  const preset = getOutfitOverlayById(presetId);
  return preset ? preset.imageUrl : null;
}

export function loadOutfitOverlayImage(presetId: string): Promise<HTMLImageElement> {
  const preset = getOutfitOverlayById(presetId);
  if (!preset) {
    return Promise.reject(new Error('Không tìm thấy mẫu trang phục.'));
  }

  const cacheKey = preset.id;
  const existing = imageCache.get(cacheKey);
  if (existing) return existing;

  const promise = new Promise<HTMLImageElement>((resolve, reject) => {
    const img = new Image();
    img.crossOrigin = 'anonymous';
    img.onload = () => resolve(img);
    img.onerror = () => {
      imageCache.delete(cacheKey);
      reject(new Error('Không thể tải ảnh trang phục thực tế.'));
    };
    img.src = preset.imageUrl;
  });

  imageCache.set(cacheKey, promise);
  return promise;
}
