export type PaperPreviewScaleMode = 'fit' | 'actual' | 'custom';

export interface PaperDimensionsPx {
  widthPx: number;
  heightPx: number;
  widthMm: number;
  heightMm: number;
  label: string;
}

/**
 * Chuyển đổi mm sang CSS pixel chuẩn 96 DPI (1 inch = 25.4 mm = 96 CSS px).
 */
export function mmToCssPx(mm: number): number {
  return Math.round((mm / 25.4) * 96);
}

/**
 * Chuyển đổi pt (point in ấn) sang CSS pixel chuẩn (1 pt = 96 / 72 CSS px).
 */
export function ptToCssPx(pt: number): number {
  return Number(((pt * 96) / 72).toFixed(2));
}

export const A4_PAPER_PX: PaperDimensionsPx = {
  widthMm: 210,
  heightMm: 297,
  widthPx: mmToCssPx(210), // 794 px
  heightPx: mmToCssPx(297), // 1123 px
  label: 'A4 (210×297 mm)',
};

export const A5_LANDSCAPE_PAPER_PX: PaperDimensionsPx = {
  widthMm: 210,
  heightMm: 148,
  widthPx: mmToCssPx(210), // 794 px
  heightPx: mmToCssPx(148), // 559 px
  label: 'A5 ngang (210×148 mm)',
};

export const MIN_PREVIEW_SCALE = 0.25;
export const MAX_PREVIEW_SCALE = 2.0;

export function clampPreviewScale(scale: number): number {
  if (!Number.isFinite(scale) || scale <= 0) return 1;
  return Number(Math.max(MIN_PREVIEW_SCALE, Math.min(MAX_PREVIEW_SCALE, scale)).toFixed(3));
}

/**
 * Tính tỷ lệ thu gọn đồng đều (fit-to-width) để hiển thị trọn vẹn chiều ngang trang giấy thật
 * bên trong khung thiết bị (không bóp cột, không ngắt dòng sai so với bản in).
 */
export function computeFitScale(
  containerWidthPx: number,
  paperWidthPx = A4_PAPER_PX.widthPx,
  horizontalPaddingPx = 24
): number {
  if (!Number.isFinite(containerWidthPx) || containerWidthPx <= 0 || paperWidthPx <= 0) {
    return 1;
  }
  const available = Math.max(180, containerWidthPx - horizontalPaddingPx);
  const raw = available / paperWidthPx;
  // Không phóng quá 100% khi ở chế độ Vừa màn trên màn hình lớn
  return clampPreviewScale(Math.min(1, raw));
}

export function computeEffectiveScale(
  mode: PaperPreviewScaleMode,
  fitScale: number,
  customScale: number
): number {
  if (mode === 'fit') return clampPreviewScale(fitScale);
  if (mode === 'actual') return 1;
  return clampPreviewScale(customScale);
}

/**
 * Tính kích thước khung bao ngoài sau khi scale bằng CSS transform (origin top-left)
 * để đảm bảo vùng cuộn chính xác, không thừa khoảng trắng dưới và không cắt trang.
 */
export function computeScaledBoxSize(
  paperWidthPx: number,
  contentHeightPx: number,
  scale: number
): { width: number; height: number } {
  const safeScale = clampPreviewScale(scale);
  return {
    width: Math.ceil(Math.max(1, paperWidthPx) * safeScale),
    height: Math.ceil(Math.max(1, contentHeightPx) * safeScale),
  };
}

/**
 * Tính tổng số trang A4 và vị trí các đường ngắt trang (tính theo tọa độ px chưa scale)
 * nhằm cảnh báo sớm hiện tượng "cắn trang" trước khi in hoặc xuất PDF/Word.
 */
export function computePageBreaks(
  contentHeightPx: number,
  pageHeightPx = A4_PAPER_PX.heightPx
): { pageCount: number; breakOffsetsPx: number[] } {
  if (!Number.isFinite(contentHeightPx) || contentHeightPx <= 0 || pageHeightPx <= 0) {
    return { pageCount: 1, breakOffsetsPx: [] };
  }
  // Dung sai 6px để tránh nhảy trang giả do làm tròn subpixel
  const tolerancePx = 6;
  const pageCount = Math.max(1, Math.ceil((contentHeightPx - tolerancePx) / pageHeightPx));
  const breakOffsetsPx: number[] = [];
  for (let i = 1; i < pageCount; i++) {
    breakOffsetsPx.push(i * pageHeightPx);
  }
  return { pageCount, breakOffsetsPx };
}

/**
 * Bước nhảy zoom mượt cho nút +/-.
 */
export function stepPreviewScale(currentScale: number, direction: 'in' | 'out'): number {
  const delta = direction === 'in' ? 0.15 : -0.15;
  return clampPreviewScale(Number((currentScale + delta).toFixed(2)));
}
