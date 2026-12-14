import React, { useEffect, useMemo, useRef, useState } from 'react';
import { Maximize2, Minimize2, ZoomIn, ZoomOut } from 'lucide-react';
import {
  A4_PAPER_PX,
  computeEffectiveScale,
  computeFitScale,
  computePageBreaks,
  computeScaledBoxSize,
  stepPreviewScale,
  type PaperDimensionsPx,
  type PaperPreviewScaleMode,
} from '../../lib/office/paperPreview';

interface PaperPreviewViewportProps {
  paper?: PaperDimensionsPx;
  /** Cho phép bật đường phân trang A4 nếu nội dung dài vượt quá 1 trang */
  showPageBreaks?: boolean;
  /** Nhãn ngắn hiển thị bên trái thanh công cụ zoom (VD: "A4 · 210×297 mm") */
  paperLabel?: string;
  /** Thanh công cụ soạn thảo tùy chọn đi cùng khi phóng to toàn màn hình */
  topSlot?: React.ReactNode;
  /** Nội dung tờ giấy ở đúng kích thước thực (794px cho A4) */
  children: React.ReactNode;
}

/**
 * Khung xem trước bản in chuẩn kích thước thực (WYSIWYG):
 * - Luôn giữ nguyên bề rộng khổ giấy thực (794px cho A4) nên không bao giờ bị bóp cột,
 *   cắt dòng sai hay vỡ bố cục 2 cột trên màn hình mobile.
 * - Dùng MỘT cây DOM duy nhất cho cả chế độ thu gọn và toàn màn hình (chỉ đổi CSS layout)
 *   nên tuyệt đối không unmount/remount children hay làm mất nội dung file đã import / đang sửa.
 */
export const PaperPreviewViewport: React.FC<PaperPreviewViewportProps> = ({
  paper = A4_PAPER_PX,
  showPageBreaks = true,
  paperLabel,
  topSlot,
  children,
}) => {
  const stageRef = useRef<HTMLDivElement>(null);
  const sheetMeasureRef = useRef<HTMLDivElement>(null);

  const [scaleMode, setScaleMode] = useState<PaperPreviewScaleMode>('fit');
  const [customScale, setCustomScale] = useState<number>(1);
  const [containerWidth, setContainerWidth] = useState<number>(0);
  const [contentHeight, setContentHeight] = useState<number>(paper.heightPx);
  const [isFullscreen, setIsFullscreen] = useState<boolean>(false);

  // Measure the persistent stage container width (re-measures automatically on fullscreen toggle)
  useEffect(() => {
    const target = stageRef.current;
    if (!target) return;

    const updateWidth = () => {
      const w = target.clientWidth;
      if (w > 0) setContainerWidth(w);
    };
    updateWidth();
    const rafId = window.requestAnimationFrame(updateWidth);

    if (typeof ResizeObserver === 'undefined') {
      return () => window.cancelAnimationFrame(rafId);
    }
    const ro = new ResizeObserver(() => updateWidth());
    ro.observe(target);
    return () => {
      window.cancelAnimationFrame(rafId);
      ro.disconnect();
    };
  }, [isFullscreen]);

  // Measure unscaled sheet height for accurate scaled container box & page breaks
  useEffect(() => {
    const sheetEl = sheetMeasureRef.current;
    if (!sheetEl) return;

    const updateHeight = () => {
      const h = sheetEl.scrollHeight || sheetEl.offsetHeight;
      if (h > 0) setContentHeight(Math.max(paper.heightPx, h));
    };
    updateHeight();

    if (typeof ResizeObserver === 'undefined') return;
    const ro = new ResizeObserver(() => updateHeight());
    ro.observe(sheetEl);
    return () => ro.disconnect();
  }, [paper.heightPx]);

  // Close fullscreen on Escape key and lock background body scroll while fullscreen is open
  useEffect(() => {
    if (!isFullscreen) return;
    const prevOverflow = document.body.style.overflow;
    document.body.style.overflow = 'hidden';

    const handleKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setIsFullscreen(false);
    };
    window.addEventListener('keydown', handleKey);
    return () => {
      document.body.style.overflow = prevOverflow;
      window.removeEventListener('keydown', handleKey);
    };
  }, [isFullscreen]);

  const effectiveContainerWidth = containerWidth > 0 ? containerWidth : 340;
  const horizontalPadding = effectiveContainerWidth < 520 ? 16 : 32;
  const fitScale = useMemo(
    () => computeFitScale(effectiveContainerWidth, paper.widthPx, horizontalPadding),
    [effectiveContainerWidth, paper.widthPx, horizontalPadding]
  );

  const effectiveScale = useMemo(
    () => computeEffectiveScale(scaleMode, fitScale, customScale),
    [scaleMode, fitScale, customScale]
  );

  const scaledBox = useMemo(
    () => computeScaledBoxSize(paper.widthPx, contentHeight, effectiveScale),
    [paper.widthPx, contentHeight, effectiveScale]
  );

  const { pageCount, breakOffsetsPx } = useMemo(
    () => computePageBreaks(contentHeight, paper.heightPx),
    [contentHeight, paper.heightPx]
  );

  const handleZoomOut = () => {
    setCustomScale(stepPreviewScale(effectiveScale, 'out'));
    setScaleMode('custom');
  };

  const handleZoomIn = () => {
    setCustomScale(stepPreviewScale(effectiveScale, 'in'));
    setScaleMode('custom');
  };

  return (
    <div
      data-testid="paper-preview-viewport"
      data-fullscreen={isFullscreen ? 'true' : 'false'}
      role={isFullscreen ? 'dialog' : undefined}
      aria-modal={isFullscreen ? true : undefined}
      aria-label={isFullscreen ? 'Xem và chỉnh sửa toàn màn hình' : undefined}
      className={
        isFullscreen
          ? 'fixed inset-0 z-50 flex flex-col overflow-hidden bg-white dark:bg-[#101F23]'
          : 'w-full max-w-full min-w-0 overflow-hidden rounded-xl sm:rounded-2xl border border-[#DCE7E6] bg-white dark:border-[#1E353A] dark:bg-[#101F23]'
      }
    >
      {/* Optional persistent editor toolbar (stays mounted & usable inside fullscreen) */}
      {topSlot && (
        <div
          className={`shrink-0 border-b border-[#DCE7E6] bg-white dark:border-[#1E353A] dark:bg-[#101F23] ${
            isFullscreen ? 'max-h-[34vh] overflow-y-auto' : ''
          }`}
        >
          {topSlot}
        </div>
      )}

      {/* Zoom & Fullscreen Controls Bar */}
      <div className="flex shrink-0 flex-wrap items-center justify-between gap-1.5 border-b border-[#DCE7E6] bg-white/95 px-2.5 py-1.5 dark:border-[#1E353A] dark:bg-[#101F23]/95">
        <div className="flex min-w-0 items-center gap-1 font-mono-num text-[11px] font-medium text-[#526C72] dark:text-[#93B0B5]">
          <span className="truncate">{paperLabel ?? paper.label}</span>
          {showPageBreaks && (
            <>
              <span aria-hidden="true">·</span>
              <span className="shrink-0 font-semibold text-[#152B30] dark:text-[#EBF7F5]">
                {pageCount} trang
              </span>
            </>
          )}
        </div>

        <div className="flex flex-wrap items-center gap-1">
          <div
            role="group"
            aria-label="Chế độ tỷ lệ xem trang giấy"
            className="inline-flex rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] p-0.5 dark:border-[#1E353A] dark:bg-[#0D1A1E]"
          >
            <button
              type="button"
              onClick={() => setScaleMode('fit')}
              aria-pressed={scaleMode === 'fit'}
              className={`min-h-[26px] sm:min-h-[28px] rounded-md px-2 text-[11px] font-semibold whitespace-nowrap transition-colors ${
                scaleMode === 'fit'
                  ? 'bg-[#009E8F] text-white'
                  : 'text-[#526C72] hover:text-[#152B30] dark:text-[#93B0B5]'
              }`}
            >
              Vừa màn
            </button>
            <button
              type="button"
              onClick={() => setScaleMode('actual')}
              aria-pressed={scaleMode === 'actual'}
              className={`min-h-[26px] sm:min-h-[28px] rounded-md px-2 font-mono-num text-[11px] font-semibold whitespace-nowrap transition-colors ${
                scaleMode === 'actual'
                  ? 'bg-[#009E8F] text-white'
                  : 'text-[#526C72] hover:text-[#152B30] dark:text-[#93B0B5]'
              }`}
            >
              100%
            </button>
          </div>

          <button
            type="button"
            onClick={handleZoomOut}
            aria-label="Thu nhỏ bản xem trước"
            className="flex h-7 w-7 sm:h-8 sm:w-8 items-center justify-center rounded-lg border border-[#DCE7E6] bg-white text-[#152B30] hover:bg-[#F6F9F9] dark:border-[#1E353A] dark:bg-[#0D1A1E] dark:text-[#EBF7F5]"
          >
            <ZoomOut className="h-3.5 w-3.5" aria-hidden="true" />
          </button>

          <span
            data-testid="paper-preview-zoom-pct"
            className="min-w-[34px] text-center font-mono-num text-[11px] font-semibold text-[#152B30] dark:text-[#EBF7F5]"
          >
            {Math.round(effectiveScale * 100)}%
          </span>

          <button
            type="button"
            onClick={handleZoomIn}
            aria-label="Phóng to bản xem trước"
            className="flex h-7 w-7 sm:h-8 sm:w-8 items-center justify-center rounded-lg border border-[#DCE7E6] bg-white text-[#152B30] hover:bg-[#F6F9F9] dark:border-[#1E353A] dark:bg-[#0D1A1E] dark:text-[#EBF7F5]"
          >
            <ZoomIn className="h-3.5 w-3.5" aria-hidden="true" />
          </button>

          <button
            type="button"
            onClick={() => setIsFullscreen((prev) => !prev)}
            data-testid="paper-preview-fullscreen-btn"
            aria-label={isFullscreen ? 'Thoát toàn màn hình' : 'Xem toàn màn hình'}
            title={isFullscreen ? 'Thoát toàn màn hình (Esc)' : 'Phóng to toàn màn hình'}
            className={`inline-flex h-7 sm:h-8 items-center justify-center gap-1 rounded-lg border px-2 text-[11px] font-semibold whitespace-nowrap transition-colors ${
              isFullscreen
                ? 'border-[#009E8F] bg-[#009E8F] text-white hover:bg-[#008679]'
                : 'border-[#DCE7E6] bg-white text-[#152B30] hover:bg-[#F6F9F9] dark:border-[#1E353A] dark:bg-[#0D1A1E] dark:text-[#EBF7F5]'
            }`}
          >
            {isFullscreen ? (
              <>
                <Minimize2 className="h-3.5 w-3.5" aria-hidden="true" />
                <span className="hidden sm:inline">Thu nhỏ</span>
              </>
            ) : (
              <>
                <Maximize2 className="h-3.5 w-3.5" aria-hidden="true" />
                <span className="hidden sm:inline">Toàn màn hình</span>
              </>
            )}
          </button>
        </div>
      </div>

      {/* Single Persistent Paper Stage (never unmounted when toggling fullscreen) */}
      <div
        ref={stageRef}
        data-testid="paper-preview-stage"
        data-scale={effectiveScale.toFixed(3)}
        data-mode={scaleMode}
        style={{ WebkitOverflowScrolling: 'touch' }}
        className={`w-full min-w-0 overflow-auto bg-[#E2ECEB] p-1.5 sm:p-3.5 dark:bg-[#0B1518] ${
          isFullscreen ? 'min-h-0 flex-1' : 'max-h-[62vh] sm:max-h-[780px]'
        }`}
      >
        {/* Scaled layout box with overflow-hidden so unscaled 794px sheet NEVER inflates parent grid width */}
        <div
          style={{
            width: `${scaledBox.width}px`,
            height: `${scaledBox.height}px`,
            marginLeft: scaledBox.width <= effectiveContainerWidth - horizontalPadding ? 'auto' : 0,
            marginRight: scaledBox.width <= effectiveContainerWidth - horizontalPadding ? 'auto' : 0,
          }}
          className="relative shrink-0 overflow-hidden rounded-[2px] shadow-md"
        >
          <div
            ref={sheetMeasureRef}
            style={{
              width: `${paper.widthPx}px`,
              minHeight: `${paper.heightPx}px`,
              transform: `scale(${effectiveScale})`,
              transformOrigin: 'top left',
            }}
            className="relative bg-white"
          >
            {children}

            {/* Exact A4 page break visual indicators so multi-page spills are never a surprise */}
            {showPageBreaks &&
              breakOffsetsPx.map((offsetY, idx) => (
                <div
                  key={offsetY}
                  aria-hidden="true"
                  style={{ top: `${offsetY}px` }}
                  className="pointer-events-none absolute inset-x-0 z-10 flex items-center justify-center border-t-2 border-dashed border-[#009E8F]/75"
                >
                  <span className="-translate-y-1/2 bg-[#EBF5F3] px-2.5 py-0.5 font-sans text-[11px] font-semibold text-[#007A6E] shadow-xs">
                    Hết trang {idx + 1} · Sang trang {idx + 2}
                  </span>
                </div>
              ))}
          </div>
        </div>
      </div>

      {!isFullscreen && scaleMode === 'actual' && effectiveContainerWidth < paper.widthPx && (
        <div className="shrink-0 border-t border-[#DCE7E6] bg-[#F6F9F9] px-2.5 py-1 text-center text-[11px] text-[#526C72] dark:border-[#1E353A] dark:bg-[#0D1A1E] dark:text-[#93B0B5]">
          Vuốt ngang / dọc để đọc ở kích thước in thật 100%
        </div>
      )}
    </div>
  );
};
