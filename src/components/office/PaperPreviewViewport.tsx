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
  /** Nội dung tờ giấy ở đúng kích thước thực (794px cho A4) */
  children: React.ReactNode;
}

/**
 * Khung xem trước bản in chuẩn kích thước thực (WYSIWYG):
 * - Luôn giữ nguyên bề rộng khổ giấy thực (794px cho A4) nên không bao giờ bị bóp cột,
 *   cắt dòng sai hay vỡ bố cục 2 cột trên màn hình mobile.
 * - Đo bề rộng thật từ khung cha cố định (`w-full min-w-0`) và bọc tờ giấy trong
 *   `overflow-hidden` theo kích thước đã scale để tuyệt đối không làm phình grid hay tràn màn hình.
 */
export const PaperPreviewViewport: React.FC<PaperPreviewViewportProps> = ({
  paper = A4_PAPER_PX,
  showPageBreaks = true,
  paperLabel,
  children,
}) => {
  const inlineWrapperRef = useRef<HTMLDivElement>(null);
  const fullscreenStageRef = useRef<HTMLDivElement>(null);
  const sheetMeasureRef = useRef<HTMLDivElement>(null);

  const [scaleMode, setScaleMode] = useState<PaperPreviewScaleMode>('fit');
  const [customScale, setCustomScale] = useState<number>(1);
  const [containerWidth, setContainerWidth] = useState<number>(0);
  const [contentHeight, setContentHeight] = useState<number>(paper.heightPx);
  const [isFullscreen, setIsFullscreen] = useState<boolean>(false);

  // Measure the outer non-expanding wrapper (never affected by inner 794px paper width)
  useEffect(() => {
    const target = isFullscreen ? fullscreenStageRef.current : inlineWrapperRef.current;
    if (!target) return;

    const updateWidth = () => {
      const w = target.clientWidth;
      if (w > 0) setContainerWidth(w);
    };
    updateWidth();

    if (typeof ResizeObserver === 'undefined') return;
    const ro = new ResizeObserver(() => updateWidth());
    ro.observe(target);
    return () => ro.disconnect();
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
  }, [paper.heightPx, isFullscreen]);

  // Close fullscreen on Escape key
  useEffect(() => {
    if (!isFullscreen) return;
    const handleKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setIsFullscreen(false);
    };
    window.addEventListener('keydown', handleKey);
    return () => window.removeEventListener('keydown', handleKey);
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

  const renderToolbar = (inFullscreen: boolean) => (
    <div className="flex flex-wrap items-center justify-between gap-1.5 border-b border-[#DCE7E6] bg-white/95 px-2.5 py-1.5 dark:border-[#1E353A] dark:bg-[#101F23]/95">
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
          aria-label={inFullscreen ? 'Thoát toàn màn hình' : 'Xem toàn màn hình'}
          className="flex h-7 w-7 sm:h-8 sm:w-8 items-center justify-center rounded-lg border border-[#DCE7E6] bg-white text-[#152B30] hover:bg-[#F6F9F9] dark:border-[#1E353A] dark:bg-[#0D1A1E] dark:text-[#EBF7F5]"
        >
          {inFullscreen ? (
            <Minimize2 className="h-3.5 w-3.5" aria-hidden="true" />
          ) : (
            <Maximize2 className="h-3.5 w-3.5" aria-hidden="true" />
          )}
        </button>
      </div>
    </div>
  );

  const renderPaperCanvas = (stageRef: React.RefObject<HTMLDivElement | null> | null, tall: boolean) => (
    <div
      ref={stageRef ?? undefined}
      data-testid="paper-preview-stage"
      data-scale={effectiveScale.toFixed(3)}
      data-mode={scaleMode}
      style={{ WebkitOverflowScrolling: 'touch' }}
      className={`w-full min-w-0 overflow-auto bg-[#E2ECEB] p-1.5 sm:p-3.5 dark:bg-[#0B1518] ${
        tall ? 'flex-1' : 'max-h-[62vh] sm:max-h-[780px]'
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
  );

  return (
    <>
      <div
        ref={inlineWrapperRef}
        className="w-full max-w-full min-w-0 overflow-hidden rounded-xl sm:rounded-2xl border border-[#DCE7E6] bg-white dark:border-[#1E353A] dark:bg-[#101F23]"
      >
        {renderToolbar(false)}
        {!isFullscreen && renderPaperCanvas(null, false)}
        {scaleMode === 'actual' && effectiveContainerWidth < paper.widthPx && (
          <div className="border-t border-[#DCE7E6] bg-[#F6F9F9] px-2.5 py-1 text-center text-[11px] text-[#526C72] dark:border-[#1E353A] dark:bg-[#0D1A1E] dark:text-[#93B0B5]">
            Vuốt ngang / dọc để đọc ở kích thước in thật 100%
          </div>
        )}
      </div>

      {/* Fullscreen Paper Inspection Overlay */}
      {isFullscreen && (
        <div
          role="dialog"
          aria-modal="true"
          aria-label="Xem bản in toàn màn hình"
          className="fixed inset-0 z-50 flex flex-col bg-[#0B1518]/90 backdrop-blur-xs"
        >
          {renderToolbar(true)}
          {renderPaperCanvas(fullscreenStageRef, true)}
        </div>
      )}
    </>
  );
};
