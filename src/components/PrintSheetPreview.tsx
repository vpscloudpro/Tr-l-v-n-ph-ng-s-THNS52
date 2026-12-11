import React, { useEffect, useMemo, useRef, useState } from 'react';
import { computePaperPreviewBox } from '../lib/printLayout';
import type { PrintLayout, PrintLayoutResult } from '../types/photobooth';

interface PrintSheetPreviewProps {
  photoDataUrl: string;
  photoDataUrls?: Record<string, string>;
  layout: PrintLayout;
  layoutResult: PrintLayoutResult;
  pageIndex?: number;
  maxHeightPx?: number;
}

export const PrintSheetPreview: React.FC<PrintSheetPreviewProps> = ({
  photoDataUrl,
  photoDataUrls,
  layout,
  layoutResult,
  pageIndex = 0,
  maxHeightPx = 360,
}) => {
  const stageRef = useRef<HTMLDivElement>(null);
  const [stageWidth, setStageWidth] = useState<number>(320);

  useEffect(() => {
    const el = stageRef.current;
    if (!el) return;

    const updateWidth = () => {
      const w = el.clientWidth;
      if (w > 0) {
        setStageWidth(w);
      }
    };

    updateWidth();
    if (typeof ResizeObserver === 'undefined') return;
    const observer = new ResizeObserver(updateWidth);
    observer.observe(el);
    return () => observer.disconnect();
  }, []);

  const { paperWidthMm, paperHeightMm, fits, pages, errorMessage } = layoutResult;
  const currentPage = pages[pageIndex] ?? pages[0];

  const effectiveMaxHeightPx = stageWidth < 420 ? Math.min(maxHeightPx, 240) : maxHeightPx;

  // Reserve room for right-side height dimension label so sheet never overflows mobile containers
  const previewBox = useMemo(
    () =>
      computePaperPreviewBox({
        paperWidthMm,
        paperHeightMm,
        maxWidthPx: Math.max(168, Math.min(stageWidth - 46, 330)),
        maxHeightPx: effectiveMaxHeightPx,
      }),
    [paperWidthMm, paperHeightMm, stageWidth, effectiveMaxHeightPx]
  );

  if (!fits || !currentPage) {
    return (
      <div className="flex min-h-[140px] items-center justify-center rounded-xl border border-[#DC3545]/40 bg-[#DC3545]/5 p-4 text-center text-xs sm:text-sm text-[#DC3545]">
        {errorMessage || 'Không thể sắp xếp ảnh trên khổ giấy đã chọn.'}
      </div>
    );
  }

  const isLandscape = paperWidthMm > paperHeightMm;
  const formatMm = (v: number) => (Number.isInteger(v) ? `${v}` : v.toFixed(1));

  return (
    <div
      ref={stageRef}
      style={{ minHeight: `${Math.min(previewBox.heightPx + 34, effectiveMaxHeightPx + 34)}px` }}
      className="flex w-full flex-col items-center justify-center py-1"
    >
      <div className="flex items-center justify-center gap-2.5">
        <div className="flex flex-col items-center">
          {/* True-ratio physical paper sheet */}
          <div
            data-testid="print-sheet-preview"
            data-paper-width-mm={paperWidthMm}
            data-paper-height-mm={paperHeightMm}
            data-preview-aspect={previewBox.aspectRatio}
            style={{
              width: `${previewBox.widthPx}px`,
              height: `${previewBox.heightPx}px`,
            }}
            className="relative shrink-0 overflow-hidden rounded-[6px] border border-[#B8D1CE] bg-white shadow-[0_8px_24px_rgba(21,43,48,0.12)] transition-[width,height] duration-300 ease-out dark:border-[#2A4A50] dark:shadow-[0_10px_28px_rgba(0,0,0,0.45)]"
          >
            {/* Safe printable margin guide */}
            <div
              style={{
                left: `${(layout.marginMm / paperWidthMm) * 100}%`,
                top: `${(layout.marginMm / paperHeightMm) * 100}%`,
                width: `${((paperWidthMm - layout.marginMm * 2) / paperWidthMm) * 100}%`,
                height: `${((paperHeightMm - layout.marginMm * 2) / paperHeightMm) * 100}%`,
              }}
              className="pointer-events-none absolute border border-dashed border-[#009E8F]/35"
            />

            {currentPage.photos.map((photo) => {
              const leftPct = (photo.xMm / paperWidthMm) * 100;
              const topPct = (photo.yMm / paperHeightMm) * 100;
              const widthPct = (photo.widthMm / paperWidthMm) * 100;
              const heightPct = (photo.heightMm / paperHeightMm) * 100;
              const slotSrc = (photo.sizeLabel && photoDataUrls?.[photo.sizeLabel]) || photoDataUrl;
              const slotAlt = photo.sizeLabel
                ? `Ảnh thẻ ${photo.sizeLabel} ${photo.rotated90 ? 'ngang ' : ''}${photo.index + 1}`
                : `Ảnh thẻ ${photo.index + 1}`;

              return (
                <div
                  key={photo.index}
                  data-size-label={photo.sizeLabel}
                  data-rotated={photo.rotated90 ? '90' : '0'}
                  style={{
                    left: `${leftPct}%`,
                    top: `${topPct}%`,
                    width: `${widthPct}%`,
                    height: `${heightPct}%`,
                  }}
                  className="absolute"
                >
                  <div className="relative h-full w-full overflow-hidden bg-slate-100">
                    {photo.rotated90 ? (
                      <img
                        src={slotSrc}
                        alt={slotAlt}
                        referrerPolicy="no-referrer"
                        style={{
                          width: `${(photo.heightMm / photo.widthMm) * 100}%`,
                          height: `${(photo.widthMm / photo.heightMm) * 100}%`,
                          transform: 'translate(-50%, -50%) rotate(90deg)',
                        }}
                        className="absolute left-1/2 top-1/2 max-w-none object-cover"
                      />
                    ) : (
                      <img
                        src={slotSrc}
                        alt={slotAlt}
                        referrerPolicy="no-referrer"
                        className="h-full w-full object-cover"
                      />
                    )}
                  </div>

                  {layout.showCutMarks && (
                    <>
                      <span className="pointer-events-none absolute -left-1 top-0 h-px w-1.5 bg-[#152B30]/70" />
                      <span className="pointer-events-none absolute left-0 -top-1 h-1.5 w-px bg-[#152B30]/70" />
                      <span className="pointer-events-none absolute -right-1 top-0 h-px w-1.5 bg-[#152B30]/70" />
                      <span className="pointer-events-none absolute right-0 -top-1 h-1.5 w-px bg-[#152B30]/70" />
                      <span className="pointer-events-none absolute -left-1 bottom-0 h-px w-1.5 bg-[#152B30]/70" />
                      <span className="pointer-events-none absolute left-0 -bottom-1 h-1.5 w-px bg-[#152B30]/70" />
                      <span className="pointer-events-none absolute -right-1 bottom-0 h-px w-1.5 bg-[#152B30]/70" />
                      <span className="pointer-events-none absolute right-0 -bottom-1 h-1.5 w-px bg-[#152B30]/70" />
                    </>
                  )}
                </div>
              );
            })}
          </div>

          {/* Horizontal width ruler */}
          <div
            style={{ width: `${previewBox.widthPx}px` }}
            className="mt-2 flex items-center gap-1.5 transition-[width] duration-300 ease-out"
            aria-hidden="true"
          >
            <span className="h-2 w-px bg-[#8AA6AB]" />
            <span className="h-px flex-1 bg-[#B8D1CE] dark:bg-[#2A4A50]" />
            <span className="font-mono-num text-[10px] font-semibold text-[#526C72] dark:text-[#93B0B5] whitespace-nowrap">
              {formatMm(paperWidthMm)} mm · {isLandscape ? 'Ngang' : 'Dọc'}
            </span>
            <span className="h-px flex-1 bg-[#B8D1CE] dark:bg-[#2A4A50]" />
            <span className="h-2 w-px bg-[#8AA6AB]" />
          </div>
        </div>

        {/* Vertical height ruler */}
        <div
          style={{ height: `${previewBox.heightPx}px` }}
          className="mb-5 flex flex-col items-center justify-between transition-[height] duration-300 ease-out"
          aria-hidden="true"
        >
          <span className="h-px w-2 bg-[#8AA6AB]" />
          <span className="w-px flex-1 bg-[#B8D1CE] dark:bg-[#2A4A50]" />
          <span className="my-1 font-mono-num text-[10px] font-semibold text-[#526C72] dark:text-[#93B0B5] [writing-mode:vertical-rl]">
            {formatMm(paperHeightMm)} mm
          </span>
          <span className="w-px flex-1 bg-[#B8D1CE] dark:bg-[#2A4A50]" />
          <span className="h-px w-2 bg-[#8AA6AB]" />
        </div>
      </div>
    </div>
  );
};
