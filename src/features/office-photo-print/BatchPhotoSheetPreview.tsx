import React, { useEffect, useMemo, useRef, useState } from 'react';
import { computePaperPreviewBox } from '../../lib/printLayout';
import {
  computeSlotFrameInsetsMm,
  type BatchPhotoPrintLayoutResult,
  type BatchPhotoPrintOptions,
  type BatchPrintPhotoItem,
  type PreparedSlotVisual,
} from '../../lib/office/photoPrintBatch';

interface BatchPhotoSheetPreviewProps {
  items: BatchPrintPhotoItem[];
  options: BatchPhotoPrintOptions;
  layoutResult: BatchPhotoPrintLayoutResult;
  pageIndex: number;
  enhancedDataUrls?: Record<string, string>;
  preparedSlotVisuals?: Record<string, PreparedSlotVisual>;
  selectedPhotoId?: string | null;
  onSelectPhoto?: (photoId: string) => void;
  onCropPhoto?: (photoId: string) => void;
  maxHeightPx?: number;
}

export const BatchPhotoSheetPreview: React.FC<BatchPhotoSheetPreviewProps> = ({
  items,
  options,
  layoutResult,
  pageIndex,
  enhancedDataUrls,
  preparedSlotVisuals,
  selectedPhotoId,
  onSelectPhoto,
  onCropPhoto,
  maxHeightPx = 420,
}) => {
  const stageRef = useRef<HTMLDivElement>(null);
  const [stageWidth, setStageWidth] = useState<number>(380);

  useEffect(() => {
    const el = stageRef.current;
    if (!el) return;
    const updateWidth = () => {
      if (el.clientWidth > 0) setStageWidth(el.clientWidth);
    };
    updateWidth();
    if (typeof ResizeObserver === 'undefined') return;
    const observer = new ResizeObserver(updateWidth);
    observer.observe(el);
    return () => observer.disconnect();
  }, []);

  const itemById = useMemo(
    () => new Map(items.map((item) => [item.id, item])),
    [items]
  );

  const { paperWidthMm, paperHeightMm, fits, pages, errorMessage } = layoutResult;
  const currentPage = pages[pageIndex] ?? pages[0];
  const effectiveMaxHeightPx = stageWidth < 420 ? Math.min(maxHeightPx, 290) : maxHeightPx;

  const previewBox = useMemo(
    () =>
      computePaperPreviewBox({
        paperWidthMm,
        paperHeightMm,
        maxWidthPx: Math.max(180, Math.min(stageWidth - 52, 420)),
        maxHeightPx: effectiveMaxHeightPx,
        referenceMaxSideMm: paperWidthMm > 297 || paperHeightMm > 297 ? 420 : 297,
      }),
    [paperWidthMm, paperHeightMm, stageWidth, effectiveMaxHeightPx]
  );

  // Empty wireframe slots so user immediately sees grid capacity (including Pola frame look!) before importing files
  const wireframeSlots = useMemo(() => {
    if (!fits || currentPage || layoutResult.capacityPerPage <= 0) return [];
    const { colsPerPage, rowsPerPage, slotWidthMm, slotHeightMm } = layoutResult;
    const marginMm = Math.max(0, options.marginMm);
    const gapMm = Math.max(0, options.gapMm);
    const printableW = Math.max(0, paperWidthMm - marginMm * 2);
    const printableH = Math.max(0, paperHeightMm - marginMm * 2);
    const gridW = colsPerPage * slotWidthMm + Math.max(0, colsPerPage - 1) * gapMm;
    const gridH = rowsPerPage * slotHeightMm + Math.max(0, rowsPerPage - 1) * gapMm;
    const startX = marginMm + (printableW - gridW) / 2;
    const startY = marginMm + (printableH - gridH) / 2;

    const slots: Array<{ index: number; xMm: number; yMm: number; wMm: number; hMm: number }> = [];
    let idx = 0;
    for (let r = 0; r < rowsPerPage; r++) {
      for (let c = 0; c < colsPerPage; c++) {
        slots.push({
          index: idx++,
          xMm: startX + c * (slotWidthMm + gapMm),
          yMm: startY + r * (slotHeightMm + gapMm),
          wMm: slotWidthMm,
          hMm: slotHeightMm,
        });
      }
    }
    return slots;
  }, [fits, currentPage, layoutResult, options.marginMm, options.gapMm, paperWidthMm, paperHeightMm]);

  if (!fits) {
    return (
      <div
        data-testid="photo-print-unfit-notice"
        className="flex min-h-[180px] items-center justify-center rounded-xl border border-[#DC3545]/40 bg-[#DC3545]/5 p-4 text-center text-xs sm:text-sm text-[#DC3545]"
      >
        {errorMessage || 'Khổ ảnh không vừa vùng in của khổ giấy hiện tại.'}
      </div>
    );
  }

  const isLandscape = paperWidthMm > paperHeightMm;
  const formatMm = (v: number) => (Number.isInteger(v) ? `${v}` : v.toFixed(1));

  return (
    <div
      ref={stageRef}
      style={{ minHeight: `${Math.min(previewBox.heightPx + 36, effectiveMaxHeightPx + 36)}px` }}
      className="flex w-full flex-col items-center justify-center py-1"
    >
      <div className="flex items-center justify-center gap-2.5">
        <div className="flex flex-col items-center">
          <div
            data-testid="photo-print-sheet-preview"
            data-paper-width-mm={paperWidthMm}
            data-paper-height-mm={paperHeightMm}
            data-frame-style={options.frameStyle}
            data-slot-count={currentPage ? currentPage.slots.length : 0}
            style={{
              width: `${previewBox.widthPx}px`,
              height: `${previewBox.heightPx}px`,
            }}
            className="relative shrink-0 overflow-hidden rounded-[6px] border border-[#B8D1CE] bg-white shadow-[0_8px_24px_rgba(21,43,48,0.12)] transition-[width,height] duration-200 ease-out dark:border-[#2A4A50] dark:shadow-[0_10px_28px_rgba(0,0,0,0.45)]"
          >
            {/* Safe printable margin guide */}
            {options.marginMm > 0 && (
              <div
                style={{
                  left: `${(options.marginMm / paperWidthMm) * 100}%`,
                  top: `${(options.marginMm / paperHeightMm) * 100}%`,
                  width: `${((paperWidthMm - options.marginMm * 2) / paperWidthMm) * 100}%`,
                  height: `${((paperHeightMm - options.marginMm * 2) / paperHeightMm) * 100}%`,
                }}
                className="pointer-events-none absolute border border-dashed border-[#009E8F]/35"
              />
            )}

            {/* Empty layout wireframe when no photos are imported yet */}
            {!currentPage &&
              wireframeSlots.map((slot) => {
                const insets = computeSlotFrameInsetsMm({
                  slotWidthMm: slot.wMm,
                  slotHeightMm: slot.hMm,
                  frameStyle: options.frameStyle,
                  innerBorderMm: options.innerBorderMm,
                  effectiveRotationDeg: 0,
                });
                return (
                  <div
                    key={slot.index}
                    style={{
                      left: `${(slot.xMm / paperWidthMm) * 100}%`,
                      top: `${(slot.yMm / paperHeightMm) * 100}%`,
                      width: `${(slot.wMm / paperWidthMm) * 100}%`,
                      height: `${(slot.hMm / paperHeightMm) * 100}%`,
                      paddingTop: `${(insets.topMm / slot.hMm) * 100}%`,
                      paddingRight: `${(insets.rightMm / slot.wMm) * 100}%`,
                      paddingBottom: `${(insets.bottomMm / slot.hMm) * 100}%`,
                      paddingLeft: `${(insets.leftMm / slot.wMm) * 100}%`,
                    }}
                    className={`absolute box-border ${
                      insets.hasFrame
                        ? 'border border-[#C9D8D7] bg-white'
                        : 'border border-dashed border-[#9DBAB7] bg-[#F1F7F6]/80'
                    }`}
                  >
                    <div
                      className={`flex h-full w-full items-center justify-center text-[10px] font-mono-num font-semibold text-[#607D82] ${
                        insets.hasFrame ? 'border border-dashed border-[#9DBAB7] bg-[#F1F7F6]/80' : ''
                      }`}
                    >
                      {slot.index + 1}
                    </div>
                  </div>
                );
              })}

            {/* Populated photo slots */}
            {currentPage &&
              currentPage.slots.map((slot) => {
                const item = itemById.get(slot.photoId);
                if (!item) return null;

                const leftPct = (slot.xMm / paperWidthMm) * 100;
                const topPct = (slot.yMm / paperHeightMm) * 100;
                const widthPct = (slot.widthMm / paperWidthMm) * 100;
                const heightPct = (slot.heightMm / paperHeightMm) * 100;

                const insets = computeSlotFrameInsetsMm({
                  slotWidthMm: slot.widthMm,
                  slotHeightMm: slot.heightMm,
                  frameStyle: options.frameStyle,
                  innerBorderMm: options.innerBorderMm,
                  effectiveRotationDeg: slot.effectiveRotationDeg,
                });

                const innerW = Math.max(1, slot.widthMm - insets.leftMm - insets.rightMm);
                const innerH = Math.max(1, slot.heightMm - insets.topMm - insets.bottomMm);

                // CSS padding-% is relative to element width, so compute exact inner box with absolute positioning!
                const innerLeftPct = (insets.leftMm / slot.widthMm) * 100;
                const innerTopPct = (insets.topMm / slot.heightMm) * 100;
                const innerWidthPct = (innerW / slot.widthMm) * 100;
                const innerHeightPct = (innerH / slot.heightMm) * 100;

                const rot = slot.effectiveRotationDeg;
                const isSideways = rot === 90 || rot === 270;
                const fitClass = options.fitMode === 'cover' ? 'object-cover' : 'object-contain';
                const prepared = preparedSlotVisuals?.[item.id];
                const useBaked = Boolean(prepared?.bakedSlotTransform);
                const displaySrc = prepared?.dataUrl ?? enhancedDataUrls?.[item.id] ?? item.dataUrl;
                const isSelected = selectedPhotoId === item.id;

                return (
                  <div
                    key={`${slot.pageIndex}-${slot.slotIndex}`}
                    data-slot-photo-id={slot.photoId}
                    data-effective-rotation={rot}
                    data-frame-pola={insets.isPolaroid ? 'true' : 'false'}
                    data-crop-baked={useBaked ? 'true' : 'false'}
                    onClick={() => onSelectPhoto?.(item.id)}
                    onDoubleClick={(e) => {
                      e.stopPropagation();
                      onCropPhoto?.(item.id);
                    }}
                    title={`${item.name} (bấm chọn chỉnh màu · bấm đúp để căn chỉnh / crop thủ công)`}
                    style={{
                      left: `${leftPct}%`,
                      top: `${topPct}%`,
                      width: `${widthPct}%`,
                      height: `${heightPct}%`,
                    }}
                    className={`absolute ${onSelectPhoto ? 'cursor-pointer' : ''}`}
                  >
                    <div
                      className={`relative h-full w-full bg-white ${
                        insets.hasFrame ? 'ring-1 ring-inset ring-[#CEDBDB]' : ''
                      } ${isSelected ? 'ring-2 ring-inset ring-[#009E8F]' : ''}`}
                    >
                      <div
                        style={{
                          left: `${innerLeftPct}%`,
                          top: `${innerTopPct}%`,
                          width: `${innerWidthPct}%`,
                          height: `${innerHeightPct}%`,
                        }}
                        className={`absolute overflow-hidden bg-white ${
                          insets.isPolaroid ? 'ring-1 ring-inset ring-black/10' : ''
                        }`}
                      >
                        {useBaked ? (
                          <img
                            src={displaySrc}
                            alt={item.name}
                            referrerPolicy="no-referrer"
                            className="h-full w-full object-cover"
                          />
                        ) : isSideways ? (
                          <img
                            src={displaySrc}
                            alt={item.name}
                            referrerPolicy="no-referrer"
                            style={{
                              width: `${(innerH / innerW) * 100}%`,
                              height: `${(innerW / innerH) * 100}%`,
                              transform: `translate(-50%, -50%) rotate(${rot}deg)`,
                            }}
                            className={`absolute left-1/2 top-1/2 max-w-none ${fitClass}`}
                          />
                        ) : (
                          <img
                            src={displaySrc}
                            alt={item.name}
                            referrerPolicy="no-referrer"
                            style={rot === 180 ? { transform: 'rotate(180deg)' } : undefined}
                            className={`h-full w-full ${fitClass}`}
                          />
                        )}
                      </div>
                    </div>

                    {options.showCutMarks && (
                      <>
                        <span className="pointer-events-none absolute -left-1 top-0 h-px w-1.5 bg-[#152B30]/75" />
                        <span className="pointer-events-none absolute left-0 -top-1 h-1.5 w-px bg-[#152B30]/75" />
                        <span className="pointer-events-none absolute -right-1 top-0 h-px w-1.5 bg-[#152B30]/75" />
                        <span className="pointer-events-none absolute right-0 -top-1 h-1.5 w-px bg-[#152B30]/75" />
                        <span className="pointer-events-none absolute -left-1 bottom-0 h-px w-1.5 bg-[#152B30]/75" />
                        <span className="pointer-events-none absolute left-0 -bottom-1 h-1.5 w-px bg-[#152B30]/75" />
                        <span className="pointer-events-none absolute -right-1 bottom-0 h-px w-1.5 bg-[#152B30]/75" />
                        <span className="pointer-events-none absolute right-0 -bottom-1 h-1.5 w-px bg-[#152B30]/75" />
                      </>
                    )}
                  </div>
                );
              })}
          </div>

          {/* Horizontal width ruler */}
          <div
            style={{ width: `${previewBox.widthPx}px` }}
            className="mt-2 flex items-center gap-1.5 transition-[width] duration-200 ease-out"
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
          className="mb-5 flex flex-col items-center justify-between transition-[height] duration-200 ease-out"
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
