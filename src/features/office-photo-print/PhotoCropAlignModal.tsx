import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlignCenterHorizontal,
  AlignEndHorizontal,
  AlignEndVertical,
  AlignStartHorizontal,
  AlignStartVertical,
  Check,
  ChevronLeft,
  ChevronRight,
  FlipHorizontal2,
  Grid3X3,
  Move,
  RotateCcw,
  RotateCw,
  X,
  ZoomIn,
  ZoomOut,
} from 'lucide-react';
import { applyPixelAdjustments } from '../../lib/imageProcessor';
import { computeCoverCropRect, getFlipScale } from '../../lib/photoGeometry';
import {
  applyDragDeltaToBatchCrop,
  assessPhotoSlotAspectMismatch,
  cloneBatchCrop,
  computeVisualCropWindowMm,
  DEFAULT_BATCH_CROP,
  getEffectivePhotoEnhance,
  getPhotoPrintSize,
  hasActiveEnhance,
  loadImageElement,
  normalizeQuarterRotation,
  renderRotatedPhotoCanvas,
  type BatchPhotoCropState,
  type BatchPhotoEnhanceSettings,
  type BatchPhotoPrintLayoutResult,
  type BatchPhotoPrintOptions,
  type BatchPrintPhotoItem,
  type QuarterRotationDeg,
} from '../../lib/office/photoPrintBatch';

interface PhotoCropAlignModalProps {
  items: BatchPrintPhotoItem[];
  activeIndex: number;
  options: BatchPhotoPrintOptions;
  layoutResult: BatchPhotoPrintLayoutResult;
  globalEnhance: BatchPhotoEnhanceSettings;
  onChangeIndex: (nextIndex: number) => void;
  onApply: (
    photoId: string,
    nextCrop: BatchPhotoCropState | undefined,
    nextRotationDeg: QuarterRotationDeg
  ) => void;
  onClose: () => void;
}

interface StageWindowBox {
  winX: number;
  winY: number;
  winW: number;
  winH: number;
  cardX: number;
  cardY: number;
  cardW: number;
  cardH: number;
}

export const PhotoCropAlignModal: React.FC<PhotoCropAlignModalProps> = ({
  items,
  activeIndex,
  options,
  layoutResult,
  globalEnhance,
  onChangeIndex,
  onApply,
  onClose,
}) => {
  const safeIndex = Math.max(0, Math.min(items.length - 1, activeIndex));
  const photo = items[safeIndex];

  const [draftCrop, setDraftCrop] = useState<BatchPhotoCropState>(() =>
    cloneBatchCrop(photo?.crop ?? DEFAULT_BATCH_CROP)
  );
  const [draftRotationDeg, setDraftRotationDeg] = useState<QuarterRotationDeg>(
    photo?.rotationDeg ?? 0
  );
  const [showGrid, setShowGrid] = useState<boolean>(true);
  const [isDragging, setIsDragging] = useState<boolean>(false);
  const [uprightCanvas, setUprightCanvas] = useState<HTMLCanvasElement | null>(null);
  const [stageDims, setStageDims] = useState<{ w: number; h: number }>({ w: 560, h: 400 });

  const stageContainerRef = useRef<HTMLDivElement>(null);
  const canvasRef = useRef<HTMLCanvasElement>(null);
  const windowBoxRef = useRef<StageWindowBox>({
    winX: 80,
    winY: 40,
    winW: 400,
    winH: 320,
    cardX: 80,
    cardY: 40,
    cardW: 400,
    cardH: 320,
  });
  const dragPointerRef = useRef<{
    pointerId: number;
    lastX: number;
    lastY: number;
  } | null>(null);

  // Sync draft state when switching between photos in the batch
  useEffect(() => {
    if (!photo) return;
    setDraftCrop(cloneBatchCrop(photo.crop ?? DEFAULT_BATCH_CROP));
    setDraftRotationDeg(photo.rotationDeg);
  }, [photo?.id]);

  // Escape key closes modal
  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        onClose();
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [onClose]);

  // Measure responsive stage container
  useEffect(() => {
    const el = stageContainerRef.current;
    if (!el) return;
    const measure = () => {
      const w = Math.max(260, Math.floor(el.clientWidth));
      const h = Math.max(240, Math.min(460, Math.floor(el.clientHeight || 380)));
      setStageDims({ w, h });
    };
    measure();
    if (typeof ResizeObserver === 'undefined') return;
    const observer = new ResizeObserver(measure);
    observer.observe(el);
    return () => observer.disconnect();
  }, []);

  const effectiveEnhance = useMemo(
    () => (photo ? getEffectivePhotoEnhance(photo, globalEnhance) : globalEnhance),
    [photo, globalEnhance]
  );

  // Load and prepare upright preview canvas (including userRotationDeg + active lighting/beauty)
  useEffect(() => {
    if (!photo) return;
    let cancelled = false;
    (async () => {
      try {
        const img = await loadImageElement(photo.dataUrl);
        if (cancelled) return;
        const rotated = renderRotatedPhotoCanvas(img, draftRotationDeg);
        const maxSide = 1000;
        const scale = Math.min(1, maxSide / Math.max(1, rotated.width, rotated.height));
        const outW = Math.max(1, Math.round(rotated.width * scale));
        const outH = Math.max(1, Math.round(rotated.height * scale));

        const previewCanvas = document.createElement('canvas');
        previewCanvas.width = outW;
        previewCanvas.height = outH;
        const ctx = previewCanvas.getContext('2d', { willReadFrequently: true });
        if (!ctx) return;
        ctx.imageSmoothingEnabled = true;
        ctx.imageSmoothingQuality = 'high';
        ctx.drawImage(rotated, 0, 0, outW, outH);

        if (hasActiveEnhance(effectiveEnhance)) {
          const imgData = ctx.getImageData(0, 0, outW, outH);
          applyPixelAdjustments(imgData, effectiveEnhance.lighting, effectiveEnhance.beauty, null);
          ctx.putImageData(imgData, 0, 0);
        }

        if (!cancelled) {
          setUprightCanvas(previewCanvas);
        }
      } catch {
        if (!cancelled) setUprightCanvas(null);
      }
    })();
    return () => {
      cancelled = true;
    };
  }, [photo?.id, photo?.dataUrl, draftRotationDeg, effectiveEnhance]);

  const visualWindow = useMemo(() => {
    if (!photo) {
      return {
        cardWidthMm: 100,
        cardHeightMm: 150,
        windowWidthMm: 100,
        windowHeightMm: 150,
        insetsVisual: { topMm: 0, rightMm: 0, bottomMm: 0, leftMm: 0 },
        isPolaroid: false,
        hasFrame: false,
      };
    }
    return computeVisualCropWindowMm({
      photoWidth: photo.width,
      photoHeight: photo.height,
      userRotationDeg: draftRotationDeg,
      slotWidthMm: layoutResult.slotWidthMm || getPhotoPrintSize(options.sizeId).widthMm,
      slotHeightMm: layoutResult.slotHeightMm || getPhotoPrintSize(options.sizeId).heightMm,
      frameStyle: options.frameStyle,
      innerBorderMm: options.innerBorderMm,
      autoMatchPhotoOrientation: options.autoMatchPhotoOrientation,
    });
  }, [
    photo,
    draftRotationDeg,
    layoutResult.slotWidthMm,
    layoutResult.slotHeightMm,
    options.sizeId,
    options.frameStyle,
    options.innerBorderMm,
    options.autoMatchPhotoOrientation,
  ]);

  const mismatch = useMemo(() => {
    if (!photo) return null;
    return assessPhotoSlotAspectMismatch({
      photoWidth: photo.width,
      photoHeight: photo.height,
      userRotationDeg: draftRotationDeg,
      slotWidthMm: layoutResult.slotWidthMm || getPhotoPrintSize(options.sizeId).widthMm,
      slotHeightMm: layoutResult.slotHeightMm || getPhotoPrintSize(options.sizeId).heightMm,
      frameStyle: options.frameStyle,
      innerBorderMm: options.innerBorderMm,
      autoMatchPhotoOrientation: options.autoMatchPhotoOrientation,
    });
  }, [
    photo,
    draftRotationDeg,
    layoutResult.slotWidthMm,
    layoutResult.slotHeightMm,
    options.sizeId,
    options.frameStyle,
    options.innerBorderMm,
    options.autoMatchPhotoOrientation,
  ]);

  // Draw interactive ghost-overflow canvas
  useEffect(() => {
    const canvas = canvasRef.current;
    if (!canvas) return;
    const dpr = Math.min(2, window.devicePixelRatio || 1);
    const { w: stageW, h: stageH } = stageDims;
    canvas.width = Math.round(stageW * dpr);
    canvas.height = Math.round(stageH * dpr);

    const ctx = canvas.getContext('2d');
    if (!ctx) return;

    ctx.save();
    ctx.scale(dpr, dpr);

    // Dark studio backdrop
    ctx.fillStyle = '#0D181B';
    ctx.fillRect(0, 0, stageW, stageH);

    // Subtle checkerboard hint outside frame
    const padX = Math.max(24, stageW * 0.11);
    const padY = Math.max(20, stageH * 0.1);
    const availW = Math.max(120, stageW - padX * 2);
    const availH = Math.max(120, stageH - padY * 2);

    // Fit full card (including Polaroid white chin or frame) into available box
    const cardScale = Math.min(
      availW / Math.max(1, visualWindow.cardWidthMm),
      availH / Math.max(1, visualWindow.cardHeightMm)
    );
    const cardW = visualWindow.cardWidthMm * cardScale;
    const cardH = visualWindow.cardHeightMm * cardScale;
    const cardX = (stageW - cardW) / 2;
    const cardY = (stageH - cardH) / 2;

    const winX = cardX + visualWindow.insetsVisual.leftMm * cardScale;
    const winY = cardY + visualWindow.insetsVisual.topMm * cardScale;
    const winW = visualWindow.windowWidthMm * cardScale;
    const winH = visualWindow.windowHeightMm * cardScale;

    windowBoxRef.current = { winX, winY, winW, winH, cardX, cardY, cardW, cardH };

    if (uprightCanvas) {
      const srcW = uprightCanvas.width;
      const srcH = uprightCanvas.height;
      const rect = computeCoverCropRect(
        srcW,
        srcH,
        winW / Math.max(1, winH),
        draftCrop.zoom,
        draftCrop.panX,
        draftCrop.panY
      );
      const s = winW / Math.max(1, rect.sw);
      const fullX = -winW / 2 - rect.sx * s;
      const fullY = -winH / 2 - rect.sy * s;
      const fullW = srcW * s;
      const fullH = srcH * s;

      const cx = winX + winW / 2;
      const cy = winY + winH / 2;
      const rad = (draftCrop.fineRotationDeg * Math.PI) / 180;
      const absSin = Math.abs(Math.sin(rad));
      const absCos = Math.abs(Math.cos(rad));
      const rotCoverScale =
        rad === 0
          ? 1
          : Math.max((winW * absCos + winH * absSin) / winW, (winW * absSin + winH * absCos) / winH);
      const { scaleX, scaleY } = getFlipScale(draftCrop.flipHorizontal, false);

      ctx.imageSmoothingEnabled = true;
      ctx.imageSmoothingQuality = 'high';

      // Pass 1: Ghost-overflow dimmed full image outside crop window
      ctx.save();
      ctx.globalAlpha = 0.28;
      ctx.translate(cx, cy);
      if (rad !== 0) ctx.rotate(rad);
      if (rotCoverScale !== 1 || scaleX !== 1 || scaleY !== 1) {
        ctx.scale(rotCoverScale * scaleX, rotCoverScale * scaleY);
      }
      ctx.drawImage(uprightCanvas, fullX, fullY, fullW, fullH);
      ctx.restore();

      // If framed / Pola, draw translucent white card surround outside the inner photo window
      if (visualWindow.hasFrame) {
        ctx.save();
        ctx.beginPath();
        ctx.rect(cardX, cardY, cardW, cardH);
        // Cut out inner photo window using evenodd
        ctx.rect(winX, winY, winW, winH);
        ctx.fillStyle = visualWindow.isPolaroid
          ? 'rgba(255, 255, 255, 0.9)'
          : 'rgba(255, 255, 255, 0.84)';
        ctx.fill('evenodd');

        ctx.strokeStyle = 'rgba(206, 219, 219, 0.9)';
        ctx.lineWidth = 1;
        ctx.strokeRect(cardX + 0.5, cardY + 0.5, cardW - 1, cardH - 1);

        if (visualWindow.isPolaroid) {
          const chinHeight = cardY + cardH - (winY + winH);
          if (chinHeight >= 18) {
            ctx.fillStyle = 'rgba(82, 108, 114, 0.65)';
            ctx.font = '600 10px ui-sans-serif, system-ui, sans-serif';
            ctx.textAlign = 'center';
            ctx.textBaseline = 'middle';
            ctx.fillText('Khung Pola', cardX + cardW / 2, winY + winH + chinHeight / 2);
          }
        }
        ctx.restore();
      }

      // Pass 2: Bright crisp clipped target print window
      ctx.save();
      ctx.beginPath();
      ctx.rect(winX, winY, winW, winH);
      ctx.clip();
      ctx.fillStyle = '#FFFFFF';
      ctx.fillRect(winX, winY, winW, winH);
      ctx.translate(cx, cy);
      if (rad !== 0) ctx.rotate(rad);
      if (rotCoverScale !== 1 || scaleX !== 1 || scaleY !== 1) {
        ctx.scale(rotCoverScale * scaleX, rotCoverScale * scaleY);
      }
      ctx.drawImage(uprightCanvas, fullX, fullY, fullW, fullH);
      ctx.restore();
    }

    // Pass 3: Rule of thirds overlay
    if (showGrid) {
      ctx.save();
      ctx.strokeStyle = isDragging ? 'rgba(255, 255, 255, 0.62)' : 'rgba(255, 255, 255, 0.34)';
      ctx.lineWidth = 1;
      for (const frac of [1 / 3, 2 / 3]) {
        const gx = Math.round(winX + winW * frac) + 0.5;
        const gy = Math.round(winY + winH * frac) + 0.5;
        ctx.beginPath();
        ctx.moveTo(gx, winY);
        ctx.lineTo(gx, winY + winH);
        ctx.stroke();

        ctx.beginPath();
        ctx.moveTo(winX, gy);
        ctx.lineTo(winX + winW, gy);
        ctx.stroke();
      }
      ctx.restore();
    }

    // Print window border & corner L-handles
    ctx.save();
    ctx.strokeStyle = '#22D7BE';
    ctx.lineWidth = 1.5;
    ctx.strokeRect(winX + 0.5, winY + 0.5, winW - 1, winH - 1);

    const handleLen = Math.min(18, winW * 0.14, winH * 0.14);
    ctx.strokeStyle = visualWindow.hasFrame ? '#007B6F' : '#FFFFFF';
    ctx.lineWidth = 2.5;
    ctx.lineCap = 'square';
    const corners: Array<[number, number, number, number]> = [
      [winX, winY, 1, 1],
      [winX + winW, winY, -1, 1],
      [winX, winY + winH, 1, -1],
      [winX + winW, winY + winH, -1, -1],
    ];
    for (const [x, y, sx, sy] of corners) {
      ctx.beginPath();
      ctx.moveTo(x + sx * handleLen, y);
      ctx.lineTo(x, y);
      ctx.lineTo(x, y + sy * handleLen);
      ctx.stroke();
    }
    ctx.restore();

    ctx.restore();
  }, [stageDims, uprightCanvas, visualWindow, draftCrop, showGrid, isDragging]);

  // Mouse wheel zoom directly over the canvas stage
  useEffect(() => {
    const canvas = canvasRef.current;
    if (!canvas) return;
    const onWheel = (e: WheelEvent) => {
      e.preventDefault();
      const step = e.deltaY < 0 ? 0.12 : -0.12;
      setDraftCrop((prev) =>
        cloneBatchCrop({
          ...prev,
          zoom: Math.max(1, Math.min(3.5, prev.zoom + step)),
          customized: true,
        })
      );
    };
    canvas.addEventListener('wheel', onWheel, { passive: false });
    return () => canvas.removeEventListener('wheel', onWheel);
  }, []);

  if (!photo) return null;

  const handlePointerDown = (e: React.PointerEvent<HTMLCanvasElement>) => {
    e.currentTarget.setPointerCapture(e.pointerId);
    dragPointerRef.current = {
      pointerId: e.pointerId,
      lastX: e.clientX,
      lastY: e.clientY,
    };
    setIsDragging(true);
  };

  const handlePointerMove = (e: React.PointerEvent<HTMLCanvasElement>) => {
    const drag = dragPointerRef.current;
    if (!drag || drag.pointerId !== e.pointerId || !uprightCanvas) return;
    const dx = e.clientX - drag.lastX;
    const dy = e.clientY - drag.lastY;
    if (dx === 0 && dy === 0) return;
    drag.lastX = e.clientX;
    drag.lastY = e.clientY;

    const { winW, winH } = windowBoxRef.current;
    setDraftCrop((prev) =>
      applyDragDeltaToBatchCrop({
        crop: prev,
        deltaXPx: dx,
        deltaYPx: dy,
        windowWidthPx: winW,
        windowHeightPx: winH,
        sourceWidth: uprightCanvas.width,
        sourceHeight: uprightCanvas.height,
      })
    );
  };

  const handlePointerUp = (e: React.PointerEvent<HTMLCanvasElement>) => {
    if (dragPointerRef.current?.pointerId === e.pointerId) {
      dragPointerRef.current = null;
      setIsDragging(false);
    }
  };

  const handleQuickAlign = (preset: 'left' | 'center' | 'right' | 'top' | 'bottom') => {
    setDraftCrop((prev) => {
      const flipSign = prev.flipHorizontal ? -1 : 1;
      if (preset === 'center') {
        return cloneBatchCrop({ ...prev, panX: 0, panY: 0, customized: true });
      }
      if (preset === 'left') {
        return cloneBatchCrop({ ...prev, panX: 1 * flipSign, customized: true });
      }
      if (preset === 'right') {
        return cloneBatchCrop({ ...prev, panX: -1 * flipSign, customized: true });
      }
      if (preset === 'top') {
        return cloneBatchCrop({ ...prev, panY: 1, customized: true });
      }
      return cloneBatchCrop({ ...prev, panY: -1, customized: true });
    });
  };

  const handleResetCrop = () => {
    setDraftCrop(cloneBatchCrop(DEFAULT_BATCH_CROP));
  };

  const handleSaveCurrent = (closeAfter: boolean) => {
    const isDefault =
      draftCrop.zoom <= 1.001 &&
      Math.abs(draftCrop.panX) <= 0.001 &&
      Math.abs(draftCrop.panY) <= 0.001 &&
      Math.abs(draftCrop.fineRotationDeg) <= 0.05 &&
      !draftCrop.flipHorizontal &&
      !draftCrop.customized;
    onApply(photo.id, isDefault ? undefined : { ...draftCrop, customized: true }, draftRotationDeg);
    if (closeAfter) {
      onClose();
    }
  };

  const handleStep = (delta: number) => {
    const nextIdx = safeIndex + delta;
    if (nextIdx < 0 || nextIdx >= items.length) return;
    handleSaveCurrent(false);
    onChangeIndex(nextIdx);
  };

  const activeSize = getPhotoPrintSize(options.sizeId);

  return (
    <div
      data-testid="photo-crop-modal"
      className="fixed inset-0 z-50 flex items-center justify-center bg-[#091316]/75 p-2 sm:p-4 backdrop-blur-[2px]"
      onMouseDown={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
    >
      <div className="flex max-h-[95vh] w-full max-w-4xl flex-col overflow-hidden rounded-2xl border border-[#DCE7E6] bg-white shadow-2xl dark:border-[#1E353A] dark:bg-[#101F23]">
        {/* Header */}
        <div className="flex items-center justify-between gap-2 border-b border-[#E6EFEF] px-3.5 py-2.5 sm:px-5 dark:border-[#1B3136]">
          <div className="min-w-0">
            <div className="flex flex-wrap items-center gap-x-2 gap-y-0.5">
              <h2 className="truncate text-sm font-bold text-[#152B30] dark:text-[#EBF7F5]">
                Căn chỉnh & Crop ảnh ({safeIndex + 1}/{items.length})
              </h2>
              <span className="font-mono-num text-[11px] font-semibold text-[#009E8F]">
                Cỡ {activeSize.name}
                {options.frameStyle === 'pola' ? ' · Pola' : ''}
              </span>
            </div>
            <div className="flex flex-wrap items-center gap-x-1.5 gap-y-0.5 text-[11px] text-[#526C72] dark:text-[#93B0B5]">
              <span className="max-w-[200px] truncate sm:max-w-[300px]">{photo.name}</span>
              <span className="font-mono-num shrink-0">· {photo.width}×{photo.height}px</span>
              {mismatch?.isMismatch ? (
                <span className="shrink-0 font-semibold text-[#B45309] dark:text-[#FBBF24]">
                  · Lệch tỷ lệ (tự cắt ~{mismatch.cropLossPercent}%{' '}
                  {mismatch.direction === 'crop-sides' ? '2 bên' : 'trên/dưới'})
                </span>
              ) : (
                <span className="shrink-0 text-[#008679] dark:text-[#4CE0CD]">
                  · Khớp tỷ lệ khung in
                </span>
              )}
            </div>
          </div>

          <button
            type="button"
            data-testid="crop-modal-close-btn"
            onClick={onClose}
            aria-label="Đóng trình căn chỉnh ảnh"
            className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg border border-[#DCE7E6] text-[#526C72] transition-colors hover:border-[#009E8F] hover:text-[#152B30] dark:border-[#1E353A] dark:text-[#93B0B5] dark:hover:text-[#EBF7F5]"
          >
            <X className="h-4 w-4" aria-hidden="true" />
          </button>
        </div>

        {/* Body: Interactive Stage + Compact Control Rail */}
        <div className="grid min-h-0 flex-1 grid-cols-1 overflow-y-auto lg:grid-cols-12">
          {/* Interactive Ghost-Overflow Crop Canvas */}
          <div className="flex flex-col bg-[#0D181B] p-2.5 sm:p-3 lg:col-span-7">
            <div
              ref={stageContainerRef}
              className="relative h-[270px] w-full overflow-hidden rounded-xl border border-[#1E353A] sm:h-[360px] lg:h-[420px]"
            >
              <canvas
                ref={canvasRef}
                data-testid="crop-modal-canvas"
                onPointerDown={handlePointerDown}
                onPointerMove={handlePointerMove}
                onPointerUp={handlePointerUp}
                onPointerCancel={handlePointerUp}
                className="h-full w-full touch-none select-none cursor-grab active:cursor-grabbing"
              />

              {/* Floating subtle drag hint */}
              <div className="pointer-events-none absolute bottom-2 left-2 inline-flex items-center gap-1 rounded-md bg-black/60 px-2 py-1 text-[10px] font-medium text-white/90">
                <Move className="h-3 w-3 text-[#22D7BE]" aria-hidden="true" />
                <span>Kéo ảnh để căn · Cuộn chuột để thu phóng</span>
              </div>

              {/* Grid toggle */}
              <button
                type="button"
                onClick={() => setShowGrid((v) => !v)}
                title={showGrid ? 'Ẩn lưới chia 3×3' : 'Hiện lưới chia 3×3'}
                className={`absolute right-2 top-2 inline-flex items-center gap-1 rounded-md border px-2 py-1 text-[10px] font-semibold transition-colors ${
                  showGrid
                    ? 'border-[#22D7BE]/60 bg-[#009E8F]/85 text-white'
                    : 'border-white/20 bg-black/55 text-white/80 hover:bg-black/75'
                }`}
              >
                <Grid3X3 className="h-3 w-3" aria-hidden="true" />
                <span>Lưới 3×3</span>
              </button>
            </div>
          </div>

          {/* Controls Column */}
          <div className="flex flex-col justify-between gap-3 border-t border-[#E6EFEF] p-3.5 sm:p-4 lg:col-span-5 lg:border-l lg:border-t-0 dark:border-[#1B3136]">
            <div className="space-y-3.5">
              {/* Zoom Control */}
              <div>
                <div className="mb-1 flex items-center justify-between text-xs">
                  <span className="font-semibold text-[#152B30] dark:text-[#EBF7F5]">
                    Thu phóng khung cắt
                  </span>
                  <span
                    data-testid="crop-zoom-value"
                    className="font-mono-num font-bold text-[#009E8F]"
                  >
                    {draftCrop.zoom.toFixed(2)}×
                  </span>
                </div>
                <div className="flex items-center gap-2">
                  <button
                    type="button"
                    aria-label="Thu nhỏ"
                    onClick={() =>
                      setDraftCrop((prev) =>
                        cloneBatchCrop({
                          ...prev,
                          zoom: Math.max(1, prev.zoom - 0.1),
                          customized: true,
                        })
                      )
                    }
                    className="flex h-7 w-7 shrink-0 items-center justify-center rounded-lg border border-[#DCE7E6] text-[#526C72] hover:border-[#009E8F] hover:text-[#152B30] dark:border-[#1E353A] dark:text-[#93B0B5]"
                  >
                    <ZoomOut className="h-3.5 w-3.5" aria-hidden="true" />
                  </button>
                  <input
                    type="range"
                    data-testid="crop-zoom-slider"
                    min={1}
                    max={3.5}
                    step={0.02}
                    value={draftCrop.zoom}
                    onChange={(e) =>
                      setDraftCrop((prev) =>
                        cloneBatchCrop({
                          ...prev,
                          zoom: Number(e.target.value),
                          customized: true,
                        })
                      )
                    }
                    className="h-1.5 flex-1 cursor-pointer accent-[#009E8F]"
                  />
                  <button
                    type="button"
                    aria-label="Phóng to"
                    onClick={() =>
                      setDraftCrop((prev) =>
                        cloneBatchCrop({
                          ...prev,
                          zoom: Math.min(3.5, prev.zoom + 0.1),
                          customized: true,
                        })
                      )
                    }
                    className="flex h-7 w-7 shrink-0 items-center justify-center rounded-lg border border-[#DCE7E6] text-[#526C72] hover:border-[#009E8F] hover:text-[#152B30] dark:border-[#1E353A] dark:text-[#93B0B5]"
                  >
                    <ZoomIn className="h-3.5 w-3.5" aria-hidden="true" />
                  </button>
                </div>
              </div>

              {/* Quick Alignment Presets */}
              <div className="border-t border-[#E6EFEF] pt-3 dark:border-[#1B3136]">
                <span className="mb-1.5 block text-xs font-semibold text-[#152B30] dark:text-[#EBF7F5]">
                  Căn nhanh vùng hiển thị
                </span>
                <div className="grid grid-cols-5 gap-1">
                  <button
                    type="button"
                    data-testid="crop-align-left"
                    onClick={() => handleQuickAlign('left')}
                    className="flex flex-col items-center justify-center gap-0.5 rounded-lg border border-[#DCE7E6] bg-[#F8FBFB] py-1.5 text-[10px] font-semibold text-[#152B30] transition-colors hover:border-[#009E8F] hover:text-[#009E8F] dark:border-[#1E353A] dark:bg-[#14272C] dark:text-[#EBF7F5]"
                  >
                    <AlignStartVertical className="h-3.5 w-3.5" aria-hidden="true" />
                    <span>Trái</span>
                  </button>
                  <button
                    type="button"
                    data-testid="crop-align-center"
                    onClick={() => handleQuickAlign('center')}
                    className="flex flex-col items-center justify-center gap-0.5 rounded-lg border border-[#DCE7E6] bg-[#F8FBFB] py-1.5 text-[10px] font-semibold text-[#152B30] transition-colors hover:border-[#009E8F] hover:text-[#009E8F] dark:border-[#1E353A] dark:bg-[#14272C] dark:text-[#EBF7F5]"
                  >
                    <AlignCenterHorizontal className="h-3.5 w-3.5" aria-hidden="true" />
                    <span>Giữa</span>
                  </button>
                  <button
                    type="button"
                    data-testid="crop-align-right"
                    onClick={() => handleQuickAlign('right')}
                    className="flex flex-col items-center justify-center gap-0.5 rounded-lg border border-[#DCE7E6] bg-[#F8FBFB] py-1.5 text-[10px] font-semibold text-[#152B30] transition-colors hover:border-[#009E8F] hover:text-[#009E8F] dark:border-[#1E353A] dark:bg-[#14272C] dark:text-[#EBF7F5]"
                  >
                    <AlignEndVertical className="h-3.5 w-3.5" aria-hidden="true" />
                    <span>Phải</span>
                  </button>
                  <button
                    type="button"
                    data-testid="crop-align-top"
                    onClick={() => handleQuickAlign('top')}
                    className="flex flex-col items-center justify-center gap-0.5 rounded-lg border border-[#DCE7E6] bg-[#F8FBFB] py-1.5 text-[10px] font-semibold text-[#152B30] transition-colors hover:border-[#009E8F] hover:text-[#009E8F] dark:border-[#1E353A] dark:bg-[#14272C] dark:text-[#EBF7F5]"
                  >
                    <AlignStartHorizontal className="h-3.5 w-3.5" aria-hidden="true" />
                    <span>Trên</span>
                  </button>
                  <button
                    type="button"
                    data-testid="crop-align-bottom"
                    onClick={() => handleQuickAlign('bottom')}
                    className="flex flex-col items-center justify-center gap-0.5 rounded-lg border border-[#DCE7E6] bg-[#F8FBFB] py-1.5 text-[10px] font-semibold text-[#152B30] transition-colors hover:border-[#009E8F] hover:text-[#009E8F] dark:border-[#1E353A] dark:bg-[#14272C] dark:text-[#EBF7F5]"
                  >
                    <AlignEndHorizontal className="h-3.5 w-3.5" aria-hidden="true" />
                    <span>Dưới</span>
                  </button>
                </div>
              </div>

              {/* Fine Straighten Rotation */}
              <div className="border-t border-[#E6EFEF] pt-3 dark:border-[#1B3136]">
                <div className="mb-1 flex items-center justify-between text-xs">
                  <span className="font-semibold text-[#152B30] dark:text-[#EBF7F5]">
                    Xoay thẳng góc nghiêng
                  </span>
                  <span className="font-mono-num font-bold text-[#152B30] dark:text-[#EBF7F5]">
                    {draftCrop.fineRotationDeg > 0
                      ? `+${draftCrop.fineRotationDeg.toFixed(1)}°`
                      : `${draftCrop.fineRotationDeg.toFixed(1)}°`}
                  </span>
                </div>
                <input
                  type="range"
                  data-testid="crop-straighten-slider"
                  min={-15}
                  max={15}
                  step={0.5}
                  value={draftCrop.fineRotationDeg}
                  onChange={(e) =>
                    setDraftCrop((prev) =>
                      cloneBatchCrop({
                        ...prev,
                        fineRotationDeg: Number(e.target.value),
                        customized: true,
                      })
                    )
                  }
                  className="h-1.5 w-full cursor-pointer accent-[#009E8F]"
                />
              </div>

              {/* Rotate 90 / Flip Horizontal / Reset */}
              <div className="grid grid-cols-3 gap-1.5 border-t border-[#E6EFEF] pt-3 dark:border-[#1B3136]">
                <button
                  type="button"
                  data-testid="crop-rotate90-btn"
                  onClick={() =>
                    setDraftRotationDeg((prev) => normalizeQuarterRotation(prev + 90))
                  }
                  className="inline-flex min-h-[34px] items-center justify-center gap-1.5 rounded-lg border border-[#DCE7E6] bg-[#F8FBFB] px-2 text-[11px] font-semibold text-[#152B30] transition-colors hover:border-[#009E8F] hover:text-[#009E8F] whitespace-nowrap dark:border-[#1E353A] dark:bg-[#14272C] dark:text-[#EBF7F5]"
                >
                  <RotateCw className="h-3.5 w-3.5 shrink-0" aria-hidden="true" />
                  <span>Xoay 90°</span>
                </button>

                <button
                  type="button"
                  data-testid="crop-flip-btn"
                  onClick={() =>
                    setDraftCrop((prev) =>
                      cloneBatchCrop({
                        ...prev,
                        flipHorizontal: !prev.flipHorizontal,
                        customized: true,
                      })
                    )
                  }
                  className={`inline-flex min-h-[34px] items-center justify-center gap-1.5 rounded-lg border px-2 text-[11px] font-semibold transition-colors whitespace-nowrap ${
                    draftCrop.flipHorizontal
                      ? 'border-[#009E8F] bg-[#E8F6F4] text-[#007B6F] dark:bg-[#143438] dark:text-[#22D7BE]'
                      : 'border-[#DCE7E6] bg-[#F8FBFB] text-[#152B30] hover:border-[#009E8F] dark:border-[#1E353A] dark:bg-[#14272C] dark:text-[#EBF7F5]'
                  }`}
                >
                  <FlipHorizontal2 className="h-3.5 w-3.5 shrink-0" aria-hidden="true" />
                  <span>Lật ngang</span>
                </button>

                <button
                  type="button"
                  data-testid="crop-reset-btn"
                  onClick={handleResetCrop}
                  className="inline-flex min-h-[34px] items-center justify-center gap-1.5 rounded-lg border border-[#DCE7E6] bg-[#F8FBFB] px-2 text-[11px] font-semibold text-[#526C72] transition-colors hover:border-[#DC3545] hover:text-[#DC3545] whitespace-nowrap dark:border-[#1E353A] dark:bg-[#14272C] dark:text-[#93B0B5]"
                >
                  <RotateCcw className="h-3.5 w-3.5 shrink-0" aria-hidden="true" />
                  <span>Đặt lại</span>
                </button>
              </div>
            </div>

            {/* Batch Photo Stepper + Apply Footer */}
            <div className="space-y-2 border-t border-[#E6EFEF] pt-3 dark:border-[#1B3136]">
              {items.length > 1 && (
                <div className="flex items-center justify-between gap-2">
                  <button
                    type="button"
                    data-testid="crop-prev-photo-btn"
                    disabled={safeIndex <= 0}
                    onClick={() => handleStep(-1)}
                    className="inline-flex min-h-[32px] items-center gap-1 rounded-lg border border-[#DCE7E6] px-2.5 text-xs font-semibold text-[#152B30] hover:border-[#009E8F] disabled:opacity-40 whitespace-nowrap dark:border-[#1E353A] dark:text-[#EBF7F5]"
                  >
                    <ChevronLeft className="h-3.5 w-3.5" aria-hidden="true" />
                    <span>Ảnh trước</span>
                  </button>
                  <span className="font-mono-num text-[11px] font-semibold text-[#526C72] dark:text-[#93B0B5]">
                    {safeIndex + 1} / {items.length}
                  </span>
                  <button
                    type="button"
                    data-testid="crop-next-photo-btn"
                    disabled={safeIndex >= items.length - 1}
                    onClick={() => handleStep(1)}
                    className="inline-flex min-h-[32px] items-center gap-1 rounded-lg border border-[#DCE7E6] px-2.5 text-xs font-semibold text-[#152B30] hover:border-[#009E8F] disabled:opacity-40 whitespace-nowrap dark:border-[#1E353A] dark:text-[#EBF7F5]"
                  >
                    <span>Ảnh sau</span>
                    <ChevronRight className="h-3.5 w-3.5" aria-hidden="true" />
                  </button>
                </div>
              )}

              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={onClose}
                  className="inline-flex min-h-[38px] flex-1 items-center justify-center rounded-lg border border-[#DCE7E6] bg-white px-3 text-xs font-semibold text-[#526C72] transition-colors hover:border-[#009E8F] hover:text-[#152B30] whitespace-nowrap dark:border-[#1E353A] dark:bg-[#14272C] dark:text-[#93B0B5]"
                >
                  Hủy
                </button>
                <button
                  type="button"
                  data-testid="crop-apply-btn"
                  onClick={() => handleSaveCurrent(true)}
                  className="inline-flex min-h-[38px] flex-[2] items-center justify-center gap-1.5 rounded-lg bg-[#009E8F] px-4 text-xs font-semibold text-white transition-colors hover:bg-[#008679] whitespace-nowrap"
                >
                  <Check className="h-4 w-4 shrink-0" aria-hidden="true" />
                  <span>Áp dụng căn chỉnh</span>
                </button>
              </div>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};
