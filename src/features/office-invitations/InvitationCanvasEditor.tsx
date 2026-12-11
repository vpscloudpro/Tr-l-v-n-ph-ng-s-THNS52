import React, { useEffect, useRef, useState } from 'react';
import {
  ArrowDown,
  ArrowUp,
  Check,
  Copy,
  Maximize2,
  Pencil,
  Trash2,
  Upload,
  ZoomIn,
  ZoomOut,
} from 'lucide-react';
import type {
  BackgroundImageTransform,
  InvitationElement,
  InvitationOrientation,
  InvitationPaperSize,
  InvitationSideDesign,
} from '../../types/office';
import {
  applyBackgroundDrag,
  applyBackgroundResize,
  applyElementDrag,
  applyElementResize,
  BACKGROUND_LAYER_ID,
  computeInvitationFontScale,
  getInvitationPaperDimensions,
  getResolvedBackgroundTransform,
  INVITATION_BACKGROUND_PRESETS,
  scaleBackgroundTransform,
  type InvitationBackgroundPreset,
  type ResizeHandle,
} from '../../lib/office/invitationEngine';
import { resolveBackgroundImageSrc } from '../../lib/office/invitationExport';
import { getOrientationAssetMap } from './invitationAssets';
import { InvitationFrameSvg } from './InvitationFrameSvg';

interface InvitationCanvasEditorProps {
  side: InvitationSideDesign;
  paperSize: InvitationPaperSize;
  orientation: InvitationOrientation;
  assetMap?: Record<string, string>;
  backgroundPresets?: InvitationBackgroundPreset[];
  subjectLabel?: string;
  selectedId?: string | null;
  readOnly?: boolean;
  maxWidthPx?: number;
  onSelectElement?: (id: string | null) => void;
  onUpdateElement?: (id: string, patch: Partial<InvitationElement>, commit?: boolean) => void;
  onUpdateBackgroundTransform?: (
    transform: BackgroundImageTransform,
    commit?: boolean
  ) => void;
  onResetBackgroundTransform?: () => void;
  onReplaceBackgroundClick?: () => void;
  onDuplicateElement?: (id: string) => void;
  onDeleteElement?: (id: string) => void;
  onReorderElement?: (id: string, direction: 'up' | 'down') => void;
}

const HANDLES: Array<{
  id: ResizeHandle;
  posClass: string;
  cursor: string;
  label: string;
}> = [
  { id: 'nw', posClass: '-left-1.5 -top-1.5', cursor: 'nwse-resize', label: 'Đổi cỡ góc trên trái' },
  { id: 'n', posClass: 'left-1/2 -top-1.5 -translate-x-1/2', cursor: 'ns-resize', label: 'Đổi cỡ cạnh trên' },
  { id: 'ne', posClass: '-right-1.5 -top-1.5', cursor: 'nesw-resize', label: 'Đổi cỡ góc trên phải' },
  { id: 'e', posClass: '-right-1.5 top-1/2 -translate-y-1/2', cursor: 'ew-resize', label: 'Đổi cỡ cạnh phải' },
  { id: 'se', posClass: '-bottom-1.5 -right-1.5', cursor: 'nwse-resize', label: 'Đổi cỡ góc dưới phải' },
  { id: 's', posClass: 'left-1/2 -bottom-1.5 -translate-x-1/2', cursor: 'ns-resize', label: 'Đổi cỡ cạnh dưới' },
  { id: 'sw', posClass: '-bottom-1.5 -left-1.5', cursor: 'nesw-resize', label: 'Đổi cỡ góc dưới trái' },
  { id: 'w', posClass: '-left-1.5 top-1/2 -translate-y-1/2', cursor: 'ew-resize', label: 'Đổi cỡ cạnh trái' },
];

export const InvitationCanvasEditor: React.FC<InvitationCanvasEditorProps> = ({
  side,
  paperSize,
  orientation,
  assetMap: customAssetMap,
  backgroundPresets = INVITATION_BACKGROUND_PRESETS,
  subjectLabel = 'thiệp mời',
  selectedId = null,
  readOnly = false,
  maxWidthPx,
  onSelectElement,
  onUpdateElement,
  onUpdateBackgroundTransform,
  onResetBackgroundTransform,
  onReplaceBackgroundClick,
  onDuplicateElement,
  onDeleteElement,
  onReorderElement,
}) => {
  const cardRef = useRef<HTMLDivElement>(null);
  const [cardSize, setCardSize] = useState<{ width: number; height: number }>({
    width: 360,
    height: 508,
  });
  const [editingTextId, setEditingTextId] = useState<string | null>(null);
  const [snapGuides, setSnapGuides] = useState<{ x: boolean; y: boolean }>({ x: false, y: false });
  const [bgLoadError, setBgLoadError] = useState<boolean>(false);

  const dragStateRef = useRef<
    | {
        mode: 'drag' | 'resize';
        elementId: string;
        handle?: ResizeHandle;
        startClientX: number;
        startClientY: number;
        origBox: { x: number; y: number; width: number; height: number };
        moved: boolean;
      }
    | {
        mode: 'bg-drag' | 'bg-resize';
        handle?: ResizeHandle;
        startClientX: number;
        startClientY: number;
        origBg: BackgroundImageTransform;
        latestBg: BackgroundImageTransform;
        moved: boolean;
      }
    | null
  >(null);

  const dims = getInvitationPaperDimensions(paperSize, orientation);
  const assetMap = customAssetMap ?? getOrientationAssetMap(orientation);
  const bgSrc = resolveBackgroundImageSrc(side, assetMap);
  const bgPreset = backgroundPresets.find((p) => p.id === side.backgroundPresetId);
  const hasBgImage = Boolean(bgSrc && !bgLoadError);
  const isCustomBg = side.backgroundPresetId === 'custom' && Boolean(side.customBackgroundUrl);
  const isBgSelected = !readOnly && hasBgImage && selectedId === BACKGROUND_LAYER_ID;
  const bgBox = getResolvedBackgroundTransform(side);

  useEffect(() => {
    setBgLoadError(false);
  }, [bgSrc]);

  useEffect(() => {
    if (selectedId !== editingTextId) {
      setEditingTextId(null);
    }
  }, [selectedId, editingTextId]);

  useEffect(() => {
    if (!isBgSelected) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        onSelectElement?.(null);
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [isBgSelected, onSelectElement]);

  useEffect(() => {
    const el = cardRef.current;
    if (!el) return;
    const syncSize = () => {
      const w = el.clientWidth;
      const h = el.clientHeight || Math.round(w / dims.aspectRatio);
      if (w > 0 && h > 0) setCardSize({ width: w, height: h });
    };
    syncSize();
    if (typeof ResizeObserver === 'undefined') return;
    const ro = new ResizeObserver(() => syncSize());
    ro.observe(el);
    return () => ro.disconnect();
  }, [paperSize, orientation, dims.aspectRatio]);

  const scaleFactor = computeInvitationFontScale(cardSize.width, cardSize.height);
  const sortedElements = [...side.elements].sort((a, b) => a.zIndex - b.zIndex);

  const startDrag = (e: React.PointerEvent, el: InvitationElement) => {
    if (readOnly || editingTextId === el.id || isBgSelected) return;
    e.stopPropagation();
    onSelectElement?.(el.id);

    (e.currentTarget as HTMLElement).setPointerCapture(e.pointerId);
    dragStateRef.current = {
      mode: 'drag',
      elementId: el.id,
      startClientX: e.clientX,
      startClientY: e.clientY,
      origBox: { x: el.x, y: el.y, width: el.width, height: el.height },
      moved: false,
    };
  };

  const startResize = (e: React.PointerEvent, el: InvitationElement, handle: ResizeHandle) => {
    if (readOnly || isBgSelected) return;
    e.stopPropagation();
    onSelectElement?.(el.id);

    (e.currentTarget as HTMLElement).setPointerCapture(e.pointerId);
    dragStateRef.current = {
      mode: 'resize',
      elementId: el.id,
      handle,
      startClientX: e.clientX,
      startClientY: e.clientY,
      origBox: { x: el.x, y: el.y, width: el.width, height: el.height },
      moved: false,
    };
  };

  const startBgDrag = (e: React.PointerEvent) => {
    if (readOnly || !hasBgImage) return;
    e.stopPropagation();
    onSelectElement?.(BACKGROUND_LAYER_ID);

    const orig = getResolvedBackgroundTransform(side);
    (e.currentTarget as HTMLElement).setPointerCapture(e.pointerId);
    dragStateRef.current = {
      mode: 'bg-drag',
      startClientX: e.clientX,
      startClientY: e.clientY,
      origBg: orig,
      latestBg: orig,
      moved: false,
    };
  };

  const startBgResize = (e: React.PointerEvent, handle: ResizeHandle) => {
    if (readOnly || !hasBgImage) return;
    e.stopPropagation();
    onSelectElement?.(BACKGROUND_LAYER_ID);

    const orig = getResolvedBackgroundTransform(side);
    (e.currentTarget as HTMLElement).setPointerCapture(e.pointerId);
    dragStateRef.current = {
      mode: 'bg-resize',
      handle,
      startClientX: e.clientX,
      startClientY: e.clientY,
      origBg: orig,
      latestBg: orig,
      moved: false,
    };
  };

  const handlePointerMove = (e: React.PointerEvent) => {
    const drag = dragStateRef.current;
    const card = cardRef.current;
    if (!drag || !card) return;

    const rect = card.getBoundingClientRect();
    if (rect.width <= 0 || rect.height <= 0) return;

    const dxPct = ((e.clientX - drag.startClientX) / rect.width) * 100;
    const dyPct = ((e.clientY - drag.startClientY) / rect.height) * 100;

    if (Math.abs(dxPct) > 0.15 || Math.abs(dyPct) > 0.15) {
      drag.moved = true;
    }

    if (drag.mode === 'drag') {
      const next = applyElementDrag(drag.origBox, dxPct, dyPct);
      setSnapGuides({ x: next.snappedX, y: next.snappedY });
      onUpdateElement?.(
        drag.elementId,
        { x: next.x, y: next.y, width: next.width, height: next.height },
        false
      );
    } else if (drag.mode === 'resize' && drag.handle) {
      const next = applyElementResize(drag.origBox, drag.handle, dxPct, dyPct);
      setSnapGuides({ x: false, y: false });
      onUpdateElement?.(
        drag.elementId,
        { x: next.x, y: next.y, width: next.width, height: next.height },
        false
      );
    } else if (drag.mode === 'bg-drag') {
      const next = applyBackgroundDrag(drag.origBg, dxPct, dyPct);
      setSnapGuides({ x: next.snappedX, y: next.snappedY });
      const nextTransform: BackgroundImageTransform = {
        x: next.x,
        y: next.y,
        width: next.width,
        height: next.height,
        objectFit: next.objectFit,
      };
      drag.latestBg = nextTransform;
      onUpdateBackgroundTransform?.(nextTransform, false);
    } else if (drag.mode === 'bg-resize' && drag.handle) {
      const next = applyBackgroundResize(drag.origBg, drag.handle, dxPct, dyPct);
      setSnapGuides({ x: false, y: false });
      drag.latestBg = next;
      onUpdateBackgroundTransform?.(next, false);
    }
  };

  const handlePointerUp = (e: React.PointerEvent) => {
    const drag = dragStateRef.current;
    if (!drag) return;
    try {
      (e.currentTarget as HTMLElement).releasePointerCapture(e.pointerId);
    } catch {
      // Ignore if capture was already released
    }
    if (drag.moved) {
      if ('elementId' in drag) {
        onUpdateElement?.(drag.elementId, {}, true);
      } else {
        onUpdateBackgroundTransform?.(drag.latestBg, true);
      }
    }
    dragStateRef.current = null;
    setSnapGuides({ x: false, y: false });
  };

  const resolvedMaxWidth =
    maxWidthPx ?? (orientation === 'landscape' ? 680 : paperSize === 'A6' ? 430 : 500);

  // Clamp background selection frame slightly around card edges so all 8 handles remain grabbable even when zoomed > 100%
  const bgOverlayLeft = Math.max(-2.5, Math.min(95, bgBox.x));
  const bgOverlayTop = Math.max(-2.5, Math.min(95, bgBox.y));
  const bgOverlayRight = Math.min(102.5, Math.max(bgOverlayLeft + 6, bgBox.x + bgBox.width));
  const bgOverlayBottom = Math.min(102.5, Math.max(bgOverlayTop + 6, bgBox.y + bgBox.height));

  return (
    <div
      style={{
        aspectRatio: `${dims.widthMm} / ${dims.heightMm}`,
        maxWidth: `${resolvedMaxWidth}px`,
      }}
      className="relative mx-auto w-full select-none"
    >
      {/* Clipped Paper Sheet */}
      <div
        ref={cardRef}
        data-testid={readOnly ? 'invitation-preview-card' : 'invitation-editor-card'}
        data-paper-size={paperSize}
        data-orientation={orientation}
        data-bg-selected={isBgSelected ? 'true' : 'false'}
        onClick={() => {
          if (readOnly) return;
          setEditingTextId(null);
          if (selectedId && selectedId !== BACKGROUND_LAYER_ID) {
            onSelectElement?.(null);
          } else if (!selectedId && isCustomBg) {
            onSelectElement?.(BACKGROUND_LAYER_ID);
          }
        }}
        style={{
          backgroundColor: side.backgroundColor || '#FFFFFF',
          backgroundImage: side.backgroundGradient ?? bgPreset?.backgroundGradient ?? undefined,
        }}
        className="relative h-full w-full overflow-hidden rounded-[3px] shadow-[0_10px_30px_-10px_rgba(15,35,40,0.28)] ring-1 ring-black/10"
      >
        {/* Background artwork / custom uploaded background */}
        {hasBgImage && bgSrc && (
          <img
            key={bgSrc}
            src={bgSrc}
            alt={`Ảnh nền ${subjectLabel}`}
            referrerPolicy="no-referrer"
            draggable={false}
            data-testid="invitation-bg-image"
            data-bg-x={bgBox.x}
            data-bg-y={bgBox.y}
            data-bg-width={bgBox.width}
            data-bg-height={bgBox.height}
            data-bg-fit={bgBox.objectFit}
            onError={() => setBgLoadError(true)}
            style={
              side.backgroundTransform
                ? {
                    left: `${bgBox.x}%`,
                    top: `${bgBox.y}%`,
                    width: `${bgBox.width}%`,
                    height: `${bgBox.height}%`,
                    opacity: side.backgroundOpacity,
                    objectFit: bgBox.objectFit,
                  }
                : {
                    left: 0,
                    top: 0,
                    width: '100%',
                    height: '100%',
                    opacity: side.backgroundOpacity,
                    objectFit: 'cover',
                  }
            }
            className="pointer-events-none absolute max-w-none"
          />
        )}

        {/* Soft contrast overlay */}
        {side.overlayOpacity > 0 && (
          <div
            aria-hidden="true"
            style={{
              backgroundColor: side.overlayColor || '#FFFFFF',
              opacity: side.overlayOpacity,
            }}
            className="pointer-events-none absolute inset-0"
          />
        )}

        {/* Decorative SVG frame */}
        <InvitationFrameSvg
          frameId={side.frameId}
          color={side.frameColor}
          orientation={orientation}
        />

        {/* Center snap guidelines while dragging element or background */}
        {!readOnly && snapGuides.x && (
          <div
            aria-hidden="true"
            className="pointer-events-none absolute inset-y-0 left-1/2 z-40 w-px -translate-x-1/2 border-l border-dashed border-[#009E8F]"
          />
        )}
        {!readOnly && snapGuides.y && (
          <div
            aria-hidden="true"
            className="pointer-events-none absolute inset-x-0 top-1/2 z-40 h-px -translate-y-1/2 border-t border-dashed border-[#009E8F]"
          />
        )}

        {/* Draggable & Resizable Elements */}
        {sortedElements.map((el) => {
          const isSelected = !readOnly && !isBgSelected && selectedId === el.id;
          const isEditingText = isSelected && el.type === 'text' && editingTextId === el.id;

          return (
            <div
              key={el.id}
              data-testid={`invitation-el-${el.id}`}
              data-element-type={el.type}
              data-selected={isSelected ? 'true' : 'false'}
              onClick={(e) => {
                if (!readOnly && !isBgSelected) {
                  e.stopPropagation();
                  onSelectElement?.(el.id);
                }
              }}
              onDoubleClick={(e) => {
                if (!readOnly && !isBgSelected && el.type === 'text') {
                  e.stopPropagation();
                  onSelectElement?.(el.id);
                  setEditingTextId(el.id);
                }
              }}
              onPointerDown={(e) => startDrag(e, el)}
              onPointerMove={handlePointerMove}
              onPointerUp={handlePointerUp}
              onPointerCancel={handlePointerUp}
              style={{
                left: `${el.x}%`,
                top: `${el.y}%`,
                width: `${el.width}%`,
                height: `${el.height}%`,
                zIndex: isSelected ? 35 : el.zIndex,
                transform: el.rotation !== 0 ? `rotate(${el.rotation}deg)` : undefined,
                touchAction: readOnly || isBgSelected ? 'auto' : 'none',
                pointerEvents: isBgSelected ? 'none' : undefined,
              }}
              className={`absolute ${
                readOnly || isBgSelected
                  ? ''
                  : isSelected
                    ? 'cursor-move ring-[1.5px] ring-[#009E8F]'
                    : 'cursor-pointer hover:ring-1 hover:ring-[#009E8F]/55'
              }`}
            >
            {el.type === 'text' ? (
              isEditingText ? (
                <textarea
                  autoFocus
                  aria-label={`Chỉnh sửa nội dung chữ trên ${subjectLabel}`}
                  value={el.text}
                  onPointerDown={(e) => e.stopPropagation()}
                  onChange={(e) => onUpdateElement?.(el.id, { text: e.target.value }, false)}
                  onBlur={() => {
                    onUpdateElement?.(el.id, {}, true);
                    setEditingTextId(null);
                  }}
                  style={{
                    fontFamily: `"${el.fontFamily}", sans-serif`,
                    fontSize: `${Math.max(8, el.fontSize * scaleFactor)}px`,
                    fontWeight: el.fontWeight,
                    fontStyle: el.fontStyle,
                    textDecoration: el.textDecoration,
                    textAlign: el.textAlign,
                    color: el.color,
                    lineHeight: el.lineHeight,
                    letterSpacing: `${el.letterSpacing * scaleFactor}px`,
                    backgroundColor:
                      el.backgroundColor && el.backgroundColor !== 'transparent'
                        ? el.backgroundColor
                        : 'rgba(255,255,255,0.88)',
                    borderRadius: `${(el.borderRadius ?? 6) * scaleFactor}px`,
                    padding: `${4 * scaleFactor}px ${6 * scaleFactor}px`,
                  }}
                  className="h-full w-full resize-none border-none outline-none"
                />
              ) : (
                <div
                  style={{
                    opacity: el.opacity,
                    fontFamily: `"${el.fontFamily}", sans-serif`,
                    fontSize: `${Math.max(4, el.fontSize * scaleFactor)}px`,
                    fontWeight: el.fontWeight,
                    fontStyle: el.fontStyle,
                    textDecoration: el.textDecoration,
                    textAlign: el.textAlign,
                    color: el.color,
                    lineHeight: el.lineHeight,
                    letterSpacing: `${el.letterSpacing * scaleFactor}px`,
                    backgroundColor:
                      el.backgroundColor && el.backgroundColor !== 'transparent'
                        ? el.backgroundColor
                        : undefined,
                    borderRadius:
                      el.borderRadius && el.borderRadius > 0
                        ? `${el.borderRadius * scaleFactor}px`
                        : undefined,
                    padding: `${4 * scaleFactor}px ${6 * scaleFactor}px`,
                  }}
                  className="h-full w-full overflow-hidden whitespace-pre-wrap break-words"
                >
                  {el.text}
                </div>
              )
            ) : (
              <div
                style={{
                  opacity: el.opacity,
                  borderRadius: `${el.borderRadius}%`,
                }}
                className="h-full w-full overflow-hidden"
              >
                <img
                  src={el.src}
                  alt={el.label}
                  referrerPolicy="no-referrer"
                  draggable={false}
                  className={`h-full w-full ${
                    el.objectFit === 'cover' ? 'object-cover' : 'object-contain'
                  }`}
                />
              </div>
            )}

            {/* Selected element floating micro toolbar & 8 resize handles */}
            {isSelected && !isEditingText && (
              <>
                <div
                  onPointerDown={(e) => e.stopPropagation()}
                  className={`absolute left-1/2 z-50 flex -translate-x-1/2 items-center gap-0.5 rounded-lg border border-[#DCE7E6] bg-white/95 p-0.5 shadow-md backdrop-blur-xs dark:border-[#1E353A] dark:bg-[#101F23]/95 ${
                    el.y < 14 ? '-bottom-8' : '-top-8'
                  }`}
                >
                  {el.type === 'text' && (
                    <button
                      type="button"
                      onClick={(e) => {
                        e.stopPropagation();
                        setEditingTextId(el.id);
                      }}
                      aria-label="Sửa chữ trực tiếp"
                      title="Sửa chữ trực tiếp"
                      className="flex h-6 w-6 items-center justify-center rounded-md text-[#152B30] hover:bg-[#EBF5F3] dark:text-[#EBF7F5] dark:hover:bg-[#172D32]"
                    >
                      <Pencil className="h-3 w-3" aria-hidden="true" />
                    </button>
                  )}
                  <button
                    type="button"
                    onClick={(e) => {
                      e.stopPropagation();
                      onReorderElement?.(el.id, 'up');
                    }}
                    aria-label="Đưa lên lớp trên"
                    title="Đưa lên lớp trên"
                    className="flex h-6 w-6 items-center justify-center rounded-md text-[#152B30] hover:bg-[#EBF5F3] dark:text-[#EBF7F5] dark:hover:bg-[#172D32]"
                  >
                    <ArrowUp className="h-3 w-3" aria-hidden="true" />
                  </button>
                  <button
                    type="button"
                    onClick={(e) => {
                      e.stopPropagation();
                      onReorderElement?.(el.id, 'down');
                    }}
                    aria-label="Đưa xuống lớp dưới"
                    title="Đưa xuống lớp dưới"
                    className="flex h-6 w-6 items-center justify-center rounded-md text-[#152B30] hover:bg-[#EBF5F3] dark:text-[#EBF7F5] dark:hover:bg-[#172D32]"
                  >
                    <ArrowDown className="h-3 w-3" aria-hidden="true" />
                  </button>
                  <button
                    type="button"
                    onClick={(e) => {
                      e.stopPropagation();
                      onDuplicateElement?.(el.id);
                    }}
                    aria-label="Nhân bản phần tử"
                    title="Nhân bản"
                    className="flex h-6 w-6 items-center justify-center rounded-md text-[#152B30] hover:bg-[#EBF5F3] dark:text-[#EBF7F5] dark:hover:bg-[#172D32]"
                  >
                    <Copy className="h-3 w-3" aria-hidden="true" />
                  </button>
                  <button
                    type="button"
                    onClick={(e) => {
                      e.stopPropagation();
                      onDeleteElement?.(el.id);
                    }}
                    aria-label="Xoá phần tử"
                    title="Xoá"
                    className="flex h-6 w-6 items-center justify-center rounded-md text-[#DC3545] hover:bg-[#FDECEC] dark:hover:bg-[#35181C]"
                  >
                    <Trash2 className="h-3 w-3" aria-hidden="true" />
                  </button>
                </div>

                {HANDLES.map((h) => (
                  <button
                    key={h.id}
                    type="button"
                    data-testid={`resize-handle-${h.id}`}
                    aria-label={h.label}
                    onPointerDown={(e) => startResize(e, el, h.id)}
                    onPointerMove={handlePointerMove}
                    onPointerUp={handlePointerUp}
                    onPointerCancel={handlePointerUp}
                    style={{ cursor: h.cursor, touchAction: 'none' }}
                    className={`absolute z-40 h-3.5 w-3.5 rounded-full border-2 border-[#009E8F] bg-white shadow-xs transition-transform hover:scale-110 ${h.posClass}`}
                  />
                ))}
              </>
            )}
          </div>
        );
      })}
      </div>

      {/* Selected Background Drag & 8-Handle Resize Overlay (unclipped so handles stay grabbable even when zoomed > 100%) */}
      {isBgSelected && (
        <div
          aria-label="Vùng kéo và đổi cỡ ảnh nền"
          className="pointer-events-none absolute inset-0 z-40"
        >
          {/* Floating Micro-Toolbar for Background Editing */}
          <div
            data-testid="bg-floating-toolbar"
            onPointerDown={(e) => e.stopPropagation()}
            onClick={(e) => e.stopPropagation()}
            className="pointer-events-auto absolute left-1/2 top-2 z-50 flex -translate-x-1/2 items-center gap-1 rounded-xl border border-[#009E8F]/40 bg-white/95 px-2 py-1 shadow-lg backdrop-blur-xs dark:border-[#22D7BE]/40 dark:bg-[#101F23]/95"
          >
            <span className="hidden whitespace-nowrap font-mono-num text-[10px] font-bold text-[#007E72] sm:inline dark:text-[#22D7BE]">
              Nền {Math.round(bgBox.width)}%×{Math.round(bgBox.height)}%
            </span>
            <button
              type="button"
              data-testid="bg-zoom-out-btn"
              onClick={() =>
                onUpdateBackgroundTransform?.(scaleBackgroundTransform(bgBox, 0.92), true)
              }
              aria-label="Thu nhỏ ảnh nền"
              title="Thu nhỏ ảnh nền"
              className="flex h-6 w-6 items-center justify-center rounded-md text-[#152B30] hover:bg-[#EBF5F3] dark:text-[#EBF7F5] dark:hover:bg-[#172D32]"
            >
              <ZoomOut className="h-3.5 w-3.5" aria-hidden="true" />
            </button>
            <button
              type="button"
              data-testid="bg-zoom-in-btn"
              onClick={() =>
                onUpdateBackgroundTransform?.(scaleBackgroundTransform(bgBox, 1.08), true)
              }
              aria-label="Phóng to ảnh nền"
              title="Phóng to ảnh nền"
              className="flex h-6 w-6 items-center justify-center rounded-md text-[#152B30] hover:bg-[#EBF5F3] dark:text-[#EBF7F5] dark:hover:bg-[#172D32]"
            >
              <ZoomIn className="h-3.5 w-3.5" aria-hidden="true" />
            </button>
            <button
              type="button"
              data-testid="bg-fit-page-btn"
              onClick={() => {
                if (onResetBackgroundTransform) {
                  onResetBackgroundTransform();
                } else {
                  onUpdateBackgroundTransform?.(
                    { x: 0, y: 0, width: 100, height: 100, objectFit: 'fill' },
                    true
                  );
                }
              }}
              aria-label="Vừa khít trang"
              title="Vừa khít trang 100%"
              className="inline-flex h-6 items-center gap-1 rounded-md px-1.5 text-[10px] font-semibold text-[#152B30] hover:bg-[#EBF5F3] whitespace-nowrap dark:text-[#EBF7F5] dark:hover:bg-[#172D32]"
            >
              <Maximize2 className="h-3 w-3" aria-hidden="true" />
              <span>Vừa trang</span>
            </button>
            {onReplaceBackgroundClick && (
              <button
                type="button"
                onClick={onReplaceBackgroundClick}
                aria-label="Đổi ảnh nền khác"
                title="Đổi ảnh nền khác"
                className="flex h-6 w-6 items-center justify-center rounded-md text-[#152B30] hover:bg-[#EBF5F3] dark:text-[#EBF7F5] dark:hover:bg-[#172D32]"
              >
                <Upload className="h-3 w-3" aria-hidden="true" />
              </button>
            )}
            <button
              type="button"
              data-testid="bg-edit-done-btn"
              onClick={() => onSelectElement?.(null)}
              className="inline-flex h-6 items-center gap-1 rounded-md bg-[#009E8F] px-2 text-[10px] font-bold text-white hover:bg-[#008679] whitespace-nowrap"
            >
              <Check className="h-3 w-3" aria-hidden="true" />
              <span>Xong</span>
            </button>
          </div>

          {/* Interactive Background Drag Frame + 8 Handles */}
          <div
            data-testid="bg-transform-overlay"
            onPointerDown={startBgDrag}
            onPointerMove={handlePointerMove}
            onPointerUp={handlePointerUp}
            onPointerCancel={handlePointerUp}
            onClick={(e) => e.stopPropagation()}
            style={{
              left: `${bgOverlayLeft}%`,
              top: `${bgOverlayTop}%`,
              width: `${bgOverlayRight - bgOverlayLeft}%`,
              height: `${bgOverlayBottom - bgOverlayTop}%`,
              touchAction: 'none',
            }}
            className="pointer-events-auto absolute cursor-move border-2 border-dashed border-[#009E8F] bg-[#009E8F]/[0.03]"
          >
            {HANDLES.map((h) => (
              <button
                key={h.id}
                type="button"
                data-testid={`bg-resize-handle-${h.id}`}
                aria-label={`${h.label} ảnh nền`}
                onPointerDown={(e) => startBgResize(e, h.id)}
                onPointerMove={handlePointerMove}
                onPointerUp={handlePointerUp}
                onPointerCancel={handlePointerUp}
                style={{ cursor: h.cursor, touchAction: 'none' }}
                className={`absolute z-50 h-4 w-4 rounded-full border-2 border-[#009E8F] bg-white shadow-sm transition-transform hover:scale-115 ${h.posClass}`}
              />
            ))}
          </div>
        </div>
      )}
    </div>
  );
};
