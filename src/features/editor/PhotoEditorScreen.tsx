import React, { useCallback, useEffect, useRef, useState } from 'react';
import {
  AlertCircle,
  ArrowLeft,
  ArrowRight,
  Brush,
  Crop,
  Eraser,
  Eye,
  FlipHorizontal2,
  FlipVertical2,
  Move,
  Palette,
  Redo2,
  RotateCcw,
  Shirt,
  SlidersHorizontal,
  Sparkles,
  Sun,
  Undo2,
  Wand2,
  X,
} from 'lucide-react';
import { WorkflowStepper } from '../../components/WorkflowStepper';
import {
  BACKGROUND_PRESETS,
  DEFAULT_BACKGROUND,
  DEFAULT_BEAUTY,
  DEFAULT_LIGHTING,
  EYEBROW_TONE_PRESETS,
  LIP_TONE_PRESETS,
  OUTFIT_PRESETS,
} from '../../lib/constants';
import { mapPreviewPointerToSourceMask } from '../../lib/backgroundMatting';
import { loadHtmlImage, renderEditedPortraitToCanvas } from '../../lib/imageProcessor';
import {
  applyOutfitHandleDelta,
  clampOutfitOverlayTransform,
  computeOutfitDrawRect,
  DEFAULT_OUTFIT_OVERLAY_TRANSFORM,
  getOutfitOverlayById,
  getOutfitOverlayDataUrl,
  getOutfitOverlaysByGender,
  type OutfitHandleMode,
} from '../../lib/outfitOverlays';
import {
  computeAutoCenterTransform,
  describeFlipMode,
} from '../../lib/photoGeometry';
import { checkAiHealth, requestAiOutfitChange } from '../../services/ai/outfitService';
import { generatePortraitMask } from '../background/backgroundSegmenter';
import { analyzePortraitImage } from '../face-detection/faceDetector';
import type {
  AppScreen,
  EditorTab,
  EyebrowToneId,
  LightingAdjustments,
  LipToneId,
  OutfitGender,
  OutfitOverlayTransform,
  PhotoEditState,
  PhotoProject,
} from '../../types/photobooth';

interface PhotoEditorScreenProps {
  project: PhotoProject;
  editState: PhotoEditState;
  canUndo: boolean;
  canRedo: boolean;
  onChangeEditState: (next: PhotoEditState, recordHistory?: boolean) => void;
  onUndo: () => void;
  onRedo: () => void;
  onBackHome: () => void;
  onStepNavigate: (screen: AppScreen) => void;
  onNext: () => void;
}

const EDITOR_TABS: Array<{
  id: EditorTab;
  label: string;
  shortLabel?: string;
  icon: React.ComponentType<{ className?: string }>;
}> = [
  { id: 'align', label: 'Căn chỉnh', icon: Crop },
  { id: 'background', label: 'Nền ảnh', icon: Palette },
  { id: 'lighting', label: 'Ánh sáng', icon: Sun },
  { id: 'beauty', label: 'Làm đẹp', icon: Sparkles },
  { id: 'outfit', label: 'Trang phục AI', shortLabel: 'Đồ AI', icon: Shirt },
];

export const PhotoEditorScreen: React.FC<PhotoEditorScreenProps> = ({
  project,
  editState,
  canUndo,
  canRedo,
  onChangeEditState,
  onUndo,
  onRedo,
  onBackHome,
  onStepNavigate,
  onNext,
}) => {
  const [activeTab, setActiveTab] = useState<EditorTab>('align');
  const [sheetExpanded, setSheetExpanded] = useState(true);
  const [rendering, setRendering] = useState(false);
  const [compareMode, setCompareMode] = useState(false);
  const [compareSplit, setCompareSplit] = useState(50);

  // Segmentation & Mask brush state
  const [segmenting, setSegmenting] = useState(false);
  const [segmentError, setSegmentError] = useState<string | null>(null);
  const [brushActive, setBrushActive] = useState(false);
  const [brushMode, setBrushMode] = useState<'keep' | 'erase'>('keep');
  const [brushSize, setBrushSize] = useState(18);
  const [brushSoftness, setBrushSoftness] = useState(55);
  const [showMaskOverlay, setShowMaskOverlay] = useState(false);

  // Auto-center face state
  const [detectingFace, setDetectingFace] = useState(false);
  const [faceMessage, setFaceMessage] = useState<string | null>(null);

  // AI Outfit state
  const [aiAvailable, setAiAvailable] = useState<boolean | null>(null);
  const [aiLoading, setAiLoading] = useState(false);
  const [aiError, setAiError] = useState<string | null>(null);
  const aiAbortRef = useRef<AbortController | null>(null);

  // Workspace canvases
  const previewCanvasRef = useRef<HTMLCanvasElement>(null);
  const beforeCanvasRef = useRef<HTMLCanvasElement>(null);
  const stageRef = useRef<HTMLDivElement>(null);
  const maskEditCanvasRef = useRef<HTMLCanvasElement | null>(null);
  const lastBrushWrittenUrlRef = useRef<string | null>(null);
  const dragStateRef = useRef<{
    active: boolean;
    kind: 'crop' | 'mask' | 'outfit';
    outfitMode?: OutfitHandleMode;
    startX: number;
    startY: number;
    lastX: number;
    lastY: number;
    stageW: number;
    stageH: number;
    startEdit: PhotoEditState;
  } | null>(null);

  useEffect(() => {
    checkAiHealth().then((res) => setAiAvailable(res.aiAvailable));
  }, []);

  // Render preview canvas whenever editState or photoSize changes
  useEffect(() => {
    let cancelled = false;
    setRendering(true);

    const run = async () => {
      try {
        const edited = await renderEditedPortraitToCanvas({
          sourceImage: project.sourceImage,
          editState,
          photoSize: project.photoSize,
          targetWidthPx: 460,
          showMaskOverlay: activeTab === 'background' && showMaskOverlay,
        });
        if (cancelled) return;

        const targetCanvas = previewCanvasRef.current;
        if (targetCanvas) {
          targetCanvas.width = edited.width;
          targetCanvas.height = edited.height;
          const ctx = targetCanvas.getContext('2d');
          ctx?.drawImage(edited, 0, 0);
        }

        if (compareMode && beforeCanvasRef.current) {
          const raw = await renderEditedPortraitToCanvas({
            sourceImage: project.sourceImage,
            editState,
            photoSize: project.photoSize,
            targetWidthPx: 460,
            rawOriginalOnly: true,
          });
          if (cancelled) return;
          const bCanvas = beforeCanvasRef.current;
          bCanvas.width = raw.width;
          bCanvas.height = raw.height;
          bCanvas.getContext('2d')?.drawImage(raw, 0, 0);
        }
      } catch {
        // non-fatal preview render failure
      } finally {
        if (!cancelled) setRendering(false);
      }
    };

    const timer = setTimeout(run, 30);
    return () => {
      cancelled = true;
      clearTimeout(timer);
    };
  }, [project.sourceImage, project.photoSize, editState, compareMode, activeTab, showMaskOverlay]);

  // Load current mask onto an offscreen canvas when mask brush mode is toggled on
  useEffect(() => {
    if (!brushActive || !editState.background.maskDataUrl) {
      maskEditCanvasRef.current = null;
      lastBrushWrittenUrlRef.current = null;
      return;
    }
    // Skip redundant async image decode when the URL was just written by our live brush canvas
    if (
      maskEditCanvasRef.current &&
      lastBrushWrittenUrlRef.current === editState.background.maskDataUrl
    ) {
      return;
    }
    let cancelled = false;
    loadHtmlImage(editState.background.maskDataUrl).then((img) => {
      if (cancelled) return;
      const c = document.createElement('canvas');
      c.width = img.naturalWidth;
      c.height = img.naturalHeight;
      c.getContext('2d')?.drawImage(img, 0, 0);
      maskEditCanvasRef.current = c;
    });
    return () => {
      cancelled = true;
    };
  }, [brushActive, editState.background.maskDataUrl]);

  const paintMaskSegment = useCallback(
    (fromClientX: number, fromClientY: number, toClientX: number, toClientY: number) => {
      const preview = previewCanvasRef.current;
      const maskCanvas = maskEditCanvasRef.current;
      if (!preview || !maskCanvas) return;

      const rect = preview.getBoundingClientRect();
      if (rect.width <= 0 || rect.height <= 0) return;

      const targetAspect = Math.max(
        0.2,
        project.photoSize.widthMm / Math.max(1, project.photoSize.heightMm)
      );
      const mapClient = (cx: number, cy: number) => {
        const mapped = mapPreviewPointerToSourceMask({
          previewNx: (cx - rect.left) / rect.width,
          previewNy: (cy - rect.top) / rect.height,
          sourceWidth: maskCanvas.width,
          sourceHeight: maskCanvas.height,
          targetAspect,
          crop: editState.crop,
        });
        return { x: mapped.x * maskCanvas.width, y: mapped.y * maskCanvas.height };
      };

      const startPt = mapClient(fromClientX, fromClientY);
      const endPt = mapClient(toClientX, toClientY);

      const mCtx = maskCanvas.getContext('2d');
      if (!mCtx) return;

      // Adjust radius proportionally to zoom so visual brush matches on-screen cursor size
      const radiusPx = Math.max(
        2,
        ((brushSize / rect.width) * maskCanvas.width * 0.5) / Math.max(1, editState.crop.zoom)
      );
      const dist = Math.hypot(endPt.x - startPt.x, endPt.y - startPt.y);
      const steps = Math.max(1, Math.ceil(dist / Math.max(1.5, radiusPx * 0.35)));
      const innerStop = Math.max(0.05, Math.min(0.95, 1 - (brushSoftness / 100) * 0.85));

      mCtx.save();
      mCtx.globalCompositeOperation = brushMode === 'keep' ? 'source-over' : 'destination-out';
      for (let s = 0; s <= steps; s++) {
        const t = steps === 0 ? 1 : s / steps;
        const x = startPt.x + (endPt.x - startPt.x) * t;
        const y = startPt.y + (endPt.y - startPt.y) * t;

        const grad = mCtx.createRadialGradient(x, y, radiusPx * innerStop, x, y, radiusPx);
        grad.addColorStop(0, 'rgba(255, 255, 255, 1)');
        grad.addColorStop(1, 'rgba(255, 255, 255, 0)');
        mCtx.fillStyle = grad;
        mCtx.beginPath();
        mCtx.arc(x, y, radiusPx, 0, Math.PI * 2);
        mCtx.fill();
      }
      mCtx.restore();

      const nextMaskUrl = maskCanvas.toDataURL('image/png');
      lastBrushWrittenUrlRef.current = nextMaskUrl;

      onChangeEditState(
        {
          ...editState,
          background: {
            ...editState.background,
            enabled: true,
            method: 'manual',
            maskDataUrl: nextMaskUrl,
          },
        },
        false
      );
    },
    [brushMode, brushSize, brushSoftness, editState, onChangeEditState, project.photoSize]
  );

  const isOutfitOverlayInteractive =
    activeTab === 'outfit' &&
    !compareMode &&
    !editState.useAiOutfitResult &&
    editState.outfit.overlayEnabled &&
    Boolean(editState.outfit.overlayPresetId);

  const updateOutfitTransform = useCallback(
    (patch: Partial<OutfitOverlayTransform>, recordHistory = false) => {
      onChangeEditState(
        {
          ...editState,
          useAiOutfitResult: false,
          outfit: {
            ...editState.outfit,
            overlayEnabled: true,
            overlayTransform: clampOutfitOverlayTransform({
              ...editState.outfit.overlayTransform,
              ...patch,
            }),
          },
        },
        recordHistory
      );
    },
    [editState, onChangeEditState]
  );

  const startOutfitDrag = (
    e: React.PointerEvent<HTMLElement>,
    mode: OutfitHandleMode
  ) => {
    if (!isOutfitOverlayInteractive) return;
    e.stopPropagation();
    const stageEl = stageRef.current;
    if (!stageEl) return;
    const rect = stageEl.getBoundingClientRect();
    stageEl.setPointerCapture(e.pointerId);
    dragStateRef.current = {
      active: true,
      kind: 'outfit',
      outfitMode: mode,
      startX: e.clientX,
      startY: e.clientY,
      lastX: e.clientX,
      lastY: e.clientY,
      stageW: Math.max(1, rect.width),
      stageH: Math.max(1, rect.height),
      startEdit: editState,
    };
  };

  // Pointer drag for panning portrait (Align), painting mask (Background), or moving/resizing outfit (Outfit)
  const handlePointerDown = (e: React.PointerEvent<HTMLDivElement>) => {
    if (brushActive && activeTab === 'background' && editState.background.maskDataUrl) {
      e.currentTarget.setPointerCapture(e.pointerId);
      paintMaskSegment(e.clientX, e.clientY, e.clientX, e.clientY);
      dragStateRef.current = {
        active: true,
        kind: 'mask',
        startX: e.clientX,
        startY: e.clientY,
        lastX: e.clientX,
        lastY: e.clientY,
        stageW: 1,
        stageH: 1,
        startEdit: editState,
      };
      return;
    }

    if (isOutfitOverlayInteractive) {
      startOutfitDrag(e, 'move');
      return;
    }

    if (activeTab === 'align') {
      e.currentTarget.setPointerCapture(e.pointerId);
      dragStateRef.current = {
        active: true,
        kind: 'crop',
        startX: e.clientX,
        startY: e.clientY,
        lastX: e.clientX,
        lastY: e.clientY,
        stageW: 1,
        stageH: 1,
        startEdit: editState,
      };
    }
  };

  const handlePointerMove = (e: React.PointerEvent<HTMLDivElement>) => {
    const drag = dragStateRef.current;
    if (!drag?.active) return;

    if (drag.kind === 'mask' && brushActive && activeTab === 'background' && editState.background.maskDataUrl) {
      paintMaskSegment(drag.lastX, drag.lastY, e.clientX, e.clientY);
      drag.lastX = e.clientX;
      drag.lastY = e.clientY;
      return;
    }

    if (drag.kind === 'outfit' && drag.outfitMode) {
      const totalDx = (e.clientX - drag.startX) / drag.stageW;
      const totalDy = (e.clientY - drag.startY) / drag.stageH;
      const nextTransform = applyOutfitHandleDelta(
        drag.startEdit.outfit.overlayTransform,
        drag.outfitMode,
        totalDx,
        totalDy
      );
      drag.lastX = e.clientX;
      drag.lastY = e.clientY;
      onChangeEditState(
        {
          ...editState,
          useAiOutfitResult: false,
          outfit: {
            ...editState.outfit,
            overlayEnabled: true,
            overlayTransform: nextTransform,
          },
        },
        false
      );
      return;
    }

    if (drag.kind === 'crop' && activeTab === 'align') {
      const rawDx = (e.clientX - drag.lastX) / 140;
      const rawDy = (e.clientY - drag.lastY) / 180;
      const dx = editState.crop.flipHorizontal ? -rawDx : rawDx;
      const dy = editState.crop.flipVertical ? -rawDy : rawDy;
      drag.lastX = e.clientX;
      drag.lastY = e.clientY;

      onChangeEditState(
        {
          ...editState,
          crop: {
            ...editState.crop,
            panX: Math.max(-1, Math.min(1, Number((editState.crop.panX + dx).toFixed(3)))),
            panY: Math.max(-1, Math.min(1, Number((editState.crop.panY + dy).toFixed(3)))),
          },
        },
        false
      );
    }
  };

  const handlePointerUp = () => {
    if (dragStateRef.current?.active) {
      dragStateRef.current.active = false;
      // Record final state onto undo stack when drag finishes
      onChangeEditState({ ...editState }, true);
    }
  };

  const handleAutoCenterFace = async () => {
    setDetectingFace(true);
    setFaceMessage(null);
    try {
      const img = await loadHtmlImage(project.sourceImage.dataUrl);
      const analysis = await analyzePortraitImage(img);
      const targetAspect = project.photoSize.widthMm / project.photoSize.heightMm;
      if (analysis.faceCount === 0) {
        setFaceMessage('Không phát hiện rõ khuôn mặt. Hãy căn chỉnh thủ công bằng thanh trượt.');
      } else {
        const nextCrop = computeAutoCenterTransform(
          analysis,
          project.sourceImage.width,
          project.sourceImage.height,
          targetAspect,
          editState.crop.showGuides,
          {
            flipHorizontal: editState.crop.flipHorizontal,
            flipVertical: editState.crop.flipVertical,
          }
        );
        onChangeEditState({ ...editState, crop: nextCrop }, true);
        setFaceMessage(
          analysis.faceCount > 1
            ? 'Phát hiện nhiều khuôn mặt — đã căn theo khuôn mặt chính.'
            : 'Đã tự động căn giữa khuôn mặt và cân bằng độ nghiêng.'
        );
      }
    } catch {
      setFaceMessage('Không thể phân tích khuôn mặt tự động. Vui lòng kéo ảnh thủ công.');
    } finally {
      setDetectingFace(false);
    }
  };

  const handleRunSegmentation = async (
    bgColor?: string,
    presetId?: string,
    overrideDetailMode?: 'high' | 'fast'
  ) => {
    const detailMode = overrideDetailMode ?? editState.background.detailMode ?? 'high';
    setSegmenting(true);
    setSegmentError(null);
    try {
      const res = await generatePortraitMask(project.sourceImage.dataUrl, { detailMode });
      lastBrushWrittenUrlRef.current = null;
      onChangeEditState(
        {
          ...editState,
          background: {
            ...editState.background,
            enabled: true,
            detailMode,
            color: bgColor ?? editState.background.color,
            presetId: presetId ?? editState.background.presetId,
            maskDataUrl: res.maskDataUrl,
            autoMaskDataUrl: res.maskDataUrl,
            method: res.method,
          },
        },
        true
      );
    } catch (err) {
      setSegmentError(err instanceof Error ? err.message : 'Tách nền thất bại.');
    } finally {
      setSegmenting(false);
    }
  };

  const handleSelectBgPreset = (presetId: string, color: string) => {
    if (!editState.background.maskDataUrl) {
      handleRunSegmentation(color, presetId);
      return;
    }
    onChangeEditState(
      {
        ...editState,
        background: {
          ...editState.background,
          enabled: true,
          presetId,
          color,
        },
      },
      true
    );
  };

  const handleLightingChange = (key: keyof LightingAdjustments, val: number) => {
    onChangeEditState(
      {
        ...editState,
        lighting: {
          ...editState.lighting,
          [key]: val,
        },
      },
      true
    );
  };

  const handleRunAiOutfit = async () => {
    const overlayPreset = getOutfitOverlayById(editState.outfit.overlayPresetId ?? editState.outfit.presetId);
    const legacyPreset = OUTFIT_PRESETS.find((o) => o.id === editState.outfit.presetId);
    const prompt =
      editState.outfit.presetId === 'custom'
        ? editState.outfit.customPrompt.trim()
        : editState.outfit.customPrompt.trim() ||
          overlayPreset?.promptDetail ||
          legacyPreset?.promptDetail ||
          '';

    if (!prompt) {
      setAiError('Vui lòng chọn một mẫu trang phục hoặc nhập mô tả trang phục bạn muốn thay.');
      return;
    }

    aiAbortRef.current?.abort();
    const controller = new AbortController();
    aiAbortRef.current = controller;

    setAiLoading(true);
    setAiError(null);

    try {
      // Export cropped portrait (without local overlay) at balanced resolution for Gemini AI
      const croppedCanvas = await renderEditedPortraitToCanvas({
        sourceImage: project.sourceImage,
        editState: {
          ...editState,
          useAiOutfitResult: false,
          outfit: { ...editState.outfit, overlayEnabled: false },
        },
        photoSize: project.photoSize,
        targetWidthPx: 720,
      });
      const croppedDataUrl = croppedCanvas.toDataURL('image/jpeg', 0.92);

      const res = await requestAiOutfitChange({
        imageDataUrl: croppedDataUrl,
        outfitPrompt: prompt,
        signal: controller.signal,
      });

      onChangeEditState(
        {
          ...editState,
          useAiOutfitResult: true,
          outfit: {
            ...editState.outfit,
            appliedImageDataUrl: res.imageDataUrl,
            appliedAt: Date.now(),
            modelUsed: res.modelUsed,
          },
        },
        true
      );
      setCompareMode(true);
    } catch (err) {
      if ((err as Error)?.name === 'AbortError') {
        setAiError('Đã hủy yêu cầu thay trang phục AI.');
      } else {
        setAiError(
          err instanceof Error
            ? err.message
            : 'Không thể xử lý trang phục AI. Vui lòng thử lại sau.'
        );
      }
    } finally {
      setAiLoading(false);
    }
  };

  const cancelAiOutfit = () => {
    aiAbortRef.current?.abort();
    setAiLoading(false);
  };

  const aspect = project.photoSize.widthMm / Math.max(1, project.photoSize.heightMm);

  return (
    <div className="flex min-h-screen flex-col bg-[#F4FBFA] text-[#152B30] dark:bg-[#0A1619] dark:text-[#EBF7F5]">
      {/* Top Bar */}
      <header className="sticky top-0 z-30 flex h-11 sm:h-12 items-center justify-between border-b border-[#DAE9E7] bg-white px-2 sm:px-4 dark:border-[#1F393E] dark:bg-[#112226] pt-safe">
        <button
          type="button"
          onClick={onBackHome}
          aria-label="Quay về PhotoBooth"
          className="flex min-h-[34px] sm:min-h-[38px] items-center gap-1 rounded-lg px-2 text-xs sm:text-sm font-medium text-[#152B30] hover:bg-[#F4FBFA] whitespace-nowrap dark:text-[#EBF7F5] dark:hover:bg-[#172D32]"
        >
          <ArrowLeft className="h-4 w-4" aria-hidden="true" />
          <span className="hidden sm:inline">Trang chủ</span>
        </button>

        <h1 className="truncate text-xs sm:text-sm font-semibold">Chỉnh sửa ảnh thẻ</h1>

        <div className="flex items-center gap-1">
          <button
            type="button"
            onClick={onUndo}
            disabled={!canUndo}
            aria-label="Hoàn tác"
            className="flex h-8 w-8 sm:h-9 sm:w-9 items-center justify-center rounded-lg text-[#152B30] hover:bg-[#F4FBFA] disabled:opacity-35 dark:text-[#EBF7F5] dark:hover:bg-[#172D32]"
          >
            <Undo2 className="h-4 w-4" aria-hidden="true" />
          </button>
          <button
            type="button"
            onClick={onRedo}
            disabled={!canRedo}
            aria-label="Làm lại"
            className="flex h-8 w-8 sm:h-9 sm:w-9 items-center justify-center rounded-lg text-[#152B30] hover:bg-[#F4FBFA] disabled:opacity-35 dark:text-[#EBF7F5] dark:hover:bg-[#172D32]"
          >
            <Redo2 className="h-4 w-4" aria-hidden="true" />
          </button>
        </div>
      </header>

      <WorkflowStepper currentScreen="editor" onSelectStep={onStepNavigate} />

      {/* Main Editor Workspace: responsive split on desktop, stacked canvas + bottom sheet on mobile */}
      <div className="mx-auto flex w-full max-w-6xl flex-1 flex-col lg:grid lg:grid-cols-[1.15fr_0.85fr] lg:gap-4 lg:p-4">
        {/* Image Workspace */}
        <section className="flex flex-1 flex-col items-center justify-center px-3 py-2.5 sm:px-4 sm:py-3 lg:rounded-2xl lg:border lg:border-[#DAE9E7] lg:bg-white lg:p-4 dark:lg:border-[#1F393E] dark:lg:bg-[#112226]">
          <div className="mb-1.5 flex w-full max-w-[230px] sm:max-w-[280px] items-center justify-between text-[11px] sm:text-xs text-[#526C72] dark:text-[#93B0B5]">
            <span className="truncate font-mono-num">
              {project.photoSize.category === 'combo'
                ? `${project.photoSize.name} · 3×4 & 4×6 cm`
                : `${project.photoSize.name} · ${project.photoSize.widthMm}×${project.photoSize.heightMm} mm`}
            </span>
            <button
              type="button"
              onClick={() => setCompareMode((prev) => !prev)}
              className={`inline-flex min-h-[28px] shrink-0 items-center gap-1 rounded-lg px-2 text-[11px] font-medium transition whitespace-nowrap ${
                compareMode
                  ? 'bg-[#009E8F] text-white'
                  : 'border border-[#DAE9E7] bg-white text-[#152B30] dark:border-[#1F393E] dark:bg-[#172D32] dark:text-[#EBF7F5]'
              }`}
            >
              <Eye className="h-3.5 w-3.5" aria-hidden="true" />
              <span>So sánh</span>
            </button>
          </div>

          <div
            ref={stageRef}
            data-testid="editor-canvas-stage"
            onPointerDown={handlePointerDown}
            onPointerMove={handlePointerMove}
            onPointerUp={handlePointerUp}
            style={{ aspectRatio: `${aspect}` }}
            className={`relative w-full max-w-[210px] sm:max-w-[280px] overflow-hidden rounded-xl border border-[#DAE9E7] bg-white shadow-sm select-none dark:border-[#1F393E] ${
              brushActive && activeTab === 'background'
                ? 'cursor-crosshair touch-none'
                : isOutfitOverlayInteractive
                  ? 'cursor-move touch-none'
                  : activeTab === 'align'
                    ? 'cursor-grab active:cursor-grabbing touch-none'
                    : ''
            }`}
          >
            <canvas
              ref={previewCanvasRef}
              className="h-full w-full object-cover"
              aria-label="Khung xem trước ảnh thẻ đang chỉnh sửa"
            />

            {/* Interactive draggable & resizable frame when editing non-AI outfit overlay */}
            {isOutfitOverlayInteractive && (() => {
              const rect = computeOutfitDrawRect(100, 100 / aspect, editState.outfit.overlayTransform);
              return (
                <>
                  <div className="pointer-events-none absolute left-2 top-2 z-10 inline-flex items-center gap-1 rounded-lg bg-[#009E8F]/90 px-2 py-0.5 text-[10px] font-semibold text-white shadow-sm">
                    <Move className="h-3 w-3" aria-hidden="true" />
                    <span>Kéo trang phục để căn chỉnh</span>
                  </div>
                  <div
                    data-testid="outfit-transform-frame"
                    style={{
                      left: `${rect.frameLeftPct}%`,
                      top: `${rect.frameTopPct}%`,
                      width: `${rect.frameWidthPct}%`,
                      height: `${rect.frameHeightPct}%`,
                      transform: `rotate(${editState.outfit.overlayTransform.rotationDeg}deg)`,
                    }}
                    className="pointer-events-none absolute border-[1.5px] border-dashed border-[#009E8F] shadow-[0_0_0_1px_rgba(255,255,255,0.65)]"
                  >
                    {(
                      [
                        ['scale-nw', '-left-2 -top-2 cursor-nwse-resize', 'Phóng to/thu nhỏ góc trên trái'],
                        ['scale-ne', '-right-2 -top-2 cursor-nesw-resize', 'Phóng to/thu nhỏ góc trên phải'],
                        ['scale-sw', '-left-2 -bottom-2 cursor-nesw-resize', 'Phóng to/thu nhỏ góc dưới trái'],
                        ['scale-se', '-right-2 -bottom-2 cursor-nwse-resize', 'Phóng to/thu nhỏ góc dưới phải'],
                      ] as Array<[OutfitHandleMode, string, string]>
                    ).map(([mode, posClass, label]) => (
                      <button
                        key={mode}
                        type="button"
                        aria-label={label}
                        onPointerDown={(e) => startOutfitDrag(e, mode)}
                        className={`pointer-events-auto absolute h-4 w-4 rounded-full border-2 border-[#009E8F] bg-white shadow ${posClass}`}
                      />
                    ))}

                    {(
                      [
                        ['width-w', '-left-1.5 top-1/2 -translate-y-1/2 cursor-ew-resize', 'Chỉnh rộng vai trái'],
                        ['width-e', '-right-1.5 top-1/2 -translate-y-1/2 cursor-ew-resize', 'Chỉnh rộng vai phải'],
                      ] as Array<[OutfitHandleMode, string, string]>
                    ).map(([mode, posClass, label]) => (
                      <button
                        key={mode}
                        type="button"
                        aria-label={label}
                        onPointerDown={(e) => startOutfitDrag(e, mode)}
                        className={`pointer-events-auto absolute h-5 w-2.5 rounded-full border border-[#009E8F] bg-white shadow ${posClass}`}
                      />
                    ))}
                  </div>
                </>
              );
            })()}

            {/* Before/After overlay */}
            {compareMode && (
              <>
                <div
                  style={{ width: `${compareSplit}%` }}
                  className="pointer-events-none absolute inset-y-0 left-0 overflow-hidden"
                >
                  <canvas
                    ref={beforeCanvasRef}
                    className="h-full max-w-none object-cover"
                    style={{ width: '280px' }}
                  />
                </div>
                <div
                  style={{ left: `${compareSplit}%` }}
                  className="pointer-events-none absolute inset-y-0 w-0.5 bg-[#009E8F]"
                />
                <span className="pointer-events-none absolute left-2 top-2 rounded bg-black/60 px-1.5 py-0.5 text-[10px] font-semibold text-white">
                  Gốc
                </span>
                <span className="pointer-events-none absolute right-2 top-2 rounded bg-[#009E8F]/90 px-1.5 py-0.5 text-[10px] font-semibold text-white">
                  Sau sửa
                </span>
              </>
            )}

            {/* Alignment guides */}
            {editState.crop.showGuides && !compareMode && !isOutfitOverlayInteractive && (
              <svg
                viewBox="0 0 300 400"
                className="pointer-events-none absolute inset-0 h-full w-full"
                aria-hidden="true"
              >
                <line
                  x1="150"
                  y1="16"
                  x2="150"
                  y2="384"
                  stroke="rgba(0,158,143,0.42)"
                  strokeWidth="1"
                  strokeDasharray="4 4"
                />
                <line
                  x1="20"
                  y1="168"
                  x2="280"
                  y2="168"
                  stroke="rgba(0,158,143,0.55)"
                  strokeWidth="1"
                  strokeDasharray="4 4"
                />
                <ellipse
                  cx="150"
                  cy="168"
                  rx="62"
                  ry="84"
                  fill="none"
                  stroke="rgba(0,158,143,0.35)"
                  strokeWidth="1.2"
                />
              </svg>
            )}

            {(rendering || segmenting || aiLoading) && (
              <div className="pointer-events-none absolute bottom-2 right-2 rounded-lg bg-black/65 px-2 py-1 text-[11px] font-medium text-white">
                {aiLoading
                  ? 'AI đang xử lý...'
                  : segmenting
                    ? 'Đang tách nền...'
                    : 'Đang cập nhật...'}
              </div>
            )}
          </div>

          {compareMode && (
            <div className="mt-3 flex w-full max-w-[280px] items-center gap-3">
              <span className="text-xs text-[#526C72] dark:text-[#93B0B5]">So sánh</span>
              <input
                type="range"
                min={5}
                max={95}
                value={compareSplit}
                onChange={(e) => setCompareSplit(Number(e.target.value))}
                aria-label="Thanh kéo so sánh trước và sau"
                className="pb-slider flex-1"
              />
            </div>
          )}
        </section>

        {/* Bottom Tool Sheet (mobile) / Right Side Panel (desktop) */}
        <section className="flex flex-col rounded-t-2xl border-t border-[#DAE9E7] bg-white shadow-lg lg:rounded-2xl lg:border lg:shadow-none dark:border-[#1F393E] dark:bg-[#112226]">
          {/* Mobile Collapse Handle */}
          <button
            type="button"
            onClick={() => setSheetExpanded((p) => !p)}
            aria-label={sheetExpanded ? 'Thu gọn bảng công cụ' : 'Mở rộng bảng công cụ'}
            className="flex w-full items-center justify-center py-1.5 lg:hidden"
          >
            <span className="h-1 w-9 rounded-full bg-[#DAE9E7] dark:bg-[#1F393E]" />
          </button>

          {/* 5 Tool Tabs */}
          <div
            role="tablist"
            aria-label="Nhóm công cụ chỉnh sửa ảnh"
            className="grid grid-cols-5 border-b border-[#DAE9E7] px-1.5 dark:border-[#1F393E]"
          >
            {EDITOR_TABS.map((tab) => {
              const Icon = tab.icon;
              const isActive = activeTab === tab.id;
              return (
                <button
                  key={tab.id}
                  role="tab"
                  type="button"
                  aria-selected={isActive}
                  onClick={() => {
                    setActiveTab(tab.id);
                    setSheetExpanded(true);
                  }}
                  className={`flex min-h-[40px] sm:min-h-[44px] flex-col items-center justify-center gap-0.5 border-b-2 px-1 py-1 text-[10.5px] sm:text-[11px] transition-colors whitespace-nowrap ${
                    isActive
                      ? 'border-[#009E8F] text-[#009E8F] font-semibold dark:border-[#22D7BE] dark:text-[#22D7BE]'
                      : 'border-transparent text-[#526C72] hover:text-[#152B30] dark:text-[#93B0B5] dark:hover:text-[#EBF7F5]'
                  }`}
                >
                  <Icon className="h-3.5 w-3.5 sm:h-4 sm:w-4 shrink-0" aria-hidden="true" />
                  <span className="sm:hidden">{tab.shortLabel ?? tab.label}</span>
                  <span className="hidden sm:inline">{tab.label}</span>
                </button>
              );
            })}
          </div>

          {/* Active Tab Panel Body */}
          {sheetExpanded && (
            <div className="max-h-[260px] overflow-y-auto p-2.5 sm:p-3.5 lg:max-h-[600px]">
              {/* TAB 1: ALIGN */}
              {activeTab === 'align' && (
                <div className="space-y-3">
                  <div className="flex flex-wrap items-center gap-1.5">
                    <button
                      type="button"
                      onClick={handleAutoCenterFace}
                      disabled={detectingFace}
                      className="inline-flex min-h-[34px] sm:min-h-[38px] items-center gap-1.5 rounded-lg bg-[#EBF5F3] px-2.5 py-1.5 text-xs font-semibold text-[#009E8F] hover:bg-[#DCF0EC] disabled:opacity-50 whitespace-nowrap dark:bg-[#172D32] dark:text-[#22D7BE]"
                    >
                      <Wand2 className="h-3.5 w-3.5" aria-hidden="true" />
                      <span>{detectingFace ? 'Đang căn...' : 'Tự động căn giữa mặt'}</span>
                    </button>

                    <button
                      type="button"
                      onClick={() =>
                        onChangeEditState(
                          {
                            ...editState,
                            crop: { ...editState.crop, showGuides: !editState.crop.showGuides },
                          },
                          false
                        )
                      }
                      className="inline-flex min-h-[34px] sm:min-h-[38px] items-center gap-1 rounded-lg border border-[#DAE9E7] px-2.5 py-1.5 text-xs font-medium whitespace-nowrap dark:border-[#1F393E]"
                    >
                      <SlidersHorizontal className="h-3.5 w-3.5" aria-hidden="true" />
                      <span>{editState.crop.showGuides ? 'Ẩn lưới căn mắt' : 'Hiện lưới căn mắt'}</span>
                    </button>

                    <button
                      type="button"
                      onClick={() =>
                        onChangeEditState(
                          {
                            ...editState,
                            crop: {
                              zoom: 1,
                              rotationDeg: 0,
                              flipHorizontal: false,
                              flipVertical: false,
                              panX: 0,
                              panY: 0,
                              showGuides: editState.crop.showGuides,
                            },
                          },
                          true
                        )
                      }
                      className="ml-auto inline-flex min-h-[34px] sm:min-h-[38px] items-center gap-1 rounded-lg px-2 text-xs font-medium text-[#526C72] hover:bg-[#F4FBFA] whitespace-nowrap dark:text-[#93B0B5] dark:hover:bg-[#172D32]"
                    >
                      <RotateCcw className="h-3.5 w-3.5" aria-hidden="true" />
                      <span>Đặt lại</span>
                    </button>
                  </div>

                  {/* Flip / Mirror Orientation Controls (fixes mirrored or upside-down camera captures) */}
                  <div className="rounded-xl border border-[#DAE9E7] bg-[#F4FBFA] p-2.5 dark:border-[#1F393E] dark:bg-[#172D32]">
                    <div className="mb-1.5 flex items-center justify-between gap-2 text-xs">
                      <span className="font-semibold text-[#152B30] dark:text-[#EBF7F5]">
                        Kiểu lật ảnh (Sửa gương camera)
                      </span>
                      <span
                        data-testid="flip-mode-label"
                        className="font-medium text-[#009E8F] dark:text-[#22D7BE]"
                      >
                        {describeFlipMode(
                          editState.crop.flipHorizontal,
                          editState.crop.flipVertical
                        )}
                      </span>
                    </div>
                    <div className="grid grid-cols-3 gap-1.5">
                      <button
                        type="button"
                        aria-pressed={!editState.crop.flipHorizontal && !editState.crop.flipVertical}
                        onClick={() =>
                          onChangeEditState(
                            {
                              ...editState,
                              crop: {
                                ...editState.crop,
                                flipHorizontal: false,
                                flipVertical: false,
                              },
                            },
                            true
                          )
                        }
                        className={`flex min-h-[34px] sm:min-h-[38px] items-center justify-center rounded-lg border px-2 text-xs font-semibold transition whitespace-nowrap ${
                          !editState.crop.flipHorizontal && !editState.crop.flipVertical
                            ? 'border-[#009E8F] bg-[#009E8F] text-white'
                            : 'border-[#DAE9E7] bg-white text-[#152B30] hover:bg-[#EBF5F3] dark:border-[#1F393E] dark:bg-[#112226] dark:text-[#EBF7F5]'
                        }`}
                      >
                        Ảnh gốc
                      </button>

                      <button
                        type="button"
                        aria-pressed={Boolean(editState.crop.flipHorizontal)}
                        onClick={() =>
                          onChangeEditState(
                            {
                              ...editState,
                              crop: {
                                ...editState.crop,
                                flipHorizontal: !editState.crop.flipHorizontal,
                              },
                            },
                            true
                          )
                        }
                        className={`flex min-h-[34px] sm:min-h-[38px] items-center justify-center gap-1 rounded-lg border px-2 text-xs font-semibold transition whitespace-nowrap ${
                          editState.crop.flipHorizontal
                            ? 'border-[#009E8F] bg-[#009E8F] text-white'
                            : 'border-[#DAE9E7] bg-white text-[#152B30] hover:bg-[#EBF5F3] dark:border-[#1F393E] dark:bg-[#112226] dark:text-[#EBF7F5]'
                        }`}
                      >
                        <FlipHorizontal2 className="h-3.5 w-3.5 shrink-0" aria-hidden="true" />
                        <span>Lật ngang</span>
                      </button>

                      <button
                        type="button"
                        aria-pressed={Boolean(editState.crop.flipVertical)}
                        onClick={() =>
                          onChangeEditState(
                            {
                              ...editState,
                              crop: {
                                ...editState.crop,
                                flipVertical: !editState.crop.flipVertical,
                              },
                            },
                            true
                          )
                        }
                        className={`flex min-h-[34px] sm:min-h-[38px] items-center justify-center gap-1 rounded-lg border px-2 text-xs font-semibold transition whitespace-nowrap ${
                          editState.crop.flipVertical
                            ? 'border-[#009E8F] bg-[#009E8F] text-white'
                            : 'border-[#DAE9E7] bg-white text-[#152B30] hover:bg-[#EBF5F3] dark:border-[#1F393E] dark:bg-[#112226] dark:text-[#EBF7F5]'
                        }`}
                      >
                        <FlipVertical2 className="h-3.5 w-3.5 shrink-0" aria-hidden="true" />
                        <span>Lật dọc</span>
                      </button>
                    </div>
                  </div>

                  {faceMessage && (
                    <p className="text-xs text-[#009E8F] dark:text-[#22D7BE]">{faceMessage}</p>
                  )}

                  <div className="space-y-3">
                    <label className="block">
                      <div className="mb-1 flex justify-between text-xs font-medium">
                        <span>Thu phóng (Zoom)</span>
                        <span className="font-mono-num">{editState.crop.zoom.toFixed(2)}×</span>
                      </div>
                      <input
                        type="range"
                        min={1}
                        max={2.6}
                        step={0.02}
                        value={editState.crop.zoom}
                        onChange={(e) =>
                          onChangeEditState({
                            ...editState,
                            crop: { ...editState.crop, zoom: Number(e.target.value) },
                          })
                        }
                        className="pb-slider w-full"
                      />
                    </label>

                    <label className="block">
                      <div className="mb-1 flex justify-between text-xs font-medium">
                        <span>Xoay thẳng đầu</span>
                        <span className="font-mono-num">{editState.crop.rotationDeg}°</span>
                      </div>
                      <input
                        type="range"
                        min={-25}
                        max={25}
                        step={0.5}
                        value={editState.crop.rotationDeg}
                        onChange={(e) =>
                          onChangeEditState({
                            ...editState,
                            crop: { ...editState.crop, rotationDeg: Number(e.target.value) },
                          })
                        }
                        className="pb-slider w-full"
                      />
                    </label>

                    <p className="text-xs text-[#526C72] dark:text-[#93B0B5]">
                      Mẹo: Chạm và kéo trực tiếp trên ảnh phía trên để dịch chuyển vị trí khuôn mặt.
                    </p>
                  </div>
                </div>
              )}

              {/* TAB 2: BACKGROUND */}
              {activeTab === 'background' && (
                <div className="space-y-3">
                  {/* Detail mode & primary actions */}
                  <div className="flex flex-wrap items-center justify-between gap-1.5">
                    <div className="flex flex-wrap items-center gap-1.5">
                      <button
                        type="button"
                        onClick={() => handleRunSegmentation()}
                        disabled={segmenting}
                        className="inline-flex min-h-[34px] sm:min-h-[38px] items-center gap-1.5 rounded-lg bg-[#009E8F] px-3 py-1.5 text-xs font-semibold text-white hover:bg-[#008679] disabled:opacity-50 whitespace-nowrap"
                      >
                        <Wand2 className="h-3.5 w-3.5" aria-hidden="true" />
                        <span>
                          {segmenting
                            ? 'Đang tách nền chi tiết...'
                            : editState.background.maskDataUrl
                              ? 'Tách lại nền'
                              : 'Tách nền tự động'}
                        </span>
                      </button>

                      {editState.background.enabled && (
                        <button
                          type="button"
                          onClick={() => {
                            setBrushActive(false);
                            setShowMaskOverlay(false);
                            onChangeEditState(
                              {
                                ...editState,
                                background: { ...editState.background, enabled: false },
                              },
                              true
                            );
                          }}
                          className="inline-flex min-h-[34px] sm:min-h-[38px] items-center rounded-lg border border-[#DAE9E7] px-2.5 text-xs font-medium whitespace-nowrap dark:border-[#1F393E]"
                        >
                          Dùng nền gốc
                        </button>
                      )}
                    </div>

                    {/* Quality mode selector */}
                    <div
                      className="inline-flex rounded-lg border border-[#DAE9E7] bg-[#F4FBFA] p-0.5 dark:border-[#1F393E] dark:bg-[#172D32]"
                      role="group"
                      aria-label="Chế độ chi tiết tách nền"
                    >
                      {(
                        [
                          { id: 'high', label: 'Chi tiết cao' },
                          { id: 'fast', label: 'Nhanh' },
                        ] as const
                      ).map((mode) => {
                        const active = (editState.background.detailMode ?? 'high') === mode.id;
                        return (
                          <button
                            key={mode.id}
                            type="button"
                            disabled={segmenting}
                            onClick={() => {
                              if (editState.background.maskDataUrl) {
                                handleRunSegmentation(undefined, undefined, mode.id);
                              } else {
                                onChangeEditState(
                                  {
                                    ...editState,
                                    background: {
                                      ...editState.background,
                                      detailMode: mode.id,
                                    },
                                  },
                                  false
                                );
                              }
                            }}
                            className={`min-h-[30px] rounded-md px-2 text-[11px] font-semibold transition whitespace-nowrap ${
                              active
                                ? 'bg-[#009E8F] text-white'
                                : 'text-[#526C72] hover:text-[#152B30] dark:text-[#93B0B5]'
                            }`}
                          >
                            {mode.label}
                          </button>
                        );
                      })}
                    </div>
                  </div>

                  {segmentError && (
                    <div className="rounded-lg bg-[#DC3545]/10 px-2.5 py-1.5 text-xs text-[#DC3545]">
                      {segmentError}
                    </div>
                  )}

                  {/* Color swatches */}
                  <div>
                    <div className="mb-1.5 text-xs font-medium">Màu nền ảnh thẻ</div>
                    <div className="flex flex-wrap items-center gap-1.5">
                      {BACKGROUND_PRESETS.map((bg) => {
                        const selected =
                          editState.background.enabled && editState.background.presetId === bg.id;
                        return (
                          <button
                            key={bg.id}
                            type="button"
                            onClick={() => handleSelectBgPreset(bg.id, bg.color)}
                            className={`flex min-h-[34px] sm:min-h-[38px] items-center gap-1.5 rounded-lg border px-2.5 py-1 text-xs font-medium transition whitespace-nowrap ${
                              selected
                                ? 'border-[#009E8F] bg-[#EBF5F3] text-[#009E8F] dark:border-[#22D7BE] dark:bg-[#172D32] dark:text-[#22D7BE]'
                                : 'border-[#DAE9E7] bg-white dark:border-[#1F393E] dark:bg-[#172D32]'
                            }`}
                          >
                            <span
                              style={{ backgroundColor: bg.color }}
                              className="h-3.5 w-3.5 rounded-full border border-black/15"
                              aria-hidden="true"
                            />
                            <span>{bg.name}</span>
                          </button>
                        );
                      })}

                      <label className="flex min-h-[34px] sm:min-h-[38px] cursor-pointer items-center gap-1.5 rounded-lg border border-[#DAE9E7] px-2.5 py-1 text-xs font-medium whitespace-nowrap dark:border-[#1F393E]">
                        <input
                          type="color"
                          value={editState.background.color}
                          onChange={(e) => handleSelectBgPreset('custom', e.target.value)}
                          className="h-4 w-4 cursor-pointer rounded border-0 bg-transparent p-0"
                        />
                        <span>Màu tùy chỉnh</span>
                      </label>
                    </div>
                  </div>

                  {/* Precision Edge Matting & Halo Removal Controls */}
                  {editState.background.maskDataUrl && (
                    <div className="space-y-3 border-t border-[#DAE9E7] pt-3 dark:border-[#1F393E]">
                      <div className="flex items-center justify-between">
                        <span className="text-xs font-semibold text-[#152B30] dark:text-[#EBF7F5]">
                          Tinh chỉnh viền tóc & khử ám màu
                        </span>
                        <button
                          type="button"
                          onClick={() =>
                            onChangeEditState(
                              {
                                ...editState,
                                background: {
                                  ...editState.background,
                                  featherPx: DEFAULT_BACKGROUND.featherPx,
                                  edgeShiftPx: DEFAULT_BACKGROUND.edgeShiftPx,
                                  edgeCrispness: DEFAULT_BACKGROUND.edgeCrispness,
                                  decontaminate: DEFAULT_BACKGROUND.decontaminate,
                                },
                              },
                              true
                            )
                          }
                          className="text-xs font-medium text-[#009E8F] hover:underline dark:text-[#22D7BE]"
                        >
                          Đặt lại viền
                        </button>
                      </div>

                      <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
                        <label className="block">
                          <div className="mb-1 flex justify-between text-xs font-medium">
                            <span>Độ sắc nét viền</span>
                            <span className="font-mono-num">
                              {editState.background.edgeCrispness ?? 55}%
                            </span>
                          </div>
                          <input
                            type="range"
                            min={0}
                            max={100}
                            step={5}
                            value={editState.background.edgeCrispness ?? 55}
                            onChange={(e) =>
                              onChangeEditState({
                                ...editState,
                                background: {
                                  ...editState.background,
                                  edgeCrispness: Number(e.target.value),
                                },
                              })
                            }
                            className="pb-slider w-full"
                          />
                        </label>

                        <label className="block">
                          <div className="mb-1 flex justify-between text-xs font-medium">
                            <span>Khử viền ám màu</span>
                            <span className="font-mono-num">
                              {editState.background.decontaminate ?? 70}%
                            </span>
                          </div>
                          <input
                            type="range"
                            min={0}
                            max={100}
                            step={5}
                            value={editState.background.decontaminate ?? 70}
                            onChange={(e) =>
                              onChangeEditState({
                                ...editState,
                                background: {
                                  ...editState.background,
                                  decontaminate: Number(e.target.value),
                                },
                              })
                            }
                            className="pb-slider w-full"
                          />
                        </label>

                        <label className="block">
                          <div className="mb-1 flex justify-between text-xs font-medium">
                            <span>Thu / Mở viền</span>
                            <span className="font-mono-num">
                              {(editState.background.edgeShiftPx ?? 0) > 0
                                ? `+${(editState.background.edgeShiftPx ?? 0).toFixed(1)}`
                                : (editState.background.edgeShiftPx ?? 0).toFixed(1)}{' '}
                              px
                            </span>
                          </div>
                          <input
                            type="range"
                            min={-3}
                            max={3}
                            step={0.25}
                            value={editState.background.edgeShiftPx ?? 0}
                            onChange={(e) =>
                              onChangeEditState({
                                ...editState,
                                background: {
                                  ...editState.background,
                                  edgeShiftPx: Number(e.target.value),
                                },
                              })
                            }
                            className="pb-slider w-full"
                          />
                        </label>

                        <label className="block">
                          <div className="mb-1 flex justify-between text-xs font-medium">
                            <span>Làm mềm viền tóc</span>
                            <span className="font-mono-num">
                              {editState.background.featherPx} px
                            </span>
                          </div>
                          <input
                            type="range"
                            min={0}
                            max={8}
                            step={0.5}
                            value={editState.background.featherPx}
                            onChange={(e) =>
                              onChangeEditState({
                                ...editState,
                                background: {
                                  ...editState.background,
                                  featherPx: Number(e.target.value),
                                },
                              })
                            }
                            className="pb-slider w-full"
                          />
                        </label>
                      </div>

                      {/* Mask inspection & soft manual brush */}
                      <div className="space-y-2 border-t border-[#DAE9E7] pt-2.5 dark:border-[#1F393E]">
                        <div className="flex flex-wrap items-center gap-1.5">
                          <button
                            type="button"
                            onClick={() => setBrushActive((p) => !p)}
                            className={`inline-flex min-h-[34px] items-center gap-1.5 rounded-lg px-2.5 text-xs font-semibold whitespace-nowrap ${
                              brushActive
                                ? 'bg-[#009E8F] text-white'
                                : 'border border-[#DAE9E7] dark:border-[#1F393E]'
                            }`}
                          >
                            <Brush className="h-3.5 w-3.5" aria-hidden="true" />
                            <span>
                              {brushActive ? 'Đang bật cọ sửa mask' : 'Chỉnh sửa vùng tách'}
                            </span>
                          </button>

                          <button
                            type="button"
                            onClick={() => setShowMaskOverlay((p) => !p)}
                            className={`inline-flex min-h-[34px] items-center gap-1.5 rounded-lg px-2.5 text-xs font-medium whitespace-nowrap ${
                              showMaskOverlay
                                ? 'border border-[#DC3545]/50 bg-[#DC3545]/10 text-[#DC3545]'
                                : 'border border-[#DAE9E7] dark:border-[#1F393E]'
                            }`}
                          >
                            <Eye className="h-3.5 w-3.5" aria-hidden="true" />
                            <span>{showMaskOverlay ? 'Đang xem vùng tách' : 'Xem vùng tách'}</span>
                          </button>

                          {editState.background.autoMaskDataUrl &&
                            editState.background.method === 'manual' && (
                              <button
                                type="button"
                                onClick={() => {
                                  lastBrushWrittenUrlRef.current = null;
                                  onChangeEditState(
                                    {
                                      ...editState,
                                      background: {
                                        ...editState.background,
                                        maskDataUrl: editState.background.autoMaskDataUrl,
                                        method: 'mediapipe-multiclass',
                                      },
                                    },
                                    true
                                  );
                                }}
                                className="inline-flex min-h-[34px] items-center gap-1 rounded-lg border border-[#DAE9E7] px-2.5 text-xs font-medium text-[#526C72] hover:bg-[#F4FBFA] whitespace-nowrap dark:border-[#1F393E] dark:text-[#93B0B5]"
                              >
                                <RotateCcw className="h-3.5 w-3.5" aria-hidden="true" />
                                <span>Khôi phục vùng tách gốc</span>
                              </button>
                            )}
                        </div>

                        {brushActive && (
                          <div className="space-y-2 rounded-xl border border-[#DAE9E7] bg-[#F4FBFA] p-2.5 dark:border-[#1F393E] dark:bg-[#172D32]">
                            <div className="flex flex-wrap items-center gap-1.5">
                              <button
                                type="button"
                                onClick={() => setBrushMode('keep')}
                                className={`min-h-[32px] rounded-lg px-2.5 text-xs font-semibold whitespace-nowrap ${
                                  brushMode === 'keep'
                                    ? 'bg-[#009E8F] text-white'
                                    : 'border border-[#DAE9E7] bg-white dark:border-[#1F393E] dark:bg-[#112226]'
                                }`}
                              >
                                Giữ lại chủ thể
                              </button>
                              <button
                                type="button"
                                onClick={() => setBrushMode('erase')}
                                className={`inline-flex min-h-[32px] items-center gap-1 rounded-lg px-2.5 text-xs font-semibold whitespace-nowrap ${
                                  brushMode === 'erase'
                                    ? 'bg-[#DC3545] text-white'
                                    : 'border border-[#DAE9E7] bg-white text-[#DC3545] dark:border-[#1F393E] dark:bg-[#112226]'
                                }`}
                              >
                                <Eraser className="h-3.5 w-3.5" aria-hidden="true" />
                                <span>Xóa nền thừa</span>
                              </button>
                            </div>

                            <div className="grid grid-cols-1 gap-2.5 sm:grid-cols-2">
                              <label className="block">
                                <div className="mb-1 flex justify-between text-xs font-medium">
                                  <span>Kích thước cọ</span>
                                  <span className="font-mono-num">{brushSize} px</span>
                                </div>
                                <input
                                  type="range"
                                  min={6}
                                  max={48}
                                  value={brushSize}
                                  onChange={(e) => setBrushSize(Number(e.target.value))}
                                  aria-label="Kích thước cọ"
                                  className="pb-slider w-full"
                                />
                              </label>
                              <label className="block">
                                <div className="mb-1 flex justify-between text-xs font-medium">
                                  <span>Độ mềm đầu cọ</span>
                                  <span className="font-mono-num">{brushSoftness}%</span>
                                </div>
                                <input
                                  type="range"
                                  min={0}
                                  max={100}
                                  step={5}
                                  value={brushSoftness}
                                  onChange={(e) => setBrushSoftness(Number(e.target.value))}
                                  aria-label="Độ mềm đầu cọ"
                                  className="pb-slider w-full"
                                />
                              </label>
                            </div>
                          </div>
                        )}
                      </div>
                    </div>
                  )}
                </div>
              )}

              {/* TAB 3: LIGHTING & COLOR */}
              {activeTab === 'lighting' && (
                <div className="space-y-3">
                  <div className="flex items-center justify-between">
                    <span className="text-xs font-medium text-[#526C72] dark:text-[#93B0B5]">
                      Điều chỉnh trực tiếp trên ảnh gốc
                    </span>
                    <button
                      type="button"
                      onClick={() =>
                        onChangeEditState(
                          { ...editState, lighting: { ...DEFAULT_LIGHTING } },
                          true
                        )
                      }
                      className="inline-flex min-h-[36px] items-center gap-1 rounded-lg px-2.5 text-xs font-semibold text-[#009E8F] hover:bg-[#EBF5F3] dark:text-[#22D7BE]"
                    >
                      <RotateCcw className="h-3.5 w-3.5" aria-hidden="true" />
                      <span>Đặt lại</span>
                    </button>
                  </div>

                  {(
                    [
                      ['brightness', 'Độ sáng', -50, 50],
                      ['contrast', 'Tương phản', -50, 50],
                      ['exposure', 'Phơi sáng', -50, 50],
                      ['saturation', 'Độ bão hòa màu', -50, 50],
                      ['temperature', 'Nhiệt độ màu (Ấm/Lạnh)', -50, 50],
                      ['highlights', 'Vùng sáng (Highlights)', -50, 50],
                      ['shadows', 'Vùng tối (Shadows)', -50, 50],
                      ['sharpness', 'Độ nét (Sharpness)', 0, 100],
                    ] as Array<[keyof LightingAdjustments, string, number, number]>
                  ).map(([key, label, min, max]) => (
                    <label key={key} className="block">
                      <div className="mb-1 flex justify-between text-xs font-medium">
                        <span>{label}</span>
                        <span className="font-mono-num">{editState.lighting[key]}</span>
                      </div>
                      <input
                        type="range"
                        min={min}
                        max={max}
                        step={1}
                        value={editState.lighting[key]}
                        onChange={(e) => handleLightingChange(key, Number(e.target.value))}
                        className="pb-slider w-full"
                      />
                    </label>
                  ))}
                </div>
              )}

              {/* TAB 4: NATURAL BEAUTY (SKIN, LIPS, EYEBROWS) */}
              {activeTab === 'beauty' && (() => {
                const skinIntensity = editState.beauty.intensity ?? 0;
                const lipColor = editState.beauty.lipColor ?? 0;
                const lipTone: LipToneId = editState.beauty.lipTone ?? 'natural-rose';
                const eyebrowColor = editState.beauty.eyebrowColor ?? 0;
                const eyebrowTone: EyebrowToneId = editState.beauty.eyebrowTone ?? 'natural-black';
                const hasBeautyChanges = skinIntensity > 0 || lipColor > 0 || eyebrowColor > 0;

                return (
                  <div className="space-y-3.5">
                    <div className="flex items-center justify-between">
                      <span className="text-xs font-medium text-[#526C72] dark:text-[#93B0B5]">
                        Chỉnh nhẹ khuôn mặt tự nhiên
                      </span>
                      <button
                        type="button"
                        disabled={!hasBeautyChanges}
                        onClick={() =>
                          onChangeEditState(
                            { ...editState, beauty: { ...DEFAULT_BEAUTY } },
                            true
                          )
                        }
                        className="inline-flex min-h-[32px] items-center gap-1 rounded-lg px-2 text-xs font-semibold text-[#009E8F] transition hover:bg-[#EBF5F3] disabled:cursor-not-allowed disabled:opacity-45 dark:text-[#22D7BE]"
                      >
                        <RotateCcw className="h-3.5 w-3.5" aria-hidden="true" />
                        <span>Đặt lại</span>
                      </button>
                    </div>

                    {/* 1. Skin Smoothing */}
                    <div className="rounded-xl border border-[#DCECE9] bg-[#F8FCFB] p-3 dark:border-[#1E3B40] dark:bg-[#14272B]">
                      <label className="block">
                        <div className="mb-1.5 flex justify-between text-xs font-semibold">
                          <span>Làm mịn da tự nhiên</span>
                          <span className="font-mono-num text-[#009E8F] dark:text-[#22D7BE]">
                            {skinIntensity}%
                          </span>
                        </div>
                        <input
                          type="range"
                          min={0}
                          max={100}
                          step={2}
                          value={skinIntensity}
                          data-testid="beauty-skin-slider"
                          onChange={(e) =>
                            onChangeEditState(
                              {
                                ...editState,
                                beauty: {
                                  ...editState.beauty,
                                  intensity: Number(e.target.value),
                                },
                              },
                              true
                            )
                          }
                          className="pb-slider w-full"
                        />
                      </label>
                    </div>

                    {/* 2. Lip Color */}
                    <div className="space-y-2 rounded-xl border border-[#DCECE9] bg-[#F8FCFB] p-3 dark:border-[#1E3B40] dark:bg-[#14272B]">
                      <label className="block">
                        <div className="mb-1.5 flex justify-between text-xs font-semibold">
                          <span>Màu môi</span>
                          <span className="font-mono-num text-[#009E8F] dark:text-[#22D7BE]">
                            {lipColor}%
                          </span>
                        </div>
                        <input
                          type="range"
                          min={0}
                          max={100}
                          step={2}
                          value={lipColor}
                          data-testid="beauty-lip-slider"
                          aria-label="Màu môi"
                          onChange={(e) =>
                            onChangeEditState(
                              {
                                ...editState,
                                beauty: {
                                  ...editState.beauty,
                                  lipColor: Number(e.target.value),
                                },
                              },
                              true
                            )
                          }
                          className="pb-slider w-full"
                        />
                      </label>
                      <div
                        role="group"
                        aria-label="Chọn tông màu môi"
                        className="grid grid-cols-3 gap-1.5"
                      >
                        {LIP_TONE_PRESETS.map((preset) => {
                          const active = lipTone === preset.id;
                          return (
                            <button
                              key={preset.id}
                              type="button"
                              aria-pressed={active}
                              data-testid={`lip-tone-${preset.id}`}
                              onClick={() =>
                                onChangeEditState(
                                  {
                                    ...editState,
                                    beauty: {
                                      ...editState.beauty,
                                      lipTone: preset.id,
                                      lipColor: lipColor === 0 ? 40 : lipColor,
                                    },
                                  },
                                  true
                                )
                              }
                              className={`flex min-h-[30px] items-center justify-center gap-1 rounded-lg border px-1.5 text-[11px] font-medium transition ${
                                active
                                  ? 'border-[#009E8F] bg-[#EBF5F3] text-[#0D3C3A] dark:border-[#22D7BE] dark:bg-[#17363A] dark:text-[#EBF7F5]'
                                  : 'border-[#DCECE9] bg-white text-[#526C72] hover:border-[#009E8F]/50 dark:border-[#244349] dark:bg-[#102024] dark:text-[#93B0B5]'
                              }`}
                            >
                              <span
                                className="h-3 w-3 shrink-0 rounded-full border border-black/15"
                                style={{ backgroundColor: preset.swatch }}
                                aria-hidden="true"
                              />
                              <span className="truncate">{preset.name}</span>
                            </button>
                          );
                        })}
                      </div>
                    </div>

                    {/* 3. Eyebrow Color */}
                    <div className="space-y-2 rounded-xl border border-[#DCECE9] bg-[#F8FCFB] p-3 dark:border-[#1E3B40] dark:bg-[#14272B]">
                      <label className="block">
                        <div className="mb-1.5 flex justify-between text-xs font-semibold">
                          <span>Màu chân mày</span>
                          <span className="font-mono-num text-[#009E8F] dark:text-[#22D7BE]">
                            {eyebrowColor}%
                          </span>
                        </div>
                        <input
                          type="range"
                          min={0}
                          max={100}
                          step={2}
                          value={eyebrowColor}
                          data-testid="beauty-eyebrow-slider"
                          aria-label="Màu chân mày"
                          onChange={(e) =>
                            onChangeEditState(
                              {
                                ...editState,
                                beauty: {
                                  ...editState.beauty,
                                  eyebrowColor: Number(e.target.value),
                                },
                              },
                              true
                            )
                          }
                          className="pb-slider w-full"
                        />
                      </label>
                      <div
                        role="group"
                        aria-label="Chọn tông màu chân mày"
                        className="grid grid-cols-3 gap-1.5"
                      >
                        {EYEBROW_TONE_PRESETS.map((preset) => {
                          const active = eyebrowTone === preset.id;
                          return (
                            <button
                              key={preset.id}
                              type="button"
                              aria-pressed={active}
                              data-testid={`eyebrow-tone-${preset.id}`}
                              onClick={() =>
                                onChangeEditState(
                                  {
                                    ...editState,
                                    beauty: {
                                      ...editState.beauty,
                                      eyebrowTone: preset.id,
                                      eyebrowColor: eyebrowColor === 0 ? 40 : eyebrowColor,
                                    },
                                  },
                                  true
                                )
                              }
                              className={`flex min-h-[30px] items-center justify-center gap-1 rounded-lg border px-1.5 text-[11px] font-medium transition ${
                                active
                                  ? 'border-[#009E8F] bg-[#EBF5F3] text-[#0D3C3A] dark:border-[#22D7BE] dark:bg-[#17363A] dark:text-[#EBF7F5]'
                                  : 'border-[#DCECE9] bg-white text-[#526C72] hover:border-[#009E8F]/50 dark:border-[#244349] dark:bg-[#102024] dark:text-[#93B0B5]'
                              }`}
                            >
                              <span
                                className="h-3 w-3 shrink-0 rounded-full border border-black/15"
                                style={{ backgroundColor: preset.swatch }}
                                aria-hidden="true"
                              />
                              <span className="truncate">{preset.name}</span>
                            </button>
                          );
                        })}
                      </div>
                    </div>

                    <p className="rounded-xl bg-[#F4FBFA] p-2.5 text-[11px] leading-relaxed text-[#526C72] dark:bg-[#172D32] dark:text-[#93B0B5]">
                      Tự động nhận diện vùng môi và chân mày, giữ nguyên độ bóng môi, sợi mày và đường nét tự nhiên chuẩn ảnh thẻ.
                    </p>
                  </div>
                );
              })()}

              {/* TAB 5: OUTFIT OVERLAY (NAM/NỮ) + OPTIONAL AI OUTFIT */}
              {activeTab === 'outfit' && (() => {
                const activeGender: OutfitGender = editState.outfit.gender ?? 'male';
                const genderOutfits = getOutfitOverlaysByGender(activeGender);
                const overlayTransform = editState.outfit.overlayTransform ?? DEFAULT_OUTFIT_OVERLAY_TRANSFORM;
                const overlayOn =
                  !editState.useAiOutfitResult &&
                  editState.outfit.overlayEnabled &&
                  Boolean(editState.outfit.overlayPresetId);

                return (
                  <div className="space-y-4">
                    {/* Gender Switcher + Clear Overlay */}
                    <div className="flex flex-wrap items-center justify-between gap-1.5">
                      <div
                        role="group"
                        aria-label="Chọn nhóm trang phục nam hoặc nữ"
                        className="inline-flex rounded-lg bg-[#F4FBFA] p-0.5 dark:bg-[#172D32]"
                      >
                        {(
                          [
                            ['male', 'Trang phục Nam'],
                            ['female', 'Trang phục Nữ'],
                          ] as Array<[OutfitGender, string]>
                        ).map(([g, label]) => (
                          <button
                            key={g}
                            type="button"
                            aria-pressed={activeGender === g}
                            onClick={() =>
                              onChangeEditState(
                                {
                                  ...editState,
                                  outfit: {
                                    ...editState.outfit,
                                    gender: g,
                                  },
                                },
                                false
                              )
                            }
                            className={`min-h-[32px] rounded-md px-3 text-xs font-semibold transition whitespace-nowrap ${
                              activeGender === g
                                ? 'bg-[#009E8F] text-white shadow-xs'
                                : 'text-[#526C72] hover:text-[#152B30] dark:text-[#93B0B5] dark:hover:text-[#EBF7F5]'
                            }`}
                          >
                            {label}
                          </button>
                        ))}
                      </div>

                      {overlayOn && (
                        <button
                          type="button"
                          onClick={() =>
                            onChangeEditState(
                              {
                                ...editState,
                                outfit: {
                                  ...editState.outfit,
                                  overlayEnabled: false,
                                  overlayPresetId: null,
                                },
                              },
                              true
                            )
                          }
                          className="inline-flex min-h-[32px] items-center gap-1 rounded-lg border border-[#DC3545]/40 px-2.5 text-xs font-semibold text-[#DC3545] hover:bg-[#DC3545]/10 whitespace-nowrap"
                        >
                          <X className="h-3.5 w-3.5" aria-hidden="true" />
                          <span>Bỏ lớp áo</span>
                        </button>
                      )}
                    </div>

                    {/* Non-AI Direct Real Photographic Garment Overlay Presets */}
                    <div>
                      <div className="mb-1.5 flex items-center justify-between text-xs">
                        <span className="font-semibold">
                          Thư viện trang phục thực tế ({activeGender === 'male' ? 'Nam' : 'Nữ'})
                        </span>
                        <span className="text-[11px] text-[#009E8F] dark:text-[#22D7BE]">
                          Ảnh thật · Kéo sửa được
                        </span>
                      </div>

                      <div className="grid grid-cols-2 gap-1.5">
                        {genderOutfits.map((item) => {
                          const selected =
                            overlayOn && editState.outfit.overlayPresetId === item.id;
                          const thumbUrl = getOutfitOverlayDataUrl(item.id);
                          return (
                            <button
                              key={item.id}
                              type="button"
                              aria-pressed={selected}
                              onClick={() =>
                                onChangeEditState(
                                  {
                                    ...editState,
                                    useAiOutfitResult: false,
                                    outfit: {
                                      ...editState.outfit,
                                      gender: item.gender,
                                      presetId: item.id,
                                      overlayEnabled: true,
                                      overlayPresetId: item.id,
                                      overlayTransform: editState.outfit.overlayEnabled
                                        ? overlayTransform
                                        : { ...DEFAULT_OUTFIT_OVERLAY_TRANSFORM },
                                    },
                                  },
                                  true
                                )
                              }
                              className={`flex min-h-[48px] items-center gap-2 rounded-lg border p-1.5 text-left transition ${
                                selected
                                  ? 'border-[#009E8F] bg-[#EBF5F3] dark:border-[#22D7BE] dark:bg-[#172D32]'
                                  : 'border-[#DAE9E7] hover:border-[#009E8F]/50 dark:border-[#1F393E]'
                              }`}
                            >
                              {thumbUrl && (
                                <span className="flex h-9 w-10 shrink-0 items-end justify-center overflow-hidden rounded-md border border-[#DAE9E7] bg-[#F4FBFA] px-0.5 pt-0.5 dark:border-[#2A4A50] dark:bg-[#0A1619]">
                                  <img
                                    src={thumbUrl}
                                    alt={item.name}
                                    loading="lazy"
                                    className="h-full w-full object-contain object-bottom"
                                  />
                                </span>
                              )}
                              <span className="min-w-0">
                                <span className="block truncate text-xs font-semibold">
                                  {item.name}
                                </span>
                                <span className="block line-clamp-1 text-[10.5px] text-[#526C72] dark:text-[#93B0B5]">
                                  {item.description}
                                </span>
                              </span>
                            </button>
                          );
                        })}
                      </div>
                    </div>

                    {/* Fine-tune Overlay Position, Size, Shoulder Width & Tilt */}
                    {overlayOn && (
                      <div
                        data-testid="outfit-adjust-controls"
                        className="space-y-2.5 rounded-xl border border-[#009E8F]/30 bg-[#F4FBFA] p-2.5 dark:border-[#22D7BE]/30 dark:bg-[#172D32]"
                      >
                        <div className="flex items-center justify-between gap-2">
                          <span className="text-xs font-semibold text-[#152B30] dark:text-[#EBF7F5]">
                            Căn chỉnh lớp trang phục
                          </span>
                          <button
                            type="button"
                            onClick={() =>
                              updateOutfitTransform(
                                { ...DEFAULT_OUTFIT_OVERLAY_TRANSFORM },
                                true
                              )
                            }
                            className="inline-flex min-h-[32px] items-center gap-1 rounded-lg px-2 text-[11px] font-semibold text-[#009E8F] hover:bg-white/70 dark:text-[#22D7BE] dark:hover:bg-[#112226]"
                          >
                            <RotateCcw className="h-3 w-3" aria-hidden="true" />
                            <span>Đặt lại vị trí</span>
                          </button>
                        </div>

                        <p className="text-[11px] text-[#526C72] dark:text-[#93B0B5]">
                          Chạm và kéo trực tiếp trên ảnh để di chuyển, kéo 4 chấm góc để phóng to/thu nhỏ hoặc kéo 2 cạnh bên để chỉnh độ rộng vai.
                        </p>

                        <div className="grid grid-cols-1 gap-2.5 sm:grid-cols-2">
                          <label className="block">
                            <div className="mb-1 flex justify-between text-[11px] font-medium">
                              <span>Cỡ trang phục</span>
                              <span
                                data-testid="outfit-scale-value"
                                className="font-mono-num font-semibold"
                              >
                                {Math.round(overlayTransform.scale * 100)}%
                              </span>
                            </div>
                            <input
                              type="range"
                              min={0.6}
                              max={1.6}
                              step={0.02}
                              value={overlayTransform.scale}
                              onChange={(e) =>
                                updateOutfitTransform({ scale: Number(e.target.value) }, true)
                              }
                              className="pb-slider w-full"
                            />
                          </label>

                          <label className="block">
                            <div className="mb-1 flex justify-between text-[11px] font-medium">
                              <span>Độ rộng vai</span>
                              <span className="font-mono-num font-semibold">
                                {Math.round(overlayTransform.widthScale * 100)}%
                              </span>
                            </div>
                            <input
                              type="range"
                              min={0.75}
                              max={1.35}
                              step={0.02}
                              value={overlayTransform.widthScale}
                              onChange={(e) =>
                                updateOutfitTransform({ widthScale: Number(e.target.value) }, true)
                              }
                              className="pb-slider w-full"
                            />
                          </label>

                          <label className="block">
                            <div className="mb-1 flex justify-between text-[11px] font-medium">
                              <span>Vị trí cao / thấp</span>
                              <span
                                data-testid="outfit-offset-y-value"
                                className="font-mono-num font-semibold"
                              >
                                {Math.round(overlayTransform.offsetY * 100)}%
                              </span>
                            </div>
                            <input
                              type="range"
                              min={-0.35}
                              max={0.35}
                              step={0.01}
                              value={overlayTransform.offsetY}
                              onChange={(e) =>
                                updateOutfitTransform({ offsetY: Number(e.target.value) }, true)
                              }
                              className="pb-slider w-full"
                            />
                          </label>

                          <label className="block">
                            <div className="mb-1 flex justify-between text-[11px] font-medium">
                              <span>Dịch trái / phải</span>
                              <span className="font-mono-num font-semibold">
                                {Math.round(overlayTransform.offsetX * 100)}%
                              </span>
                            </div>
                            <input
                              type="range"
                              min={-0.45}
                              max={0.45}
                              step={0.01}
                              value={overlayTransform.offsetX}
                              onChange={(e) =>
                                updateOutfitTransform({ offsetX: Number(e.target.value) }, true)
                              }
                              className="pb-slider w-full"
                            />
                          </label>

                          <label className="block sm:col-span-2">
                            <div className="mb-1 flex justify-between text-[11px] font-medium">
                              <span>Nghiêng vai (Xoay)</span>
                              <span className="font-mono-num font-semibold">
                                {overlayTransform.rotationDeg}°
                              </span>
                            </div>
                            <input
                              type="range"
                              min={-15}
                              max={15}
                              step={0.5}
                              value={overlayTransform.rotationDeg}
                              onChange={(e) =>
                                updateOutfitTransform(
                                  { rotationDeg: Number(e.target.value) },
                                  true
                                )
                              }
                              className="pb-slider w-full"
                            />
                          </label>
                        </div>
                      </div>
                    )}

                    {/* Optional Gemini AI Outfit Section */}
                    <div className="space-y-3 border-t border-[#DAE9E7] pt-3.5 dark:border-[#1F393E]">
                      <div className="flex items-center justify-between gap-2">
                        <span className="text-xs font-semibold">
                          Thay trang phục bằng AI (Tùy chọn)
                        </span>
                        <span className="text-[11px] text-[#526C72] dark:text-[#93B0B5]">
                          {aiAvailable ? 'Đã sẵn sàng' : 'Cần API key'}
                        </span>
                      </div>

                      {aiAvailable === false && (
                        <div
                          role="status"
                          className="flex items-start gap-2 rounded-xl border border-amber-400/50 bg-amber-50 p-2.5 text-[11px] leading-relaxed text-amber-950 dark:border-amber-600/50 dark:bg-amber-950/50 dark:text-amber-200"
                        >
                          <AlertCircle className="mt-0.5 h-3.5 w-3.5 shrink-0" aria-hidden="true" />
                          <span>
                            Chế độ AI tạo ảnh yêu cầu khóa Gemini API trên máy chủ. Bạn vẫn có thể dùng ngay toàn bộ lớp trang phục Nam/Nữ phía trên mà không cần AI.
                          </span>
                        </div>
                      )}

                      <label className="block">
                        <span className="mb-1 block text-[11px] font-medium text-[#526C72] dark:text-[#93B0B5]">
                          Mô tả trang phục tùy chọn cho AI (nếu muốn khác mẫu trên)
                        </span>
                        <input
                          type="text"
                          value={editState.outfit.customPrompt}
                          onChange={(e) =>
                            onChangeEditState(
                              {
                                ...editState,
                                outfit: {
                                  ...editState.outfit,
                                  presetId: e.target.value.trim() ? 'custom' : editState.outfit.presetId,
                                  customPrompt: e.target.value,
                                },
                              },
                              false
                            )
                          }
                          placeholder="Ví dụ: Áo sơ mi xanh nhạt cổ đức..."
                          className="h-8 sm:h-9 w-full rounded-lg border border-[#DAE9E7] bg-white px-2.5 text-xs dark:border-[#1F393E] dark:bg-[#0A1619]"
                        />
                      </label>

                      {aiError && (
                        <div
                          role="alert"
                          className="rounded-lg border border-[#DC3545]/40 bg-[#DC3545]/10 p-2 text-xs text-[#DC3545]"
                        >
                          {aiError}
                        </div>
                      )}

                      <div className="flex flex-wrap items-center gap-1.5">
                        {aiLoading ? (
                          <button
                            type="button"
                            onClick={cancelAiOutfit}
                            className="min-h-[34px] sm:min-h-[38px] rounded-lg border border-[#DC3545] px-3 text-xs font-semibold text-[#DC3545] whitespace-nowrap"
                          >
                            Hủy xử lý AI
                          </button>
                        ) : (
                          <button
                            type="button"
                            onClick={handleRunAiOutfit}
                            disabled={aiAvailable === false}
                            className="inline-flex min-h-[34px] sm:min-h-[38px] items-center gap-1.5 rounded-lg bg-[#152B30] px-3 text-xs font-semibold text-white hover:opacity-90 disabled:opacity-45 whitespace-nowrap dark:bg-[#172D32]"
                          >
                            <Shirt className="h-3.5 w-3.5" aria-hidden="true" />
                            <span>
                              {editState.outfit.appliedImageDataUrl
                                ? 'Tạo lại với AI'
                                : 'Gửi ảnh thay trang phục AI'}
                            </span>
                          </button>
                        )}

                        {editState.outfit.appliedImageDataUrl && (
                          <button
                            type="button"
                            onClick={() =>
                              onChangeEditState(
                                {
                                  ...editState,
                                  useAiOutfitResult: !editState.useAiOutfitResult,
                                },
                                true
                              )
                            }
                            className="min-h-[34px] sm:min-h-[38px] rounded-lg border border-[#DAE9E7] px-2.5 text-xs font-medium whitespace-nowrap dark:border-[#1F393E]"
                          >
                            {editState.useAiOutfitResult ? 'Dùng trang phục gốc' : 'Áp dụng ảnh AI'}
                          </button>
                        )}
                      </div>
                    </div>
                  </div>
                );
              })()}
            </div>
          )}

          {/* Primary Bottom CTA */}
          <div className="border-t border-[#DAE9E7] p-2 sm:p-3 dark:border-[#1F393E] pb-safe">
            <button
              type="button"
              onClick={onNext}
              className="flex min-h-[40px] sm:min-h-[44px] w-full items-center justify-center gap-1.5 rounded-xl bg-[#009E8F] px-4 text-xs sm:text-sm font-semibold text-white shadow-sm transition hover:bg-[#008679] active:scale-[0.98] whitespace-nowrap"
            >
              <span>Tiếp tục · Chọn kích thước ảnh</span>
              <ArrowRight className="h-4 w-4" aria-hidden="true" />
            </button>
          </div>
        </section>
      </div>
    </div>
  );
};
