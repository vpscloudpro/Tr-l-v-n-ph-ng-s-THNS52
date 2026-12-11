import React, { useEffect, useMemo, useRef, useState } from 'react';
import JSZip from 'jszip';
import {
  AlertCircle,
  AlertTriangle,
  CheckCircle2,
  ChevronLeft,
  ChevronRight,
  Crop,
  Download,
  FileDown,
  ImagePlus,
  Minus,
  Plus,
  Printer,
  RotateCcw,
  RotateCw,
  SlidersHorizontal,
  Sparkles,
  Sun,
  Trash2,
  Upload,
} from 'lucide-react';
import { BatchPhotoSheetPreview } from './BatchPhotoSheetPreview';
import { PhotoCropAlignModal } from './PhotoCropAlignModal';
import { EYEBROW_TONE_PRESETS, LIP_TONE_PRESETS } from '../../lib/constants';
import {
  assessPhotoSlotAspectMismatch,
  calculateBatchPhotoPrintLayout,
  cloneBatchEnhance,
  computeBatchSlotCapacity,
  computeEffectivePhotoRotationDeg,
  createDemoPhotoBatch,
  DEFAULT_BATCH_ENHANCE,
  DEFAULT_BATCH_PHOTO_PRINT_OPTIONS,
  generateBatchPhotoPrintPdfBytes,
  getEffectivePhotoEnhance,
  getPhotoPrintPaper,
  getPhotoPrintSize,
  hasActiveEnhance,
  hasCustomCrop,
  normalizeQuarterRotation,
  PHOTO_PRINT_PAPER_ORDER,
  PHOTO_PRINT_PAPERS,
  PHOTO_PRINT_SIZES,
  recommendMarginForPaperAndSize,
  renderBatchPhotoPrintPageCanvas,
  renderSlotWindowCanvas,
  serializeBatchCropKey,
  serializeBatchEnhanceKey,
  type AspectMismatchAssessment,
  type BatchPhotoCropState,
  type BatchPhotoEnhanceSettings,
  type BatchPhotoFrameStyle,
  type BatchPhotoPaperId,
  type BatchPhotoPrintLayoutResult,
  type BatchPhotoPrintOptions,
  type BatchPhotoSizeId,
  type BatchPrintPhotoItem,
  type PreparedSlotVisual,
  type QuarterRotationDeg,
} from '../../lib/office/photoPrintBatch';
import {
  applyDynamicPrintPageRule,
  SystemPrintAdapter,
} from '../../services/print/systemPrintAdapter';
import type {
  BeautySettings,
  LightingAdjustments,
  PrintCalibrationSettings,
} from '../../types/photobooth';

export interface BatchPhotoPrintSheetState {
  items: BatchPrintPhotoItem[];
  options: BatchPhotoPrintOptions;
  layoutResult: BatchPhotoPrintLayoutResult;
  enhancedDataUrls?: Record<string, string>;
  preparedSlotVisuals?: Record<string, PreparedSlotVisual>;
}

interface PhotoPrintScreenProps {
  calibration: PrintCalibrationSettings;
  onOpenCalibration?: () => void;
  onPrintSheetStateChange?: (state: BatchPhotoPrintSheetState | null) => void;
}

const LIGHTING_PRESETS: Array<{
  id: string;
  label: string;
  lighting: Partial<LightingAdjustments>;
}> = [
  { id: 'orig', label: 'Ảnh gốc', lighting: {} },
  {
    id: 'bright',
    label: 'Sáng trong',
    lighting: { brightness: 14, contrast: 8, shadows: 14, sharpness: 10 },
  },
  {
    id: 'warm',
    label: 'Ấm áp',
    lighting: { brightness: 6, temperature: 16, saturation: 10, contrast: 6 },
  },
  {
    id: 'vivid',
    label: 'Rực nét',
    lighting: { contrast: 16, saturation: 18, sharpness: 20 },
  },
];

const LIGHTING_SLIDERS: Array<{
  key: keyof LightingAdjustments;
  label: string;
  min: number;
  max: number;
}> = [
  { key: 'brightness', label: 'Độ sáng', min: -50, max: 50 },
  { key: 'contrast', label: 'Tương phản', min: -50, max: 50 },
  { key: 'exposure', label: 'Phơi sáng', min: -40, max: 40 },
  { key: 'saturation', label: 'Độ rực màu', min: -50, max: 50 },
  { key: 'temperature', label: 'Nhiệt độ màu', min: -40, max: 40 },
  { key: 'shadows', label: 'Vùng tối', min: -40, max: 40 },
  { key: 'highlights', label: 'Vùng sáng', min: -40, max: 40 },
  { key: 'sharpness', label: 'Độ nét', min: 0, max: 60 },
];

const FRAME_STYLE_OPTIONS: Array<{
  id: BatchPhotoFrameStyle;
  label: string;
  innerBorderMm: number;
}> = [
  { id: 'none', label: 'Không', innerBorderMm: 0 },
  { id: 'border-2', label: '2mm', innerBorderMm: 2 },
  { id: 'border-4', label: '4mm', innerBorderMm: 4 },
  { id: 'pola', label: 'Pola', innerBorderMm: 0 },
];

function readImageFile(file: File): Promise<BatchPrintPhotoItem> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onerror = () => reject(new Error(`Không thể đọc tệp ${file.name}`));
    reader.onload = () => {
      const dataUrl = String(reader.result ?? '');
      const img = new Image();
      img.onload = () => {
        resolve({
          id: `photo-${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
          name: file.name,
          dataUrl,
          width: img.naturalWidth || 1000,
          height: img.naturalHeight || 1000,
          copies: 1,
          rotationDeg: 0,
          fileSize: file.size,
        });
      };
      img.onerror = () => reject(new Error(`Tệp ${file.name} không phải ảnh hợp lệ.`));
      img.src = dataUrl;
    };
    reader.readAsDataURL(file);
  });
}

function triggerDownloadBlob(blob: Blob, fileName: string): void {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 4000);
}

export const PhotoPrintScreen: React.FC<PhotoPrintScreenProps> = ({
  calibration,
  onOpenCalibration,
  onPrintSheetStateChange,
}) => {
  const [items, setItems] = useState<BatchPrintPhotoItem[]>([]);
  const [options, setOptions] = useState<BatchPhotoPrintOptions>(DEFAULT_BATCH_PHOTO_PRINT_OPTIONS);
  const [marginBeforeAutoBorderless, setMarginBeforeAutoBorderless] = useState<number | null>(null);
  const [activePageIndex, setActivePageIndex] = useState<number>(0);

  // Lighting & Beauty state (supports Global "Toàn bộ" OR Per-photo "Từng ảnh")
  const [globalEnhance, setGlobalEnhance] = useState<BatchPhotoEnhanceSettings>(() =>
    cloneBatchEnhance()
  );
  const [enhanceScope, setEnhanceScope] = useState<'all' | 'single'>('all');
  const [selectedPhotoId, setSelectedPhotoId] = useState<string | null>(null);
  const [enhanceTab, setEnhanceTab] = useState<'lighting' | 'beauty'>('lighting');
  const [preparedSlotVisuals, setPreparedSlotVisuals] = useState<
    Record<string, PreparedSlotVisual>
  >({});
  const slotRenderCacheRef = useRef<Map<string, PreparedSlotVisual>>(new Map());
  const [cropModalPhotoId, setCropModalPhotoId] = useState<string | null>(null);

  const [isDragging, setIsDragging] = useState<boolean>(false);
  const [isImporting, setIsImporting] = useState<boolean>(false);
  const [isExportingPdf, setIsExportingPdf] = useState<boolean>(false);
  const [isExportingImages, setIsExportingImages] = useState<boolean>(false);
  const [statusMessage, setStatusMessage] = useState<{
    tone: 'info' | 'success' | 'error';
    text: string;
  } | null>(null);

  const fileInputRef = useRef<HTMLInputElement>(null);
  const systemPrintAdapter = useMemo(() => new SystemPrintAdapter(), []);

  // Ensure selectedPhotoId stays valid when items change
  useEffect(() => {
    if (items.length === 0) {
      setSelectedPhotoId(null);
      setCropModalPhotoId(null);
      if (enhanceScope === 'single') setEnhanceScope('all');
      return;
    }
    if (!selectedPhotoId || !items.some((item) => item.id === selectedPhotoId)) {
      setSelectedPhotoId(items[0].id);
    }
    if (cropModalPhotoId && !items.some((item) => item.id === cropModalPhotoId)) {
      setCropModalPhotoId(null);
    }
  }, [items, selectedPhotoId, enhanceScope, cropModalPhotoId]);

  const selectedPhoto = useMemo(
    () => items.find((item) => item.id === selectedPhotoId) ?? items[0] ?? null,
    [items, selectedPhotoId]
  );

  const activeEnhance: BatchPhotoEnhanceSettings = useMemo(() => {
    if (enhanceScope === 'single' && selectedPhoto) {
      return getEffectivePhotoEnhance(selectedPhoto, globalEnhance);
    }
    return globalEnhance;
  }, [enhanceScope, selectedPhoto, globalEnhance]);

  const layoutResult = useMemo(
    () => calculateBatchPhotoPrintLayout(items, options, calibration),
    [items, options, calibration]
  );

  const mismatchByPhotoId = useMemo(() => {
    const map: Record<string, AspectMismatchAssessment> = {};
    const slotW = layoutResult.slotWidthMm || getPhotoPrintSize(options.sizeId).widthMm;
    const slotH = layoutResult.slotHeightMm || getPhotoPrintSize(options.sizeId).heightMm;
    for (const item of items) {
      map[item.id] = assessPhotoSlotAspectMismatch({
        photoWidth: item.width,
        photoHeight: item.height,
        userRotationDeg: item.rotationDeg,
        slotWidthMm: slotW,
        slotHeightMm: slotH,
        frameStyle: options.frameStyle,
        innerBorderMm: options.innerBorderMm,
        autoMatchPhotoOrientation: options.autoMatchPhotoOrientation,
      });
    }
    return map;
  }, [
    items,
    layoutResult.slotWidthMm,
    layoutResult.slotHeightMm,
    options.sizeId,
    options.frameStyle,
    options.innerBorderMm,
    options.autoMatchPhotoOrientation,
  ]);

  const mismatchedPhotoIds = useMemo(
    () => items.filter((item) => mismatchByPhotoId[item.id]?.isMismatch).map((item) => item.id),
    [items, mismatchByPhotoId]
  );

  const uncroppedMismatchedPhotoIds = useMemo(
    () =>
      mismatchedPhotoIds.filter((id) => {
        const found = items.find((item) => item.id === id);
        return !hasCustomCrop(found?.crop);
      }),
    [mismatchedPhotoIds, items]
  );

  const autoExtraRotByPhotoId = useMemo(() => {
    const map: Record<string, QuarterRotationDeg> = {};
    const slotW = layoutResult.slotWidthMm || getPhotoPrintSize(options.sizeId).widthMm;
    const slotH = layoutResult.slotHeightMm || getPhotoPrintSize(options.sizeId).heightMm;
    for (const item of items) {
      const effectiveRot = computeEffectivePhotoRotationDeg({
        photoWidth: item.width,
        photoHeight: item.height,
        userRotationDeg: item.rotationDeg,
        slotWidthMm: slotW,
        slotHeightMm: slotH,
        autoMatchPhotoOrientation: options.autoMatchPhotoOrientation,
      });
      map[item.id] = normalizeQuarterRotation(effectiveRot - item.rotationDeg);
    }
    return map;
  }, [
    items,
    layoutResult.slotWidthMm,
    layoutResult.slotHeightMm,
    options.sizeId,
    options.autoMatchPhotoOrientation,
  ]);

  // Debounced unified preview rendering (manual crop + PhotoBooth lighting & beauty)
  useEffect(() => {
    if (items.length === 0) {
      setPreparedSlotVisuals({});
      return;
    }

    let cancelled = false;
    const timer = window.setTimeout(async () => {
      const nextMap: Record<string, PreparedSlotVisual> = {};
      const previewMaxSide = items.length > 12 ? 360 : 480;
      const slotW = layoutResult.slotWidthMm || getPhotoPrintSize(options.sizeId).widthMm;
      const slotH = layoutResult.slotHeightMm || getPhotoPrintSize(options.sizeId).heightMm;

      for (const item of items) {
        const eff = getEffectivePhotoEnhance(item, globalEnhance);
        const needsBaked = hasActiveEnhance(eff) || hasCustomCrop(item.crop);
        if (!needsBaked) continue;

        const effectiveRot = computeEffectivePhotoRotationDeg({
          photoWidth: item.width,
          photoHeight: item.height,
          userRotationDeg: item.rotationDeg,
          slotWidthMm: slotW,
          slotHeightMm: slotH,
          autoMatchPhotoOrientation: options.autoMatchPhotoOrientation,
        });

        const cacheKey = [
          item.id,
          `${slotW}x${slotH}`,
          `r${item.rotationDeg}`,
          `e${effectiveRot}`,
          options.fitMode,
          options.frameStyle,
          options.innerBorderMm,
          serializeBatchEnhanceKey(eff),
          serializeBatchCropKey(item.crop),
          previewMaxSide,
        ].join('|');

        const cached = slotRenderCacheRef.current.get(cacheKey);
        if (cached) {
          nextMap[item.id] = cached;
          continue;
        }
        try {
          const canvas = await renderSlotWindowCanvas({
            photo: item,
            enhance: eff,
            slotWidthMm: slotW,
            slotHeightMm: slotH,
            effectiveRotationDeg: effectiveRot,
            fitMode: options.fitMode,
            frameStyle: options.frameStyle,
            innerBorderMm: options.innerBorderMm,
            targetMaxSidePx: previewMaxSide,
          });
          if (cancelled) return;
          const visual: PreparedSlotVisual = {
            dataUrl: canvas.toDataURL('image/jpeg', 0.9),
            bakedSlotTransform: true,
          };
          if (slotRenderCacheRef.current.size > 140) {
            slotRenderCacheRef.current.clear();
          }
          slotRenderCacheRef.current.set(cacheKey, visual);
          nextMap[item.id] = visual;
        } catch {
          // Keep original dataUrl on error
        }
      }

      if (!cancelled) {
        setPreparedSlotVisuals(nextMap);
      }
    }, 85);

    return () => {
      cancelled = true;
      window.clearTimeout(timer);
    };
  }, [
    items,
    globalEnhance,
    layoutResult.slotWidthMm,
    layoutResult.slotHeightMm,
    options.sizeId,
    options.fitMode,
    options.frameStyle,
    options.innerBorderMm,
    options.autoMatchPhotoOrientation,
  ]);

  useEffect(() => {
    if (layoutResult.totalPages <= 0) {
      setActivePageIndex(0);
    } else if (activePageIndex >= layoutResult.totalPages) {
      setActivePageIndex(layoutResult.totalPages - 1);
    }
  }, [layoutResult.totalPages, activePageIndex]);

  useEffect(() => {
    applyDynamicPrintPageRule(layoutResult.paperWidthMm, layoutResult.paperHeightMm);
    onPrintSheetStateChange?.(
      items.length > 0 && layoutResult.fits
        ? { items, options, layoutResult, preparedSlotVisuals }
        : null
    );
  }, [items, options, layoutResult, preparedSlotVisuals, onPrintSheetStateChange]);

  useEffect(() => {
    return () => {
      onPrintSheetStateChange?.(null);
    };
  }, [onPrintSheetStateChange]);

  const updateActiveEnhance = (
    updater: (prev: BatchPhotoEnhanceSettings) => BatchPhotoEnhanceSettings
  ) => {
    if (enhanceScope === 'single' && selectedPhoto) {
      const targetId = selectedPhoto.id;
      setItems((prev) =>
        prev.map((item) => {
          if (item.id !== targetId) return item;
          const base = cloneBatchEnhance(getEffectivePhotoEnhance(item, globalEnhance));
          return { ...item, customEnhance: updater(base) };
        })
      );
    } else {
      setGlobalEnhance((prev) => updater(cloneBatchEnhance(prev)));
    }
  };

  const handleLightingChange = (key: keyof LightingAdjustments, value: number) => {
    updateActiveEnhance((prev) => ({
      ...prev,
      lighting: { ...prev.lighting, [key]: value },
    }));
  };

  const handleBeautyChange = <K extends keyof BeautySettings>(
    key: K,
    value: BeautySettings[K]
  ) => {
    updateActiveEnhance((prev) => ({
      ...prev,
      beauty: { ...prev.beauty, [key]: value },
    }));
  };

  const handleApplyLightingPreset = (presetLighting: Partial<LightingAdjustments>) => {
    updateActiveEnhance((prev) => ({
      ...prev,
      lighting: {
        ...DEFAULT_BATCH_ENHANCE.lighting,
        ...presetLighting,
      },
    }));
  };

  const handleResetActiveEnhance = () => {
    if (enhanceScope === 'single' && selectedPhoto) {
      setItems((prev) =>
        prev.map((item) =>
          item.id === selectedPhoto.id ? { ...item, customEnhance: undefined } : item
        )
      );
    } else {
      setGlobalEnhance(cloneBatchEnhance());
      setItems((prev) => prev.map((item) => ({ ...item, customEnhance: undefined })));
    }
  };

  const handleApplySelectedToAll = () => {
    if (!selectedPhoto) return;
    const eff = cloneBatchEnhance(getEffectivePhotoEnhance(selectedPhoto, globalEnhance));
    setGlobalEnhance(eff);
    setItems((prev) => prev.map((item) => ({ ...item, customEnhance: undefined })));
    setEnhanceScope('all');
    setStatusMessage({
      tone: 'success',
      text: 'Đã áp dụng thông số ánh sáng & làm đẹp của ảnh đang chọn cho toàn bộ ảnh.',
    });
  };

  const handleSelectPhotoForEdit = (photoId: string) => {
    setSelectedPhotoId(photoId);
    setEnhanceScope('single');
  };

  const handleFilesSelected = async (fileList: FileList | File[]) => {
    const files = Array.from(fileList).filter((f) => f.type.startsWith('image/'));
    if (files.length === 0) {
      setStatusMessage({
        tone: 'error',
        text: 'Vui lòng chọn các tệp ảnh định dạng JPG, PNG hoặc WEBP.',
      });
      return;
    }

    setIsImporting(true);
    setStatusMessage(null);
    try {
      const loaded: BatchPrintPhotoItem[] = [];
      for (const file of files) {
        try {
          loaded.push(await readImageFile(file));
        } catch {
          // Skip corrupted image file
        }
      }
      if (loaded.length > 0) {
        setItems((prev) => [...prev, ...loaded]);
        setStatusMessage({
          tone: 'success',
          text: `Đã nhập ${loaded.length} ảnh vào danh sách dàn trang.`,
        });
      } else {
        setStatusMessage({
          tone: 'error',
          text: 'Không thể đọc tệp ảnh đã chọn. Vui lòng thử ảnh khác.',
        });
      }
    } finally {
      setIsImporting(false);
    }
  };

  const handleLoadDemoBatch = () => {
    const demoItems = createDemoPhotoBatch();
    setItems(demoItems);
    setSelectedPhotoId(demoItems[0]?.id ?? null);
    setActivePageIndex(0);
    setStatusMessage({
      tone: 'success',
      text: 'Đã nạp bộ 6 ảnh mẫu (kết hợp ảnh ngang & dọc) để kiểm thử dàn trang nhiều trang.',
    });
  };

  const handleSelectSize = (sizeId: BatchPhotoSizeId) => {
    setOptions((prev) => {
      const candidateMargin = marginBeforeAutoBorderless ?? prev.marginMm;
      const rec = recommendMarginForPaperAndSize(prev.paperId, sizeId, candidateMargin);
      if (rec.autoBorderless) {
        if (marginBeforeAutoBorderless === null && prev.marginMm > 0) {
          setMarginBeforeAutoBorderless(prev.marginMm);
        }
        setStatusMessage({
          tone: 'info',
          text: `Đã tự chuyển lề về 0 mm để in tràn lề vừa khít cỡ ${getPhotoPrintSize(sizeId).name} trên giấy ${getPhotoPrintPaper(prev.paperId).shortName}.`,
        });
      } else if (marginBeforeAutoBorderless !== null) {
        setMarginBeforeAutoBorderless(null);
        setStatusMessage(null);
      }
      return {
        ...prev,
        sizeId,
        marginMm: rec.marginMm,
      };
    });
  };

  const handleSelectPaper = (paperId: BatchPhotoPaperId) => {
    setOptions((prev) => {
      const candidateMargin = marginBeforeAutoBorderless ?? prev.marginMm;
      const rec = recommendMarginForPaperAndSize(paperId, prev.sizeId, candidateMargin);
      if (rec.autoBorderless) {
        if (marginBeforeAutoBorderless === null && prev.marginMm > 0) {
          setMarginBeforeAutoBorderless(prev.marginMm);
        }
        setStatusMessage({
          tone: 'info',
          text: `Đã tự chuyển lề về 0 mm để in tràn lề cỡ ${getPhotoPrintSize(prev.sizeId).name} trên giấy ${getPhotoPrintPaper(paperId).shortName}.`,
        });
      } else if (marginBeforeAutoBorderless !== null) {
        setMarginBeforeAutoBorderless(null);
        setStatusMessage(null);
      }
      return {
        ...prev,
        paperId,
        marginMm: rec.marginMm,
      };
    });
  };

  const handleSelectFrameStyle = (frameStyle: BatchPhotoFrameStyle, innerBorderMm: number) => {
    setOptions((prev) => ({ ...prev, frameStyle, innerBorderMm }));
  };

  const handleUpdateCopies = (id: string, delta: number) => {
    setItems((prev) =>
      prev.map((item) =>
        item.id === id
          ? { ...item, copies: Math.max(1, Math.min(200, item.copies + delta)) }
          : item
      )
    );
  };

  const handleSetAllCopies = (copies: number) => {
    const clamped = Math.max(1, Math.min(200, copies));
    setItems((prev) => prev.map((item) => ({ ...item, copies: clamped })));
  };

  const handleRotatePhoto = (id: string) => {
    setItems((prev) =>
      prev.map((item) =>
        item.id === id
          ? { ...item, rotationDeg: normalizeQuarterRotation(item.rotationDeg + 90) }
          : item
      )
    );
  };

  const handleRemovePhoto = (id: string) => {
    setItems((prev) => prev.filter((item) => item.id !== id));
  };

  const handleOpenCropModal = (photoId: string) => {
    setSelectedPhotoId(photoId);
    setCropModalPhotoId(photoId);
  };

  const handleApplyPhotoCrop = (
    photoId: string,
    nextCrop: BatchPhotoCropState | undefined,
    nextRotationDeg: QuarterRotationDeg
  ) => {
    setItems((prev) =>
      prev.map((item) =>
        item.id === photoId
          ? {
              ...item,
              crop: nextCrop,
              rotationDeg: nextRotationDeg,
            }
          : item
      )
    );
  };

  const handleDirectPrint = () => {
    if (items.length === 0 || !layoutResult.fits || layoutResult.totalPages === 0) {
      setStatusMessage({
        tone: 'error',
        text: 'Hãy nhập ít nhất 1 ảnh hợp lệ trước khi bấm In ngay.',
      });
      return;
    }

    applyDynamicPrintPageRule(layoutResult.paperWidthMm, layoutResult.paperHeightMm);
    const result = systemPrintAdapter.executeSync({
      projectName: `in_anh_${options.sizeId}`,
      photoDataUrl: items[0].dataUrl,
      photoSize: {
        id: options.sizeId,
        name: getPhotoPrintSize(options.sizeId).name,
        category: 'standard',
        widthMm: getPhotoPrintSize(options.sizeId).widthMm,
        heightMm: getPhotoPrintSize(options.sizeId).heightMm,
        note: '',
      },
      layout: {
        paperId: 'A4',
        orientation: options.orientation,
        quantity: layoutResult.totalPhotos,
        autoRotatePhoto: options.autoRotateGrid,
        rotatePhoto90: layoutResult.gridRotated90,
        marginMm: options.marginMm,
        gapXMm: options.gapMm,
        gapYMm: options.gapMm,
        showCutMarks: options.showCutMarks,
      },
      layoutResult: {
        paperWidthMm: layoutResult.paperWidthMm,
        paperHeightMm: layoutResult.paperHeightMm,
        photoWidthMm: layoutResult.slotWidthMm,
        photoHeightMm: layoutResult.slotHeightMm,
        rotated90: layoutResult.gridRotated90,
        rowsPerPage: layoutResult.rowsPerPage,
        colsPerPage: layoutResult.colsPerPage,
        capacityPerPage: layoutResult.capacityPerPage,
        totalPages: layoutResult.totalPages,
        pages: [],
        fits: true,
      },
    });

    setStatusMessage({
      tone: result.status === 'dialog-opened' ? 'success' : 'info',
      text: result.message,
    });
  };

  const handleExportPdf = async () => {
    if (items.length === 0 || !layoutResult.fits || layoutResult.totalPages === 0) {
      setStatusMessage({
        tone: 'error',
        text: 'Chưa có trang dàn ảnh hợp lệ để xuất PDF.',
      });
      return;
    }

    setIsExportingPdf(true);
    setStatusMessage(null);
    try {
      const pdfBytes = await generateBatchPhotoPrintPdfBytes(
        items,
        layoutResult,
        options,
        globalEnhance
      );
      const blob = new Blob([pdfBytes as unknown as BlobPart], { type: 'application/pdf' });
      const fileName = `in_anh_${options.sizeId}_${options.frameStyle === 'pola' ? 'pola_' : ''}${options.paperId}_${layoutResult.totalPages}trang.pdf`;
      triggerDownloadBlob(blob, fileName);
      setStatusMessage({
        tone: 'success',
        text: `Đã xuất tệp PDF chuẩn mm (${layoutResult.totalPages} trang · ${layoutResult.totalPhotos} ảnh cỡ ${getPhotoPrintSize(options.sizeId).name}${options.frameStyle === 'pola' ? ' · Khung Pola' : ''}).`,
      });
    } catch (err) {
      setStatusMessage({
        tone: 'error',
        text:
          err instanceof Error
            ? err.message
            : 'Không thể tạo tệp PDF. Vui lòng thử lại.',
      });
    } finally {
      setIsExportingPdf(false);
    }
  };

  const handleExportSheetImages = async () => {
    if (items.length === 0 || !layoutResult.fits || layoutResult.totalPages === 0) {
      setStatusMessage({
        tone: 'error',
        text: 'Chưa có trang dàn ảnh hợp lệ để xuất ảnh 300 DPI.',
      });
      return;
    }

    setIsExportingImages(true);
    setStatusMessage(null);
    try {
      const itemById = new Map(items.map((item) => [item.id, item]));
      if (layoutResult.pages.length === 1) {
        const canvas = await renderBatchPhotoPrintPageCanvas(
          layoutResult.pages[0],
          itemById,
          options,
          300,
          globalEnhance
        );
        const blob = await new Promise<Blob | null>((resolve) =>
          canvas.toBlob(resolve, 'image/jpeg', 0.95)
        );
        if (!blob) throw new Error('Không thể mã hóa ảnh trang ghép.');
        const fileName = `trang_in_${options.sizeId}_${options.paperId}_300dpi.jpg`;
        triggerDownloadBlob(blob, fileName);
        setStatusMessage({
          tone: 'success',
          text: `Đã lưu ảnh trang ghép 300 DPI (${fileName}).`,
        });
      } else {
        const zip = new JSZip();
        const dpi = layoutResult.pages.length > 15 ? 240 : 300;
        for (const page of layoutResult.pages) {
          const canvas = await renderBatchPhotoPrintPageCanvas(
            page,
            itemById,
            options,
            dpi,
            globalEnhance
          );
          const blob = await new Promise<Blob | null>((resolve) =>
            canvas.toBlob(resolve, 'image/jpeg', 0.94)
          );
          if (blob) {
            const pageNum = String(page.pageIndex + 1).padStart(2, '0');
            zip.file(`trang_${pageNum}_${options.sizeId}_${options.paperId}.jpg`, blob);
          }
        }
        const zipBlob = await zip.generateAsync({ type: 'blob' });
        const zipName = `bo_in_anh_${options.sizeId}_${options.paperId}_${layoutResult.totalPages}trang.zip`;
        triggerDownloadBlob(zipBlob, zipName);
        setStatusMessage({
          tone: 'success',
          text: `Đã nén và tải ${layoutResult.totalPages} trang ảnh ghép (${dpi} DPI) thành ${zipName}.`,
        });
      }
    } catch (err) {
      setStatusMessage({
        tone: 'error',
        text:
          err instanceof Error
            ? err.message
            : 'Không thể xuất ảnh trang ghép. Vui lòng thử lại.',
      });
    } finally {
      setIsExportingImages(false);
    }
  };

  const activeSizeSpec = getPhotoPrintSize(options.sizeId);
  const activePaperSpec = getPhotoPrintPaper(options.paperId);
  const hasCalibrationAdjust =
    calibration.scaleX !== 1 ||
    calibration.scaleY !== 1 ||
    calibration.offsetXMm !== 0 ||
    calibration.offsetYMm !== 0;

  return (
    <div className="mx-auto max-w-6xl space-y-3 px-2.5 py-2.5 sm:space-y-4 sm:px-5 sm:py-4 lg:px-8 lg:py-5">
      {/* Hidden bulk file input */}
      <input
        ref={fileInputRef}
        type="file"
        accept="image/*"
        multiple
        data-testid="photo-print-file-input"
        className="hidden"
        onChange={(e) => {
          if (e.target.files && e.target.files.length > 0) {
            handleFilesSelected(e.target.files);
          }
          e.target.value = '';
        }}
      />

      {/* Compact Header Bar */}
      <header className="flex flex-col gap-2 sm:flex-row sm:items-center sm:justify-between">
        <div>
          <h1 className="text-lg font-bold tracking-tight text-[#152B30] sm:text-xl dark:text-[#EBF7F5]">
            In Ảnh — Dàn trang số lượng lớn
          </h1>
          <p className="text-[11px] text-[#526C72] sm:text-xs dark:text-[#93B0B5]">
            Cỡ ảnh 4×6, 5×7, 6×9, 10×15, 13×18 cm · Hỗ trợ khung Pola, chỉnh ánh sáng & làm đẹp
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-1.5">
          <button
            type="button"
            onClick={() => fileInputRef.current?.click()}
            disabled={isImporting}
            className="inline-flex min-h-[34px] items-center gap-1.5 rounded-lg bg-[#009E8F] px-3 text-xs font-semibold text-white transition-colors hover:bg-[#008679] active:scale-[0.98] whitespace-nowrap"
          >
            <ImagePlus className="h-3.5 w-3.5" aria-hidden="true" />
            <span>{isImporting ? 'Đang nạp...' : 'Nhập nhiều ảnh'}</span>
          </button>

          <button
            type="button"
            data-testid="photo-print-demo-btn"
            onClick={handleLoadDemoBatch}
            className="inline-flex min-h-[34px] items-center gap-1.5 rounded-lg border border-[#DCE7E6] bg-white px-2.5 text-xs font-semibold text-[#152B30] transition-colors hover:border-[#009E8F] hover:text-[#009E8F] whitespace-nowrap dark:border-[#1E353A] dark:bg-[#101F23] dark:text-[#EBF7F5] dark:hover:border-[#22D7BE]"
          >
            <Sparkles className="h-3.5 w-3.5 text-[#009E8F]" aria-hidden="true" />
            <span>Dùng 6 ảnh mẫu</span>
          </button>

          {onOpenCalibration && (
            <button
              type="button"
              onClick={onOpenCalibration}
              title="Hiệu chuẩn tỷ lệ mm máy in"
              className="inline-flex min-h-[34px] items-center gap-1.5 rounded-lg border border-[#DCE7E6] bg-white px-2.5 text-xs font-medium text-[#526C72] transition-colors hover:border-[#009E8F] hover:text-[#152B30] whitespace-nowrap dark:border-[#1E353A] dark:bg-[#101F23] dark:text-[#93B0B5] dark:hover:text-[#EBF7F5]"
            >
              <SlidersHorizontal className="h-3.5 w-3.5" aria-hidden="true" />
              <span>Hiệu chuẩn{hasCalibrationAdjust ? ' (đã chỉnh)' : ''}</span>
            </button>
          )}
        </div>
      </header>

      {/* Main 2-Column Workspace */}
      <div className="grid grid-cols-1 gap-3 lg:grid-cols-12 lg:items-start lg:gap-4">
        {/* LEFT COLUMN: Controls, Lighting & Beauty, Imported Photo Queue */}
        <div className="space-y-3 lg:col-span-5">
          {/* Card 1: Photo Size & Paper Size */}
          <section className="rounded-xl border border-[#DCE7E6] bg-white p-3 dark:border-[#1E353A] dark:bg-[#101F23]">
            <div>
              <div className="mb-1.5 flex items-baseline justify-between">
                <h2 className="text-xs font-bold text-[#152B30] dark:text-[#EBF7F5]">
                  1. Chọn cỡ ảnh in (cm)
                </h2>
                <span className="font-mono-num text-[11px] text-[#526C72] dark:text-[#93B0B5]">
                  {activeSizeSpec.widthMm}×{activeSizeSpec.heightMm} mm
                </span>
              </div>
              <div className="grid grid-cols-3 gap-1.5 sm:grid-cols-5">
                {PHOTO_PRINT_SIZES.map((size) => {
                  const active = options.sizeId === size.id;
                  const cap = computeBatchSlotCapacity({
                    paperId: options.paperId,
                    sizeId: size.id,
                    orientation: options.orientation,
                    marginMm: recommendMarginForPaperAndSize(
                      options.paperId,
                      size.id,
                      options.marginMm
                    ).marginMm,
                    gapMm: options.gapMm,
                    autoRotateGrid: options.autoRotateGrid,
                    calibration,
                  });
                  return (
                    <button
                      key={size.id}
                      type="button"
                      data-testid={`size-btn-${size.id}`}
                      onClick={() => handleSelectSize(size.id)}
                      className={`flex flex-col items-center justify-center rounded-lg border px-1.5 py-2 text-center transition-colors ${
                        active
                          ? 'border-[#009E8F] bg-[#009E8F] text-white'
                          : 'border-[#DCE7E6] bg-[#F8FBFB] text-[#152B30] hover:border-[#009E8F] dark:border-[#1E353A] dark:bg-[#14272C] dark:text-[#EBF7F5]'
                      }`}
                    >
                      <span className="text-xs font-bold leading-tight">{size.shortName}</span>
                      <span
                        className={`mt-0.5 font-mono-num text-[10px] leading-none ${
                          active ? 'text-white/90' : 'text-[#526C72] dark:text-[#86A5AB]'
                        }`}
                      >
                        {cap.capacityPerPage > 0 ? `${cap.capacityPerPage}/tr` : 'Quá cỡ'}
                      </span>
                    </button>
                  );
                })}
              </div>
              <p className="mt-1.5 text-[11px] text-[#526C72] dark:text-[#86A5AB]">
                {activeSizeSpec.note}
              </p>
            </div>

            <div className="mt-3 border-t border-[#E6EFEF] pt-3 dark:border-[#1B3136]">
              <div className="mb-1.5 flex items-center justify-between gap-2">
                <h2 className="text-xs font-bold text-[#152B30] dark:text-[#EBF7F5]">
                  2. Chọn khổ giấy & hướng giấy
                </h2>
                <div className="inline-flex rounded-lg border border-[#DCE7E6] bg-[#F5F8F8] p-0.5 dark:border-[#1E353A] dark:bg-[#0D1A1D]">
                  {(['portrait', 'landscape'] as const).map((ori) => (
                    <button
                      key={ori}
                      type="button"
                      data-testid={`orientation-${ori}`}
                      onClick={() => setOptions((prev) => ({ ...prev, orientation: ori }))}
                      className={`rounded-md px-2 py-0.5 text-[11px] font-semibold transition-colors ${
                        options.orientation === ori
                          ? 'bg-[#009E8F] text-white'
                          : 'text-[#526C72] hover:text-[#152B30] dark:text-[#93B0B5] dark:hover:text-[#EBF7F5]'
                      }`}
                    >
                      {ori === 'portrait' ? 'Dọc' : 'Ngang'}
                    </button>
                  ))}
                </div>
              </div>

              <div className="grid grid-cols-4 gap-1.5">
                {PHOTO_PRINT_PAPER_ORDER.map((paperId) => {
                  const paper = PHOTO_PRINT_PAPERS[paperId];
                  const active = options.paperId === paperId;
                  return (
                    <button
                      key={paperId}
                      type="button"
                      data-testid={`paper-btn-${paperId}`}
                      onClick={() => handleSelectPaper(paperId)}
                      className={`flex flex-col items-center justify-center rounded-lg border px-1.5 py-1.5 text-center transition-colors ${
                        active
                          ? 'border-[#009E8F] bg-[#E8F6F4] text-[#007B6F] dark:bg-[#143438] dark:text-[#22D7BE]'
                          : 'border-[#DCE7E6] bg-white text-[#152B30] hover:border-[#009E8F] dark:border-[#1E353A] dark:bg-[#14272C] dark:text-[#EBF7F5]'
                      }`}
                    >
                      <span className="text-xs font-bold leading-tight">{paper.shortName}</span>
                      <span className="mt-0.5 font-mono-num text-[10px] leading-none text-[#526C72] dark:text-[#86A5AB]">
                        {Math.round(paper.widthMm)}×{Math.round(paper.heightMm)}
                      </span>
                    </button>
                  );
                })}
              </div>
              <p className="mt-1.5 text-[11px] text-[#526C72] dark:text-[#86A5AB]">
                {activePaperSpec.description}
              </p>
            </div>
          </section>

          {/* Card 2: Layout & Frame Options (including Pola) */}
          <section className="rounded-xl border border-[#DCE7E6] bg-white p-3 dark:border-[#1E353A] dark:bg-[#101F23]">
            <h2 className="mb-2 text-xs font-bold text-[#152B30] dark:text-[#EBF7F5]">
              3. Kiểu khung & dàn trang
            </h2>

            <div className="grid grid-cols-1 gap-2.5 sm:grid-cols-2">
              <div>
                <span className="mb-1 block text-[11px] font-medium text-[#526C72] dark:text-[#93B0B5]">
                  Tỷ lệ khung ảnh
                </span>
                <div className="grid grid-cols-2 rounded-lg border border-[#DCE7E6] bg-[#F5F8F8] p-0.5 dark:border-[#1E353A] dark:bg-[#0D1A1D]">
                  <button
                    type="button"
                    data-testid="fit-mode-cover"
                    onClick={() => setOptions((prev) => ({ ...prev, fitMode: 'cover' }))}
                    className={`rounded-md py-1 text-[11px] font-semibold transition-colors ${
                      options.fitMode === 'cover'
                        ? 'bg-[#009E8F] text-white'
                        : 'text-[#526C72] dark:text-[#93B0B5]'
                    }`}
                  >
                    Lấp đầy
                  </button>
                  <button
                    type="button"
                    data-testid="fit-mode-contain"
                    onClick={() => setOptions((prev) => ({ ...prev, fitMode: 'contain' }))}
                    className={`rounded-md py-1 text-[11px] font-semibold transition-colors ${
                      options.fitMode === 'contain'
                        ? 'bg-[#009E8F] text-white'
                        : 'text-[#526C72] dark:text-[#93B0B5]'
                    }`}
                  >
                    Giữ đủ ảnh
                  </button>
                </div>
              </div>

              <div>
                <span className="mb-1 block text-[11px] font-medium text-[#526C72] dark:text-[#93B0B5]">
                  Kiểu viền / Khung ảnh
                </span>
                <div className="grid grid-cols-4 rounded-lg border border-[#DCE7E6] bg-[#F5F8F8] p-0.5 dark:border-[#1E353A] dark:bg-[#0D1A1D]">
                  {FRAME_STYLE_OPTIONS.map((opt) => (
                    <button
                      key={opt.id}
                      type="button"
                      data-testid={`frame-style-${opt.id}`}
                      onClick={() => handleSelectFrameStyle(opt.id, opt.innerBorderMm)}
                      title={
                        opt.id === 'pola'
                          ? 'Khung Polaroid cổ điển có chân trắng cao phía dưới ảnh'
                          : undefined
                      }
                      className={`rounded-md py-1 text-[11px] font-semibold transition-colors ${
                        options.frameStyle === opt.id
                          ? 'bg-[#009E8F] text-white'
                          : 'text-[#526C72] dark:text-[#93B0B5]'
                      }`}
                    >
                      {opt.label}
                    </button>
                  ))}
                </div>
              </div>
            </div>

            {options.frameStyle === 'pola' && (
              <p className="mt-1.5 text-[11px] text-[#007B6F] dark:text-[#4CE0CD]">
                Khung Pola: viền trắng gọn 3 cạnh và chân trắng cao phía dưới ảnh (tự xoay theo chiều ảnh).
              </p>
            )}

            {/* Sliders: Margin & Gap */}
            <div className="mt-2.5 grid grid-cols-2 gap-3">
              <div>
                <div className="mb-1 flex items-center justify-between text-[11px]">
                  <span className="font-medium text-[#526C72] dark:text-[#93B0B5]">Lề giấy</span>
                  <div className="flex items-center gap-1.5">
                    <span className="font-mono-num font-semibold text-[#152B30] dark:text-[#EBF7F5]">
                      {options.marginMm} mm
                    </span>
                    {options.marginMm > 0 ? (
                      <button
                        type="button"
                        onClick={() => {
                          setMarginBeforeAutoBorderless(null);
                          setOptions((prev) => ({ ...prev, marginMm: 0 }));
                        }}
                        className="text-[10px] font-semibold text-[#009E8F] hover:underline"
                      >
                        0mm
                      </button>
                    ) : (
                      <button
                        type="button"
                        onClick={() => {
                          setMarginBeforeAutoBorderless(null);
                          setOptions((prev) => ({ ...prev, marginMm: 5 }));
                        }}
                        className="text-[10px] font-semibold text-[#009E8F] hover:underline"
                      >
                        5mm
                      </button>
                    )}
                  </div>
                </div>
                <input
                  type="range"
                  min={0}
                  max={15}
                  step={1}
                  value={options.marginMm}
                  onChange={(e) => {
                    setMarginBeforeAutoBorderless(null);
                    setOptions((prev) => ({ ...prev, marginMm: Number(e.target.value) }));
                  }}
                  className="h-1.5 w-full cursor-pointer accent-[#009E8F]"
                />
              </div>

              <div>
                <div className="mb-1 flex items-center justify-between text-[11px]">
                  <span className="font-medium text-[#526C72] dark:text-[#93B0B5]">Khe cách</span>
                  <span className="font-mono-num font-semibold text-[#152B30] dark:text-[#EBF7F5]">
                    {options.gapMm} mm
                  </span>
                </div>
                <input
                  type="range"
                  min={0}
                  max={8}
                  step={0.5}
                  value={options.gapMm}
                  onChange={(e) =>
                    setOptions((prev) => ({ ...prev, gapMm: Number(e.target.value) }))
                  }
                  className="h-1.5 w-full cursor-pointer accent-[#009E8F]"
                />
              </div>
            </div>

            <div className="mt-2.5 flex flex-wrap items-center gap-x-4 gap-y-1.5 border-t border-[#E6EFEF] pt-2.5 text-xs dark:border-[#1B3136]">
              <label className="inline-flex cursor-pointer items-center gap-1.5 text-[#152B30] dark:text-[#D5E6E9]">
                <input
                  type="checkbox"
                  checked={options.autoRotateGrid}
                  onChange={(e) =>
                    setOptions((prev) => ({ ...prev, autoRotateGrid: e.target.checked }))
                  }
                  className="h-3.5 w-3.5 rounded accent-[#009E8F]"
                />
                <span>Tự xoay tối ưu số ảnh</span>
              </label>

              <label className="inline-flex cursor-pointer items-center gap-1.5 text-[#152B30] dark:text-[#D5E6E9]">
                <input
                  type="checkbox"
                  checked={options.autoMatchPhotoOrientation}
                  onChange={(e) =>
                    setOptions((prev) => ({
                      ...prev,
                      autoMatchPhotoOrientation: e.target.checked,
                    }))
                  }
                  className="h-3.5 w-3.5 rounded accent-[#009E8F]"
                />
                <span>Tự khớp chiều ảnh</span>
              </label>

              <label className="inline-flex cursor-pointer items-center gap-1.5 text-[#152B30] dark:text-[#D5E6E9]">
                <input
                  type="checkbox"
                  checked={options.showCutMarks}
                  onChange={(e) =>
                    setOptions((prev) => ({ ...prev, showCutMarks: e.target.checked }))
                  }
                  className="h-3.5 w-3.5 rounded accent-[#009E8F]"
                />
                <span>Dấu cắt góc</span>
              </label>
            </div>
          </section>

          {/* Card 3: Lighting & Beauty (Global or Per-Photo) */}
          <section className="rounded-xl border border-[#DCE7E6] bg-white p-3 dark:border-[#1E353A] dark:bg-[#101F23]">
            <div className="mb-2 flex flex-wrap items-center justify-between gap-2">
              <h2 className="text-xs font-bold text-[#152B30] dark:text-[#EBF7F5]">
                4. Ánh sáng & Làm đẹp
              </h2>

              {/* Scope switcher: Toàn bộ vs Từng ảnh */}
              <div className="inline-flex rounded-lg border border-[#DCE7E6] bg-[#F5F8F8] p-0.5 dark:border-[#1E353A] dark:bg-[#0D1A1D]">
                <button
                  type="button"
                  data-testid="enhance-scope-all"
                  onClick={() => setEnhanceScope('all')}
                  className={`rounded-md px-2 py-0.5 text-[11px] font-semibold transition-colors ${
                    enhanceScope === 'all'
                      ? 'bg-[#009E8F] text-white'
                      : 'text-[#526C72] hover:text-[#152B30] dark:text-[#93B0B5]'
                  }`}
                >
                  Toàn bộ
                </button>
                <button
                  type="button"
                  data-testid="enhance-scope-single"
                  disabled={items.length === 0}
                  onClick={() => setEnhanceScope('single')}
                  className={`rounded-md px-2 py-0.5 text-[11px] font-semibold transition-colors disabled:opacity-45 ${
                    enhanceScope === 'single'
                      ? 'bg-[#009E8F] text-white'
                      : 'text-[#526C72] hover:text-[#152B30] dark:text-[#93B0B5]'
                  }`}
                >
                  Từng ảnh
                </button>
              </div>
            </div>

            {/* Active target photo selector when editing a single photo */}
            {enhanceScope === 'single' && selectedPhoto && (
              <div className="mb-2 flex items-center justify-between gap-2 rounded-lg border border-[#DCE7E6] bg-[#F8FBFB] px-2 py-1.5 text-[11px] dark:border-[#1E353A] dark:bg-[#0D1A1D]">
                <select
                  aria-label="Chọn ảnh cần chỉnh riêng"
                  value={selectedPhoto.id}
                  onChange={(e) => setSelectedPhotoId(e.target.value)}
                  className="min-w-0 flex-1 bg-transparent font-semibold text-[#152B30] focus:outline-none dark:text-[#EBF7F5]"
                >
                  {items.map((item, idx) => (
                    <option key={item.id} value={item.id} className="dark:bg-[#101F23]">
                      #{idx + 1} · {item.name}
                      {item.customEnhance ? ' (đã chỉnh riêng)' : ''}
                    </option>
                  ))}
                </select>
                <button
                  type="button"
                  onClick={() => handleOpenCropModal(selectedPhoto.id)}
                  className="inline-flex shrink-0 items-center gap-1 font-semibold text-[#152B30] hover:text-[#009E8F] whitespace-nowrap dark:text-[#EBF7F5]"
                >
                  <Crop className="h-3 w-3 text-[#009E8F]" aria-hidden="true" />
                  <span>Crop</span>
                </button>
                <span className="text-[#CBDADB] dark:text-[#234147]" aria-hidden="true">
                  |
                </span>
                <button
                  type="button"
                  onClick={handleApplySelectedToAll}
                  className="shrink-0 font-semibold text-[#009E8F] hover:underline whitespace-nowrap"
                >
                  Áp cho tất cả
                </button>
              </div>
            )}

            {/* Sub-tabs: Ánh sáng / Làm đẹp + Reset */}
            <div className="mb-2.5 flex items-center justify-between gap-2">
              <div className="inline-flex rounded-lg border border-[#DCE7E6] bg-[#F5F8F8] p-0.5 dark:border-[#1E353A] dark:bg-[#0D1A1D]">
                <button
                  type="button"
                  data-testid="enhance-tab-lighting"
                  onClick={() => setEnhanceTab('lighting')}
                  className={`inline-flex items-center gap-1 rounded-md px-2.5 py-1 text-[11px] font-semibold transition-colors ${
                    enhanceTab === 'lighting'
                      ? 'bg-white text-[#152B30] shadow-xs dark:bg-[#183136] dark:text-[#EBF7F5]'
                      : 'text-[#526C72] dark:text-[#93B0B5]'
                  }`}
                >
                  <Sun className="h-3.5 w-3.5 text-[#009E8F]" aria-hidden="true" />
                  <span>Ánh sáng</span>
                </button>
                <button
                  type="button"
                  data-testid="enhance-tab-beauty"
                  onClick={() => setEnhanceTab('beauty')}
                  className={`inline-flex items-center gap-1 rounded-md px-2.5 py-1 text-[11px] font-semibold transition-colors ${
                    enhanceTab === 'beauty'
                      ? 'bg-white text-[#152B30] shadow-xs dark:bg-[#183136] dark:text-[#EBF7F5]'
                      : 'text-[#526C72] dark:text-[#93B0B5]'
                  }`}
                >
                  <Sparkles className="h-3.5 w-3.5 text-[#009E8F]" aria-hidden="true" />
                  <span>Làm đẹp</span>
                </button>
              </div>

              {hasActiveEnhance(activeEnhance) && (
                <button
                  type="button"
                  data-testid="enhance-reset-btn"
                  onClick={handleResetActiveEnhance}
                  className="inline-flex items-center gap-1 text-[11px] font-semibold text-[#526C72] hover:text-[#DC3545] dark:text-[#93B0B5]"
                >
                  <RotateCcw className="h-3 w-3" aria-hidden="true" />
                  <span>{enhanceScope === 'single' ? 'Dùng chung' : 'Đặt lại'}</span>
                </button>
              )}
            </div>

            {enhanceTab === 'lighting' ? (
              <div className="space-y-2.5">
                {/* 1-click Lighting Presets */}
                <div className="grid grid-cols-4 gap-1.5">
                  {LIGHTING_PRESETS.map((preset) => (
                    <button
                      key={preset.id}
                      type="button"
                      data-testid={`lighting-preset-${preset.id}`}
                      onClick={() => handleApplyLightingPreset(preset.lighting)}
                      className="rounded-lg border border-[#DCE7E6] bg-[#F8FBFB] py-1 text-[11px] font-semibold text-[#152B30] transition-colors hover:border-[#009E8F] hover:text-[#009E8F] dark:border-[#1E353A] dark:bg-[#14272C] dark:text-[#EBF7F5]"
                    >
                      {preset.label}
                    </button>
                  ))}
                </div>

                {/* Compact 2-column Lighting Sliders */}
                <div className="grid grid-cols-2 gap-x-3 gap-y-2">
                  {LIGHTING_SLIDERS.map((s) => {
                    const val = activeEnhance.lighting[s.key];
                    return (
                      <div key={s.key}>
                        <div className="mb-0.5 flex items-center justify-between text-[11px]">
                          <span className="text-[#526C72] dark:text-[#93B0B5]">{s.label}</span>
                          <span className="font-mono-num font-semibold text-[#152B30] dark:text-[#EBF7F5]">
                            {val > 0 ? `+${val}` : val}
                          </span>
                        </div>
                        <input
                          type="range"
                          data-testid={`lighting-slider-${s.key}`}
                          min={s.min}
                          max={s.max}
                          step={1}
                          value={val}
                          onChange={(e) => handleLightingChange(s.key, Number(e.target.value))}
                          className="h-1.5 w-full cursor-pointer accent-[#009E8F]"
                        />
                      </div>
                    );
                  })}
                </div>
              </div>
            ) : (
              <div className="space-y-2.5">
                {/* Skin Smoothing */}
                <div>
                  <div className="mb-0.5 flex items-center justify-between text-[11px]">
                    <span className="font-medium text-[#152B30] dark:text-[#EBF7F5]">
                      Làm mịn & sáng da tự nhiên
                    </span>
                    <span className="font-mono-num font-semibold text-[#009E8F]">
                      {activeEnhance.beauty.intensity}%
                    </span>
                  </div>
                  <input
                    type="range"
                    data-testid="beauty-slider-intensity"
                    min={0}
                    max={100}
                    step={1}
                    value={activeEnhance.beauty.intensity}
                    onChange={(e) => handleBeautyChange('intensity', Number(e.target.value))}
                    className="h-1.5 w-full cursor-pointer accent-[#009E8F]"
                  />
                </div>

                {/* Lip Color + Swatches */}
                <div className="border-t border-[#E6EFEF] pt-2 dark:border-[#1B3136]">
                  <div className="mb-0.5 flex items-center justify-between text-[11px]">
                    <span className="font-medium text-[#152B30] dark:text-[#EBF7F5]">Màu môi</span>
                    <span className="font-mono-num font-semibold text-[#009E8F]">
                      {activeEnhance.beauty.lipColor ?? 0}%
                    </span>
                  </div>
                  <input
                    type="range"
                    data-testid="beauty-slider-lipColor"
                    min={0}
                    max={100}
                    step={1}
                    value={activeEnhance.beauty.lipColor ?? 0}
                    onChange={(e) => handleBeautyChange('lipColor', Number(e.target.value))}
                    className="h-1.5 w-full cursor-pointer accent-[#009E8F]"
                  />
                  <div className="mt-1.5 flex items-center gap-1.5">
                    {LIP_TONE_PRESETS.map((tone) => {
                      const active = (activeEnhance.beauty.lipTone ?? 'natural-rose') === tone.id;
                      return (
                        <button
                          key={tone.id}
                          type="button"
                          onClick={() => handleBeautyChange('lipTone', tone.id)}
                          className={`inline-flex items-center gap-1 rounded-md border px-2 py-0.5 text-[10px] font-semibold transition-colors ${
                            active
                              ? 'border-[#009E8F] bg-[#E8F6F4] text-[#007B6F] dark:bg-[#143438] dark:text-[#22D7BE]'
                              : 'border-[#DCE7E6] bg-white text-[#526C72] dark:border-[#1E353A] dark:bg-[#14272C] dark:text-[#93B0B5]'
                          }`}
                        >
                          <span
                            className="h-2.5 w-2.5 rounded-full border border-black/15"
                            style={{ backgroundColor: tone.swatch }}
                          />
                          <span>{tone.name}</span>
                        </button>
                      );
                    })}
                  </div>
                </div>

                {/* Eyebrow Color + Swatches */}
                <div className="border-t border-[#E6EFEF] pt-2 dark:border-[#1B3136]">
                  <div className="mb-0.5 flex items-center justify-between text-[11px]">
                    <span className="font-medium text-[#152B30] dark:text-[#EBF7F5]">
                      Màu chân mày
                    </span>
                    <span className="font-mono-num font-semibold text-[#009E8F]">
                      {activeEnhance.beauty.eyebrowColor ?? 0}%
                    </span>
                  </div>
                  <input
                    type="range"
                    data-testid="beauty-slider-eyebrowColor"
                    min={0}
                    max={100}
                    step={1}
                    value={activeEnhance.beauty.eyebrowColor ?? 0}
                    onChange={(e) => handleBeautyChange('eyebrowColor', Number(e.target.value))}
                    className="h-1.5 w-full cursor-pointer accent-[#009E8F]"
                  />
                  <div className="mt-1.5 flex items-center gap-1.5">
                    {EYEBROW_TONE_PRESETS.map((tone) => {
                      const active =
                        (activeEnhance.beauty.eyebrowTone ?? 'natural-black') === tone.id;
                      return (
                        <button
                          key={tone.id}
                          type="button"
                          onClick={() => handleBeautyChange('eyebrowTone', tone.id)}
                          className={`inline-flex items-center gap-1 rounded-md border px-2 py-0.5 text-[10px] font-semibold transition-colors ${
                            active
                              ? 'border-[#009E8F] bg-[#E8F6F4] text-[#007B6F] dark:bg-[#143438] dark:text-[#22D7BE]'
                              : 'border-[#DCE7E6] bg-white text-[#526C72] dark:border-[#1E353A] dark:bg-[#14272C] dark:text-[#93B0B5]'
                          }`}
                        >
                          <span
                            className="h-2.5 w-2.5 rounded-full border border-black/15"
                            style={{ backgroundColor: tone.swatch }}
                          />
                          <span>{tone.name}</span>
                        </button>
                      );
                    })}
                  </div>
                </div>
              </div>
            )}
          </section>

          {/* Card 4: Bulk Imported Photo Queue */}
          <section className="rounded-xl border border-[#DCE7E6] bg-white p-3 dark:border-[#1E353A] dark:bg-[#101F23]">
            <div className="mb-2 flex items-center justify-between gap-2">
              <h2 className="truncate text-xs font-bold text-[#152B30] dark:text-[#EBF7F5]">
                5. Danh sách ảnh ({items.length})
              </h2>
              {items.length > 0 && (
                <div className="flex shrink-0 items-center gap-1">
                  {[1, 2, 4].map((n) => (
                    <button
                      key={n}
                      type="button"
                      data-testid={`batch-copies-${n}`}
                      onClick={() => handleSetAllCopies(n)}
                      title={`Đặt tất cả ảnh in ${n} bản`}
                      className="rounded border border-[#DCE7E6] px-1.5 py-0.5 font-mono-num text-[10px] font-semibold text-[#526C72] hover:border-[#009E8F] hover:text-[#009E8F] dark:border-[#1E353A] dark:text-[#93B0B5]"
                    >
                      ×{n}
                    </button>
                  ))}
                  <button
                    type="button"
                    onClick={() => {
                      setItems([]);
                      setStatusMessage(null);
                    }}
                    title="Xoá toàn bộ ảnh"
                    className="ml-1 inline-flex shrink-0 items-center gap-1 rounded px-1.5 py-0.5 text-[11px] font-medium text-[#DC3545] hover:bg-[#DC3545]/10 whitespace-nowrap"
                  >
                    <Trash2 className="h-3 w-3 shrink-0" aria-hidden="true" />
                    <span>Xoá hết</span>
                  </button>
                </div>
              )}
            </div>

            {/* Drag & Drop Import Zone */}
            <div
              onDragOver={(e) => {
                e.preventDefault();
                setIsDragging(true);
              }}
              onDragLeave={() => setIsDragging(false)}
              onDrop={(e) => {
                e.preventDefault();
                setIsDragging(false);
                if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
                  handleFilesSelected(e.dataTransfer.files);
                }
              }}
              onClick={() => fileInputRef.current?.click()}
              role="button"
              tabIndex={0}
              onKeyDown={(e) => {
                if (e.key === 'Enter' || e.key === ' ') {
                  e.preventDefault();
                  fileInputRef.current?.click();
                }
              }}
              className={`flex cursor-pointer flex-col items-center justify-center rounded-lg border border-dashed px-3 text-center transition-colors ${
                items.length === 0 ? 'py-5' : 'py-2'
              } ${
                isDragging
                  ? 'border-[#009E8F] bg-[#E8F6F4] dark:bg-[#143438]'
                  : 'border-[#B8D1CE] bg-[#F8FBFB] hover:border-[#009E8F] dark:border-[#244147] dark:bg-[#0D1A1D]'
              }`}
            >
              <Upload className="h-4 w-4 text-[#009E8F]" aria-hidden="true" />
              <p className="mt-1 text-xs font-semibold text-[#152B30] dark:text-[#EBF7F5]">
                {items.length === 0
                  ? 'Kéo thả hoặc bấm để chọn nhiều ảnh cần in'
                  : 'Thêm nhiều ảnh nữa vào hàng đợi dàn trang'}
              </p>
              {items.length === 0 && (
                <p className="mt-0.5 text-[11px] text-[#526C72] dark:text-[#86A5AB]">
                  Hỗ trợ nhập hàng loạt JPG, PNG, WEBP và tự chia nhiều trang A4/A5/A3
                </p>
              )}
            </div>

            {/* Aspect Ratio Mismatch Banner */}
            {mismatchedPhotoIds.length > 0 && (
              <div
                data-testid="photo-print-mismatch-banner"
                className={`mt-2.5 flex items-center justify-between gap-2 rounded-lg border px-2.5 py-2 text-[11px] ${
                  uncroppedMismatchedPhotoIds.length > 0
                    ? 'border-[#F59E0B]/40 bg-[#FFFBEB] text-[#92400E] dark:border-[#F59E0B]/35 dark:bg-[#2B210E] dark:text-[#FCD34D]'
                    : 'border-[#009E8F]/35 bg-[#E8F6F4] text-[#0F524C] dark:bg-[#133034] dark:text-[#86E6DA]'
                }`}
              >
                <div className="flex min-w-0 items-center gap-1.5">
                  {uncroppedMismatchedPhotoIds.length > 0 ? (
                    <AlertTriangle className="h-3.5 w-3.5 shrink-0 text-[#D97706] dark:text-[#FBBF24]" aria-hidden="true" />
                  ) : (
                    <CheckCircle2 className="h-3.5 w-3.5 shrink-0 text-[#009E8F]" aria-hidden="true" />
                  )}
                  <span className="truncate font-medium">
                    {uncroppedMismatchedPhotoIds.length > 0
                      ? `Có ${uncroppedMismatchedPhotoIds.length} ảnh lệch tỷ lệ cỡ in — nên căn chỉnh`
                      : `Đã căn chỉnh thủ công ${mismatchedPhotoIds.length} ảnh lệch tỷ lệ`}
                  </span>
                </div>
                <button
                  type="button"
                  data-testid="photo-print-open-mismatch-crop-btn"
                  onClick={() =>
                    handleOpenCropModal(uncroppedMismatchedPhotoIds[0] ?? mismatchedPhotoIds[0])
                  }
                  className={`shrink-0 inline-flex items-center gap-1 rounded-md px-2 py-1 text-[11px] font-semibold transition-colors whitespace-nowrap ${
                    uncroppedMismatchedPhotoIds.length > 0
                      ? 'bg-[#D97706] text-white hover:bg-[#B45309]'
                      : 'border border-[#009E8F]/40 bg-white text-[#007B6F] hover:bg-[#009E8F] hover:text-white dark:bg-[#101F23] dark:text-[#4CE0CD]'
                  }`}
                >
                  <Crop className="h-3 w-3 shrink-0" aria-hidden="true" />
                  <span>
                    {uncroppedMismatchedPhotoIds.length > 0 ? 'Căn chỉnh ngay' : 'Chỉnh lại'}
                  </span>
                </button>
              </div>
            )}

            {items.length > 0 && (
              <div
                data-testid="photo-print-queue-list"
                className="mt-2.5 max-h-[280px] divide-y divide-[#E6EFEF] overflow-y-auto rounded-lg border border-[#DCE7E6] dark:divide-[#1B3136] dark:border-[#1E353A]"
              >
                {items.map((item, idx) => {
                  const isSelected = enhanceScope === 'single' && selectedPhotoId === item.id;
                  const hasCustomEnhance = Boolean(
                    item.customEnhance && hasActiveEnhance(item.customEnhance)
                  );
                  const hasCrop = hasCustomCrop(item.crop);
                  const mismatchInfo = mismatchByPhotoId[item.id];
                  const isUncroppedMismatch = Boolean(mismatchInfo?.isMismatch && !hasCrop);
                  const prepared = preparedSlotVisuals[item.id];
                  const autoExtraRot = autoExtraRotByPhotoId[item.id] ?? 0;
                  const thumbRotateDeg = prepared?.bakedSlotTransform
                    ? normalizeQuarterRotation(360 - autoExtraRot)
                    : item.rotationDeg;

                  return (
                    <div
                      key={item.id}
                      data-testid={`photo-queue-item-${idx}`}
                      onClick={() => handleSelectPhotoForEdit(item.id)}
                      className={`flex cursor-pointer items-center gap-2 px-2 py-1.5 text-xs transition-colors ${
                        isSelected
                          ? 'bg-[#E8F6F4]/80 dark:bg-[#143438]/70'
                          : 'hover:bg-[#F8FBFB] dark:hover:bg-[#14272C]'
                      }`}
                    >
                      <div className="relative h-9 w-9 shrink-0 overflow-hidden rounded border border-[#DCE7E6] bg-[#EEF3F3] dark:border-[#1E353A] dark:bg-[#0D1A1D]">
                        <img
                          src={prepared?.dataUrl ?? item.dataUrl}
                          alt={item.name}
                          style={
                            thumbRotateDeg
                              ? { transform: `rotate(${thumbRotateDeg}deg)` }
                              : undefined
                          }
                          className="h-full w-full object-cover"
                        />
                      </div>

                      <div className="min-w-0 flex-1">
                        <div className="truncate font-medium text-[#152B30] dark:text-[#EBF7F5]">
                          {idx + 1}. {item.name}
                        </div>
                        <div className="flex flex-wrap items-center gap-x-1.5 font-mono-num text-[10px] text-[#526C72] dark:text-[#86A5AB]">
                          <span>
                            {item.width}×{item.height}px
                          </span>
                          {item.rotationDeg > 0 && <span>· Xoay {item.rotationDeg}°</span>}
                          {hasCrop ? (
                            <span
                              data-testid={`photo-crop-status-${idx}`}
                              className="font-semibold text-[#008679] dark:text-[#4CE0CD]"
                            >
                              · Đã crop
                            </span>
                          ) : isUncroppedMismatch && mismatchInfo ? (
                            <span
                              data-testid={`photo-crop-status-${idx}`}
                              className="font-semibold text-[#B45309] dark:text-[#FBBF24]"
                            >
                              · Lệch tỷ lệ (~{mismatchInfo.cropLossPercent}%)
                            </span>
                          ) : null}
                          {hasCustomEnhance && <span>· Đã chỉnh màu</span>}
                        </div>
                      </div>

                      <div
                        className="flex items-center gap-0.5 shrink-0"
                        onClick={(e) => e.stopPropagation()}
                      >
                        <button
                          type="button"
                          onClick={() => handleUpdateCopies(item.id, -1)}
                          aria-label={`Giảm số bản của ${item.name}`}
                          className="flex h-6 w-6 items-center justify-center rounded border border-[#DCE7E6] text-[#526C72] hover:border-[#009E8F] hover:text-[#152B30] dark:border-[#1E353A] dark:text-[#93B0B5]"
                        >
                          <Minus className="h-3 w-3" aria-hidden="true" />
                        </button>
                        <span className="min-w-[20px] text-center font-mono-num text-xs font-bold text-[#152B30] dark:text-[#EBF7F5]">
                          {item.copies}
                        </span>
                        <button
                          type="button"
                          onClick={() => handleUpdateCopies(item.id, 1)}
                          aria-label={`Tăng số bản của ${item.name}`}
                          className="flex h-6 w-6 items-center justify-center rounded border border-[#DCE7E6] text-[#526C72] hover:border-[#009E8F] hover:text-[#152B30] dark:border-[#1E353A] dark:text-[#93B0B5]"
                        >
                          <Plus className="h-3 w-3" aria-hidden="true" />
                        </button>
                      </div>

                      <button
                        type="button"
                        data-testid={`photo-crop-btn-${idx}`}
                        onClick={(e) => {
                          e.stopPropagation();
                          handleOpenCropModal(item.id);
                        }}
                        title={
                          isUncroppedMismatch
                            ? 'Ảnh lệch tỷ lệ cỡ in — bấm để căn chỉnh & crop thủ công'
                            : 'Căn chỉnh & crop thủ công ảnh này'
                        }
                        aria-label={`Căn chỉnh và crop ${item.name}`}
                        className={`flex h-6 w-6 shrink-0 items-center justify-center rounded transition-colors ${
                          isUncroppedMismatch
                            ? 'bg-[#FEF3C7] text-[#B45309] hover:bg-[#FDE68A] dark:bg-[#3A2B10] dark:text-[#FBBF24]'
                            : hasCrop
                              ? 'bg-[#E8F6F4] text-[#008679] hover:bg-[#D1EFEA] dark:bg-[#143438] dark:text-[#4CE0CD]'
                              : 'text-[#526C72] hover:bg-[#EBF5F3] hover:text-[#009E8F] dark:text-[#93B0B5] dark:hover:bg-[#172D32]'
                        }`}
                      >
                        <Crop className="h-3.5 w-3.5" aria-hidden="true" />
                      </button>

                      <button
                        type="button"
                        onClick={(e) => {
                          e.stopPropagation();
                          handleRotatePhoto(item.id);
                        }}
                        title="Xoay ảnh 90°"
                        aria-label={`Xoay ${item.name} 90 độ`}
                        className="flex h-6 w-6 shrink-0 items-center justify-center rounded text-[#526C72] hover:bg-[#EBF5F3] hover:text-[#009E8F] dark:text-[#93B0B5] dark:hover:bg-[#172D32]"
                      >
                        <RotateCw className="h-3.5 w-3.5" aria-hidden="true" />
                      </button>

                      <button
                        type="button"
                        onClick={(e) => {
                          e.stopPropagation();
                          handleRemovePhoto(item.id);
                        }}
                        title="Xoá ảnh này"
                        aria-label={`Xoá ${item.name}`}
                        className="flex h-6 w-6 shrink-0 items-center justify-center rounded text-[#86A5AB] hover:bg-[#DC3545]/10 hover:text-[#DC3545]"
                      >
                        <Trash2 className="h-3.5 w-3.5" aria-hidden="true" />
                      </button>
                    </div>
                  );
                })}
              </div>
            )}
          </section>
        </div>

        {/* RIGHT COLUMN: Sticky Live Preview, Page Switcher & Print/Export Actions */}
        <div className="space-y-3 lg:sticky lg:top-16 lg:col-span-7">
          <section className="rounded-xl border border-[#DCE7E6] bg-white p-3 sm:p-4 dark:border-[#1E353A] dark:bg-[#101F23]">
            <div className="mb-3 flex flex-wrap items-center justify-between gap-2 border-b border-[#E6EFEF] pb-2.5 dark:border-[#1B3136]">
              <div>
                <h2 className="text-xs font-bold text-[#152B30] sm:text-sm dark:text-[#EBF7F5]">
                  Xem trước dàn trang — {activePaperSpec.shortName} ({activeSizeSpec.name}
                  {options.frameStyle === 'pola' ? ' · Pola' : ''})
                </h2>
                <p
                  data-testid="photo-print-summary"
                  className="mt-0.5 font-mono-num text-[11px] text-[#526C72] dark:text-[#93B0B5]"
                >
                  {layoutResult.capacityPerPage} ảnh/trang · Tổng {layoutResult.totalPhotos} ảnh ·{' '}
                  {layoutResult.totalPages} trang
                  {layoutResult.gridRotated90 ? ' · Đã tự xoay lưới tối ưu' : ''}
                </p>
              </div>

              {layoutResult.totalPages > 1 && (
                <div className="flex items-center gap-1">
                  <button
                    type="button"
                    data-testid="photo-print-prev-page"
                    disabled={activePageIndex <= 0}
                    onClick={() => setActivePageIndex((p) => Math.max(0, p - 1))}
                    aria-label="Trang trước"
                    className="flex h-7 w-7 items-center justify-center rounded-lg border border-[#DCE7E6] text-[#152B30] hover:border-[#009E8F] disabled:opacity-40 dark:border-[#1E353A] dark:text-[#EBF7F5]"
                  >
                    <ChevronLeft className="h-4 w-4" aria-hidden="true" />
                  </button>
                  <span
                    data-testid="photo-print-page-indicator"
                    className="min-w-[74px] text-center font-mono-num text-xs font-semibold text-[#152B30] dark:text-[#EBF7F5]"
                  >
                    Trang {activePageIndex + 1}/{layoutResult.totalPages}
                  </span>
                  <button
                    type="button"
                    data-testid="photo-print-next-page"
                    disabled={activePageIndex >= layoutResult.totalPages - 1}
                    onClick={() =>
                      setActivePageIndex((p) => Math.min(layoutResult.totalPages - 1, p + 1))
                    }
                    aria-label="Trang sau"
                    className="flex h-7 w-7 items-center justify-center rounded-lg border border-[#DCE7E6] text-[#152B30] hover:border-[#009E8F] disabled:opacity-40 dark:border-[#1E353A] dark:text-[#EBF7F5]"
                  >
                    <ChevronRight className="h-4 w-4" aria-hidden="true" />
                  </button>
                </div>
              )}
            </div>

            <div className="rounded-xl border border-[#E6EFEF] bg-[#EEF4F4]/80 p-2.5 sm:p-4 dark:border-[#1B3136] dark:bg-[#0D1A1D]">
              <BatchPhotoSheetPreview
                items={items}
                options={options}
                layoutResult={layoutResult}
                pageIndex={activePageIndex}
                preparedSlotVisuals={preparedSlotVisuals}
                selectedPhotoId={enhanceScope === 'single' ? selectedPhotoId : null}
                onSelectPhoto={items.length > 0 ? handleSelectPhotoForEdit : undefined}
                onCropPhoto={items.length > 0 ? handleOpenCropModal : undefined}
              />
            </div>

            {layoutResult.totalPages > 1 && (
              <div className="mt-2.5 flex items-center gap-1 overflow-x-auto pb-0.5">
                {layoutResult.pages.map((p) => (
                  <button
                    key={p.pageIndex}
                    type="button"
                    onClick={() => setActivePageIndex(p.pageIndex)}
                    className={`min-h-[26px] shrink-0 rounded-md border px-2 font-mono-num text-[11px] font-semibold transition-colors ${
                      activePageIndex === p.pageIndex
                        ? 'border-[#009E8F] bg-[#009E8F] text-white'
                        : 'border-[#DCE7E6] bg-white text-[#526C72] hover:border-[#009E8F] dark:border-[#1E353A] dark:bg-[#14272C] dark:text-[#93B0B5]'
                    }`}
                  >
                    Tr.{p.pageIndex + 1} ({p.slots.length})
                  </button>
                ))}
              </div>
            )}

            <div className="mt-3 grid grid-cols-1 gap-2 sm:grid-cols-3">
              <button
                type="button"
                data-testid="photo-print-now-btn"
                disabled={items.length === 0 || !layoutResult.fits}
                onClick={handleDirectPrint}
                className="inline-flex min-h-[38px] items-center justify-center gap-1.5 rounded-lg bg-[#009E8F] px-3 text-xs font-semibold text-white transition-colors hover:bg-[#008679] disabled:cursor-not-allowed disabled:opacity-45 whitespace-nowrap"
              >
                <Printer className="h-4 w-4 shrink-0" aria-hidden="true" />
                <span>In ngay ({layoutResult.totalPages || 0} trang)</span>
              </button>

              <button
                type="button"
                data-testid="photo-print-export-pdf-btn"
                disabled={items.length === 0 || !layoutResult.fits || isExportingPdf}
                onClick={handleExportPdf}
                className="inline-flex min-h-[38px] items-center justify-center gap-1.5 rounded-lg border border-[#152B30] bg-[#152B30] px-3 text-xs font-semibold text-white transition-colors hover:bg-[#1E3C42] disabled:cursor-not-allowed disabled:opacity-45 whitespace-nowrap dark:border-[#22D7BE]/40 dark:bg-[#16363B] dark:hover:bg-[#1C454B]"
              >
                <FileDown className="h-4 w-4 shrink-0" aria-hidden="true" />
                <span>
                  {isExportingPdf
                    ? 'Đang tạo PDF...'
                    : `Xuất PDF (${layoutResult.totalPages || 0} trang)`}
                </span>
              </button>

              <button
                type="button"
                data-testid="photo-print-export-img-btn"
                disabled={items.length === 0 || !layoutResult.fits || isExportingImages}
                onClick={handleExportSheetImages}
                className="inline-flex min-h-[38px] items-center justify-center gap-1.5 rounded-lg border border-[#DCE7E6] bg-white px-3 text-xs font-semibold text-[#152B30] transition-colors hover:border-[#009E8F] hover:text-[#009E8F] disabled:cursor-not-allowed disabled:opacity-45 whitespace-nowrap dark:border-[#1E353A] dark:bg-[#14272C] dark:text-[#EBF7F5]"
              >
                <Download className="h-4 w-4 shrink-0" aria-hidden="true" />
                <span>
                  {isExportingImages
                    ? 'Đang xuất ảnh...'
                    : layoutResult.totalPages > 1
                      ? 'Tải ZIP ảnh 300 DPI'
                      : 'Lưu ảnh 300 DPI'}
                </span>
              </button>
            </div>

            {statusMessage && (
              <div
                data-testid="photo-print-status"
                className={`mt-2.5 flex items-start gap-2 rounded-lg border px-3 py-2 text-xs ${
                  statusMessage.tone === 'error'
                    ? 'border-[#DC3545]/35 bg-[#DC3545]/5 text-[#B91C1C] dark:text-[#F87171]'
                    : statusMessage.tone === 'success'
                      ? 'border-[#009E8F]/35 bg-[#E8F6F4] text-[#0F524C] dark:bg-[#133034] dark:text-[#86E6DA]'
                      : 'border-[#DCE7E6] bg-[#F5F8F8] text-[#314A50] dark:border-[#1E353A] dark:bg-[#14272C] dark:text-[#B9D0D4]'
                }`}
              >
                {statusMessage.tone === 'error' ? (
                  <AlertCircle className="mt-0.5 h-3.5 w-3.5 shrink-0" aria-hidden="true" />
                ) : (
                  <CheckCircle2 className="mt-0.5 h-3.5 w-3.5 shrink-0 text-[#009E8F]" aria-hidden="true" />
                )}
                <span>{statusMessage.text}</span>
              </div>
            )}

            <p className="mt-2.5 text-[11px] text-[#526C72] dark:text-[#86A5AB]">
              Mẹo in đúng kích thước thực (mm): chọn tỷ lệ <strong>100% / Actual Size</strong> và đúng khổ giấy{' '}
              <strong>{activePaperSpec.shortName}</strong> trong hộp thoại máy in. Bấm đúp vào ảnh trên trang xem trước để căn chỉnh / crop thủ công.
            </p>
          </section>
        </div>
      </div>

      {/* Interactive Manual Crop & Alignment Modal */}
      {cropModalPhotoId && items.length > 0 && (
        <PhotoCropAlignModal
          items={items}
          activeIndex={Math.max(
            0,
            items.findIndex((item) => item.id === cropModalPhotoId)
          )}
          options={options}
          layoutResult={layoutResult}
          globalEnhance={globalEnhance}
          onChangeIndex={(nextIdx) => {
            const target = items[nextIdx];
            if (target) {
              setCropModalPhotoId(target.id);
              setSelectedPhotoId(target.id);
            }
          }}
          onApply={handleApplyPhotoCrop}
          onClose={() => setCropModalPhotoId(null)}
        />
      )}
    </div>
  );
};
