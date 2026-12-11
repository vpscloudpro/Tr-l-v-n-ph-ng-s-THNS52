import React, { useCallback, useRef, useState } from 'react';
import {
  Check,
  Download,
  Eye,
  FileDown,
  ImagePlus,
  Move,
  Printer,
  Redo2,
  RotateCcw,
  Save,
  Type,
  Undo2,
} from 'lucide-react';
import type {
  BackgroundImageTransform,
  CertificateDesignRecord,
  CertificatePaperSize,
  InvitationElement,
  InvitationOrientation,
  InvitationSideDesign,
  InvitationSideKey,
  InvitationSideMode,
} from '../../types/office';
import {
  CERTIFICATE_BACKGROUND_PRESETS,
  createCertificateFromTemplate,
  reflowCertificateForOrientation,
} from '../../lib/office/certificateEngine';
import {
  BACKGROUND_LAYER_ID,
  clampElementBox,
  computeInitialBackgroundTransform,
  createNewImageElement,
  createNewTextElement,
  duplicateInvitationElement,
  getInvitationPaperDimensions,
  reorderElementLayer,
} from '../../lib/office/invitationEngine';
import {
  buildInvitationPdfBytes,
  buildInvitationPrintHtml,
  exportInvitationToPngPages,
  resolveBackgroundImageSrc,
} from '../../lib/office/invitationExport';
import { InvitationCanvasEditor } from '../office-invitations/InvitationCanvasEditor';
import { InvitationPreviewModal } from '../office-invitations/InvitationPreviewModal';
import { getCertificateAssetMap } from './certificateAssets';
import {
  CertificateInspectorPanel,
  type CertificateInspectorTab,
} from './CertificateInspectorPanel';

interface CertificatesScreenProps {
  savedCertificates: CertificateDesignRecord[];
  onSaveCertificate: (record: CertificateDesignRecord) => void;
  onDeleteCertificate: (id: string) => void;
  onPrintHtml: (html: string) => void;
}

function readFileAsDataUrl(file: File): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(String(reader.result || ''));
    reader.onerror = () => reject(new Error('Không thể đọc tệp ảnh'));
    reader.readAsDataURL(file);
  });
}

function readImageDimensions(dataUrl: string): Promise<{ width: number; height: number }> {
  return new Promise((resolve) => {
    const img = new Image();
    img.onload = () => resolve({ width: img.naturalWidth || 0, height: img.naturalHeight || 0 });
    img.onerror = () => resolve({ width: 0, height: 0 });
    img.src = dataUrl;
  });
}

function downloadBlob(blob: Blob, filename: string): void {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

function slugifyName(raw: string): string {
  return (
    raw
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .replace(/[^a-zA-Z0-9]+/g, '-')
      .replace(/^-+|-+$/g, '')
      .toLowerCase() || 'giay-khen'
  );
}

export const CertificatesScreen: React.FC<CertificatesScreenProps> = ({
  savedCertificates,
  onSaveCertificate,
  onDeleteCertificate,
  onPrintHtml,
}) => {
  const [design, setDesign] = useState<CertificateDesignRecord>(() =>
    createCertificateFromTemplate('cert-co-quan-hanh-chinh')
  );
  const [activeSide, setActiveSide] = useState<InvitationSideKey>('front');
  const [selectedId, setSelectedId] = useState<string | null>(null);
  const [inspectorTab, setInspectorTab] = useState<CertificateInspectorTab>('templates');
  const [mobileView, setMobileView] = useState<'canvas' | 'tools'>('canvas');
  const [previewOpen, setPreviewOpen] = useState<boolean>(false);
  const [isExporting, setIsExporting] = useState<boolean>(false);
  const [statusMessage, setStatusMessage] = useState<string | null>(null);

  const [undoStack, setUndoStack] = useState<CertificateDesignRecord[]>([]);
  const [redoStack, setRedoStack] = useState<CertificateDesignRecord[]>([]);
  const lastCommittedRef = useRef<CertificateDesignRecord>(design);
  const quickImgUploadRef = useRef<HTMLInputElement>(null);
  const quickBgUploadRef = useRef<HTMLInputElement>(null);

  const showToast = useCallback((msg: string) => {
    setStatusMessage(msg);
    setTimeout(() => {
      setStatusMessage((prev) => (prev === msg ? null : prev));
    }, 2600);
  }, []);

  const commitDesign = useCallback((next: CertificateDesignRecord) => {
    setUndoStack((prev) => [...prev.slice(-24), lastCommittedRef.current]);
    setRedoStack([]);
    lastCommittedRef.current = next;
    setDesign(next);
  }, []);

  const handleUndo = () => {
    if (undoStack.length === 0) return;
    const prev = undoStack[undoStack.length - 1];
    setRedoStack((r) => [...r, design]);
    setUndoStack((u) => u.slice(0, -1));
    lastCommittedRef.current = prev;
    setDesign(prev);
  };

  const handleRedo = () => {
    if (redoStack.length === 0) return;
    const next = redoStack[redoStack.length - 1];
    setUndoStack((u) => [...u, design]);
    setRedoStack((r) => r.slice(0, -1));
    lastCommittedRef.current = next;
    setDesign(next);
  };

  const currentSideDesign: InvitationSideDesign =
    activeSide === 'back' && design.sideMode === 'double' ? design.back : design.front;

  const selectedElement =
    currentSideDesign.elements.find((el) => el.id === selectedId) ?? null;

  const updateCurrentSide = useCallback(
    (updater: (side: InvitationSideDesign) => InvitationSideDesign, commit = true) => {
      const sideKey: InvitationSideKey =
        activeSide === 'back' && design.sideMode === 'double' ? 'back' : 'front';
      const next: CertificateDesignRecord = {
        ...design,
        [sideKey]: updater(design[sideKey]),
      };
      if (commit) {
        commitDesign(next);
      } else {
        setDesign(next);
      }
    },
    [activeSide, design, commitDesign]
  );

  const handleUpdateSidePatch = (patch: Partial<InvitationSideDesign>, commit = true) => {
    updateCurrentSide((s) => ({ ...s, ...patch }), commit);
  };

  const handleUpdateElement = useCallback(
    (id: string, patch: Partial<InvitationElement>, commit = true) => {
      updateCurrentSide(
        (side) => ({
          ...side,
          elements: side.elements.map((el) => {
            if (el.id !== id) return el;
            const merged = { ...el, ...patch } as InvitationElement;
            if (
              patch.x !== undefined ||
              patch.y !== undefined ||
              patch.width !== undefined ||
              patch.height !== undefined
            ) {
              const clamped = clampElementBox({
                x: merged.x,
                y: merged.y,
                width: merged.width,
                height: merged.height,
              });
              return { ...merged, ...clamped };
            }
            return merged;
          }),
        }),
        commit
      );
    },
    [updateCurrentSide]
  );

  const handleSelectElement = (id: string | null) => {
    setSelectedId(id);
    if (id === BACKGROUND_LAYER_ID) {
      setInspectorTab('background');
    } else if (id) {
      setInspectorTab('element');
    }
  };

  const handleUpdateBackgroundTransform = useCallback(
    (transform: BackgroundImageTransform, commit = true) => {
      updateCurrentSide((s) => ({ ...s, backgroundTransform: transform }), commit);
    },
    [updateCurrentSide]
  );

  const handleResetBackgroundTransform = useCallback(() => {
    updateCurrentSide(
      (s) => ({
        ...s,
        backgroundTransform: { x: 0, y: 0, width: 100, height: 100, objectFit: 'fill' },
      }),
      true
    );
  }, [updateCurrentSide]);

  const handleClearCustomBackground = useCallback(() => {
    updateCurrentSide(
      (s) => ({
        ...s,
        backgroundPresetId: 'cert-bg-co-dien',
        customBackgroundUrl: undefined,
        backgroundTransform: undefined,
      }),
      true
    );
    setSelectedId((prev) => (prev === BACKGROUND_LAYER_ID ? null : prev));
    showToast('Đã gỡ phôi tải lên và quay về phôi mặc định');
  }, [updateCurrentSide, showToast]);

  const handleApplyTemplate = (templateId: string) => {
    const next = createCertificateFromTemplate(templateId, {
      orientation: design.orientation,
      paperSize: design.paperSize,
    });
    commitDesign(next);
    setActiveSide('front');
    setSelectedId(null);
    setMobileView('canvas');
    showToast(`Đã áp dụng mẫu: ${next.title}`);
  };

  const handleSetPaperSize = (paperSize: CertificatePaperSize) => {
    if (design.paperSize === paperSize) return;
    commitDesign({ ...design, paperSize });
  };

  const handleSetOrientation = (orientation: InvitationOrientation) => {
    if (design.orientation === orientation) return;
    const reflowed = reflowCertificateForOrientation(design, orientation);
    commitDesign(reflowed);
    setSelectedId(null);
    showToast(
      orientation === 'landscape'
        ? 'Đã bố cục lại giấy khen chuẩn khổ Ngang'
        : 'Đã bố cục lại giấy khen chuẩn khổ Dọc'
    );
  };

  const handleSetSideMode = (sideMode: InvitationSideMode) => {
    if (design.sideMode === sideMode) return;
    commitDesign({ ...design, sideMode });
    if (sideMode === 'single') {
      setActiveSide('front');
    }
    setSelectedId(null);
  };

  const handleAddText = (preset: 'heading' | 'recipient' | 'body' = 'body') => {
    const overrides =
      preset === 'heading'
        ? {
            text: 'GIẤY KHEN',
            fontFamily: 'Playfair Display' as const,
            fontSize: 32,
            fontWeight: 'bold' as const,
            color: '#9E1B1E',
            height: 11,
          }
        : preset === 'recipient'
          ? {
              text: 'NGUYỄN VĂN AN',
              fontFamily: 'Playfair Display' as const,
              fontSize: 22,
              fontWeight: 'bold' as const,
              color: '#8C1D18',
              height: 8.5,
            }
          : {
              text: 'Đã có thành tích xuất sắc trong công tác và học tập năm 2026.',
              fontFamily: 'Tinos' as const,
              fontSize: 13.5,
              fontWeight: 'normal' as const,
              color: '#1F2937',
              height: 11,
            };

    const created = createNewTextElement(currentSideDesign.elements, overrides);
    updateCurrentSide((s) => ({ ...s, elements: [...s.elements, created] }), true);
    setSelectedId(created.id);
    setInspectorTab('element');
    setMobileView('canvas');
  };

  const handleUploadBackground = async (file: File) => {
    try {
      const dataUrl = await readFileAsDataUrl(file);
      const { width, height } = await readImageDimensions(dataUrl);
      const currentDims = getInvitationPaperDimensions(design.paperSize, design.orientation);
      const initialTransform = computeInitialBackgroundTransform(
        width,
        height,
        currentDims.aspectRatio
      );
      handleUpdateSidePatch(
        {
          backgroundPresetId: 'custom',
          customBackgroundUrl: dataUrl,
          backgroundTransform: initialTransform,
          backgroundGradient: undefined,
          backgroundOpacity: 1,
        },
        true
      );
      setSelectedId(BACKGROUND_LAYER_ID);
      setInspectorTab('background');
      setMobileView('canvas');
      showToast('Đã tải phôi / ảnh nền — kéo trực tiếp hoặc kéo 8 chấm để chỉnh cỡ');
    } catch {
      showToast('Không thể tải ảnh nền');
    }
  };

  const handleUploadIllustration = async (file: File) => {
    try {
      const dataUrl = await readFileAsDataUrl(file);
      const created = createNewImageElement(
        currentSideDesign.elements,
        dataUrl,
        file.name.replace(/\.[^.]+$/, '') || 'Logo / Chữ ký'
      );
      updateCurrentSide((s) => ({ ...s, elements: [...s.elements, created] }), true);
      setSelectedId(created.id);
      setInspectorTab('element');
      setMobileView('canvas');
      showToast('Đã chèn ảnh logo / chữ ký — kéo thả & đổi cỡ trực tiếp');
    } catch {
      showToast('Không thể đọc tệp ảnh');
    }
  };

  const handleReplaceImageElement = async (id: string, file: File) => {
    try {
      const dataUrl = await readFileAsDataUrl(file);
      handleUpdateElement(
        id,
        {
          src: dataUrl,
          label: file.name.replace(/\.[^.]+$/, '') || 'Ảnh minh hoạ',
        },
        true
      );
      showToast('Đã thay ảnh');
    } catch {
      showToast('Không thể thay ảnh');
    }
  };

  const handleAddClipart = (src: string, label: string, width: number, height: number) => {
    const created = createNewImageElement(currentSideDesign.elements, src, label, {
      x: Number(((100 - width) / 2).toFixed(2)),
      y: 16,
      width,
      height,
    });
    updateCurrentSide((s) => ({ ...s, elements: [...s.elements, created] }), true);
    setSelectedId(created.id);
    setInspectorTab('element');
    setMobileView('canvas');
  };

  const handleDuplicateElement = (id: string) => {
    const { nextElements, createdId } = duplicateInvitationElement(
      currentSideDesign.elements,
      id
    );
    if (!createdId) return;
    updateCurrentSide((s) => ({ ...s, elements: nextElements }), true);
    setSelectedId(createdId);
  };

  const handleDeleteElement = (id: string) => {
    updateCurrentSide(
      (s) => ({ ...s, elements: s.elements.filter((el) => el.id !== id) }),
      true
    );
    if (selectedId === id) setSelectedId(null);
  };

  const handleReorderElement = (
    id: string,
    direction: 'up' | 'down' | 'front' | 'back'
  ) => {
    updateCurrentSide(
      (s) => ({ ...s, elements: reorderElementLayer(s.elements, id, direction) }),
      true
    );
  };

  const handleSave = () => {
    onSaveCertificate(design);
    showToast('Đã lưu mẫu giấy khen vào thiết bị');
  };

  const assetMap = getCertificateAssetMap(design.orientation);

  const handleExportPng = async () => {
    setIsExporting(true);
    try {
      const pages = await exportInvitationToPngPages(design, assetMap);
      const base = slugifyName(design.title);
      for (const page of pages) {
        const res = await fetch(page.dataUrl);
        const blob = await res.blob();
        downloadBlob(blob, `${base}-${design.paperSize.toLowerCase()}-${page.label}.png`);
      }
      showToast(`Đã tải ${pages.length} ảnh PNG độ nét cao`);
    } catch {
      showToast('Xuất ảnh PNG gặp lỗi, vui lòng thử lại');
    } finally {
      setIsExporting(false);
    }
  };

  const handleExportPdf = async () => {
    setIsExporting(true);
    try {
      const pages = await exportInvitationToPngPages(design, assetMap);
      const pdfBytes = await buildInvitationPdfBytes(
        design,
        pages.map((p) => p.dataUrl)
      );
      const blob = new Blob([pdfBytes as unknown as BlobPart], { type: 'application/pdf' });
      const base = slugifyName(design.title);
      downloadBlob(blob, `${base}-${design.paperSize.toLowerCase()}.pdf`);
      showToast(`Đã xuất PDF chuẩn khổ ${design.paperSize}`);
    } catch {
      showToast('Xuất PDF gặp lỗi, vui lòng thử lại');
    } finally {
      setIsExporting(false);
    }
  };

  const handleDirectPrint = async () => {
    setIsExporting(true);
    try {
      const pages = await exportInvitationToPngPages(design, assetMap);
      const html = buildInvitationPrintHtml(
        design,
        pages.map((p) => p.dataUrl)
      );
      onPrintHtml(html);
    } catch {
      showToast('Không thể chuẩn bị bản in, vui lòng thử lại');
    } finally {
      setIsExporting(false);
    }
  };

  const dims = getInvitationPaperDimensions(design.paperSize, design.orientation);
  const activeBgSrc = resolveBackgroundImageSrc(currentSideDesign, assetMap);
  const isBgSelected = selectedId === BACKGROUND_LAYER_ID && Boolean(activeBgSrc);

  return (
    <div className="mx-auto max-w-7xl space-y-2.5 px-2.5 py-2.5 sm:space-y-3.5 sm:px-5 sm:py-4 lg:px-6 lg:py-5">
      <input
        ref={quickImgUploadRef}
        type="file"
        accept="image/*"
        className="hidden"
        onChange={(e) => {
          const f = e.target.files?.[0];
          if (f) handleUploadIllustration(f);
          e.target.value = '';
        }}
      />
      <input
        ref={quickBgUploadRef}
        type="file"
        accept="image/*"
        className="hidden"
        onChange={(e) => {
          const f = e.target.files?.[0];
          if (f) handleUploadBackground(f);
          e.target.value = '';
        }}
      />

      {/* Compact Studio Header & Action Bar */}
      <div className="rounded-xl border border-[#DCE7E6] bg-white p-2.5 sm:rounded-2xl sm:p-3.5 dark:border-[#1E353A] dark:bg-[#101F23]">
        <div className="flex flex-col gap-2 lg:flex-row lg:items-center lg:justify-between">
          {/* Title + Paper Size (A5/A4/A3) / Orientation (Ngang/Dọc) / 1-2 Sides */}
          <div className="flex flex-wrap items-center gap-1.5 sm:gap-2">
            <input
              type="text"
              aria-label="Tên giấy khen"
              value={design.title}
              onChange={(e) => setDesign((prev) => ({ ...prev, title: e.target.value }))}
              className="h-8 min-w-[160px] flex-1 rounded-lg border border-[#DCE7E6] bg-[#F8FBFB] px-2.5 text-xs font-bold text-[#152B30] focus:border-[#009E8F] focus:outline-none sm:h-9 sm:max-w-[240px] sm:text-sm dark:border-[#1E353A] dark:bg-[#0D1A1E] dark:text-[#EBF7F5]"
            />

            {/* Size selector: A5 / A4 / A3 */}
            <div
              role="group"
              aria-label="Chọn khổ giấy khen"
              className="inline-flex rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] p-0.5 dark:border-[#1E353A] dark:bg-[#0D1A1E]"
            >
              {(['A5', 'A4', 'A3'] as CertificatePaperSize[]).map((size) => (
                <button
                  key={size}
                  type="button"
                  data-testid={`cert-paper-size-${size}`}
                  aria-pressed={design.paperSize === size}
                  onClick={() => handleSetPaperSize(size)}
                  className={`min-h-[28px] rounded-md px-2 font-mono-num text-[11px] font-bold transition-colors whitespace-nowrap sm:min-h-[30px] sm:px-2.5 ${
                    design.paperSize === size
                      ? 'bg-[#009E8F] text-white'
                      : 'text-[#526C72] hover:text-[#152B30] dark:text-[#93B0B5]'
                  }`}
                >
                  {size}
                </button>
              ))}
            </div>

            {/* Orientation: Ngang / Dọc */}
            <div
              role="group"
              aria-label="Hướng giấy khen"
              className="inline-flex rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] p-0.5 dark:border-[#1E353A] dark:bg-[#0D1A1E]"
            >
              {(
                [
                  ['landscape', 'Ngang'],
                  ['portrait', 'Dọc'],
                ] as Array<[InvitationOrientation, string]>
              ).map(([ori, label]) => (
                <button
                  key={ori}
                  type="button"
                  data-testid={`cert-orientation-${ori}`}
                  aria-pressed={design.orientation === ori}
                  onClick={() => handleSetOrientation(ori)}
                  className={`min-h-[28px] rounded-md px-2 text-[11px] font-semibold transition-colors whitespace-nowrap sm:min-h-[30px] ${
                    design.orientation === ori
                      ? 'bg-[#009E8F] text-white'
                      : 'text-[#526C72] hover:text-[#152B30] dark:text-[#93B0B5]'
                  }`}
                >
                  {label}
                </button>
              ))}
            </div>

            {/* 1 mặt / 2 mặt */}
            <div
              role="group"
              aria-label="Chế độ in 1 mặt hoặc 2 mặt"
              className="inline-flex rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] p-0.5 dark:border-[#1E353A] dark:bg-[#0D1A1E]"
            >
              {(
                [
                  ['single', '1 mặt'],
                  ['double', '2 mặt'],
                ] as Array<[InvitationSideMode, string]>
              ).map(([mode, label]) => (
                <button
                  key={mode}
                  type="button"
                  data-testid={`cert-side-mode-${mode}`}
                  aria-pressed={design.sideMode === mode}
                  onClick={() => handleSetSideMode(mode)}
                  className={`min-h-[28px] rounded-md px-2 text-[11px] font-semibold transition-colors whitespace-nowrap sm:min-h-[30px] ${
                    design.sideMode === mode
                      ? 'bg-[#009E8F] text-white'
                      : 'text-[#526C72] hover:text-[#152B30] dark:text-[#93B0B5]'
                  }`}
                >
                  {label}
                </button>
              ))}
            </div>
          </div>

          {/* Primary Actions: Undo/Redo, Preview, Save, PNG, PDF, Print */}
          <div className="flex items-center gap-1 overflow-x-auto pb-0.5 sm:flex-wrap sm:gap-1.5 sm:overflow-visible sm:pb-0">
            <button
              type="button"
              onClick={handleUndo}
              disabled={undoStack.length === 0}
              aria-label="Hoàn tác"
              title="Hoàn tác"
              className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg border border-[#DCE7E6] text-[#152B30] hover:bg-[#F5F8F8] disabled:opacity-35 dark:border-[#1E353A] dark:text-[#EBF7F5]"
            >
              <Undo2 className="h-3.5 w-3.5" aria-hidden="true" />
            </button>
            <button
              type="button"
              onClick={handleRedo}
              disabled={redoStack.length === 0}
              aria-label="Làm lại"
              title="Làm lại"
              className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg border border-[#DCE7E6] text-[#152B30] hover:bg-[#F5F8F8] disabled:opacity-35 dark:border-[#1E353A] dark:text-[#EBF7F5]"
            >
              <Redo2 className="h-3.5 w-3.5" aria-hidden="true" />
            </button>

            <button
              type="button"
              data-testid="cert-preview-btn"
              onClick={() => setPreviewOpen(true)}
              className="inline-flex min-h-[32px] shrink-0 items-center gap-1 rounded-lg border border-[#DCE7E6] bg-white px-2 text-[11px] font-semibold text-[#152B30] hover:border-[#009E8F] hover:text-[#009E8F] whitespace-nowrap sm:min-h-[34px] sm:px-2.5 sm:text-xs dark:border-[#1E353A] dark:bg-[#13252A] dark:text-[#EBF7F5]"
            >
              <Eye className="h-3.5 w-3.5" aria-hidden="true" />
              <span>Xem trước</span>
            </button>

            <button
              type="button"
              data-testid="cert-save-btn"
              onClick={handleSave}
              className="inline-flex min-h-[32px] shrink-0 items-center gap-1 rounded-lg border border-[#DCE7E6] bg-white px-2 text-[11px] font-semibold text-[#152B30] hover:border-[#009E8F] hover:text-[#009E8F] whitespace-nowrap sm:min-h-[34px] sm:px-2.5 sm:text-xs dark:border-[#1E353A] dark:bg-[#13252A] dark:text-[#EBF7F5]"
            >
              <Save className="h-3.5 w-3.5" aria-hidden="true" />
              <span>Lưu</span>
            </button>

            <button
              type="button"
              disabled={isExporting}
              onClick={handleExportPng}
              className="inline-flex min-h-[32px] shrink-0 items-center gap-1 rounded-lg border border-[#DCE7E6] bg-white px-2 text-[11px] font-semibold text-[#152B30] hover:border-[#009E8F] disabled:opacity-50 whitespace-nowrap sm:min-h-[34px] sm:px-2.5 sm:text-xs dark:border-[#1E353A] dark:bg-[#13252A] dark:text-[#EBF7F5]"
            >
              <Download className="h-3.5 w-3.5" aria-hidden="true" />
              <span>PNG</span>
            </button>

            <button
              type="button"
              disabled={isExporting}
              onClick={handleExportPdf}
              className="inline-flex min-h-[32px] shrink-0 items-center gap-1 rounded-lg border border-[#DCE7E6] bg-white px-2 text-[11px] font-semibold text-[#152B30] hover:border-[#009E8F] disabled:opacity-50 whitespace-nowrap sm:min-h-[34px] sm:px-2.5 sm:text-xs dark:border-[#1E353A] dark:bg-[#13252A] dark:text-[#EBF7F5]"
            >
              <FileDown className="h-3.5 w-3.5" aria-hidden="true" />
              <span>PDF</span>
            </button>

            <button
              type="button"
              data-testid="cert-print-btn"
              disabled={isExporting}
              onClick={handleDirectPrint}
              className="inline-flex min-h-[32px] shrink-0 items-center gap-1 rounded-lg bg-[#009E8F] px-2.5 text-[11px] font-semibold text-white hover:bg-[#008679] disabled:opacity-50 whitespace-nowrap sm:min-h-[34px] sm:px-3 sm:text-xs"
            >
              <Printer className="h-3.5 w-3.5" aria-hidden="true" />
              <span>In trực tiếp</span>
            </button>
          </div>
        </div>

        {/* Inline transient feedback notice */}
        {statusMessage && (
          <div
            role="status"
            className="mt-2 flex items-center gap-1.5 rounded-lg bg-[#EBF7F5] px-2.5 py-1.5 text-xs font-medium text-[#007E72] dark:bg-[#133034] dark:text-[#22D7BE]"
          >
            <Check className="h-3.5 w-3.5 shrink-0" aria-hidden="true" />
            <span>{statusMessage}</span>
          </div>
        )}
      </div>

      {/* Mobile View Switcher (Canvas vs Studio Tools) */}
      <div className="grid grid-cols-2 gap-1 rounded-xl border border-[#DCE7E6] bg-white p-1 lg:hidden dark:border-[#1E353A] dark:bg-[#101F23]">
        <button
          type="button"
          onClick={() => setMobileView('canvas')}
          className={`min-h-[34px] rounded-lg text-xs font-semibold transition-colors ${
            mobileView === 'canvas'
              ? 'bg-[#009E8F] text-white'
              : 'text-[#526C72] dark:text-[#93B0B5]'
          }`}
        >
          Khung thiết kế
        </button>
        <button
          type="button"
          onClick={() => setMobileView('tools')}
          className={`min-h-[34px] rounded-lg text-xs font-semibold transition-colors ${
            mobileView === 'tools'
              ? 'bg-[#009E8F] text-white'
              : 'text-[#526C72] dark:text-[#93B0B5]'
          }`}
        >
          Mẫu · Nền · Chỉnh ô
        </button>
      </div>

      {/* Main 2-Column Studio Workspace */}
      <div className="grid grid-cols-1 items-start gap-3 lg:grid-cols-[minmax(0,1fr)_350px] lg:gap-4">
        {/* LEFT: Interactive Certificate Canvas Stage */}
        <section
          aria-label="Vùng thiết kế giấy khen"
          className={`${
            mobileView === 'canvas' ? 'block' : 'hidden lg:block'
          } overflow-hidden rounded-xl border border-[#DCE7E6] bg-white sm:rounded-2xl dark:border-[#1E353A] dark:bg-[#101F23]`}
        >
          {/* Canvas Sub-Toolbar: Front/Back tabs + Quick Insert + Paper Specs */}
          <div className="flex flex-wrap items-center justify-between gap-2 border-b border-[#DCE7E6] bg-[#F8FBFB] px-2.5 py-2 sm:px-3.5 dark:border-[#1E353A] dark:bg-[#0D1A1E]">
            <div className="flex items-center gap-1.5">
              {design.sideMode === 'double' ? (
                <div
                  role="tablist"
                  aria-label="Chọn mặt giấy khen"
                  className="inline-flex rounded-lg border border-[#DCE7E6] bg-white p-0.5 dark:border-[#1E353A] dark:bg-[#101F23]"
                >
                  <button
                    type="button"
                    role="tab"
                    data-testid="cert-side-tab-front"
                    aria-selected={activeSide === 'front'}
                    onClick={() => {
                      setActiveSide('front');
                      setSelectedId(null);
                    }}
                    className={`min-h-[28px] rounded-md px-2.5 text-xs font-semibold whitespace-nowrap ${
                      activeSide === 'front'
                        ? 'bg-[#009E8F] text-white'
                        : 'text-[#526C72] hover:text-[#152B30] dark:text-[#93B0B5]'
                    }`}
                  >
                    Mặt trước
                  </button>
                  <button
                    type="button"
                    role="tab"
                    data-testid="cert-side-tab-back"
                    aria-selected={activeSide === 'back'}
                    onClick={() => {
                      setActiveSide('back');
                      setSelectedId(null);
                    }}
                    className={`min-h-[28px] rounded-md px-2.5 text-xs font-semibold whitespace-nowrap ${
                      activeSide === 'back'
                        ? 'bg-[#009E8F] text-white'
                        : 'text-[#526C72] hover:text-[#152B30] dark:text-[#93B0B5]'
                    }`}
                  >
                    Mặt sau
                  </button>
                </div>
              ) : (
                <span className="text-xs font-bold text-[#152B30] dark:text-[#EBF7F5]">
                  Mặt trước (1 mặt)
                </span>
              )}

              <span className="hidden font-mono-num text-[11px] text-[#526C72] sm:inline dark:text-[#86A5AB]">
                {dims.label}
              </span>
            </div>

            {/* Quick canvas add buttons */}
            <div className="flex items-center gap-1.5">
              {activeBgSrc && (
                <button
                  type="button"
                  data-testid="cert-toggle-bg-edit-btn"
                  aria-pressed={isBgSelected}
                  onClick={() => {
                    if (isBgSelected) {
                      setSelectedId(null);
                    } else {
                      setSelectedId(BACKGROUND_LAYER_ID);
                      setInspectorTab('background');
                    }
                  }}
                  className={`inline-flex min-h-[28px] items-center gap-1 rounded-lg border px-2 text-[11px] font-semibold transition-colors whitespace-nowrap ${
                    isBgSelected
                      ? 'border-[#009E8F] bg-[#009E8F] text-white'
                      : 'border-[#DCE7E6] bg-white text-[#152B30] hover:border-[#009E8F] hover:text-[#009E8F] dark:border-[#1E353A] dark:bg-[#13252A] dark:text-[#EBF7F5]'
                  }`}
                >
                  <Move className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>{isBgSelected ? 'Xong phôi' : 'Chỉnh phôi'}</span>
                </button>
              )}
              <button
                type="button"
                data-testid="cert-quick-add-text-btn"
                onClick={() => handleAddText('body')}
                className="inline-flex min-h-[28px] items-center gap-1 rounded-lg border border-[#DCE7E6] bg-white px-2 text-[11px] font-semibold text-[#152B30] hover:border-[#009E8F] hover:text-[#009E8F] whitespace-nowrap dark:border-[#1E353A] dark:bg-[#13252A] dark:text-[#EBF7F5]"
              >
                <Type className="h-3.5 w-3.5" aria-hidden="true" />
                <span>+ Chữ</span>
              </button>
              <button
                type="button"
                data-testid="cert-quick-add-image-btn"
                onClick={() => quickImgUploadRef.current?.click()}
                className="inline-flex min-h-[28px] items-center gap-1 rounded-lg border border-[#DCE7E6] bg-white px-2 text-[11px] font-semibold text-[#152B30] hover:border-[#009E8F] hover:text-[#009E8F] whitespace-nowrap dark:border-[#1E353A] dark:bg-[#13252A] dark:text-[#EBF7F5]"
              >
                <ImagePlus className="h-3.5 w-3.5" aria-hidden="true" />
                <span>+ Ảnh</span>
              </button>
              <button
                type="button"
                onClick={() => handleApplyTemplate('cert-co-quan-hanh-chinh')}
                aria-label="Khôi phục mẫu mặc định"
                title="Khôi phục mẫu mặc định"
                className="flex h-7 w-7 items-center justify-center rounded-lg border border-[#DCE7E6] bg-white text-[#526C72] hover:text-[#152B30] dark:border-[#1E353A] dark:bg-[#13252A] dark:text-[#93B0B5]"
              >
                <RotateCcw className="h-3.5 w-3.5" aria-hidden="true" />
              </button>
            </div>
          </div>

          {/* Canvas Workspace Surface */}
          <div
            onClick={() => {
              if (isBgSelected) setSelectedId(null);
            }}
            className="bg-[#E6EFEE] px-3 py-4 sm:px-6 sm:py-6 dark:bg-[#0B1518]"
          >
            <InvitationCanvasEditor
              side={currentSideDesign}
              paperSize={design.paperSize}
              orientation={design.orientation}
              assetMap={assetMap}
              backgroundPresets={CERTIFICATE_BACKGROUND_PRESETS}
              subjectLabel="giấy khen"
              selectedId={selectedId}
              onSelectElement={handleSelectElement}
              onUpdateElement={handleUpdateElement}
              onUpdateBackgroundTransform={handleUpdateBackgroundTransform}
              onResetBackgroundTransform={handleResetBackgroundTransform}
              onReplaceBackgroundClick={() => quickBgUploadRef.current?.click()}
              onDuplicateElement={handleDuplicateElement}
              onDeleteElement={handleDeleteElement}
              onReorderElement={handleReorderElement}
            />

            <p className="mt-3 text-center text-[11px] text-[#526C72] dark:text-[#86A5AB]">
              {isBgSelected
                ? 'Đang chỉnh phôi / ảnh nền — kéo để di chuyển, kéo 8 chấm tròn để đổi cỡ, bấm Xong hoặc phím Esc để hoàn tất'
                : 'Kéo thả ô chữ, logo hoặc phôi tải lên để di chuyển · Kéo chấm tròn ở viền để đổi cỡ · Nhấp đúp vào chữ để sửa nhanh'}
            </p>
          </div>
        </section>

        {/* RIGHT: Studio Inspector Panel */}
        <aside
          aria-label="Công cụ tuỳ biến giấy khen"
          className={mobileView === 'tools' ? 'block' : 'hidden lg:block'}
        >
          <CertificateInspectorPanel
            activeTab={inspectorTab}
            onChangeTab={setInspectorTab}
            orientation={design.orientation}
            side={currentSideDesign}
            selectedElement={selectedElement}
            isBgSelected={isBgSelected}
            savedCertificates={savedCertificates}
            onApplyTemplate={handleApplyTemplate}
            onLoadSaved={(rec) => {
              commitDesign(rec);
              setActiveSide('front');
              setSelectedId(null);
              setMobileView('canvas');
              showToast(`Đã mở giấy khen: ${rec.title}`);
            }}
            onDeleteSaved={onDeleteCertificate}
            onUpdateSide={handleUpdateSidePatch}
            onUploadBackground={handleUploadBackground}
            onToggleSelectBg={() => {
              if (isBgSelected) {
                setSelectedId(null);
              } else {
                setSelectedId(BACKGROUND_LAYER_ID);
                setMobileView('canvas');
              }
            }}
            onUpdateBackgroundTransform={handleUpdateBackgroundTransform}
            onResetBackgroundTransform={handleResetBackgroundTransform}
            onClearCustomBackground={handleClearCustomBackground}
            onAddText={handleAddText}
            onUploadIllustration={handleUploadIllustration}
            onAddClipart={handleAddClipart}
            onSelectElement={(id) => {
              setSelectedId(id);
              if (id) setMobileView('canvas');
            }}
            onUpdateElement={handleUpdateElement}
            onReplaceImageElement={handleReplaceImageElement}
            onDuplicateElement={handleDuplicateElement}
            onDeleteElement={handleDeleteElement}
            onReorderElement={handleReorderElement}
          />
        </aside>
      </div>

      {/* Fullscreen Preview Modal */}
      {previewOpen && (
        <InvitationPreviewModal
          design={design}
          assetMap={assetMap}
          backgroundPresets={CERTIFICATE_BACKGROUND_PRESETS}
          entityLabel="giấy khen"
          isExporting={isExporting}
          onClose={() => setPreviewOpen(false)}
          onPrint={handleDirectPrint}
          onExportPdf={handleExportPdf}
          onExportPng={handleExportPng}
        />
      )}
    </div>
  );
};
