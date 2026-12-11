import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  ArrowDown,
  ArrowUp,
  Camera,
  CameraOff,
  Check,
  CheckCircle2,
  Copy,
  Download,
  Eye,
  EyeOff,
  FilePlus2,
  FileSpreadsheet,
  FileText,
  Layers,
  Loader2,
  RotateCw,
  Save,
  ScanLine,
  ScanText,
  Sparkles,
  SwitchCamera,
  Trash2,
  Upload,
} from 'lucide-react';
import type {
  OcrEngineMode,
  OcrExtractedTable,
  OcrLanguageMode,
  OcrPresetMode,
  SavedScanBatch,
  ScanFilterMode,
  ScannedPage,
} from '../../types/office';
import {
  createSampleScanPageDataUrl,
  processScannedDocumentImage,
} from '../../lib/office/scanProcessor';
import {
  buildSearchablePdfFromScannedPages,
  dataUrlToImageBytes,
  exportOcrPagesToDocx,
  exportOcrTablesToXlsx,
  mergePagesOcrText,
} from '../../lib/office/ocrHelpers';
import {
  buildA4PdfFromImages,
  triggerBlobDownload,
  triggerBytesDownload,
} from '../../lib/office/officeExports';
import {
  loadVietnameseSearchablePdfFont,
  runOcrOnScannedPage,
  type OcrProgressUpdate,
} from '../../services/ocr/ocrService';
import { OcrResultPanel } from './OcrResultPanel';

interface DocumentScanScreenProps {
  savedBatches: SavedScanBatch[];
  onSaveBatch: (batch: SavedScanBatch) => void;
  onDeleteBatch: (id: string) => void;
}

const DEFAULT_DOC_TITLE = 'Tài liệu scan THNS52';

export const DocumentScanScreen: React.FC<DocumentScanScreenProps> = ({
  savedBatches,
  onSaveBatch,
  onDeleteBatch,
}) => {
  const [docTitle, setDocTitle] = useState<string>(DEFAULT_DOC_TITLE);
  const [pages, setPages] = useState<ScannedPage[]>([]);
  const [selectedId, setSelectedId] = useState<string | null>(null);
  const [cameraActive, setCameraActive] = useState<boolean>(false);
  const [cameraFacing, setCameraFacing] = useState<'environment' | 'user'>('environment');
  const [cameraError, setCameraError] = useState<string | null>(null);
  const [statusMessage, setStatusMessage] = useState<string | null>(null);
  const [busy, setBusy] = useState<boolean>(false);

  // OCR configuration & live UI state
  const [ocrEngine, setOcrEngine] = useState<OcrEngineMode>('offline');
  const [ocrMode, setOcrMode] = useState<OcrPresetMode>('standard');
  const [ocrLanguage, setOcrLanguage] = useState<OcrLanguageMode>('vi+en');
  const [autoOcrOnAdd, setAutoOcrOnAdd] = useState<boolean>(false);
  const [embedSearchableLayer, setEmbedSearchableLayer] = useState<boolean>(true);
  const [showOcrOverlay, setShowOcrOverlay] = useState<boolean>(true);
  const [mobilePane, setMobilePane] = useState<'image' | 'ocr'>('image');
  const [ocrProgress, setOcrProgress] = useState<OcrProgressUpdate | null>(null);
  const [batchOcrRunning, setBatchOcrRunning] = useState<boolean>(false);
  const [copiedAll, setCopiedAll] = useState<boolean>(false);

  const videoRef = useRef<HTMLVideoElement>(null);
  const streamRef = useRef<MediaStream | null>(null);
  const uploadRef = useRef<HTMLInputElement>(null);

  const selectedPage = pages.find((p) => p.id === selectedId) ?? pages[0] ?? null;

  const ocrReadyCount = useMemo(
    () => pages.filter((p) => p.ocr && p.ocr.fullText.trim().length > 0).length,
    [pages]
  );

  const allExtractedTables = useMemo<OcrExtractedTable[]>(
    () => pages.flatMap((p) => p.ocr?.tables ?? []),
    [pages]
  );

  const selectedOverlayBlocks = useMemo(
    () => (selectedPage?.ocr?.blocks ?? []).filter((b) => Boolean(b.bbox)),
    [selectedPage]
  );

  const stopCamera = () => {
    if (streamRef.current) {
      streamRef.current.getTracks().forEach((t) => t.stop());
      streamRef.current = null;
    }
    setCameraActive(false);
  };

  useEffect(() => {
    return () => {
      if (streamRef.current) {
        streamRef.current.getTracks().forEach((t) => t.stop());
      }
    };
  }, []);

  const startCamera = async (facing: 'environment' | 'user' = cameraFacing) => {
    setCameraError(null);
    stopCamera();
    if (!navigator.mediaDevices?.getUserMedia) {
      setCameraError(
        'Trình duyệt hiện tại chưa hỗ trợ truy cập camera. Bạn có thể tải ảnh tài liệu từ thiết bị.'
      );
      return;
    }
    try {
      const stream = await navigator.mediaDevices.getUserMedia({
        video: {
          facingMode: { ideal: facing },
          width: { ideal: 1920 },
          height: { ideal: 1080 },
        },
        audio: false,
      });
      streamRef.current = stream;
      setCameraFacing(facing);
      setCameraActive(true);
      requestAnimationFrame(() => {
        if (videoRef.current) {
          videoRef.current.srcObject = stream;
          videoRef.current.play().catch(() => undefined);
        }
      });
    } catch {
      setCameraError(
        'Không thể mở camera (chưa cấp quyền hoặc thiết bị không có camera). Hãy dùng nút Tải ảnh hoặc Trang mẫu.'
      );
    }
  };

  const executeOcrForPage = async (
    targetPage: ScannedPage,
    overrideEngine?: OcrEngineMode
  ): Promise<boolean> => {
    const activeEngine = overrideEngine ?? ocrEngine;
    setPages((prev) =>
      prev.map((p) =>
        p.id === targetPage.id
          ? { ...p, ocrStatus: 'processing', ocrError: undefined }
          : p
      )
    );
    setOcrProgress({ percent: 15, label: 'Đang chuẩn bị ảnh tài liệu...' });

    try {
      const result = await runOcrOnScannedPage(
        targetPage.processedDataUrl,
        {
          engine: activeEngine,
          mode: ocrMode,
          language: ocrLanguage,
        },
        (update) => setOcrProgress(update)
      );

      setPages((prev) =>
        prev.map((p) =>
          p.id === targetPage.id
            ? {
                ...p,
                ocr: result,
                ocrStatus: 'done',
                ocrError: undefined,
              }
            : p
        )
      );

      if (result.suggestedTitle && docTitle === DEFAULT_DOC_TITLE) {
        setDocTitle(result.suggestedTitle);
      }

      setStatusMessage(
        `Đã OCR "${targetPage.name}" (${result.documentType} · độ rõ ${result.confidence}%${
          result.tables.length > 0 ? ` · ${result.tables.length} bảng` : ''
        }).`
      );
      setMobilePane('ocr');
      return true;
    } catch (err) {
      const message =
        err instanceof Error ? err.message : 'Không thể nhận diện văn bản trên trang này.';
      setPages((prev) =>
        prev.map((p) =>
          p.id === targetPage.id
            ? { ...p, ocrStatus: 'error', ocrError: message }
            : p
        )
      );
      setStatusMessage(message);
      setMobilePane('ocr');
      return false;
    } finally {
      setOcrProgress(null);
    }
  };

  const appendImageAsScannedPage = async (rawDataUrl: string, label: string) => {
    setBusy(true);
    let createdPage: ScannedPage | null = null;
    try {
      const processed = await processScannedDocumentImage(rawDataUrl, 'document', 0);
      const newPage: ScannedPage = {
        id: `scan-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
        name: label,
        originalDataUrl: rawDataUrl,
        processedDataUrl: processed.dataUrl,
        filter: 'document',
        rotationDeg: 0,
        width: processed.width,
        height: processed.height,
        createdAt: Date.now(),
        ocrStatus: 'idle',
      };
      createdPage = newPage;
      setPages((prev) => [...prev, newPage]);
      setSelectedId(newPage.id);
      setStatusMessage(
        autoOcrOnAdd
          ? `Đã thêm "${label}", đang tự động nhận diện chữ OCR...`
          : `Đã thêm "${label}" với bộ lọc rõ nét. Bấm "Nhận diện chữ (OCR)" để trích xuất văn bản.`
      );
    } finally {
      setBusy(false);
    }

    if (createdPage && autoOcrOnAdd) {
      await executeOcrForPage(createdPage);
    }
  };

  const handleCaptureFromCamera = async () => {
    if (!videoRef.current) return;
    const video = videoRef.current;
    if (!video.videoWidth || !video.videoHeight) return;
    const canvas = document.createElement('canvas');
    canvas.width = video.videoWidth;
    canvas.height = video.videoHeight;
    const ctx = canvas.getContext('2d');
    if (!ctx) return;
    ctx.drawImage(video, 0, 0);
    await appendImageAsScannedPage(
      canvas.toDataURL('image/jpeg', 0.92),
      `Trang scan ${pages.length + 1}`
    );
  };

  const handleUploadImages = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = Array.from(e.target.files ?? []);
    e.target.value = '';
    for (let i = 0; i < files.length; i++) {
      const file = files[i];
      const dataUrl = await new Promise<string>((resolve, reject) => {
        const reader = new FileReader();
        reader.onload = () => resolve(String(reader.result));
        reader.onerror = () => reject(new Error('Lỗi đọc ảnh'));
        reader.readAsDataURL(file);
      });
      await appendImageAsScannedPage(dataUrl, file.name.replace(/\.[^.]+$/, ''));
    }
  };

  const handleAddSamplePage = async () => {
    const nextNum = pages.length + 1;
    const sampleUrl = createSampleScanPageDataUrl(nextNum);
    const label =
      nextNum % 2 === 0
        ? `Bảng kê chứng từ - Trang ${nextNum}`
        : `Biên bản bàn giao - Trang ${nextNum}`;
    await appendImageAsScannedPage(sampleUrl, label);
  };

  const updateSelectedPage = async (nextFilter: ScanFilterMode, nextRotation: number) => {
    if (!selectedPage) return;
    setBusy(true);
    try {
      const result = await processScannedDocumentImage(
        selectedPage.originalDataUrl,
        nextFilter,
        nextRotation
      );
      const rotationChanged = nextRotation !== selectedPage.rotationDeg;
      setPages((prev) =>
        prev.map((p) =>
          p.id === selectedPage.id
            ? {
                ...p,
                filter: nextFilter,
                rotationDeg: nextRotation,
                processedDataUrl: result.dataUrl,
                width: result.width,
                height: result.height,
                // If user rotated page, clear stale overlay bboxes until re-OCR
                ocr:
                  rotationChanged && p.ocr
                    ? { ...p.ocr, blocks: p.ocr.blocks.map((b) => ({ ...b, bbox: undefined })) }
                    : p.ocr,
              }
            : p
        )
      );
    } finally {
      setBusy(false);
    }
  };

  const handleUpdateSelectedOcrText = (nextText: string) => {
    if (!selectedPage || !selectedPage.ocr) return;
    setPages((prev) =>
      prev.map((p) =>
        p.id === selectedPage.id && p.ocr
          ? { ...p, ocr: { ...p.ocr, fullText: nextText } }
          : p
      )
    );
  };

  const handleRunOcrAllPages = async () => {
    if (pages.length === 0 || batchOcrRunning) return;
    const targets = pages.filter((p) => p.ocrStatus !== 'done');
    const queue = targets.length > 0 ? targets : pages;
    setBatchOcrRunning(true);
    let okCount = 0;
    try {
      for (const page of queue) {
        setSelectedId(page.id);
        const ok = await executeOcrForPage(page);
        if (ok) okCount += 1;
      }
      setStatusMessage(
        `Hoàn tất OCR hàng loạt: ${okCount}/${queue.length} trang nhận diện thành công.`
      );
    } finally {
      setBatchOcrRunning(false);
    }
  };

  const movePage = (index: number, delta: -1 | 1) => {
    const target = index + delta;
    if (target < 0 || target >= pages.length) return;
    setPages((prev) => {
      const copy = [...prev];
      const [item] = copy.splice(index, 1);
      copy.splice(target, 0, item);
      return copy;
    });
  };

  const handleExportMergedPdf = async () => {
    if (pages.length === 0) return;
    setBusy(true);
    try {
      const safeName = docTitle.trim().replace(/\s+/g, '_') || 'scan_thns52';
      const shouldEmbedOcr = embedSearchableLayer && ocrReadyCount > 0;

      if (shouldEmbedOcr) {
        const fontBytes = await loadVietnameseSearchablePdfFont();
        const inputs = pages.map((p) => {
          const { bytes, imageType } = dataUrlToImageBytes(p.processedDataUrl);
          return {
            imageBytes: bytes,
            imageType,
            ocr: p.ocr,
          };
        });
        const pdfBytes = await buildSearchablePdfFromScannedPages(inputs, fontBytes);
        triggerBytesDownload(pdfBytes, `${safeName}_OCR.pdf`, 'application/pdf');
        setStatusMessage(
          `Đã xuất PDF có lớp văn bản OCR (${pages.length} trang · ${ocrReadyCount} trang có chữ tìm & chọn được).`
        );
      } else {
        const pdfBytes = await buildA4PdfFromImages(pages.map((p) => p.processedDataUrl));
        triggerBytesDownload(pdfBytes, `${safeName}.pdf`, 'application/pdf');
        setStatusMessage(`Đã ghép ${pages.length} trang scan thành tệp PDF chuẩn A4.`);
      }
    } finally {
      setBusy(false);
    }
  };

  const handleExportAllOcrDocx = async () => {
    if (ocrReadyCount === 0) return;
    setBusy(true);
    try {
      const blob = await exportOcrPagesToDocx(
        docTitle.trim() || 'Tài liệu OCR THNS52',
        pages.map((p) => ({ name: p.name, ocr: p.ocr }))
      );
      const safeName = docTitle.trim().replace(/\s+/g, '_') || 'scan_ocr_thns52';
      triggerBlobDownload(blob, `${safeName}_OCR.docx`);
      setStatusMessage(`Đã xuất toàn bộ văn bản OCR (${ocrReadyCount} trang) sang Word (.docx).`);
    } finally {
      setBusy(false);
    }
  };

  const handleExportAllOcrTablesXlsx = () => {
    if (allExtractedTables.length === 0) return;
    const blob = exportOcrTablesToXlsx(allExtractedTables);
    const safeName = docTitle.trim().replace(/\s+/g, '_') || 'scan_bang_ocr';
    triggerBlobDownload(blob, `${safeName}_Bang_OCR.xlsx`);
    setStatusMessage(`Đã xuất ${allExtractedTables.length} bảng biểu OCR sang Excel (.xlsx).`);
  };

  const handleCopyAllOcrText = async () => {
    const merged = mergePagesOcrText(
      pages.map((p) => ({ name: p.name, ocrText: p.ocr?.fullText }))
    );
    if (!merged) return;
    try {
      await navigator.clipboard.writeText(merged);
      setCopiedAll(true);
      setStatusMessage(`Đã sao chép văn bản OCR của ${ocrReadyCount} trang vào bộ nhớ tạm.`);
      setTimeout(() => setCopiedAll(false), 1800);
    } catch {
      setStatusMessage('Không thể truy cập bộ nhớ tạm trên trình duyệt này.');
    }
  };

  const handleDownloadCurrentImage = async () => {
    if (!selectedPage) return;
    const blob = await fetch(selectedPage.processedDataUrl).then((r) => r.blob());
    triggerBlobDownload(blob, `${selectedPage.name.replace(/\s+/g, '_')}.jpg`);
  };

  const handleSaveBatchToLibrary = () => {
    if (pages.length === 0) return;
    const mergedPreview = mergePagesOcrText(
      pages.map((p) => ({ name: p.name, ocrText: p.ocr?.fullText }))
    ).slice(0, 220);

    const batch: SavedScanBatch = {
      id: `scan-batch-${Date.now()}`,
      title: docTitle.trim() || `Bộ scan ${new Date().toLocaleDateString('vi-VN')}`,
      pageCount: pages.length,
      thumbnailDataUrl: pages[0].processedDataUrl,
      ocrPageCount: ocrReadyCount,
      ocrTextPreview: mergedPreview || undefined,
      createdAt: Date.now(),
      updatedAt: Date.now(),
    };
    onSaveBatch(batch);
    setStatusMessage(
      `Đã lưu bộ scan "${batch.title}" (${batch.pageCount} trang${
        ocrReadyCount > 0 ? `, ${ocrReadyCount} trang đã OCR` : ''
      }).`
    );
  };

  const filterButtons: Array<{ id: ScanFilterMode; label: string }> = [
    { id: 'original', label: 'Gốc' },
    { id: 'document', label: 'Rõ nét' },
    { id: 'bw', label: 'Đen trắng' },
    { id: 'grayscale', label: 'Xám' },
  ];

  const isSelectedProcessing = selectedPage?.ocrStatus === 'processing';

  return (
    <div className="mx-auto max-w-7xl space-y-2.5 px-2.5 py-2.5 sm:space-y-4 sm:px-5 sm:py-4 lg:space-y-5 lg:px-8 lg:py-5">
      {/* Compact Header & Capture Actions */}
      <div className="flex flex-col gap-2 sm:flex-row sm:items-center sm:justify-between sm:gap-3">
        <div className="hidden lg:block">
          <h1 className="text-xl font-bold tracking-tight text-[#152B30] dark:text-[#EBF7F5]">
            Scan &amp; OCR Tài Liệu
          </h1>
          <p className="text-xs text-[#526C72] dark:text-[#93B0B5]">
            Chụp tài liệu, nhận diện chữ tiếng Việt &amp; bảng biểu, xuất PDF tìm được chữ và Word/Excel
          </p>
        </div>

        <div className="grid grid-cols-3 gap-1.5 sm:flex sm:items-center sm:gap-2">
          {!cameraActive ? (
            <button
              type="button"
              onClick={() => startCamera('environment')}
              className="inline-flex min-h-[36px] items-center justify-center gap-1 rounded-lg bg-[#009E8F] px-2.5 text-xs font-semibold text-white hover:bg-[#008679] active:scale-[0.98] sm:min-h-[40px] sm:gap-1.5 sm:rounded-xl sm:px-3.5 sm:text-sm whitespace-nowrap"
            >
              <Camera className="h-3.5 w-3.5 shrink-0 sm:h-4 sm:w-4" aria-hidden="true" />
              <span>Camera</span>
            </button>
          ) : (
            <button
              type="button"
              onClick={stopCamera}
              className="inline-flex min-h-[36px] items-center justify-center gap-1 rounded-lg border border-[#DC3545]/40 bg-[#DC3545]/10 px-2.5 text-xs font-semibold text-[#DC3545] sm:min-h-[40px] sm:gap-1.5 sm:rounded-xl sm:px-3.5 sm:text-sm whitespace-nowrap"
            >
              <CameraOff className="h-3.5 w-3.5 shrink-0 sm:h-4 sm:w-4" aria-hidden="true" />
              <span>Tắt Cam</span>
            </button>
          )}

          <button
            type="button"
            onClick={() => uploadRef.current?.click()}
            className="inline-flex min-h-[36px] items-center justify-center gap-1 rounded-lg border border-[#DCE7E6] bg-white px-2.5 text-xs font-semibold text-[#152B30] hover:bg-[#EBF5F3] active:scale-[0.98] sm:min-h-[40px] sm:gap-1.5 sm:rounded-xl sm:px-3.5 sm:text-sm whitespace-nowrap dark:border-[#1E353A] dark:bg-[#101F23] dark:text-[#EBF7F5] dark:hover:bg-[#172D32]"
          >
            <Upload className="h-3.5 w-3.5 shrink-0 text-[#009E8F] sm:h-4 sm:w-4" aria-hidden="true" />
            <span>Tải ảnh</span>
          </button>

          <button
            type="button"
            onClick={handleAddSamplePage}
            className="inline-flex min-h-[36px] items-center justify-center gap-1 rounded-lg border border-[#DCE7E6] bg-white px-2.5 text-xs font-semibold text-[#152B30] hover:bg-[#EBF5F3] active:scale-[0.98] sm:min-h-[40px] sm:gap-1.5 sm:rounded-xl sm:px-3.5 sm:text-sm whitespace-nowrap dark:border-[#1E353A] dark:bg-[#101F23] dark:text-[#EBF7F5] dark:hover:bg-[#172D32]"
          >
            <FilePlus2 className="h-3.5 w-3.5 shrink-0 text-[#009E8F] sm:h-4 sm:w-4" aria-hidden="true" />
            <span>Trang mẫu</span>
          </button>

          <input
            ref={uploadRef}
            type="file"
            accept="image/*"
            multiple
            onChange={handleUploadImages}
            className="hidden"
            aria-label="Chọn ảnh giấy tờ để scan"
          />
        </div>
      </div>

      {/* Compact OCR Configuration Bar */}
      <section
        aria-label="Cấu hình nhận diện OCR"
        className="flex flex-wrap items-center justify-between gap-2 rounded-xl border border-[#DCE7E6] bg-white px-2.5 py-2 sm:rounded-2xl sm:px-3.5 sm:py-2.5 dark:border-[#1E353A] dark:bg-[#101F23]"
      >
        <div className="flex flex-wrap items-center gap-1.5 sm:gap-2">
          <div className="flex items-center gap-1.5">
            <span className="text-[11px] font-semibold text-[#526C72] dark:text-[#93B0B5]">
              OCR:
            </span>
            <div className="inline-flex rounded-lg border border-[#DCE7E6] bg-[#F5F8F8] p-0.5 dark:border-[#1E353A] dark:bg-[#0D1A1E]">
              <button
                type="button"
                onClick={() => setOcrEngine('offline')}
                className={`rounded-md px-2 py-0.5 text-[11px] font-semibold transition-colors whitespace-nowrap sm:px-2.5 sm:py-1 sm:text-xs ${
                  ocrEngine === 'offline'
                    ? 'bg-[#009E8F] text-white'
                    : 'text-[#314A50] hover:text-[#152B30] dark:text-[#B9D0D4]'
                }`}
              >
                Offline
              </button>
              <button
                type="button"
                onClick={() => setOcrEngine('ai')}
                className={`rounded-md px-2 py-0.5 text-[11px] font-semibold transition-colors whitespace-nowrap sm:px-2.5 sm:py-1 sm:text-xs ${
                  ocrEngine === 'ai'
                    ? 'bg-[#009E8F] text-white'
                    : 'text-[#314A50] hover:text-[#152B30] dark:text-[#B9D0D4]'
                }`}
              >
                AI Vision
              </button>
            </div>
          </div>

          <label className="flex items-center gap-1 text-xs">
            <span className="hidden text-[11px] font-semibold text-[#526C72] sm:inline dark:text-[#93B0B5]">
              Chế độ:
            </span>
            <select
              aria-label="Chế độ nhận diện OCR"
              value={ocrMode}
              onChange={(e) => setOcrMode(e.target.value as OcrPresetMode)}
              className="h-7 rounded-lg border border-[#DCE7E6] bg-[#F5F8F8] px-1.5 text-[11px] font-medium text-[#152B30] sm:h-8 sm:px-2 sm:text-xs dark:border-[#1E353A] dark:bg-[#0D1A1E] dark:text-[#EBF7F5]"
            >
              <option value="standard">Văn bản chuẩn</option>
              <option value="layout">Giữ bố cục &amp; bảng</option>
              <option value="handwriting">Chữ viết tay</option>
            </select>
          </label>

          <label className="flex items-center gap-1 text-xs">
            <span className="hidden text-[11px] font-semibold text-[#526C72] sm:inline dark:text-[#93B0B5]">
              Ngôn ngữ:
            </span>
            <select
              aria-label="Ngôn ngữ nhận diện OCR"
              value={ocrLanguage}
              onChange={(e) => setOcrLanguage(e.target.value as OcrLanguageMode)}
              className="h-7 rounded-lg border border-[#DCE7E6] bg-[#F5F8F8] px-1.5 text-[11px] font-medium text-[#152B30] sm:h-8 sm:px-2 sm:text-xs dark:border-[#1E353A] dark:bg-[#0D1A1E] dark:text-[#EBF7F5]"
            >
              <option value="vi+en">Việt + Anh</option>
              <option value="vi">Tiếng Việt</option>
              <option value="en">Tiếng Anh</option>
            </select>
          </label>
        </div>

        <label className="inline-flex cursor-pointer items-center gap-1.5 text-[11px] font-medium text-[#314A50] sm:text-xs dark:text-[#B9D0D4]">
          <input
            type="checkbox"
            checked={autoOcrOnAdd}
            onChange={(e) => setAutoOcrOnAdd(e.target.checked)}
            className="h-3.5 w-3.5 rounded border-[#CBDAD9] accent-[#009E8F] sm:h-4 sm:w-4"
          />
          <span>Tự động OCR</span>
        </label>
      </section>

      {cameraError && (
        <div
          role="alert"
          className="rounded-lg border border-[#D97706]/40 bg-[#D97706]/10 px-3 py-2 text-xs text-[#92400E] sm:rounded-xl sm:px-4 sm:py-2.5 sm:text-sm dark:text-[#FBBF24]"
        >
          {cameraError}
        </div>
      )}
      {statusMessage && (
        <div
          role="status"
          className="rounded-lg border border-[#009E8F]/30 bg-[#EBF5F3] px-3 py-2 text-xs text-[#152B30] sm:rounded-xl sm:px-4 sm:text-sm dark:border-[#22D7BE]/30 dark:bg-[#14292E] dark:text-[#EBF7F5]"
        >
          {statusMessage}
        </div>
      )}

      {/* Live Camera Viewfinder */}
      {cameraActive && (
        <section className="rounded-xl border border-[#DCE7E6] bg-black p-2.5 sm:rounded-2xl sm:p-4 dark:border-[#1E353A]">
          <div className="relative mx-auto max-w-2xl overflow-hidden rounded-lg bg-black sm:rounded-xl">
            <video
              ref={videoRef}
              playsInline
              muted
              className="aspect-[4/3] w-full object-cover"
            />
            <div className="pointer-events-none absolute inset-4 rounded-lg border-2 border-dashed border-[#22D7BE]/85 sm:inset-6" />
          </div>
          <div className="mt-2.5 flex flex-wrap items-center justify-center gap-2 sm:mt-4 sm:gap-3">
            <button
              type="button"
              onClick={() => startCamera(cameraFacing === 'environment' ? 'user' : 'environment')}
              className="inline-flex min-h-[36px] items-center gap-1.5 rounded-lg bg-white/15 px-3 text-xs font-medium text-white hover:bg-white/25 sm:min-h-[40px] sm:rounded-xl sm:px-4 sm:text-sm whitespace-nowrap"
            >
              <SwitchCamera className="h-3.5 w-3.5 sm:h-4 sm:w-4" aria-hidden="true" />
              <span>Đổi camera</span>
            </button>
            <button
              type="button"
              onClick={handleCaptureFromCamera}
              className="inline-flex min-h-[38px] items-center gap-1.5 rounded-lg bg-[#009E8F] px-4 text-xs font-bold text-white hover:bg-[#008679] sm:min-h-[44px] sm:rounded-xl sm:px-6 sm:text-sm whitespace-nowrap"
            >
              <ScanLine className="h-4 w-4 sm:h-5 sm:w-5" aria-hidden="true" />
              <span>Chụp trang tài liệu</span>
            </button>
          </div>
        </section>
      )}

      {/* Main Scan + OCR Workspace */}
      <div className="grid gap-3 lg:grid-cols-[minmax(0,1fr)_310px] lg:gap-4">
        {/* Left/Center: Image Preview + Side-by-Side OCR Panel */}
        <section className="min-w-0 rounded-xl border border-[#DCE7E6] bg-white p-3 sm:rounded-2xl sm:p-4 dark:border-[#1E353A] dark:bg-[#101F23]">
          {!selectedPage ? (
            <div className="flex flex-col items-center justify-center py-7 text-center sm:py-10">
              <div className="flex h-10 w-10 items-center justify-center rounded-xl bg-[#EBF5F3] text-[#009E8F] sm:h-11 sm:w-11 dark:bg-[#172D32] dark:text-[#22D7BE]">
                <ScanText className="h-5 w-5" aria-hidden="true" />
              </div>
              <h2 className="mt-2.5 text-sm font-bold text-[#152B30] sm:text-base dark:text-[#EBF7F5]">
                Chưa có trang tài liệu
              </h2>
              <p className="mt-1 max-w-md text-[11px] leading-relaxed text-[#526C72] sm:text-xs dark:text-[#93B0B5]">
                Mở camera chụp giấy tờ, tải ảnh từ máy hoặc bấm <strong>Trang mẫu</strong> để lọc
                rõ nét, chạy <strong>OCR nhận diện chữ tiếng Việt</strong> và xuất PDF có thể tìm
                &amp; chọn chữ.
              </p>
            </div>
          ) : (
            <div className="space-y-2.5 sm:space-y-3">
              {/* Page Toolbar */}
              <div className="flex flex-wrap items-center justify-between gap-2 border-b border-[#E6EFEF] pb-2.5 dark:border-[#1B3136]">
                <div className="min-w-0">
                  <h2 className="truncate text-xs font-bold text-[#152B30] sm:text-sm dark:text-[#EBF7F5]">
                    {selectedPage.name}
                  </h2>
                  <p className="font-mono-num text-[11px] text-[#526C72] sm:text-xs dark:text-[#93B0B5]">
                    {selectedPage.width} × {selectedPage.height} · {selectedPage.rotationDeg}°
                    {selectedPage.ocr ? ` · Đã OCR (${selectedPage.ocr.confidence}%)` : ''}
                  </p>
                </div>

                <div className="flex flex-wrap items-center gap-1.5">
                  <button
                    type="button"
                    data-testid="ocr-run-toolbar-btn"
                    disabled={isSelectedProcessing || batchOcrRunning}
                    onClick={() => executeOcrForPage(selectedPage)}
                    className="inline-flex min-h-[32px] items-center gap-1.5 rounded-lg bg-[#009E8F] px-2.5 text-xs font-semibold text-white hover:bg-[#008679] disabled:opacity-50 sm:min-h-[36px] sm:rounded-xl sm:px-3.5 whitespace-nowrap"
                  >
                    {isSelectedProcessing ? (
                      <Loader2 className="h-3.5 w-3.5 animate-spin" aria-hidden="true" />
                    ) : (
                      <Sparkles className="h-3.5 w-3.5" aria-hidden="true" />
                    )}
                    <span>
                      {isSelectedProcessing
                        ? 'Đang OCR...'
                        : selectedPage.ocr
                          ? 'OCR lại'
                          : 'Nhận diện chữ (OCR)'}
                    </span>
                  </button>

                  {selectedOverlayBlocks.length > 0 && (
                    <button
                      type="button"
                      onClick={() => setShowOcrOverlay((prev) => !prev)}
                      aria-pressed={showOcrOverlay}
                      className={`inline-flex min-h-[32px] items-center gap-1 rounded-lg border px-2 text-xs font-semibold transition-colors sm:min-h-[36px] sm:px-2.5 whitespace-nowrap ${
                        showOcrOverlay
                          ? 'border-[#009E8F] bg-[#EBF5F3] text-[#008679] dark:border-[#22D7BE] dark:bg-[#133034] dark:text-[#22D7BE]'
                          : 'border-[#DCE7E6] text-[#314A50] hover:bg-[#F6F9F9] dark:border-[#1E353A] dark:text-[#B9D0D4]'
                      }`}
                    >
                      {showOcrOverlay ? (
                        <Eye className="h-3.5 w-3.5" aria-hidden="true" />
                      ) : (
                        <EyeOff className="h-3.5 w-3.5" aria-hidden="true" />
                      )}
                      <span className="hidden sm:inline">Vùng chữ</span>
                    </button>
                  )}

                  <button
                    type="button"
                    disabled={busy}
                    onClick={() =>
                      updateSelectedPage(selectedPage.filter, (selectedPage.rotationDeg + 90) % 360)
                    }
                    className="inline-flex min-h-[32px] items-center gap-1 rounded-lg border border-[#DCE7E6] px-2 text-xs font-semibold hover:bg-[#F6F9F9] sm:min-h-[36px] sm:px-2.5 whitespace-nowrap dark:border-[#1E353A] dark:hover:bg-[#172D32]"
                  >
                    <RotateCw className="h-3.5 w-3.5" aria-hidden="true" />
                    <span>Xoay</span>
                  </button>

                  <button
                    type="button"
                    onClick={handleDownloadCurrentImage}
                    className="inline-flex min-h-[32px] items-center gap-1 rounded-lg border border-[#DCE7E6] px-2 text-xs font-semibold hover:bg-[#F6F9F9] sm:min-h-[36px] sm:px-2.5 whitespace-nowrap dark:border-[#1E353A] dark:hover:bg-[#172D32]"
                  >
                    <Download className="h-3.5 w-3.5" aria-hidden="true" />
                    <span className="hidden sm:inline">Tải ảnh</span>
                  </button>
                </div>
              </div>

              {/* Filter Selector */}
              <div className="grid grid-cols-4 gap-1 sm:flex sm:flex-wrap sm:gap-1.5">
                {filterButtons.map((btn) => (
                  <button
                    key={btn.id}
                    type="button"
                    disabled={busy}
                    onClick={() => updateSelectedPage(btn.id, selectedPage.rotationDeg)}
                    className={`min-h-[30px] rounded-lg px-2 text-[11px] font-semibold transition-colors whitespace-nowrap sm:min-h-[34px] sm:px-3 sm:text-xs ${
                      selectedPage.filter === btn.id
                        ? 'bg-[#009E8F] text-white'
                        : 'border border-[#DCE7E6] bg-[#F6F9F9] text-[#314A50] hover:bg-[#EBF5F3] dark:border-[#1E353A] dark:bg-[#0D1A1E] dark:text-[#B9D0D4]'
                    }`}
                  >
                    {btn.label}
                  </button>
                ))}
              </div>

              {/* Mobile/Tablet View Switcher (Ảnh Scan vs Văn bản OCR) */}
              <div
                className="grid grid-cols-2 gap-1 rounded-lg border border-[#DCE7E6] bg-[#F5F8F8] p-0.5 xl:hidden dark:border-[#1E353A] dark:bg-[#0D1A1E]"
                role="tablist"
                aria-label="Chuyển đổi Ảnh Scan và Văn bản OCR"
              >
                <button
                  type="button"
                  role="tab"
                  aria-selected={mobilePane === 'image'}
                  onClick={() => setMobilePane('image')}
                  className={`min-h-[32px] rounded-md text-xs font-semibold transition-colors whitespace-nowrap ${
                    mobilePane === 'image'
                      ? 'bg-white text-[#152B30] shadow-xs dark:bg-[#172D32] dark:text-[#EBF7F5]'
                      : 'text-[#526C72] dark:text-[#93B0B5]'
                  }`}
                >
                  Ảnh Scan
                </button>
                <button
                  type="button"
                  role="tab"
                  aria-selected={mobilePane === 'ocr'}
                  onClick={() => setMobilePane('ocr')}
                  className={`inline-flex min-h-[32px] items-center justify-center gap-1 rounded-md text-xs font-semibold transition-colors whitespace-nowrap ${
                    mobilePane === 'ocr'
                      ? 'bg-white text-[#152B30] shadow-xs dark:bg-[#172D32] dark:text-[#EBF7F5]'
                      : 'text-[#526C72] dark:text-[#93B0B5]'
                  }`}
                >
                  <span>Văn bản OCR</span>
                  {selectedPage.ocr && (
                    <CheckCircle2 className="h-3.5 w-3.5 text-[#009E8F]" aria-hidden="true" />
                  )}
                </button>
              </div>

              {/* Split View on XL Desktop / Switched View on Mobile */}
              <div className="grid gap-3 xl:grid-cols-2">
                {/* Pane 1: Scanned Image + Interactive OCR Regions */}
                <div className={mobilePane === 'image' ? 'block' : 'hidden xl:block'}>
                  <div className="flex max-h-[54vh] justify-center overflow-auto rounded-lg bg-[#EDF2F2] p-2 sm:max-h-[540px] sm:rounded-xl sm:p-3.5 dark:bg-[#0B1518]">
                    <div className="relative inline-block max-w-full">
                      <img
                        src={selectedPage.processedDataUrl}
                        alt={selectedPage.name}
                        referrerPolicy="no-referrer"
                        className="block max-h-[50vh] w-auto rounded shadow-md object-contain sm:max-h-[500px]"
                      />

                      {/* Interactive OCR Bounding Box Overlay */}
                      {showOcrOverlay && selectedOverlayBlocks.length > 0 && (
                        <div
                          data-testid="ocr-bbox-overlay"
                          className="pointer-events-none absolute inset-0"
                        >
                          {selectedOverlayBlocks.map((blk) => {
                            if (!blk.bbox) return null;
                            const [yMin, xMin, yMax, xMax] = blk.bbox;
                            return (
                              <button
                                key={blk.id}
                                type="button"
                                title={`Bấm để sao chép: ${blk.text}`}
                                aria-label={`Vùng chữ OCR: ${blk.text.slice(0, 60)}`}
                                onClick={async () => {
                                  try {
                                    await navigator.clipboard.writeText(blk.text);
                                    setStatusMessage(
                                      `Đã sao chép vùng chữ: "${blk.text.slice(0, 60)}${
                                        blk.text.length > 60 ? '...' : ''
                                      }"`
                                    );
                                  } catch {
                                    // ignore clipboard error
                                  }
                                }}
                                className="pointer-events-auto absolute rounded-[2px] border border-[#009E8F]/75 bg-[#009E8F]/10 transition-colors hover:bg-[#009E8F]/25 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-[#009E8F]"
                                style={{
                                  top: `${yMin / 10}%`,
                                  left: `${xMin / 10}%`,
                                  width: `${Math.max(1, (xMax - xMin) / 10)}%`,
                                  height: `${Math.max(1, (yMax - yMin) / 10)}%`,
                                }}
                              />
                            );
                          })}
                        </div>
                      )}
                    </div>
                  </div>
                  {showOcrOverlay && selectedOverlayBlocks.length > 0 && (
                    <p className="mt-1.5 text-center text-[11px] text-[#526C72] dark:text-[#93B0B5]">
                      Phát hiện {selectedOverlayBlocks.length} vùng chữ · Bấm trực tiếp vào khung
                      xanh trên ảnh để sao chép nhanh đoạn đó.
                    </p>
                  )}
                </div>

                {/* Pane 2: OCR Result & Editor Panel */}
                <div className={mobilePane === 'ocr' ? 'block' : 'hidden xl:block'}>
                  <OcrResultPanel
                    page={selectedPage}
                    engine={ocrEngine}
                    progress={ocrProgress}
                    onRunOcr={() => executeOcrForPage(selectedPage)}
                    onSwitchToOfflineAndRun={() => {
                      setOcrEngine('offline');
                      executeOcrForPage(selectedPage, 'offline');
                    }}
                    onUpdateText={handleUpdateSelectedOcrText}
                    onNotify={(msg) => setStatusMessage(msg)}
                  />
                </div>
              </div>
            </div>
          )}
        </section>

        {/* Right: Multi-page Queue & Searchable PDF / Word / Excel Export */}
        <aside className="space-y-3">
          <div className="rounded-xl border border-[#DCE7E6] bg-white p-3 sm:rounded-2xl sm:p-4 dark:border-[#1E353A] dark:bg-[#101F23]">
            <label className="block">
              <span className="text-[11px] font-semibold text-[#314A50] sm:text-xs dark:text-[#B9D0D4]">
                Tên bộ tài liệu Scan
              </span>
              <input
                type="text"
                value={docTitle}
                onChange={(e) => setDocTitle(e.target.value)}
                className="mt-1 h-8 w-full rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] px-2.5 text-xs font-medium sm:h-9 sm:rounded-xl sm:px-3 sm:text-sm dark:border-[#1E353A] dark:bg-[#0D1A1E]"
              />
            </label>

            <div className="mt-3 flex items-center justify-between gap-2">
              <h2 className="text-[11px] font-bold text-[#526C72] sm:text-xs dark:text-[#93B0B5]">
                Danh sách trang ({pages.length}) · Đã OCR {ocrReadyCount}
              </h2>
              {pages.length >= 2 && (
                <button
                  type="button"
                  disabled={batchOcrRunning}
                  onClick={handleRunOcrAllPages}
                  className="inline-flex min-h-[28px] shrink-0 items-center gap-1 rounded-lg bg-[#EBF5F3] px-2 text-[11px] font-semibold whitespace-nowrap text-[#008679] hover:bg-[#D9EFEA] disabled:opacity-50 dark:bg-[#133034] dark:text-[#22D7BE]"
                >
                  {batchOcrRunning ? (
                    <Loader2 className="h-3 w-3 animate-spin" aria-hidden="true" />
                  ) : (
                    <Layers className="h-3 w-3" aria-hidden="true" />
                  )}
                  <span>OCR tất cả</span>
                </button>
              )}
            </div>

            {pages.length === 0 ? (
              <p className="mt-2 text-[11px] text-[#526C72] sm:text-xs dark:text-[#93B0B5]">
                Chưa có trang nào. Thêm nhiều trang để nhận diện chữ hàng loạt và ghép PDF.
              </p>
            ) : (
              <ul className="mt-2 max-h-56 space-y-1.5 overflow-y-auto">
                {pages.map((page, idx) => (
                  <li
                    key={page.id}
                    className={`flex items-center gap-2 rounded-lg border p-1.5 transition-colors sm:rounded-xl sm:p-2 ${
                      selectedPage?.id === page.id
                        ? 'border-[#009E8F] bg-[#EBF5F3] dark:border-[#22D7BE] dark:bg-[#172D32]'
                        : 'border-[#DCE7E6] dark:border-[#1E353A]'
                    }`}
                  >
                    <button
                      type="button"
                      onClick={() => setSelectedId(page.id)}
                      className="flex min-w-0 flex-1 items-center gap-2 text-left"
                    >
                      <img
                        src={page.processedDataUrl}
                        alt=""
                        referrerPolicy="no-referrer"
                        className="h-10 w-8 shrink-0 rounded border border-[#DCE7E6] object-cover"
                      />
                      <div className="min-w-0">
                        <div className="truncate text-xs font-semibold text-[#152B30] dark:text-[#EBF7F5]">
                          {idx + 1}. {page.name}
                        </div>
                        <div className="mt-0.5 flex items-center gap-1.5 text-[11px] text-[#526C72] dark:text-[#93B0B5]">
                          <span>{filterButtons.find((f) => f.id === page.filter)?.label}</span>
                          <span>·</span>
                          {page.ocrStatus === 'processing' ? (
                            <span className="font-semibold text-[#009E8F]">Đang OCR...</span>
                          ) : page.ocr ? (
                            <span className="font-semibold text-[#008679] dark:text-[#22D7BE]">
                              Đã OCR
                            </span>
                          ) : page.ocrStatus === 'error' ? (
                            <span className="font-semibold text-[#DC3545]">Lỗi OCR</span>
                          ) : (
                            <span>Chưa OCR</span>
                          )}
                        </div>
                      </div>
                    </button>

                    <div className="flex items-center gap-0.5 shrink-0">
                      <button
                        type="button"
                        disabled={idx === 0}
                        onClick={() => movePage(idx, -1)}
                        aria-label={`Đưa ${page.name} lên trên`}
                        className="rounded p-1 text-[#526C72] hover:bg-white disabled:opacity-30 dark:hover:bg-[#0D1A1E]"
                      >
                        <ArrowUp className="h-3.5 w-3.5" aria-hidden="true" />
                      </button>
                      <button
                        type="button"
                        disabled={idx === pages.length - 1}
                        onClick={() => movePage(idx, 1)}
                        aria-label={`Đưa ${page.name} xuống dưới`}
                        className="rounded p-1 text-[#526C72] hover:bg-white disabled:opacity-30 dark:hover:bg-[#0D1A1E]"
                      >
                        <ArrowDown className="h-3.5 w-3.5" aria-hidden="true" />
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          setPages((prev) => prev.filter((p) => p.id !== page.id));
                          if (selectedId === page.id) setSelectedId(null);
                        }}
                        aria-label={`Xóa ${page.name}`}
                        className="rounded p-1 text-[#526C72] hover:text-[#DC3545]"
                      >
                        <Trash2 className="h-3.5 w-3.5" aria-hidden="true" />
                      </button>
                    </div>
                  </li>
                ))}
              </ul>
            )}

            {/* Export Controls */}
            <div className="mt-3 space-y-1.5 border-t border-[#E6EFEF] pt-3 dark:border-[#1B3136]">
              {ocrReadyCount > 0 && (
                <label className="mb-1 flex cursor-pointer items-start gap-2 rounded-lg border border-[#009E8F]/25 bg-[#F2FAF8] px-2.5 py-1.5 text-[11px] text-[#152B30] sm:rounded-xl sm:px-3 sm:py-2 sm:text-xs dark:border-[#22D7BE]/25 dark:bg-[#13292D] dark:text-[#EBF7F5]">
                  <input
                    type="checkbox"
                    checked={embedSearchableLayer}
                    onChange={(e) => setEmbedSearchableLayer(e.target.checked)}
                    className="mt-0.5 h-3.5 w-3.5 shrink-0 rounded accent-[#009E8F] sm:h-4 sm:w-4"
                  />
                  <span>
                    <strong className="font-semibold">PDF có lớp chữ OCR (Searchable)</strong>
                    <span className="block text-[10px] text-[#526C72] sm:text-[11px] dark:text-[#93B0B5]">
                      Tìm kiếm (Ctrl+F) và bôi đen sao chép chữ trực tiếp trong file PDF.
                    </span>
                  </span>
                </label>
              )}

              <button
                type="button"
                data-testid="scan-export-pdf-btn"
                disabled={pages.length === 0 || busy}
                onClick={handleExportMergedPdf}
                className="inline-flex min-h-[36px] w-full items-center justify-center gap-1.5 rounded-lg bg-[#009E8F] px-3 text-xs font-semibold whitespace-nowrap text-white hover:bg-[#008679] disabled:opacity-40 sm:min-h-[40px] sm:rounded-xl sm:text-sm"
              >
                <Download className="h-3.5 w-3.5 shrink-0 sm:h-4 sm:w-4" aria-hidden="true" />
                <span>
                  {embedSearchableLayer && ocrReadyCount > 0
                    ? `Xuất PDF có OCR (${pages.length} trang)`
                    : `Ghép & Xuất PDF (${pages.length} trang)`}
                </span>
              </button>

              {ocrReadyCount > 0 && (
                <div className="grid grid-cols-2 gap-1.5">
                  <button
                    type="button"
                    disabled={busy}
                    onClick={handleExportAllOcrDocx}
                    className="inline-flex min-h-[34px] items-center justify-center gap-1 rounded-lg border border-[#DCE7E6] px-2 text-xs font-semibold whitespace-nowrap text-[#152B30] hover:bg-[#EBF5F3] sm:min-h-[36px] sm:rounded-xl sm:px-2.5 dark:border-[#1E353A] dark:text-[#EBF7F5] dark:hover:bg-[#172D32]"
                  >
                    <FileText className="h-3.5 w-3.5 text-[#2563EB]" aria-hidden="true" />
                    <span>Word (.docx)</span>
                  </button>

                  <button
                    type="button"
                    onClick={handleCopyAllOcrText}
                    className="inline-flex min-h-[34px] items-center justify-center gap-1 rounded-lg border border-[#DCE7E6] px-2 text-xs font-semibold whitespace-nowrap text-[#152B30] hover:bg-[#EBF5F3] sm:min-h-[36px] sm:rounded-xl sm:px-2.5 dark:border-[#1E353A] dark:text-[#EBF7F5] dark:hover:bg-[#172D32]"
                  >
                    {copiedAll ? (
                      <Check className="h-3.5 w-3.5 text-[#009E8F]" aria-hidden="true" />
                    ) : (
                      <Copy className="h-3.5 w-3.5 text-[#009E8F]" aria-hidden="true" />
                    )}
                    <span>{copiedAll ? 'Đã chép' : 'Chép tất cả'}</span>
                  </button>
                </div>
              )}

              {allExtractedTables.length > 0 && (
                <button
                  type="button"
                  onClick={handleExportAllOcrTablesXlsx}
                  className="inline-flex min-h-[34px] w-full items-center justify-center gap-1.5 rounded-lg border border-[#15803D]/35 bg-[#15803D]/10 px-3 text-xs font-semibold text-[#15803D] hover:bg-[#15803D]/15 sm:min-h-[38px] sm:rounded-xl dark:text-[#4ADE80]"
                >
                  <FileSpreadsheet className="h-3.5 w-3.5 sm:h-4 sm:w-4" aria-hidden="true" />
                  <span>Xuất {allExtractedTables.length} bảng OCR sang Excel (.xlsx)</span>
                </button>
              )}

              <button
                type="button"
                disabled={pages.length === 0}
                onClick={handleSaveBatchToLibrary}
                className="inline-flex min-h-[34px] w-full items-center justify-center gap-1.5 rounded-lg border border-[#DCE7E6] px-3 text-xs font-semibold whitespace-nowrap hover:bg-[#EBF5F3] disabled:opacity-40 sm:min-h-[38px] sm:rounded-xl dark:border-[#1E353A] dark:hover:bg-[#172D32]"
              >
                <Save className="h-3.5 w-3.5 text-[#009E8F]" aria-hidden="true" />
                <span>Lưu lịch sử bộ Scan</span>
              </button>
            </div>
          </div>

          {/* Saved Scan Batches History */}
          <div className="rounded-xl border border-[#DCE7E6] bg-white p-3 sm:rounded-2xl sm:p-4 dark:border-[#1E353A] dark:bg-[#101F23]">
            <h2 className="text-[11px] font-bold text-[#526C72] sm:text-xs dark:text-[#93B0B5]">
              Bộ Scan đã lưu ({savedBatches.length})
            </h2>
            {savedBatches.length === 0 ? (
              <p className="mt-1.5 text-[11px] text-[#526C72] sm:text-xs dark:text-[#93B0B5]">
                Chưa có bộ scan nào được lưu.
              </p>
            ) : (
              <ul className="mt-2 space-y-1.5">
                {savedBatches.map((batch) => (
                  <li
                    key={batch.id}
                    className="flex items-start justify-between gap-2 rounded-lg border border-[#DCE7E6] p-2 text-xs sm:rounded-xl sm:p-2.5 dark:border-[#1E353A]"
                  >
                    <div className="min-w-0">
                      <div className="truncate font-semibold text-[#152B30] dark:text-[#EBF7F5]">
                        {batch.title}
                      </div>
                      <div className="font-mono-num text-[11px] text-[#526C72] dark:text-[#93B0B5]">
                        {batch.pageCount} trang
                        {batch.ocrPageCount ? ` · ${batch.ocrPageCount} trang OCR` : ''} ·{' '}
                        {new Date(batch.updatedAt).toLocaleDateString('vi-VN')}
                      </div>
                      {batch.ocrTextPreview && (
                        <p className="mt-1 line-clamp-2 text-[11px] text-[#526C72] dark:text-[#93B0B5]">
                          {batch.ocrTextPreview}
                        </p>
                      )}
                    </div>
                    <button
                      type="button"
                      onClick={() => onDeleteBatch(batch.id)}
                      aria-label={`Xóa bộ scan ${batch.title}`}
                      className="rounded-lg p-1.5 text-[#526C72] hover:bg-[#DC3545]/10 hover:text-[#DC3545]"
                    >
                      <Trash2 className="h-3.5 w-3.5" aria-hidden="true" />
                    </button>
                  </li>
                ))}
              </ul>
            )}
          </div>
        </aside>
      </div>
    </div>
  );
};
