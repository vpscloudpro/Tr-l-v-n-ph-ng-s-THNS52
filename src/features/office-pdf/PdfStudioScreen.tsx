import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  ChevronLeft,
  ChevronRight,
  Download,
  Eye,
  FileArchive,
  FilePlus2,
  FileSpreadsheet,
  FileText,
  Image as ImageIcon,
  Layers,
  Minimize2,
  PenLine,
  Plus,
  Scissors,
  Trash2,
  Upload,
  ZoomIn,
  ZoomOut,
} from 'lucide-react';
import type { PdfToolTab } from '../../types/office';
import {
  createSampleOfficePdfBytes,
  mergePdfBytesList,
  parsePageRanges,
  splitPdfBytes,
} from '../../lib/office/pdfHelpers';
import {
  compressPdfDocument,
  exportExtractedPdfToDocx,
  exportPdfPagesToImagesZip,
  exportTablesToExcelBlob,
  extractPdfContent,
  loadPdfFromBytes,
  renderPdfPageToCanvas,
  renderPdfPageToDataUrl,
  type LoadedPdfDocument,
  type PdfExtractedContent,
  type PdfToWordFormatMode,
} from '../../lib/office/pdfBrowserEngine';
import { PdfRealTextEditor } from '../../components/office/PdfRealTextEditor';
import {
  computeEffectiveScale,
  computeFitScale,
  stepPreviewScale,
  type PaperPreviewScaleMode,
} from '../../lib/office/paperPreview';
import { triggerBlobDownload, triggerBytesDownload } from '../../lib/office/officeExports';
import { computeCompressionRatioPercent, formatFileSize } from '../../lib/office/imageConvert';

interface PdfStudioScreenProps {
  initialTab?: PdfToolTab;
}

interface MergeFileEntry {
  id: string;
  name: string;
  size: number;
  bytes: Uint8Array;
}

export const PdfStudioScreen: React.FC<PdfStudioScreenProps> = ({ initialTab = 'view' }) => {
  const [activeTab, setActiveTab] = useState<PdfToolTab>(initialTab);
  const [fileName, setFileName] = useState<string>('');
  const [pdfBytes, setPdfBytes] = useState<Uint8Array | null>(null);
  const [pdfDoc, setPdfDoc] = useState<LoadedPdfDocument | null>(null);
  const [numPages, setNumPages] = useState<number>(0);
  const [currentPage, setCurrentPage] = useState<number>(1);
  const [zoomMode, setZoomMode] = useState<PaperPreviewScaleMode>('fit');
  const [customZoom, setCustomZoom] = useState<number>(1);
  const [stageWidth, setStageWidth] = useState<number>(0);
  const [pageNaturalSize, setPageNaturalSize] = useState<{ width: number; height: number }>({
    width: 595,
    height: 842,
  });
  const [extracted, setExtracted] = useState<PdfExtractedContent | null>(null);
  const [busyMessage, setBusyMessage] = useState<string | null>(null);
  const [statusMessage, setStatusMessage] = useState<string | null>(null);
  const [errorMessage, setErrorMessage] = useState<string | null>(null);

  // Split & Merge state
  const [splitRangeInput, setSplitRangeInput] = useState<string>('1');
  const [mergeQueue, setMergeQueue] = useState<MergeFileEntry[]>([]);

  // Convert state
  const [imageFormat, setImageFormat] = useState<'png' | 'jpeg'>('png');
  const [imageScale, setImageScale] = useState<number>(2);
  const [wordFormatMode, setWordFormatMode] = useState<PdfToWordFormatMode>('preserve');

  // Compress state
  const [compressPreset, setCompressPreset] = useState<'light' | 'balanced' | 'high'>('balanced');
  const [compressQuality, setCompressQuality] = useState<number>(0.72);
  const [compressedResult, setCompressedResult] = useState<{
    bytes: Uint8Array;
    size: number;
  } | null>(null);

  const canvasRef = useRef<HTMLCanvasElement>(null);
  const pdfStageRef = useRef<HTMLDivElement>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);
  const mergeInputRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    setActiveTab(initialTab);
  }, [initialTab]);

  const openPdfFromUint8Array = useCallback(async (bytes: Uint8Array, name: string) => {
    setErrorMessage(null);
    setStatusMessage(null);
    setBusyMessage('Đang đọc và phân tích tệp PDF...');
    try {
      const loaded = await loadPdfFromBytes(bytes);
      const content = await extractPdfContent(loaded);
      setPdfBytes(bytes);
      setPdfDoc(loaded);
      setFileName(name);
      setNumPages(loaded.numPages);
      setCurrentPage(1);
      setSplitRangeInput(loaded.numPages > 1 ? `1-${Math.min(2, loaded.numPages)}` : '1');
      setExtracted(content);
      setCompressedResult(null);
      setStatusMessage(`Đã mở "${name}" (${loaded.numPages} trang · ${formatFileSize(bytes.length)}).`);
    } catch (err) {
      setErrorMessage(
        err instanceof Error ? err.message : 'Không thể đọc tệp PDF. Vui lòng kiểm tra tệp đầu vào.'
      );
    } finally {
      setBusyMessage(null);
    }
  }, []);

  const handlePdfBytesUpdatedInPlace = useCallback(
    async (newBytes: Uint8Array, msg: string) => {
      setErrorMessage(null);
      setBusyMessage('Đang nạp lại tệp PDF đã chỉnh sửa...');
      try {
        const loaded = await loadPdfFromBytes(newBytes);
        const content = await extractPdfContent(loaded);
        setPdfBytes(newBytes);
        setPdfDoc(loaded);
        setNumPages(loaded.numPages);
        setCurrentPage((prev) => Math.min(Math.max(1, prev), loaded.numPages));
        setExtracted(content);
        setCompressedResult(null);
        setStatusMessage(msg);
      } catch (err) {
        setErrorMessage(
          err instanceof Error ? err.message : 'Không thể nạp lại tệp PDF sau khi chỉnh sửa.'
        );
      } finally {
        setBusyMessage(null);
      }
    },
    []
  );

  const handleUploadPrimaryPdf = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    const buffer = await file.arrayBuffer();
    await openPdfFromUint8Array(new Uint8Array(buffer), file.name);
  };

  const handleLoadSamplePdf = async () => {
    const sampleBytes = await createSampleOfficePdfBytes();
    await openPdfFromUint8Array(sampleBytes, 'Bao_cao_ke_hoach_THNS52_mau.pdf');
  };

  // Track viewer container width for accurate Fit-to-width vs 100% real-size scaling
  useEffect(() => {
    if (!pdfDoc || activeTab !== 'view') return;
    const stage = pdfStageRef.current;
    if (!stage) return;
    const updateWidth = () => {
      if (stage.clientWidth > 0) setStageWidth(stage.clientWidth);
    };
    updateWidth();
    if (typeof ResizeObserver === 'undefined') return;
    const ro = new ResizeObserver(() => updateWidth());
    ro.observe(stage);
    return () => ro.disconnect();
  }, [pdfDoc, activeTab]);

  // 100% real CSS print width of a PDF page: PDF points (72 DPI) -> CSS px (96 DPI = * 4/3)
  const pdfCssBaseWidth = Math.round(pageNaturalSize.width * (96 / 72));
  const pdfCssBaseHeight = Math.round(pageNaturalSize.height * (96 / 72));
  const effectiveStageWidth = stageWidth > 0 ? stageWidth : 340;
  const pdfFitScale = useMemo(
    () =>
      computeFitScale(effectiveStageWidth, pdfCssBaseWidth, effectiveStageWidth < 520 ? 16 : 32),
    [effectiveStageWidth, pdfCssBaseWidth]
  );
  const effectiveZoom = useMemo(
    () => computeEffectiveScale(zoomMode, pdfFitScale, customZoom),
    [zoomMode, pdfFitScale, customZoom]
  );
  const renderedCanvasCssWidth = Math.max(160, Math.round(pdfCssBaseWidth * effectiveZoom));
  const renderedCanvasCssHeight = Math.max(200, Math.round(pdfCssBaseHeight * effectiveZoom));

  // Quantize backing scale so small container fluctuations do not re-render canvas unnecessarily
  const backingRenderScale = useMemo(() => {
    const target = Math.min(2.4, Math.max(1.8, effectiveZoom * (96 / 72) * 1.25));
    return Math.round(target * 4) / 4;
  }, [effectiveZoom]);

  // Render active page on canvas at high DPI so text stays crisp at both Fit and 100%+ zoom
  useEffect(() => {
    if (!pdfDoc || !canvasRef.current) return;
    if (activeTab !== 'view') return;

    let cancelled = false;
    (async () => {
      try {
        const page = await pdfDoc.getPage(currentPage);
        if (cancelled) return;
        const vp1 = page.getViewport({ scale: 1.0 });
        setPageNaturalSize((prev) =>
          Math.abs(prev.width - vp1.width) > 1 || Math.abs(prev.height - vp1.height) > 1
            ? { width: vp1.width, height: vp1.height }
            : prev
        );
        if (!canvasRef.current) return;
        await renderPdfPageToCanvas(pdfDoc, currentPage, canvasRef.current, backingRenderScale);
        if (!cancelled) {
          setErrorMessage((prev) =>
            prev === 'Không thể kết xuất trang PDF hiện tại.' ? null : prev
          );
        }
      } catch {
        if (!cancelled) {
          setErrorMessage('Không thể kết xuất trang PDF hiện tại.');
        }
      }
    })();
    return () => {
      cancelled = true;
    };
  }, [pdfDoc, currentPage, backingRenderScale, activeTab]);

  const parsedSplitPages = useMemo(
    () => parsePageRanges(splitRangeInput, numPages),
    [splitRangeInput, numPages]
  );

  const handleSplitDownload = async () => {
    if (!pdfBytes || parsedSplitPages.length === 0) return;
    setBusyMessage('Đang tách các trang đã chọn...');
    setErrorMessage(null);
    try {
      const outBytes = await splitPdfBytes(pdfBytes, parsedSplitPages);
      const base = fileName.replace(/\.pdf$/i, '') || 'tai-lieu';
      triggerBytesDownload(outBytes, `${base}_tach_${parsedSplitPages.join('-')}.pdf`, 'application/pdf');
      setStatusMessage(`Đã tách ${parsedSplitPages.length} trang và tải xuống PDF mới.`);
    } catch (err) {
      setErrorMessage(err instanceof Error ? err.message : 'Tách PDF thất bại.');
    } finally {
      setBusyMessage(null);
    }
  };

  const handleAddMergeFiles = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = Array.from(e.target.files ?? []);
    e.target.value = '';
    if (files.length === 0) return;

    const entries: MergeFileEntry[] = [];
    for (const file of files) {
      const buf = await file.arrayBuffer();
      entries.push({
        id: `${file.name}-${Date.now()}-${Math.random()}`,
        name: file.name,
        size: file.size,
        bytes: new Uint8Array(buf),
      });
    }
    setMergeQueue((prev) => [...prev, ...entries]);
  };

  const handleAddCurrentToMerge = () => {
    if (!pdfBytes || !fileName) return;
    setMergeQueue((prev) => [
      ...prev,
      {
        id: `current-${Date.now()}`,
        name: fileName,
        size: pdfBytes.length,
        bytes: pdfBytes,
      },
    ]);
  };

  const handleMergeDownload = async () => {
    if (mergeQueue.length < 2) {
      setErrorMessage('Vui lòng thêm ít nhất 2 tệp PDF vào hàng đợi để ghép.');
      return;
    }
    setBusyMessage('Đang ghép các tệp PDF...');
    setErrorMessage(null);
    try {
      const mergedBytes = await mergePdfBytesList(mergeQueue.map((m) => m.bytes));
      triggerBytesDownload(mergedBytes, `THNS52_ghep_${mergeQueue.length}_file.pdf`, 'application/pdf');
      setStatusMessage(`Đã ghép ${mergeQueue.length} tệp PDF (${formatFileSize(mergedBytes.length)}).`);
    } catch (err) {
      setErrorMessage(err instanceof Error ? err.message : 'Ghép PDF thất bại.');
    } finally {
      setBusyMessage(null);
    }
  };

  const handleConvertPageToSingleImage = async () => {
    if (!pdfDoc) return;
    setBusyMessage(`Đang xuất trang ${currentPage} thành ảnh...`);
    try {
      const mime = imageFormat === 'jpeg' ? 'image/jpeg' : 'image/png';
      const dataUrl = await renderPdfPageToDataUrl(pdfDoc, currentPage, mime, 0.92, imageScale);
      const blob = await fetch(dataUrl).then((r) => r.blob());
      const base = fileName.replace(/\.pdf$/i, '') || 'pdf';
      triggerBlobDownload(blob, `${base}_trang_${currentPage}.${imageFormat === 'jpeg' ? 'jpg' : 'png'}`);
      setStatusMessage(`Đã xuất trang ${currentPage} sang ảnh ${imageFormat.toUpperCase()}.`);
    } catch (err) {
      setErrorMessage(err instanceof Error ? err.message : 'Chuyển PDF sang ảnh thất bại.');
    } finally {
      setBusyMessage(null);
    }
  };

  const handleConvertAllPagesToZip = async () => {
    if (!pdfDoc || numPages < 1) return;
    setBusyMessage(`Đang chuyển toàn bộ ${numPages} trang sang gói ảnh ZIP...`);
    try {
      const allPages = Array.from({ length: numPages }, (_, i) => i + 1);
      const base = fileName.replace(/\.pdf$/i, '') || 'pdf';
      const zipBlob = await exportPdfPagesToImagesZip(pdfDoc, allPages, imageFormat, imageScale, base);
      triggerBlobDownload(zipBlob, `${base}_anh_${imageFormat}.zip`);
      setStatusMessage(`Đã tải xuống ZIP chứa ${numPages} ảnh ${imageFormat.toUpperCase()}.`);
    } catch (err) {
      setErrorMessage(err instanceof Error ? err.message : 'Không thể đóng gói ảnh ZIP.');
    } finally {
      setBusyMessage(null);
    }
  };

  const handleConvertToWord = async () => {
    if (!extracted) return;
    setBusyMessage('Đang tạo tệp Word (.docx)...');
    try {
      const base = fileName.replace(/\.pdf$/i, '') || 'tai-lieu';
      const blob = await exportExtractedPdfToDocx(
        base,
        extracted.pagesText,
        extracted.styledPages,
        wordFormatMode
      );
      const suffix = wordFormatMode === 'nd30' ? '_ND30' : '';
      triggerBlobDownload(blob, `${base}${suffix}.docx`);
      setStatusMessage(
        wordFormatMode === 'nd30'
          ? 'Đã xuất Word (.docx) chuẩn hóa NĐ 30/2020 (Times New Roman 14pt, A4).'
          : 'Đã xuất Word (.docx) giữ nguyên font, cỡ chữ và kiểu định dạng gốc.'
      );
    } catch (err) {
      setErrorMessage(err instanceof Error ? err.message : 'Không thể chuyển sang Word.');
    } finally {
      setBusyMessage(null);
    }
  };

  const handleConvertToExcel = () => {
    if (!extracted) return;
    const base = fileName.replace(/\.pdf$/i, '') || 'bang-du-lieu';
    const blob = exportTablesToExcelBlob(extracted.tablesByPage);
    triggerBlobDownload(blob, `${base}.xlsx`);
    setStatusMessage('Đã xuất bảng tính Excel (.xlsx) theo từng trang PDF.');
  };

  const handleRunCompression = async () => {
    if (!pdfDoc) return;
    const scaleMap = { light: 1.0, balanced: 1.35, high: 1.75 };
    setBusyMessage('Đang nén tệp PDF...');
    setErrorMessage(null);
    try {
      const bytes = await compressPdfDocument(
        pdfDoc,
        scaleMap[compressPreset],
        compressQuality,
        (cur, total) => setBusyMessage(`Đang tối ưu trang ${cur}/${total}...`)
      );
      setCompressedResult({ bytes, size: bytes.length });
      setStatusMessage(
        `Hoàn tất nén PDF: ${formatFileSize(pdfBytes?.length ?? 0)} → ${formatFileSize(bytes.length)}.`
      );
    } catch (err) {
      setErrorMessage(err instanceof Error ? err.message : 'Nén PDF thất bại.');
    } finally {
      setBusyMessage(null);
    }
  };

  const tabs: Array<{
    id: PdfToolTab;
    label: string;
    icon: React.ComponentType<{ className?: string }>;
  }> = [
    { id: 'view', label: 'Xem', icon: Eye },
    { id: 'split-merge', label: 'Tách & Ghép', icon: Scissors },
    { id: 'convert', label: 'Đổi file', icon: FileSpreadsheet },
    { id: 'edit', label: 'Sửa chữ & Ảnh', icon: PenLine },
    { id: 'compress', label: 'Nén PDF', icon: Minimize2 },
  ];

  return (
    <div className="mx-auto max-w-7xl space-y-2.5 px-2.5 py-2.5 sm:space-y-4 sm:px-5 sm:py-4 lg:space-y-5 lg:px-8 lg:py-5">
      {/* Compact Header Row */}
      <div className="flex flex-col gap-2 sm:flex-row sm:items-center sm:justify-between">
        <h1 className="hidden text-xl font-bold tracking-tight text-[#152B30] lg:block dark:text-[#EBF7F5]">
          PDF Studio
        </h1>

        <div className="grid grid-cols-2 gap-1.5 sm:flex sm:items-center sm:gap-2">
          <button
            type="button"
            onClick={() => fileInputRef.current?.click()}
            className="inline-flex min-h-[36px] sm:min-h-[40px] items-center justify-center gap-1.5 rounded-lg sm:rounded-xl bg-[#009E8F] px-3 text-xs sm:text-sm font-semibold text-white hover:bg-[#008679] active:scale-[0.98] whitespace-nowrap"
          >
            <Upload className="h-3.5 w-3.5 sm:h-4 sm:w-4 shrink-0" aria-hidden="true" />
            <span>Tải PDF</span>
          </button>
          <button
            type="button"
            onClick={handleLoadSamplePdf}
            className="inline-flex min-h-[36px] sm:min-h-[40px] items-center justify-center gap-1.5 rounded-lg sm:rounded-xl border border-[#DCE7E6] bg-white px-3 text-xs sm:text-sm font-semibold text-[#152B30] hover:bg-[#EBF5F3] active:scale-[0.98] whitespace-nowrap dark:border-[#1E353A] dark:bg-[#101F23] dark:text-[#EBF7F5] dark:hover:bg-[#172D32]"
          >
            <FilePlus2 className="h-3.5 w-3.5 sm:h-4 sm:w-4 shrink-0 text-[#009E8F]" aria-hidden="true" />
            <span>PDF mẫu</span>
          </button>
          <input
            ref={fileInputRef}
            type="file"
            accept="application/pdf"
            onChange={handleUploadPrimaryPdf}
            className="sr-only"
            aria-label="Chọn tệp PDF từ máy"
          />
        </div>
      </div>

      {/* Mode Tabs */}
      <div
        role="tablist"
        aria-label="Chức năng PDF"
        className="flex items-center gap-1 overflow-x-auto rounded-xl border border-[#DCE7E6] bg-white p-1 dark:border-[#1E353A] dark:bg-[#101F23]"
      >
        {tabs.map((tab) => {
          const Icon = tab.icon;
          const active = activeTab === tab.id;
          return (
            <button
              key={tab.id}
              type="button"
              role="tab"
              aria-selected={active}
              onClick={() => setActiveTab(tab.id)}
              className={`inline-flex min-h-[32px] sm:min-h-[36px] flex-1 items-center justify-center gap-1 rounded-lg px-2.5 py-1 text-xs font-semibold transition-colors whitespace-nowrap shrink-0 ${
                active
                  ? 'bg-[#009E8F] text-white'
                  : 'text-[#526C72] hover:bg-[#F5F8F8] hover:text-[#152B30] dark:text-[#93B0B5] dark:hover:bg-[#172D32] dark:hover:text-[#EBF7F5]'
              }`}
            >
              <Icon className="h-3.5 w-3.5 shrink-0" aria-hidden="true" />
              <span>{tab.label}</span>
            </button>
          );
        })}
      </div>

      {/* Feedback banners */}
      {errorMessage && (
        <div role="alert" className="rounded-lg border border-[#DC3545]/40 bg-[#DC3545]/10 px-3 py-2 text-xs font-medium text-[#DC3545]">
          {errorMessage}
        </div>
      )}
      {statusMessage && !errorMessage && (
        <div role="status" className="rounded-lg border border-[#009E8F]/30 bg-[#EBF5F3] px-3 py-1.5 text-xs text-[#152B30] dark:border-[#22D7BE]/30 dark:bg-[#14292E] dark:text-[#EBF7F5]">
          {statusMessage}
        </div>
      )}
      {busyMessage && (
        <div className="rounded-lg border border-[#DCE7E6] bg-white px-3 py-1.5 text-xs font-semibold text-[#009E8F] dark:border-[#1E353A] dark:bg-[#101F23] dark:text-[#22D7BE]">
          {busyMessage}
        </div>
      )}

      {/* Empty State if no PDF loaded (except Merge section still works) */}
      {!pdfDoc && activeTab !== 'split-merge' ? (
        <section className="flex flex-col items-center justify-center rounded-xl sm:rounded-2xl border border-dashed border-[#CBDAD9] bg-white px-4 py-7 sm:py-10 text-center dark:border-[#244046] dark:bg-[#101F23]">
          <div className="flex h-10 w-10 items-center justify-center rounded-xl bg-[#EBF5F3] text-[#009E8F] dark:bg-[#172D32] dark:text-[#22D7BE]">
            <FileText className="h-5 w-5" aria-hidden="true" />
          </div>
          <h2 className="mt-2.5 text-sm sm:text-base font-bold text-[#152B30] dark:text-[#EBF7F5]">
            Chọn tệp PDF để bắt đầu
          </h2>
          <p className="mt-1 text-xs text-[#526C72] dark:text-[#93B0B5]">
            Xem · Tách/Ghép · Ảnh/Word/Excel · Sửa chữ &amp; Ảnh · Nén
          </p>
          <div className="mt-3.5 grid w-full max-w-xs grid-cols-2 gap-2">
            <button
              type="button"
              onClick={() => fileInputRef.current?.click()}
              className="inline-flex min-h-[36px] sm:min-h-[40px] items-center justify-center gap-1.5 rounded-lg sm:rounded-xl bg-[#009E8F] px-3 text-xs sm:text-sm font-semibold text-white hover:bg-[#008679] whitespace-nowrap"
            >
              <Upload className="h-3.5 w-3.5" aria-hidden="true" />
              <span>Tải PDF</span>
            </button>
            <button
              type="button"
              onClick={handleLoadSamplePdf}
              className="inline-flex min-h-[36px] sm:min-h-[40px] items-center justify-center gap-1.5 rounded-lg sm:rounded-xl border border-[#DCE7E6] px-3 text-xs sm:text-sm font-semibold text-[#152B30] hover:bg-[#F5F8F8] whitespace-nowrap dark:border-[#1E353A] dark:text-[#EBF7F5] dark:hover:bg-[#172D32]"
            >
              <FilePlus2 className="h-3.5 w-3.5 text-[#009E8F]" aria-hidden="true" />
              <span>PDF mẫu</span>
            </button>
          </div>
        </section>
      ) : (
        <>
          {/* File Metadata Strip */}
          {pdfDoc && pdfBytes && (
            <div className="flex flex-wrap items-center justify-between gap-2 rounded-xl border border-[#DCE7E6] bg-white px-3 py-1.5 text-xs dark:border-[#1E353A] dark:bg-[#101F23]">
              <div className="flex flex-wrap items-center gap-1.5 text-[#526C72] dark:text-[#93B0B5]">
                <span className="font-semibold text-[#152B30] dark:text-[#EBF7F5]">{fileName}</span>
                <span aria-hidden="true">·</span>
                <span className="font-mono-num">{numPages} trang</span>
                <span aria-hidden="true">·</span>
                <span className="font-mono-num">{formatFileSize(pdfBytes.length)}</span>
              </div>
              <div className="flex items-center gap-1.5">
                <button
                  type="button"
                  onClick={() => setCurrentPage((p) => Math.max(1, p - 1))}
                  disabled={currentPage <= 1}
                  aria-label="Trang trước"
                  className="flex h-7 w-7 items-center justify-center rounded-lg border border-[#DCE7E6] disabled:opacity-40 dark:border-[#1E353A]"
                >
                  <ChevronLeft className="h-3.5 w-3.5" aria-hidden="true" />
                </button>
                <span className="font-mono-num text-xs font-semibold text-[#152B30] dark:text-[#EBF7F5]">
                  Trang {currentPage} / {numPages}
                </span>
                <button
                  type="button"
                  onClick={() => setCurrentPage((p) => Math.min(numPages, p + 1))}
                  disabled={currentPage >= numPages}
                  aria-label="Trang sau"
                  className="flex h-7 w-7 items-center justify-center rounded-lg border border-[#DCE7E6] disabled:opacity-40 dark:border-[#1E353A]"
                >
                  <ChevronRight className="h-3.5 w-3.5" aria-hidden="true" />
                </button>
              </div>
            </div>
          )}

          {/* TAB 1: VIEW PDF */}
          {activeTab === 'view' && pdfDoc && (
            <div className="grid grid-cols-1 gap-3 sm:gap-5 lg:grid-cols-[minmax(0,1fr)_330px]">
              <div className="min-w-0 overflow-hidden rounded-xl sm:rounded-2xl border border-[#DCE7E6] bg-white dark:border-[#1E353A] dark:bg-[#101F23]">
                <div className="flex flex-wrap items-center justify-between gap-1.5 border-b border-[#E6EFEF] px-2.5 py-1.5 dark:border-[#1B3136]">
                  <span className="text-xs font-semibold text-[#526C72] dark:text-[#93B0B5]">
                    Trình xem PDF
                  </span>
                  <div className="flex items-center gap-1">
                    <div
                      role="group"
                      aria-label="Chế độ tỷ lệ xem PDF"
                      className="inline-flex rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] p-0.5 dark:border-[#1E353A] dark:bg-[#0D1A1E]"
                    >
                      <button
                        type="button"
                        onClick={() => setZoomMode('fit')}
                        aria-pressed={zoomMode === 'fit'}
                        className={`min-h-[26px] rounded-md px-2 text-[11px] font-semibold whitespace-nowrap transition-colors ${
                          zoomMode === 'fit'
                            ? 'bg-[#009E8F] text-white'
                            : 'text-[#526C72] hover:text-[#152B30] dark:text-[#93B0B5]'
                        }`}
                      >
                        Vừa màn
                      </button>
                      <button
                        type="button"
                        onClick={() => setZoomMode('actual')}
                        aria-pressed={zoomMode === 'actual'}
                        className={`min-h-[26px] rounded-md px-2 font-mono-num text-[11px] font-semibold whitespace-nowrap transition-colors ${
                          zoomMode === 'actual'
                            ? 'bg-[#009E8F] text-white'
                            : 'text-[#526C72] hover:text-[#152B30] dark:text-[#93B0B5]'
                        }`}
                      >
                        100%
                      </button>
                    </div>
                    <button
                      type="button"
                      onClick={() => {
                        setCustomZoom(stepPreviewScale(effectiveZoom, 'out'));
                        setZoomMode('custom');
                      }}
                      aria-label="Thu nhỏ PDF"
                      className="flex h-7 w-7 items-center justify-center rounded-lg border border-[#DCE7E6] hover:bg-[#F6F9F9] dark:border-[#1E353A] dark:hover:bg-[#172D32]"
                    >
                      <ZoomOut className="h-3.5 w-3.5" aria-hidden="true" />
                    </button>
                    <span className="min-w-[34px] text-center font-mono-num text-[11px] font-semibold">
                      {Math.round(effectiveZoom * 100)}%
                    </span>
                    <button
                      type="button"
                      onClick={() => {
                        setCustomZoom(stepPreviewScale(effectiveZoom, 'in'));
                        setZoomMode('custom');
                      }}
                      aria-label="Phóng to PDF"
                      className="flex h-7 w-7 items-center justify-center rounded-lg border border-[#DCE7E6] hover:bg-[#F6F9F9] dark:border-[#1E353A] dark:hover:bg-[#172D32]"
                    >
                      <ZoomIn className="h-3.5 w-3.5" aria-hidden="true" />
                    </button>
                  </div>
                </div>
                <div
                  ref={pdfStageRef}
                  data-testid="pdf-viewer-stage"
                  style={{ WebkitOverflowScrolling: 'touch' }}
                  className="max-h-[60vh] overflow-auto bg-[#E2ECEB] p-1.5 sm:max-h-[720px] sm:p-3.5 dark:bg-[#0B1518]"
                >
                  <div
                    style={{
                      width: `${renderedCanvasCssWidth}px`,
                      height: `${renderedCanvasCssHeight}px`,
                      marginLeft: renderedCanvasCssWidth < stageWidth - 16 ? 'auto' : 0,
                      marginRight: renderedCanvasCssWidth < stageWidth - 16 ? 'auto' : 0,
                    }}
                    className="shrink-0"
                  >
                    <canvas
                      ref={canvasRef}
                      data-testid="pdf-viewer-canvas"
                      style={{
                        width: `${renderedCanvasCssWidth}px`,
                        height: `${renderedCanvasCssHeight}px`,
                      }}
                      className="block rounded-xs bg-white shadow-md"
                    />
                  </div>
                </div>
              </div>

              <aside className="rounded-xl sm:rounded-2xl border border-[#DCE7E6] bg-white p-3 sm:p-4 dark:border-[#1E353A] dark:bg-[#101F23]">
                <h2 className="text-xs sm:text-sm font-bold text-[#152B30] dark:text-[#EBF7F5]">
                  Nội dung chữ trích xuất (Trang {currentPage})
                </h2>
                {extracted && extracted.typography.detectedFonts.length > 0 ? (
                  <p className="mt-0.5 font-mono-num text-[11px] text-[#526C72] dark:text-[#93B0B5]">
                    Font: {extracted.typography.detectedFonts.join(', ')} · Cỡ chữ:{' '}
                    {extracted.typography.minSizePt}–{extracted.typography.maxSizePt}pt
                    {extracted.typography.hasBold ? ' · Đậm' : ''}
                    {extracted.typography.hasItalic ? ' · Nghiêng' : ''}
                  </p>
                ) : (
                  <p className="mt-0.5 text-xs text-[#526C72] dark:text-[#93B0B5]">
                    Sao chép nhanh hoặc chuyển sang Word / Excel.
                  </p>
                )}
                <textarea
                  readOnly
                  value={extracted?.pagesText[currentPage - 1] || '(Không phát hiện lớp văn bản trên trang này)'}
                  rows={10}
                  aria-label="Văn bản trích xuất từ trang PDF"
                  className="mt-2.5 w-full rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] p-2.5 font-mono text-xs leading-relaxed text-[#152B30] dark:border-[#1E353A] dark:bg-[#0D1A1E] dark:text-[#D9ECE9]"
                />
                <div className="mt-2.5 grid grid-cols-2 gap-1.5">
                  <button
                    type="button"
                    onClick={handleConvertToWord}
                    className="min-h-[34px] sm:min-h-[38px] rounded-lg border border-[#DCE7E6] px-2.5 text-xs font-semibold hover:bg-[#EBF5F3] whitespace-nowrap dark:border-[#1E353A] dark:hover:bg-[#172D32]"
                  >
                    Xuất Word (.docx)
                  </button>
                  <button
                    type="button"
                    onClick={handleConvertToExcel}
                    className="min-h-[34px] sm:min-h-[38px] rounded-lg border border-[#DCE7E6] px-2.5 text-xs font-semibold hover:bg-[#EBF5F3] whitespace-nowrap dark:border-[#1E353A] dark:hover:bg-[#172D32]"
                  >
                    Xuất Excel (.xlsx)
                  </button>
                </div>
              </aside>
            </div>
          )}

          {/* TAB 2: SPLIT & MERGE */}
          {activeTab === 'split-merge' && (
            <div className="grid gap-3 sm:gap-4 lg:grid-cols-2">
              {/* Split */}
              <section className="rounded-xl sm:rounded-2xl border border-[#DCE7E6] bg-white p-3 sm:p-4 dark:border-[#1E353A] dark:bg-[#101F23]">
                <div className="flex items-center gap-1.5">
                  <Scissors className="h-4 w-4 text-[#009E8F]" aria-hidden="true" />
                  <h2 className="text-sm sm:text-base font-bold text-[#152B30] dark:text-[#EBF7F5]">
                    Tách trang từ PDF đang mở
                  </h2>
                </div>
                {!pdfDoc ? (
                  <p className="mt-2 text-xs sm:text-sm text-[#526C72] dark:text-[#93B0B5]">
                    Hãy tải một tệp PDF hoặc bấm &quot;PDF mẫu&quot; ở góc trên để chọn trang cần tách.
                  </p>
                ) : (
                  <div className="mt-3 space-y-2.5">
                    <label className="block">
                      <span className="text-xs font-semibold text-[#314A50] dark:text-[#B9D0D4]">
                        Nhập khoảng trang cần tách (Tổng {numPages} trang, ví dụ: 1 hoặc 1-2)
                      </span>
                      <input
                        type="text"
                        value={splitRangeInput}
                        onChange={(e) => setSplitRangeInput(e.target.value)}
                        placeholder="1-2, 4"
                        className="mt-1 h-8 sm:h-9 w-full rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] px-2.5 font-mono-num text-xs sm:text-sm dark:border-[#1E353A] dark:bg-[#0D1A1E]"
                      />
                    </label>
                    <p className="text-xs text-[#526C72] dark:text-[#93B0B5]">
                      {parsedSplitPages.length > 0 ? (
                        <>
                          Sẽ tách <strong className="font-mono-num text-[#152B30] dark:text-[#EBF7F5]">{parsedSplitPages.length}</strong> trang:{' '}
                          <span className="font-mono-num">{parsedSplitPages.join(', ')}</span>
                        </>
                      ) : (
                        <span className="text-[#DC3545]">Khoảng trang chưa hợp lệ (1 đến {numPages}).</span>
                      )}
                    </p>
                    <button
                      type="button"
                      onClick={handleSplitDownload}
                      disabled={parsedSplitPages.length === 0}
                      className="inline-flex min-h-[36px] sm:min-h-[40px] items-center gap-1.5 rounded-lg sm:rounded-xl bg-[#009E8F] px-3.5 py-1.5 text-xs sm:text-sm font-semibold text-white hover:bg-[#008679] disabled:opacity-40 whitespace-nowrap"
                    >
                      <Download className="h-3.5 w-3.5" aria-hidden="true" />
                      <span>Tách & Tải tệp PDF mới</span>
                    </button>
                  </div>
                )}
              </section>

              {/* Merge */}
              <section className="rounded-xl sm:rounded-2xl border border-[#DCE7E6] bg-white p-3 sm:p-4 dark:border-[#1E353A] dark:bg-[#101F23]">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <div className="flex items-center gap-1.5">
                    <Layers className="h-4 w-4 text-[#009E8F]" aria-hidden="true" />
                    <h2 className="text-sm sm:text-base font-bold text-[#152B30] dark:text-[#EBF7F5]">
                      Ghép nhiều tệp PDF
                    </h2>
                  </div>
                  <div className="flex items-center gap-1.5">
                    {pdfBytes && (
                      <button
                        type="button"
                        onClick={handleAddCurrentToMerge}
                        className="min-h-[30px] rounded-lg border border-[#DCE7E6] px-2 text-xs font-semibold hover:bg-[#F6F9F9] whitespace-nowrap dark:border-[#1E353A] dark:hover:bg-[#172D32]"
                      >
                        + File đang mở
                      </button>
                    )}
                    <button
                      type="button"
                      onClick={() => mergeInputRef.current?.click()}
                      className="inline-flex min-h-[30px] items-center gap-1 rounded-lg bg-[#EBF5F3] px-2.5 text-xs font-semibold text-[#009E8F] hover:bg-[#DCEFED] whitespace-nowrap dark:bg-[#172D32] dark:text-[#22D7BE]"
                    >
                      <Plus className="h-3.5 w-3.5" aria-hidden="true" />
                      <span>Chọn PDF</span>
                    </button>
                    <input
                      ref={mergeInputRef}
                      type="file"
                      multiple
                      accept="application/pdf"
                      onChange={handleAddMergeFiles}
                      className="sr-only"
                      aria-label="Chọn nhiều tệp PDF để ghép"
                    />
                  </div>
                </div>

                {mergeQueue.length === 0 ? (
                  <p className="mt-2.5 rounded-lg border border-dashed border-[#DCE7E6] p-4 text-center text-xs text-[#526C72] dark:border-[#1E353A] dark:text-[#93B0B5]">
                    Thêm từ 2 tệp PDF trở lên để ghép thành một tài liệu hoàn chỉnh.
                  </p>
                ) : (
                  <ul className="mt-2.5 divide-y divide-[#E6EFEF] rounded-lg border border-[#DCE7E6] dark:divide-[#1B3136] dark:border-[#1E353A]">
                    {mergeQueue.map((entry, idx) => (
                      <li key={entry.id} className="flex items-center justify-between gap-2 px-2.5 py-1.5 text-xs">
                        <div className="min-w-0">
                          <span className="font-mono-num mr-1.5 text-[#526C72]">{idx + 1}.</span>
                          <span className="truncate font-semibold text-[#152B30] dark:text-[#EBF7F5]">
                            {entry.name}
                          </span>
                          <span className="ml-1.5 font-mono-num text-[#526C72] dark:text-[#93B0B5]">
                            ({formatFileSize(entry.size)})
                          </span>
                        </div>
                        <button
                          type="button"
                          onClick={() => setMergeQueue((q) => q.filter((item) => item.id !== entry.id))}
                          aria-label={`Xóa ${entry.name} khỏi danh sách ghép`}
                          className="rounded-lg p-1 text-[#526C72] hover:bg-[#DC3545]/10 hover:text-[#DC3545]"
                        >
                          <Trash2 className="h-3.5 w-3.5" aria-hidden="true" />
                        </button>
                      </li>
                    ))}
                  </ul>
                )}

                <button
                  type="button"
                  onClick={handleMergeDownload}
                  disabled={mergeQueue.length < 2}
                  className="mt-3 inline-flex min-h-[36px] sm:min-h-[40px] items-center gap-1.5 rounded-lg sm:rounded-xl bg-[#009E8F] px-3.5 py-1.5 text-xs sm:text-sm font-semibold text-white hover:bg-[#008679] disabled:opacity-40 whitespace-nowrap"
                >
                  <Download className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>Ghép & Tải PDF ({mergeQueue.length} tệp)</span>
                </button>
              </section>
            </div>
          )}

          {/* TAB 3: CONVERT PDF -> IMAGE / WORD / EXCEL */}
          {activeTab === 'convert' && pdfDoc && extracted && (
            <div className="space-y-3 sm:space-y-4">
              <div className="grid gap-2.5 sm:gap-3.5 md:grid-cols-3">
                {/* PDF -> Images */}
                <section className="flex flex-col justify-between rounded-xl sm:rounded-2xl border border-[#DCE7E6] bg-white p-3 sm:p-4 dark:border-[#1E353A] dark:bg-[#101F23]">
                  <div>
                    <div className="flex items-center gap-1.5 text-[#009E8F] dark:text-[#22D7BE]">
                      <ImageIcon className="h-4 w-4" aria-hidden="true" />
                      <h2 className="text-sm font-bold text-[#152B30] dark:text-[#EBF7F5]">
                        PDF sang Ảnh (PNG / JPG)
                      </h2>
                    </div>
                    <p className="mt-0.5 text-xs text-[#526C72] dark:text-[#93B0B5]">
                      Xuất 1 trang hoặc tất cả sang ZIP.
                    </p>
                    <div className="mt-2.5 grid grid-cols-2 gap-1.5">
                      <label className="text-xs">
                        <span className="font-medium text-[#526C72] dark:text-[#93B0B5]">Định dạng</span>
                        <select
                          value={imageFormat}
                          onChange={(e) => setImageFormat(e.target.value as 'png' | 'jpeg')}
                          className="mt-1 h-8 sm:h-9 w-full rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] px-2 text-xs font-semibold dark:border-[#1E353A] dark:bg-[#0D1A1E]"
                        >
                          <option value="png">PNG</option>
                          <option value="jpeg">JPG</option>
                        </select>
                      </label>
                      <label className="text-xs">
                        <span className="font-medium text-[#526C72] dark:text-[#93B0B5]">Độ nét</span>
                        <select
                          value={imageScale}
                          onChange={(e) => setImageScale(Number(e.target.value))}
                          className="mt-1 h-8 sm:h-9 w-full rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] px-2 text-xs font-semibold dark:border-[#1E353A] dark:bg-[#0D1A1E]"
                        >
                          <option value={1.5}>1.5×</option>
                          <option value={2}>2×</option>
                          <option value={2.5}>2.5×</option>
                        </select>
                      </label>
                    </div>
                  </div>
                  <div className="mt-3 grid grid-cols-2 md:grid-cols-1 gap-1.5">
                    <button
                      type="button"
                      onClick={handleConvertPageToSingleImage}
                      className="min-h-[34px] sm:min-h-[36px] rounded-lg border border-[#DCE7E6] px-2.5 text-xs font-semibold hover:bg-[#EBF5F3] whitespace-nowrap dark:border-[#1E353A] dark:hover:bg-[#172D32]"
                    >
                      Ảnh trang {currentPage}
                    </button>
                    <button
                      type="button"
                      onClick={handleConvertAllPagesToZip}
                      className="inline-flex min-h-[34px] sm:min-h-[36px] items-center justify-center gap-1 rounded-lg bg-[#009E8F] px-2.5 text-xs font-semibold text-white hover:bg-[#008679] whitespace-nowrap"
                    >
                      <FileArchive className="h-3.5 w-3.5" aria-hidden="true" />
                      <span>Tất cả {numPages} trang (.zip)</span>
                    </button>
                  </div>
                </section>

                {/* PDF -> Word */}
                <section className="flex flex-col justify-between rounded-xl sm:rounded-2xl border border-[#DCE7E6] bg-white p-3 sm:p-4 dark:border-[#1E353A] dark:bg-[#101F23]">
                  <div>
                    <div className="flex items-center gap-1.5 text-[#009E8F] dark:text-[#22D7BE]">
                      <FileText className="h-4 w-4" aria-hidden="true" />
                      <h2 className="text-sm font-bold text-[#152B30] dark:text-[#EBF7F5]">
                        PDF sang Word
                      </h2>
                    </div>
                    <p className="mt-1 font-mono-num text-xs text-[#526C72] dark:text-[#93B0B5]">
                      {extracted.pagesText.filter((t) => t.trim().length > 0).length}/{numPages} trang có chữ
                      {extracted.typography.detectedFonts.length > 0 && (
                        <>
                          {' '}
                          · {extracted.typography.detectedFonts[0]} {extracted.typography.minSizePt}–
                          {extracted.typography.maxSizePt}pt
                        </>
                      )}
                    </p>
                    <div
                      role="group"
                      aria-label="Chế độ định dạng khi xuất Word"
                      className="mt-2.5 grid grid-cols-2 gap-1 rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] p-0.5 dark:border-[#1E353A] dark:bg-[#0D1A1E]"
                    >
                      <button
                        type="button"
                        onClick={() => setWordFormatMode('preserve')}
                        aria-pressed={wordFormatMode === 'preserve'}
                        className={`min-h-[30px] rounded-md px-2 text-[11px] font-semibold transition-colors whitespace-nowrap ${
                          wordFormatMode === 'preserve'
                            ? 'bg-[#009E8F] text-white'
                            : 'text-[#526C72] hover:text-[#152B30] dark:text-[#93B0B5]'
                        }`}
                      >
                        Giữ định dạng gốc
                      </button>
                      <button
                        type="button"
                        onClick={() => setWordFormatMode('nd30')}
                        aria-pressed={wordFormatMode === 'nd30'}
                        className={`min-h-[30px] rounded-md px-2 text-[11px] font-semibold transition-colors whitespace-nowrap ${
                          wordFormatMode === 'nd30'
                            ? 'bg-[#009E8F] text-white'
                            : 'text-[#526C72] hover:text-[#152B30] dark:text-[#93B0B5]'
                        }`}
                      >
                        Chuẩn NĐ 30
                      </button>
                    </div>
                  </div>
                  <button
                    type="button"
                    onClick={handleConvertToWord}
                    className="mt-3 inline-flex min-h-[34px] sm:min-h-[38px] items-center justify-center gap-1.5 rounded-lg bg-[#009E8F] px-3 text-xs font-semibold text-white hover:bg-[#008679] whitespace-nowrap"
                  >
                    <Download className="h-3.5 w-3.5" aria-hidden="true" />
                    <span>Tải Word (.docx)</span>
                  </button>
                </section>

                {/* PDF -> Excel */}
                <section className="flex flex-col justify-between rounded-xl sm:rounded-2xl border border-[#DCE7E6] bg-white p-3 sm:p-4 dark:border-[#1E353A] dark:bg-[#101F23]">
                  <div>
                    <div className="flex items-center gap-1.5 text-[#009E8F] dark:text-[#22D7BE]">
                      <FileSpreadsheet className="h-4 w-4" aria-hidden="true" />
                      <h2 className="text-sm font-bold text-[#152B30] dark:text-[#EBF7F5]">
                        PDF sang Excel
                      </h2>
                    </div>
                    <p className="mt-1 font-mono-num text-xs text-[#526C72] dark:text-[#93B0B5]">
                      Trang {currentPage}: {(extracted.tablesByPage[currentPage - 1] ?? []).length} dòng
                    </p>
                  </div>
                  <button
                    type="button"
                    onClick={handleConvertToExcel}
                    className="mt-3 inline-flex min-h-[34px] sm:min-h-[38px] items-center justify-center gap-1.5 rounded-lg bg-[#009E8F] px-3 text-xs font-semibold text-white hover:bg-[#008679] whitespace-nowrap"
                  >
                    <Download className="h-3.5 w-3.5" aria-hidden="true" />
                    <span>Tải Excel (.xlsx)</span>
                  </button>
                </section>
              </div>

              {/* Extracted Table Preview */}
              <section className="rounded-xl sm:rounded-2xl border border-[#DCE7E6] bg-white p-3 sm:p-4 dark:border-[#1E353A] dark:bg-[#101F23]">
                <h3 className="text-xs sm:text-sm font-bold text-[#152B30] dark:text-[#EBF7F5]">
                  Xem trước dữ liệu bảng nhận diện (Trang {currentPage})
                </h3>
                <div className="mt-2 overflow-x-auto rounded-lg border border-[#DCE7E6] dark:border-[#1E353A]">
                  <table className="w-full border-collapse text-left text-xs">
                    <tbody className="divide-y divide-[#E6EFEF] dark:divide-[#1B3136]">
                      {(extracted.tablesByPage[currentPage - 1] ?? []).slice(0, 12).map((row, rIdx) => (
                        <tr key={rIdx} className={rIdx === 0 ? 'bg-[#F6F9F9] font-semibold dark:bg-[#0D1A1E]' : ''}>
                          {row.map((cell, cIdx) => (
                            <td key={cIdx} className="border-r border-[#E6EFEF] px-2.5 py-1.5 last:border-r-0 dark:border-[#1B3136]">
                              {cell}
                            </td>
                          ))}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </section>
            </div>
          )}

          {/* TAB 4: REAL IN-PLACE PDF TEXT EDITOR */}
          {activeTab === 'edit' && pdfDoc && pdfBytes && extracted && (
            <PdfRealTextEditor
              pdfDoc={pdfDoc}
              pdfBytes={pdfBytes}
              fileName={fileName}
              currentPage={currentPage}
              numPages={numPages}
              editableBlocksByPage={extracted.editableBlocksByPage}
              zoomMode={zoomMode}
              customZoom={customZoom}
              onSetZoomMode={setZoomMode}
              onSetCustomZoom={setCustomZoom}
              onPdfBytesUpdated={handlePdfBytesUpdatedInPlace}
              onError={setErrorMessage}
            />
          )}

          {/* TAB 5: COMPRESS PDF */}
          {activeTab === 'compress' && pdfDoc && pdfBytes && (
            <section className="max-w-3xl rounded-xl sm:rounded-2xl border border-[#DCE7E6] bg-white p-3 sm:p-4 dark:border-[#1E353A] dark:bg-[#101F23]">
              <h2 className="text-sm sm:text-base font-bold text-[#152B30] dark:text-[#EBF7F5]">
                Nén dung lượng PDF
              </h2>

              <div className="mt-2.5 grid grid-cols-3 gap-1.5 sm:gap-2">
                {(
                  [
                    ['light', 'Nhẹ nhất', '100 DPI'],
                    ['balanced', 'Cân bằng', '135 DPI'],
                    ['high', 'Sắc nét', '175 DPI'],
                  ] as const
                ).map(([id, title, sub]) => (
                  <button
                    key={id}
                    type="button"
                    onClick={() => setCompressPreset(id)}
                    className={`rounded-lg sm:rounded-xl border p-2 sm:p-2.5 text-left transition-colors ${
                      compressPreset === id
                        ? 'border-[#009E8F] bg-[#EBF5F3] dark:border-[#22D7BE] dark:bg-[#172D32]'
                        : 'border-[#DCE7E6] hover:bg-[#F6F9F9] dark:border-[#1E353A] dark:hover:bg-[#15282D]'
                    }`}
                  >
                    <div className="text-xs font-bold text-[#152B30] dark:text-[#EBF7F5]">{title}</div>
                    <div className="mt-0.5 text-[10.5px] text-[#526C72] dark:text-[#93B0B5]">{sub}</div>
                  </button>
                ))}
              </div>

              <label className="mt-3.5 block">
                <div className="mb-1 flex justify-between text-xs font-semibold">
                  <span>Chất lượng nén JPEG</span>
                  <span className="font-mono-num">{Math.round(compressQuality * 100)}%</span>
                </div>
                <input
                  type="range"
                  min={0.35}
                  max={0.92}
                  step={0.05}
                  value={compressQuality}
                  onChange={(e) => setCompressQuality(Number(e.target.value))}
                  className="pb-slider w-full"
                />
              </label>

              <div className="mt-3.5 flex flex-wrap items-center gap-2">
                <button
                  type="button"
                  onClick={handleRunCompression}
                  className="inline-flex min-h-[36px] sm:min-h-[40px] items-center gap-1.5 rounded-lg sm:rounded-xl bg-[#009E8F] px-4 text-xs sm:text-sm font-semibold text-white hover:bg-[#008679] whitespace-nowrap"
                >
                  <Minimize2 className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>Bắt đầu nén PDF</span>
                </button>

                {compressedResult && (
                  <button
                    type="button"
                    onClick={() =>
                      triggerBytesDownload(
                        compressedResult.bytes,
                        `${fileName.replace(/\.pdf$/i, '') || 'tai-lieu'}_nen.pdf`,
                        'application/pdf'
                      )
                    }
                    className="inline-flex min-h-[36px] sm:min-h-[40px] items-center gap-1.5 rounded-lg sm:rounded-xl border border-[#009E8F] px-3.5 text-xs sm:text-sm font-semibold text-[#009E8F] hover:bg-[#EBF5F3] whitespace-nowrap dark:border-[#22D7BE] dark:text-[#22D7BE] dark:hover:bg-[#172D32]"
                  >
                    <Download className="h-3.5 w-3.5" aria-hidden="true" />
                    <span>Tải PDF đã nén ({formatFileSize(compressedResult.size)})</span>
                  </button>
                )}
              </div>

              {compressedResult && (
                <div className="mt-3.5 grid grid-cols-3 gap-2.5 rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] p-3 dark:border-[#1E353A] dark:bg-[#0D1A1E]">
                  <div>
                    <div className="text-[11px] text-[#526C72] dark:text-[#93B0B5]">Dung lượng gốc</div>
                    <div className="mt-0.5 font-mono-num text-sm font-bold">
                      {formatFileSize(pdfBytes.length)}
                    </div>
                  </div>
                  <div>
                    <div className="text-[11px] text-[#526C72] dark:text-[#93B0B5]">Sau khi nén</div>
                    <div className="mt-0.5 font-mono-num text-sm font-bold text-[#009E8F] dark:text-[#22D7BE]">
                      {formatFileSize(compressedResult.size)}
                    </div>
                  </div>
                  <div>
                    <div className="text-[11px] text-[#526C72] dark:text-[#93B0B5]">Thay đổi</div>
                    <div className="mt-0.5 font-mono-num text-xs sm:text-sm font-bold">
                      {computeCompressionRatioPercent(pdfBytes.length, compressedResult.size) >= 0
                        ? `Giảm ${computeCompressionRatioPercent(pdfBytes.length, compressedResult.size)}%`
                        : `Tăng ${Math.abs(computeCompressionRatioPercent(pdfBytes.length, compressedResult.size))}% (file gốc là vector rất nhẹ)`}
                    </div>
                  </div>
                </div>
              )}
            </section>
          )}
        </>
      )}
    </div>
  );
};
