import React, { useRef, useState } from 'react';
import JSZip from 'jszip';
import {
  Download,
  FileArchive,
  FileText,
  Image as ImageIcon,
  ImagePlus,
  RefreshCw,
  Trash2,
  Upload,
} from 'lucide-react';
import type { BatchImageItem, ImageOutputFormat } from '../../types/office';
import {
  buildConvertedFileName,
  calculateTargetDimensions,
  computeCompressionRatioPercent,
  encodeImageDataToBmpBlob,
  formatFileSize,
} from '../../lib/office/imageConvert';
import {
  buildA4PdfFromImages,
  triggerBlobDownload,
  triggerBytesDownload,
} from '../../lib/office/officeExports';

function loadHtmlImage(dataUrl: string): Promise<HTMLImageElement> {
  return new Promise((resolve, reject) => {
    const img = new Image();
    img.onload = () => resolve(img);
    img.onerror = () => reject(new Error('Không thể đọc dữ liệu ảnh.'));
    img.src = dataUrl;
  });
}

function createSampleHighResImageDataUrl(): { dataUrl: string; size: number } {
  const canvas = document.createElement('canvas');
  canvas.width = 1600;
  canvas.height = 1000;
  const ctx = canvas.getContext('2d');
  if (!ctx) return { dataUrl: '', size: 0 };

  const grad = ctx.createLinearGradient(0, 0, 1600, 1000);
  grad.addColorStop(0, '#009E8F');
  grad.addColorStop(0.5, '#155E75');
  grad.addColorStop(1, '#0F172A');
  ctx.fillStyle = grad;
  ctx.fillRect(0, 0, 1600, 1000);

  // Subtle geometric cards to create realistic compression detail
  for (let i = 0; i < 40; i++) {
    ctx.fillStyle = `rgba(255, 255, 255, ${0.03 + (i % 5) * 0.018})`;
    ctx.fillRect((i * 117) % 1500, (i * 83) % 900, 220, 140);
  }

  ctx.fillStyle = '#FFFFFF';
  ctx.font = '700 54px "Be Vietnam Pro", Arial, sans-serif';
  ctx.fillText('OFFICE THNS52 · ẢNH MẪU CHẤT LƯỢNG CAO', 90, 440);
  ctx.font = '400 30px "Be Vietnam Pro", Arial, sans-serif';
  ctx.fillStyle = '#CCFBF1';
  ctx.fillText('1600 × 1000 px PNG · Dùng thử nén giảm dung lượng và đổi đuôi JPG / WEBP / BMP / PDF', 90, 505);

  const dataUrl = canvas.toDataURL('image/png');
  const approxBytes = Math.round(((dataUrl.split(',')[1]?.length ?? 0) * 3) / 4);
  return { dataUrl, size: approxBytes };
}

export const ImageToolsScreen: React.FC = () => {
  const [items, setItems] = useState<BatchImageItem[]>([]);
  const [targetFormat, setTargetFormat] = useState<ImageOutputFormat>('jpeg');
  const [quality, setQuality] = useState<number>(0.78);
  const [resizePreset, setResizePreset] = useState<'original' | '1920' | '1280' | '800' | 'custom'>('original');
  const [customWidth, setCustomWidth] = useState<number>(1280);
  const [customHeight, setCustomHeight] = useState<number>(1280);
  const [keepAspect, setKeepAspect] = useState<boolean>(true);
  const [jpgFillColor, setJpgFillColor] = useState<string>('#FFFFFF');
  const [busy, setBusy] = useState<boolean>(false);
  const [statusMessage, setStatusMessage] = useState<string | null>(null);

  const fileInputRef = useRef<HTMLInputElement>(null);

  const convertSingleItem = async (
    item: BatchImageItem,
    fmt: ImageOutputFormat,
    q: number,
    preset: typeof resizePreset,
    cW: number,
    cH: number,
    aspect: boolean,
    fill: string
  ): Promise<BatchImageItem> => {
    try {
      const img = await loadHtmlImage(item.originalDataUrl);
      const maxW =
        preset === 'original' ? null : preset === 'custom' ? cW : Number(preset);
      const maxH =
        preset === 'original' ? null : preset === 'custom' ? cH : Number(preset);

      const dims = calculateTargetDimensions(
        img.naturalWidth,
        img.naturalHeight,
        maxW,
        maxH,
        aspect
      );

      const canvas = document.createElement('canvas');
      canvas.width = dims.width;
      canvas.height = dims.height;
      const ctx = canvas.getContext('2d');
      if (!ctx) throw new Error('Không thể khởi tạo Canvas xử lý ảnh.');

      if (fmt === 'jpeg' || fmt === 'bmp') {
        ctx.fillStyle = fill;
        ctx.fillRect(0, 0, dims.width, dims.height);
      }
      ctx.drawImage(img, 0, 0, dims.width, dims.height);

      let outBlob: Blob;
      let outDataUrl: string;

      if (fmt === 'bmp') {
        const imgData = ctx.getImageData(0, 0, dims.width, dims.height);
        outBlob = encodeImageDataToBmpBlob(imgData);
        outDataUrl = await new Promise<string>((resolve) => {
          const reader = new FileReader();
          reader.onload = () => resolve(String(reader.result));
          reader.readAsDataURL(outBlob);
        });
      } else {
        const mime =
          fmt === 'jpeg' ? 'image/jpeg' : fmt === 'webp' ? 'image/webp' : 'image/png';
        outDataUrl = canvas.toDataURL(mime, fmt === 'png' ? undefined : q);
        outBlob = await fetch(outDataUrl).then((r) => r.blob());
      }

      return {
        ...item,
        convertedDataUrl: outDataUrl,
        convertedSize: outBlob.size,
        convertedWidth: dims.width,
        convertedHeight: dims.height,
        convertedFormat: fmt,
        status: 'done',
      };
    } catch (err) {
      return {
        ...item,
        status: 'error',
        errorMessage: err instanceof Error ? err.message : 'Lỗi xử lý ảnh',
      };
    }
  };

  const processBatch = async (
    sourceItems: BatchImageItem[],
    fmt = targetFormat,
    q = quality,
    preset = resizePreset
  ) => {
    if (sourceItems.length === 0) return;
    setBusy(true);
    try {
      const results: BatchImageItem[] = [];
      for (const item of sourceItems) {
        results.push(
          await convertSingleItem(
            item,
            fmt,
            q,
            preset,
            customWidth,
            customHeight,
            keepAspect,
            jpgFillColor
          )
        );
      }
      setItems(results);
      setStatusMessage(
        `Đã xử lý ${results.length} ảnh sang định dạng ${fmt.toUpperCase()} (chất lượng ${Math.round(q * 100)}%).`
      );
    } finally {
      setBusy(false);
    }
  };

  const handleUploadFiles = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = Array.from(e.target.files ?? []);
    e.target.value = '';
    if (files.length === 0) return;

    const loaded: BatchImageItem[] = [];
    for (const file of files) {
      const dataUrl = await new Promise<string>((resolve, reject) => {
        const reader = new FileReader();
        reader.onload = () => resolve(String(reader.result));
        reader.onerror = () => reject(new Error('Lỗi đọc tệp'));
        reader.readAsDataURL(file);
      });
      const img = await loadHtmlImage(dataUrl);
      loaded.push({
        id: `img-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
        originalName: file.name,
        originalType: file.type || 'image/png',
        originalSize: file.size,
        originalWidth: img.naturalWidth,
        originalHeight: img.naturalHeight,
        originalDataUrl: dataUrl,
        status: 'idle',
      });
    }

    const combined = [...items, ...loaded];
    await processBatch(combined);
  };

  const handleAddSampleImage = async () => {
    const sample = createSampleHighResImageDataUrl();
    const newItem: BatchImageItem = {
      id: `sample-${Date.now()}`,
      originalName: `anh_van_phong_mau_${items.length + 1}.png`,
      originalType: 'image/png',
      originalSize: sample.size,
      originalWidth: 1600,
      originalHeight: 1000,
      originalDataUrl: sample.dataUrl,
      status: 'idle',
    };
    await processBatch([...items, newItem]);
  };

  const handleDownloadSingle = async (item: BatchImageItem) => {
    if (!item.convertedDataUrl || !item.convertedFormat) return;
    const blob = await fetch(item.convertedDataUrl).then((r) => r.blob());
    triggerBlobDownload(blob, buildConvertedFileName(item.originalName, item.convertedFormat));
  };

  const handleDownloadAllZip = async () => {
    const ready = items.filter((i) => i.convertedDataUrl && i.convertedFormat);
    if (ready.length === 0) return;
    const zip = new JSZip();
    for (const item of ready) {
      const base64 = item.convertedDataUrl!.split(',')[1] ?? '';
      zip.file(buildConvertedFileName(item.originalName, item.convertedFormat!), base64, {
        base64: true,
      });
    }
    const zipBlob = await zip.generateAsync({ type: 'blob' });
    triggerBlobDownload(zipBlob, `THNS52_anh_${targetFormat}.zip`);
  };

  const handleExportAllToPdf = async () => {
    const urls = items.map((i) => i.convertedDataUrl || i.originalDataUrl).filter(Boolean);
    if (urls.length === 0) return;
    setBusy(true);
    try {
      const pdfBytes = await buildA4PdfFromImages(urls);
      triggerBytesDownload(pdfBytes, `THNS52_gop_${urls.length}_anh.pdf`, 'application/pdf');
      setStatusMessage(`Đã gộp ${urls.length} ảnh thành tệp PDF chuẩn A4.`);
    } finally {
      setBusy(false);
    }
  };

  const totalOriginal = items.reduce((s, i) => s + i.originalSize, 0);
  const totalConverted = items.reduce((s, i) => s + (i.convertedSize ?? i.originalSize), 0);
  const totalSavedPercent = computeCompressionRatioPercent(totalOriginal, totalConverted);

  return (
    <div className="mx-auto max-w-7xl space-y-2.5 px-2.5 py-2.5 sm:space-y-4 sm:px-5 sm:py-4 lg:space-y-5 lg:px-8 lg:py-5">
      {/* Compact Header & Upload Actions */}
      <div className="flex flex-col gap-2 sm:flex-row sm:items-center sm:justify-between sm:gap-3">
        <h1 className="hidden text-xl font-bold tracking-tight text-[#152B30] lg:block dark:text-[#EBF7F5]">
          Nén & Đổi Đuôi File Ảnh
        </h1>

        <div className="grid grid-cols-2 gap-1.5 sm:flex sm:items-center sm:gap-2">
          <button
            type="button"
            onClick={() => fileInputRef.current?.click()}
            className="inline-flex min-h-[36px] items-center justify-center gap-1.5 rounded-lg bg-[#009E8F] px-3 text-xs font-semibold text-white hover:bg-[#008679] active:scale-[0.98] whitespace-nowrap sm:min-h-[40px] sm:rounded-xl sm:px-4 sm:text-sm"
          >
            <Upload className="h-3.5 w-3.5 shrink-0 sm:h-4 sm:w-4" aria-hidden="true" />
            <span>Chọn ảnh</span>
          </button>
          <button
            type="button"
            onClick={handleAddSampleImage}
            className="inline-flex min-h-[36px] items-center justify-center gap-1.5 rounded-lg border border-[#DCE7E6] bg-white px-3 text-xs font-semibold text-[#152B30] hover:bg-[#EBF5F3] active:scale-[0.98] whitespace-nowrap sm:min-h-[40px] sm:rounded-xl sm:px-4 sm:text-sm dark:border-[#1E353A] dark:bg-[#101F23] dark:text-[#EBF7F5] dark:hover:bg-[#172D32]"
          >
            <ImagePlus className="h-3.5 w-3.5 shrink-0 text-[#009E8F] sm:h-4 sm:w-4" aria-hidden="true" />
            <span>Ảnh mẫu</span>
          </button>
          <input
            ref={fileInputRef}
            type="file"
            accept="image/*"
            multiple
            onChange={handleUploadFiles}
            className="sr-only"
            aria-label="Chọn nhiều tệp ảnh để nén và đổi định dạng"
          />
        </div>
      </div>

      {statusMessage && (
        <div role="status" className="rounded-lg border border-[#009E8F]/30 bg-[#EBF5F3] px-3 py-1.5 text-xs text-[#152B30] sm:rounded-xl sm:px-3.5 sm:py-2 dark:border-[#22D7BE]/30 dark:bg-[#14292E] dark:text-[#EBF7F5]">
          {statusMessage}
        </div>
      )}

      {/* Settings Bar */}
      <section className="rounded-xl border border-[#DCE7E6] bg-white p-3 sm:rounded-2xl sm:p-4 dark:border-[#1E353A] dark:bg-[#101F23]">
        <div className="grid gap-2.5 sm:gap-3.5 md:grid-cols-2 lg:grid-cols-4">
          {/* Format */}
          <div>
            <span className="text-[11px] font-semibold text-[#314A50] sm:text-xs dark:text-[#B9D0D4]">
              Định dạng
            </span>
            <div className="mt-1 grid grid-cols-4 gap-1 sm:mt-1.5 sm:gap-1.5">
              {(['jpeg', 'png', 'webp', 'bmp'] as ImageOutputFormat[]).map((fmt) => (
                <button
                  key={fmt}
                  type="button"
                  onClick={() => {
                    setTargetFormat(fmt);
                    if (items.length > 0) processBatch(items, fmt, quality, resizePreset);
                  }}
                  className={`min-h-[32px] rounded-lg border text-[11px] font-bold uppercase transition-colors sm:min-h-[36px] sm:text-xs ${
                    targetFormat === fmt
                      ? 'border-[#009E8F] bg-[#009E8F] text-white'
                      : 'border-[#DCE7E6] bg-[#F6F9F9] text-[#314A50] hover:bg-[#EBF5F3] dark:border-[#1E353A] dark:bg-[#0D1A1E] dark:text-[#B9D0D4]'
                  }`}
                >
                  {fmt === 'jpeg' ? 'JPG' : fmt}
                </button>
              ))}
            </div>
          </div>

          {/* Quality */}
          <div>
            <div className="flex items-center justify-between text-[11px] font-semibold text-[#314A50] sm:text-xs dark:text-[#B9D0D4]">
              <span>Chất lượng</span>
              <span className="font-mono-num">{Math.round(quality * 100)}%</span>
            </div>
            <input
              type="range"
              min={0.15}
              max={1}
              step={0.05}
              value={quality}
              disabled={targetFormat === 'png' || targetFormat === 'bmp'}
              onChange={(e) => setQuality(Number(e.target.value))}
              aria-label="Chất lượng nén ảnh"
              className="pb-slider mt-2.5 w-full disabled:opacity-40 sm:mt-3"
            />
          </div>

          {/* Resize */}
          <div>
            <label className="block">
              <span className="text-[11px] font-semibold text-[#314A50] sm:text-xs dark:text-[#B9D0D4]">
                Kích thước
              </span>
              <select
                value={resizePreset}
                onChange={(e) => setResizePreset(e.target.value as typeof resizePreset)}
                className="mt-1 h-8 w-full rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] px-2.5 text-xs font-semibold sm:mt-1.5 sm:h-9 sm:px-3 dark:border-[#1E353A] dark:bg-[#0D1A1E]"
              >
                <option value="original">Giữ nguyên gốc</option>
                <option value="1920">Tối đa 1920 px</option>
                <option value="1280">Tối đa 1280 px</option>
                <option value="800">Tối đa 800 px</option>
                <option value="custom">Tùy chỉnh W × H</option>
              </select>
            </label>
          </div>

          {/* Apply Action */}
          <div className="flex flex-col justify-end">
            <button
              type="button"
              disabled={items.length === 0 || busy}
              onClick={() => processBatch(items)}
              className="inline-flex min-h-[34px] w-full items-center justify-center gap-1.5 rounded-lg bg-[#009E8F] px-3 text-xs font-semibold text-white hover:bg-[#008679] disabled:opacity-40 sm:min-h-[38px] sm:rounded-xl sm:px-4"
            >
              <RefreshCw className={`h-3.5 w-3.5 ${busy ? 'animate-spin' : ''}`} aria-hidden="true" />
              <span>Áp dụng</span>
            </button>
          </div>
        </div>

        {resizePreset === 'custom' && (
          <div className="mt-4 flex flex-wrap items-center gap-3 border-t border-[#E6EFEF] pt-4 text-xs dark:border-[#1B3136]">
            <label className="flex items-center gap-2">
              <span>Rộng tối đa (px)</span>
              <input
                type="number"
                min={64}
                max={6000}
                value={customWidth}
                onChange={(e) => setCustomWidth(Number(e.target.value) || 800)}
                className="w-24 rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] px-2.5 py-1.5 font-mono-num dark:border-[#1E353A] dark:bg-[#0D1A1E]"
              />
            </label>
            <label className="flex items-center gap-2">
              <span>Cao tối đa (px)</span>
              <input
                type="number"
                min={64}
                max={6000}
                value={customHeight}
                onChange={(e) => setCustomHeight(Number(e.target.value) || 800)}
                className="w-24 rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] px-2.5 py-1.5 font-mono-num dark:border-[#1E353A] dark:bg-[#0D1A1E]"
              />
            </label>
            <label className="flex items-center gap-2">
              <input
                type="checkbox"
                checked={keepAspect}
                onChange={(e) => setKeepAspect(e.target.checked)}
                className="h-4 w-4 accent-[#009E8F]"
              />
              <span>Giữ đúng tỷ lệ khung hình</span>
            </label>
            {(targetFormat === 'jpeg' || targetFormat === 'bmp') && (
              <label className="flex items-center gap-2">
                <span>Màu nền thay vùng trong suốt</span>
                <input
                  type="color"
                  value={jpgFillColor}
                  onChange={(e) => setJpgFillColor(e.target.value)}
                  className="h-7 w-9 cursor-pointer rounded border border-[#DCE7E6]"
                />
              </label>
            )}
          </div>
        )}
      </section>

      {/* Batch Results */}
      {items.length === 0 ? (
        <section className="flex flex-col items-center justify-center rounded-xl border border-dashed border-[#CBDAD9] bg-white px-4 py-7 text-center sm:rounded-2xl sm:py-9 dark:border-[#244046] dark:bg-[#101F23]">
          <div className="flex h-10 w-10 items-center justify-center rounded-xl bg-[#EBF5F3] text-[#009E8F] sm:h-11 sm:w-11 dark:bg-[#172D32] dark:text-[#22D7BE]">
            <ImageIcon className="h-5 w-5" aria-hidden="true" />
          </div>
          <h2 className="mt-2.5 text-sm font-bold text-[#152B30] sm:text-base dark:text-[#EBF7F5]">
            Chọn ảnh để nén & đổi đuôi
          </h2>
          <p className="mt-0.5 text-[11px] text-[#526C72] sm:text-xs dark:text-[#93B0B5]">
            JPG · PNG · WEBP · BMP · PDF
          </p>
        </section>
      ) : (
        <section className="space-y-2.5 sm:space-y-3">
          {/* Batch Summary & Bulk Downloads */}
          <div className="flex flex-col gap-2 rounded-xl border border-[#DCE7E6] bg-white p-3 sm:flex-row sm:items-center sm:justify-between sm:rounded-2xl sm:p-3.5 dark:border-[#1E353A] dark:bg-[#101F23]">
            <div className="flex flex-wrap items-center gap-x-2 gap-y-0.5 text-xs">
              <strong className="font-mono-num text-[#152B30] dark:text-[#EBF7F5]">{items.length} ảnh</strong>
              <span aria-hidden="true" className="text-[#94AEB2]">·</span>
              <span className="font-mono-num text-[#526C72] dark:text-[#93B0B5]">
                {formatFileSize(totalOriginal)} →{' '}
                <strong className="text-[#009E8F] dark:text-[#22D7BE]">
                  {formatFileSize(totalConverted)}
                </strong>
              </span>
              <span aria-hidden="true" className="text-[#94AEB2]">·</span>
              <span className="font-mono-num font-semibold text-[#16A34A] dark:text-[#4ADE80]">
                {totalSavedPercent >= 0
                  ? `-${totalSavedPercent}%`
                  : `+${Math.abs(totalSavedPercent)}%`}
              </span>
            </div>

            <div className="grid grid-cols-3 gap-1.5 sm:flex sm:items-center">
              <button
                type="button"
                onClick={handleExportAllToPdf}
                className="inline-flex min-h-[32px] items-center justify-center gap-1 rounded-lg border border-[#DCE7E6] px-2 text-xs font-semibold hover:bg-[#EBF5F3] sm:min-h-[36px] sm:px-2.5 whitespace-nowrap dark:border-[#1E353A] dark:hover:bg-[#172D32]"
              >
                <FileText className="h-3.5 w-3.5 text-[#009E8F]" aria-hidden="true" />
                <span>PDF</span>
              </button>
              <button
                type="button"
                onClick={handleDownloadAllZip}
                className="inline-flex min-h-[32px] items-center justify-center gap-1 rounded-lg bg-[#009E8F] px-2.5 text-xs font-semibold text-white hover:bg-[#008679] sm:min-h-[36px] sm:px-3 whitespace-nowrap"
              >
                <FileArchive className="h-3.5 w-3.5" aria-hidden="true" />
                <span>Tải ZIP</span>
              </button>
              <button
                type="button"
                onClick={() => setItems([])}
                className="inline-flex min-h-[32px] items-center justify-center rounded-lg border border-[#DC3545]/40 px-2 text-xs font-semibold text-[#DC3545] hover:bg-[#DC3545]/10 sm:min-h-[36px] sm:px-2.5 whitespace-nowrap"
              >
                Xóa hết
              </button>
            </div>
          </div>

          {/* Mobile Stacked Result Cards (zero horizontal scroll) */}
          <div className="space-y-2 md:hidden">
            {items.map((item) => {
              const saved =
                item.convertedSize !== undefined
                  ? computeCompressionRatioPercent(item.originalSize, item.convertedSize)
                  : 0;
              const outName = item.convertedFormat
                ? buildConvertedFileName(item.originalName, item.convertedFormat)
                : item.originalName;

              return (
                <article
                  key={item.id}
                  className="flex items-center gap-2.5 rounded-xl border border-[#DCE7E6] bg-white p-2.5 dark:border-[#1E353A] dark:bg-[#101F23]"
                >
                  <img
                    src={item.convertedDataUrl || item.originalDataUrl}
                    alt={item.originalName}
                    referrerPolicy="no-referrer"
                    className="h-11 w-11 shrink-0 rounded-lg border border-[#DCE7E6] object-cover dark:border-[#1E353A]"
                  />
                  <div className="min-w-0 flex-1">
                    <div className="truncate text-xs font-bold text-[#152B30] dark:text-[#EBF7F5]">
                      {outName}
                    </div>
                    <div className="mt-0.5 flex flex-wrap items-center gap-x-1 font-mono-num text-[11px] text-[#526C72] dark:text-[#93B0B5]">
                      <span>{formatFileSize(item.originalSize)}</span>
                      <span>→</span>
                      <strong className="text-[#009E8F] dark:text-[#22D7BE]">
                        {item.convertedSize !== undefined ? formatFileSize(item.convertedSize) : '...'}
                      </strong>
                      {item.convertedSize !== undefined && (
                        <span
                          className={
                            saved >= 0
                              ? 'font-semibold text-[#16A34A] dark:text-[#4ADE80]'
                              : 'font-semibold text-[#D97706] dark:text-[#FBBF24]'
                          }
                        >
                          ({saved >= 0 ? `-${saved}%` : `+${Math.abs(saved)}%`})
                        </span>
                      )}
                    </div>
                  </div>
                  <div className="flex shrink-0 items-center gap-1">
                    <button
                      type="button"
                      disabled={!item.convertedDataUrl}
                      onClick={() => handleDownloadSingle(item)}
                      aria-label={`Tải về ${outName}`}
                      className="flex h-8 w-8 items-center justify-center rounded-lg bg-[#009E8F] text-white hover:bg-[#008679] disabled:opacity-40"
                    >
                      <Download className="h-3.5 w-3.5" aria-hidden="true" />
                    </button>
                    <button
                      type="button"
                      onClick={() => setItems((prev) => prev.filter((x) => x.id !== item.id))}
                      aria-label={`Xóa ảnh ${item.originalName}`}
                      className="flex h-8 w-8 items-center justify-center rounded-lg text-[#526C72] hover:bg-[#DC3545]/10 hover:text-[#DC3545]"
                    >
                      <Trash2 className="h-3.5 w-3.5" aria-hidden="true" />
                    </button>
                  </div>
                </article>
              );
            })}
          </div>

          {/* Desktop Item Table */}
          <div className="hidden overflow-hidden rounded-2xl border border-[#DCE7E6] bg-white md:block dark:border-[#1E353A] dark:bg-[#101F23]">
            <div className="overflow-x-auto">
              <table className="w-full border-collapse text-left text-xs">
                <thead>
                  <tr className="border-b border-[#DCE7E6] bg-[#F6F9F9] text-[#526C72] dark:border-[#1E353A] dark:bg-[#0D1A1E] dark:text-[#93B0B5]">
                    <th className="px-4 py-3">Ảnh & Tên file</th>
                    <th className="px-4 py-3">Gốc</th>
                    <th className="px-4 py-3">Sau đổi</th>
                    <th className="px-4 py-3 text-right">Hiệu quả</th>
                    <th className="px-4 py-3 text-right">Thao tác</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-[#E6EFEF] dark:divide-[#1B3136]">
                  {items.map((item) => {
                    const saved =
                      item.convertedSize !== undefined
                        ? computeCompressionRatioPercent(item.originalSize, item.convertedSize)
                        : 0;
                    const outName = item.convertedFormat
                      ? buildConvertedFileName(item.originalName, item.convertedFormat)
                      : item.originalName;

                    return (
                      <tr key={item.id} className="hover:bg-[#F6F9F9] dark:hover:bg-[#15282D]">
                        <td className="px-4 py-3">
                          <div className="flex items-center gap-3">
                            <img
                              src={item.convertedDataUrl || item.originalDataUrl}
                              alt={item.originalName}
                              referrerPolicy="no-referrer"
                              className="h-12 w-16 shrink-0 rounded-lg border border-[#DCE7E6] object-cover"
                            />
                            <div className="min-w-0">
                              <div className="truncate font-semibold text-[#152B30] dark:text-[#EBF7F5]">
                                {outName}
                              </div>
                              <div className="text-[11px] text-[#526C72] dark:text-[#93B0B5]">
                                Gốc: {item.originalName}
                              </div>
                            </div>
                          </div>
                        </td>
                        <td className="px-4 py-3 font-mono-num text-[#526C72] dark:text-[#93B0B5]">
                          <div>{formatFileSize(item.originalSize)}</div>
                          <div className="text-[11px]">
                            {item.originalWidth} × {item.originalHeight} px
                          </div>
                        </td>
                        <td className="px-4 py-3 font-mono-num text-[#152B30] dark:text-[#EBF7F5]">
                          {item.convertedSize !== undefined ? (
                            <>
                              <div className="font-semibold text-[#009E8F] dark:text-[#22D7BE]">
                                {formatFileSize(item.convertedSize)} · {item.convertedFormat?.toUpperCase()}
                              </div>
                              <div className="text-[11px] text-[#526C72] dark:text-[#93B0B5]">
                                {item.convertedWidth} × {item.convertedHeight} px
                              </div>
                            </>
                          ) : (
                            <span>Đang chờ</span>
                          )}
                        </td>
                        <td className="px-4 py-3 text-right font-mono-num font-semibold">
                          {item.convertedSize !== undefined ? (
                            <span
                              className={
                                saved >= 0
                                  ? 'text-[#16A34A] dark:text-[#4ADE80]'
                                  : 'text-[#D97706] dark:text-[#FBBF24]'
                              }
                            >
                              {saved >= 0 ? `Giảm ${saved}%` : `Tăng ${Math.abs(saved)}%`}
                            </span>
                          ) : (
                            '-'
                          )}
                        </td>
                        <td className="px-4 py-3 text-right">
                          <div className="inline-flex items-center gap-1.5">
                            <button
                              type="button"
                              disabled={!item.convertedDataUrl}
                              onClick={() => handleDownloadSingle(item)}
                              className="inline-flex min-h-[34px] items-center gap-1 rounded-lg bg-[#009E8F] px-3 text-xs font-semibold text-white hover:bg-[#008679] disabled:opacity-40"
                            >
                              <Download className="h-3.5 w-3.5" aria-hidden="true" />
                              <span>Tải về</span>
                            </button>
                            <button
                              type="button"
                              onClick={() => setItems((prev) => prev.filter((x) => x.id !== item.id))}
                              aria-label={`Xóa ảnh ${item.originalName}`}
                              className="rounded-lg p-1.5 text-[#526C72] hover:bg-[#DC3545]/10 hover:text-[#DC3545]"
                            >
                              <Trash2 className="h-4 w-4" aria-hidden="true" />
                            </button>
                          </div>
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          </div>
        </section>
      )}
    </div>
  );
};
