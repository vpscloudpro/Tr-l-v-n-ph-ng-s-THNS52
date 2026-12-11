import React, { useEffect, useMemo, useState } from 'react';
import {
  AlertCircle,
  ArrowLeft,
  CheckCircle2,
  Download,
  ExternalLink,
  FileText,
  Printer,
  Ruler,
} from 'lucide-react';
import { PrintSheetPreview } from '../../components/PrintSheetPreview';
import { WorkflowStepper } from '../../components/WorkflowStepper';
import {
  COMBO_3X4_SIZE,
  COMBO_4X6_SIZE,
  isComboPhotoSize,
  PAPER_SIZES,
} from '../../lib/constants';
import { renderEditedPortraitToCanvas, renderPortraitDataUrl } from '../../lib/imageProcessor';
import { mmToPixels } from '../../lib/photoGeometry';
import { calculatePrintLayout } from '../../lib/printLayout';
import {
  generatePrintPdfBytes,
  PdfExportAdapter,
} from '../../services/print/pdfExportAdapter';
import {
  applyDynamicPrintPageRule,
  isEmbeddedInIframe,
  SystemPrintAdapter,
} from '../../services/print/systemPrintAdapter';
import type {
  AppScreen,
  PhotoEditState,
  PhotoProject,
  PrintCalibrationSettings,
} from '../../types/photobooth';

interface ExportPrintScreenProps {
  project: PhotoProject;
  editState: PhotoEditState;
  calibration: PrintCalibrationSettings;
  onBack: () => void;
  onStepNavigate: (screen: AppScreen) => void;
  onOpenCalibration: () => void;
  onPreparePrintSheet: (
    highResPhotoDataUrl: string,
    highResPhotoDataUrls?: Record<string, string>
  ) => void;
}

export const ExportPrintScreen: React.FC<ExportPrintScreenProps> = ({
  project,
  editState,
  calibration,
  onBack,
  onStepNavigate,
  onOpenCalibration,
  onPreparePrintSheet,
}) => {
  const isCombo = isComboPhotoSize(project.photoSize);
  const [imageFormat, setImageFormat] = useState<'png' | 'jpeg'>('jpeg');
  const [jpegQuality, setJpegQuality] = useState<number>(95);
  const [exportScope, setExportScope] = useState<'single' | 'sheet'>(() =>
    isCombo ? 'sheet' : 'single'
  );
  const [highResPhotoUrl, setHighResPhotoUrl] = useState<string>('');
  const [comboHighResUrls, setComboHighResUrls] = useState<Record<string, string>>({});
  const [preparedPdf, setPreparedPdf] = useState<{ blobUrl: string; fileName: string } | null>(
    null
  );
  const isEmbeddedPreview = useMemo(() => isEmbeddedInIframe(), []);
  const [busyAction, setBusyAction] = useState<'image' | 'pdf' | 'print' | null>(null);
  const [statusMessage, setStatusMessage] = useState<{
    type: 'success' | 'info' | 'blocked' | 'error';
    text: string;
  } | null>(null);
  const [showPrintConfirm, setShowPrintConfirm] = useState(false);

  const layoutResult = useMemo(
    () =>
      calculatePrintLayout({
        photoSize: project.photoSize,
        layout: project.printLayout,
        calibration,
      }),
    [project.photoSize, project.printLayout, calibration]
  );

  // Render full 300 DPI portrait(s) from original source & current edits
  useEffect(() => {
    let cancelled = false;
    if (isCombo) {
      Promise.all([
        renderPortraitDataUrl(
          {
            sourceImage: project.sourceImage,
            editState,
            photoSize: COMBO_3X4_SIZE,
            targetWidthPx: Math.max(300, mmToPixels(COMBO_3X4_SIZE.widthMm, 300)),
          },
          'image/png',
          1
        ),
        renderPortraitDataUrl(
          {
            sourceImage: project.sourceImage,
            editState,
            photoSize: COMBO_4X6_SIZE,
            targetWidthPx: Math.max(400, mmToPixels(COMBO_4X6_SIZE.widthMm, 300)),
          },
          'image/png',
          1
        ),
      ])
        .then(([url34, url46]) => {
          if (!cancelled) {
            const urls = { '3×4': url34, '4×6': url46 };
            setHighResPhotoUrl(url34);
            setComboHighResUrls(urls);
            onPreparePrintSheet(url34, urls);
          }
        })
        .catch(() => undefined);
    } else {
      setComboHighResUrls({});
      const fullWidthPx = Math.max(300, mmToPixels(project.photoSize.widthMm, 300));
      renderPortraitDataUrl(
        {
          sourceImage: project.sourceImage,
          editState,
          photoSize: project.photoSize,
          targetWidthPx: fullWidthPx,
        },
        'image/png',
        1
      )
        .then((url) => {
          if (!cancelled) {
            setHighResPhotoUrl(url);
            onPreparePrintSheet(url, undefined);
          }
        })
        .catch(() => undefined);
    }

    return () => {
      cancelled = true;
    };
  }, [project.sourceImage, editState, project.photoSize, isCombo, onPreparePrintSheet]);

  // Keep @page paper dimensions synced so both "In ngay" fallback and Ctrl+P match the selected sheet
  useEffect(() => {
    if (layoutResult.fits) {
      applyDynamicPrintPageRule(layoutResult.paperWidthMm, layoutResult.paperHeightMm);
    }
  }, [layoutResult.fits, layoutResult.paperWidthMm, layoutResult.paperHeightMm]);

  // Pre-generate the real mm-exact PDF file in memory (no download) so "Xuất PDF" and "In ngay" share identical bytes
  useEffect(() => {
    const hasComboUrls = !isCombo || (Boolean(comboHighResUrls['3×4']) && Boolean(comboHighResUrls['4×6']));
    if (!highResPhotoUrl || !hasComboUrls || !layoutResult.fits || layoutResult.pages.length === 0) {
      setPreparedPdf(null);
      return;
    }

    let cancelled = false;
    let createdBlobUrl: string | null = null;

    generatePrintPdfBytes({
      projectName: project.name,
      photoDataUrl: highResPhotoUrl,
      photoDataUrls: isCombo ? comboHighResUrls : undefined,
      photoSize: project.photoSize,
      layout: project.printLayout,
      layoutResult,
      calibration,
    })
      .then((pdfBytes) => {
        if (cancelled) return;
        const blob = new Blob([pdfBytes as unknown as BlobPart], { type: 'application/pdf' });
        createdBlobUrl = URL.createObjectURL(blob);
        const safeName = project.name.replace(/[^a-zA-Z0-9_-]+/g, '_') || 'anh_the';
        const sizeSlug = isCombo
          ? 'bo_anh_the_3x4_4x6'
          : `${project.photoSize.widthMm}x${project.photoSize.heightMm}mm`;
        const fileName = `${safeName}_${project.printLayout.paperId}_${sizeSlug}.pdf`;

        setPreparedPdf({ blobUrl: createdBlobUrl, fileName });
      })
      .catch(() => {
        if (!cancelled) {
          setPreparedPdf(null);
        }
      });

    return () => {
      cancelled = true;
      if (createdBlobUrl) {
        URL.revokeObjectURL(createdBlobUrl);
      }
    };
  }, [
    highResPhotoUrl,
    comboHighResUrls,
    isCombo,
    project.name,
    project.photoSize,
    project.printLayout,
    layoutResult,
    calibration,
  ]);

  const ensureHighResPhoto = async (
    format: 'image/png' | 'image/jpeg',
    quality: number
  ): Promise<string> => {
    const fullWidthPx = Math.max(300, mmToPixels(project.photoSize.widthMm, 300));
    return await renderPortraitDataUrl(
      {
        sourceImage: project.sourceImage,
        editState,
        photoSize: project.photoSize,
        targetWidthPx: fullWidthPx,
      },
      format,
      quality
    );
  };

  const handleSaveImage = async () => {
    setBusyAction('image');
    setStatusMessage(null);
    try {
      const mime = imageFormat === 'png' ? 'image/png' : 'image/jpeg';
      const qual = imageFormat === 'png' ? 1 : jpegQuality / 100;
      const safeName = project.name.replace(/[^a-zA-Z0-9_-]+/g, '_') || 'anh_the';

      if (exportScope === 'single') {
        const dataUrl = await ensureHighResPhoto(mime, qual);
        const a = document.createElement('a');
        a.href = dataUrl;
        a.download = `${safeName}_${project.photoSize.widthMm}x${project.photoSize.heightMm}mm.${imageFormat}`;
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);

        setStatusMessage({
          type: 'success',
          text: `Đã lưu ảnh thẻ chất lượng 300 DPI (${mmToPixels(project.photoSize.widthMm)}×${mmToPixels(project.photoSize.heightMm)} px).`,
        });
      } else {
        if (!layoutResult.fits || layoutResult.pages.length === 0) {
          throw new Error('Bố cục giấy in không hợp lệ.');
        }
        // Render page 1 sheet at 300 DPI (supports mixed 3x4 & 4x6 for Bộ ảnh thẻ)
        const canvasByLabel: Record<string, HTMLCanvasElement> = {};
        let defaultCanvas: HTMLCanvasElement;
        if (isCombo) {
          const [c34, c46] = await Promise.all([
            renderEditedPortraitToCanvas({
              sourceImage: project.sourceImage,
              editState,
              photoSize: COMBO_3X4_SIZE,
              targetWidthPx: mmToPixels(COMBO_3X4_SIZE.widthMm, 300),
            }),
            renderEditedPortraitToCanvas({
              sourceImage: project.sourceImage,
              editState,
              photoSize: COMBO_4X6_SIZE,
              targetWidthPx: mmToPixels(COMBO_4X6_SIZE.widthMm, 300),
            }),
          ]);
          canvasByLabel['3×4'] = c34;
          canvasByLabel['4×6'] = c46;
          defaultCanvas = c34;
        } else {
          defaultCanvas = await renderEditedPortraitToCanvas({
            sourceImage: project.sourceImage,
            editState,
            photoSize: project.photoSize,
            targetWidthPx: mmToPixels(project.photoSize.widthMm, 300),
          });
        }
        const page0 = layoutResult.pages[0];
        const sheetCanvas = document.createElement('canvas');
        sheetCanvas.width = mmToPixels(page0.paperWidthMm, 300);
        sheetCanvas.height = mmToPixels(page0.paperHeightMm, 300);
        const sCtx = sheetCanvas.getContext('2d');
        if (!sCtx) throw new Error('Không thể tạo ảnh trang ghép.');

        sCtx.fillStyle = '#FFFFFF';
        sCtx.fillRect(0, 0, sheetCanvas.width, sheetCanvas.height);

        for (const p of page0.photos) {
          const x = mmToPixels(p.xMm, 300);
          const y = mmToPixels(p.yMm, 300);
          const w = mmToPixels(p.widthMm, 300);
          const h = mmToPixels(p.heightMm, 300);
          const slotCanvas = (p.sizeLabel && canvasByLabel[p.sizeLabel]) || defaultCanvas;
          sCtx.save();
          if (p.rotated90) {
            sCtx.translate(x + w / 2, y + h / 2);
            sCtx.rotate(Math.PI / 2);
            sCtx.drawImage(slotCanvas, -h / 2, -w / 2, h, w);
          } else {
            sCtx.drawImage(slotCanvas, x, y, w, h);
          }
          sCtx.restore();
        }

        const sheetUrl = sheetCanvas.toDataURL(mime, qual);
        const a = document.createElement('a');
        a.href = sheetUrl;
        a.download = `${safeName}_sheet_${project.printLayout.paperId}.${imageFormat}`;
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);

        setStatusMessage({
          type: 'success',
          text: `Đã lưu ảnh trang ghép khổ ${project.printLayout.paperId} (300 DPI).`,
        });
      }
    } catch (err) {
      setStatusMessage({
        type: 'error',
        text: err instanceof Error ? err.message : 'Lỗi khi xuất tệp ảnh.',
      });
    } finally {
      setBusyAction(null);
    }
  };

  const handleExportPdf = async () => {
    setBusyAction('pdf');
    setStatusMessage(null);
    try {
      if (preparedPdf) {
        const anchor = document.createElement('a');
        anchor.href = preparedPdf.blobUrl;
        anchor.download = preparedPdf.fileName;
        document.body.appendChild(anchor);
        anchor.click();
        document.body.removeChild(anchor);
        setStatusMessage({
          type: 'success',
          text: `Đã tạo tệp PDF (${layoutResult.totalPages} trang khổ ${project.printLayout.paperId}).`,
        });
        return;
      }

      const photoUrl = highResPhotoUrl || (await ensureHighResPhoto('image/jpeg', 0.96));
      const adapter = new PdfExportAdapter();
      const result = await adapter.execute({
        projectName: project.name,
        photoDataUrl: photoUrl,
        photoDataUrls: isCombo ? comboHighResUrls : undefined,
        photoSize: project.photoSize,
        layout: project.printLayout,
        layoutResult,
        calibration,
      });
      setStatusMessage({ type: 'success', text: result.message });
    } catch (err) {
      setStatusMessage({
        type: 'error',
        text: err instanceof Error ? err.message : 'Không thể tạo tệp PDF.',
      });
    } finally {
      setBusyAction(null);
    }
  };

  const runWindowPrintDirect = (photoUrl: string) => {
    const adapter = new SystemPrintAdapter();
    try {
      const result = adapter.executeSync({
        projectName: project.name,
        photoDataUrl: photoUrl,
        photoDataUrls: isCombo ? comboHighResUrls : undefined,
        photoSize: project.photoSize,
        layout: project.printLayout,
        layoutResult,
        calibration,
      });

      if (result.status === 'unavailable') {
        setShowPrintConfirm(false);
        setStatusMessage({ type: 'error', text: result.message });
      } else if (result.status === 'blocked') {
        setShowPrintConfirm(false);
        setStatusMessage({ type: 'blocked', text: result.message });
      } else {
        setStatusMessage({ type: 'info', text: result.message });
        setShowPrintConfirm(true);
      }
    } catch (err) {
      setShowPrintConfirm(false);
      setStatusMessage({
        type: 'error',
        text: err instanceof Error ? err.message : 'Không thể mở hộp thoại in của trình duyệt.',
      });
    }
  };

  const handlePrintNow = () => {
    setStatusMessage(null);

    // Always invoke window.print() synchronously inside the user's click gesture stack.
    // The @media print sheet (.print-only-sheet + dynamic @page size) renders the exact same
    // mm-precise 300 DPI layout & cut marks as Xuất PDF, and avoids async hidden PDF iframes
    // which lose transient user activation or silently fail in Chrome & embedded preview frames.
    if (highResPhotoUrl) {
      runWindowPrintDirect(highResPhotoUrl);
      return;
    }

    // Edge-case fallback if clicked before initial 300 DPI render finishes
    setBusyAction('print');
    ensureHighResPhoto('image/png', 1)
      .then((photoUrl) => {
        setHighResPhotoUrl(photoUrl);
        onPreparePrintSheet(photoUrl);
        runWindowPrintDirect(photoUrl);
      })
      .catch((err) => {
        setStatusMessage({
          type: 'error',
          text: err instanceof Error ? err.message : 'Không thể mở hộp thoại in của trình duyệt.',
        });
      })
      .finally(() => {
        setBusyAction(null);
      });
  };

  const paper = PAPER_SIZES[project.printLayout.paperId];

  return (
    <div className="no-print flex min-h-screen flex-col bg-[#F4FBFA] text-[#152B30] dark:bg-[#0A1619] dark:text-[#EBF7F5]">
      <header className="sticky top-0 z-30 flex h-11 sm:h-13 items-center justify-between border-b border-[#DAE9E7] bg-white px-2.5 sm:px-3 dark:border-[#1F393E] dark:bg-[#112226] pt-safe">
        <button
          type="button"
          onClick={onBack}
          className="flex min-h-[34px] sm:min-h-[40px] items-center gap-1 rounded-lg px-2 text-xs sm:text-sm font-medium hover:bg-[#F4FBFA] dark:hover:bg-[#172D32]"
        >
          <ArrowLeft className="h-4 w-4" aria-hidden="true" />
          <span>Quay lại</span>
        </button>
        <h1 className="text-xs font-semibold sm:text-sm">Xuất ảnh & In ngay</h1>
        <button
          type="button"
          onClick={onOpenCalibration}
          className="flex min-h-[34px] sm:min-h-[40px] items-center gap-1 rounded-lg px-2 text-xs font-semibold text-[#009E8F] hover:bg-[#EBF5F3] dark:text-[#22D7BE]"
        >
          <Ruler className="h-4 w-4" aria-hidden="true" />
          <span className="hidden sm:inline">Hiệu chỉnh in</span>
        </button>
      </header>

      <WorkflowStepper currentScreen="export" onSelectStep={onStepNavigate} />

      <div className="mx-auto w-full max-w-6xl flex-1 space-y-3 p-2.5 pb-10 sm:space-y-4 sm:p-5 lg:grid lg:grid-cols-[0.9fr_1.1fr] lg:gap-5 lg:space-y-0 lg:p-6">
        {/* Preview Summary */}
        <section className="rounded-xl sm:rounded-2xl border border-[#DAE9E7] bg-white p-3 sm:p-4 dark:border-[#1F393E] dark:bg-[#112226]">
          <div className="mb-2 flex items-center justify-between text-[11px] sm:text-xs text-[#526C72] dark:text-[#93B0B5]">
            <span className="font-semibold text-[#152B30] dark:text-[#EBF7F5]">
              Bản xem trước trang 1 · {paper.name}
            </span>
            <span className="font-mono-num">
              {project.printLayout.quantity} ảnh · {layoutResult.totalPages} trang
            </span>
          </div>

          <div className="rounded-xl bg-[#F4FBFA] p-2 sm:p-3 dark:bg-[#0A1619]">
            <PrintSheetPreview
              photoDataUrl={highResPhotoUrl || project.sourceImage.dataUrl}
              photoDataUrls={isCombo ? comboHighResUrls : undefined}
              layout={project.printLayout}
              layoutResult={layoutResult}
              pageIndex={0}
              maxHeightPx={300}
            />
          </div>

          <div className="mt-2.5 space-y-1 text-[11px] sm:text-xs text-[#526C72] dark:text-[#93B0B5]">
            <div className="flex justify-between gap-2">
              <span>Cỡ ảnh thẻ</span>
              <span className="font-mono-num text-right font-semibold text-[#152B30] dark:text-[#EBF7F5]">
                {isCombo
                  ? `${project.photoSize.name} (${layoutResult.combo4x6CountPerPage ?? 2}×4×6 ngang + ${layoutResult.combo3x4CountPerPage ?? 0}×3×4)`
                  : `${project.photoSize.name} (${project.photoSize.widthMm}×${project.photoSize.heightMm} mm)`}
              </span>
            </div>
            <div className="flex justify-between gap-2">
              <span>Phương thức in</span>
              <span
                data-testid="print-source-mode"
                className="text-right font-semibold text-[#152B30] dark:text-[#EBF7F5]"
              >
                {isEmbeddedPreview
                  ? 'Hộp thoại in trình duyệt (trong khung xem trước)'
                  : 'Hộp thoại in trình duyệt (chuẩn mm 300 DPI)'}
              </span>
            </div>
          </div>
        </section>

        {/* Export & Print Actions */}
        <section className="space-y-2.5 sm:space-y-3.5">
          {statusMessage && (
            <div
              role={
                statusMessage.type === 'error' || statusMessage.type === 'blocked'
                  ? 'alert'
                  : 'status'
              }
              data-testid={statusMessage.type === 'blocked' ? 'print-blocked-alert' : 'export-status-alert'}
              className={`rounded-xl border p-2.5 sm:p-3 text-xs leading-snug ${
                statusMessage.type === 'error'
                  ? 'border-[#DC3545]/40 bg-[#DC3545]/10 text-[#DC3545]'
                  : statusMessage.type === 'success'
                    ? 'border-[#009E8F]/40 bg-[#EBF5F3] text-[#152B30] dark:bg-[#172D32] dark:text-[#EBF7F5]'
                    : 'border-amber-400/50 bg-amber-50 text-amber-950 dark:bg-amber-950/50 dark:text-amber-200'
              }`}
            >
              <div className="flex items-start gap-2">
                {statusMessage.type === 'error' || statusMessage.type === 'blocked' ? (
                  <AlertCircle className="mt-0.5 h-4 w-4 shrink-0" aria-hidden="true" />
                ) : (
                  <CheckCircle2 className="mt-0.5 h-4 w-4 shrink-0 text-[#009E8F]" aria-hidden="true" />
                )}
                <span>{statusMessage.text}</span>
              </div>

              {statusMessage.type === 'blocked' && (
                <div className="mt-2 flex flex-wrap gap-1.5 pl-6">
                  <button
                    type="button"
                    onClick={handleExportPdf}
                    disabled={busyAction !== null}
                    className="inline-flex min-h-[34px] items-center gap-1.5 rounded-lg bg-[#152B30] px-3 text-xs font-semibold text-white hover:opacity-90 disabled:opacity-50"
                  >
                    <FileText className="h-3.5 w-3.5" aria-hidden="true" />
                    <span>Tải PDF để in ngay</span>
                  </button>
                  <a
                    href={typeof window !== 'undefined' ? window.location.href : '#'}
                    target="_blank"
                    rel="noopener noreferrer"
                    className="inline-flex min-h-[34px] items-center gap-1.5 rounded-lg border border-amber-500/40 bg-white px-3 text-xs font-semibold text-amber-950 hover:bg-amber-100/60 dark:bg-[#112226] dark:text-amber-100"
                  >
                    <ExternalLink className="h-3.5 w-3.5" aria-hidden="true" />
                    <span>Mở ứng dụng ở tab mới</span>
                  </a>
                </div>
              )}
            </div>
          )}

          {/* Save Image Options */}
          <div className="rounded-xl sm:rounded-2xl border border-[#DAE9E7] bg-white p-3 sm:p-4 dark:border-[#1F393E] dark:bg-[#112226]">
            <h2 className="text-sm sm:text-base font-bold">1. Lưu tệp ảnh (300 DPI)</h2>

            <div className="mt-2 grid grid-cols-2 gap-1.5 sm:gap-2">
              <button
                type="button"
                onClick={() => setExportScope('single')}
                className={`min-h-[34px] sm:min-h-[38px] rounded-lg border px-2.5 text-xs font-semibold ${
                  exportScope === 'single'
                    ? 'border-[#009E8F] bg-[#EBF5F3] text-[#009E8F] dark:border-[#22D7BE] dark:bg-[#172D32] dark:text-[#22D7BE]'
                    : 'border-[#DAE9E7] dark:border-[#1F393E]'
                }`}
              >
                {isCombo ? 'Ảnh đơn (3×4 cm)' : `Ảnh đơn (${project.photoSize.name})`}
              </button>
              <button
                type="button"
                onClick={() => setExportScope('sheet')}
                className={`min-h-[34px] sm:min-h-[38px] rounded-lg border px-2.5 text-xs font-semibold ${
                  exportScope === 'sheet'
                    ? 'border-[#009E8F] bg-[#EBF5F3] text-[#009E8F] dark:border-[#22D7BE] dark:bg-[#172D32] dark:text-[#22D7BE]'
                    : 'border-[#DAE9E7] dark:border-[#1F393E]'
                }`}
              >
                Trang ghép ({project.printLayout.paperId})
              </button>
            </div>

            <div className="mt-2.5 flex flex-wrap items-center gap-2.5">
              <div className="flex rounded-lg bg-[#F4FBFA] p-0.5 dark:bg-[#172D32]">
                {(['jpeg', 'png'] as const).map((fmt) => (
                  <button
                    key={fmt}
                    type="button"
                    onClick={() => setImageFormat(fmt)}
                    className={`min-h-[30px] rounded-md px-2.5 text-xs font-semibold uppercase ${
                      imageFormat === fmt
                        ? 'bg-[#009E8F] text-white'
                        : 'text-[#526C72] dark:text-[#93B0B5]'
                    }`}
                  >
                    {fmt}
                  </button>
                ))}
              </div>

              {imageFormat === 'jpeg' && (
                <label className="flex flex-1 items-center gap-2 text-xs">
                  <span>Chất lượng:</span>
                  <input
                    type="range"
                    min={75}
                    max={100}
                    value={jpegQuality}
                    onChange={(e) => setJpegQuality(Number(e.target.value))}
                    className="pb-slider flex-1"
                  />
                  <span className="font-mono-num font-semibold">{jpegQuality}%</span>
                </label>
              )}
            </div>

            <button
              type="button"
              onClick={handleSaveImage}
              disabled={busyAction !== null}
              className="mt-3 flex min-h-[38px] sm:min-h-[42px] w-full items-center justify-center gap-1.5 rounded-xl border border-[#009E8F] bg-white px-3.5 text-xs sm:text-sm font-semibold text-[#009E8F] hover:bg-[#EBF5F3] disabled:opacity-50 dark:bg-[#172D32] dark:text-[#22D7BE]"
            >
              <Download className="h-4 w-4" aria-hidden="true" />
              <span>{busyAction === 'image' ? 'Đang xuất ảnh...' : 'Lưu ảnh'}</span>
            </button>
          </div>

          {/* Export PDF & Print Now */}
          <div className="rounded-xl sm:rounded-2xl border border-[#DAE9E7] bg-white p-3 sm:p-4 dark:border-[#1F393E] dark:bg-[#112226]">
            <h2 className="text-sm sm:text-base font-bold">2. Xuất PDF & In trực tiếp</h2>
            <p className="mt-0.5 text-[11px] sm:text-xs text-[#526C72] dark:text-[#93B0B5]">
              Bản in và tệp PDF được xuất đúng kích thước vật lý ({layoutResult.paperWidthMm}×{layoutResult.paperHeightMm} mm) để bạn chọn bất kỳ máy in nào.
            </p>

            <div className="mt-2.5 grid grid-cols-2 gap-2">
              <button
                type="button"
                onClick={handleExportPdf}
                disabled={busyAction !== null || !layoutResult.fits}
                className="flex min-h-[40px] sm:min-h-[44px] items-center justify-center gap-1.5 rounded-xl bg-[#152B30] px-3 text-xs sm:text-sm font-semibold text-white hover:opacity-90 disabled:opacity-45 dark:bg-[#172D32]"
              >
                <FileText className="h-4 w-4" aria-hidden="true" />
                <span>{busyAction === 'pdf' ? 'Đang tạo PDF...' : 'Xuất PDF'}</span>
              </button>

              <button
                type="button"
                onClick={handlePrintNow}
                disabled={busyAction !== null || !layoutResult.fits || !highResPhotoUrl}
                className="flex min-h-[40px] sm:min-h-[44px] items-center justify-center gap-1.5 rounded-xl bg-[#009E8F] px-3 text-xs sm:text-sm font-semibold text-white hover:bg-[#008679] disabled:opacity-45"
              >
                <Printer className="h-4 w-4" aria-hidden="true" />
                <span>
                  {busyAction === 'print' || !highResPhotoUrl ? 'Đang chuẩn bị in...' : 'In ngay'}
                </span>
              </button>
            </div>

            {/* Generic browser print dialog instructions */}
            <div className="mt-3 rounded-xl bg-[#F4FBFA] p-2.5 sm:p-3 text-[11px] sm:text-xs leading-snug text-[#526C72] dark:bg-[#172D32] dark:text-[#93B0B5]">
              <div className="font-semibold text-[#152B30] dark:text-[#EBF7F5]">
                Hướng dẫn in qua hộp thoại trình duyệt:
              </div>
              <ol className="mt-1 space-y-0.5">
                <li>1. Nhấn <strong>In ngay</strong> để mở hộp thoại in mặc định của trình duyệt (hỗ trợ mọi máy in Wi-Fi, USB, AirPrint, Android Print hoặc Lưu dưới dạng PDF).</li>
                <li>2. Chọn máy in đang kết nối trong danh sách máy in của thiết bị.</li>
                <li>3. Kiểm tra đúng khổ giấy ({project.printLayout.paperId} · {layoutResult.paperWidthMm}×{layoutResult.paperHeightMm} mm) và loại giấy ảnh.</li>
                <li>4. Đặt tỷ lệ in (Scale) ở <strong>100% / Kích thước thực (Actual Size)</strong> và tắt tiêu đề/chân trang nếu trình duyệt hiển thị.</li>
                <li>5. Nếu thiết bị hạn chế hộp thoại in trực tiếp từ trình duyệt, chọn <strong>Xuất PDF</strong> để in bằng ứng dụng in của hệ điều hành.</li>
              </ol>
            </div>

            {showPrintConfirm && (
              <div className="mt-2.5 rounded-xl border border-[#DAE9E7] bg-[#F4FBFA] p-2.5 text-xs dark:border-[#1F393E] dark:bg-[#172D32]">
                <p className="font-medium">
                  Hộp thoại in của trình duyệt đã đóng. Kết quả in phụ thuộc vào việc bạn có bấm xác nhận in và trạng thái thực tế của máy in đã chọn.
                </p>
                <div className="mt-2 flex flex-wrap gap-1.5">
                  <button
                    type="button"
                    onClick={() => setShowPrintConfirm(false)}
                    className="min-h-[32px] shrink-0 whitespace-nowrap rounded-lg bg-[#009E8F] px-3 font-semibold text-white"
                  >
                    Đã hiểu
                  </button>
                  <button
                    type="button"
                    onClick={onOpenCalibration}
                    className="min-h-[32px] whitespace-nowrap rounded-lg border border-[#DAE9E7] px-2.5 font-medium dark:border-[#1F393E]"
                  >
                    Lệch kích thước? Hiệu chỉnh
                  </button>
                </div>
              </div>
            )}
          </div>
        </section>
      </div>
    </div>
  );
};
