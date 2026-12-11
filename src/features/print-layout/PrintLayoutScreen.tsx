import React, { useEffect, useMemo, useState } from 'react';
import {
  ArrowLeft,
  ArrowRight,
  ChevronLeft,
  ChevronRight,
  Minus,
  Plus,
  RotateCw,
  Ruler,
} from 'lucide-react';
import { PrintSheetPreview } from '../../components/PrintSheetPreview';
import { WorkflowStepper } from '../../components/WorkflowStepper';
import {
  ALL_PAPER_IDS,
  COMBO_3X4_SIZE,
  COMBO_4X6_SIZE,
  isComboPhotoSize,
  PAPER_SIZES,
} from '../../lib/constants';
import { renderPortraitDataUrl } from '../../lib/imageProcessor';
import { applyPaperSizeWithAutoFill, calculatePrintLayout } from '../../lib/printLayout';
import type {
  AppScreen,
  PaperId,
  PaperOrientation,
  PhotoEditState,
  PhotoProject,
  PrintCalibrationSettings,
  PrintLayout,
} from '../../types/photobooth';

interface PrintLayoutScreenProps {
  project: PhotoProject;
  editState: PhotoEditState;
  calibration: PrintCalibrationSettings;
  onChangePrintLayout: (layout: PrintLayout) => void;
  onBack: () => void;
  onStepNavigate: (screen: AppScreen) => void;
  onOpenCalibration: () => void;
  onNext: () => void;
}

export const PrintLayoutScreen: React.FC<PrintLayoutScreenProps> = ({
  project,
  editState,
  calibration,
  onChangePrintLayout,
  onBack,
  onStepNavigate,
  onOpenCalibration,
  onNext,
}) => {
  const [previewPhotoUrl, setPreviewPhotoUrl] = useState<string>(project.sourceImage.dataUrl);
  const [comboPreviewUrls, setComboPreviewUrls] = useState<Record<string, string>>({});
  const [pageIdx, setPageIdx] = useState(0);

  const layout = project.printLayout;
  const isCombo = isComboPhotoSize(project.photoSize);

  useEffect(() => {
    let cancelled = false;
    if (isCombo) {
      Promise.all([
        renderPortraitDataUrl(
          {
            sourceImage: project.sourceImage,
            editState,
            photoSize: COMBO_3X4_SIZE,
            targetWidthPx: 320,
          },
          'image/jpeg',
          0.9
        ),
        renderPortraitDataUrl(
          {
            sourceImage: project.sourceImage,
            editState,
            photoSize: COMBO_4X6_SIZE,
            targetWidthPx: 360,
          },
          'image/jpeg',
          0.9
        ),
      ])
        .then(([url34, url46]) => {
          if (!cancelled) {
            setPreviewPhotoUrl(url34);
            setComboPreviewUrls({ '3×4': url34, '4×6': url46 });
          }
        })
        .catch(() => undefined);
    } else {
      setComboPreviewUrls({});
      renderPortraitDataUrl(
        {
          sourceImage: project.sourceImage,
          editState,
          photoSize: project.photoSize,
          targetWidthPx: 360,
        },
        'image/jpeg',
        0.9
      )
        .then((url) => {
          if (!cancelled) setPreviewPhotoUrl(url);
        })
        .catch(() => undefined);
    }

    return () => {
      cancelled = true;
    };
  }, [project.sourceImage, editState, project.photoSize, isCombo]);

  const layoutResult = useMemo(
    () =>
      calculatePrintLayout({
        photoSize: project.photoSize,
        layout,
        calibration,
      }),
    [project.photoSize, layout, calibration]
  );

  useEffect(() => {
    if (pageIdx >= layoutResult.totalPages) {
      setPageIdx(Math.max(0, layoutResult.totalPages - 1));
    }
  }, [layoutResult.totalPages, pageIdx]);

  const updateLayout = (patch: Partial<PrintLayout>) => {
    onChangePrintLayout({ ...layout, ...patch });
  };

  const handleSelectPaperSize = (paperId: PaperId) => {
    onChangePrintLayout(
      applyPaperSizeWithAutoFill({
        paperId,
        photoSize: project.photoSize,
        layout,
        calibration,
      })
    );
  };

  const handleSelectOrientation = (orientation: PaperOrientation) => {
    if (isCombo) {
      onChangePrintLayout(
        applyPaperSizeWithAutoFill({
          paperId: layout.paperId,
          photoSize: project.photoSize,
          layout: { ...layout, orientation },
          calibration,
        })
      );
      return;
    }
    updateLayout({ orientation });
  };

  const handleSelectCombo4x6Count = (count: 2 | 4) => {
    onChangePrintLayout(
      applyPaperSizeWithAutoFill({
        paperId: layout.paperId,
        photoSize: project.photoSize,
        layout,
        calibration,
        combo4x6Count: count,
      })
    );
  };

  return (
    <div className="flex min-h-screen flex-col bg-[#F4FBFA] text-[#152B30] dark:bg-[#0A1619] dark:text-[#EBF7F5]">
      <header className="sticky top-0 z-30 flex h-11 sm:h-13 items-center justify-between border-b border-[#DAE9E7] bg-white px-2.5 sm:px-3 dark:border-[#1F393E] dark:bg-[#112226] pt-safe">
        <button
          type="button"
          onClick={onBack}
          className="flex min-h-[34px] sm:min-h-[40px] items-center gap-1 rounded-lg px-2 text-xs sm:text-sm font-medium hover:bg-[#F4FBFA] dark:hover:bg-[#172D32]"
        >
          <ArrowLeft className="h-4 w-4" aria-hidden="true" />
          <span>Quay lại</span>
        </button>
        <h1 className="text-xs font-semibold sm:text-sm">Ghép giấy & Bố cục in</h1>
        <button
          type="button"
          onClick={onOpenCalibration}
          aria-label="Hiệu chỉnh kích thước in"
          className="flex min-h-[34px] sm:min-h-[40px] items-center gap-1 rounded-lg px-2 text-xs font-semibold text-[#009E8F] hover:bg-[#EBF5F3] dark:text-[#22D7BE] dark:hover:bg-[#172D32]"
        >
          <Ruler className="h-4 w-4" aria-hidden="true" />
          <span className="hidden sm:inline">Hiệu chỉnh</span>
        </button>
      </header>

      <WorkflowStepper currentScreen="layout" onSelectStep={onStepNavigate} />

      <div className="mx-auto w-full max-w-6xl flex-1 space-y-3 p-2.5 pb-20 sm:space-y-4 sm:p-5 lg:grid lg:grid-cols-[0.95fr_1.05fr] lg:gap-5 lg:space-y-0 lg:p-6">
        {/* Real-time Print Sheet Preview */}
        <section className="rounded-xl sm:rounded-2xl border border-[#DAE9E7] bg-white p-2.5 sm:p-4 dark:border-[#1F393E] dark:bg-[#112226]">
          <div className="mb-2 flex flex-wrap items-center justify-between gap-1.5 text-[11px] sm:text-xs text-[#526C72] dark:text-[#93B0B5]">
            <span className="font-mono-num font-medium">
              {PAPER_SIZES[layout.paperId].name} ({layoutResult.paperWidthMm}×{layoutResult.paperHeightMm} mm)
            </span>
            <span className="font-mono-num" data-testid="layout-capacity-summary">
              {layoutResult.isCombo && layoutResult.fits
                ? `${layoutResult.combo4x6CountPerPage} ảnh 4×6 ngang + ${layoutResult.combo3x4CountPerPage} ảnh 3×4 · ${layoutResult.totalPages} trang`
                : `Tối đa ${layoutResult.capacityPerPage} ảnh/trang · ${layoutResult.totalPages} trang`}
            </span>
          </div>

          <div className="rounded-xl bg-[#F4FBFA] p-2 sm:p-3 dark:bg-[#0A1619]">
            <PrintSheetPreview
              photoDataUrl={previewPhotoUrl}
              photoDataUrls={isCombo ? comboPreviewUrls : undefined}
              layout={layout}
              layoutResult={layoutResult}
              pageIndex={pageIdx}
              maxHeightPx={320}
            />
          </div>

          {layoutResult.totalPages > 1 && (
            <div className="mt-2 flex items-center justify-center gap-2.5">
              <button
                type="button"
                onClick={() => setPageIdx((p) => Math.max(0, p - 1))}
                disabled={pageIdx === 0}
                aria-label="Trang trước"
                className="flex h-8 w-8 items-center justify-center rounded-lg border border-[#DAE9E7] disabled:opacity-40 dark:border-[#1F393E]"
              >
                <ChevronLeft className="h-4 w-4" />
              </button>
              <span className="font-mono-num text-xs font-semibold">
                Trang {pageIdx + 1} / {layoutResult.totalPages}
              </span>
              <button
                type="button"
                onClick={() => setPageIdx((p) => Math.min(layoutResult.totalPages - 1, p + 1))}
                disabled={pageIdx >= layoutResult.totalPages - 1}
                aria-label="Trang sau"
                className="flex h-8 w-8 items-center justify-center rounded-lg border border-[#DAE9E7] disabled:opacity-40 dark:border-[#1F393E]"
              >
                <ChevronRight className="h-4 w-4" />
              </button>
            </div>
          )}
        </section>

        {/* Controls */}
        <section className="space-y-3 sm:space-y-4 rounded-xl sm:rounded-2xl border border-[#DAE9E7] bg-white p-3 sm:p-4 dark:border-[#1F393E] dark:bg-[#112226]">
          {/* Paper size */}
          <div>
            <h2 className="text-xs sm:text-sm font-bold">Khổ giấy ảnh</h2>
            <div className="mt-1.5 grid grid-cols-2 gap-1.5 sm:grid-cols-3 sm:gap-2">
              {ALL_PAPER_IDS.map((pid: PaperId) => {
                const paper = PAPER_SIZES[pid];
                const selected = layout.paperId === pid;
                const isLand = layout.orientation === 'landscape';
                const pW = isLand ? Math.max(paper.widthMm, paper.heightMm) : Math.min(paper.widthMm, paper.heightMm);
                const pH = isLand ? Math.min(paper.widthMm, paper.heightMm) : Math.max(paper.widthMm, paper.heightMm);
                const iconScale = 24 / 297;
                const iconW = Math.max(7, Math.round(pW * iconScale));
                const iconH = Math.max(7, Math.round(pH * iconScale));
                const shortLabel =
                  pid === '10x15cm' ? '10×15 cm' : pid === '4x6in' ? '4×6 inch' : pid;

                return (
                  <button
                    key={pid}
                    type="button"
                    aria-pressed={selected}
                    onClick={() => handleSelectPaperSize(pid)}
                    className={`flex min-h-[46px] sm:min-h-[54px] items-center justify-between gap-1.5 rounded-lg sm:rounded-xl border p-2 text-left transition ${
                      selected
                        ? 'border-[#009E8F] bg-[#EBF5F3] dark:border-[#22D7BE] dark:bg-[#172D32]'
                        : 'border-[#DAE9E7] hover:border-[#009E8F]/50 dark:border-[#1F393E]'
                    }`}
                  >
                    <div className="min-w-0">
                      <div className="text-xs sm:text-sm font-bold leading-tight">{shortLabel}</div>
                      <div className="mt-0.5 font-mono-num text-[10px] sm:text-[11px] text-[#526C72] dark:text-[#93B0B5]">
                        {paper.widthMm}×{paper.heightMm}mm
                      </div>
                    </div>
                    <span
                      aria-hidden="true"
                      style={{ width: `${iconW}px`, height: `${iconH}px` }}
                      className={`shrink-0 rounded-[2px] border transition-all ${
                        selected
                          ? 'border-[#009E8F] bg-white dark:border-[#22D7BE] dark:bg-[#0A1619]'
                          : 'border-[#9BB5B9] bg-[#F4FBFA] dark:border-[#34545A] dark:bg-[#0A1619]'
                      }`}
                    />
                  </button>
                );
              })}
            </div>
            <p className="mt-1.5 text-[11px] leading-snug text-[#526C72] dark:text-[#93B0B5]">
              {isCombo
                ? 'Bộ ảnh thẻ tự động xếp 2 ảnh 4×6 ngang trên khổ nhỏ (A6, 10×15, 4×6 inch) và hỗ trợ tới 4 ảnh 4×6 ngang trên khổ A5 / A4.'
                : 'Khi chọn khổ giấy, số lượng ảnh tự động điều chỉnh để lấp đầy 1 trang. Bạn có thể tăng hoặc giảm thủ công ở bên dưới.'}
            </p>
          </div>

          {/* Combo 4x6 horizontal count selector (only for Bộ ảnh thẻ) */}
          {isCombo && (
            <div className="border-t border-[#DAE9E7] pt-3 dark:border-[#1F393E]">
              <div className="flex flex-wrap items-center justify-between gap-1.5">
                <span className="text-xs sm:text-sm font-semibold">Số ảnh 4×6 cm nằm ngang / trang</span>
                {layoutResult.fits && (
                  <span className="font-mono-num text-[11px] sm:text-xs font-semibold text-[#009E8F] dark:text-[#22D7BE]">
                    {layoutResult.combo4x6CountPerPage} ảnh 4×6 + {layoutResult.combo3x4CountPerPage} ảnh 3×4
                  </span>
                )}
              </div>
              <div className="mt-1.5 grid grid-cols-2 gap-1.5 sm:gap-2">
                {([2, 4] as const).map((cnt) => {
                  const supported = (layoutResult.supportedCombo4x6Counts ?? []).includes(cnt);
                  const active = layoutResult.combo4x6CountPerPage === cnt;
                  return (
                    <button
                      key={cnt}
                      type="button"
                      disabled={!supported}
                      aria-pressed={active}
                      onClick={() => handleSelectCombo4x6Count(cnt)}
                      className={`flex min-h-[40px] sm:min-h-[46px] flex-col items-start justify-center rounded-lg sm:rounded-xl border px-2.5 py-1.5 text-left transition ${
                        active
                          ? 'border-[#009E8F] bg-[#EBF5F3] text-[#152B30] dark:border-[#22D7BE] dark:bg-[#172D32] dark:text-[#EBF7F5]'
                          : supported
                            ? 'border-[#DAE9E7] hover:border-[#009E8F]/60 dark:border-[#1F393E]'
                            : 'cursor-not-allowed border-[#DAE9E7]/60 bg-[#F4FBFA]/60 opacity-50 dark:border-[#1F393E]/60 dark:bg-[#0A1619]/40'
                      }`}
                    >
                      <span className="text-xs font-bold">{cnt} ảnh 4×6 ngang</span>
                      <span className="text-[10px] sm:text-[11px] text-[#526C72] dark:text-[#93B0B5]">
                        {supported ? 'Kèm ảnh 3×4 cm tối đa' : 'Cần khổ giấy A5 / A4'}
                      </span>
                    </button>
                  );
                })}
              </div>
            </div>
          )}

          {/* Quantity & Quick Fill */}
          <div className="flex flex-wrap items-center justify-between gap-2 border-t border-[#DAE9E7] pt-3 dark:border-[#1F393E]">
            <div>
              <div className="text-xs sm:text-sm font-semibold">Số lượng ảnh cần in</div>
              <button
                type="button"
                onClick={() =>
                  layoutResult.capacityPerPage > 0 &&
                  updateLayout({ quantity: layoutResult.capacityPerPage })
                }
                className="mt-0.5 text-[11px] sm:text-xs font-semibold text-[#009E8F] hover:underline dark:text-[#22D7BE]"
              >
                Lấp đầy 1 trang ({layoutResult.capacityPerPage} ảnh)
              </button>
            </div>

            <div className="flex items-center gap-1.5">
              <button
                type="button"
                onClick={() => updateLayout({ quantity: Math.max(1, layout.quantity - 1) })}
                aria-label="Giảm số lượng ảnh"
                className="flex h-8 w-8 sm:h-9 sm:w-9 items-center justify-center rounded-lg border border-[#DAE9E7] hover:bg-[#F4FBFA] dark:border-[#1F393E] dark:hover:bg-[#172D32]"
              >
                <Minus className="h-3.5 w-3.5" />
              </button>
              <span
                data-testid="photo-quantity-value"
                className="min-w-[32px] text-center font-mono-num text-sm sm:text-base font-bold"
              >
                {layout.quantity}
              </span>
              <button
                type="button"
                onClick={() =>
                  updateLayout({
                    quantity: Math.min(
                      Math.max(100, layoutResult.capacityPerPage * 4),
                      layout.quantity + 1
                    ),
                  })
                }
                aria-label="Tăng số lượng ảnh"
                className="flex h-8 w-8 sm:h-9 sm:w-9 items-center justify-center rounded-lg border border-[#DAE9E7] hover:bg-[#F4FBFA] dark:border-[#1F393E] dark:hover:bg-[#172D32]"
              >
                <Plus className="h-3.5 w-3.5" />
              </button>
            </div>
          </div>

          {/* Orientation & Rotation */}
          <div className="grid grid-cols-2 gap-2 border-t border-[#DAE9E7] pt-3 dark:border-[#1F393E]">
            <div>
              <span className="mb-1 block text-[11px] sm:text-xs font-semibold">Hướng giấy</span>
              <div className="grid grid-cols-2 gap-1 rounded-lg bg-[#F4FBFA] p-0.5 dark:bg-[#172D32]">
                <button
                  type="button"
                  onClick={() => handleSelectOrientation('portrait')}
                  className={`min-h-[32px] sm:min-h-[36px] rounded-md text-xs font-semibold ${
                    layout.orientation === 'portrait'
                      ? 'bg-[#009E8F] text-white'
                      : 'text-[#526C72] dark:text-[#93B0B5]'
                  }`}
                >
                  Dọc
                </button>
                <button
                  type="button"
                  onClick={() => handleSelectOrientation('landscape')}
                  className={`min-h-[32px] sm:min-h-[36px] rounded-md text-xs font-semibold ${
                    layout.orientation === 'landscape'
                      ? 'bg-[#009E8F] text-white'
                      : 'text-[#526C72] dark:text-[#93B0B5]'
                  }`}
                >
                  Ngang
                </button>
              </div>
            </div>

            {isCombo ? (
              <div>
                <span className="mb-1 block text-[11px] sm:text-xs font-semibold">Bố trí ảnh trong bộ</span>
                <div className="flex min-h-[36px] sm:min-h-[40px] items-center justify-center rounded-lg border border-[#DAE9E7] bg-[#F4FBFA] px-2 text-[11px] sm:text-xs font-semibold text-[#526C72] dark:border-[#1F393E] dark:bg-[#172D32] dark:text-[#93B0B5]">
                  4×6 ngang · 3×4 đứng
                </div>
              </div>
            ) : (
              <div>
                <span className="mb-1 block text-[11px] sm:text-xs font-semibold">Xoay ảnh 90°</span>
                <button
                  type="button"
                  onClick={() =>
                    updateLayout({
                      autoRotatePhoto: false,
                      rotatePhoto90: !layoutResult.rotated90,
                    })
                  }
                  className="flex min-h-[36px] sm:min-h-[40px] w-full items-center justify-center gap-1.5 rounded-lg border border-[#DAE9E7] px-2 text-xs font-semibold hover:bg-[#F4FBFA] dark:border-[#1F393E] dark:hover:bg-[#172D32]"
                >
                  <RotateCw className="h-3.5 w-3.5 text-[#009E8F]" aria-hidden="true" />
                  <span>{layoutResult.rotated90 ? 'Đang xoay 90°' : 'Đang giữ đứng'}</span>
                </button>
              </div>
            )}
          </div>

          {/* Margin, Gaps, Cut Marks */}
          <div className="space-y-2 border-t border-[#DAE9E7] pt-3 dark:border-[#1F393E]">
            <label className="block">
              <div className="mb-1 flex justify-between text-[11px] sm:text-xs font-medium">
                <span>Lề an toàn (Margin)</span>
                <span className="font-mono-num">{layout.marginMm} mm</span>
              </div>
              <input
                type="range"
                min={2}
                max={15}
                step={0.5}
                value={layout.marginMm}
                onChange={(e) => updateLayout({ marginMm: Number(e.target.value) })}
                className="pb-slider w-full"
              />
            </label>

            <div className="grid grid-cols-2 gap-2.5">
              <label className="block">
                <div className="mb-1 flex justify-between text-[11px] sm:text-xs font-medium">
                  <span>Khe ngang</span>
                  <span className="font-mono-num">{layout.gapXMm} mm</span>
                </div>
                <input
                  type="range"
                  min={0}
                  max={10}
                  step={0.5}
                  value={layout.gapXMm}
                  onChange={(e) => updateLayout({ gapXMm: Number(e.target.value) })}
                  className="pb-slider w-full"
                />
              </label>

              <label className="block">
                <div className="mb-1 flex justify-between text-[11px] sm:text-xs font-medium">
                  <span>Khe dọc</span>
                  <span className="font-mono-num">{layout.gapYMm} mm</span>
                </div>
                <input
                  type="range"
                  min={0}
                  max={10}
                  step={0.5}
                  value={layout.gapYMm}
                  onChange={(e) => updateLayout({ gapYMm: Number(e.target.value) })}
                  className="pb-slider w-full"
                />
              </label>
            </div>

            <label className="flex min-h-[36px] cursor-pointer items-center justify-between rounded-lg border border-[#DAE9E7] px-3 py-1.5 dark:border-[#1F393E]">
              <span className="text-xs font-semibold">Hiện đường dấu cắt (Cut marks)</span>
              <input
                type="checkbox"
                checked={layout.showCutMarks}
                onChange={(e) => updateLayout({ showCutMarks: e.target.checked })}
                className="h-4 w-4 accent-[#009E8F]"
              />
            </label>
          </div>
        </section>
      </div>

      {/* Bottom Sticky CTA */}
      <div className="fixed bottom-0 left-0 right-0 z-30 border-t border-[#DAE9E7] bg-white/95 p-2 sm:p-3 backdrop-blur-md dark:border-[#1F393E] dark:bg-[#112226]/95 pb-safe">
        <div className="mx-auto max-w-2xl">
          <button
            type="button"
            disabled={!layoutResult.fits}
            onClick={onNext}
            className="flex min-h-[40px] sm:min-h-[44px] w-full items-center justify-center gap-2 rounded-xl bg-[#009E8F] px-4 text-xs sm:text-sm font-semibold text-white hover:bg-[#008679] disabled:opacity-45"
          >
            <span>Tiếp tục · Xuất ảnh / PDF & In ngay</span>
            <ArrowRight className="h-4 w-4" aria-hidden="true" />
          </button>
        </div>
      </div>
    </div>
  );
};
