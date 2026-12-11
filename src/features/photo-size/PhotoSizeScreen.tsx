import React, { useEffect, useState } from 'react';
import { AlertTriangle, ArrowLeft, ArrowRight, CheckCircle2, Info } from 'lucide-react';
import { WorkflowStepper } from '../../components/WorkflowStepper';
import {
  COMBO_3X4_SIZE,
  COMBO_4X6_SIZE,
  isComboPhotoSize,
  PHOTO_SIZE_PRESETS,
} from '../../lib/constants';
import { renderPortraitDataUrl } from '../../lib/imageProcessor';
import {
  assessSourceResolution,
  computeCoverCropRect,
  mmToPixels,
} from '../../lib/photoGeometry';
import type {
  AppScreen,
  PhotoEditState,
  PhotoProject,
  PhotoSize,
} from '../../types/photobooth';

interface PhotoSizeScreenProps {
  project: PhotoProject;
  editState: PhotoEditState;
  onChangePhotoSize: (size: PhotoSize) => void;
  onBack: () => void;
  onStepNavigate: (screen: AppScreen) => void;
  onNext: () => void;
}

export const PhotoSizeScreen: React.FC<PhotoSizeScreenProps> = ({
  project,
  editState,
  onChangePhotoSize,
  onBack,
  onStepNavigate,
  onNext,
}) => {
  const [unit, setUnit] = useState<'cm' | 'mm'>('cm');
  const [customW, setCustomW] = useState<string>(String(project.photoSize.widthMm / 10));
  const [customH, setCustomH] = useState<string>(String(project.photoSize.heightMm / 10));
  const [previewUrl, setPreviewUrl] = useState<string>('');
  const [preview4x6Url, setPreview4x6Url] = useState<string>('');

  const activeSize = project.photoSize;
  const isCombo = isComboPhotoSize(activeSize);
  const aspect = activeSize.widthMm / Math.max(1, activeSize.heightMm);

  const resReferenceSize = isCombo ? COMBO_4X6_SIZE : activeSize;
  const resAspect = resReferenceSize.widthMm / Math.max(1, resReferenceSize.heightMm);
  const cropRect = computeCoverCropRect(
    project.sourceImage.width,
    project.sourceImage.height,
    resAspect,
    editState.crop.zoom,
    editState.crop.panX,
    editState.crop.panY
  );
  const resCheck = assessSourceResolution(
    cropRect.sw,
    cropRect.sh,
    resReferenceSize.widthMm,
    resReferenceSize.heightMm
  );

  useEffect(() => {
    let cancelled = false;
    if (isCombo) {
      Promise.all([
        renderPortraitDataUrl(
          {
            sourceImage: project.sourceImage,
            editState,
            photoSize: COMBO_3X4_SIZE,
            targetWidthPx: 280,
          },
          'image/jpeg',
          0.9
        ),
        renderPortraitDataUrl(
          {
            sourceImage: project.sourceImage,
            editState,
            photoSize: COMBO_4X6_SIZE,
            targetWidthPx: 320,
          },
          'image/jpeg',
          0.9
        ),
      ])
        .then(([url34, url46]) => {
          if (!cancelled) {
            setPreviewUrl(url34);
            setPreview4x6Url(url46);
          }
        })
        .catch(() => undefined);
    } else {
      setPreview4x6Url('');
      renderPortraitDataUrl(
        {
          sourceImage: project.sourceImage,
          editState,
          photoSize: activeSize,
          targetWidthPx: 360,
        },
        'image/jpeg',
        0.9
      )
        .then((url) => {
          if (!cancelled) setPreviewUrl(url);
        })
        .catch(() => undefined);
    }

    return () => {
      cancelled = true;
    };
  }, [project.sourceImage, editState, activeSize, isCombo]);

  const handleSelectPreset = (preset: PhotoSize) => {
    onChangePhotoSize(preset);
    setCustomW(unit === 'cm' ? String(preset.widthMm / 10) : String(preset.widthMm));
    setCustomH(unit === 'cm' ? String(preset.heightMm / 10) : String(preset.heightMm));
  };

  const applyCustomSize = (nextWStr: string, nextHStr: string, nextUnit: 'cm' | 'mm') => {
    const wNum = Number(nextWStr);
    const hNum = Number(nextHStr);
    if (!Number.isFinite(wNum) || !Number.isFinite(hNum) || wNum <= 0 || hNum <= 0) return;

    const widthMm = Math.max(10, Math.min(200, Math.round(nextUnit === 'cm' ? wNum * 10 : wNum)));
    const heightMm = Math.max(10, Math.min(250, Math.round(nextUnit === 'cm' ? hNum * 10 : hNum)));

    onChangePhotoSize({
      id: 'custom',
      name: `Tùy chỉnh ${widthMm}×${heightMm} mm`,
      category: 'custom',
      widthMm,
      heightMm,
      note: 'Kích thước tự nhập theo yêu cầu riêng',
    });
  };

  const handleUnitToggle = (nextUnit: 'cm' | 'mm') => {
    if (nextUnit === unit) return;
    setUnit(nextUnit);
    setCustomW(
      nextUnit === 'cm'
        ? String(Number((activeSize.widthMm / 10).toFixed(2)))
        : String(activeSize.widthMm)
    );
    setCustomH(
      nextUnit === 'cm'
        ? String(Number((activeSize.heightMm / 10).toFixed(2)))
        : String(activeSize.heightMm)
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
        <h1 className="text-xs font-semibold sm:text-sm">Chọn kích thước ảnh thẻ</h1>
        <div className="w-14" />
      </header>

      <WorkflowStepper currentScreen="size" onSelectStep={onStepNavigate} />

      <div className="mx-auto w-full max-w-6xl flex-1 space-y-3 p-2.5 pb-20 sm:space-y-4 sm:p-5 lg:grid lg:grid-cols-[0.85fr_1.15fr] lg:gap-5 lg:space-y-0 lg:p-6">
        {/* Live Preview & DPI Readout */}
        <section className="rounded-xl sm:rounded-2xl border border-[#DAE9E7] bg-white p-3 sm:p-4 dark:border-[#1F393E] dark:bg-[#112226]">
          <div className="flex flex-col items-center">
            {isCombo ? (
              <div className="flex w-full items-end justify-center gap-3 sm:gap-4">
                <div className="flex flex-col items-center gap-1">
                  <div
                    style={{ aspectRatio: '3 / 4' }}
                    className="w-[82px] sm:w-[104px] overflow-hidden rounded-lg border border-[#DAE9E7] bg-white shadow-sm dark:border-[#1F393E]"
                  >
                    {previewUrl ? (
                      <img
                        src={previewUrl}
                        alt="Xem trước ảnh thẻ 3×4 cm"
                        className="h-full w-full object-cover"
                      />
                    ) : (
                      <div className="flex h-full w-full items-center justify-center text-[11px] text-[#526C72]">
                        3×4 cm
                      </div>
                    )}
                  </div>
                  <span className="font-mono-num text-[10px] sm:text-[11px] font-semibold text-[#526C72] dark:text-[#93B0B5]">
                    3×4 cm (đứng)
                  </span>
                </div>

                <div className="flex flex-col items-center gap-1">
                  <div
                    style={{ aspectRatio: '4 / 6' }}
                    className="w-[98px] sm:w-[124px] overflow-hidden rounded-lg border border-[#009E8F]/40 bg-white shadow-sm dark:border-[#22D7BE]/40"
                  >
                    {preview4x6Url ? (
                      <img
                        src={preview4x6Url}
                        alt="Xem trước ảnh thẻ 4×6 cm"
                        className="h-full w-full object-cover"
                      />
                    ) : (
                      <div className="flex h-full w-full items-center justify-center text-[11px] text-[#526C72]">
                        4×6 cm
                      </div>
                    )}
                  </div>
                  <span className="font-mono-num text-[10px] sm:text-[11px] font-semibold text-[#009E8F] dark:text-[#22D7BE]">
                    4×6 cm (xếp ngang)
                  </span>
                </div>
              </div>
            ) : (
              <div
                style={{ aspectRatio: `${aspect}` }}
                className="w-full max-w-[140px] sm:max-w-[190px] overflow-hidden rounded-lg border border-[#DAE9E7] bg-white shadow-sm dark:border-[#1F393E]"
              >
                {previewUrl ? (
                  <img
                    src={previewUrl}
                    alt={`Xem trước ảnh thẻ ${activeSize.name}`}
                    className="h-full w-full object-cover"
                  />
                ) : (
                  <div className="flex h-full w-full items-center justify-center text-xs text-[#526C72]">
                    Đang tạo xem trước...
                  </div>
                )}
              </div>
            )}

            <div className="mt-3 w-full space-y-1.5 border-t border-[#DAE9E7] pt-3 text-[11px] sm:text-xs dark:border-[#1F393E]">
              {isCombo ? (
                <>
                  <div className="flex justify-between gap-2">
                    <span className="text-[#526C72] dark:text-[#93B0B5]">Kích thước trong bộ</span>
                    <span className="font-mono-num text-right font-semibold">
                      3×4 cm & 4×6 cm
                    </span>
                  </div>
                  <div className="flex justify-between gap-2">
                    <span className="text-[#526C72] dark:text-[#93B0B5]">300 DPI (3×4 / 4×6)</span>
                    <span className="font-mono-num text-right font-semibold">
                      {mmToPixels(30, 300)}×{mmToPixels(40, 300)} / {mmToPixels(40, 300)}×{mmToPixels(60, 300)} px
                    </span>
                  </div>
                  <div className="flex justify-between gap-2">
                    <span className="text-[#526C72] dark:text-[#93B0B5]">Bố cục ghép giấy</span>
                    <span className="text-right font-semibold text-[#009E8F] dark:text-[#22D7BE]">
                      2 hoặc 4 ảnh 4×6 ngang + 3×4
                    </span>
                  </div>
                </>
              ) : (
                <>
                  <div className="flex justify-between">
                    <span className="text-[#526C72] dark:text-[#93B0B5]">Kích thước vật lý</span>
                    <span className="font-mono-num font-semibold">
                      {(activeSize.widthMm / 10).toFixed(1)} × {(activeSize.heightMm / 10).toFixed(1)} cm ({activeSize.widthMm} × {activeSize.heightMm} mm)
                    </span>
                  </div>
                  <div className="flex justify-between">
                    <span className="text-[#526C72] dark:text-[#93B0B5]">Độ phân giải xuất (300 DPI)</span>
                    <span className="font-mono-num font-semibold">
                      {mmToPixels(activeSize.widthMm, 300)} × {mmToPixels(activeSize.heightMm, 300)} px
                    </span>
                  </div>
                  <div className="flex justify-between">
                    <span className="text-[#526C72] dark:text-[#93B0B5]">Tỷ lệ khung hình</span>
                    <span className="font-mono-num font-semibold">{aspect.toFixed(2)} : 1</span>
                  </div>
                </>
              )}
            </div>

            {/* Quality check */}
            <div
              role={resCheck.isLowResolution ? 'alert' : 'status'}
              className={`mt-2.5 flex w-full items-start gap-2 rounded-lg border p-2.5 text-[11px] sm:text-xs leading-snug ${
                resCheck.isLowResolution
                  ? 'border-amber-400/60 bg-amber-50 text-amber-950 dark:border-amber-600/50 dark:bg-amber-950/50 dark:text-amber-200'
                  : 'border-[#009E8F]/30 bg-[#EBF5F3] text-[#152B30] dark:bg-[#172D32] dark:text-[#EBF7F5]'
              }`}
            >
              {resCheck.isLowResolution ? (
                <AlertTriangle className="mt-0.5 h-3.5 w-3.5 shrink-0 text-amber-600" aria-hidden="true" />
              ) : (
                <CheckCircle2 className="mt-0.5 h-3.5 w-3.5 shrink-0 text-[#009E8F]" aria-hidden="true" />
              )}
              <span>{resCheck.message}</span>
            </div>
          </div>
        </section>

        {/* Presets & Custom Size */}
        <section className="space-y-2.5 sm:space-y-3.5">
          <div className="rounded-xl sm:rounded-2xl border border-[#DAE9E7] bg-white p-3 sm:p-4 dark:border-[#1F393E] dark:bg-[#112226]">
            <p className="text-[11px] sm:text-xs text-[#526C72] dark:text-[#93B0B5]">
              {activeSize.note}
            </p>

            <div className="mt-2.5 grid grid-cols-2 gap-2 sm:grid-cols-3">
              {PHOTO_SIZE_PRESETS.map((preset) => {
                const selected = activeSize.id === preset.id;
                const presetIsCombo = isComboPhotoSize(preset);
                return (
                  <button
                    key={preset.id}
                    type="button"
                    aria-pressed={selected}
                    onClick={() => handleSelectPreset(preset)}
                    className={`flex min-h-[50px] sm:min-h-[58px] flex-col justify-between rounded-xl border p-2 sm:p-2.5 text-left transition ${
                      selected
                        ? 'border-[#009E8F] bg-[#EBF5F3] dark:border-[#22D7BE] dark:bg-[#172D32]'
                        : 'border-[#DAE9E7] hover:border-[#009E8F]/60 dark:border-[#1F393E]'
                    }`}
                  >
                    <span className="text-xs sm:text-sm font-semibold">{preset.name}</span>
                    <span className="font-mono-num text-[11px] text-[#526C72] dark:text-[#93B0B5]">
                      {presetIsCombo
                        ? '3×4 cm + 4×6 cm'
                        : `${preset.widthMm} × ${preset.heightMm} mm`}
                    </span>
                  </button>
                );
              })}
            </div>

            {/* Custom dimensions */}
            <div className="mt-3.5 border-t border-[#DAE9E7] pt-3 dark:border-[#1F393E]">
              <div className="flex items-center justify-between gap-2">
                <h2 className="text-xs sm:text-sm font-semibold">Kích thước tùy chỉnh</h2>
                <div className="flex rounded-lg bg-[#F4FBFA] p-0.5 dark:bg-[#172D32]">
                  {(['cm', 'mm'] as const).map((u) => (
                    <button
                      key={u}
                      type="button"
                      onClick={() => handleUnitToggle(u)}
                      className={`min-h-[28px] rounded-md px-2.5 text-xs font-semibold ${
                        unit === u
                          ? 'bg-[#009E8F] text-white'
                          : 'text-[#526C72] dark:text-[#93B0B5]'
                      }`}
                    >
                      {u}
                    </button>
                  ))}
                </div>
              </div>

              <div className="mt-2 grid grid-cols-2 gap-2.5">
                <label className="block">
                  <span className="mb-1 block text-[11px] font-medium text-[#526C72] dark:text-[#93B0B5]">
                    Chiều rộng ({unit})
                  </span>
                  <input
                    type="number"
                    step={unit === 'cm' ? '0.1' : '1'}
                    min={unit === 'cm' ? 1 : 10}
                    max={unit === 'cm' ? 20 : 200}
                    value={customW}
                    onChange={(e) => {
                      setCustomW(e.target.value);
                      applyCustomSize(e.target.value, customH, unit);
                    }}
                    className="h-8 sm:h-9 w-full rounded-lg border border-[#DAE9E7] bg-white px-2.5 font-mono-num text-xs sm:text-sm dark:border-[#1F393E] dark:bg-[#0A1619]"
                  />
                </label>
                <label className="block">
                  <span className="mb-1 block text-[11px] font-medium text-[#526C72] dark:text-[#93B0B5]">
                    Chiều cao ({unit})
                  </span>
                  <input
                    type="number"
                    step={unit === 'cm' ? '0.1' : '1'}
                    min={unit === 'cm' ? 1 : 10}
                    max={unit === 'cm' ? 25 : 250}
                    value={customH}
                    onChange={(e) => {
                      setCustomH(e.target.value);
                      applyCustomSize(customW, e.target.value, unit);
                    }}
                    className="h-8 sm:h-9 w-full rounded-lg border border-[#DAE9E7] bg-white px-2.5 font-mono-num text-xs sm:text-sm dark:border-[#1F393E] dark:bg-[#0A1619]"
                  />
                </label>
              </div>
            </div>
          </div>

          <div className="flex items-start gap-2 rounded-xl border border-[#DAE9E7] bg-white p-2.5 sm:p-3.5 text-[11px] sm:text-xs leading-snug text-[#526C72] dark:border-[#1F393E] dark:bg-[#112226] dark:text-[#93B0B5]">
            <Info className="mt-0.5 h-3.5 w-3.5 shrink-0 text-[#009E8F]" aria-hidden="true" />
            <span>
              Các kích thước mẫu mang tính hướng dẫn. Cơ quan tiếp nhận hồ sơ, hộ chiếu hoặc đại sứ quán từng quốc gia có thể yêu cầu tỷ lệ khuôn mặt, màu nền và kích thước chính xác khác nhau.
            </span>
          </div>
        </section>
      </div>

      {/* Bottom Sticky CTA */}
      <div className="fixed bottom-0 left-0 right-0 z-30 border-t border-[#DAE9E7] bg-white/95 p-2 sm:p-3 backdrop-blur-md dark:border-[#1F393E] dark:bg-[#112226]/95 pb-safe">
        <div className="mx-auto max-w-2xl">
          <button
            type="button"
            onClick={onNext}
            className="flex min-h-[40px] sm:min-h-[44px] w-full items-center justify-center gap-2 rounded-xl bg-[#009E8F] px-4 text-xs sm:text-sm font-semibold text-white hover:bg-[#008679] active:scale-[0.98]"
          >
            <span>Tiếp tục · Ghép khổ giấy in</span>
            <ArrowRight className="h-4 w-4" aria-hidden="true" />
          </button>
        </div>
      </div>
    </div>
  );
};
