import React from 'react';
import {
  AlignCenterHorizontal,
  Check,
  Maximize2,
  Move,
  Trash2,
  Upload,
  ZoomIn,
  ZoomOut,
} from 'lucide-react';
import type { BackgroundImageTransform, InvitationSideDesign } from '../../types/office';
import {
  clampBackgroundTransform,
  getResolvedBackgroundTransform,
  scaleBackgroundTransform,
} from '../../lib/office/invitationEngine';

interface BackgroundTransformControlsProps {
  side: InvitationSideDesign;
  bgSrc: string | null;
  isBgSelected: boolean;
  label?: string;
  onToggleSelectBg: () => void;
  onUpdateTransform: (next: BackgroundImageTransform, commit?: boolean) => void;
  onResetTransform: () => void;
  onUploadBackgroundClick: () => void;
  onClearCustomBackground?: () => void;
}

export const BackgroundTransformControls: React.FC<BackgroundTransformControlsProps> = ({
  side,
  bgSrc,
  isBgSelected,
  label = 'ảnh nền',
  onToggleSelectBg,
  onUpdateTransform,
  onResetTransform,
  onUploadBackgroundClick,
  onClearCustomBackground,
}) => {
  if (!bgSrc) return null;

  const isCustom = side.backgroundPresetId === 'custom' && Boolean(side.customBackgroundUrl);
  const bgBox = getResolvedBackgroundTransform(side);

  const patchBox = (patch: Partial<BackgroundImageTransform>, commit = true) => {
    onUpdateTransform(clampBackgroundTransform({ ...bgBox, ...patch }), commit);
  };

  const handleCenter = () => {
    patchBox(
      {
        x: Number(((100 - bgBox.width) / 2).toFixed(2)),
        y: Number(((100 - bgBox.height) / 2).toFixed(2)),
      },
      true
    );
  };

  return (
    <div
      data-testid="bg-transform-inspector-card"
      className={`space-y-2.5 rounded-xl border p-2.5 transition-colors ${
        isBgSelected
          ? 'border-[#009E8F] bg-[#EBF7F5]/70 dark:border-[#22D7BE] dark:bg-[#112B30]'
          : 'border-[#DCE7E6] bg-[#F8FBFB] dark:border-[#1E353A] dark:bg-[#122328]'
      }`}
    >
      {/* Header row with optional custom thumbnail */}
      <div className="flex items-center justify-between gap-2">
        <div className="flex min-w-0 items-center gap-2">
          {isCustom && (
            <img
              src={bgSrc}
              alt={`Xem trước ${label} đã tải lên`}
              className="h-9 w-12 shrink-0 rounded border border-black/15 bg-white object-contain"
            />
          )}
          <div className="min-w-0">
            <div className="truncate text-[11px] font-bold text-[#152B30] dark:text-[#EBF7F5]">
              {isCustom ? `Chỉnh ${label} đã tải lên` : `Vị trí & kích cỡ ${label}`}
            </div>
            <div className="font-mono-num text-[10px] text-[#526C72] dark:text-[#86A5AB]">
              {Math.round(bgBox.width)}% × {Math.round(bgBox.height)}% · X:{Math.round(bgBox.x)}% Y:
              {Math.round(bgBox.y)}%
            </div>
          </div>
        </div>

        {isCustom && (
          <div className="flex shrink-0 items-center gap-1">
            <button
              type="button"
              onClick={onUploadBackgroundClick}
              aria-label={`Thay ${label} khác`}
              title={`Thay ${label} khác`}
              className="flex h-7 w-7 items-center justify-center rounded-md border border-[#DCE7E6] bg-white text-[#152B30] hover:border-[#009E8F] hover:text-[#009E8F] dark:border-[#1E353A] dark:bg-[#13252A] dark:text-[#EBF7F5]"
            >
              <Upload className="h-3.5 w-3.5" aria-hidden="true" />
            </button>
            {onClearCustomBackground && (
              <button
                type="button"
                data-testid="clear-custom-bg-btn"
                onClick={onClearCustomBackground}
                aria-label={`Gỡ ${label} đã tải lên`}
                title={`Gỡ ${label} đã tải lên`}
                className="flex h-7 w-7 items-center justify-center rounded-md border border-[#F5C2C7] bg-white text-[#DC3545] hover:bg-[#FDECEC] dark:border-[#5C242A] dark:bg-[#13252A]"
              >
                <Trash2 className="h-3.5 w-3.5" aria-hidden="true" />
              </button>
            )}
          </div>
        )}
      </div>

      {/* Primary toggle button: Enter / Exit direct drag-resize mode on canvas */}
      <button
        type="button"
        data-testid="toggle-select-bg-btn"
        onClick={onToggleSelectBg}
        className={`flex min-h-[34px] w-full items-center justify-center gap-1.5 rounded-lg px-2.5 text-xs font-semibold transition-colors ${
          isBgSelected
            ? 'bg-[#009E8F] text-white hover:bg-[#008679]'
            : 'border border-[#009E8F] bg-white text-[#007E72] hover:bg-[#EBF7F5] dark:bg-[#13252A] dark:text-[#22D7BE]'
        }`}
      >
        {isBgSelected ? (
          <>
            <Check className="h-3.5 w-3.5" aria-hidden="true" />
            <span>Đang kéo & resize nền (Bấm để xong)</span>
          </>
        ) : (
          <>
            <Move className="h-3.5 w-3.5" aria-hidden="true" />
            <span>Chọn kéo & đổi cỡ {label} trên trang</span>
          </>
        )}
      </button>

      {/* Quick Transform Buttons */}
      <div className="grid grid-cols-4 gap-1">
        <button
          type="button"
          onClick={() => onUpdateTransform(scaleBackgroundTransform(bgBox, 0.9), true)}
          aria-label="Thu nhỏ 10%"
          className="flex min-h-[28px] items-center justify-center gap-1 rounded-md border border-[#DCE7E6] bg-white px-1.5 text-[10px] font-semibold text-[#152B30] hover:border-[#009E8F] dark:border-[#1E353A] dark:bg-[#13252A] dark:text-[#EBF7F5]"
        >
          <ZoomOut className="h-3 w-3" aria-hidden="true" />
          <span>-10%</span>
        </button>
        <button
          type="button"
          onClick={() => onUpdateTransform(scaleBackgroundTransform(bgBox, 1.1), true)}
          aria-label="Phóng to 10%"
          className="flex min-h-[28px] items-center justify-center gap-1 rounded-md border border-[#DCE7E6] bg-white px-1.5 text-[10px] font-semibold text-[#152B30] hover:border-[#009E8F] dark:border-[#1E353A] dark:bg-[#13252A] dark:text-[#EBF7F5]"
        >
          <ZoomIn className="h-3 w-3" aria-hidden="true" />
          <span>+10%</span>
        </button>
        <button
          type="button"
          onClick={handleCenter}
          aria-label="Căn giữa trang"
          className="flex min-h-[28px] items-center justify-center gap-1 rounded-md border border-[#DCE7E6] bg-white px-1.5 text-[10px] font-semibold text-[#152B30] hover:border-[#009E8F] dark:border-[#1E353A] dark:bg-[#13252A] dark:text-[#EBF7F5]"
        >
          <AlignCenterHorizontal className="h-3 w-3" aria-hidden="true" />
          <span>Giữa</span>
        </button>
        <button
          type="button"
          data-testid="bg-inspector-fit-btn"
          onClick={onResetTransform}
          aria-label="Vừa khít trang 100%"
          className="flex min-h-[28px] items-center justify-center gap-1 rounded-md border border-[#DCE7E6] bg-white px-1.5 text-[10px] font-semibold text-[#152B30] hover:border-[#009E8F] dark:border-[#1E353A] dark:bg-[#13252A] dark:text-[#EBF7F5]"
        >
          <Maximize2 className="h-3 w-3" aria-hidden="true" />
          <span>Vừa</span>
        </button>
      </div>

      {/* Fit Mode Selector */}
      <div className="space-y-1">
        <span className="text-[10px] font-semibold text-[#526C72] dark:text-[#93B0B5]">
          Kiểu khớp khung
        </span>
        <div className="grid grid-cols-3 gap-1">
          {(
            [
              ['fill', 'Kéo tự do'],
              ['cover', 'Lấp đầy'],
              ['contain', 'Giữ tỉ lệ'],
            ] as const
          ).map(([fit, fitLabel]) => (
            <button
              key={fit}
              type="button"
              data-testid={`bg-fit-${fit}`}
              aria-pressed={bgBox.objectFit === fit}
              onClick={() => patchBox({ objectFit: fit }, true)}
              className={`min-h-[26px] rounded-md border px-1.5 text-[10px] font-semibold transition-colors whitespace-nowrap ${
                bgBox.objectFit === fit
                  ? 'border-[#009E8F] bg-[#009E8F] text-white'
                  : 'border-[#DCE7E6] bg-white text-[#526C72] hover:border-[#009E8F] dark:border-[#1E353A] dark:bg-[#13252A] dark:text-[#93B0B5]'
              }`}
            >
              {fitLabel}
            </button>
          ))}
        </div>
      </div>

      {/* Precision Sliders: Width, Height, X, Y */}
      <div className="grid grid-cols-2 gap-x-2.5 gap-y-2 pt-0.5">
        <label className="space-y-0.5 text-[10px] font-semibold text-[#526C72] dark:text-[#93B0B5]">
          <div className="flex justify-between">
            <span>Rộng</span>
            <span className="font-mono-num">{Math.round(bgBox.width)}%</span>
          </div>
          <input
            type="range"
            min={20}
            max={200}
            value={Math.round(bgBox.width)}
            onChange={(e) => patchBox({ width: Number(e.target.value) }, false)}
            onMouseUp={() => onUpdateTransform(bgBox, true)}
            onTouchEnd={() => onUpdateTransform(bgBox, true)}
            className="pb-slider w-full"
          />
        </label>

        <label className="space-y-0.5 text-[10px] font-semibold text-[#526C72] dark:text-[#93B0B5]">
          <div className="flex justify-between">
            <span>Cao</span>
            <span className="font-mono-num">{Math.round(bgBox.height)}%</span>
          </div>
          <input
            type="range"
            min={20}
            max={200}
            value={Math.round(bgBox.height)}
            onChange={(e) => patchBox({ height: Number(e.target.value) }, false)}
            onMouseUp={() => onUpdateTransform(bgBox, true)}
            onTouchEnd={() => onUpdateTransform(bgBox, true)}
            className="pb-slider w-full"
          />
        </label>

        <label className="space-y-0.5 text-[10px] font-semibold text-[#526C72] dark:text-[#93B0B5]">
          <div className="flex justify-between">
            <span>Vị trí X</span>
            <span className="font-mono-num">{Math.round(bgBox.x)}%</span>
          </div>
          <input
            type="range"
            min={-60}
            max={60}
            value={Math.max(-60, Math.min(60, Math.round(bgBox.x)))}
            onChange={(e) => patchBox({ x: Number(e.target.value) }, false)}
            onMouseUp={() => onUpdateTransform(bgBox, true)}
            onTouchEnd={() => onUpdateTransform(bgBox, true)}
            className="pb-slider w-full"
          />
        </label>

        <label className="space-y-0.5 text-[10px] font-semibold text-[#526C72] dark:text-[#93B0B5]">
          <div className="flex justify-between">
            <span>Vị trí Y</span>
            <span className="font-mono-num">{Math.round(bgBox.y)}%</span>
          </div>
          <input
            type="range"
            min={-60}
            max={60}
            value={Math.max(-60, Math.min(60, Math.round(bgBox.y)))}
            onChange={(e) => patchBox({ y: Number(e.target.value) }, false)}
            onMouseUp={() => onUpdateTransform(bgBox, true)}
            onTouchEnd={() => onUpdateTransform(bgBox, true)}
            className="pb-slider w-full"
          />
        </label>
      </div>
    </div>
  );
};
