import React, { useEffect, useState } from 'react';
import { HardDrive, Printer, Ruler, Shield, Sparkles, Trash2 } from 'lucide-react';
import { PWAInstallButton } from '../../components/PWAInstallButton';
import {
  ALL_PAPER_IDS,
  BACKGROUND_PRESETS,
  DEFAULT_PRINTER_PROFILE,
  PAPER_SIZES,
  PHOTO_SIZE_PRESETS,
} from '../../lib/constants';
import { estimateStorageUsage } from '../../lib/idbStorage';
import { checkAiHealth } from '../../services/ai/outfitService';
import type {
  AppSettings,
  CameraFacing,
  PaperId,
  ThemeMode,
} from '../../types/photobooth';

interface SettingsScreenProps {
  settings: AppSettings;
  onUpdateSettings: (next: AppSettings) => void;
  onOpenCalibration: () => void;
  onClearAllProjects: () => Promise<void>;
  embedded?: boolean;
}

export const SettingsScreen: React.FC<SettingsScreenProps> = ({
  settings,
  onUpdateSettings,
  onOpenCalibration,
  onClearAllProjects,
  embedded = false,
}) => {
  const [storageInfo, setStorageInfo] = useState<{
    usedBytes: number;
    projectCount: number;
  }>({ usedBytes: 0, projectCount: 0 });
  const [aiStatus, setAiStatus] = useState<boolean | null>(null);
  const [clearedMsg, setClearedMsg] = useState<string | null>(null);

  useEffect(() => {
    estimateStorageUsage()
      .then((info) => setStorageInfo({ usedBytes: info.usedBytes, projectCount: info.projectCount }))
      .catch(() => undefined);
    checkAiHealth().then((r) => setAiStatus(r.aiAvailable));
  }, []);

  const update = (patch: Partial<AppSettings>) => {
    onUpdateSettings({ ...settings, ...patch });
  };

  const formatMb = (bytes: number) => `${(bytes / (1024 * 1024)).toFixed(2)} MB`;

  return (
    <div className={`${embedded ? 'pb-6' : 'min-h-screen pb-16'} bg-[#F4FBFA] text-[#152B30] dark:bg-[#0A1619] dark:text-[#EBF7F5]`}>
      {!embedded && (
        <header className="sticky top-0 z-30 border-b border-[#DAE9E7] bg-white/95 backdrop-blur-md dark:border-[#1F393E] dark:bg-[#112226]/95 pt-safe">
          <div className="mx-auto flex h-11 sm:h-12 max-w-4xl items-center justify-between px-3 sm:px-4">
            <h1 className="text-sm sm:text-base font-bold">Cài đặt · Office THNS52</h1>
            <PWAInstallButton compact />
          </div>
        </header>
      )}

      <div className="mx-auto max-w-4xl space-y-2.5 p-2.5 sm:space-y-3.5 sm:p-5">
        {/* Theme & Language */}
        <section className="rounded-xl sm:rounded-2xl border border-[#DAE9E7] bg-white p-3 sm:p-4 dark:border-[#1F393E] dark:bg-[#112226]">
          <h2 className="text-xs sm:text-sm font-bold">Giao diện & Ngôn ngữ</h2>
          <div className="mt-2 grid grid-cols-3 gap-1.5 sm:gap-2">
            {(
              [
                ['light', 'Sáng'],
                ['dark', 'Tối'],
                ['system', 'Hệ thống'],
              ] as Array<[ThemeMode, string]>
            ).map(([mode, label]) => (
              <button
                key={mode}
                type="button"
                onClick={() => update({ theme: mode })}
                className={`min-h-[34px] sm:min-h-[38px] rounded-lg border text-xs font-semibold ${
                  settings.theme === mode
                    ? 'border-[#009E8F] bg-[#EBF5F3] text-[#009E8F] dark:border-[#22D7BE] dark:bg-[#172D32] dark:text-[#22D7BE]'
                    : 'border-[#DAE9E7] dark:border-[#1F393E]'
                }`}
              >
                {label}
              </button>
            ))}
          </div>

          <div className="mt-2.5 flex items-center justify-between border-t border-[#DAE9E7] pt-2.5 text-xs dark:border-[#1F393E]">
            <span className="text-[#526C72] dark:text-[#93B0B5]">Ngôn ngữ hiển thị</span>
            <span className="font-semibold">Tiếng Việt (Mặc định)</span>
          </div>
        </section>

        {/* Camera & Photo Defaults */}
        <section className="space-y-2.5 rounded-xl sm:rounded-2xl border border-[#DAE9E7] bg-white p-3 sm:p-4 dark:border-[#1F393E] dark:bg-[#112226]">
          <h2 className="text-xs sm:text-sm font-bold">Mặc định chụp & ảnh thẻ</h2>

          <div className="flex items-center justify-between gap-2">
            <span className="text-xs font-medium">Camera mặc định</span>
            <div className="flex gap-1.5 shrink-0">
              {(
                [
                  ['user', 'Trước'],
                  ['environment', 'Sau'],
                ] as Array<[CameraFacing, string]>
              ).map(([cam, label]) => (
                <button
                  key={cam}
                  type="button"
                  onClick={() => update({ defaultCamera: cam })}
                  aria-label={`Camera ${label.toLowerCase()}`}
                  className={`min-h-[32px] sm:min-h-[36px] rounded-lg border px-3 text-xs font-semibold whitespace-nowrap shrink-0 ${
                    settings.defaultCamera === cam
                      ? 'border-[#009E8F] bg-[#EBF5F3] text-[#009E8F] dark:border-[#22D7BE] dark:bg-[#172D32] dark:text-[#22D7BE]'
                      : 'border-[#DAE9E7] dark:border-[#1F393E]'
                  }`}
                >
                  {label}
                </button>
              ))}
            </div>
          </div>

          <label className="flex items-center justify-between gap-2">
            <span className="text-xs font-medium">Màu nền gợi ý</span>
            <select
              value={settings.defaultBackgroundId}
              onChange={(e) => update({ defaultBackgroundId: e.target.value })}
              className="h-8 sm:h-9 rounded-lg border border-[#DAE9E7] bg-white px-2.5 text-xs font-semibold dark:border-[#1F393E] dark:bg-[#0A1619]"
            >
              {BACKGROUND_PRESETS.map((bg) => (
                <option key={bg.id} value={bg.id}>
                  {bg.name}
                </option>
              ))}
            </select>
          </label>

          <label className="flex items-center justify-between gap-2">
            <span className="text-xs font-medium">Kích thước ảnh thẻ mặc định</span>
            <select
              value={settings.defaultPhotoSizeId}
              onChange={(e) => update({ defaultPhotoSizeId: e.target.value })}
              className="h-8 sm:h-9 rounded-lg border border-[#DAE9E7] bg-white px-2.5 text-xs font-semibold dark:border-[#1F393E] dark:bg-[#0A1619]"
            >
              {PHOTO_SIZE_PRESETS.map((s) => (
                <option key={s.id} value={s.id}>
                  {s.name}
                </option>
              ))}
            </select>
          </label>
        </section>

        {/* Printer Profile & Calibration */}
        <section className="space-y-2.5 rounded-xl sm:rounded-2xl border border-[#DAE9E7] bg-white p-3 sm:p-4 dark:border-[#1F393E] dark:bg-[#112226]">
          <div className="flex items-center gap-1.5">
            <Printer className="h-4 w-4 text-[#009E8F]" aria-hidden="true" />
            <h2 className="text-xs sm:text-sm font-bold">Máy in & Khổ giấy mặc định</h2>
          </div>

          <div className="rounded-xl bg-[#F4FBFA] p-2.5 text-[11px] sm:text-xs dark:bg-[#172D32]">
            <div className="font-semibold">{DEFAULT_PRINTER_PROFILE.name}</div>
            <p className="mt-0.5 leading-snug text-[#526C72] dark:text-[#93B0B5]">
              {DEFAULT_PRINTER_PROFILE.connectionNote}
            </p>
          </div>

          <label className="flex items-center justify-between gap-2">
            <span className="text-xs font-medium">Khổ giấy mặc định</span>
            <select
              value={settings.defaultPaperId}
              onChange={(e) => update({ defaultPaperId: e.target.value as PaperId })}
              className="h-8 sm:h-9 rounded-lg border border-[#DAE9E7] bg-white px-2.5 text-xs font-semibold dark:border-[#1F393E] dark:bg-[#0A1619]"
            >
              {ALL_PAPER_IDS.map((pid) => (
                <option key={pid} value={pid}>
                  {PAPER_SIZES[pid].name} ({PAPER_SIZES[pid].widthMm}×{PAPER_SIZES[pid].heightMm} mm)
                </option>
              ))}
            </select>
          </label>

          <label className="block">
            <div className="mb-1 flex justify-between text-xs font-medium">
              <span>Lề in an toàn mặc định</span>
              <span className="font-mono-num">{settings.defaultMarginMm} mm</span>
            </div>
            <input
              type="range"
              min={2}
              max={15}
              step={0.5}
              value={settings.defaultMarginMm}
              onChange={(e) => update({ defaultMarginMm: Number(e.target.value) })}
              className="pb-slider w-full"
            />
          </label>

          <button
            type="button"
            onClick={onOpenCalibration}
            className="flex min-h-[36px] sm:min-h-[40px] w-full items-center justify-between rounded-lg border border-[#DAE9E7] px-3 text-xs font-semibold hover:bg-[#F4FBFA] dark:border-[#1F393E] dark:hover:bg-[#172D32]"
          >
            <span className="flex items-center gap-1.5">
              <Ruler className="h-3.5 w-3.5 text-[#009E8F]" aria-hidden="true" />
              <span>Hiệu chỉnh tỷ lệ in ({settings.calibration.scaleX}× / {settings.calibration.scaleY}×)</span>
            </span>
            <span className="text-[#009E8F]">Mở</span>
          </button>
        </section>

        {/* Privacy, AI & Storage */}
        <section className="space-y-2.5 rounded-xl sm:rounded-2xl border border-[#DAE9E7] bg-white p-3 sm:p-4 dark:border-[#1F393E] dark:bg-[#112226]">
          <div className="flex items-center gap-1.5">
            <Shield className="h-4 w-4 text-[#009E8F]" aria-hidden="true" />
            <h2 className="text-xs sm:text-sm font-bold">Quyền riêng tư, AI & Bộ nhớ thiết bị</h2>
          </div>

          <div className="flex items-start justify-between gap-2 rounded-xl bg-[#F4FBFA] p-2.5 text-[11px] sm:text-xs dark:bg-[#172D32]">
            <div className="flex items-start gap-2">
              <Sparkles className="mt-0.5 h-3.5 w-3.5 shrink-0 text-[#009E8F]" aria-hidden="true" />
              <div>
                <div className="font-semibold">Thay trang phục AI (Gemini Image API)</div>
                <div className="mt-0.5 text-[#526C72] dark:text-[#93B0B5]">
                  {aiStatus === null
                    ? 'Đang kiểm tra trạng thái máy chủ...'
                    : aiStatus
                      ? 'Sẵn sàng khi bạn chủ động bấm Gửi ảnh thay trang phục.'
                      : 'Chưa khả dụng (Chưa cấu hình API key trả phí trên máy chủ).'}
                </div>
              </div>
            </div>
          </div>

          <label className="flex min-h-[36px] cursor-pointer items-center justify-between gap-2.5 rounded-lg border border-[#DAE9E7] px-3 py-1.5 dark:border-[#1F393E]">
            <span className="text-xs font-medium">
              Chỉ gửi ảnh lên máy chủ khi người dùng chủ động dùng Trang phục AI
            </span>
            <input
              type="checkbox"
              checked={settings.privacyAllowAiUpload}
              onChange={(e) => update({ privacyAllowAiUpload: e.target.checked })}
              className="h-4 w-4 accent-[#009E8F]"
            />
          </label>

          <div className="flex flex-wrap items-center justify-between gap-2 border-t border-[#DAE9E7] pt-2.5 dark:border-[#1F393E]">
            <div className="flex items-center gap-1.5 text-xs">
              <HardDrive className="h-3.5 w-3.5 text-[#526C72]" aria-hidden="true" />
              <span>
                Đang lưu <strong>{storageInfo.projectCount}</strong> dự án (~{formatMb(storageInfo.usedBytes)}) trên thiết bị
              </span>
            </div>

            <button
              type="button"
              onClick={async () => {
                await onClearAllProjects();
                setStorageInfo({ usedBytes: 0, projectCount: 0 });
                setClearedMsg('Đã xóa toàn bộ ảnh và dự án cục bộ trong IndexedDB.');
              }}
              className="inline-flex min-h-[32px] sm:min-h-[36px] items-center gap-1.5 rounded-lg border border-[#DC3545]/40 px-2.5 text-xs font-semibold text-[#DC3545] hover:bg-[#DC3545]/10"
            >
              <Trash2 className="h-3.5 w-3.5" aria-hidden="true" />
              <span>Xóa dữ liệu cục bộ</span>
            </button>
          </div>

          {clearedMsg && <p className="text-xs text-[#009E8F]">{clearedMsg}</p>}
        </section>
      </div>
    </div>
  );
};
