import React, { useState } from 'react';
import { Download, Share, X } from 'lucide-react';
import { usePWAInstall } from '../hooks/usePWAInstall';

interface PWAInstallButtonProps {
  compact?: boolean;
}

export const PWAInstallButton: React.FC<PWAInstallButtonProps> = ({ compact = false }) => {
  const { isInstallable, isInstalled, isIOS, install } = usePWAInstall();
  const [showIOSGuide, setShowIOSGuide] = useState(false);

  if (isInstalled) return null;

  if (isInstallable) {
    return (
      <button
        type="button"
        onClick={install}
        className="inline-flex min-h-[34px] items-center justify-center gap-1.5 rounded-lg bg-[#009E8F] px-3 py-1.5 text-xs font-semibold text-white transition hover:bg-[#008679] active:scale-[0.98] whitespace-nowrap shrink-0 sm:min-h-[38px] sm:rounded-xl sm:px-3.5 sm:text-sm"
      >
        <Download className="h-3.5 w-3.5 sm:h-4 sm:w-4" aria-hidden="true" />
        <span>{compact ? 'Cài App' : 'Cài đặt ứng dụng (PWA)'}</span>
      </button>
    );
  }

  if (isIOS) {
    return (
      <>
        <button
          type="button"
          onClick={() => setShowIOSGuide(true)}
          className="inline-flex min-h-[34px] items-center justify-center gap-1.5 rounded-lg border border-[#DAE9E7] bg-white px-3 py-1.5 text-xs font-medium text-[#152B30] transition hover:bg-[#EBF5F3] dark:border-[#1F393E] dark:bg-[#112226] dark:text-[#EBF7F5] dark:hover:bg-[#172D32] whitespace-nowrap shrink-0 sm:min-h-[38px] sm:rounded-xl sm:px-3.5 sm:text-sm"
        >
          <Share className="h-3.5 w-3.5 text-[#009E8F] sm:h-4 sm:w-4" aria-hidden="true" />
          <span>{compact ? 'Cài iOS' : 'Thêm vào Màn hình chính'}</span>
        </button>

        {showIOSGuide && (
          <div
            className="fixed inset-0 z-50 flex items-end sm:items-center justify-center bg-black/50 p-3 sm:p-4 backdrop-blur-sm"
            role="dialog"
            aria-modal="true"
            aria-labelledby="ios-install-title"
          >
            <div className="w-full max-w-sm rounded-xl border border-[#DAE9E7] bg-white p-3.5 shadow-xl sm:rounded-2xl sm:p-5 dark:border-[#1F393E] dark:bg-[#112226]">
              <div className="flex items-center justify-between gap-2.5">
                <h3 id="ios-install-title" className="text-sm font-semibold text-[#152B30] sm:text-base dark:text-[#EBF7F5]">
                  Cài PhotoBooth THNS52 trên iPhone
                </h3>
                <button
                  type="button"
                  onClick={() => setShowIOSGuide(false)}
                  aria-label="Đóng hướng dẫn cài đặt"
                  className="flex h-8 w-8 items-center justify-center rounded-lg text-[#526C72] hover:bg-[#EBF5F3] sm:h-9 sm:w-9 dark:text-[#93B0B5] dark:hover:bg-[#172D32]"
                >
                  <X className="h-4 w-4 sm:h-5 sm:w-5" />
                </button>
              </div>
              <ol className="mt-2.5 space-y-1.5 text-xs text-[#526C72] sm:text-sm dark:text-[#93B0B5]">
                <li>1. Nhấn nút <strong>Chia sẻ (Share)</strong> ở thanh công cụ Safari.</li>
                <li>2. Cuộn xuống và chọn <strong>Thêm vào MH chính (Add to Home Screen)</strong>.</li>
                <li>3. Nhấn <strong>Thêm</strong> để mở ứng dụng toàn màn hình và dùng ngoại tuyến.</li>
              </ol>
              <button
                type="button"
                onClick={() => setShowIOSGuide(false)}
                className="mt-3.5 min-h-[36px] w-full rounded-lg bg-[#009E8F] py-2 text-xs font-semibold text-white hover:bg-[#008679] sm:min-h-[40px] sm:rounded-xl sm:text-sm"
              >
                Đã hiểu
              </button>
            </div>
          </div>
        )}
      </>
    );
  }

  return null;
};
