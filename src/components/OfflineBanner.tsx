import React from 'react';
import { WifiOff } from 'lucide-react';
import { useOnlineStatus } from '../hooks/useOnlineStatus';

export const OfflineBanner: React.FC = () => {
  const isOnline = useOnlineStatus();
  if (isOnline) return null;

  return (
    <div
      role="status"
      aria-live="polite"
      className="no-print border-b border-amber-300/60 bg-amber-50 px-4 py-2 text-xs font-medium text-amber-900 dark:border-amber-700/60 dark:bg-amber-950/60 dark:text-amber-200"
    >
      <div className="mx-auto flex max-w-6xl items-center gap-2">
        <WifiOff className="h-3.5 w-3.5 shrink-0" aria-hidden="true" />
        <span>
          Đang ngoại tuyến · Chụp, chỉnh sửa, ghép giấy và xuất PDF vẫn hoạt động bình thường; riêng Trang phục AI cần kết nối mạng.
        </span>
      </div>
    </div>
  );
};
