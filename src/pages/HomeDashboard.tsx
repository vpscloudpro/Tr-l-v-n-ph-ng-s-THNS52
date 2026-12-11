import React, { useRef } from 'react';
import {
  Camera,
  ImagePlus,
  Layers,
  Maximize2,
  Printer,
  Scissors,
  Settings,
  Shirt,
  Sparkles,
  Trash2,
} from 'lucide-react';
import { PWAInstallButton } from '../components/PWAInstallButton';
import type { AppScreen, PhotoProject } from '../types/photobooth';

interface HomeDashboardProps {
  recentProjects: PhotoProject[];
  onStartCamera: () => void;
  onUploadFile: (file: File) => void;
  onOpenProject: (project: PhotoProject, screen: AppScreen) => void;
  onDeleteProject: (id: string) => void;
  onNavigate: (screen: AppScreen) => void;
  uploadError?: string | null;
  embedded?: boolean;
}

export const HomeDashboard: React.FC<HomeDashboardProps> = ({
  recentProjects,
  onStartCamera,
  onUploadFile,
  onOpenProject,
  onDeleteProject,
  onNavigate,
  uploadError,
  embedded = false,
}) => {
  const fileInputRef = useRef<HTMLInputElement>(null);

  const handleFileChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) {
      onUploadFile(file);
    }
    e.target.value = '';
  };

  const features: Array<{
    title: string;
    subtitle: string;
    icon: React.ComponentType<{ className?: string }>;
    action: () => void;
  }> = [
    {
      title: 'Chụp ảnh thẻ',
      subtitle: 'Khung căn mặt chuẩn tỷ lệ',
      icon: Camera,
      action: onStartCamera,
    },
    {
      title: 'Tách & đổi nền',
      subtitle: 'Trắng, xanh, đỏ, chỉnh mask',
      icon: Scissors,
      action: () =>
        recentProjects[0]
          ? onOpenProject(recentProjects[0], 'editor')
          : fileInputRef.current?.click(),
    },
    {
      title: 'Thay trang phục AI',
      subtitle: 'Sơ mi, vest khi kết nối API',
      icon: Shirt,
      action: () =>
        recentProjects[0]
          ? onOpenProject(recentProjects[0], 'editor')
          : fileInputRef.current?.click(),
    },
    {
      title: 'Tạo nhiều kích thước',
      subtitle: '2×3, 3×4, 4×6, 5×5, tùy chỉnh',
      icon: Maximize2,
      action: () =>
        recentProjects[0]
          ? onOpenProject(recentProjects[0], 'size')
          : fileInputRef.current?.click(),
    },
    {
      title: 'Ghép ảnh in',
      subtitle: 'Tự động căn lề A6, A5, A4',
      icon: Layers,
      action: () =>
        recentProjects[0]
          ? onOpenProject(recentProjects[0], 'layout')
          : onNavigate('photos'),
    },
    {
      title: 'In trực tiếp',
      subtitle: 'Xuất PDF & hộp thoại in trình duyệt',
      icon: Printer,
      action: () =>
        recentProjects[0]
          ? onOpenProject(recentProjects[0], 'export')
          : onNavigate('photos'),
    },
  ];

  return (
    <div className={`${embedded ? 'pb-6' : 'min-h-screen pb-16'} bg-[#F4FBFA] text-[#152B30] dark:bg-[#0A1619] dark:text-[#EBF7F5]`}>
      {/* Compact Header (hidden when embedded inside OfficeShell) */}
      {!embedded && (
        <header className="sticky top-0 z-30 border-b border-[#DAE9E7] bg-white/95 backdrop-blur-md dark:border-[#1F393E] dark:bg-[#112226]/95 pt-safe">
          <div className="mx-auto flex h-11 sm:h-12 max-w-6xl items-center justify-between gap-3 px-3">
            <div className="flex items-center gap-2 min-w-0">
              <div className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg bg-[#009E8F] text-white">
                <Camera className="h-4 w-4" aria-hidden="true" />
              </div>
              <span className="truncate text-sm font-bold tracking-tight text-[#152B30] sm:text-base dark:text-[#EBF7F5]">
                PhotoBooth THNS52
              </span>
            </div>

            <div className="flex items-center gap-1.5 shrink-0">
              <PWAInstallButton compact />
              <button
                type="button"
                onClick={() => onNavigate('settings')}
                aria-label="Mở cài đặt"
                className="flex h-8 w-8 sm:h-9 sm:w-9 items-center justify-center rounded-lg border border-[#DAE9E7] bg-white text-[#152B30] transition hover:bg-[#EBF5F3] dark:border-[#1F393E] dark:bg-[#172D32] dark:text-[#EBF7F5]"
              >
                <Settings className="h-4 w-4" aria-hidden="true" />
              </button>
            </div>
          </div>
        </header>
      )}

      <div className="mx-auto max-w-6xl space-y-3 px-2.5 pt-2.5 sm:space-y-4 sm:px-5 sm:pt-4 lg:space-y-6 lg:pt-5">
        {/* Compact Hero Section */}
        <section className="rounded-xl border border-[#DAE9E7] bg-white p-3 sm:rounded-2xl sm:p-5 dark:border-[#1F393E] dark:bg-[#112226]">
          <div className="grid gap-4 lg:grid-cols-[1.2fr_0.8fr] lg:items-center">
            <div>
              <h1 className="text-lg font-bold leading-snug tracking-tight text-[#152B30] sm:text-2xl dark:text-[#EBF7F5]">
                Ảnh thẻ chuẩn 300 DPI
              </h1>
              <p className="mt-1 hidden max-w-xl text-xs text-[#526C72] sm:block sm:text-sm dark:text-[#93B0B5]">
                Tách nền, thay trang phục, ghép khổ 3×4 / 4×6 lên giấy A6, A5, A4 và in trực tiếp.
              </p>

              {uploadError && (
                <div
                  role="alert"
                  className="mt-2 rounded-lg border border-[#DC3545]/40 bg-[#DC3545]/10 px-3 py-1.5 text-xs text-[#DC3545]"
                >
                  {uploadError}
                </div>
              )}

              <div className="mt-2.5 grid grid-cols-2 gap-2 sm:mt-4 sm:gap-2.5">
                <button
                  type="button"
                  onClick={onStartCamera}
                  className="flex min-h-[38px] items-center justify-center gap-1.5 rounded-lg bg-[#009E8F] px-3 py-1.5 text-xs font-semibold text-white shadow-sm transition hover:bg-[#008679] active:scale-[0.98] sm:min-h-[44px] sm:rounded-xl sm:text-sm"
                >
                  <Camera className="h-4 w-4 shrink-0" aria-hidden="true" />
                  <span className="whitespace-nowrap">Chụp ảnh</span>
                </button>

                <button
                  type="button"
                  onClick={() => fileInputRef.current?.click()}
                  className="flex min-h-[38px] items-center justify-center gap-1.5 rounded-lg border border-[#DAE9E7] bg-[#F4FBFA] px-3 py-1.5 text-xs font-semibold text-[#152B30] transition hover:bg-[#EBF5F3] active:scale-[0.98] sm:min-h-[44px] sm:rounded-xl sm:text-sm dark:border-[#1F393E] dark:bg-[#172D32] dark:text-[#EBF7F5] dark:hover:bg-[#1E3A40]"
                >
                  <ImagePlus className="h-4 w-4 shrink-0 text-[#009E8F]" aria-hidden="true" />
                  <span className="whitespace-nowrap">Chọn ảnh</span>
                </button>
              </div>

              <input
                ref={fileInputRef}
                type="file"
                accept="image/*"
                onChange={handleFileChange}
                className="hidden"
                aria-label="Chọn ảnh từ thư viện thiết bị"
              />
            </div>

            {/* Clean Visual Diagram of ID Photo -> A6 Print Sheet */}
            <div className="hidden sm:flex items-center justify-center rounded-xl bg-[#F4FBFA] p-4 dark:bg-[#0E1E22]">
              <div className="flex items-center gap-3.5">
                <div className="flex h-32 w-24 flex-col items-center justify-center rounded-xl border border-[#DAE9E7] bg-white p-2 shadow-sm dark:border-[#1F393E] dark:bg-[#112226]">
                  <div className="flex h-full w-full flex-col items-center justify-end rounded-lg bg-[#E6F4F2] pt-2.5 dark:bg-[#172D32]">
                    <div className="h-7 w-7 rounded-full bg-[#009E8F]" />
                    <div className="mt-1 h-7 w-12 rounded-t-2xl bg-[#00C6AC]" />
                  </div>
                  <span className="mt-1 font-mono-num text-[10px] font-medium whitespace-nowrap text-[#526C72] dark:text-[#93B0B5]">
                    3×4 cm · 300 DPI
                  </span>
                </div>
                <span className="text-base font-semibold text-[#009E8F]" aria-hidden="true">
                  →
                </span>
                <div className="grid h-36 w-24 grid-cols-3 gap-1 rounded-xl border border-[#DAE9E7] bg-white p-1.5 shadow-sm dark:border-[#1F393E] dark:bg-[#112226]">
                  {Array.from({ length: 9 }).map((_, idx) => (
                    <div
                      key={idx}
                      className="rounded-sm bg-[#009E8F]/15 border border-[#009E8F]/30"
                    />
                  ))}
                  <span className="col-span-3 text-center font-mono-num text-[10px] font-medium text-[#526C72] dark:text-[#93B0B5]">
                    Giấy A6 · 9 ảnh
                  </span>
                </div>
              </div>
            </div>
          </div>
        </section>

        {/* Feature Grid */}
        <section aria-labelledby="features-heading">
          <div className="flex items-baseline justify-between">
            <h2 id="features-heading" className="text-sm font-bold text-[#152B30] sm:text-base dark:text-[#EBF7F5]">
              Công cụ xử lý ảnh thẻ
            </h2>
            <span className="text-[11px] text-[#526C72] sm:text-xs dark:text-[#93B0B5]">
              Không cần đăng nhập
            </span>
          </div>

          <div className="mt-2 grid grid-cols-2 gap-2 sm:mt-2.5 sm:grid-cols-3 sm:gap-2.5 lg:grid-cols-6">
            {features.map((feat) => {
              const Icon = feat.icon;
              return (
                <button
                  key={feat.title}
                  type="button"
                  onClick={feat.action}
                  className="flex flex-col items-start justify-between rounded-xl border border-[#DAE9E7] bg-white p-2.5 text-left transition hover:border-[#009E8F] active:scale-[0.98] sm:p-3 dark:border-[#1F393E] dark:bg-[#112226] dark:hover:border-[#22D7BE]"
                >
                  <div className="flex h-7 w-7 items-center justify-center rounded-lg bg-[#EBF5F3] text-[#009E8F] sm:h-8 sm:w-8 dark:bg-[#172D32] dark:text-[#22D7BE]">
                    <Icon className="h-4 w-4" aria-hidden="true" />
                  </div>
                  <div className="mt-1.5 sm:mt-2">
                    <div className="text-xs font-semibold leading-tight text-[#152B30] sm:text-[13px] dark:text-[#EBF7F5]">
                      {feat.title}
                    </div>
                    <div className="mt-0.5 line-clamp-2 text-[11px] leading-tight text-[#526C72] dark:text-[#93B0B5]">
                      {feat.subtitle}
                    </div>
                  </div>
                </button>
              );
            })}
          </div>
        </section>

        {/* Recent Projects */}
        <section aria-labelledby="recent-heading">
          <div className="flex items-center justify-between">
            <h2 id="recent-heading" className="text-sm font-bold text-[#152B30] sm:text-base dark:text-[#EBF7F5]">
              Dự án gần đây trên thiết bị
            </h2>
            {recentProjects.length > 0 && (
              <button
                type="button"
                onClick={() => onNavigate('photos')}
                className="min-h-[32px] px-2 text-xs font-semibold text-[#009E8F] hover:underline sm:text-sm dark:text-[#22D7BE]"
              >
                Xem tất cả
              </button>
            )}
          </div>

          {recentProjects.length === 0 ? (
            <div className="mt-2 flex flex-col items-center justify-center rounded-xl border border-dashed border-[#DAE9E7] bg-white px-4 py-5 text-center sm:py-7 dark:border-[#1F393E] dark:bg-[#112226]">
              <div className="flex h-9 w-9 items-center justify-center rounded-xl bg-[#EBF5F3] text-[#009E8F] dark:bg-[#172D32] dark:text-[#22D7BE]">
                <Sparkles className="h-4 w-4" aria-hidden="true" />
              </div>
              <h3 className="mt-2 text-sm font-semibold text-[#152B30] dark:text-[#EBF7F5]">
                Chưa có ảnh thẻ nào được lưu
              </h3>
              <p className="mt-0.5 max-w-sm text-xs text-[#526C72] dark:text-[#93B0B5]">
                Chụp chân dung mới hoặc chọn ảnh có sẵn từ thư viện để bắt đầu chỉnh sửa và ghép khổ in.
              </p>
            </div>
          ) : (
            <div className="mt-2 grid grid-cols-1 gap-2 sm:grid-cols-2 sm:gap-2.5 lg:grid-cols-3">
              {recentProjects.slice(0, 6).map((project) => (
                <article
                  key={project.id}
                  className="flex items-center gap-2.5 rounded-xl border border-[#DAE9E7] bg-white p-2 sm:p-2.5 dark:border-[#1F393E] dark:bg-[#112226]"
                >
                  <img
                    src={project.thumbnailDataUrl || project.sourceImage.dataUrl}
                    alt={project.name}
                    referrerPolicy="no-referrer"
                    className="h-14 w-11 shrink-0 rounded-lg border border-[#DAE9E7] object-cover sm:h-16 sm:w-13 dark:border-[#1F393E]"
                  />
                  <div className="min-w-0 flex-1">
                    <h3 className="truncate text-xs font-semibold text-[#152B30] sm:text-sm dark:text-[#EBF7F5]">
                      {project.name}
                    </h3>
                    <p className="mt-0.5 truncate text-[11px] text-[#526C72] dark:text-[#93B0B5]">
                      {project.photoSize.name} · Giấy {project.printLayout.paperId} ·{' '}
                      {new Date(project.updatedAt).toLocaleDateString('vi-VN')}
                    </p>
                    <div className="mt-1.5 flex items-center gap-1.5">
                      <button
                        type="button"
                        onClick={() => onOpenProject(project, 'editor')}
                        className="min-h-[30px] rounded-lg bg-[#009E8F] px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-[#008679] sm:min-h-[32px] sm:text-xs whitespace-nowrap"
                      >
                        Sửa tiếp
                      </button>
                      <button
                        type="button"
                        onClick={() => onOpenProject(project, 'layout')}
                        className="min-h-[30px] rounded-lg border border-[#DAE9E7] px-2.5 py-1 text-[11px] font-medium text-[#152B30] hover:bg-[#F4FBFA] sm:min-h-[32px] sm:text-xs dark:border-[#1F393E] dark:text-[#EBF7F5] dark:hover:bg-[#172D32] whitespace-nowrap"
                      >
                        In lại
                      </button>
                      <button
                        type="button"
                        onClick={() => onDeleteProject(project.id)}
                        aria-label={`Xóa ${project.name}`}
                        className="ml-auto flex h-7 w-7 sm:h-8 sm:w-8 items-center justify-center rounded-lg text-[#526C72] hover:bg-[#DC3545]/10 hover:text-[#DC3545]"
                      >
                        <Trash2 className="h-3.5 w-3.5" aria-hidden="true" />
                      </button>
                    </div>
                  </div>
                </article>
              ))}
            </div>
          )}
        </section>
      </div>
    </div>
  );
};
