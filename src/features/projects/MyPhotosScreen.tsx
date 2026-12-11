import React, { useState } from 'react';
import {
  Copy,
  Edit3,
  FolderHeart,
  Printer,
  Share2,
  Trash2,
} from 'lucide-react';
import type { AppScreen, PhotoProject } from '../../types/photobooth';

interface MyPhotosScreenProps {
  projects: PhotoProject[];
  onOpenProject: (project: PhotoProject, screen: AppScreen) => void;
  onRenameProject: (id: string, newName: string) => void;
  onDuplicateProject: (project: PhotoProject) => void;
  onDeleteProject: (id: string) => void;
  onClearAll: () => void;
  onStartNew: () => void;
}

export const MyPhotosScreen: React.FC<MyPhotosScreenProps> = ({
  projects,
  onOpenProject,
  onRenameProject,
  onDuplicateProject,
  onDeleteProject,
  onClearAll,
  onStartNew,
}) => {
  const [renamingId, setRenamingId] = useState<string | null>(null);
  const [renameValue, setRenameValue] = useState('');
  const [confirmClearAll, setConfirmClearAll] = useState(false);

  const startRename = (project: PhotoProject) => {
    setRenamingId(project.id);
    setRenameValue(project.name);
  };

  const submitRename = (id: string) => {
    if (renameValue.trim()) {
      onRenameProject(id, renameValue.trim());
    }
    setRenamingId(null);
  };

  return (
    <div className="min-h-screen bg-[#F4FBFA] pb-12 text-[#152B30] dark:bg-[#0A1619] dark:text-[#EBF7F5]">
      <header className="sticky top-0 z-30 border-b border-[#DAE9E7] bg-white/95 backdrop-blur-md dark:border-[#1F393E] dark:bg-[#112226]/95 pt-safe">
        <div className="mx-auto flex h-11 sm:h-12 max-w-6xl items-center justify-between px-3 sm:px-4">
          <h1 className="text-sm sm:text-base font-bold">Ảnh của tôi ({projects.length})</h1>
          {projects.length > 0 && (
            <button
              type="button"
              onClick={() => setConfirmClearAll(true)}
              className="min-h-[32px] rounded-lg px-2.5 text-xs font-semibold text-[#DC3545] hover:bg-[#DC3545]/10"
            >
              Xóa tất cả
            </button>
          )}
        </div>
      </header>

      <div className="mx-auto max-w-6xl p-2.5 sm:p-5">
        {confirmClearAll && (
          <div
            role="alertdialog"
            aria-labelledby="clear-all-title"
            className="mb-3 rounded-xl border border-[#DC3545]/40 bg-white p-3 dark:bg-[#112226]"
          >
            <h2 id="clear-all-title" className="text-xs sm:text-sm font-bold text-[#DC3545]">
              Xóa toàn bộ ảnh thẻ đã lưu trên thiết bị?
            </h2>
            <p className="mt-1 text-xs text-[#526C72] dark:text-[#93B0B5]">
              Thao tác này không thể hoàn tác. Dữ liệu chỉ lưu cục bộ trong IndexedDB trên máy của bạn.
            </p>
            <div className="mt-2.5 flex gap-2">
              <button
                type="button"
                onClick={() => {
                  onClearAll();
                  setConfirmClearAll(false);
                }}
                className="min-h-[34px] rounded-lg bg-[#DC3545] px-3 text-xs font-semibold text-white"
              >
                Xác nhận xóa hết
              </button>
              <button
                type="button"
                onClick={() => setConfirmClearAll(false)}
                className="min-h-[34px] rounded-lg border border-[#DAE9E7] px-3 text-xs font-medium dark:border-[#1F393E]"
              >
                Hủy
              </button>
            </div>
          </div>
        )}

        {projects.length === 0 ? (
          <div className="flex flex-col items-center justify-center rounded-2xl border border-dashed border-[#DAE9E7] bg-white px-4 py-7 sm:py-10 text-center dark:border-[#1F393E] dark:bg-[#112226]">
            <div className="flex h-10 w-10 items-center justify-center rounded-xl bg-[#EBF5F3] text-[#009E8F] dark:bg-[#172D32] dark:text-[#22D7BE]">
              <FolderHeart className="h-5 w-5" aria-hidden="true" />
            </div>
            <h2 className="mt-2.5 text-sm sm:text-base font-bold">Chưa có ảnh thẻ nào</h2>
            <p className="mt-1 max-w-sm text-xs text-[#526C72] dark:text-[#93B0B5]">
              Mọi ảnh bạn chụp, chỉnh sửa và ghép khổ sẽ tự động lưu riêng tư tại đây để sửa hoặc in lại bất kỳ lúc nào.
            </p>
            <button
              type="button"
              onClick={onStartNew}
              className="mt-3.5 min-h-[38px] rounded-xl bg-[#009E8F] px-4 text-xs sm:text-sm font-semibold text-white hover:bg-[#008679]"
            >
              Chụp hoặc chọn ảnh mới
            </button>
          </div>
        ) : (
          <div className="grid grid-cols-1 gap-2.5 sm:grid-cols-2 sm:gap-3 lg:grid-cols-3">
            {projects.map((project) => (
              <article
                key={project.id}
                className="flex flex-col justify-between rounded-xl border border-[#DAE9E7] bg-white p-2.5 sm:p-3.5 dark:border-[#1F393E] dark:bg-[#112226]"
              >
                <div className="flex gap-2.5 sm:gap-3">
                  <button
                    type="button"
                    onClick={() => onOpenProject(project, 'editor')}
                    className="shrink-0 overflow-hidden rounded-lg border border-[#DAE9E7] dark:border-[#1F393E]"
                    aria-label={`Mở ${project.name}`}
                  >
                    <img
                      src={project.thumbnailDataUrl || project.sourceImage.dataUrl}
                      alt={project.name}
                      referrerPolicy="no-referrer"
                      className="h-18 w-14 sm:h-20 sm:w-16 object-cover"
                    />
                  </button>

                  <div className="min-w-0 flex-1">
                    {renamingId === project.id ? (
                      <form
                        onSubmit={(e) => {
                          e.preventDefault();
                          submitRename(project.id);
                        }}
                        className="flex gap-1.5"
                      >
                        <input
                          type="text"
                          value={renameValue}
                          onChange={(e) => setRenameValue(e.target.value)}
                          autoFocus
                          className="h-8 w-full rounded-lg border border-[#009E8F] px-2 text-xs dark:bg-[#0A1619]"
                        />
                        <button
                          type="submit"
                          className="min-h-[32px] rounded-lg bg-[#009E8F] px-2.5 text-xs font-semibold text-white"
                        >
                          Lưu
                        </button>
                      </form>
                    ) : (
                      <h2 className="truncate text-xs sm:text-sm font-bold">{project.name}</h2>
                    )}

                    <p className="mt-0.5 text-[11px] sm:text-xs text-[#526C72] dark:text-[#93B0B5]">
                      {project.photoSize.name} · Giấy {project.printLayout.paperId} ({project.printLayout.quantity} ảnh)
                    </p>
                    <p className="mt-0.5 text-[10px] sm:text-[11px] text-[#526C72] dark:text-[#93B0B5]">
                      Cập nhật: {new Date(project.updatedAt).toLocaleString('vi-VN')}
                    </p>
                  </div>
                </div>

                <div className="mt-2.5 flex flex-wrap items-center gap-1 border-t border-[#DAE9E7] pt-2 dark:border-[#1F393E]">
                  <button
                    type="button"
                    onClick={() => onOpenProject(project, 'editor')}
                    className="inline-flex min-h-[30px] sm:min-h-[34px] items-center gap-1 rounded-lg bg-[#009E8F] px-2.5 text-[11px] sm:text-xs font-semibold text-white hover:bg-[#008679]"
                  >
                    <Edit3 className="h-3 w-3" aria-hidden="true" />
                    <span>Sửa lại</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => onOpenProject(project, 'layout')}
                    className="inline-flex min-h-[30px] sm:min-h-[34px] items-center gap-1 rounded-lg border border-[#DAE9E7] px-2 text-[11px] sm:text-xs font-medium dark:border-[#1F393E]"
                  >
                    <Printer className="h-3 w-3" aria-hidden="true" />
                    <span>In lại</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => onOpenProject(project, 'export')}
                    className="inline-flex min-h-[30px] sm:min-h-[34px] items-center gap-1 rounded-lg border border-[#DAE9E7] px-2 text-[11px] sm:text-xs font-medium dark:border-[#1F393E]"
                  >
                    <Share2 className="h-3 w-3" aria-hidden="true" />
                    <span>Xuất</span>
                  </button>

                  <button
                    type="button"
                    onClick={() => startRename(project)}
                    aria-label={`Đổi tên ${project.name}`}
                    title="Đổi tên"
                    className="ml-auto flex h-7 w-7 sm:h-8 sm:w-8 items-center justify-center rounded-lg text-[#526C72] hover:bg-[#F4FBFA] dark:text-[#93B0B5] dark:hover:bg-[#172D32]"
                  >
                    <Edit3 className="h-3.5 w-3.5" aria-hidden="true" />
                  </button>
                  <button
                    type="button"
                    onClick={() => onDuplicateProject(project)}
                    aria-label={`Nhân bản ${project.name}`}
                    title="Nhân bản"
                    className="flex h-7 w-7 sm:h-8 sm:w-8 items-center justify-center rounded-lg text-[#526C72] hover:bg-[#F4FBFA] dark:text-[#93B0B5] dark:hover:bg-[#172D32]"
                  >
                    <Copy className="h-3.5 w-3.5" aria-hidden="true" />
                  </button>
                  <button
                    type="button"
                    onClick={() => onDeleteProject(project.id)}
                    aria-label={`Xóa ${project.name}`}
                    title="Xóa"
                    className="flex h-7 w-7 sm:h-8 sm:w-8 items-center justify-center rounded-lg text-[#526C72] hover:bg-[#DC3545]/10 hover:text-[#DC3545]"
                  >
                    <Trash2 className="h-3.5 w-3.5" aria-hidden="true" />
                  </button>
                </div>
              </article>
            ))}
          </div>
        )}
      </div>
    </div>
  );
};
