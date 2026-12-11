import React, { useState } from 'react';
import {
  Award,
  Camera,
  ChevronRight,
  FileSpreadsheet,
  FileText,
  Image as ImageIcon,
  Mail,
  Printer,
  Receipt,
  ScanLine,
  Trash2,
} from 'lucide-react';
import type {
  CertificateDesignRecord,
  InvitationDesignRecord,
  OfficeModuleId,
  PdfToolTab,
  SavedDocumentDraft,
  SavedScanBatch,
  VoucherRecord,
} from '../types/office';
import type { PhotoProject } from '../types/photobooth';
import { formatVnd } from '../lib/office/vietnameseMoney';

export type RecentItemKind =
  | 'voucher'
  | 'document'
  | 'scan'
  | 'invitation'
  | 'certificate'
  | 'photo';

interface OfficeHomeScreenProps {
  onOpenModule: (module: OfficeModuleId, options?: { pdfTab?: PdfToolTab }) => void;
  savedVouchers: VoucherRecord[];
  savedDocuments: SavedDocumentDraft[];
  savedScans: SavedScanBatch[];
  savedInvitations: InvitationDesignRecord[];
  savedCertificates: CertificateDesignRecord[];
  photoProjects: PhotoProject[];
  onDeleteRecentItem?: (kind: RecentItemKind, rawId: string) => void | Promise<void>;
  onClearAllRecentItems?: () => void | Promise<void>;
}

export const OfficeHomeScreen: React.FC<OfficeHomeScreenProps> = ({
  onOpenModule,
  savedVouchers,
  savedDocuments,
  savedScans,
  savedInvitations,
  savedCertificates,
  photoProjects,
  onDeleteRecentItem,
  onClearAllRecentItems,
}) => {
  const [confirmClearAll, setConfirmClearAll] = useState<boolean>(false);
  const [isClearingAll, setIsClearingAll] = useState<boolean>(false);
  const [deletingKey, setDeletingKey] = useState<string | null>(null);
  const modules: Array<{
    id: OfficeModuleId;
    title: string;
    subtitle: string;
    tintClass: string;
    icon: React.ComponentType<{ className?: string }>;
  }> = [
    {
      id: 'pdf',
      title: 'Xử lý PDF',
      subtitle: 'Xem, tách, nén, đổi Word/Excel',
      tintClass: 'bg-[#E6F5F3] text-[#008C7E] dark:bg-[#133034] dark:text-[#22D7BE]',
      icon: FileText,
    },
    {
      id: 'scan',
      title: 'Scan tài liệu',
      subtitle: 'Chụp, OCR nhận diện chữ, xuất PDF/Word',
      tintClass: 'bg-[#E8F1FD] text-[#2563EB] dark:bg-[#152842] dark:text-[#60A5FA]',
      icon: ScanLine,
    },
    {
      id: 'documents',
      title: 'Tài liệu & Mẫu',
      subtitle: 'NĐ 30, mở & sửa Word/Excel',
      tintClass: 'bg-[#EEF6EA] text-[#15803D] dark:bg-[#152E20] dark:text-[#4ADE80]',
      icon: FileSpreadsheet,
    },
    {
      id: 'invoices',
      title: 'Hoá đơn & Thu Chi',
      subtitle: 'Hoá đơn, Phiếu thu, Phiếu chi',
      tintClass: 'bg-[#FEF3E6] text-[#C2410C] dark:bg-[#332215] dark:text-[#FB923C]',
      icon: Receipt,
    },
    {
      id: 'invitations',
      title: 'Thiệp Mời',
      subtitle: 'A6/A5/A4, 2 mặt, mẫu, kéo thả & in',
      tintClass: 'bg-[#FEF4E6] text-[#B45309] dark:bg-[#332412] dark:text-[#FBBF24]',
      icon: Mail,
    },
    {
      id: 'certificates',
      title: 'Giấy khen',
      subtitle: 'A5/A4/A3, phôi chuẩn, kéo thả & in',
      tintClass: 'bg-[#FDEEE9] text-[#B91C1C] dark:bg-[#361A1A] dark:text-[#F87171]',
      icon: Award,
    },
    {
      id: 'images',
      title: 'Nén & Đổi ảnh',
      subtitle: 'Giảm dung lượng, JPG/PNG/WEBP',
      tintClass: 'bg-[#F3ECFD] text-[#7C3AED] dark:bg-[#271C3B] dark:text-[#A78BFA]',
      icon: ImageIcon,
    },
    {
      id: 'photo-print',
      title: 'In Ảnh',
      subtitle: '4×6, 5×7, 6×9, 10×15, 13×18 · Tự dàn trang',
      tintClass: 'bg-[#E6F4F1] text-[#008C7E] dark:bg-[#133034] dark:text-[#22D7BE]',
      icon: Printer,
    },
    {
      id: 'photobooth',
      title: 'PhotoBooth',
      subtitle: 'Chụp, tách nền, in ảnh thẻ',
      tintClass: 'bg-[#FDECF0] text-[#BE123C] dark:bg-[#351822] dark:text-[#FB7185]',
      icon: Camera,
    },
  ];

  const quickActions: Array<{
    label: string;
    action: () => void;
  }> = [
    { label: 'In Ảnh hàng loạt', action: () => onOpenModule('photo-print') },
    { label: 'Thiết kế Giấy khen', action: () => onOpenModule('certificates') },
    { label: 'Thiết kế Thiệp Mời', action: () => onOpenModule('invitations') },
    { label: 'Scan & OCR văn bản', action: () => onOpenModule('scan') },
    { label: 'Mở & sửa Word / Excel', action: () => onOpenModule('documents') },
    { label: 'PDF → Word / Excel', action: () => onOpenModule('pdf', { pdfTab: 'convert' }) },
    { label: 'Nén file PDF', action: () => onOpenModule('pdf', { pdfTab: 'compress' }) },
    { label: 'Tách / Ghép PDF', action: () => onOpenModule('pdf', { pdfTab: 'split-merge' }) },
    { label: 'Sửa chữ PDF', action: () => onOpenModule('pdf', { pdfTab: 'edit' }) },
    { label: 'Lập Phiếu thu/chi', action: () => onOpenModule('invoices') },
    { label: 'Chụp ảnh thẻ', action: () => onOpenModule('photobooth') },
  ];

  const recentItems: Array<{
    id: string;
    rawId: string;
    kind: RecentItemKind;
    title: string;
    meta: string;
    date: string;
    updatedAt: number;
    target: OfficeModuleId;
  }> = [
    ...savedVouchers.slice(0, 3).map((v) => ({
      id: `v-${v.id}`,
      rawId: v.id,
      kind: 'voucher' as RecentItemKind,
      title: `${v.code} · ${v.counterpartyName}`,
      meta:
        v.type === 'invoice'
          ? `Hoá đơn · ${v.items.length} dòng`
          : `${v.type === 'receipt' ? 'Phiếu thu' : 'Phiếu chi'} · ${formatVnd(v.directAmount)}`,
      date: new Date(v.updatedAt).toLocaleDateString('vi-VN'),
      updatedAt: v.updatedAt,
      target: 'invoices' as OfficeModuleId,
    })),
    ...savedDocuments.slice(0, 2).map((d) => ({
      id: `d-${d.id}`,
      rawId: d.id,
      kind: 'document' as RecentItemKind,
      title: d.title,
      meta: `Tài liệu · ${d.docNumber}`,
      date: new Date(d.updatedAt).toLocaleDateString('vi-VN'),
      updatedAt: d.updatedAt,
      target: 'documents' as OfficeModuleId,
    })),
    ...savedScans.slice(0, 2).map((s) => ({
      id: `s-${s.id}`,
      rawId: s.id,
      kind: 'scan' as RecentItemKind,
      title: s.title,
      meta: `Scan · ${s.pageCount} trang`,
      date: new Date(s.updatedAt).toLocaleDateString('vi-VN'),
      updatedAt: s.updatedAt,
      target: 'scan' as OfficeModuleId,
    })),
    ...savedInvitations.slice(0, 3).map((inv) => ({
      id: `inv-${inv.id}`,
      rawId: inv.id,
      kind: 'invitation' as RecentItemKind,
      title: inv.title,
      meta: `Thiệp Mời · ${inv.paperSize} · ${inv.sideMode === 'double' ? '2 mặt' : '1 mặt'}`,
      date: new Date(inv.updatedAt).toLocaleDateString('vi-VN'),
      updatedAt: inv.updatedAt,
      target: 'invitations' as OfficeModuleId,
    })),
    ...savedCertificates.slice(0, 3).map((cert) => ({
      id: `cert-${cert.id}`,
      rawId: cert.id,
      kind: 'certificate' as RecentItemKind,
      title: cert.title,
      meta: `Giấy khen · ${cert.paperSize} · ${cert.orientation === 'landscape' ? 'Ngang' : 'Dọc'}`,
      date: new Date(cert.updatedAt).toLocaleDateString('vi-VN'),
      updatedAt: cert.updatedAt,
      target: 'certificates' as OfficeModuleId,
    })),
    ...photoProjects.slice(0, 2).map((p) => ({
      id: `p-${p.id}`,
      rawId: p.id,
      kind: 'photo' as RecentItemKind,
      title: p.name,
      meta: `PhotoBooth · ${p.photoSize.name}`,
      date: new Date(p.updatedAt).toLocaleDateString('vi-VN'),
      updatedAt: p.updatedAt,
      target: 'photobooth' as OfficeModuleId,
    })),
  ].sort((a, b) => b.updatedAt - a.updatedAt);

  const totalSavedCount =
    savedVouchers.length +
    savedDocuments.length +
    savedScans.length +
    savedInvitations.length +
    savedCertificates.length +
    photoProjects.length;

  const handleDeleteOne = async (itemId: string, kind: RecentItemKind, rawId: string) => {
    if (!onDeleteRecentItem) return;
    setDeletingKey(itemId);
    try {
      await onDeleteRecentItem(kind, rawId);
    } finally {
      setDeletingKey(null);
    }
  };

  const handleConfirmClearAll = async () => {
    if (!onClearAllRecentItems) return;
    setIsClearingAll(true);
    try {
      await onClearAllRecentItems();
      setConfirmClearAll(false);
    } finally {
      setIsClearingAll(false);
    }
  };

  return (
    <div className="mx-auto max-w-6xl space-y-3 px-2.5 py-2.5 sm:space-y-4 sm:px-5 sm:py-4 lg:space-y-6 lg:px-8 lg:py-6">
      {/* Compact Header Intro — Zero wall of text */}
      <section className="flex flex-col gap-1.5 sm:flex-row sm:items-end sm:justify-between">
        <div>
          <h1 className="text-lg font-bold tracking-tight text-[#152B30] sm:text-2xl lg:text-3xl dark:text-[#EBF7F5]">
            Trợ lý văn phòng số
          </h1>
          <p className="mt-0.5 text-[11px] text-[#526C72] sm:text-xs dark:text-[#93B0B5]">
            PDF · Scan · Tài liệu · Hoá đơn · Thiệp Mời · Giấy khen · Ảnh · PhotoBooth
          </p>
        </div>

        {/* Compact numeric summary strip */}
        <div className="flex items-center gap-2.5 text-[11px] text-[#526C72] sm:gap-3.5 sm:text-xs dark:text-[#93B0B5]">
          <span>
            <strong className="font-mono-num text-[#152B30] dark:text-[#EBF7F5]">
              {savedVouchers.length}
            </strong>{' '}
            chứng từ
          </span>
          <span aria-hidden="true">·</span>
          <span>
            <strong className="font-mono-num text-[#152B30] dark:text-[#EBF7F5]">
              {savedDocuments.length +
                savedScans.length +
                savedInvitations.length +
                savedCertificates.length}
            </strong>{' '}
            tài liệu & ấn phẩm
          </span>
          <span aria-hidden="true">·</span>
          <span>
            <strong className="font-mono-num text-[#152B30] dark:text-[#EBF7F5]">
              {photoProjects.length}
            </strong>{' '}
            ảnh thẻ
          </span>
        </div>
      </section>

      {/* Primary Tool Launcher Grid */}
      <section aria-label="Danh mục công cụ chính">
        <div className="grid grid-cols-2 gap-2 sm:grid-cols-3 lg:grid-cols-4 sm:gap-3 lg:gap-4">
          {modules.map((mod) => {
            const Icon = mod.icon;
            return (
              <button
                key={mod.id}
                type="button"
                onClick={() => onOpenModule(mod.id)}
                className="group flex flex-col items-start justify-between rounded-xl border border-[#DCE7E6] bg-white p-2.5 text-left transition-all hover:border-[#009E8F] active:scale-[0.98] sm:rounded-2xl sm:p-4 dark:border-[#1E353A] dark:bg-[#101F23] dark:hover:border-[#22D7BE]"
              >
                <div className="flex w-full items-center justify-between">
                  <div
                    className={`flex h-8 w-8 items-center justify-center rounded-lg sm:h-10 sm:w-10 sm:rounded-xl ${mod.tintClass}`}
                  >
                    <Icon className="h-4 w-4 sm:h-5 sm:w-5" aria-hidden="true" />
                  </div>
                  <ChevronRight
                    className="h-3.5 w-3.5 text-[#94AEB2] transition-transform group-hover:translate-x-0.5 group-hover:text-[#009E8F] sm:h-4 sm:w-4"
                    aria-hidden="true"
                  />
                </div>
                <div className="mt-2 sm:mt-3">
                  <div className="text-[13px] font-bold leading-snug text-[#152B30] sm:text-sm dark:text-[#EBF7F5]">
                    {mod.title}
                  </div>
                  <div className="mt-0.5 line-clamp-2 text-[11px] leading-tight text-[#526C72] sm:text-xs dark:text-[#93B0B5]">
                    {mod.subtitle}
                  </div>
                </div>
              </button>
            );
          })}
        </div>
      </section>

      {/* Single-Row Horizontal Touch Shortcuts */}
      <section aria-labelledby="quick-actions-heading" className="space-y-1.5 sm:space-y-2">
        <h2
          id="quick-actions-heading"
          className="text-xs font-bold text-[#152B30] sm:text-sm dark:text-[#EBF7F5]"
        >
          Mở nhanh
        </h2>
        <div className="flex items-center gap-1.5 overflow-x-auto pb-0.5 sm:gap-2">
          {quickActions.map((item) => (
            <button
              key={item.label}
              type="button"
              onClick={item.action}
              className="min-h-[32px] rounded-lg border border-[#DCE7E6] bg-white px-2.5 text-[11px] font-semibold text-[#152B30] transition-colors hover:border-[#009E8F] hover:text-[#009E8F] active:scale-[0.98] whitespace-nowrap shrink-0 sm:min-h-[36px] sm:rounded-xl sm:px-3 sm:text-xs dark:border-[#1E353A] dark:bg-[#101F23] dark:text-[#EBF7F5] dark:hover:border-[#22D7BE]"
            >
              {item.label}
            </button>
          ))}
        </div>
      </section>

      {/* Recent Saved Activity (Mobile tap-list rows, clean & compact) */}
      <section aria-labelledby="recent-office-heading" className="space-y-1.5 sm:space-y-2">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div className="flex items-baseline gap-2">
            <h2
              id="recent-office-heading"
              className="text-xs font-bold text-[#152B30] sm:text-sm dark:text-[#EBF7F5]"
            >
              Gần đây trên thiết bị
            </h2>
            <span
              data-testid="recent-items-count"
              className="font-mono-num text-[11px] text-[#526C72] sm:text-xs dark:text-[#93B0B5]"
            >
              {totalSavedCount} mục
            </span>
          </div>

          {totalSavedCount > 0 && onClearAllRecentItems && (
            <div className="flex items-center gap-1.5">
              {confirmClearAll ? (
                <>
                  <span className="text-[11px] font-medium text-[#B91C1C] dark:text-[#F87171] whitespace-nowrap">
                    Xoá tất cả?
                  </span>
                  <button
                    type="button"
                    data-testid="recent-clear-all-confirm-btn"
                    disabled={isClearingAll}
                    onClick={handleConfirmClearAll}
                    className="inline-flex min-h-[28px] items-center gap-1 rounded-lg bg-[#DC3545] px-2.5 text-[11px] font-semibold text-white transition-colors hover:bg-[#B91C1C] disabled:opacity-50 whitespace-nowrap"
                  >
                    <span>{isClearingAll ? 'Đang xoá...' : 'Xác nhận'}</span>
                  </button>
                  <button
                    type="button"
                    data-testid="recent-clear-all-cancel-btn"
                    disabled={isClearingAll}
                    onClick={() => setConfirmClearAll(false)}
                    className="inline-flex min-h-[28px] items-center rounded-lg border border-[#DCE7E6] bg-white px-2 text-[11px] font-semibold text-[#526C72] transition-colors hover:border-[#009E8F] hover:text-[#152B30] whitespace-nowrap dark:border-[#1E353A] dark:bg-[#101F23] dark:text-[#93B0B5]"
                  >
                    Huỷ
                  </button>
                </>
              ) : (
                <button
                  type="button"
                  data-testid="recent-clear-all-btn"
                  onClick={() => setConfirmClearAll(true)}
                  className="inline-flex min-h-[28px] items-center gap-1 rounded-lg border border-[#DCE7E6] bg-white px-2.5 text-[11px] font-semibold text-[#DC3545] transition-colors hover:border-[#DC3545]/50 hover:bg-[#DC3545]/5 whitespace-nowrap dark:border-[#1E353A] dark:bg-[#101F23] dark:text-[#F87171] dark:hover:border-[#F87171]/40"
                >
                  <Trash2 className="h-3.5 w-3.5 shrink-0" aria-hidden="true" />
                  <span>Làm sạch toàn bộ</span>
                </button>
              )}
            </div>
          )}
        </div>

        {recentItems.length === 0 ? (
          <div
            data-testid="recent-items-empty"
            className="rounded-xl border border-dashed border-[#DCE7E6] bg-white px-3 py-4 text-center text-xs text-[#526C72] sm:rounded-2xl sm:py-5 dark:border-[#1E353A] dark:bg-[#101F23] dark:text-[#93B0B5]"
          >
            Chứng từ, văn bản, bản scan và ảnh thẻ đã lưu sẽ hiện tại đây.
          </div>
        ) : (
          <div
            data-testid="recent-items-list"
            className="divide-y divide-[#E6EFEF] overflow-hidden rounded-xl border border-[#DCE7E6] bg-white sm:rounded-2xl dark:divide-[#1B3136] dark:border-[#1E353A] dark:bg-[#101F23]"
          >
            {recentItems.map((item) => (
              <div
                key={item.id}
                data-testid={`recent-item-row-${item.id}`}
                className="flex min-h-[46px] w-full items-center gap-1 pr-2 transition-colors hover:bg-[#F5F8F8] sm:min-h-[52px] sm:pr-3 dark:hover:bg-[#15282D]"
              >
                <button
                  type="button"
                  onClick={() => onOpenModule(item.target)}
                  className="flex min-w-0 flex-1 items-center justify-between gap-2 px-3 py-2 text-left active:bg-[#EBF5F3] sm:px-4 sm:py-2.5"
                >
                  <div className="min-w-0 flex-1">
                    <div className="truncate text-xs font-semibold text-[#152B30] sm:text-sm dark:text-[#EBF7F5]">
                      {item.title}
                    </div>
                    <div className="mt-0.5 truncate text-[11px] text-[#526C72] sm:text-xs dark:text-[#93B0B5]">
                      {item.meta}
                    </div>
                  </div>
                  <div className="flex items-center gap-1.5 shrink-0">
                    <span className="font-mono-num text-[11px] text-[#526C72] sm:text-xs dark:text-[#86A5AB]">
                      {item.date}
                    </span>
                    <ChevronRight className="h-3.5 w-3.5 text-[#94AEB2] sm:h-4 sm:w-4" aria-hidden="true" />
                  </div>
                </button>

                {onDeleteRecentItem && (
                  <button
                    type="button"
                    data-testid={`delete-recent-${item.id}`}
                    disabled={deletingKey === item.id}
                    onClick={() => handleDeleteOne(item.id, item.kind, item.rawId)}
                    title={`Xoá "${item.title}"`}
                    aria-label={`Xoá ${item.title}`}
                    className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg text-[#86A5AB] transition-colors hover:bg-[#DC3545]/10 hover:text-[#DC3545] disabled:opacity-40 dark:hover:text-[#F87171]"
                  >
                    <Trash2 className="h-3.5 w-3.5" aria-hidden="true" />
                  </button>
                )}
              </div>
            ))}
          </div>
        )}
      </section>
    </div>
  );
};
