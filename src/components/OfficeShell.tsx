import React, { useState } from 'react';
import {
  Award,
  Camera,
  ChevronLeft,
  FileSpreadsheet,
  FileText,
  Home,
  Image as ImageIcon,
  LayoutGrid,
  Mail,
  Moon,
  PanelLeftClose,
  PanelLeftOpen,
  Printer,
  Receipt,
  ScanLine,
  Settings,
  Sun,
  X,
} from 'lucide-react';
import { PWAInstallButton } from './PWAInstallButton';
import type { OfficeModuleId } from '../types/office';
import type { ThemeMode } from '../types/photobooth';

const SIDEBAR_COLLAPSED_STORAGE_KEY = 'office_thns52_sidebar_collapsed';

function readInitialSidebarCollapsed(): boolean {
  try {
    return window.localStorage.getItem(SIDEBAR_COLLAPSED_STORAGE_KEY) === '1';
  } catch {
    return false;
  }
}

export interface OfficeNavItem {
  id: OfficeModuleId;
  label: string;
  shortLabel: string;
  group: 'overview' | 'office' | 'photo' | 'system';
  icon: React.ComponentType<{ className?: string }>;
}

export const OFFICE_NAV_ITEMS: OfficeNavItem[] = [
  { id: 'home', label: 'Trang chủ', shortLabel: 'Trang chủ', group: 'overview', icon: Home },
  { id: 'pdf', label: 'PDF Studio', shortLabel: 'PDF', group: 'office', icon: FileText },
  { id: 'scan', label: 'Scan tài liệu', shortLabel: 'Scan', group: 'office', icon: ScanLine },
  { id: 'documents', label: 'Tài liệu & Mẫu', shortLabel: 'Tài liệu', group: 'office', icon: FileSpreadsheet },
  { id: 'invoices', label: 'Hoá đơn & Thu Chi', shortLabel: 'Hoá đơn', group: 'office', icon: Receipt },
  { id: 'invitations', label: 'Thiệp Mời', shortLabel: 'Thiệp mời', group: 'office', icon: Mail },
  { id: 'certificates', label: 'Giấy khen', shortLabel: 'Giấy khen', group: 'office', icon: Award },
  { id: 'images', label: 'Nén & Đổi ảnh', shortLabel: 'Ảnh', group: 'office', icon: ImageIcon },
  { id: 'photo-print', label: 'In Ảnh', shortLabel: 'In Ảnh', group: 'office', icon: Printer },
  { id: 'photobooth', label: 'PhotoBooth', shortLabel: 'PhotoBooth', group: 'photo', icon: Camera },
  { id: 'settings', label: 'Cài đặt', shortLabel: 'Cài đặt', group: 'system', icon: Settings },
];

interface OfficeShellProps {
  activeModule: OfficeModuleId;
  onSelectModule: (module: OfficeModuleId) => void;
  theme: ThemeMode;
  onToggleTheme: () => void;
  hideShellChrome?: boolean;
  children: React.ReactNode;
}

export const OfficeShell: React.FC<OfficeShellProps> = ({
  activeModule,
  onSelectModule,
  theme,
  onToggleTheme,
  hideShellChrome = false,
  children,
}) => {
  const [mobileSheetOpen, setMobileSheetOpen] = useState(false);
  const [sidebarCollapsed, setSidebarCollapsed] = useState<boolean>(readInitialSidebarCollapsed);

  const toggleSidebarCollapsed = () => {
    setSidebarCollapsed((prev) => {
      const next = !prev;
      try {
        window.localStorage.setItem(SIDEBAR_COLLAPSED_STORAGE_KEY, next ? '1' : '0');
      } catch {
        // Ignore storage quota or private mode errors
      }
      return next;
    });
  };

  const currentItem =
    OFFICE_NAV_ITEMS.find((item) => item.id === activeModule) ?? OFFICE_NAV_ITEMS[0];

  const handleNavClick = (id: OfficeModuleId) => {
    onSelectModule(id);
    setMobileSheetOpen(false);
  };

  const overviewGroup = OFFICE_NAV_ITEMS.filter((i) => i.group === 'overview');
  const officeGroup = OFFICE_NAV_ITEMS.filter((i) => i.group === 'office');
  const photoGroup = OFFICE_NAV_ITEMS.filter((i) => i.group === 'photo');
  const settingsItem = OFFICE_NAV_ITEMS.find((i) => i.id === 'settings')!;
  const mobileQuickIds: OfficeModuleId[] = ['home', 'pdf', 'scan', 'invoices', 'photobooth'];
  const mobileQuickItems = mobileQuickIds
    .map((id) => OFFICE_NAV_ITEMS.find((item) => item.id === id))
    .filter((item): item is OfficeNavItem => Boolean(item));

  const renderDesktopNavButton = (item: OfficeNavItem) => {
    const Icon = item.icon;
    const active = activeModule === item.id;
    return (
      <button
        key={item.id}
        type="button"
        onClick={() => handleNavClick(item.id)}
        aria-current={active ? 'page' : undefined}
        aria-label={sidebarCollapsed ? item.label : undefined}
        title={sidebarCollapsed ? item.label : undefined}
        className={`flex min-h-[38px] w-full items-center rounded-lg py-1.5 text-[13px] font-medium transition-colors whitespace-nowrap ${
          sidebarCollapsed ? 'justify-center px-0' : 'gap-2.5 px-2.5'
        } ${
          active
            ? 'bg-[#009E8F] text-white shadow-xs'
            : 'text-[#314A50] hover:bg-[#EBF5F3] hover:text-[#152B30] dark:text-[#B9D0D4] dark:hover:bg-[#172D32] dark:hover:text-[#EBF7F5]'
        }`}
      >
        <Icon className="h-4 w-4 shrink-0" aria-hidden="true" />
        {!sidebarCollapsed && <span className="truncate">{item.label}</span>}
      </button>
    );
  };

  return (
    <div
      className={
        hideShellChrome
          ? 'min-h-screen'
          : 'flex min-h-screen bg-[#F5F8F8] text-[#152B30] dark:bg-[#0A1417] dark:text-[#EBF7F5]'
      }
    >
      {/* Desktop Sidebar */}
      {!hideShellChrome && (
        <aside
          id="office-desktop-sidebar"
          aria-label="Menu chức năng Office THNS52"
          data-collapsed={sidebarCollapsed ? 'true' : 'false'}
          className={`hidden lg:flex lg:shrink-0 lg:flex-col lg:border-r lg:border-[#DCE7E6] lg:bg-white dark:lg:border-[#1E353A] dark:lg:bg-[#101F23] lg:sticky lg:top-0 lg:h-screen lg:overflow-x-hidden lg:transition-[width] lg:duration-200 lg:ease-out ${
            sidebarCollapsed ? 'lg:w-[68px]' : 'lg:w-60'
          }`}
        >
        <div
          className={`flex h-14 items-center border-b border-[#DCE7E6] dark:border-[#1E353A] ${
            sidebarCollapsed ? 'justify-center px-2' : 'justify-between gap-2 px-4'
          }`}
        >
          {!sidebarCollapsed && (
            <button
              type="button"
              onClick={() => handleNavClick('home')}
              className="truncate text-base font-bold tracking-tight text-[#152B30] whitespace-nowrap dark:text-[#EBF7F5]"
            >
              Office THNS52
            </button>
          )}
          <button
            type="button"
            data-testid="sidebar-collapse-toggle"
            onClick={toggleSidebarCollapsed}
            aria-expanded={!sidebarCollapsed}
            aria-controls="office-desktop-sidebar"
            aria-label={sidebarCollapsed ? 'Mở rộng menu trái' : 'Thu gọn menu trái'}
            title={sidebarCollapsed ? 'Mở rộng menu trái' : 'Thu gọn menu trái'}
            className="flex h-9 w-9 shrink-0 items-center justify-center rounded-xl text-[#526C72] transition-colors hover:bg-[#EBF5F3] hover:text-[#152B30] focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-[#009E8F] dark:text-[#93B0B5] dark:hover:bg-[#172D32] dark:hover:text-[#EBF7F5]"
          >
            {sidebarCollapsed ? (
              <PanelLeftOpen className="h-[18px] w-[18px]" aria-hidden="true" />
            ) : (
              <PanelLeftClose className="h-[18px] w-[18px]" aria-hidden="true" />
            )}
          </button>
        </div>

        <div className="flex flex-1 flex-col justify-between overflow-y-auto overflow-x-hidden py-4">
          <div className={sidebarCollapsed ? 'space-y-3 px-2.5' : 'space-y-5 px-3'}>
            <div className="space-y-1">
              {overviewGroup.map(renderDesktopNavButton)}
            </div>

            <div className={sidebarCollapsed ? 'border-t border-[#DCE7E6] pt-3 dark:border-[#1E353A]' : ''}>
              {!sidebarCollapsed && (
                <p className="px-3 pb-1.5 text-[11px] font-semibold text-[#526C72] dark:text-[#86A5AB]">
                  Văn phòng
                </p>
              )}
              <div className="space-y-1">
                {officeGroup.map(renderDesktopNavButton)}
              </div>
            </div>

            <div
              className={`border-t border-[#DCE7E6] dark:border-[#1E353A] ${
                sidebarCollapsed ? 'pt-3' : 'pt-4'
              }`}
            >
              {!sidebarCollapsed && (
                <p className="px-3 pb-1.5 text-[11px] font-semibold text-[#526C72] dark:text-[#86A5AB]">
                  Ảnh thẻ
                </p>
              )}
              <div className="space-y-1">
                {photoGroup.map(renderDesktopNavButton)}
              </div>
            </div>
          </div>

          <div
            className={`border-t border-[#DCE7E6] pt-3 dark:border-[#1E353A] ${
              sidebarCollapsed ? 'px-2.5' : 'px-3'
            }`}
          >
            {renderDesktopNavButton(settingsItem)}
          </div>
        </div>
        </aside>
      )}

      {/* Mobile Native Bottom Sheet Menu */}
      {!hideShellChrome && mobileSheetOpen && (
        <div
          className="fixed inset-0 z-50 lg:hidden"
          role="dialog"
          aria-modal="true"
          aria-label="Tất cả công cụ Office THNS52"
        >
          <div
            className="fixed inset-0 bg-black/45 backdrop-blur-[2px]"
            onClick={() => setMobileSheetOpen(false)}
            aria-hidden="true"
          />
          <div className="fixed bottom-0 left-0 right-0 max-h-[82vh] overflow-y-auto rounded-t-2xl bg-white px-3 pb-4 pt-2.5 shadow-2xl dark:bg-[#101F23] pb-safe">
            <div className="mx-auto mb-2 h-1 w-9 rounded-full bg-[#CBDAD9] dark:bg-[#2A474E]" />
            <div className="mb-2.5 flex items-center justify-between">
              <span className="text-sm font-bold text-[#152B30] dark:text-[#EBF7F5]">
                Tất cả công cụ
              </span>
              <button
                type="button"
                onClick={() => setMobileSheetOpen(false)}
                aria-label="Đóng menu"
                className="flex h-8 w-8 items-center justify-center rounded-lg text-[#526C72] hover:bg-[#EBF5F3] dark:text-[#93B0B5] dark:hover:bg-[#172D32]"
              >
                <X className="h-4 w-4" aria-hidden="true" />
              </button>
            </div>

            <div className="grid grid-cols-2 gap-2">
              {OFFICE_NAV_ITEMS.map((item) => {
                const Icon = item.icon;
                const active = activeModule === item.id;
                return (
                  <button
                    key={item.id}
                    type="button"
                    onClick={() => handleNavClick(item.id)}
                    className={`flex min-h-[42px] items-center gap-2 rounded-xl border px-2.5 text-left text-xs font-semibold transition-colors active:scale-[0.98] ${
                      active
                        ? 'border-[#009E8F] bg-[#009E8F] text-white'
                        : 'border-[#DCE7E6] bg-[#F5F8F8] text-[#152B30] dark:border-[#1E353A] dark:bg-[#14272C] dark:text-[#EBF7F5]'
                    }`}
                  >
                    <Icon className="h-4 w-4 shrink-0" aria-hidden="true" />
                    <span className="truncate">{item.label}</span>
                  </button>
                );
              })}
            </div>
          </div>
        </div>
      )}

      {/* Main Column */}
      <div className={hideShellChrome ? 'min-h-screen w-full' : 'flex min-w-0 flex-1 flex-col'}>
        {/* Compact Top Bar (44px mobile, 52px desktop) */}
        {!hideShellChrome && (
          <header className="sticky top-0 z-30 flex h-11 items-center justify-between gap-2 border-b border-[#DCE7E6] bg-white/95 px-2.5 backdrop-blur-md sm:h-12 sm:px-5 lg:h-13 lg:px-6 dark:border-[#1E353A] dark:bg-[#101F23]/95 pt-safe">
          {/* Left: Back arrow on mobile sub-pages OR Brand/Breadcrumb */}
          <div className="flex min-w-0 items-center gap-1.5">
            {activeModule !== 'home' && (
              <button
                type="button"
                onClick={() => handleNavClick('home')}
                aria-label="Quay về trang chủ"
                className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg text-[#152B30] hover:bg-[#EBF5F3] lg:hidden dark:text-[#EBF7F5] dark:hover:bg-[#172D32]"
              >
                <ChevronLeft className="h-4 w-4" aria-hidden="true" />
              </button>
            )}

            <div className="flex min-w-0 items-center gap-1.5 text-sm">
              <span className="truncate text-[15px] font-bold tracking-tight text-[#152B30] lg:hidden dark:text-[#EBF7F5]">
                {activeModule === 'home' ? 'Office THNS52' : currentItem.label}
              </span>
              <span className="hidden text-[#526C72] lg:inline whitespace-nowrap dark:text-[#86A5AB]">
                {currentItem.group === 'photo'
                  ? 'Ảnh thẻ'
                  : currentItem.group === 'office'
                    ? 'Văn phòng'
                    : currentItem.group === 'system'
                      ? 'Hệ thống'
                      : 'Tổng quan'}
              </span>
              <span className="hidden text-[#94AEB2] lg:inline" aria-hidden="true">
                /
              </span>
              <span className="hidden truncate font-semibold text-[#152B30] lg:inline dark:text-[#EBF7F5]">
                {currentItem.label}
              </span>
            </div>
          </div>

          {/* Center desktop quick links */}
          <nav
            aria-label="Truy cập nhanh"
            className="hidden xl:flex items-center gap-6 text-sm font-medium text-[#526C72] dark:text-[#93B0B5]"
          >
            {(
              [
                ['pdf', 'PDF'],
                ['scan', 'Scan'],
                ['documents', 'Tài liệu'],
                ['invoices', 'Hoá đơn'],
                ['photobooth', 'PhotoBooth'],
              ] as Array<[OfficeModuleId, string]>
            ).map(([id, label]) => (
              <button
                key={id}
                type="button"
                onClick={() => handleNavClick(id)}
                className={`py-1 transition-colors whitespace-nowrap shrink-0 ${
                  activeModule === id
                    ? 'font-semibold text-[#009E8F] underline decoration-2 underline-offset-8 dark:text-[#22D7BE]'
                    : 'hover:text-[#152B30] dark:hover:text-[#EBF7F5]'
                }`}
              >
                {label}
              </button>
            ))}
          </nav>

          {/* Right actions */}
          <div className="flex items-center gap-1 shrink-0">
            <PWAInstallButton compact />
            <button
              type="button"
              onClick={onToggleTheme}
              aria-label={theme === 'dark' ? 'Giao diện sáng' : 'Giao diện tối'}
              className="flex h-8 w-8 items-center justify-center rounded-lg text-[#152B30] transition-colors hover:bg-[#EBF5F3] sm:h-9 sm:w-9 dark:text-[#EBF7F5] dark:hover:bg-[#172D32]"
            >
              {theme === 'dark' ? (
                <Sun className="h-4 w-4" aria-hidden="true" />
              ) : (
                <Moon className="h-4 w-4" aria-hidden="true" />
              )}
            </button>
            <button
              type="button"
              onClick={() => setMobileSheetOpen(true)}
              aria-label="Mở tất cả công cụ"
              className="flex h-8 w-8 items-center justify-center rounded-lg border border-[#DCE7E6] text-[#152B30] hover:bg-[#EBF5F3] lg:hidden dark:border-[#1E353A] dark:text-[#EBF7F5] dark:hover:bg-[#172D32]"
            >
              <LayoutGrid className="h-4 w-4" aria-hidden="true" />
            </button>
          </div>
          </header>
        )}

        {/* Main Content */}
        <main className={hideShellChrome ? 'min-h-screen' : 'flex-1 pb-16 lg:pb-6'}>{children}</main>

        {/* Compact Mobile Bottom Tab Bar (48px height; 44+48=92px = 10.9% of 844px) */}
        {!hideShellChrome && (
          <nav
            aria-label="Điều hướng nhanh di động"
            className="fixed bottom-0 left-0 right-0 z-30 border-t border-[#DCE7E6] bg-white/95 backdrop-blur-md lg:hidden dark:border-[#1E353A] dark:bg-[#101F23]/95 pb-safe"
          >
          <div className="grid h-12 grid-cols-5 items-center px-1">
            {mobileQuickItems.map((item) => {
              const Icon = item.icon;
              const active = activeModule === item.id;
              return (
                <button
                  key={item.id}
                  type="button"
                  onClick={() => handleNavClick(item.id)}
                  aria-current={active ? 'page' : undefined}
                  className={`flex min-h-[40px] flex-col items-center justify-center gap-0.5 rounded-lg px-1 transition-colors whitespace-nowrap ${
                    active
                      ? 'text-[#009E8F] dark:text-[#22D7BE]'
                      : 'text-[#526C72] hover:text-[#152B30] dark:text-[#93B0B5] dark:hover:text-[#EBF7F5]'
                  }`}
                >
                  <Icon className="h-[18px] w-[18px]" aria-hidden="true" />
                  <span className={`text-[10px] leading-none ${active ? 'font-bold' : 'font-medium'}`}>
                    {item.shortLabel}
                  </span>
                </button>
              );
            })}
          </div>
          </nav>
        )}
      </div>
    </div>
  );
};
