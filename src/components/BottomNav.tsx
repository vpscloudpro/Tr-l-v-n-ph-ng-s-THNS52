import React from 'react';
import { FolderHeart, Home, Printer, Settings } from 'lucide-react';
import type { AppScreen } from '../types/photobooth';

interface BottomNavProps {
  currentScreen: AppScreen;
  hasActiveProject: boolean;
  onNavigate: (screen: AppScreen) => void;
}

export const BottomNav: React.FC<BottomNavProps> = ({
  currentScreen,
  hasActiveProject,
  onNavigate,
}) => {
  const items: Array<{
    id: AppScreen;
    label: string;
    icon: React.ComponentType<{ className?: string }>;
    target: AppScreen;
  }> = [
    { id: 'home', label: 'Trang chủ', icon: Home, target: 'home' },
    { id: 'photos', label: 'Ảnh của tôi', icon: FolderHeart, target: 'photos' },
    {
      id: 'layout',
      label: 'Ghép & In',
      icon: Printer,
      target: hasActiveProject ? 'layout' : 'photos',
    },
    { id: 'settings', label: 'Cài đặt', icon: Settings, target: 'settings' },
  ];

  return (
    <nav
      aria-label="Điều hướng chính"
      className="no-print fixed bottom-0 left-0 right-0 z-40 border-t border-[#DAE9E7] bg-white/95 backdrop-blur-md dark:border-[#1F393E] dark:bg-[#112226]/95 pb-safe"
    >
      <div className="mx-auto grid h-12 max-w-2xl grid-cols-4 items-center px-1.5">
        {items.map((item) => {
          const Icon = item.icon;
          const active =
            currentScreen === item.id ||
            (item.id === 'layout' && (currentScreen === 'export' || currentScreen === 'calibration'));
          return (
            <button
              key={item.id}
              type="button"
              onClick={() => onNavigate(item.target)}
              aria-current={active ? 'page' : undefined}
              className={`flex min-h-[38px] flex-col items-center justify-center gap-0.5 rounded-lg px-1 transition-colors whitespace-nowrap ${
                active
                  ? 'text-[#009E8F] dark:text-[#22D7BE]'
                  : 'text-[#526C72] hover:text-[#152B30] dark:text-[#93B0B5] dark:hover:text-[#EBF7F5]'
              }`}
            >
              <Icon className="h-4 w-4" aria-hidden="true" />
              <span className={`text-[10px] leading-tight ${active ? 'font-semibold' : 'font-medium'}`}>
                {item.label}
              </span>
            </button>
          );
        })}
      </div>
    </nav>
  );
};
