import React from 'react';
import type { AppScreen } from '../types/photobooth';

interface WorkflowStepperProps {
  currentScreen: AppScreen;
  onSelectStep: (screen: AppScreen) => void;
}

const STEPS: Array<{ id: AppScreen; label: string; shortLabel: string }> = [
  { id: 'editor', label: '1. Chỉnh ảnh', shortLabel: '1. Chỉnh' },
  { id: 'size', label: '2. Kích thước', shortLabel: '2. Cỡ ảnh' },
  { id: 'layout', label: '3. Ghép giấy', shortLabel: '3. Ghép' },
  { id: 'export', label: '4. Xuất & In', shortLabel: '4. Xuất/In' },
];

export const WorkflowStepper: React.FC<WorkflowStepperProps> = ({
  currentScreen,
  onSelectStep,
}) => {
  const activeIdx = STEPS.findIndex((s) => s.id === currentScreen);

  return (
    <div
      role="navigation"
      aria-label="Tiến trình tạo ảnh thẻ"
      className="no-print border-b border-[#DAE9E7] bg-white px-2.5 py-1.5 dark:border-[#1F393E] dark:bg-[#112226]"
    >
      <div className="mx-auto grid max-w-4xl grid-cols-4 gap-1">
        {STEPS.map((step, idx) => {
          const isCurrent = step.id === currentScreen;
          const isPast = activeIdx > idx;
          return (
            <button
              key={step.id}
              type="button"
              onClick={() => onSelectStep(step.id)}
              aria-current={isCurrent ? 'step' : undefined}
              className={`min-h-[30px] sm:min-h-[34px] rounded-lg px-1.5 py-1 text-center text-[11px] sm:text-xs font-medium transition-colors whitespace-nowrap truncate ${
                isCurrent
                  ? 'bg-[#009E8F] text-white font-semibold'
                  : isPast
                    ? 'bg-[#EBF5F3] text-[#009E8F] dark:bg-[#172D32] dark:text-[#22D7BE]'
                    : 'text-[#526C72] hover:bg-[#F4FBFA] dark:text-[#93B0B5] dark:hover:bg-[#172D32]'
              }`}
            >
              <span className="sm:hidden">{step.shortLabel}</span>
              <span className="hidden sm:inline">{step.label}</span>
            </button>
          );
        })}
      </div>
    </div>
  );
};
