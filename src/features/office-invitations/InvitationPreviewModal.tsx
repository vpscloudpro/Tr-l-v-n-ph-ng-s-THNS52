import React, { useEffect } from 'react';
import { Download, FileDown, Printer, X } from 'lucide-react';
import type { PrintableCardDesign } from '../../types/office';
import {
  getInvitationPaperDimensions,
  type InvitationBackgroundPreset,
} from '../../lib/office/invitationEngine';
import { InvitationCanvasEditor } from './InvitationCanvasEditor';

interface InvitationPreviewModalProps {
  design: PrintableCardDesign;
  assetMap?: Record<string, string>;
  backgroundPresets?: InvitationBackgroundPreset[];
  entityLabel?: string;
  isExporting: boolean;
  onClose: () => void;
  onPrint: () => void;
  onExportPdf: () => void;
  onExportPng: () => void;
}

export const InvitationPreviewModal: React.FC<InvitationPreviewModalProps> = ({
  design,
  assetMap,
  backgroundPresets,
  entityLabel = 'thiệp mời',
  isExporting,
  onClose,
  onPrint,
  onExportPdf,
  onExportPng,
}) => {
  const dims = getInvitationPaperDimensions(design.paperSize, design.orientation);

  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [onClose]);

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-label={`Xem trước ${entityLabel}`}
      data-testid="invitation-preview-modal"
      className="fixed inset-0 z-50 flex flex-col bg-[#0B1518]/90 backdrop-blur-xs"
    >
      {/* Top Preview Action Bar */}
      <div className="flex flex-wrap items-center justify-between gap-2 border-b border-white/10 bg-[#101F23] px-3 py-2 text-white sm:px-5">
        <div className="min-w-0">
          <div className="truncate text-sm font-bold">{design.title}</div>
          <div className="font-mono-num text-[11px] text-[#93B0B5]">
            {dims.label} · {design.sideMode === 'double' ? '2 mặt' : '1 mặt'}
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-1.5">
          <button
            type="button"
            disabled={isExporting}
            onClick={onExportPng}
            className="inline-flex min-h-[34px] items-center gap-1.5 rounded-lg border border-white/15 bg-white/10 px-2.5 text-xs font-semibold text-white hover:bg-white/15 disabled:opacity-50 whitespace-nowrap"
          >
            <Download className="h-3.5 w-3.5" aria-hidden="true" />
            <span>Tải PNG</span>
          </button>
          <button
            type="button"
            disabled={isExporting}
            onClick={onExportPdf}
            className="inline-flex min-h-[34px] items-center gap-1.5 rounded-lg border border-white/15 bg-white/10 px-2.5 text-xs font-semibold text-white hover:bg-white/15 disabled:opacity-50 whitespace-nowrap"
          >
            <FileDown className="h-3.5 w-3.5" aria-hidden="true" />
            <span>Tải PDF</span>
          </button>
          <button
            type="button"
            disabled={isExporting}
            onClick={onPrint}
            className="inline-flex min-h-[34px] items-center gap-1.5 rounded-lg bg-[#009E8F] px-3 text-xs font-semibold text-white hover:bg-[#008679] disabled:opacity-50 whitespace-nowrap"
          >
            <Printer className="h-3.5 w-3.5" aria-hidden="true" />
            <span>In trực tiếp</span>
          </button>
          <button
            type="button"
            onClick={onClose}
            aria-label="Đóng xem trước"
            className="flex h-8 w-8 items-center justify-center rounded-lg border border-white/15 text-white hover:bg-white/15"
          >
            <X className="h-4 w-4" aria-hidden="true" />
          </button>
        </div>
      </div>

      {/* Preview Cards Area */}
      <div className="flex-1 overflow-y-auto px-3 py-5 sm:px-6 sm:py-8">
        <div
          className={`mx-auto grid items-start gap-6 ${
            design.orientation === 'landscape' ? 'max-w-6xl' : 'max-w-5xl'
          } ${design.sideMode === 'double' ? 'grid-cols-1 md:grid-cols-2' : 'grid-cols-1'}`}
        >
          <div className="space-y-2 text-center">
            <div className="text-xs font-semibold text-[#CBE2DF]">
              {design.sideMode === 'double' ? 'Mặt trước (Mặt 1)' : 'Bản xem trước chuẩn khổ in'}
            </div>
            <InvitationCanvasEditor
              side={design.front}
              paperSize={design.paperSize}
              orientation={design.orientation}
              assetMap={assetMap}
              backgroundPresets={backgroundPresets}
              subjectLabel={entityLabel}
              readOnly
              maxWidthPx={
                design.orientation === 'landscape'
                  ? design.sideMode === 'double'
                    ? 560
                    : 760
                  : design.sideMode === 'double'
                    ? 440
                    : 520
              }
            />
          </div>

          {design.sideMode === 'double' && (
            <div className="space-y-2 text-center">
              <div className="text-xs font-semibold text-[#CBE2DF]">Mặt sau (Mặt 2)</div>
              <InvitationCanvasEditor
                side={design.back}
                paperSize={design.paperSize}
                orientation={design.orientation}
                assetMap={assetMap}
                backgroundPresets={backgroundPresets}
                subjectLabel={entityLabel}
                readOnly
                maxWidthPx={design.orientation === 'landscape' ? 560 : 440}
              />
            </div>
          )}
        </div>
      </div>
    </div>
  );
};
