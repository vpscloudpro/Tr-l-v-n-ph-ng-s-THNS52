import React, { useRef, useState } from 'react';
import {
  AlignCenter,
  AlignLeft,
  AlignRight,
  ArrowDown,
  ArrowUp,
  Bold,
  Copy,
  Frame,
  ImagePlus,
  Italic,
  Layers,
  LayoutTemplate,
  Plus,
  Sliders,
  Trash2,
  Type,
  Underline,
  Upload,
} from 'lucide-react';
import type {
  BackgroundImageTransform,
  CertificateCategory,
  CertificateDesignRecord,
  InvitationElement,
  InvitationFontFamily,
  InvitationFrameId,
  InvitationOrientation,
  InvitationSideDesign,
} from '../../types/office';
import {
  CERTIFICATE_BACKGROUND_PRESETS,
  CERTIFICATE_CATEGORY_LABELS,
  CERTIFICATE_CLIPART_PRESETS,
  CERTIFICATE_TEMPLATES,
} from '../../lib/office/certificateEngine';
import {
  BACKGROUND_LAYER_ID,
  INVITATION_FRAME_PRESETS,
} from '../../lib/office/invitationEngine';
import { resolveBackgroundImageSrc } from '../../lib/office/invitationExport';
import { BackgroundTransformControls } from '../office-invitations/BackgroundTransformControls';
import { getCertificateAssetMap } from './certificateAssets';

export type CertificateInspectorTab = 'templates' | 'background' | 'insert' | 'element';

interface CertificateInspectorPanelProps {
  activeTab: CertificateInspectorTab;
  onChangeTab: (tab: CertificateInspectorTab) => void;
  orientation: InvitationOrientation;
  side: InvitationSideDesign;
  selectedElement: InvitationElement | null;
  isBgSelected?: boolean;
  savedCertificates: CertificateDesignRecord[];
  onApplyTemplate: (templateId: string) => void;
  onLoadSaved: (record: CertificateDesignRecord) => void;
  onDeleteSaved: (id: string) => void;
  onUpdateSide: (patch: Partial<InvitationSideDesign>, commit?: boolean) => void;
  onUploadBackground: (file: File) => void;
  onToggleSelectBg?: () => void;
  onUpdateBackgroundTransform?: (next: BackgroundImageTransform, commit?: boolean) => void;
  onResetBackgroundTransform?: () => void;
  onClearCustomBackground?: () => void;
  onAddText: (preset?: 'heading' | 'recipient' | 'body') => void;
  onUploadIllustration: (file: File) => void;
  onAddClipart: (src: string, label: string, width: number, height: number) => void;
  onSelectElement: (id: string | null) => void;
  onUpdateElement: (id: string, patch: Partial<InvitationElement>, commit?: boolean) => void;
  onReplaceImageElement: (id: string, file: File) => void;
  onDuplicateElement: (id: string) => void;
  onDeleteElement: (id: string) => void;
  onReorderElement: (id: string, direction: 'up' | 'down' | 'front' | 'back') => void;
}

const FONT_OPTIONS: Array<{ value: InvitationFontFamily; label: string }> = [
  { value: 'Playfair Display', label: 'Playfair Display (Vinh danh)' },
  { value: 'Tinos', label: 'Times / Tinos (Hành chính)' },
  { value: 'Be Vietnam Pro', label: 'Be Vietnam Pro (Hiện đại)' },
  { value: 'Dancing Script', label: 'Dancing Script (Thư pháp)' },
];

const COLOR_SWATCHES = [
  '#8C1D18',
  '#9E1B1E',
  '#1F2937',
  '#0F2647',
  '#124231',
  '#9B7428',
  '#3A2A22',
  '#FFFFFF',
  '#FFF6DC',
];

const FRAME_SWATCHES = ['#B88933', '#9E1B1E', '#0F2647', '#174E3B', '#C59A43', '#334155', '#FFFFFF'];

export const CertificateInspectorPanel: React.FC<CertificateInspectorPanelProps> = ({
  activeTab,
  onChangeTab,
  orientation,
  side,
  selectedElement,
  isBgSelected = false,
  savedCertificates,
  onApplyTemplate,
  onLoadSaved,
  onDeleteSaved,
  onUpdateSide,
  onUploadBackground,
  onToggleSelectBg,
  onUpdateBackgroundTransform,
  onResetBackgroundTransform,
  onClearCustomBackground,
  onAddText,
  onUploadIllustration,
  onAddClipart,
  onSelectElement,
  onUpdateElement,
  onReplaceImageElement,
  onDuplicateElement,
  onDeleteElement,
  onReorderElement,
}) => {
  const [categoryFilter, setCategoryFilter] = useState<'all' | CertificateCategory>('all');
  const bgUploadRef = useRef<HTMLInputElement>(null);
  const imgUploadRef = useRef<HTMLInputElement>(null);
  const replaceImgRef = useRef<HTMLInputElement>(null);
  const assetMap = getCertificateAssetMap(orientation);
  const activeBgSrc = resolveBackgroundImageSrc(side, assetMap);
  const isCustomBg = side.backgroundPresetId === 'custom' && Boolean(side.customBackgroundUrl);

  const filteredTemplates =
    categoryFilter === 'all'
      ? CERTIFICATE_TEMPLATES
      : CERTIFICATE_TEMPLATES.filter((t) => t.category === categoryFilter);

  const tabs: Array<{
    id: CertificateInspectorTab;
    label: string;
    icon: React.ComponentType<{ className?: string }>;
  }> = [
    { id: 'templates', label: 'Mẫu', icon: LayoutTemplate },
    { id: 'background', label: 'Nền', icon: Frame },
    { id: 'insert', label: 'Thêm', icon: Plus },
    { id: 'element', label: 'Chỉnh ô', icon: Sliders },
  ];

  return (
    <div className="flex flex-col overflow-hidden rounded-xl border border-[#DCE7E6] bg-white sm:rounded-2xl dark:border-[#1E353A] dark:bg-[#101F23]">
      {/* Hidden file inputs */}
      <input
        ref={bgUploadRef}
        data-testid="cert-bg-file-input"
        type="file"
        accept="image/*"
        className="hidden"
        onChange={(e) => {
          const f = e.target.files?.[0];
          if (f) onUploadBackground(f);
          e.target.value = '';
        }}
      />
      <input
        ref={imgUploadRef}
        type="file"
        accept="image/*"
        className="hidden"
        onChange={(e) => {
          const f = e.target.files?.[0];
          if (f) onUploadIllustration(f);
          e.target.value = '';
        }}
      />
      <input
        ref={replaceImgRef}
        type="file"
        accept="image/*"
        className="hidden"
        onChange={(e) => {
          const f = e.target.files?.[0];
          if (f && selectedElement && selectedElement.type === 'image') {
            onReplaceImageElement(selectedElement.id, f);
          }
          e.target.value = '';
        }}
      />

      {/* 4-Tab Segmented Switcher */}
      <div
        role="tablist"
        aria-label="Bảng công cụ thiết kế giấy khen"
        className="grid grid-cols-4 gap-1 border-b border-[#DCE7E6] bg-[#F6F9F9] p-1 dark:border-[#1E353A] dark:bg-[#0D1A1E]"
      >
        {tabs.map((tab) => {
          const Icon = tab.icon;
          const active = activeTab === tab.id;
          return (
            <button
              key={tab.id}
              type="button"
              role="tab"
              aria-selected={active}
              data-testid={`cert-inspector-tab-${tab.id}`}
              onClick={() => onChangeTab(tab.id)}
              className={`flex min-h-[32px] items-center justify-center gap-1 rounded-lg px-1.5 text-[11px] font-semibold transition-colors whitespace-nowrap ${
                active
                  ? 'bg-[#009E8F] text-white shadow-xs'
                  : 'text-[#526C72] hover:bg-white hover:text-[#152B30] dark:text-[#93B0B5] dark:hover:bg-[#14272C] dark:hover:text-[#EBF7F5]'
              }`}
            >
              <Icon className="h-3.5 w-3.5 shrink-0" aria-hidden="true" />
              <span className="truncate">{tab.label}</span>
            </button>
          );
        })}
      </div>

      {/* Tab Content */}
      <div className="max-h-[60vh] overflow-y-auto p-3 sm:max-h-[720px] sm:p-3.5 space-y-3">
        {/* TAB 1: TEMPLATES & SAVED */}
        {activeTab === 'templates' && (
          <>
            <div className="flex flex-wrap gap-1">
              {(
                [
                  ['all', 'Tất cả'],
                  ['co-quan', 'Cơ quan'],
                  ['giao-duc', 'Giáo dục'],
                  ['doanh-nghiep', 'Doanh nghiệp'],
                  ['doan-the', 'Đoàn thể'],
                ] as Array<['all' | CertificateCategory, string]>
              ).map(([cat, label]) => (
                <button
                  key={cat}
                  type="button"
                  onClick={() => setCategoryFilter(cat)}
                  className={`min-h-[28px] rounded-lg px-2 text-[11px] font-semibold transition-colors whitespace-nowrap ${
                    categoryFilter === cat
                      ? 'bg-[#E6F5F3] text-[#007E72] dark:bg-[#133034] dark:text-[#22D7BE]'
                      : 'bg-[#F5F8F8] text-[#526C72] hover:text-[#152B30] dark:bg-[#14272C] dark:text-[#93B0B5]'
                  }`}
                >
                  {label}
                </button>
              ))}
            </div>

            <div className="space-y-2">
              {filteredTemplates.map((tpl) => {
                const thumbOrientation = orientation;
                const frontPreview = tpl.buildFront(thumbOrientation);
                const thumbSrc = getCertificateAssetMap(thumbOrientation)[
                  frontPreview.backgroundPresetId
                ];
                return (
                  <button
                    key={tpl.id}
                    type="button"
                    data-testid={`cert-template-card-${tpl.id}`}
                    onClick={() => onApplyTemplate(tpl.id)}
                    className="group flex w-full items-center gap-2.5 rounded-xl border border-[#DCE7E6] bg-[#FAFDFD] p-2 text-left transition-colors hover:border-[#009E8F] active:scale-[0.99] dark:border-[#1E353A] dark:bg-[#13252A] dark:hover:border-[#22D7BE]"
                  >
                    <div
                      style={{
                        backgroundColor: frontPreview.backgroundColor,
                        backgroundImage: frontPreview.backgroundGradient,
                      }}
                      className={`relative shrink-0 overflow-hidden rounded border border-black/15 bg-white ${
                        thumbOrientation === 'landscape' ? 'h-10 w-14' : 'h-14 w-10'
                      }`}
                    >
                      {thumbSrc && (
                        <img
                          src={thumbSrc}
                          alt={tpl.name}
                          referrerPolicy="no-referrer"
                          className="h-full w-full object-contain"
                        />
                      )}
                    </div>
                    <div className="min-w-0 flex-1">
                      <div className="truncate text-xs font-bold text-[#152B30] group-hover:text-[#009E8F] dark:text-[#EBF7F5]">
                        {tpl.name}
                      </div>
                      <div className="mt-0.5 line-clamp-2 text-[11px] leading-snug text-[#526C72] dark:text-[#93B0B5]">
                        {tpl.summary}
                      </div>
                      <div className="mt-1 font-mono-num text-[10px] text-[#526C72] dark:text-[#86A5AB]">
                        {CERTIFICATE_CATEGORY_LABELS[tpl.category]} · {tpl.defaultPaperSize} ·{' '}
                        {tpl.defaultSideMode === 'double' ? '2 mặt' : '1 mặt'}
                      </div>
                    </div>
                  </button>
                );
              })}
            </div>

            {/* Saved Certificates */}
            <div className="border-t border-[#DCE7E6] pt-2.5 dark:border-[#1E353A]">
              <div className="mb-1.5 flex items-center justify-between text-xs font-bold text-[#152B30] dark:text-[#EBF7F5]">
                <span>Giấy khen đã lưu</span>
                <span className="font-mono-num text-[11px] font-medium text-[#526C72] dark:text-[#93B0B5]">
                  {savedCertificates.length}
                </span>
              </div>
              {savedCertificates.length === 0 ? (
                <p className="text-[11px] text-[#526C72] dark:text-[#93B0B5]">
                  Bấm nút Lưu ở thanh trên để giữ lại mẫu giấy khen đã chỉnh sửa.
                </p>
              ) : (
                <div className="space-y-1.5">
                  {savedCertificates.map((item) => (
                    <div
                      key={item.id}
                      className="flex items-center justify-between gap-2 rounded-lg border border-[#DCE7E6] bg-[#F8FBFB] px-2.5 py-1.5 dark:border-[#1E353A] dark:bg-[#13252A]"
                    >
                      <button
                        type="button"
                        onClick={() => onLoadSaved(item)}
                        className="min-w-0 flex-1 text-left"
                      >
                        <div className="truncate text-xs font-semibold text-[#152B30] hover:text-[#009E8F] dark:text-[#EBF7F5]">
                          {item.title}
                        </div>
                        <div className="font-mono-num text-[10px] text-[#526C72] dark:text-[#86A5AB]">
                          {item.paperSize} · {item.orientation === 'landscape' ? 'Ngang' : 'Dọc'} ·{' '}
                          {new Date(item.updatedAt).toLocaleDateString('vi-VN')}
                        </div>
                      </button>
                      <button
                        type="button"
                        onClick={() => onDeleteSaved(item.id)}
                        aria-label={`Xoá ${item.title}`}
                        className="flex h-7 w-7 shrink-0 items-center justify-center rounded-md text-[#DC3545] hover:bg-[#FDECEC] dark:hover:bg-[#35181C]"
                      >
                        <Trash2 className="h-3.5 w-3.5" aria-hidden="true" />
                      </button>
                    </div>
                  ))}
                </div>
              )}
            </div>
          </>
        )}

        {/* TAB 2: BACKGROUNDS & FRAMES */}
        {activeTab === 'background' && (
          <>
            <button
              type="button"
              data-testid="cert-upload-bg-btn"
              onClick={() => bgUploadRef.current?.click()}
              className="flex min-h-[36px] w-full items-center justify-center gap-1.5 rounded-lg border border-dashed border-[#009E8F] bg-[#EBF7F5] px-3 text-xs font-semibold text-[#007E72] hover:bg-[#DDF2EF] dark:bg-[#132C30] dark:text-[#22D7BE]"
            >
              <Upload className="h-3.5 w-3.5" aria-hidden="true" />
              <span>Tải phôi / ảnh nền từ máy</span>
            </button>

            {(isCustomBg || isBgSelected) &&
              onToggleSelectBg &&
              onUpdateBackgroundTransform &&
              onResetBackgroundTransform && (
                <BackgroundTransformControls
                  side={side}
                  bgSrc={activeBgSrc}
                  isBgSelected={isBgSelected}
                  label="phôi / nền"
                  onToggleSelectBg={onToggleSelectBg}
                  onUpdateTransform={onUpdateBackgroundTransform}
                  onResetTransform={onResetBackgroundTransform}
                  onUploadBackgroundClick={() => bgUploadRef.current?.click()}
                  onClearCustomBackground={onClearCustomBackground}
                />
              )}

            <div className="space-y-1.5">
              <div className="text-[11px] font-bold text-[#152B30] dark:text-[#EBF7F5]">
                Phôi giấy khen chuẩn in ấn (viền mảnh)
              </div>
              <div className="grid grid-cols-2 gap-2">
                {CERTIFICATE_BACKGROUND_PRESETS.filter((b) => b.category === 'artwork').map((bg) => {
                  const active = side.backgroundPresetId === bg.id;
                  const thumb = assetMap[bg.id];
                  return (
                    <button
                      key={bg.id}
                      type="button"
                      data-testid={`cert-bg-preset-${bg.id}`}
                      onClick={() => {
                        if (isBgSelected) onSelectElement(null);
                        onUpdateSide(
                          {
                            backgroundPresetId: bg.id,
                            backgroundColor: bg.backgroundColor,
                            backgroundGradient: undefined,
                            backgroundTransform: undefined,
                            overlayColor: bg.defaultOverlayColor ?? '#FFFFFF',
                            overlayOpacity: bg.defaultOverlayOpacity ?? 0,
                          },
                          true
                        );
                      }}
                      className={`overflow-hidden rounded-lg border text-left transition-all ${
                        active
                          ? 'border-[#009E8F] ring-2 ring-[#009E8F]/30'
                          : 'border-[#DCE7E6] hover:border-[#009E8F] dark:border-[#1E353A]'
                      }`}
                    >
                      <div className="flex h-20 w-full items-center justify-center overflow-hidden bg-[#EDF2F2] p-1.5 dark:bg-[#0D1A1E]">
                        {thumb && (
                          <img
                            src={thumb}
                            alt={bg.name}
                            referrerPolicy="no-referrer"
                            className="h-full w-full object-contain drop-shadow-xs"
                          />
                        )}
                      </div>
                      <div className="truncate bg-white px-2 py-1 text-[11px] font-semibold text-[#152B30] dark:bg-[#13252A] dark:text-[#EBF7F5]">
                        {bg.name}
                      </div>
                    </button>
                  );
                })}
              </div>
            </div>

            {/* Paper Colors */}
            <div className="space-y-1.5">
              <div className="text-[11px] font-bold text-[#152B30] dark:text-[#EBF7F5]">
                Màu giấy / Nền trơn
              </div>
              <div className="grid grid-cols-3 gap-1.5">
                {CERTIFICATE_BACKGROUND_PRESETS.filter((b) => b.category === 'paper').map((bg) => {
                  const active = side.backgroundPresetId === bg.id;
                  return (
                    <button
                      key={bg.id}
                      type="button"
                      onClick={() => {
                        if (isBgSelected) onSelectElement(null);
                        onUpdateSide(
                          {
                            backgroundPresetId: bg.id,
                            backgroundColor: bg.backgroundColor,
                            backgroundGradient: bg.backgroundGradient,
                            backgroundTransform: undefined,
                            overlayOpacity: 0,
                          },
                          true
                        );
                      }}
                      className={`flex items-center gap-1.5 rounded-lg border px-2 py-1.5 text-left text-[11px] font-medium ${
                        active
                          ? 'border-[#009E8F] bg-[#EBF7F5] text-[#007E72] dark:bg-[#133034] dark:text-[#22D7BE]'
                          : 'border-[#DCE7E6] text-[#152B30] dark:border-[#1E353A] dark:text-[#EBF7F5]'
                      }`}
                    >
                      <span
                        style={{
                          backgroundColor: bg.backgroundColor,
                          backgroundImage: bg.backgroundGradient,
                        }}
                        className="h-4 w-4 shrink-0 rounded border border-black/15"
                      />
                      <span className="truncate">{bg.name}</span>
                    </button>
                  );
                })}
                <label className="flex cursor-pointer items-center gap-1.5 rounded-lg border border-[#DCE7E6] px-2 py-1.5 text-[11px] font-medium text-[#152B30] dark:border-[#1E353A] dark:text-[#EBF7F5]">
                  <input
                    type="color"
                    value={side.backgroundColor}
                    onChange={(e) =>
                      onUpdateSide(
                        {
                          backgroundPresetId: 'bg-pure-white',
                          backgroundColor: e.target.value,
                          backgroundGradient: undefined,
                        },
                        true
                      )
                    }
                    className="h-4 w-4 cursor-pointer rounded border-none bg-transparent p-0"
                  />
                  <span className="truncate">Tự chọn</span>
                </label>
              </div>
            </div>

            {/* Background Opacity & Overlay */}
            <div className="grid grid-cols-2 gap-2.5 border-t border-[#DCE7E6] pt-2.5 dark:border-[#1E353A]">
              <label className="space-y-1 text-[11px] font-semibold text-[#526C72] dark:text-[#93B0B5]">
                <div className="flex justify-between">
                  <span>Độ rõ phôi</span>
                  <span className="font-mono-num">{Math.round(side.backgroundOpacity * 100)}%</span>
                </div>
                <input
                  type="range"
                  min={15}
                  max={100}
                  value={Math.round(side.backgroundOpacity * 100)}
                  onChange={(e) =>
                    onUpdateSide({ backgroundOpacity: Number(e.target.value) / 100 }, false)
                  }
                  onMouseUp={() => onUpdateSide({}, true)}
                  onTouchEnd={() => onUpdateSide({}, true)}
                  className="pb-slider w-full"
                />
              </label>

              <label className="space-y-1 text-[11px] font-semibold text-[#526C72] dark:text-[#93B0B5]">
                <div className="flex justify-between">
                  <span>Phủ dịu chữ</span>
                  <span className="font-mono-num">{Math.round(side.overlayOpacity * 100)}%</span>
                </div>
                <input
                  type="range"
                  min={0}
                  max={70}
                  value={Math.round(side.overlayOpacity * 100)}
                  onChange={(e) =>
                    onUpdateSide({ overlayOpacity: Number(e.target.value) / 100 }, false)
                  }
                  onMouseUp={() => onUpdateSide({}, true)}
                  onTouchEnd={() => onUpdateSide({}, true)}
                  className="pb-slider w-full"
                />
              </label>
            </div>

            {/* Card Frames */}
            <div className="space-y-1.5 border-t border-[#DCE7E6] pt-2.5 dark:border-[#1E353A]">
              <div className="text-[11px] font-bold text-[#152B30] dark:text-[#EBF7F5]">
                Khung viền bổ sung
              </div>
              <div className="grid grid-cols-2 gap-1.5">
                {INVITATION_FRAME_PRESETS.map((frame) => {
                  const active = side.frameId === frame.id;
                  return (
                    <button
                      key={frame.id}
                      type="button"
                      data-testid={`cert-frame-preset-${frame.id}`}
                      onClick={() =>
                        onUpdateSide(
                          {
                            frameId: frame.id as InvitationFrameId,
                            frameColor:
                              frame.id === 'none' ? side.frameColor : frame.defaultColor,
                          },
                          true
                        )
                      }
                      className={`min-h-[32px] rounded-lg border px-2 text-left text-[11px] font-semibold transition-colors truncate ${
                        active
                          ? 'border-[#009E8F] bg-[#EBF7F5] text-[#007E72] dark:bg-[#133034] dark:text-[#22D7BE]'
                          : 'border-[#DCE7E6] text-[#152B30] hover:border-[#009E8F] dark:border-[#1E353A] dark:text-[#EBF7F5]'
                      }`}
                    >
                      {frame.name}
                    </button>
                  );
                })}
              </div>

              {side.frameId !== 'none' && (
                <div className="flex items-center justify-between pt-1">
                  <span className="text-[11px] font-semibold text-[#526C72] dark:text-[#93B0B5]">
                    Màu khung
                  </span>
                  <div className="flex items-center gap-1.5">
                    {FRAME_SWATCHES.map((hex) => (
                      <button
                        key={hex}
                        type="button"
                        aria-label={`Màu khung ${hex}`}
                        onClick={() => onUpdateSide({ frameColor: hex }, true)}
                        style={{ backgroundColor: hex }}
                        className={`h-5 w-5 rounded-full border ${
                          side.frameColor.toLowerCase() === hex.toLowerCase()
                            ? 'ring-2 ring-[#009E8F] ring-offset-1'
                            : 'border-black/20'
                        }`}
                      />
                    ))}
                    <input
                      type="color"
                      aria-label="Chọn màu khung tùy chỉnh"
                      value={side.frameColor}
                      onChange={(e) => onUpdateSide({ frameColor: e.target.value }, true)}
                      className="h-5 w-5 cursor-pointer rounded border-none bg-transparent p-0"
                    />
                  </div>
                </div>
              )}
            </div>
          </>
        )}

        {/* TAB 3: INSERT TEXT & EMBLEMS */}
        {activeTab === 'insert' && (
          <>
            <div className="space-y-1.5">
              <div className="text-[11px] font-bold text-[#152B30] dark:text-[#EBF7F5]">
                Thêm vùng chữ (kéo thả & resize tự do)
              </div>
              <div className="grid grid-cols-3 gap-1.5">
                <button
                  type="button"
                  data-testid="cert-add-text-heading-btn"
                  onClick={() => onAddText('heading')}
                  className="flex min-h-[38px] flex-col items-center justify-center gap-0.5 rounded-lg border border-[#DCE7E6] bg-[#FAFDFD] px-2 py-1.5 text-[11px] font-bold text-[#152B30] hover:border-[#009E8F] hover:text-[#009E8F] dark:border-[#1E353A] dark:bg-[#13252A] dark:text-[#EBF7F5]"
                >
                  <Type className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>Tiêu đề</span>
                </button>
                <button
                  type="button"
                  data-testid="cert-add-text-recipient-btn"
                  onClick={() => onAddText('recipient')}
                  className="flex min-h-[38px] flex-col items-center justify-center gap-0.5 rounded-lg border border-[#DCE7E6] bg-[#FAFDFD] px-2 py-1.5 text-[11px] font-semibold text-[#152B30] hover:border-[#009E8F] hover:text-[#009E8F] dark:border-[#1E353A] dark:bg-[#13252A] dark:text-[#EBF7F5]"
                >
                  <Type className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>Họ tên</span>
                </button>
                <button
                  type="button"
                  data-testid="cert-add-text-body-btn"
                  onClick={() => onAddText('body')}
                  className="flex min-h-[38px] flex-col items-center justify-center gap-0.5 rounded-lg border border-[#DCE7E6] bg-[#FAFDFD] px-2 py-1.5 text-[11px] font-medium text-[#152B30] hover:border-[#009E8F] hover:text-[#009E8F] dark:border-[#1E353A] dark:bg-[#13252A] dark:text-[#EBF7F5]"
                >
                  <Type className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>Nội dung</span>
                </button>
              </div>
            </div>

            <div className="space-y-1.5 border-t border-[#DCE7E6] pt-2.5 dark:border-[#1E353A]">
              <div className="text-[11px] font-bold text-[#152B30] dark:text-[#EBF7F5]">
                Tải Logo / Chữ ký PNG / Con dấu
              </div>
              <button
                type="button"
                data-testid="cert-upload-illustration-btn"
                onClick={() => imgUploadRef.current?.click()}
                className="flex min-h-[38px] w-full items-center justify-center gap-1.5 rounded-lg bg-[#009E8F] px-3 text-xs font-semibold text-white hover:bg-[#008679]"
              >
                <ImagePlus className="h-4 w-4" aria-hidden="true" />
                <span>Tải ảnh logo / chữ ký từ máy</span>
              </button>
            </div>

            <div className="space-y-1.5 border-t border-[#DCE7E6] pt-2.5 dark:border-[#1E353A]">
              <div className="text-[11px] font-bold text-[#152B30] dark:text-[#EBF7F5]">
                Huy chương, Biểu trưng & Con dấu có sẵn
              </div>
              <div className="grid grid-cols-2 gap-2">
                {CERTIFICATE_CLIPART_PRESETS.map((clip) => (
                  <button
                    key={clip.id}
                    type="button"
                    data-testid={`cert-add-clipart-${clip.id}`}
                    onClick={() =>
                      onAddClipart(clip.src, clip.name, clip.defaultWidth, clip.defaultHeight)
                    }
                    className="flex items-center gap-2 rounded-lg border border-[#DCE7E6] bg-[#FAFDFD] p-2 text-left hover:border-[#009E8F] dark:border-[#1E353A] dark:bg-[#13252A]"
                  >
                    <img
                      src={clip.src}
                      alt={clip.name}
                      className="h-8 w-8 shrink-0 object-contain"
                    />
                    <span className="truncate text-[11px] font-semibold text-[#152B30] dark:text-[#EBF7F5]">
                      {clip.name}
                    </span>
                  </button>
                ))}
              </div>
            </div>
          </>
        )}

        {/* TAB 4: SELECTED ELEMENT INSPECTOR OR LAYER LIST */}
        {activeTab === 'element' && (
          <>
            {isBgSelected &&
            onToggleSelectBg &&
            onUpdateBackgroundTransform &&
            onResetBackgroundTransform ? (
              <BackgroundTransformControls
                side={side}
                bgSrc={activeBgSrc}
                isBgSelected={isBgSelected}
                label="phôi / nền"
                onToggleSelectBg={onToggleSelectBg}
                onUpdateTransform={onUpdateBackgroundTransform}
                onResetTransform={onResetBackgroundTransform}
                onUploadBackgroundClick={() => bgUploadRef.current?.click()}
                onClearCustomBackground={onClearCustomBackground}
              />
            ) : !selectedElement ? (
              <div className="space-y-2">
                <div className="flex items-center gap-1.5 text-xs font-bold text-[#152B30] dark:text-[#EBF7F5]">
                  <Layers className="h-3.5 w-3.5 text-[#009E8F]" aria-hidden="true" />
                  <span>Các lớp trên mặt hiện tại ({side.elements.length + (activeBgSrc ? 1 : 0)})</span>
                </div>
                <p className="text-[11px] text-[#526C72] dark:text-[#93B0B5]">
                  Chạm trực tiếp vào chữ, ảnh hoặc lớp nền/phôi để kéo di chuyển và đổi cỡ, hoặc chọn
                  nhanh một lớp bên dưới:
                </p>
                <div className="space-y-1">
                  {[...side.elements]
                    .sort((a, b) => b.zIndex - a.zIndex)
                    .map((el) => (
                      <button
                        key={el.id}
                        type="button"
                        onClick={() => onSelectElement(el.id)}
                        className="flex min-h-[34px] w-full items-center justify-between gap-2 rounded-lg border border-[#DCE7E6] bg-[#F8FBFB] px-2.5 text-left text-xs text-[#152B30] hover:border-[#009E8F] dark:border-[#1E353A] dark:bg-[#13252A] dark:text-[#EBF7F5]"
                      >
                        <span className="truncate font-medium">
                          {el.type === 'text' ? el.text.replace(/\n/g, ' ') : `[Ảnh] ${el.label}`}
                        </span>
                        <span className="shrink-0 font-mono-num text-[10px] text-[#526C72] dark:text-[#86A5AB]">
                          {el.type === 'text' ? 'Chữ' : 'Ảnh'}
                        </span>
                      </button>
                    ))}
                  {activeBgSrc && (
                    <button
                      type="button"
                      data-testid="cert-layer-bg-btn"
                      onClick={() => onSelectElement(BACKGROUND_LAYER_ID)}
                      className="flex min-h-[34px] w-full items-center justify-between gap-2 rounded-lg border border-dashed border-[#009E8F]/60 bg-[#EBF7F5]/60 px-2.5 text-left text-xs text-[#007E72] hover:border-[#009E8F] dark:bg-[#132C30] dark:text-[#22D7BE]"
                    >
                      <span className="truncate font-semibold">
                        {isCustomBg ? '[Phôi tải lên] Kéo & đổi cỡ nền' : '[Phôi nền] Chỉnh vị trí & cỡ'}
                      </span>
                      <span className="shrink-0 font-mono-num text-[10px]">Phôi</span>
                    </button>
                  )}
                </div>
              </div>
            ) : (
              <div className="space-y-3">
                {/* Element Header + Quick Actions */}
                <div className="flex items-center justify-between gap-1.5 border-b border-[#DCE7E6] pb-2 dark:border-[#1E353A]">
                  <span className="text-xs font-bold text-[#152B30] dark:text-[#EBF7F5]">
                    {selectedElement.type === 'text' ? 'Chỉnh sửa ô chữ' : 'Chỉnh sửa ảnh / biểu trưng'}
                  </span>
                  <div className="flex items-center gap-1">
                    <button
                      type="button"
                      onClick={() => onReorderElement(selectedElement.id, 'up')}
                      aria-label="Đưa lên trên"
                      title="Đưa lên trên"
                      className="flex h-7 w-7 items-center justify-center rounded-md border border-[#DCE7E6] text-[#152B30] hover:bg-[#F5F8F8] dark:border-[#1E353A] dark:text-[#EBF7F5]"
                    >
                      <ArrowUp className="h-3.5 w-3.5" aria-hidden="true" />
                    </button>
                    <button
                      type="button"
                      onClick={() => onReorderElement(selectedElement.id, 'down')}
                      aria-label="Đưa xuống dưới"
                      title="Đưa xuống dưới"
                      className="flex h-7 w-7 items-center justify-center rounded-md border border-[#DCE7E6] text-[#152B30] hover:bg-[#F5F8F8] dark:border-[#1E353A] dark:text-[#EBF7F5]"
                    >
                      <ArrowDown className="h-3.5 w-3.5" aria-hidden="true" />
                    </button>
                    <button
                      type="button"
                      onClick={() => onDuplicateElement(selectedElement.id)}
                      aria-label="Nhân bản"
                      title="Nhân bản"
                      className="flex h-7 w-7 items-center justify-center rounded-md border border-[#DCE7E6] text-[#152B30] hover:bg-[#F5F8F8] dark:border-[#1E353A] dark:text-[#EBF7F5]"
                    >
                      <Copy className="h-3.5 w-3.5" aria-hidden="true" />
                    </button>
                    <button
                      type="button"
                      onClick={() => onDeleteElement(selectedElement.id)}
                      aria-label="Xoá phần tử"
                      title="Xoá"
                      className="flex h-7 w-7 items-center justify-center rounded-md border border-[#F5C2C7] text-[#DC3545] hover:bg-[#FDECEC] dark:border-[#5C242A]"
                    >
                      <Trash2 className="h-3.5 w-3.5" aria-hidden="true" />
                    </button>
                  </div>
                </div>

                {/* TEXT ELEMENT CONTROLS */}
                {selectedElement.type === 'text' && (
                  <>
                    <div className="space-y-1">
                      <label
                        htmlFor="cert-text-content"
                        className="text-[11px] font-semibold text-[#526C72] dark:text-[#93B0B5]"
                      >
                        Nội dung chữ
                      </label>
                      <textarea
                        id="cert-text-content"
                        rows={3}
                        value={selectedElement.text}
                        onChange={(e) =>
                          onUpdateElement(selectedElement.id, { text: e.target.value }, false)
                        }
                        onBlur={() => onUpdateElement(selectedElement.id, {}, true)}
                        className="w-full rounded-lg border border-[#DCE7E6] bg-[#F8FBFB] px-2.5 py-1.5 text-xs text-[#152B30] focus:border-[#009E8F] focus:outline-none dark:border-[#1E353A] dark:bg-[#0D1A1E] dark:text-[#EBF7F5]"
                      />
                    </div>

                    <div className="grid grid-cols-2 gap-2">
                      <label className="space-y-1 text-[11px] font-semibold text-[#526C72] dark:text-[#93B0B5]">
                        <span>Phông chữ</span>
                        <select
                          value={selectedElement.fontFamily}
                          onChange={(e) =>
                            onUpdateElement(
                              selectedElement.id,
                              { fontFamily: e.target.value as InvitationFontFamily },
                              true
                            )
                          }
                          className="h-8 w-full rounded-lg border border-[#DCE7E6] bg-[#F8FBFB] px-2 text-xs text-[#152B30] dark:border-[#1E353A] dark:bg-[#0D1A1E] dark:text-[#EBF7F5]"
                        >
                          {FONT_OPTIONS.map((f) => (
                            <option key={f.value} value={f.value}>
                              {f.label}
                            </option>
                          ))}
                        </select>
                      </label>

                      <label className="space-y-1 text-[11px] font-semibold text-[#526C72] dark:text-[#93B0B5]">
                        <div className="flex justify-between">
                          <span>Cỡ chữ</span>
                          <span className="font-mono-num">{selectedElement.fontSize}px</span>
                        </div>
                        <input
                          type="range"
                          min={9}
                          max={64}
                          value={selectedElement.fontSize}
                          onChange={(e) =>
                            onUpdateElement(
                              selectedElement.id,
                              { fontSize: Number(e.target.value) },
                              false
                            )
                          }
                          onMouseUp={() => onUpdateElement(selectedElement.id, {}, true)}
                          onTouchEnd={() => onUpdateElement(selectedElement.id, {}, true)}
                          className="pb-slider mt-2 w-full"
                        />
                      </label>
                    </div>

                    {/* Formatting & Alignment Row */}
                    <div className="flex flex-wrap items-center justify-between gap-1.5">
                      <div className="inline-flex rounded-lg border border-[#DCE7E6] p-0.5 dark:border-[#1E353A]">
                        <button
                          type="button"
                          aria-label="In đậm"
                          aria-pressed={selectedElement.fontWeight === 'bold'}
                          onClick={() =>
                            onUpdateElement(
                              selectedElement.id,
                              {
                                fontWeight:
                                  selectedElement.fontWeight === 'bold' ? 'normal' : 'bold',
                              },
                              true
                            )
                          }
                          className={`flex h-7 w-7 items-center justify-center rounded-md ${
                            selectedElement.fontWeight === 'bold'
                              ? 'bg-[#009E8F] text-white'
                              : 'text-[#526C72] dark:text-[#93B0B5]'
                          }`}
                        >
                          <Bold className="h-3.5 w-3.5" aria-hidden="true" />
                        </button>
                        <button
                          type="button"
                          aria-label="In nghiêng"
                          aria-pressed={selectedElement.fontStyle === 'italic'}
                          onClick={() =>
                            onUpdateElement(
                              selectedElement.id,
                              {
                                fontStyle:
                                  selectedElement.fontStyle === 'italic' ? 'normal' : 'italic',
                              },
                              true
                            )
                          }
                          className={`flex h-7 w-7 items-center justify-center rounded-md ${
                            selectedElement.fontStyle === 'italic'
                              ? 'bg-[#009E8F] text-white'
                              : 'text-[#526C72] dark:text-[#93B0B5]'
                          }`}
                        >
                          <Italic className="h-3.5 w-3.5" aria-hidden="true" />
                        </button>
                        <button
                          type="button"
                          aria-label="Gạch chân"
                          aria-pressed={selectedElement.textDecoration === 'underline'}
                          onClick={() =>
                            onUpdateElement(
                              selectedElement.id,
                              {
                                textDecoration:
                                  selectedElement.textDecoration === 'underline'
                                    ? 'none'
                                    : 'underline',
                              },
                              true
                            )
                          }
                          className={`flex h-7 w-7 items-center justify-center rounded-md ${
                            selectedElement.textDecoration === 'underline'
                              ? 'bg-[#009E8F] text-white'
                              : 'text-[#526C72] dark:text-[#93B0B5]'
                          }`}
                        >
                          <Underline className="h-3.5 w-3.5" aria-hidden="true" />
                        </button>
                      </div>

                      <div className="inline-flex rounded-lg border border-[#DCE7E6] p-0.5 dark:border-[#1E353A]">
                        {(
                          [
                            ['left', AlignLeft, 'Căn trái'],
                            ['center', AlignCenter, 'Căn giữa'],
                            ['right', AlignRight, 'Căn phải'],
                          ] as const
                        ).map(([align, Icon, label]) => (
                          <button
                            key={align}
                            type="button"
                            aria-label={label}
                            aria-pressed={selectedElement.textAlign === align}
                            onClick={() =>
                              onUpdateElement(selectedElement.id, { textAlign: align }, true)
                            }
                            className={`flex h-7 w-7 items-center justify-center rounded-md ${
                              selectedElement.textAlign === align
                                ? 'bg-[#009E8F] text-white'
                                : 'text-[#526C72] dark:text-[#93B0B5]'
                            }`}
                          >
                            <Icon className="h-3.5 w-3.5" aria-hidden="true" />
                          </button>
                        ))}
                      </div>
                    </div>

                    {/* Text Color */}
                    <div className="space-y-1">
                      <span className="text-[11px] font-semibold text-[#526C72] dark:text-[#93B0B5]">
                        Màu chữ
                      </span>
                      <div className="flex flex-wrap items-center gap-1.5">
                        {COLOR_SWATCHES.map((hex) => (
                          <button
                            key={hex}
                            type="button"
                            aria-label={`Màu chữ ${hex}`}
                            onClick={() =>
                              onUpdateElement(selectedElement.id, { color: hex }, true)
                            }
                            style={{ backgroundColor: hex }}
                            className={`h-5 w-5 rounded-full border ${
                              selectedElement.color.toLowerCase() === hex.toLowerCase()
                                ? 'ring-2 ring-[#009E8F] ring-offset-1'
                                : 'border-black/20'
                            }`}
                          />
                        ))}
                        <input
                          type="color"
                          aria-label="Chọn màu chữ tùy chỉnh"
                          value={selectedElement.color}
                          onChange={(e) =>
                            onUpdateElement(selectedElement.id, { color: e.target.value }, true)
                          }
                          className="h-5 w-5 cursor-pointer rounded border-none bg-transparent p-0"
                        />
                      </div>
                    </div>

                    {/* Line height & Letter spacing */}
                    <div className="grid grid-cols-2 gap-2">
                      <label className="space-y-1 text-[11px] font-semibold text-[#526C72] dark:text-[#93B0B5]">
                        <div className="flex justify-between">
                          <span>Giãn dòng</span>
                          <span className="font-mono-num">
                            {selectedElement.lineHeight.toFixed(2)}
                          </span>
                        </div>
                        <input
                          type="range"
                          min={100}
                          max={240}
                          value={Math.round(selectedElement.lineHeight * 100)}
                          onChange={(e) =>
                            onUpdateElement(
                              selectedElement.id,
                              { lineHeight: Number(e.target.value) / 100 },
                              false
                            )
                          }
                          onMouseUp={() => onUpdateElement(selectedElement.id, {}, true)}
                          className="pb-slider w-full"
                        />
                      </label>

                      <label className="space-y-1 text-[11px] font-semibold text-[#526C72] dark:text-[#93B0B5]">
                        <div className="flex justify-between">
                          <span>Giãn chữ</span>
                          <span className="font-mono-num">{selectedElement.letterSpacing}px</span>
                        </div>
                        <input
                          type="range"
                          min={0}
                          max={8}
                          step={0.5}
                          value={selectedElement.letterSpacing}
                          onChange={(e) =>
                            onUpdateElement(
                              selectedElement.id,
                              { letterSpacing: Number(e.target.value) },
                              false
                            )
                          }
                          onMouseUp={() => onUpdateElement(selectedElement.id, {}, true)}
                          className="pb-slider w-full"
                        />
                      </label>
                    </div>
                  </>
                )}

                {/* IMAGE ELEMENT CONTROLS */}
                {selectedElement.type === 'image' && (
                  <>
                    <button
                      type="button"
                      onClick={() => replaceImgRef.current?.click()}
                      className="flex min-h-[34px] w-full items-center justify-center gap-1.5 rounded-lg border border-[#DCE7E6] bg-[#F8FBFB] px-3 text-xs font-semibold text-[#152B30] hover:border-[#009E8F] dark:border-[#1E353A] dark:bg-[#13252A] dark:text-[#EBF7F5]"
                    >
                      <Upload className="h-3.5 w-3.5" aria-hidden="true" />
                      <span>Đổi ảnh khác</span>
                    </button>

                    <div className="grid grid-cols-2 gap-1.5">
                      <button
                        type="button"
                        onClick={() =>
                          onUpdateElement(selectedElement.id, { objectFit: 'contain' }, true)
                        }
                        className={`min-h-[32px] rounded-lg border text-xs font-semibold ${
                          selectedElement.objectFit === 'contain'
                            ? 'border-[#009E8F] bg-[#EBF7F5] text-[#007E72] dark:bg-[#133034] dark:text-[#22D7BE]'
                            : 'border-[#DCE7E6] text-[#526C72] dark:border-[#1E353A]'
                        }`}
                      >
                        Hiển thị đủ ảnh
                      </button>
                      <button
                        type="button"
                        onClick={() =>
                          onUpdateElement(selectedElement.id, { objectFit: 'cover' }, true)
                        }
                        className={`min-h-[32px] rounded-lg border text-xs font-semibold ${
                          selectedElement.objectFit === 'cover'
                            ? 'border-[#009E8F] bg-[#EBF7F5] text-[#007E72] dark:bg-[#133034] dark:text-[#22D7BE]'
                            : 'border-[#DCE7E6] text-[#526C72] dark:border-[#1E353A]'
                        }`}
                      >
                        Lấp đầy khung
                      </button>
                    </div>

                    <div className="grid grid-cols-2 gap-2">
                      <label className="space-y-1 text-[11px] font-semibold text-[#526C72] dark:text-[#93B0B5]">
                        <div className="flex justify-between">
                          <span>Bo góc</span>
                          <span className="font-mono-num">{selectedElement.borderRadius}%</span>
                        </div>
                        <input
                          type="range"
                          min={0}
                          max={50}
                          value={selectedElement.borderRadius}
                          onChange={(e) =>
                            onUpdateElement(
                              selectedElement.id,
                              { borderRadius: Number(e.target.value) },
                              false
                            )
                          }
                          onMouseUp={() => onUpdateElement(selectedElement.id, {}, true)}
                          className="pb-slider w-full"
                        />
                      </label>

                      <label className="space-y-1 text-[11px] font-semibold text-[#526C72] dark:text-[#93B0B5]">
                        <div className="flex justify-between">
                          <span>Độ rõ</span>
                          <span className="font-mono-num">
                            {Math.round(selectedElement.opacity * 100)}%
                          </span>
                        </div>
                        <input
                          type="range"
                          min={15}
                          max={100}
                          value={Math.round(selectedElement.opacity * 100)}
                          onChange={(e) =>
                            onUpdateElement(
                              selectedElement.id,
                              { opacity: Number(e.target.value) / 100 },
                              false
                            )
                          }
                          onMouseUp={() => onUpdateElement(selectedElement.id, {}, true)}
                          className="pb-slider w-full"
                        />
                      </label>
                    </div>
                  </>
                )}

                {/* SHARED GEOMETRY CONTROLS */}
                <div className="grid grid-cols-3 gap-2 border-t border-[#DCE7E6] pt-2.5 dark:border-[#1E353A]">
                  <label className="space-y-1 text-[10px] font-semibold text-[#526C72] dark:text-[#93B0B5]">
                    <div className="flex justify-between">
                      <span>Rộng</span>
                      <span className="font-mono-num">{Math.round(selectedElement.width)}%</span>
                    </div>
                    <input
                      type="range"
                      min={8}
                      max={100}
                      value={Math.round(selectedElement.width)}
                      onChange={(e) =>
                        onUpdateElement(
                          selectedElement.id,
                          { width: Number(e.target.value) },
                          false
                        )
                      }
                      onMouseUp={() => onUpdateElement(selectedElement.id, {}, true)}
                      className="pb-slider w-full"
                    />
                  </label>

                  <label className="space-y-1 text-[10px] font-semibold text-[#526C72] dark:text-[#93B0B5]">
                    <div className="flex justify-between">
                      <span>Cao</span>
                      <span className="font-mono-num">{Math.round(selectedElement.height)}%</span>
                    </div>
                    <input
                      type="range"
                      min={4}
                      max={100}
                      value={Math.round(selectedElement.height)}
                      onChange={(e) =>
                        onUpdateElement(
                          selectedElement.id,
                          { height: Number(e.target.value) },
                          false
                        )
                      }
                      onMouseUp={() => onUpdateElement(selectedElement.id, {}, true)}
                      className="pb-slider w-full"
                    />
                  </label>

                  <label className="space-y-1 text-[10px] font-semibold text-[#526C72] dark:text-[#93B0B5]">
                    <div className="flex justify-between">
                      <span>Xoay</span>
                      <span className="font-mono-num">{selectedElement.rotation}°</span>
                    </div>
                    <input
                      type="range"
                      min={-45}
                      max={45}
                      value={selectedElement.rotation}
                      onChange={(e) =>
                        onUpdateElement(
                          selectedElement.id,
                          { rotation: Number(e.target.value) },
                          false
                        )
                      }
                      onMouseUp={() => onUpdateElement(selectedElement.id, {}, true)}
                      className="pb-slider w-full"
                    />
                  </label>
                </div>
              </div>
            )}
          </>
        )}
      </div>
    </div>
  );
};
