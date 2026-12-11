import type {
  BackgroundImageTransform,
  InvitationCategory,
  InvitationDesignRecord,
  InvitationElement,
  InvitationFrameId,
  InvitationImageElement,
  InvitationOrientation,
  InvitationPaperSize,
  InvitationSideDesign,
  InvitationSideMode,
  InvitationTextElement,
} from '../../types/office';

export interface InvitationPaperDimensions {
  size: InvitationPaperSize;
  orientation: InvitationOrientation;
  widthMm: number;
  heightMm: number;
  /** Reference pixel width/height at 96 DPI for proportional layout math */
  previewWidthPx: number;
  previewHeightPx: number;
  /** Print-grade 300 DPI pixel width/height */
  exportWidthPx300: number;
  exportHeightPx300: number;
  aspectRatio: number;
  label: string;
}

const BASE_PAPER_MM: Record<InvitationPaperSize, { widthMm: number; heightMm: number }> = {
  A6: { widthMm: 105, heightMm: 148 },
  A5: { widthMm: 148, heightMm: 210 },
  A4: { widthMm: 210, heightMm: 297 },
  A3: { widthMm: 297, heightMm: 420 },
};

export const INVITATION_REFERENCE_WIDTH_PX = 500;

/**
 * Scales typography relative to the card's short edge so physical text size
 * stays consistent between Portrait (500×707) and Landscape (707×500).
 */
export function computeInvitationFontScale(widthPx: number, heightPx: number): number {
  const shortEdge = Math.min(widthPx, heightPx);
  if (shortEdge <= 0) return 1;
  return shortEdge / INVITATION_REFERENCE_WIDTH_PX;
}

export function getInvitationPaperDimensions(
  size: InvitationPaperSize,
  orientation: InvitationOrientation
): InvitationPaperDimensions {
  const base = BASE_PAPER_MM[size];
  const widthMm = orientation === 'portrait' ? base.widthMm : base.heightMm;
  const heightMm = orientation === 'portrait' ? base.heightMm : base.widthMm;
  const mmTo96 = 96 / 25.4;
  const mmTo300 = 300 / 25.4;

  return {
    size,
    orientation,
    widthMm,
    heightMm,
    previewWidthPx: Math.round(widthMm * mmTo96),
    previewHeightPx: Math.round(heightMm * mmTo96),
    exportWidthPx300: Math.round(widthMm * mmTo300),
    exportHeightPx300: Math.round(heightMm * mmTo300),
    aspectRatio: widthMm / heightMm,
    label: `${size} ${orientation === 'portrait' ? 'Dọc' : 'Ngang'} · ${widthMm}×${heightMm} mm`,
  };
}

export interface InvitationBackgroundPreset {
  id: string;
  name: string;
  category: 'artwork' | 'paper';
  backgroundColor: string;
  backgroundGradient?: string;
  hasArtwork?: boolean;
  defaultOverlayColor?: string;
  defaultOverlayOpacity?: number;
}

export const INVITATION_BACKGROUND_PRESETS: InvitationBackgroundPreset[] = [
  {
    id: 'bg-trong-dong',
    name: 'Trống đồng Lạc Việt',
    category: 'artwork',
    backgroundColor: '#FBF5E8',
    hasArtwork: true,
    defaultOverlayColor: '#FFFDF7',
    defaultOverlayOpacity: 0.08,
  },
  {
    id: 'bg-hanh-chinh',
    name: 'Hoa sen Hành chính',
    category: 'artwork',
    backgroundColor: '#FAF6EC',
    hasArtwork: true,
    defaultOverlayColor: '#FFFFFF',
    defaultOverlayOpacity: 0.14,
  },
  {
    id: 'bg-sinh-nhat',
    name: 'Tiệc hoa màu nước',
    category: 'artwork',
    backgroundColor: '#FFFBF5',
    hasArtwork: true,
    defaultOverlayColor: '#FFFFFF',
    defaultOverlayOpacity: 0.06,
  },
  {
    id: 'bg-moi-hop',
    name: 'Hội nghị Hiện đại',
    category: 'artwork',
    backgroundColor: '#F8FAF9',
    hasArtwork: true,
    defaultOverlayColor: '#FFFFFF',
    defaultOverlayOpacity: 0.06,
  },
  {
    id: 'bg-festive-red',
    name: 'Đỏ lễ hội vàng kim',
    category: 'paper',
    backgroundColor: '#7F161D',
    backgroundGradient: 'linear-gradient(155deg, #8F1B22 0%, #6A1016 55%, #4F0A10 100%)',
  },
  {
    id: 'bg-ivory-cream',
    name: 'Giấy kem trang nhã',
    category: 'paper',
    backgroundColor: '#FAF5E8',
    backgroundGradient: 'linear-gradient(180deg, #FDFBF4 0%, #F5ECD8 100%)',
  },
  {
    id: 'bg-teal-clean',
    name: 'Xanh ngọc thanh lịch',
    category: 'paper',
    backgroundColor: '#F1F8F7',
    backgroundGradient: 'linear-gradient(160deg, #FFFFFF 0%, #E7F4F2 100%)',
  },
  {
    id: 'bg-champagne-gold',
    name: 'Ánh vàng tiệc sang',
    category: 'paper',
    backgroundColor: '#F9F2E2',
    backgroundGradient: 'linear-gradient(145deg, #FFFDF8 0%, #F5E6C8 100%)',
  },
  {
    id: 'bg-pure-white',
    name: 'Trắng tinh giản',
    category: 'paper',
    backgroundColor: '#FFFFFF',
  },
];

export interface InvitationFramePreset {
  id: InvitationFrameId;
  name: string;
  defaultColor: string;
}

export const INVITATION_FRAME_PRESETS: InvitationFramePreset[] = [
  { id: 'none', name: 'Không khung', defaultColor: '#B88933' },
  { id: 'classic-double', name: 'Viền đôi cổ điển', defaultColor: '#9B7531' },
  { id: 'trong-dong-corner', name: 'Góc hoa văn Lạc Việt', defaultColor: '#B3261E' },
  { id: 'royal-ornate', name: 'Khung lễ hội vàng kim', defaultColor: '#D6A84F' },
  { id: 'modern-minimal', name: 'Khung mảnh hiện đại', defaultColor: '#007E72' },
  { id: 'festive-gold', name: 'Khung vát góc tiệc', defaultColor: '#C58B3B' },
];

export interface InvitationClipartPreset {
  id: string;
  name: string;
  src: string;
  defaultWidth: number;
  defaultHeight: number;
}

function svgToDataUri(svg: string): string {
  return `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg.trim())}`;
}

export const INVITATION_CLIPART_PRESETS: InvitationClipartPreset[] = [
  {
    id: 'clip-lotus',
    name: 'Hoa sen vàng',
    defaultWidth: 18,
    defaultHeight: 11,
    src: svgToDataUri(`
      <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 160 100">
        <g fill="none" stroke="#C49232" stroke-width="2.5" stroke-linejoin="round">
          <path d="M80 14 C68 34 68 58 80 76 C92 58 92 34 80 14 Z" fill="#F5DFAA"/>
          <path d="M80 76 C58 66 44 46 52 24 C66 36 74 54 80 76 Z" fill="#FBF0D3"/>
          <path d="M80 76 C102 66 116 46 108 24 C94 36 86 54 80 76 Z" fill="#FBF0D3"/>
          <path d="M80 78 C46 78 24 62 22 42 C42 46 62 58 80 78 Z" fill="#F5DFAA"/>
          <path d="M80 78 C114 78 136 62 138 42 C118 46 98 58 80 78 Z" fill="#F5DFAA"/>
          <line x1="28" y1="86" x2="132" y2="86" stroke-width="2" stroke-linecap="round"/>
          <circle cx="80" cy="86" r="3.5" fill="#C49232"/>
        </g>
      </svg>
    `),
  },
  {
    id: 'clip-trong-dong',
    name: 'Mặt trời Trống đồng',
    defaultWidth: 18,
    defaultHeight: 13,
    src: svgToDataUri(`
      <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 140 140">
        <circle cx="70" cy="70" r="62" fill="#8C1D18" fill-opacity="0.1" stroke="#B68328" stroke-width="3"/>
        <circle cx="70" cy="70" r="50" fill="none" stroke="#B68328" stroke-width="1.8" stroke-dasharray="5 4"/>
        <circle cx="70" cy="70" r="14" fill="#C99636"/>
        <g fill="#B68328">
          <polygon points="70,18 74,48 66,48"/>
          <polygon points="70,122 74,92 66,92"/>
          <polygon points="18,70 48,74 48,66"/>
          <polygon points="122,70 92,74 92,66"/>
          <polygon points="33,33 56,51 51,56"/>
          <polygon points="107,107 84,89 89,84"/>
          <polygon points="107,33 89,56 84,51"/>
          <polygon points="33,107 51,84 56,89"/>
        </g>
      </svg>
    `),
  },
  {
    id: 'clip-star-emblem',
    name: 'Sao vàng Đoàn thể',
    defaultWidth: 16,
    defaultHeight: 11,
    src: svgToDataUri(`
      <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 120 120">
        <circle cx="60" cy="60" r="50" fill="#B91C1C" stroke="#E5B94C" stroke-width="4"/>
        <circle cx="60" cy="60" r="42" fill="none" stroke="#F8DF8C" stroke-width="1.5"/>
        <polygon points="60,22 69,48 96,48 74,64 82,90 60,74 38,90 46,64 24,48 51,48" fill="#FDE047"/>
      </svg>
    `),
  },
  {
    id: 'clip-divider',
    name: 'Hoa văn phân cách',
    defaultWidth: 46,
    defaultHeight: 6,
    src: svgToDataUri(`
      <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 320 40">
        <line x1="16" y1="20" x2="128" y2="20" stroke="#B88933" stroke-width="2" stroke-linecap="round"/>
        <line x1="192" y1="20" x2="304" y2="20" stroke="#B88933" stroke-width="2" stroke-linecap="round"/>
        <polygon points="160,6 174,20 160,34 146,20" fill="#D8AC54" stroke="#9A6D1F" stroke-width="1.5"/>
        <circle cx="134" cy="20" r="3" fill="#B88933"/>
        <circle cx="186" cy="20" r="3" fill="#B88933"/>
      </svg>
    `),
  },
  {
    id: 'clip-birthday-cake',
    name: 'Bánh sinh nhật',
    defaultWidth: 18,
    defaultHeight: 13,
    src: svgToDataUri(`
      <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 140 130">
        <rect x="26" y="70" width="88" height="42" rx="8" fill="#F6C1A0" stroke="#A65A38" stroke-width="2.5"/>
        <path d="M26 84 Q40 94 54 84 Q70 94 86 84 Q100 94 114 84" fill="none" stroke="#FFF8F0" stroke-width="5" stroke-linecap="round"/>
        <rect x="40" y="46" width="60" height="26" rx="6" fill="#FCE2CC" stroke="#A65A38" stroke-width="2.5"/>
        <rect x="56" y="24" width="6" height="22" rx="2" fill="#E68A5C"/>
        <rect x="78" y="24" width="6" height="22" rx="2" fill="#E68A5C"/>
        <path d="M59 10 C64 16 64 22 59 24 C54 22 54 16 59 10 Z" fill="#F59E0B"/>
        <path d="M81 10 C86 16 86 22 81 24 C76 22 76 16 81 10 Z" fill="#F59E0B"/>
        <line x1="18" y1="114" x2="122" y2="114" stroke="#A65A38" stroke-width="3" stroke-linecap="round"/>
      </svg>
    `),
  },
  {
    id: 'clip-festive-stars',
    name: 'Ngôi sao lễ hội',
    defaultWidth: 20,
    defaultHeight: 12,
    src: svgToDataUri(`
      <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 160 100">
        <path d="M80 10 L87 38 L115 45 L87 52 L80 80 L73 52 L45 45 L73 38 Z" fill="#D9A13B"/>
        <path d="M36 22 L40 34 L52 38 L40 42 L36 54 L32 42 L20 38 L32 34 Z" fill="#E8BE6B"/>
        <path d="M126 52 L130 64 L142 68 L130 72 L126 84 L122 72 L110 68 L122 64 Z" fill="#E8BE6B"/>
        <circle cx="118" cy="24" r="4" fill="#D9A13B"/>
        <circle cx="46" cy="76" r="3.5" fill="#D9A13B"/>
      </svg>
    `),
  },
];

export const INVITATION_CATEGORY_LABELS: Record<InvitationCategory, string> = {
  'doan-the': 'Đoàn thể',
  'hanh-chinh': 'Hành chính',
  'sinh-nhat': 'Sinh nhật',
  'moi-hop': 'Mời họp',
};

export interface InvitationTemplateSpec {
  id: string;
  name: string;
  category: InvitationCategory;
  summary: string;
  defaultPaperSize: InvitationPaperSize;
  defaultOrientation: InvitationOrientation;
  defaultSideMode: InvitationSideMode;
  buildFront: (orientation?: InvitationOrientation) => InvitationSideDesign;
  buildBack: (orientation?: InvitationOrientation) => InvitationSideDesign;
}

function txt(
  id: string,
  partial: Partial<InvitationTextElement> & Pick<InvitationTextElement, 'text' | 'x' | 'y' | 'width' | 'height'>
): InvitationTextElement {
  return {
    id,
    type: 'text',
    rotation: 0,
    zIndex: 10,
    opacity: 1,
    fontFamily: 'Be Vietnam Pro',
    fontSize: 15,
    fontWeight: 'normal',
    fontStyle: 'normal',
    textDecoration: 'none',
    textAlign: 'center',
    color: '#1F2937',
    lineHeight: 1.45,
    letterSpacing: 0,
    ...partial,
  };
}

function img(
  id: string,
  partial: Partial<InvitationImageElement> & Pick<InvitationImageElement, 'src' | 'label' | 'x' | 'y' | 'width' | 'height'>
): InvitationImageElement {
  return {
    id,
    type: 'image',
    rotation: 0,
    zIndex: 8,
    opacity: 1,
    objectFit: 'contain',
    borderRadius: 0,
    ...partial,
  };
}

export const INVITATION_TEMPLATES: InvitationTemplateSpec[] = [
  {
    id: 'doan-the-dai-hoi',
    name: 'Đại hội / Lễ Kỷ niệm Đoàn thể',
    category: 'doan-the',
    summary: 'Nền Trống đồng Đông Sơn trang trọng, sẵn mặt sau chương trình',
    defaultPaperSize: 'A5',
    defaultOrientation: 'portrait',
    defaultSideMode: 'double',
    buildFront: (orientation = 'portrait') => {
      if (orientation === 'landscape') {
        return {
          backgroundColor: '#FBF5E8',
          backgroundPresetId: 'bg-trong-dong',
          backgroundOpacity: 1,
          overlayColor: '#FFFDF7',
          overlayOpacity: 0.06,
          frameId: 'none',
          frameColor: '#B88933',
          elements: [
            img('dt-emblem', {
              src: INVITATION_CLIPART_PRESETS[2].src,
              label: 'Sao vàng Đoàn thể',
              x: 46.2,
              y: 18.8,
              width: 7.6,
              height: 9.8,
              zIndex: 5,
            }),
            txt('dt-org', {
              text: 'BAN CHẤP HÀNH ĐOÀN THỂ CƠ SỞ\nCÔNG ĐOÀN & ĐOÀN THANH NIÊN',
              x: 18,
              y: 28.5,
              width: 64,
              height: 7.5,
              fontFamily: 'Be Vietnam Pro',
              fontSize: 9.8,
              fontWeight: 'bold',
              color: '#7A161A',
              lineHeight: 1.28,
              letterSpacing: 0.4,
              zIndex: 10,
            }),
            txt('dt-title', {
              text: 'GIẤY MỜI',
              x: 20,
              y: 35.2,
              width: 60,
              height: 9.2,
              fontFamily: 'Playfair Display',
              fontSize: 26,
              fontWeight: 'bold',
              color: '#8F191E',
              lineHeight: 1.12,
              letterSpacing: 2,
              zIndex: 11,
            }),
            img('dt-div', {
              src: INVITATION_CLIPART_PRESETS[3].src,
              label: 'Hoa văn phân cách',
              x: 35,
              y: 43.8,
              width: 30,
              height: 3.4,
              zIndex: 9,
            }),
            txt('dt-subtitle', {
              text: 'LỄ KỶ NIỆM & ĐẠI HỘI ĐẠI BIỂU\nNHIỆM KỲ 2026 – 2031',
              x: 18,
              y: 47.2,
              width: 64,
              height: 7.8,
              fontFamily: 'Be Vietnam Pro',
              fontSize: 11,
              fontWeight: 'bold',
              color: '#2B1F1A',
              lineHeight: 1.28,
              zIndex: 12,
            }),
            txt('dt-guest', {
              text: 'Kính mời: Ông/Bà ......................\nChức vụ / Đơn vị: .....................',
              x: 16.5,
              y: 56.2,
              width: 31,
              height: 17.5,
              fontFamily: 'Tinos',
              fontSize: 10.8,
              fontStyle: 'italic',
              textAlign: 'left',
              color: '#3A2A22',
              lineHeight: 1.6,
              zIndex: 13,
            }),
            txt('dt-details', {
              text: 'Thời gian: 08:00, Thứ Bảy, 12/12/2026\nĐịa điểm: Hội trường Tầng 3, 52 Nguyễn Trãi\nTrang phục: Lễ phục / Đồng phục Đoàn thể',
              x: 48.5,
              y: 56.2,
              width: 35,
              height: 17.5,
              fontFamily: 'Be Vietnam Pro',
              fontSize: 10,
              textAlign: 'left',
              color: '#2B1F1A',
              lineHeight: 1.5,
              zIndex: 14,
            }),
            txt('dt-footer', {
              text: 'Sự hiện diện của Quý đại biểu là niềm vinh hạnh của Ban Tổ chức!',
              x: 18,
              y: 74.5,
              width: 64,
              height: 6.2,
              fontFamily: 'Tinos',
              fontSize: 10.8,
              fontStyle: 'italic',
              color: '#7A161A',
              lineHeight: 1.3,
              zIndex: 15,
            }),
          ],
        };
      }

      return {
        backgroundColor: '#FBF5E8',
        backgroundPresetId: 'bg-trong-dong',
        backgroundOpacity: 1,
        overlayColor: '#FFFDF7',
        overlayOpacity: 0.06,
        frameId: 'none',
        frameColor: '#B88933',
        elements: [
          img('dt-emblem', {
            src: INVITATION_CLIPART_PRESETS[2].src,
            label: 'Sao vàng Đoàn thể',
            x: 43.5,
            y: 11,
            width: 13,
            height: 9,
            zIndex: 5,
          }),
          txt('dt-org', {
            text: 'BAN CHẤP HÀNH ĐOÀN THỂ CƠ SỞ\nCÔNG ĐOÀN & ĐOÀN THANH NIÊN',
            x: 19,
            y: 21,
            width: 62,
            height: 8.5,
            fontFamily: 'Be Vietnam Pro',
            fontSize: 11.5,
            fontWeight: 'bold',
            color: '#7A161A',
            lineHeight: 1.35,
            letterSpacing: 0.4,
            zIndex: 10,
          }),
          txt('dt-title', {
            text: 'GIẤY MỜI',
            x: 19,
            y: 30,
            width: 62,
            height: 9,
            fontFamily: 'Playfair Display',
            fontSize: 33,
            fontWeight: 'bold',
            color: '#8F191E',
            letterSpacing: 2,
            zIndex: 11,
          }),
          img('dt-div', {
            src: INVITATION_CLIPART_PRESETS[3].src,
            label: 'Hoa văn phân cách',
            x: 28,
            y: 39.5,
            width: 44,
            height: 4,
            zIndex: 9,
          }),
          txt('dt-subtitle', {
            text: 'LỄ KỶ NIỆM & ĐẠI HỘI ĐẠI BIỂU\nNHIỆM KỲ 2026 – 2031',
            x: 19,
            y: 44.5,
            width: 62,
            height: 8.5,
            fontFamily: 'Be Vietnam Pro',
            fontSize: 13.5,
            fontWeight: 'bold',
            color: '#2B1F1A',
            lineHeight: 1.4,
            zIndex: 12,
          }),
          txt('dt-guest', {
            text: 'Trân trọng kính mời: Ông/Bà ............................\nChức vụ / Đơn vị: .............................................',
            x: 19,
            y: 54,
            width: 62,
            height: 9.5,
            fontFamily: 'Tinos',
            fontSize: 13.5,
            fontStyle: 'italic',
            color: '#3A2A22',
            lineHeight: 1.55,
            zIndex: 13,
          }),
          txt('dt-details', {
            text: 'Thời gian: 08:00, Thứ Bảy, ngày 12/12/2026\nĐịa điểm: Hội trường lớn Tầng 3, Số 52 Nguyễn Trãi\nTrang phục: Lễ phục / Đồng phục Đoàn thể',
            x: 18,
            y: 64.5,
            width: 64,
            height: 14.5,
            fontFamily: 'Be Vietnam Pro',
            fontSize: 12,
            color: '#2B1F1A',
            lineHeight: 1.55,
            zIndex: 14,
          }),
          txt('dt-footer', {
            text: 'Sự hiện diện của Quý đại biểu là niềm vinh hạnh của Ban Tổ chức!',
            x: 20,
            y: 79.5,
            width: 60,
            height: 8,
            fontFamily: 'Tinos',
            fontSize: 12.5,
            fontStyle: 'italic',
            color: '#7A161A',
            zIndex: 15,
          }),
        ],
      };
    },
    buildBack: (orientation = 'portrait') => {
      if (orientation === 'landscape') {
        return {
          backgroundColor: '#FAF5E8',
          backgroundGradient: 'linear-gradient(180deg, #FDFBF4 0%, #F5ECD8 100%)',
          backgroundPresetId: 'bg-ivory-cream',
          backgroundOpacity: 1,
          overlayColor: '#FFFFFF',
          overlayOpacity: 0,
          frameId: 'trong-dong-corner',
          frameColor: '#9C1F24',
          elements: [
            txt('dt-back-title', {
              text: 'CHƯƠNG TRÌNH ĐẠI HỘI',
              x: 12,
              y: 11,
              width: 76,
              height: 10,
              fontFamily: 'Playfair Display',
              fontSize: 22,
              fontWeight: 'bold',
              color: '#8F191E',
              letterSpacing: 1,
              zIndex: 10,
            }),
            img('dt-back-div', {
              src: INVITATION_CLIPART_PRESETS[3].src,
              label: 'Hoa văn phân cách',
              x: 34,
              y: 21,
              width: 32,
              height: 4.5,
              zIndex: 9,
            }),
            txt('dt-back-agenda', {
              text: '07:30 – 08:00   Đón tiếp đại biểu, ổn định tổ chức\n08:00 – 08:30   Chào cờ, văn nghệ chào mừng & khai mạc\n08:30 – 09:45   Báo cáo tổng kết & phương hướng nhiệm kỳ mới\n09:45 – 10:30   Thảo luận, đóng góp ý kiến & bầu Ban Chấp hành\n10:30 – 11:15   Khen thưởng tập thể, cá nhân tiêu biểu\n11:15 – 12:30   Bế mạc & Tiệc giao lưu thân mật',
              x: 11,
              y: 27,
              width: 78,
              height: 46,
              fontFamily: 'Be Vietnam Pro',
              fontSize: 12.5,
              textAlign: 'left',
              color: '#2B1F1A',
              lineHeight: 1.7,
              zIndex: 11,
            }),
            txt('dt-back-note', {
              text: 'Lưu ý: Đề nghị Quý đại biểu có mặt trước 15 phút để điểm danh.\nLiên hệ Ban Tổ chức: 028 3824 5252 · vanphong@thns52.vn',
              x: 11,
              y: 75,
              width: 78,
              height: 12,
              fontFamily: 'Tinos',
              fontSize: 12,
              fontStyle: 'italic',
              color: '#6B4226',
              lineHeight: 1.45,
              zIndex: 12,
            }),
          ],
        };
      }

      return {
        backgroundColor: '#FAF5E8',
        backgroundGradient: 'linear-gradient(180deg, #FDFBF4 0%, #F5ECD8 100%)',
        backgroundPresetId: 'bg-ivory-cream',
        backgroundOpacity: 1,
        overlayColor: '#FFFFFF',
        overlayOpacity: 0,
        frameId: 'trong-dong-corner',
        frameColor: '#9C1F24',
        elements: [
          txt('dt-back-title', {
            text: 'CHƯƠNG TRÌNH ĐẠI HỘI',
            x: 14,
            y: 11,
            width: 72,
            height: 8,
            fontFamily: 'Playfair Display',
            fontSize: 22,
            fontWeight: 'bold',
            color: '#8F191E',
            letterSpacing: 1,
            zIndex: 10,
          }),
          img('dt-back-div', {
            src: INVITATION_CLIPART_PRESETS[3].src,
            label: 'Hoa văn phân cách',
            x: 26,
            y: 19,
            width: 48,
            height: 4.5,
            zIndex: 9,
          }),
          txt('dt-back-agenda', {
            text: '07:30 – 08:00   Đón tiếp đại biểu, ổn định tổ chức\n08:00 – 08:30   Chào cờ, văn nghệ chào mừng & khai mạc\n08:30 – 09:45   Báo cáo tổng kết & phương hướng nhiệm kỳ mới\n09:45 – 10:30   Thảo luận, đóng góp ý kiến & bầu Ban Chấp hành\n10:30 – 11:15   Khen thưởng tập thể, cá nhân tiêu biểu\n11:15 – 12:30   Bế mạc & Tiệc giao lưu thân mật',
            x: 12,
            y: 26,
            width: 76,
            height: 42,
            fontFamily: 'Be Vietnam Pro',
            fontSize: 13,
            textAlign: 'left',
            color: '#2B1F1A',
            lineHeight: 1.85,
            zIndex: 11,
          }),
          txt('dt-back-note', {
            text: 'Lưu ý: Đề nghị Quý đại biểu có mặt trước 15 phút để điểm danh.\nLiên hệ Ban Tổ chức: 028 3824 5252 · vanphong@thns52.vn',
            x: 12,
            y: 74,
            width: 76,
            height: 12,
            fontFamily: 'Tinos',
            fontSize: 13,
            fontStyle: 'italic',
            color: '#6B4226',
            lineHeight: 1.55,
            zIndex: 12,
          }),
        ],
      };
    },
  },
  {
    id: 'hanh-chinh-giay-moi',
    name: 'Giấy Mời Cơ Quan Hành Chính',
    category: 'hanh-chinh',
    summary: 'Chuẩn thể thức giấy mời hành chính, nền hoa sen kem trang nhã',
    defaultPaperSize: 'A5',
    defaultOrientation: 'portrait',
    defaultSideMode: 'single',
    buildFront: (orientation = 'portrait') => {
      if (orientation === 'landscape') {
        return {
          backgroundColor: '#FAF6EC',
          backgroundPresetId: 'bg-hanh-chinh',
          backgroundOpacity: 1,
          overlayColor: '#FFFFFF',
          overlayOpacity: 0.14,
          frameId: 'classic-double',
          frameColor: '#9B7531',
          elements: [
            txt('hc-org-left', {
              text: 'ỦY BAN NHÂN DÂN QUẬN 1\nVĂN PHÒNG ĐIỀU HÀNH\nSố: 18/GM-VP',
              x: 10,
              y: 12.5,
              width: 36,
              height: 12,
              fontFamily: 'Tinos',
              fontSize: 10.5,
              fontWeight: 'bold',
              color: '#1E293B',
              lineHeight: 1.3,
              zIndex: 10,
            }),
            txt('hc-org-right', {
              text: 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM\nĐộc lập – Tự do – Hạnh phúc\nTP. Hồ Chí Minh, ngày 26/11/2026',
              x: 49,
              y: 12.5,
              width: 41,
              height: 12,
              fontFamily: 'Tinos',
              fontSize: 10.5,
              fontWeight: 'bold',
              color: '#1E293B',
              lineHeight: 1.3,
              zIndex: 11,
            }),
            txt('hc-title', {
              text: 'GIẤY MỜI',
              x: 18,
              y: 25,
              width: 64,
              height: 9,
              fontFamily: 'Tinos',
              fontSize: 24,
              fontWeight: 'bold',
              color: '#8C1D18',
              lineHeight: 1.15,
              letterSpacing: 1.5,
              zIndex: 12,
            }),
            txt('hc-subject', {
              text: 'V/v tham dự Hội nghị triển khai kế hoạch chuyển đổi số năm 2026',
              x: 12,
              y: 33.5,
              width: 76,
              height: 6.5,
              fontFamily: 'Tinos',
              fontSize: 12.5,
              fontWeight: 'bold',
              fontStyle: 'italic',
              color: '#1E293B',
              lineHeight: 1.3,
              zIndex: 13,
            }),
            txt('hc-body', {
              text: 'Kính gửi: ..............................................................\n\nThực hiện kế hoạch công tác năm 2026, Cơ quan trân trọng kính mời Quý cơ quan, đơn vị đến tham dự Hội nghị với nội dung sau:\n\n1. Thành phần: Đại diện Lãnh đạo đơn vị và cán bộ phụ trách.\n2. Thời gian: 08 giờ 30, Thứ Năm, ngày 03 tháng 12 năm 2026.\n3. Địa điểm: Phòng họp A2, Trụ sở Cơ quan, Số 52 Nguyễn Trãi.\n\nĐề nghị Quý đại biểu sắp xếp thời gian tham dự đầy đủ, đúng giờ.',
              x: 10.5,
              y: 40,
              width: 79,
              height: 33,
              fontFamily: 'Tinos',
              fontSize: 11.5,
              textAlign: 'left',
              color: '#1E293B',
              lineHeight: 1.4,
              zIndex: 14,
            }),
            txt('hc-recipients', {
              text: 'Nơi nhận:\n- Như trên;\n- Lưu: VT, HC.',
              x: 10.5,
              y: 73.5,
              width: 34,
              height: 13,
              fontFamily: 'Tinos',
              fontSize: 10.5,
              fontStyle: 'italic',
              textAlign: 'left',
              color: '#334155',
              lineHeight: 1.35,
              zIndex: 15,
            }),
            txt('hc-signer', {
              text: 'TL. GIÁM ĐỐC\nCHÁNH VĂN PHÒNG\n\n\nNguyễn Minh Quân',
              x: 52,
              y: 72.5,
              width: 38,
              height: 15,
              fontFamily: 'Tinos',
              fontSize: 10.5,
              fontWeight: 'bold',
              color: '#1E293B',
              lineHeight: 1.22,
              zIndex: 16,
            }),
          ],
        };
      }

      return {
        backgroundColor: '#FAF6EC',
        backgroundPresetId: 'bg-hanh-chinh',
        backgroundOpacity: 1,
        overlayColor: '#FFFFFF',
        overlayOpacity: 0.14,
        frameId: 'classic-double',
        frameColor: '#9B7531',
        elements: [
          txt('hc-org-left', {
            text: 'ỦY BAN NHÂN DÂN QUẬN 1\nVĂN PHÒNG ĐIỀU HÀNH\nSố: 18/GM-VP',
            x: 9,
            y: 9,
            width: 40,
            height: 11,
            fontFamily: 'Tinos',
            fontSize: 11.5,
            fontWeight: 'bold',
            color: '#1E293B',
            lineHeight: 1.35,
            zIndex: 10,
          }),
          txt('hc-org-right', {
            text: 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM\nĐộc lập – Tự do – Hạnh phúc\nTP. Hồ Chí Minh, ngày 26/11/2026',
            x: 49,
            y: 9,
            width: 42,
            height: 11,
            fontFamily: 'Tinos',
            fontSize: 11.5,
            fontWeight: 'bold',
            color: '#1E293B',
            lineHeight: 1.35,
            zIndex: 11,
          }),
          txt('hc-title', {
            text: 'GIẤY MỜI',
            x: 15,
            y: 23,
            width: 70,
            height: 8,
            fontFamily: 'Tinos',
            fontSize: 28,
            fontWeight: 'bold',
            color: '#8C1D18',
            letterSpacing: 1.5,
            zIndex: 12,
          }),
          txt('hc-subject', {
            text: 'V/v tham dự Hội nghị triển khai kế hoạch chuyển đổi số năm 2026',
            x: 12,
            y: 31,
            width: 76,
            height: 7,
            fontFamily: 'Tinos',
            fontSize: 14,
            fontWeight: 'bold',
            fontStyle: 'italic',
            color: '#1E293B',
            lineHeight: 1.4,
            zIndex: 13,
          }),
          txt('hc-body', {
            text: 'Kính gửi: ..............................................................\n\nThực hiện kế hoạch công tác năm 2026, Cơ quan trân trọng kính mời Quý cơ quan, đơn vị đến tham dự Hội nghị với nội dung sau:\n\n1. Thành phần: Đại diện Lãnh đạo đơn vị và cán bộ phụ trách.\n2. Thời gian: 08 giờ 30, Thứ Năm, ngày 03 tháng 12 năm 2026.\n3. Địa điểm: Phòng họp A2, Trụ sở Cơ quan, Số 52 Nguyễn Trãi.\n\nĐề nghị Quý đại biểu sắp xếp thời gian tham dự đầy đủ, đúng giờ.',
            x: 11,
            y: 38.5,
            width: 78,
            height: 38.5,
            fontFamily: 'Tinos',
            fontSize: 13,
            textAlign: 'left',
            color: '#1E293B',
            lineHeight: 1.5,
            zIndex: 14,
          }),
          txt('hc-recipients', {
            text: 'Nơi nhận:\n- Như trên;\n- Lưu: VT, HC.',
            x: 11,
            y: 77,
            width: 34,
            height: 12,
            fontFamily: 'Tinos',
            fontSize: 11.5,
            fontStyle: 'italic',
            textAlign: 'left',
            color: '#334155',
            lineHeight: 1.4,
            zIndex: 15,
          }),
          txt('hc-signer', {
            text: 'TL. GIÁM ĐỐC\nCHÁNH VĂN PHÒNG\n\n\nNguyễn Minh Quân',
            x: 49,
            y: 76,
            width: 40,
            height: 16,
            fontFamily: 'Tinos',
            fontSize: 12.5,
            fontWeight: 'bold',
            color: '#1E293B',
            lineHeight: 1.35,
            zIndex: 16,
          }),
        ],
      };
    },
    buildBack: (orientation = 'portrait') => ({
      backgroundColor: '#FAF6EC',
      backgroundPresetId: 'bg-ivory-cream',
      backgroundOpacity: 1,
      overlayColor: '#FFFFFF',
      overlayOpacity: 0,
      frameId: 'classic-double',
      frameColor: '#9B7531',
      elements:
        orientation === 'landscape'
          ? [
              txt('hc-back-title', {
                text: 'NỘI DUNG & TÀI LIỆU CHUẨN BỊ',
                x: 10,
                y: 14,
                width: 80,
                height: 9,
                fontFamily: 'Tinos',
                fontSize: 18,
                fontWeight: 'bold',
                color: '#8C1D18',
                zIndex: 10,
              }),
              txt('hc-back-body', {
                text: '1. Báo cáo tóm tắt tình hình thực hiện nhiệm vụ quý IV/2026.\n2. Đề xuất kiến nghị của đơn vị gửi về Ban Tổ chức trước 16h00 ngày 01/12/2026.\n3. Đại biểu mang theo Giấy mời khi vào cổng và đăng ký tài liệu tại bàn lễ tân.\n\nĐầu mối hỗ trợ: Ông Trần Văn Hải · Điện thoại: 028 3824 5252',
                x: 10,
                y: 26,
                width: 80,
                height: 54,
                fontFamily: 'Tinos',
                fontSize: 13.5,
                textAlign: 'left',
                color: '#1E293B',
                lineHeight: 1.75,
                zIndex: 11,
              }),
            ]
          : [
              txt('hc-back-title', {
                text: 'NỘI DUNG & TÀI LIỆU CHUẨN BỊ',
                x: 12,
                y: 12,
                width: 76,
                height: 7,
                fontFamily: 'Tinos',
                fontSize: 18,
                fontWeight: 'bold',
                color: '#8C1D18',
                zIndex: 10,
              }),
              txt('hc-back-body', {
                text: '1. Báo cáo tóm tắt tình hình thực hiện nhiệm vụ quý IV/2026.\n2. Đề xuất kiến nghị của đơn vị gửi về Ban Tổ chức trước 16h00 ngày 01/12/2026.\n3. Đại biểu mang theo Giấy mời khi vào cổng và đăng ký tài liệu tại bàn lễ tân.\n\nĐầu mối hỗ trợ: Ông Trần Văn Hải · Điện thoại: 028 3824 5252',
                x: 12,
                y: 24,
                width: 76,
                height: 48,
                fontFamily: 'Tinos',
                fontSize: 14,
                textAlign: 'left',
                color: '#1E293B',
                lineHeight: 1.75,
                zIndex: 11,
              }),
            ],
    }),
  },
  {
    id: 'sinh-nhat-am-ap',
    name: 'Thiệp Mời Tiệc Sinh Nhật',
    category: 'sinh-nhat',
    summary: 'Nền hoa hồng đào màu nước & lá bạch đàn ấm áp, phong cách tinh tế',
    defaultPaperSize: 'A6',
    defaultOrientation: 'portrait',
    defaultSideMode: 'double',
    buildFront: (orientation = 'portrait') => {
      if (orientation === 'landscape') {
        return {
          backgroundColor: '#FFFBF5',
          backgroundPresetId: 'bg-sinh-nhat',
          backgroundOpacity: 1,
          overlayColor: '#FFFFFF',
          overlayOpacity: 0.05,
          frameId: 'none',
          frameColor: '#C58B3B',
          elements: [
            txt('sn-kicker', {
              text: 'TRÂN TRỌNG KÍNH MỜI',
              x: 23,
              y: 14,
              width: 54,
              height: 6,
              fontFamily: 'Be Vietnam Pro',
              fontSize: 11.5,
              fontWeight: 'bold',
              color: '#5F7363',
              letterSpacing: 2,
              zIndex: 10,
            }),
            txt('sn-title', {
              text: 'Tiệc Sinh Nhật',
              x: 22,
              y: 20,
              width: 56,
              height: 15,
              fontFamily: 'Dancing Script',
              fontSize: 42,
              fontWeight: 'bold',
              lineHeight: 1.2,
              color: '#9A5B2F',
              zIndex: 11,
            }),
            txt('sn-name', {
              text: 'NGUYỄN MINH AN',
              x: 23,
              y: 36,
              width: 54,
              height: 8.5,
              fontFamily: 'Playfair Display',
              fontSize: 21,
              fontWeight: 'bold',
              color: '#2F3E34',
              letterSpacing: 1.5,
              zIndex: 12,
            }),
            txt('sn-msg', {
              text: 'Thân mời bạn và gia đình đến chung vui\ntrong bữa tiệc tối ấm cúng cùng chúng mình!',
              x: 23,
              y: 46,
              width: 54,
              height: 12,
              fontFamily: 'Be Vietnam Pro',
              fontSize: 12.5,
              color: '#4B5B50',
              lineHeight: 1.55,
              zIndex: 13,
            }),
            txt('sn-time', {
              text: '18:30 · Thứ Bảy, ngày 19/12/2026\nNhà hàng Sân Vườn Hoa Sen\nSố 88 Đường Lê Lợi, Quận 1, TP. HCM',
              x: 22,
              y: 60,
              width: 56,
              height: 21,
              fontFamily: 'Be Vietnam Pro',
              fontSize: 12.5,
              fontWeight: 'bold',
              color: '#2F3E34',
              lineHeight: 1.6,
              zIndex: 14,
            }),
          ],
        };
      }

      return {
        backgroundColor: '#FFFBF5',
        backgroundPresetId: 'bg-sinh-nhat',
        backgroundOpacity: 1,
        overlayColor: '#FFFFFF',
        overlayOpacity: 0.05,
        frameId: 'none',
        frameColor: '#C58B3B',
        elements: [
          txt('sn-kicker', {
            text: 'TRÂN TRỌNG KÍNH MỜI',
            x: 14,
            y: 24,
            width: 72,
            height: 5,
            fontFamily: 'Be Vietnam Pro',
            fontSize: 12,
            fontWeight: 'bold',
            color: '#5F7363',
            letterSpacing: 2,
            zIndex: 10,
          }),
          txt('sn-title', {
            text: 'Tiệc Sinh Nhật',
            x: 10,
            y: 30,
            width: 80,
            height: 12,
            fontFamily: 'Dancing Script',
            fontSize: 44,
            fontWeight: 'bold',
            color: '#9A5B2F',
            zIndex: 11,
          }),
          txt('sn-name', {
            text: 'NGUYỄN MINH AN',
            x: 14,
            y: 43,
            width: 72,
            height: 7,
            fontFamily: 'Playfair Display',
            fontSize: 22,
            fontWeight: 'bold',
            color: '#2F3E34',
            letterSpacing: 1.5,
            zIndex: 12,
          }),
          txt('sn-msg', {
            text: 'Thân mời bạn và gia đình đến chung vui\ntrong bữa tiệc tối ấm cúng cùng chúng mình!',
            x: 14,
            y: 51,
            width: 72,
            height: 9,
            fontFamily: 'Be Vietnam Pro',
            fontSize: 13,
            color: '#4B5B50',
            lineHeight: 1.55,
            zIndex: 13,
          }),
          txt('sn-time', {
            text: '18:30 · Thứ Bảy, ngày 19/12/2026\nNhà hàng Sân Vườn Hoa Sen\nSố 88 Đường Lê Lợi, Quận 1, TP. HCM',
            x: 12,
            y: 62,
            width: 76,
            height: 14,
            fontFamily: 'Be Vietnam Pro',
            fontSize: 13,
            fontWeight: 'bold',
            color: '#2F3E34',
            lineHeight: 1.6,
            zIndex: 14,
          }),
        ],
      };
    },
    buildBack: (orientation = 'portrait') => ({
      backgroundColor: '#FFFBF5',
      backgroundPresetId: 'bg-champagne-gold',
      backgroundOpacity: 1,
      overlayColor: '#FFFFFF',
      overlayOpacity: 0.1,
      frameId: 'festive-gold',
      frameColor: '#C58B3B',
      elements:
        orientation === 'landscape'
          ? [
              img('sn-back-cake', {
                src: INVITATION_CLIPART_PRESETS[4].src,
                label: 'Bánh sinh nhật',
                x: 44.5,
                y: 11,
                width: 11,
                height: 15,
                zIndex: 8,
              }),
              txt('sn-back-title', {
                text: 'Lịch trình buổi tiệc',
                x: 16,
                y: 26,
                width: 68,
                height: 12,
                fontFamily: 'Dancing Script',
                fontSize: 30,
                fontWeight: 'bold',
                color: '#9A5B2F',
                zIndex: 10,
              }),
              txt('sn-back-body', {
                text: '18:30 · Đón khách & Chụp ảnh kỷ niệm\n19:00 · Khai tiệc & Thổi nến chúc mừng\n20:00 · Mini game vui nhộn & Trao quà\n\nTrang phục gợi ý: Kem / Pastel / Trắng\nXác nhận tham dự: 0908 456 789',
                x: 16,
                y: 39,
                width: 68,
                height: 37,
                fontFamily: 'Be Vietnam Pro',
                fontSize: 12.5,
                color: '#3D342C',
                lineHeight: 1.65,
                zIndex: 11,
              }),
              txt('sn-back-thanks', {
                text: 'Hân hạnh được đón tiếp!',
                x: 20,
                y: 78,
                width: 60,
                height: 9,
                fontFamily: 'Playfair Display',
                fontSize: 15,
                fontStyle: 'italic',
                color: '#9A5B2F',
                zIndex: 12,
              }),
            ]
          : [
              img('sn-back-cake', {
                src: INVITATION_CLIPART_PRESETS[4].src,
                label: 'Bánh sinh nhật',
                x: 41,
                y: 12,
                width: 18,
                height: 13,
                zIndex: 8,
              }),
              txt('sn-back-title', {
                text: 'Lịch trình buổi tiệc',
                x: 14,
                y: 27,
                width: 72,
                height: 9,
                fontFamily: 'Dancing Script',
                fontSize: 32,
                fontWeight: 'bold',
                color: '#9A5B2F',
                zIndex: 10,
              }),
              txt('sn-back-body', {
                text: '18:30 · Đón khách & Chụp ảnh kỷ niệm\n19:00 · Khai tiệc & Thổi nến chúc mừng\n20:00 · Mini game vui nhộn & Trao quà\n\nTrang phục gợi ý: Kem / Pastel / Trắng\nXác nhận tham dự: 0908 456 789',
                x: 14,
                y: 39,
                width: 72,
                height: 36,
                fontFamily: 'Be Vietnam Pro',
                fontSize: 13,
                color: '#3D342C',
                lineHeight: 1.75,
                zIndex: 11,
              }),
              txt('sn-back-thanks', {
                text: 'Hân hạnh được đón tiếp!',
                x: 18,
                y: 78,
                width: 64,
                height: 7,
                fontFamily: 'Playfair Display',
                fontSize: 15,
                fontStyle: 'italic',
                color: '#9A5B2F',
                zIndex: 12,
              }),
            ],
    }),
  },
  {
    id: 'moi-hop-doanh-nghiep',
    name: 'Thư Mời Họp / Hội Nghị',
    category: 'moi-hop',
    summary: 'Phong cách doanh nghiệp hiện đại xanh ngọc – vàng đồng tối giản',
    defaultPaperSize: 'A5',
    defaultOrientation: 'portrait',
    defaultSideMode: 'double',
    buildFront: (orientation = 'portrait') => {
      if (orientation === 'landscape') {
        return {
          backgroundColor: '#F8FAF9',
          backgroundPresetId: 'bg-moi-hop',
          backgroundOpacity: 1,
          overlayColor: '#FFFFFF',
          overlayOpacity: 0.06,
          frameId: 'modern-minimal',
          frameColor: '#007E72',
          elements: [
            txt('mh-company', {
              text: 'CÔNG TY TNHH GIẢI PHÁP VĂN PHÒNG THNS52',
              x: 33,
              y: 11,
              width: 59,
              height: 6,
              fontFamily: 'Be Vietnam Pro',
              fontSize: 11,
              fontWeight: 'bold',
              textAlign: 'left',
              color: '#0D5C54',
              letterSpacing: 1,
              zIndex: 10,
            }),
            txt('mh-title', {
              text: 'THƯ MỜI HỌP',
              x: 33,
              y: 17.5,
              width: 59,
              height: 10.5,
              fontFamily: 'Playfair Display',
              fontSize: 27,
              fontWeight: 'bold',
              textAlign: 'left',
              color: '#132A2E',
              lineHeight: 1.15,
              letterSpacing: 1.5,
              zIndex: 11,
            }),
            txt('mh-topic', {
              text: 'HỌP TỔNG KẾT & TRIỂN KHAI KẾ HOẠCH QUÝ I/2027',
              x: 33,
              y: 28.5,
              width: 59,
              height: 7,
              fontFamily: 'Be Vietnam Pro',
              fontSize: 12,
              fontWeight: 'bold',
              textAlign: 'left',
              color: '#007E72',
              zIndex: 12,
            }),
            txt('mh-guest', {
              text: 'Kính mời: Anh/Chị .........................\nBộ phận / Chức vụ: .......................',
              x: 11,
              y: 44,
              width: 31,
              height: 16,
              fontFamily: 'Be Vietnam Pro',
              fontSize: 11,
              textAlign: 'left',
              color: '#1E293B',
              lineHeight: 1.65,
              zIndex: 13,
            }),
            txt('mh-info', {
              text: '• Thời gian: 09:00 – 11:30 · Thứ Sáu, 04/12/2026\n• Địa điểm: Phòng họp Executive Tầng 5 (Zoom: 852 026 5252)\n• Chủ trì: Ban Giám đốc Công ty\n• Nội dung chính:\n   1. Đánh giá tiến độ dự án & kết quả kinh doanh\n   2. Thống nhất chỉ tiêu KPI và ngân sách quý tới\n   3. Phân công đầu mối phối hợp các phòng ban',
              x: 43.5,
              y: 38.5,
              width: 37,
              height: 45,
              fontFamily: 'Be Vietnam Pro',
              fontSize: 10.5,
              textAlign: 'left',
              color: '#25393E',
              lineHeight: 1.52,
              zIndex: 14,
            }),
            txt('mh-footer', {
              text: 'Trân trọng kính mời Anh/Chị chuẩn bị tài liệu và tham dự đúng giờ.',
              x: 11,
              y: 66,
              width: 31,
              height: 16,
              fontFamily: 'Be Vietnam Pro',
              fontSize: 10.8,
              fontStyle: 'italic',
              textAlign: 'left',
              color: '#4B676D',
              lineHeight: 1.5,
              zIndex: 15,
            }),
          ],
        };
      }

      return {
        backgroundColor: '#F8FAF9',
        backgroundPresetId: 'bg-moi-hop',
        backgroundOpacity: 1,
        overlayColor: '#FFFFFF',
        overlayOpacity: 0.06,
        frameId: 'modern-minimal',
        frameColor: '#007E72',
        elements: [
          txt('mh-company', {
            text: 'CÔNG TY TNHH GIẢI PHÁP VĂN PHÒNG THNS52',
            x: 12,
            y: 13,
            width: 76,
            height: 6,
            fontFamily: 'Be Vietnam Pro',
            fontSize: 12,
            fontWeight: 'bold',
            color: '#0D5C54',
            letterSpacing: 1.2,
            zIndex: 10,
          }),
          txt('mh-title', {
            text: 'THƯ MỜI HỌP',
            x: 12,
            y: 22,
            width: 76,
            height: 9,
            fontFamily: 'Playfair Display',
            fontSize: 30,
            fontWeight: 'bold',
            color: '#132A2E',
            letterSpacing: 1.5,
            zIndex: 11,
          }),
          txt('mh-topic', {
            text: 'HỌP TỔNG KẾT & TRIỂN KHAI KẾ HOẠCH QUÝ I/2027',
            x: 12,
            y: 32,
            width: 76,
            height: 7,
            fontFamily: 'Be Vietnam Pro',
            fontSize: 13.5,
            fontWeight: 'bold',
            color: '#007E72',
            zIndex: 12,
          }),
          txt('mh-guest', {
            text: 'Kính mời: Anh/Chị .........................................................\nBộ phận / Chức vụ: .......................................................',
            x: 12,
            y: 41,
            width: 76,
            height: 9,
            fontFamily: 'Be Vietnam Pro',
            fontSize: 13,
            textAlign: 'left',
            color: '#1E293B',
            lineHeight: 1.65,
            zIndex: 13,
          }),
          txt('mh-info', {
            text: '• Thời gian: 09:00 – 11:30 · Thứ Sáu, ngày 04/12/2026\n• Địa điểm: Phòng họp Executive Tầng 5 (hoặc Zoom ID: 852 026 5252)\n• Chủ trì: Ban Giám đốc Công ty\n• Nội dung chính:\n   1. Đánh giá tiến độ dự án & kết quả kinh doanh\n   2. Thống nhất chỉ tiêu KPI và ngân sách quý tới\n   3. Phân công đầu mối phối hợp giữa các phòng ban',
            x: 12,
            y: 52,
            width: 76,
            height: 29,
            fontFamily: 'Be Vietnam Pro',
            fontSize: 12.5,
            textAlign: 'left',
            color: '#25393E',
            lineHeight: 1.65,
            zIndex: 14,
          }),
          txt('mh-footer', {
            text: 'Trân trọng kính mời Anh/Chị chuẩn bị tài liệu và tham dự đúng giờ.',
            x: 12,
            y: 83,
            width: 76,
            height: 6,
            fontFamily: 'Be Vietnam Pro',
            fontSize: 12,
            fontStyle: 'italic',
            color: '#4B676D',
            zIndex: 15,
          }),
        ],
      };
    },
    buildBack: (orientation = 'portrait') => ({
      backgroundColor: '#F1F8F7',
      backgroundGradient: 'linear-gradient(160deg, #FFFFFF 0%, #E7F4F2 100%)',
      backgroundPresetId: 'bg-teal-clean',
      backgroundOpacity: 1,
      overlayColor: '#FFFFFF',
      overlayOpacity: 0,
      frameId: 'modern-minimal',
      frameColor: '#007E72',
      elements:
        orientation === 'landscape'
          ? [
              txt('mh-back-title', {
                text: 'TÀI LIỆU & LƯU Ý CUỘC HỌP',
                x: 10,
                y: 14,
                width: 80,
                height: 9,
                fontFamily: 'Be Vietnam Pro',
                fontSize: 18,
                fontWeight: 'bold',
                textAlign: 'left',
                color: '#0D5C54',
                zIndex: 10,
              }),
              txt('mh-back-list', {
                text: '1. Báo cáo số liệu phòng ban gửi trước 17:00 ngày 03/12/2026.\n2. Mang theo máy tính cá nhân để cập nhật kế hoạch trực tiếp.\n3. Trường hợp công tác xa, vui lòng xác nhận tham dự trực tuyến với Thư ký.\n\nThư ký cuộc họp: Phạm Thị Ngọc Anh\nEmail: thuky@thns52.vn · Hotline: 028 3824 5252',
                x: 10,
                y: 26,
                width: 80,
                height: 56,
                fontFamily: 'Be Vietnam Pro',
                fontSize: 13,
                textAlign: 'left',
                color: '#25393E',
                lineHeight: 1.75,
                zIndex: 11,
              }),
            ]
          : [
              txt('mh-back-title', {
                text: 'TÀI LIỆU & LƯU Ý CUỘC HỌP',
                x: 12,
                y: 12,
                width: 76,
                height: 7,
                fontFamily: 'Be Vietnam Pro',
                fontSize: 18,
                fontWeight: 'bold',
                color: '#0D5C54',
                zIndex: 10,
              }),
              txt('mh-back-list', {
                text: '1. Báo cáo số liệu phòng ban gửi trước 17:00 ngày 03/12/2026.\n2. Mang theo máy tính cá nhân để cập nhật kế hoạch trực tiếp.\n3. Trường hợp công tác xa, vui lòng xác nhận tham dự trực tuyến với Thư ký.\n\nThư ký cuộc họp: Phạm Thị Ngọc Anh\nEmail: thuky@thns52.vn · Hotline: 028 3824 5252',
                x: 12,
                y: 25,
                width: 76,
                height: 45,
                fontFamily: 'Be Vietnam Pro',
                fontSize: 13,
                textAlign: 'left',
                color: '#25393E',
                lineHeight: 1.75,
                zIndex: 11,
              }),
            ],
    }),
  },
  {
    id: 'tiec-tri-an-tat-nien',
    name: 'Thiệp Tiệc Tất Niên / Khai Trương',
    category: 'doan-the',
    summary: 'Nền đỏ lễ hội khung vàng kim sang trọng cho sự kiện & gala',
    defaultPaperSize: 'A5',
    defaultOrientation: 'landscape',
    defaultSideMode: 'double',
    buildFront: (orientation = 'landscape') => {
      if (orientation === 'portrait') {
        return {
          backgroundColor: '#7F161D',
          backgroundGradient: 'linear-gradient(155deg, #8F1B22 0%, #6A1016 55%, #4F0A10 100%)',
          backgroundPresetId: 'bg-festive-red',
          backgroundOpacity: 1,
          overlayColor: '#000000',
          overlayOpacity: 0,
          frameId: 'royal-ornate',
          frameColor: '#E5B95C',
          elements: [
            img('tt-stars', {
              src: INVITATION_CLIPART_PRESETS[5].src,
              label: 'Ngôi sao lễ hội',
              x: 40,
              y: 11,
              width: 20,
              height: 9.5,
              zIndex: 8,
            }),
            txt('tt-kicker', {
              text: 'TRÂN TRỌNG KÍNH MỜI QUÝ ĐỐI TÁC & KHÁCH HÀNG',
              x: 12,
              y: 23,
              width: 76,
              height: 6.5,
              fontFamily: 'Be Vietnam Pro',
              fontSize: 11.5,
              fontWeight: 'bold',
              color: '#F5D88E',
              letterSpacing: 1.4,
              zIndex: 10,
            }),
            txt('tt-title', {
              text: 'TIỆC TRI ÂN & TẤT NIÊN 2026',
              x: 10,
              y: 31,
              width: 80,
              height: 14,
              fontFamily: 'Playfair Display',
              fontSize: 30,
              fontWeight: 'bold',
              color: '#FFF6DC',
              lineHeight: 1.25,
              letterSpacing: 1.2,
              zIndex: 11,
            }),
            txt('tt-guest', {
              text: 'Kính mời: Ông/Bà .............................................',
              x: 12,
              y: 48,
              width: 76,
              height: 8,
              fontFamily: 'Tinos',
              fontSize: 14,
              fontStyle: 'italic',
              color: '#FCE8B6',
              zIndex: 12,
            }),
            txt('tt-details', {
              text: '18:00 · Thứ Bảy, ngày 26/12/2026\nTrung tâm Hội nghị Diamond Hall\nSố 120 Lê Duẩn, Quận 1, TP. HCM',
              x: 12,
              y: 58,
              width: 76,
              height: 14,
              fontFamily: 'Be Vietnam Pro',
              fontSize: 13,
              fontWeight: 'bold',
              color: '#FFFFFF',
              lineHeight: 1.6,
              zIndex: 13,
            }),
            txt('tt-footer', {
              text: 'Sự hiện diện của Quý vị là niềm vinh hạnh lớn của chúng tôi!',
              x: 14,
              y: 76,
              width: 72,
              height: 8,
              fontFamily: 'Tinos',
              fontSize: 13,
              fontStyle: 'italic',
              color: '#F5D88E',
              zIndex: 14,
            }),
          ],
        };
      }

      return {
        backgroundColor: '#7F161D',
        backgroundGradient: 'linear-gradient(155deg, #8F1B22 0%, #6A1016 55%, #4F0A10 100%)',
        backgroundPresetId: 'bg-festive-red',
        backgroundOpacity: 1,
        overlayColor: '#000000',
        overlayOpacity: 0,
        frameId: 'royal-ornate',
        frameColor: '#E5B95C',
        elements: [
          img('tt-stars', {
            src: INVITATION_CLIPART_PRESETS[5].src,
            label: 'Ngôi sao lễ hội',
            x: 43,
            y: 10,
            width: 14,
            height: 12,
            zIndex: 8,
          }),
          txt('tt-kicker', {
            text: 'TRÂN TRỌNG KÍNH MỜI QUÝ ĐỐI TÁC & KHÁCH HÀNG',
            x: 12,
            y: 23.5,
            width: 76,
            height: 7,
            fontFamily: 'Be Vietnam Pro',
            fontSize: 11.5,
            fontWeight: 'bold',
            color: '#F5D88E',
            letterSpacing: 1.6,
            zIndex: 10,
          }),
          txt('tt-title', {
            text: 'TIỆC TRI ÂN & TẤT NIÊN 2026',
            x: 10,
            y: 32.5,
            width: 80,
            height: 13,
            fontFamily: 'Playfair Display',
            fontSize: 28,
            fontWeight: 'bold',
            color: '#FFF6DC',
            letterSpacing: 1.2,
            zIndex: 11,
          }),
          txt('tt-guest', {
            text: 'Kính mời: Ông/Bà ....................................................................',
            x: 14,
            y: 48.5,
            width: 72,
            height: 8.5,
            fontFamily: 'Tinos',
            fontSize: 14,
            fontStyle: 'italic',
            color: '#FCE8B6',
            zIndex: 12,
          }),
          txt('tt-details', {
            text: '18:00 · Thứ Bảy, ngày 26/12/2026  |  Trung tâm Hội nghị Diamond Hall · Số 120 Lê Duẩn, Q.1',
            x: 10,
            y: 60,
            width: 80,
            height: 12,
            fontFamily: 'Be Vietnam Pro',
            fontSize: 12.5,
            fontWeight: 'bold',
            color: '#FFFFFF',
            lineHeight: 1.5,
            zIndex: 13,
          }),
          txt('tt-footer', {
            text: 'Sự hiện diện của Quý vị là niềm vinh hạnh lớn của chúng tôi!',
            x: 14,
            y: 76,
            width: 72,
            height: 8.5,
            fontFamily: 'Tinos',
            fontSize: 13,
            fontStyle: 'italic',
            color: '#F5D88E',
            zIndex: 14,
          }),
        ],
      };
    },
    buildBack: (orientation = 'landscape') => ({
      backgroundColor: '#FAF5E8',
      backgroundGradient: 'linear-gradient(180deg, #FDFBF4 0%, #F5ECD8 100%)',
      backgroundPresetId: 'bg-ivory-cream',
      backgroundOpacity: 1,
      overlayColor: '#FFFFFF',
      overlayOpacity: 0,
      frameId: 'royal-ornate',
      frameColor: '#A6782B',
      elements:
        orientation === 'portrait'
          ? [
              txt('tt-back-title', {
                text: 'CHƯƠNG TRÌNH ĐÊM TIỆC',
                x: 12,
                y: 13,
                width: 76,
                height: 8,
                fontFamily: 'Playfair Display',
                fontSize: 22,
                fontWeight: 'bold',
                color: '#8F191E',
                zIndex: 10,
              }),
              txt('tt-back-body', {
                text: '18:00 · Đón khách, chụp ảnh thảm đỏ & thưởng thức tiệc nhẹ\n18:45 · Khai mạc, phát biểu tri ân & nâng ly chúc mừng năm mới\n19:30 · Khai tiệc chính, biểu diễn nghệ thuật & bốc thăm may mắn\n21:00 · Giao lưu kết nối & trao quà lưu niệm',
                x: 12,
                y: 26,
                width: 76,
                height: 50,
                fontFamily: 'Be Vietnam Pro',
                fontSize: 13.5,
                textAlign: 'left',
                color: '#2B1F1A',
                lineHeight: 1.85,
                zIndex: 11,
              }),
            ]
          : [
              txt('tt-back-title', {
                text: 'CHƯƠNG TRÌNH ĐÊM TIỆC',
                x: 14,
                y: 14,
                width: 72,
                height: 10,
                fontFamily: 'Playfair Display',
                fontSize: 22,
                fontWeight: 'bold',
                color: '#8F191E',
                zIndex: 10,
              }),
              txt('tt-back-body', {
                text: '18:00 · Đón khách, chụp ảnh thảm đỏ & thưởng thức tiệc nhẹ\n18:45 · Khai mạc, phát biểu tri ân & nâng ly chúc mừng năm mới\n19:30 · Khai tiệc chính, biểu diễn nghệ thuật & bốc thăm may mắn\n21:00 · Giao lưu kết nối & trao quà lưu niệm',
                x: 14,
                y: 30,
                width: 72,
                height: 46,
                fontFamily: 'Be Vietnam Pro',
                fontSize: 13,
                textAlign: 'left',
                color: '#2B1F1A',
                lineHeight: 1.85,
                zIndex: 11,
              }),
            ],
    }),
  },
];

export function createInvitationFromTemplate(
  templateId: string,
  overrides?: Partial<Pick<InvitationDesignRecord, 'paperSize' | 'orientation' | 'sideMode' | 'title'>>
): InvitationDesignRecord {
  const tpl = INVITATION_TEMPLATES.find((t) => t.id === templateId) ?? INVITATION_TEMPLATES[0];
  const orientation = overrides?.orientation ?? tpl.defaultOrientation;
  return {
    id: `inv-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
    templateId: tpl.id,
    title: overrides?.title ?? tpl.name,
    category: tpl.category,
    paperSize: overrides?.paperSize ?? tpl.defaultPaperSize,
    orientation,
    sideMode: overrides?.sideMode ?? tpl.defaultSideMode,
    front: tpl.buildFront(orientation),
    back: tpl.buildBack(orientation),
    updatedAt: Date.now(),
  };
}

function resolveTemplateForDesign(design: InvitationDesignRecord): InvitationTemplateSpec | null {
  if (design.templateId) {
    const exact = INVITATION_TEMPLATES.find((t) => t.id === design.templateId);
    if (exact) return exact;
  }
  const frontIds = new Set(design.front.elements.map((e) => e.id));
  for (const tpl of INVITATION_TEMPLATES) {
    const sample = tpl.buildFront(tpl.defaultOrientation);
    const matches = sample.elements.filter((e) => frontIds.has(e.id)).length;
    if (matches >= 2) return tpl;
  }
  return null;
}

export function reflowSideForOrientation(
  side: InvitationSideDesign,
  paperSize: InvitationPaperSize,
  fromOrientation: InvitationOrientation,
  toOrientation: InvitationOrientation,
  sourceBlueprint?: InvitationSideDesign,
  targetBlueprint?: InvitationSideDesign
): InvitationSideDesign {
  if (fromOrientation === toOrientation) return side;

  const fromDims = getInvitationPaperDimensions(paperSize, fromOrientation);
  const toDims = getInvitationPaperDimensions(paperSize, toOrientation);
  const aspectRatioFactor = fromDims.aspectRatio / toDims.aspectRatio;
  const imgScaleW = Math.sqrt(aspectRatioFactor);
  const imgScaleH = 1 / imgScaleW;

  const sourceMap = new Map<string, InvitationElement>(
    (sourceBlueprint?.elements ?? []).map((e) => [e.id, e])
  );
  const targetMap = new Map<string, InvitationElement>(
    (targetBlueprint?.elements ?? []).map((e) => [e.id, e])
  );

  const nextElements = side.elements.map((el): InvitationElement => {
    const targetEl = targetMap.get(el.id);
    if (targetEl && targetEl.type === el.type) {
      if (el.type === 'text' && targetEl.type === 'text') {
        const sourceEl = sourceMap.get(el.id);
        const userFontMultiplier =
          sourceEl && sourceEl.type === 'text' && sourceEl.fontSize > 0
            ? el.fontSize / sourceEl.fontSize
            : 1;
        const scaledFontSize = Math.max(
          9,
          Math.min(64, Number((targetEl.fontSize * userFontMultiplier).toFixed(1)))
        );
        return {
          ...el,
          x: targetEl.x,
          y: targetEl.y,
          width: targetEl.width,
          height: targetEl.height,
          fontSize: scaledFontSize,
          lineHeight: targetEl.lineHeight,
          textAlign: targetEl.textAlign,
        };
      }
      return {
        ...el,
        x: targetEl.x,
        y: targetEl.y,
        width: targetEl.width,
        height: targetEl.height,
      };
    }

    // Custom user-added element: preserve center & compensate aspect ratio cleanly
    const cx = el.x + el.width / 2;
    const cy = el.y + el.height / 2;

    if (el.type === 'image') {
      const nextW = el.width * imgScaleW;
      const nextH = el.height * imgScaleH;
      const clamped = clampElementBox({
        x: cx - nextW / 2,
        y: cy - nextH / 2,
        width: nextW,
        height: nextH,
      });
      return { ...el, ...clamped };
    }

    // Custom text box: widen slightly on Portrait, give more vertical breathing room on Landscape
    const isToLandscape = toOrientation === 'landscape';
    const nextW = Math.min(84, el.width * (isToLandscape ? 0.88 : 1.14));
    const nextH = Math.min(72, el.height * (isToLandscape ? 1.18 : 0.85));
    const clamped = clampElementBox({
      x: cx - nextW / 2,
      y: cy - nextH / 2,
      width: nextW,
      height: nextH,
    });
    return { ...el, ...clamped };
  });

  return {
    ...side,
    elements: nextElements,
  };
}

export function reflowDesignForOrientation(
  design: InvitationDesignRecord,
  nextOrientation: InvitationOrientation
): InvitationDesignRecord {
  if (design.orientation === nextOrientation) return design;

  const tpl = resolveTemplateForDesign(design);
  const fromOrientation = design.orientation;

  return {
    ...design,
    templateId: design.templateId ?? tpl?.id,
    orientation: nextOrientation,
    front: reflowSideForOrientation(
      design.front,
      design.paperSize,
      fromOrientation,
      nextOrientation,
      tpl?.buildFront(fromOrientation),
      tpl?.buildFront(nextOrientation)
    ),
    back: reflowSideForOrientation(
      design.back,
      design.paperSize,
      fromOrientation,
      nextOrientation,
      tpl?.buildBack(fromOrientation),
      tpl?.buildBack(nextOrientation)
    ),
    updatedAt: Date.now(),
  };
}

export interface ElementBox {
  x: number;
  y: number;
  width: number;
  height: number;
}

export type ResizeHandle = 'nw' | 'n' | 'ne' | 'e' | 'se' | 's' | 'sw' | 'w';

const MIN_BOX_W = 8;
const MIN_BOX_H = 4;

export function clampElementBox(box: ElementBox): ElementBox {
  const width = Math.max(MIN_BOX_W, Math.min(100, box.width));
  const height = Math.max(MIN_BOX_H, Math.min(100, box.height));
  const x = Math.max(0, Math.min(100 - width, box.x));
  const y = Math.max(0, Math.min(100 - height, box.y));
  return {
    x: Number(x.toFixed(2)),
    y: Number(y.toFixed(2)),
    width: Number(width.toFixed(2)),
    height: Number(height.toFixed(2)),
  };
}

export function applyElementDrag(
  box: ElementBox,
  deltaXPct: number,
  deltaYPct: number,
  snapThresholdPct = 1.4
): ElementBox & { snappedX: boolean; snappedY: boolean } {
  let nextX = box.x + deltaXPct;
  let nextY = box.y + deltaYPct;
  let snappedX = false;
  let snappedY = false;

  const centerX = nextX + box.width / 2;
  if (Math.abs(centerX - 50) <= snapThresholdPct) {
    nextX = 50 - box.width / 2;
    snappedX = true;
  }

  const centerY = nextY + box.height / 2;
  if (Math.abs(centerY - 50) <= snapThresholdPct) {
    nextY = 50 - box.height / 2;
    snappedY = true;
  }

  const clamped = clampElementBox({
    x: nextX,
    y: nextY,
    width: box.width,
    height: box.height,
  });

  return { ...clamped, snappedX, snappedY };
}

export function applyElementResize(
  box: ElementBox,
  handle: ResizeHandle,
  deltaXPct: number,
  deltaYPct: number
): ElementBox {
  let left = box.x;
  let top = box.y;
  let right = box.x + box.width;
  let bottom = box.y + box.height;

  if (handle.includes('e')) {
    right = Math.min(100, Math.max(left + MIN_BOX_W, right + deltaXPct));
  }
  if (handle.includes('w')) {
    left = Math.max(0, Math.min(right - MIN_BOX_W, left + deltaXPct));
  }
  if (handle.includes('s')) {
    bottom = Math.min(100, Math.max(top + MIN_BOX_H, bottom + deltaYPct));
  }
  if (handle.includes('n')) {
    top = Math.max(0, Math.min(bottom - MIN_BOX_H, top + deltaYPct));
  }

  return clampElementBox({
    x: left,
    y: top,
    width: right - left,
    height: bottom - top,
  });
}

export function getNextZIndex(elements: InvitationElement[]): number {
  if (elements.length === 0) return 10;
  return Math.max(...elements.map((el) => el.zIndex)) + 1;
}

export function createNewTextElement(
  elements: InvitationElement[],
  overrides?: Partial<InvitationTextElement>
): InvitationTextElement {
  return {
    id: `txt-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
    type: 'text',
    text: 'Nhập nội dung mới tại đây',
    x: 20,
    y: 44,
    width: 60,
    height: 10,
    rotation: 0,
    zIndex: getNextZIndex(elements),
    opacity: 1,
    fontFamily: 'Be Vietnam Pro',
    fontSize: 16,
    fontWeight: 'bold',
    fontStyle: 'normal',
    textDecoration: 'none',
    textAlign: 'center',
    color: '#1E293B',
    lineHeight: 1.45,
    letterSpacing: 0,
    ...overrides,
  };
}

export function createNewImageElement(
  elements: InvitationElement[],
  src: string,
  label: string,
  overrides?: Partial<InvitationImageElement>
): InvitationImageElement {
  return {
    id: `img-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
    type: 'image',
    src,
    label,
    x: 36,
    y: 36,
    width: 28,
    height: 20,
    rotation: 0,
    zIndex: getNextZIndex(elements),
    opacity: 1,
    objectFit: 'contain',
    borderRadius: 0,
    ...overrides,
  };
}

export function duplicateInvitationElement(
  elements: InvitationElement[],
  targetId: string
): { nextElements: InvitationElement[]; createdId: string | null } {
  const srcEl = elements.find((e) => e.id === targetId);
  if (!srcEl) return { nextElements: elements, createdId: null };
  const clamped = clampElementBox({
    x: srcEl.x + 3,
    y: srcEl.y + 3,
    width: srcEl.width,
    height: srcEl.height,
  });
  const createdId = `${srcEl.type}-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`;
  const copy: InvitationElement = {
    ...srcEl,
    ...clamped,
    id: createdId,
    zIndex: getNextZIndex(elements),
  };
  return { nextElements: [...elements, copy], createdId };
}

export function reorderElementLayer(
  elements: InvitationElement[],
  targetId: string,
  direction: 'up' | 'down' | 'front' | 'back'
): InvitationElement[] {
  const sorted = [...elements].sort((a, b) => a.zIndex - b.zIndex);
  const idx = sorted.findIndex((e) => e.id === targetId);
  if (idx < 0) return elements;

  const [item] = sorted.splice(idx, 1);
  if (direction === 'front') {
    sorted.push(item);
  } else if (direction === 'back') {
    sorted.unshift(item);
  } else if (direction === 'up') {
    sorted.splice(Math.min(sorted.length, idx + 1), 0, item);
  } else {
    sorted.splice(Math.max(0, idx - 1), 0, item);
  }

  return sorted.map((el, i) => ({ ...el, zIndex: i + 1 }));
}

export const BACKGROUND_LAYER_ID = '__background__';

export const DEFAULT_BACKGROUND_TRANSFORM: BackgroundImageTransform = {
  x: 0,
  y: 0,
  width: 100,
  height: 100,
  objectFit: 'cover',
};

const MIN_BG_SIZE = 15;
const MAX_BG_SIZE = 250;
const MIN_BG_VISIBLE_PCT = 10;

export function getResolvedBackgroundTransform(
  side: Pick<InvitationSideDesign, 'backgroundTransform'>
): BackgroundImageTransform {
  return side.backgroundTransform
    ? clampBackgroundTransform(side.backgroundTransform)
    : { ...DEFAULT_BACKGROUND_TRANSFORM };
}

export function clampBackgroundTransform(
  transform: BackgroundImageTransform
): BackgroundImageTransform {
  const width = Math.max(MIN_BG_SIZE, Math.min(MAX_BG_SIZE, transform.width));
  const height = Math.max(MIN_BG_SIZE, Math.min(MAX_BG_SIZE, transform.height));
  const minX = MIN_BG_VISIBLE_PCT - width;
  const maxX = 100 - MIN_BG_VISIBLE_PCT;
  const minY = MIN_BG_VISIBLE_PCT - height;
  const maxY = 100 - MIN_BG_VISIBLE_PCT;
  const x = Math.max(minX, Math.min(maxX, transform.x));
  const y = Math.max(minY, Math.min(maxY, transform.y));

  return {
    x: Number(x.toFixed(2)),
    y: Number(y.toFixed(2)),
    width: Number(width.toFixed(2)),
    height: Number(height.toFixed(2)),
    objectFit: transform.objectFit ?? 'fill',
  };
}

/**
 * Computes an initial centered transform for an uploaded background/phôi so its
 * natural proportions are preserved without cropping or distortion while allowing
 * all 8 resize handles to stretch or scale it predictably.
 */
export function computeInitialBackgroundTransform(
  naturalWidth: number,
  naturalHeight: number,
  cardAspectRatio: number
): BackgroundImageTransform {
  if (
    !Number.isFinite(naturalWidth) ||
    !Number.isFinite(naturalHeight) ||
    !Number.isFinite(cardAspectRatio) ||
    naturalWidth <= 0 ||
    naturalHeight <= 0 ||
    cardAspectRatio <= 0
  ) {
    return { x: 0, y: 0, width: 100, height: 100, objectFit: 'fill' };
  }

  const imgRatio = naturalWidth / naturalHeight;
  let width = 100;
  let height = 100;

  if (Math.abs(imgRatio - cardAspectRatio) / cardAspectRatio > 0.015) {
    if (imgRatio > cardAspectRatio) {
      width = 100;
      height = (cardAspectRatio / imgRatio) * 100;
    } else {
      height = 100;
      width = (imgRatio / cardAspectRatio) * 100;
    }
  }

  return clampBackgroundTransform({
    x: (100 - width) / 2,
    y: (100 - height) / 2,
    width,
    height,
    objectFit: 'fill',
  });
}

export function applyBackgroundDrag(
  transform: BackgroundImageTransform,
  deltaXPct: number,
  deltaYPct: number,
  snapThresholdPct = 1.4
): BackgroundImageTransform & { snappedX: boolean; snappedY: boolean } {
  let nextX = transform.x + deltaXPct;
  let nextY = transform.y + deltaYPct;
  let snappedX = false;
  let snappedY = false;

  const centerX = nextX + transform.width / 2;
  if (Math.abs(centerX - 50) <= snapThresholdPct) {
    nextX = 50 - transform.width / 2;
    snappedX = true;
  } else if (Math.abs(nextX) <= snapThresholdPct) {
    nextX = 0;
  } else if (Math.abs(nextX + transform.width - 100) <= snapThresholdPct) {
    nextX = 100 - transform.width;
  }

  const centerY = nextY + transform.height / 2;
  if (Math.abs(centerY - 50) <= snapThresholdPct) {
    nextY = 50 - transform.height / 2;
    snappedY = true;
  } else if (Math.abs(nextY) <= snapThresholdPct) {
    nextY = 0;
  } else if (Math.abs(nextY + transform.height - 100) <= snapThresholdPct) {
    nextY = 100 - transform.height;
  }

  const clamped = clampBackgroundTransform({
    ...transform,
    x: nextX,
    y: nextY,
  });

  return { ...clamped, snappedX, snappedY };
}

export function applyBackgroundResize(
  transform: BackgroundImageTransform,
  handle: ResizeHandle,
  deltaXPct: number,
  deltaYPct: number
): BackgroundImageTransform {
  let left = transform.x;
  let top = transform.y;
  let right = transform.x + transform.width;
  let bottom = transform.y + transform.height;

  if (handle.includes('e')) {
    right = Math.min(left + MAX_BG_SIZE, Math.max(left + MIN_BG_SIZE, right + deltaXPct));
  }
  if (handle.includes('w')) {
    left = Math.max(right - MAX_BG_SIZE, Math.min(right - MIN_BG_SIZE, left + deltaXPct));
  }
  if (handle.includes('s')) {
    bottom = Math.min(top + MAX_BG_SIZE, Math.max(top + MIN_BG_SIZE, bottom + deltaYPct));
  }
  if (handle.includes('n')) {
    top = Math.max(bottom - MAX_BG_SIZE, Math.min(bottom - MIN_BG_SIZE, top + deltaYPct));
  }

  return clampBackgroundTransform({
    x: left,
    y: top,
    width: right - left,
    height: bottom - top,
    objectFit: transform.objectFit,
  });
}

export function scaleBackgroundTransform(
  transform: BackgroundImageTransform,
  factor: number
): BackgroundImageTransform {
  const cx = transform.x + transform.width / 2;
  const cy = transform.y + transform.height / 2;
  const nextW = Math.max(MIN_BG_SIZE, Math.min(MAX_BG_SIZE, transform.width * factor));
  const nextH = Math.max(MIN_BG_SIZE, Math.min(MAX_BG_SIZE, transform.height * factor));
  return clampBackgroundTransform({
    x: cx - nextW / 2,
    y: cy - nextH / 2,
    width: nextW,
    height: nextH,
    objectFit: transform.objectFit,
  });
}
