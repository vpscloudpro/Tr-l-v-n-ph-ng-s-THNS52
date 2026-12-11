import { DEFAULT_OUTFIT_OVERLAY_TRANSFORM } from './outfitOverlays';
import type {
  AppSettings,
  BackgroundSettings,
  BeautySettings,
  EyebrowToneId,
  LightingAdjustments,
  LipToneId,
  PaperId,
  PaperSize,
  PhotoEditState,
  PhotoSize,
  PrintCalibrationSettings,
  PrintLayout,
  PrinterProfile,
} from '../types/photobooth';

export const COMBO_PHOTO_SIZE_ID = 'combo-3x4-4x6';

export const COMBO_3X4_SIZE: PhotoSize = {
  id: '3x4',
  name: '3×4 cm',
  category: 'standard',
  widthMm: 30,
  heightMm: 40,
  note: 'Ảnh thẻ 3×4 cm trong Bộ ảnh thẻ',
};

export const COMBO_4X6_SIZE: PhotoSize = {
  id: '4x6',
  name: '4×6 cm',
  category: 'standard',
  widthMm: 40,
  heightMm: 60,
  note: 'Ảnh thẻ 4×6 cm nằm ngang trong Bộ ảnh thẻ',
};

export function isComboPhotoSize(
  size?: Partial<Pick<PhotoSize, 'id' | 'category'>> | null
): boolean {
  if (!size) return false;
  return size.id === COMBO_PHOTO_SIZE_ID || size.category === 'combo';
}

export const PHOTO_SIZE_PRESETS: PhotoSize[] = [
  {
    id: '2x3',
    name: '2×3 cm',
    category: 'standard',
    widthMm: 20,
    heightMm: 30,
    note: 'Thẻ học sinh, thẻ thư viện, hồ sơ nhỏ (mang tính hướng dẫn)',
  },
  {
    id: '3x4',
    name: '3×4 cm',
    category: 'standard',
    widthMm: 30,
    heightMm: 40,
    note: 'Hồ sơ xin việc, sơ yếu lý lịch, giấy tờ phổ thông tại Việt Nam',
  },
  {
    id: '4x6',
    name: '4×6 cm',
    category: 'standard',
    widthMm: 40,
    heightMm: 60,
    note: 'Bằng lái xe, hồ sơ công chức, thủ tục hành chính phổ biến',
  },
  {
    id: '5x5',
    name: '5×5 cm',
    category: 'standard',
    widthMm: 50,
    heightMm: 50,
    note: 'Khổ vuông 2×2 inch dùng cho nhiều mẫu visa quốc tế',
  },
  {
    id: COMBO_PHOTO_SIZE_ID,
    name: 'Bộ ảnh thẻ',
    category: 'combo',
    widthMm: 30,
    heightMm: 40,
    note: 'Kết hợp ảnh 3×4 cm và ảnh 4×6 cm nằm ngang trên cùng 1 trang giấy in (2 hoặc 4 ảnh 4×6 tùy khổ giấy)',
  },
  {
    id: 'visa-35x45',
    name: 'Ảnh visa (3.5×4.5 cm)',
    category: 'visa',
    widthMm: 35,
    heightMm: 45,
    note: 'Khổ tham khảo Schengen / Nhật / Hàn; từng đại sứ quán có quy chuẩn riêng',
  },
];

export const PAPER_SIZES: Record<PaperId, PaperSize> = {
  A6: {
    id: 'A6',
    name: 'Khổ A6',
    widthMm: 105,
    heightMm: 148,
    supportedInMvp: true,
    description: '105 × 148 mm · Phù hợp in ảnh thẻ tiết kiệm trên mọi máy in hỗ trợ khổ A6',
  },
  A5: {
    id: 'A5',
    name: 'Khổ A5',
    widthMm: 148,
    heightMm: 210,
    supportedInMvp: true,
    description: '148 × 210 mm · Gấp đôi A6, cân đối khi in nhiều ảnh thẻ',
  },
  A4: {
    id: 'A4',
    name: 'Khổ A4',
    widthMm: 210,
    heightMm: 297,
    supportedInMvp: true,
    description: '210 × 297 mm · Khổ giấy văn phòng / giấy ảnh phổ biến nhất',
  },
  '4x6in': {
    id: '4x6in',
    name: 'Khổ 4×6 inch',
    widthMm: 101.6,
    heightMm: 152.4,
    supportedInMvp: false,
    description: '101.6 × 152.4 mm · Kích thước riêng, không đồng nhất với A6',
  },
  '10x15cm': {
    id: '10x15cm',
    name: 'Khổ 10×15 cm',
    widthMm: 100,
    heightMm: 150,
    supportedInMvp: false,
    description: '100 × 150 mm · Kích thước giấy ảnh riêng, dự kiến mở rộng sau MVP',
  },
};

export const MVP_PAPER_IDS: PaperId[] = ['A6', 'A5', 'A4'];

export const ALL_PAPER_IDS: PaperId[] = ['A6', '10x15cm', '4x6in', 'A5', 'A4'];

export interface BackgroundPreset {
  id: string;
  name: string;
  color: string;
}

export const BACKGROUND_PRESETS: BackgroundPreset[] = [
  { id: 'white', name: 'Trắng chuẩn', color: '#FFFFFF' },
  { id: 'blue', name: 'Xanh dương', color: '#1F6FD6' },
  { id: 'sky', name: 'Xanh nhạt', color: '#CFE7F8' },
  { id: 'red', name: 'Đỏ', color: '#C62828' },
  { id: 'gray', name: 'Xám trung tính', color: '#DCE3E8' },
];

export interface OutfitPreset {
  id: string;
  name: string;
  description: string;
  promptDetail: string;
}

export const OUTFIT_PRESETS: OutfitPreset[] = [
  {
    id: 'white-shirt',
    name: 'Áo sơ mi trắng',
    description: 'Cổ bẻ gọn gàng, lịch sự',
    promptDetail: 'crisp formal white collared button-up dress shirt, neatly ironed, straight posture',
  },
  {
    id: 'black-vest',
    name: 'Vest đen',
    description: 'Vest đen + sơ mi trắng',
    promptDetail: 'tailored black formal suit jacket over a clean white collared shirt',
  },
  {
    id: 'navy-vest',
    name: 'Vest xanh navy',
    description: 'Vest xanh than chuyên nghiệp',
    promptDetail: 'tailored dark navy blue formal blazer suit over a crisp white shirt',
  },
  {
    id: 'gray-vest',
    name: 'Vest xám',
    description: 'Vest xám thanh lịch',
    promptDetail: 'tailored charcoal gray formal suit jacket over a clean white dress shirt',
  },
  {
    id: 'office',
    name: 'Trang phục công sở',
    description: 'Sơ mi hoặc blazer nhẹ',
    promptDetail: 'smart minimalist office attire with a clean neutral blazer and white inner blouse/shirt',
  },
  {
    id: 'custom',
    name: 'Tùy chọn',
    description: 'Mô tả trang phục mong muốn',
    promptDetail: '',
  },
];

export const DEFAULT_PRINTER_PROFILE: PrinterProfile = {
  id: 'browser-system-print',
  name: 'Hộp thoại in trình duyệt (Mọi máy in)',
  brand: 'Hệ thống',
  model: 'Trình duyệt / OS Print',
  connectionNote:
    'Khi bấm In ngay, ứng dụng mở hộp thoại in mặc định của trình duyệt để bạn chọn bất kỳ máy in nào (Wi-Fi, USB, AirPrint, Android Print) hoặc Lưu dưới dạng PDF.',
  recommendedPaperTypes: ['Giấy ảnh bóng (Glossy)', 'Giấy ảnh lụa / mờ A6, A5, A4'],
  defaultMarginMm: 5,
};

export const DEFAULT_LIGHTING: LightingAdjustments = {
  brightness: 0,
  contrast: 0,
  exposure: 0,
  saturation: 0,
  temperature: 0,
  highlights: 0,
  shadows: 0,
  sharpness: 12,
};

export const DEFAULT_BACKGROUND: BackgroundSettings = {
  enabled: false,
  color: '#FFFFFF',
  presetId: 'white',
  featherPx: 1.5,
  edgeShiftPx: 0,
  edgeCrispness: 55,
  decontaminate: 70,
  detailMode: 'high',
};

export interface BeautyTonePreset<TId extends string> {
  id: TId;
  name: string;
  swatch: string;
  rgb: [number, number, number];
}

export const LIP_TONE_PRESETS: BeautyTonePreset<LipToneId>[] = [
  { id: 'natural-rose', name: 'Hồng nhẹ', swatch: '#C95E72', rgb: [201, 94, 114] },
  { id: 'coral-peach', name: 'Cam đào', swatch: '#D66A5C', rgb: [214, 106, 92] },
  { id: 'classic-red', name: 'Đỏ trầm', swatch: '#A8323E', rgb: [168, 50, 62] },
];

export const EYEBROW_TONE_PRESETS: BeautyTonePreset<EyebrowToneId>[] = [
  { id: 'natural-black', name: 'Đen chuẩn', swatch: '#1F1D1B', rgb: [31, 29, 27] },
  { id: 'dark-brown', name: 'Nâu trầm', swatch: '#473124', rgb: [71, 49, 36] },
  { id: 'soft-gray', name: 'Xám khói', swatch: '#3B3F46', rgb: [59, 63, 70] },
];

export const DEFAULT_BEAUTY: BeautySettings = {
  intensity: 0,
  lipColor: 0,
  lipTone: 'natural-rose',
  eyebrowColor: 0,
  eyebrowTone: 'natural-black',
};

export const DEFAULT_EDIT_STATE: PhotoEditState = {
  crop: {
    zoom: 1,
    rotationDeg: 0,
    flipHorizontal: false,
    flipVertical: false,
    panX: 0,
    panY: 0,
    showGuides: true,
  },
  background: { ...DEFAULT_BACKGROUND },
  lighting: { ...DEFAULT_LIGHTING },
  beauty: { ...DEFAULT_BEAUTY },
  outfit: {
    gender: 'male',
    presetId: 'men-black-vest-tie',
    overlayEnabled: false,
    overlayPresetId: null,
    overlayTransform: { ...DEFAULT_OUTFIT_OVERLAY_TRANSFORM },
    customPrompt: '',
  },
  useAiOutfitResult: false,
};

export const DEFAULT_PRINT_LAYOUT: PrintLayout = {
  paperId: 'A6',
  orientation: 'portrait',
  quantity: 4,
  autoRotatePhoto: true,
  rotatePhoto90: false,
  marginMm: 5,
  gapXMm: 0.5,
  gapYMm: 0.5,
  showCutMarks: true,
  combo4x6Count: 2,
};

export const DEFAULT_CALIBRATION: PrintCalibrationSettings = {
  scaleX: 1,
  scaleY: 1,
  offsetXMm: 0,
  offsetYMm: 0,
};

export const DEFAULT_APP_SETTINGS: AppSettings = {
  theme: 'light',
  language: 'vi',
  defaultCamera: 'user',
  defaultBackgroundId: 'white',
  defaultPhotoSizeId: '3x4',
  defaultPaperId: 'A6',
  printerProfileId: DEFAULT_PRINTER_PROFILE.id,
  defaultMarginMm: 5,
  calibration: { ...DEFAULT_CALIBRATION },
  privacyAllowAiUpload: true,
};
