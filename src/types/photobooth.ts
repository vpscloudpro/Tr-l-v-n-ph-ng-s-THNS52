export type AppScreen =
  | 'home'
  | 'camera'
  | 'editor'
  | 'size'
  | 'layout'
  | 'export'
  | 'calibration'
  | 'photos'
  | 'settings';

export type EditorTab = 'align' | 'background' | 'lighting' | 'beauty' | 'outfit';

export type ThemeMode = 'light' | 'dark' | 'system';

export type CameraFacing = 'user' | 'environment';

export interface SourceImage {
  id: string;
  dataUrl: string;
  width: number;
  height: number;
  mimeType: string;
  fileName: string;
  capturedAt: number;
  sourceType: 'camera' | 'upload';
}

export interface LightingAdjustments {
  brightness: number; // -50..50
  contrast: number; // -50..50
  exposure: number; // -50..50
  saturation: number; // -50..50
  temperature: number; // -50..50
  highlights: number; // -50..50
  shadows: number; // -50..50
  sharpness: number; // 0..100
}

export interface BackgroundSettings {
  enabled: boolean;
  color: string;
  presetId: string;
  featherPx: number; // 0..8
  /** Morphological edge shift in px (-3 shrinks/removes halo, +3 expands fine hair) */
  edgeShiftPx?: number;
  /** Edge contrast / crispness (0..100) */
  edgeCrispness?: number;
  /** Color decontamination / background halo removal (0..100) */
  decontaminate?: number;
  /** High-detail guided matting vs fast segmentation */
  detailMode?: 'high' | 'fast';
  /** Optional raw PNG dataUrl of the foreground alpha mask (width x height stored in alpha channel) */
  maskDataUrl?: string;
  /** Clean auto-generated mask backup so manual brush edits can be reset cleanly */
  autoMaskDataUrl?: string;
  /** Method used to generate the mask */
  method?: 'mediapipe-multiclass' | 'mediapipe' | 'local-matting' | 'manual';
}

export type LipToneId = 'natural-rose' | 'coral-peach' | 'classic-red';

export type EyebrowToneId = 'natural-black' | 'dark-brown' | 'soft-gray';

export interface NormalizedPoint {
  x: number; // 0..1
  y: number; // 0..1
}

export interface FaceMakeupLandmarks {
  outerLips: NormalizedPoint[];
  innerLips: NormalizedPoint[];
  leftEyebrow: NormalizedPoint[];
  rightEyebrow: NormalizedPoint[];
}

export interface BeautySettings {
  intensity: number; // 0..100 (capped naturally inside processor)
  lipColor: number; // 0..100 natural lip tint intensity
  lipTone?: LipToneId;
  eyebrowColor: number; // 0..100 natural eyebrow color & definition intensity
  eyebrowTone?: EyebrowToneId;
}

export type OutfitGender = 'male' | 'female';

export interface OutfitOverlayTransform {
  offsetX: number; // -0.45..0.45 relative to canvas width
  offsetY: number; // -0.35..0.35 relative to canvas height
  scale: number; // 0.6..1.6 uniform scale
  widthScale: number; // 0.75..1.35 shoulder width scale
  heightScale: number; // 0.75..1.35 vertical height scale
  rotationDeg: number; // -15..15 shoulder tilt degrees
}

export interface OutfitAISettings {
  gender: OutfitGender;
  presetId: string;
  overlayEnabled: boolean;
  overlayPresetId: string | null;
  overlayTransform: OutfitOverlayTransform;
  customPrompt: string;
  appliedImageDataUrl?: string;
  appliedAt?: number;
  modelUsed?: string;
}

export interface CropTransform {
  zoom: number; // 1.0..3.0
  rotationDeg: number; // -45..45
  flipHorizontal: boolean; // Mirror left <-> right (fixes mirrored camera/selfie)
  flipVertical: boolean; // Flip top <-> bottom (fixes upside-down capture)
  panX: number; // -1..1 normalized offset relative to crop frame
  panY: number; // -1..1 normalized offset relative to crop frame
  showGuides: boolean;
}

export interface PhotoEditState {
  crop: CropTransform;
  background: BackgroundSettings;
  lighting: LightingAdjustments;
  beauty: BeautySettings;
  outfit: OutfitAISettings;
  /** Optional rendered portrait override from AI outfit step while preserving original source */
  useAiOutfitResult: boolean;
}

export interface PhotoSize {
  id: string;
  name: string;
  category: 'standard' | 'passport' | 'visa' | 'custom' | 'combo';
  widthMm: number;
  heightMm: number;
  note: string;
}

export type PaperId = 'A6' | 'A5' | 'A4' | '4x6in' | '10x15cm';

export interface PaperSize {
  id: PaperId;
  name: string;
  widthMm: number;
  heightMm: number;
  supportedInMvp: boolean;
  description: string;
}

export type PaperOrientation = 'portrait' | 'landscape';

export interface PrintLayout {
  paperId: PaperId;
  orientation: PaperOrientation;
  quantity: number;
  autoRotatePhoto: boolean;
  rotatePhoto90: boolean;
  marginMm: number;
  gapXMm: number;
  gapYMm: number;
  showCutMarks: boolean;
  /** Number of horizontal 4x6 cm photos per page when using Bộ ảnh thẻ (2 or 4 depending on paper size) */
  combo4x6Count?: 2 | 4;
}

export interface PlacedPhoto {
  index: number;
  pageIndex: number;
  row: number;
  col: number;
  xMm: number;
  yMm: number;
  widthMm: number;
  heightMm: number;
  rotated90: boolean;
  /** Identifies the photo format when a sheet mixes multiple sizes (e.g. Bộ ảnh thẻ) */
  sizeLabel?: '3×4' | '4×6';
}

export interface PrintPage {
  pageIndex: number;
  paperWidthMm: number;
  paperHeightMm: number;
  printableWidthMm: number;
  printableHeightMm: number;
  rows: number;
  cols: number;
  photos: PlacedPhoto[];
}

export interface PrintLayoutResult {
  paperWidthMm: number;
  paperHeightMm: number;
  photoWidthMm: number;
  photoHeightMm: number;
  rotated90: boolean;
  rowsPerPage: number;
  colsPerPage: number;
  capacityPerPage: number;
  totalPages: number;
  pages: PrintPage[];
  fits: boolean;
  errorMessage?: string;
  isCombo?: boolean;
  combo4x6CountPerPage?: number;
  combo3x4CountPerPage?: number;
  supportedCombo4x6Counts?: Array<2 | 4>;
}

export interface PrinterProfile {
  id: string;
  name: string;
  brand: string;
  model: string;
  connectionNote: string;
  recommendedPaperTypes: string[];
  defaultMarginMm: number;
}

export interface PrintCalibrationSettings {
  scaleX: number; // multiplier around 1.0 (e.g. 1.005)
  scaleY: number;
  offsetXMm: number; // -10..10
  offsetYMm: number; // -10..10
  lastMeasured100MmX?: number;
  lastMeasured30x40W?: number;
  lastMeasured30x40H?: number;
  updatedAt?: number;
}

export interface ExportSettings {
  format: 'png' | 'jpeg' | 'pdf';
  quality: number; // 0.7..1.0
  scope: 'single' | 'sheet';
}

export interface PhotoProject {
  version: 1;
  id: string;
  name: string;
  createdAt: number;
  updatedAt: number;
  sourceImage: SourceImage;
  editState: PhotoEditState;
  photoSize: PhotoSize;
  printLayout: PrintLayout;
  /** Cached high-res cropped photo data URL (optional, regenerated on export if needed) */
  editedDataUrl?: string;
  thumbnailDataUrl?: string;
}

export type FaceStatusCode =
  | 'ready'
  | 'center'
  | 'straighten'
  | 'closer'
  | 'low-light'
  | 'no-face'
  | 'multi-face';

export interface FaceAnalysisResult {
  faceCount: number;
  faceBox?: {
    x: number; // 0..1 normalized
    y: number;
    width: number;
    height: number;
  };
  leftEye?: { x: number; y: number };
  rightEye?: { x: number; y: number };
  rollDegrees: number;
  lightingScore: number; // 0..1
  statusCode: FaceStatusCode;
  message: string;
  engine: 'mediapipe' | 'local-analyzer';
}

export interface AppSettings {
  theme: ThemeMode;
  language: 'vi';
  defaultCamera: CameraFacing;
  defaultBackgroundId: string;
  defaultPhotoSizeId: string;
  defaultPaperId: PaperId;
  printerProfileId: string;
  defaultMarginMm: number;
  calibration: PrintCalibrationSettings;
  privacyAllowAiUpload: boolean;
}
