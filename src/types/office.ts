export type OfficeModuleId =
  | 'home'
  | 'pdf'
  | 'scan'
  | 'documents'
  | 'invoices'
  | 'invitations'
  | 'certificates'
  | 'images'
  | 'photo-print'
  | 'photobooth'
  | 'settings';

export type PdfToolTab = 'view' | 'split-merge' | 'convert' | 'edit' | 'compress';

export interface ExtractedTextItem {
  str: string;
  x: number;
  y: number;
  width: number;
  height: number;
  fontName?: string;
  fontFamily?: string;
  fontSizePt?: number;
  bold?: boolean;
  italic?: boolean;
}

export interface StyledPdfLine {
  text: string;
  fontFamily: string;
  fontSizePt: number;
  bold: boolean;
  italic: boolean;
  alignment: 'left' | 'center' | 'right';
  indentLeftPt: number;
  isHeading: boolean;
  y: number;
}

export interface PdfTypographySummary {
  detectedFonts: string[];
  minSizePt: number;
  maxSizePt: number;
  bodySizePt: number;
  hasBold: boolean;
  hasItalic: boolean;
}

export type PdfAnnotationFontFamily = 'Times New Roman' | 'Arial' | 'Be Vietnam Pro';

export interface PdfTextAnnotation {
  id: string;
  pageNumber: number; // 1-based
  xRatio: number; // 0..1 relative to page width
  yRatio: number; // 0..1 relative to page height (top-down)
  text: string;
  fontSize: number; // pt (standard typographic point size, e.g. 13, 14)
  fontFamily?: PdfAnnotationFontFamily;
  bold?: boolean;
  italic?: boolean;
  color: string;
  whiteout: boolean;
  boxWidthRatio: number;
  boxHeightRatio: number;
}

export type ScanFilterMode = 'original' | 'document' | 'bw' | 'grayscale';

export type OcrEngineMode = 'ai' | 'offline';
export type OcrPresetMode = 'standard' | 'layout' | 'handwriting';
export type OcrLanguageMode = 'vi+en' | 'vi' | 'en';
export type OcrBlockType = 'heading' | 'paragraph' | 'list' | 'table' | 'stamp' | 'metadata';

export interface OcrTextBlock {
  id: string;
  text: string;
  type: OcrBlockType;
  /** Normalized [yMin, xMin, yMax, xMax] in 0..1000 image coordinate space */
  bbox?: [number, number, number, number];
}

export interface OcrExtractedTable {
  title: string;
  headers: string[];
  rows: string[][];
}

export interface OcrKeyField {
  label: string;
  value: string;
}

export interface OcrPageResult {
  fullText: string;
  language: string;
  documentType: string;
  suggestedTitle: string;
  confidence: number;
  engine: OcrEngineMode;
  processedAt: number;
  blocks: OcrTextBlock[];
  tables: OcrExtractedTable[];
  keyFields: OcrKeyField[];
}

export interface ScannedPage {
  id: string;
  name: string;
  originalDataUrl: string;
  processedDataUrl: string;
  filter: ScanFilterMode;
  rotationDeg: number; // 0, 90, 180, 270
  width: number;
  height: number;
  createdAt: number;
  ocr?: OcrPageResult;
  ocrStatus?: 'idle' | 'processing' | 'done' | 'error';
  ocrError?: string;
}

export interface SavedScanBatch {
  id: string;
  title: string;
  pageCount: number;
  thumbnailDataUrl: string;
  ocrPageCount?: number;
  ocrTextPreview?: string;
  createdAt: number;
  updatedAt: number;
}

export type DocumentTemplateId =
  | 'decision'
  | 'internal-notice'
  | 'meeting-minutes'
  | 'leave-request'
  | 'service-contract'
  | 'payment-proposal';

export interface SavedDocumentDraft {
  id: string;
  title: string;
  templateId: DocumentTemplateId;
  parentOrganization?: string;
  organization: string;
  docNumber: string;
  locationDate: string;
  docAbstract?: string;
  signerAuthority?: string;
  signerTitle?: string;
  signerName?: string;
  recipients?: string;
  bodyFontSizePt?: 13 | 14;
  fields: Record<string, string>;
  bodyText: string;
  updatedAt: number;
}

export type VoucherType = 'invoice' | 'receipt' | 'payment';

export interface InvoiceLineItem {
  id: string;
  description: string;
  unit: string;
  quantity: number;
  unitPrice: number;
}

export interface VoucherRecord {
  id: string;
  type: VoucherType;
  code: string;
  date: string; // YYYY-MM-DD
  companyName: string;
  companyAddress: string;
  companyTaxCode: string;
  companyPhone: string;
  counterpartyName: string;
  counterpartyAddress: string;
  counterpartyPhone: string;
  reason: string;
  attachments: string;
  paymentMethod: 'Tiền mặt' | 'Chuyển khoản' | 'Quẹt thẻ';
  items: InvoiceLineItem[];
  directAmount: number; // used for receipt / payment vouchers
  vatPercent: number;
  discountAmount: number;
  directorName: string;
  accountantName: string;
  creatorName: string;
  cashierName: string;
  updatedAt: number;
}

export type ImageOutputFormat = 'jpeg' | 'png' | 'webp' | 'bmp';

export interface BatchImageItem {
  id: string;
  originalName: string;
  originalType: string;
  originalSize: number;
  originalWidth: number;
  originalHeight: number;
  originalDataUrl: string;
  convertedDataUrl?: string;
  convertedSize?: number;
  convertedWidth?: number;
  convertedHeight?: number;
  convertedFormat?: ImageOutputFormat;
  status: 'idle' | 'processing' | 'done' | 'error';
  errorMessage?: string;
}

export type InvitationPaperSize = 'A6' | 'A5' | 'A4' | 'A3';
export type CertificatePaperSize = 'A5' | 'A4' | 'A3';
export type InvitationOrientation = 'portrait' | 'landscape';
export type InvitationSideMode = 'single' | 'double';
export type InvitationSideKey = 'front' | 'back';
export type InvitationCategory = 'doan-the' | 'hanh-chinh' | 'sinh-nhat' | 'moi-hop';
export type CertificateCategory = 'co-quan' | 'giao-duc' | 'doanh-nghiep' | 'doan-the';
export type InvitationFrameId =
  | 'none'
  | 'classic-double'
  | 'trong-dong-corner'
  | 'royal-ornate'
  | 'modern-minimal'
  | 'festive-gold';

export type InvitationFontFamily =
  | 'Be Vietnam Pro'
  | 'Tinos'
  | 'Playfair Display'
  | 'Dancing Script';

export interface InvitationElementBase {
  id: string;
  x: number; // % of card width (0..100)
  y: number; // % of card height (0..100)
  width: number; // % of card width (8..100)
  height: number; // % of card height (4..100)
  rotation: number; // degrees (-180..180)
  zIndex: number;
  opacity: number; // 0.1..1
}

export interface InvitationTextElement extends InvitationElementBase {
  type: 'text';
  text: string;
  fontFamily: InvitationFontFamily;
  /** Font size scaled relative to a reference 500px card width (so proportions hold across A6/A5/A4) */
  fontSize: number;
  fontWeight: 'normal' | 'bold';
  fontStyle: 'normal' | 'italic';
  textDecoration: 'none' | 'underline';
  textAlign: 'left' | 'center' | 'right';
  color: string;
  lineHeight: number;
  letterSpacing: number;
  backgroundColor?: string;
  borderRadius?: number;
}

export interface InvitationImageElement extends InvitationElementBase {
  type: 'image';
  src: string;
  label: string;
  objectFit: 'contain' | 'cover';
  borderRadius: number; // % (0..50)
}

export type InvitationElement = InvitationTextElement | InvitationImageElement;

export interface BackgroundImageTransform {
  x: number; // % of card width (can be negative to bleed/crop edges)
  y: number; // % of card height (can be negative to bleed/crop edges)
  width: number; // % of card width (15..250)
  height: number; // % of card height (15..250)
  objectFit: 'fill' | 'cover' | 'contain';
}

export interface InvitationSideDesign {
  backgroundColor: string;
  backgroundGradient?: string;
  backgroundPresetId: string; // preset ID or 'custom'
  customBackgroundUrl?: string;
  backgroundTransform?: BackgroundImageTransform;
  backgroundOpacity: number; // 0..1
  overlayColor: string;
  overlayOpacity: number; // 0..0.85
  frameId: InvitationFrameId;
  frameColor: string;
  elements: InvitationElement[];
}

export interface InvitationDesignRecord {
  id: string;
  templateId?: string;
  title: string;
  category: InvitationCategory;
  paperSize: InvitationPaperSize;
  orientation: InvitationOrientation;
  sideMode: InvitationSideMode;
  front: InvitationSideDesign;
  back: InvitationSideDesign;
  updatedAt: number;
}

export interface CertificateDesignRecord {
  id: string;
  templateId?: string;
  title: string;
  category: CertificateCategory;
  paperSize: CertificatePaperSize;
  orientation: InvitationOrientation;
  sideMode: InvitationSideMode;
  front: InvitationSideDesign;
  back: InvitationSideDesign;
  updatedAt: number;
}

export type PrintableCardDesign = InvitationDesignRecord | CertificateDesignRecord;
