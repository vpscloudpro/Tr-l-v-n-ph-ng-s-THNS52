import JSZip from 'jszip';
import * as XLSX from 'xlsx';
import { parseListFromText } from './documentTemplates';
import {
  findAllDescendants,
  findFirstChild,
  getAttr,
  getChildElements,
  getTextContent,
  isXmlNode,
  parseXml,
  type XmlNode,
} from './ooxmlParser';
import {
  richDocumentToPlainText,
  type RichAlign,
  type RichBlock,
  type RichPageMarginsMm,
  type RichParagraphBlock,
  type RichTableBlock,
  type RichTableCell,
  type RichTextRun,
  type RichWordDocument,
} from './richDocModel';
import {
  extractImagesFromXlsxBytes,
  injectImagesIntoXlsxBytes,
  type SpreadsheetImageItem,
} from './officeImageHelpers';
import type { SpreadsheetBorderStyle } from './officeTableHelpers';

export type { SpreadsheetBorderStyle, SpreadsheetImageItem };

export interface SpreadsheetCell {
  value: string;
  formula?: string;
  bold?: boolean;
  align?: 'left' | 'center' | 'right';
  bgColor?: string;
  borderStyle?: SpreadsheetBorderStyle;
}

export interface SpreadsheetMerge {
  sRow: number;
  sCol: number;
  eRow: number;
  eCol: number;
}

export interface ImportedSpreadsheetSheet {
  id: string;
  name: string;
  headers: string[];
  rows: string[][];
  /** Full Excel grid (row 0 = Excel Row 1) preserving title rows, blank rows, and formulas. */
  grid?: SpreadsheetCell[][];
  merges?: SpreadsheetMerge[];
  colWidths?: number[];
  /** Embedded images anchored to cells on this sheet (exported into OOXML xl/drawings). */
  images?: SpreadsheetImageItem[];
}

export interface ImportedDocxDocument {
  fileName: string;
  parentOrganization: string;
  organization: string;
  docNumber: string;
  locationDate: string;
  title: string;
  docAbstract: string;
  bodyText: string;
  signerAuthority: string;
  signerTitle: string;
  signerName: string;
  recipients: string;
  bodyFontSizePt: 13 | 14;
  detectedFonts: string[];
  detectedSizePt: number | null;
  paragraphCount: number;
  tables: ImportedSpreadsheetSheet[];
  /** Full formatted Word document preserving original paragraphs, runs, fonts, tables, images, and margins. */
  richDoc: RichWordDocument;
}

export interface ImportedSpreadsheetWorkbook {
  fileName: string;
  title: string;
  sourceFormat: 'xlsx' | 'xls' | 'ods' | 'csv' | 'tsv' | 'html' | 'txt';
  sheets: ImportedSpreadsheetSheet[];
}

export type ImportedOfficeResult =
  | { kind: 'document'; document: ImportedDocxDocument }
  | { kind: 'spreadsheet'; workbook: ImportedSpreadsheetWorkbook };

export type DetectedOfficeFormat =
  | 'docx'
  | 'xlsx'
  | 'odt'
  | 'ods'
  | 'xls'
  | 'doc'
  | 'rtf'
  | 'html-table'
  | 'html-doc'
  | 'csv'
  | 'tsv'
  | 'txt';

function stripExtension(fileName: string): string {
  return fileName.replace(/\.[^.]+$/, '').trim();
}

function getExtension(fileName: string): string {
  const m = fileName.toLowerCase().match(/\.([a-z0-9]+)$/);
  return m ? m[1] : '';
}

function bytesToBase64(bytes: Uint8Array): string {
  if (typeof Buffer !== 'undefined') {
    return Buffer.from(bytes).toString('base64');
  }
  let binary = '';
  const chunkSize = 0x8000;
  for (let i = 0; i < bytes.length; i += chunkSize) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunkSize));
  }
  return btoa(binary);
}

function decodeTextBytes(bytes: Uint8Array): string {
  if (bytes.length >= 2 && bytes[0] === 0xff && bytes[1] === 0xfe) {
    return new TextDecoder('utf-16le').decode(bytes.subarray(2));
  }
  if (bytes.length >= 2 && bytes[0] === 0xfe && bytes[1] === 0xff) {
    return new TextDecoder('utf-16be').decode(bytes.subarray(2));
  }
  return new TextDecoder('utf-8').decode(bytes).replace(/^\uFEFF/, '');
}

function hasMagic(bytes: Uint8Array, sig: number[]): boolean {
  if (bytes.length < sig.length) return false;
  for (let i = 0; i < sig.length; i++) {
    if (bytes[i] !== sig[i]) return false;
  }
  return true;
}

function bytesContainsAscii(bytes: Uint8Array, needle: string): boolean {
  const len = needle.length;
  const limit = Math.min(bytes.length, 65536);
  for (let i = 0; i <= limit - len; i++) {
    let ok = true;
    for (let j = 0; j < len; j++) {
      if (bytes[i + j] !== needle.charCodeAt(j)) {
        ok = false;
        break;
      }
    }
    if (ok) return true;
  }
  return false;
}

function bytesContainsUtf16Le(bytes: Uint8Array, needle: string): boolean {
  const targetLen = needle.length * 2;
  for (let i = 0; i <= bytes.length - targetLen; i++) {
    let ok = true;
    for (let j = 0; j < needle.length; j++) {
      if (bytes[i + j * 2] !== needle.charCodeAt(j) || bytes[i + j * 2 + 1] !== 0) {
        ok = false;
        break;
      }
    }
    if (ok) return true;
  }
  return false;
}

/**
 * Magic-byte + ZIP-structure + content detector so Word/Excel files are identified
 * accurately even when renamed, downloaded without extension, or exported as HTML .xls/.doc.
 */
export async function detectOfficeFormat(
  bytes: Uint8Array,
  fileName: string
): Promise<DetectedOfficeFormat> {
  const ext = getExtension(fileName);

  // 1. ZIP container (DOCX / XLSX / XLSM / ODT / ODS)
  if (
    hasMagic(bytes, [0x50, 0x4b, 0x03, 0x04]) ||
    hasMagic(bytes, [0x50, 0x4b, 0x05, 0x06])
  ) {
    try {
      const zip = await JSZip.loadAsync(bytes);
      const paths = Object.keys(zip.files).map((p) => p.toLowerCase());
      if (paths.some((p) => p.startsWith('word/') && p.endsWith('.xml'))) {
        return 'docx';
      }
      if (
        paths.some(
          (p) =>
            p === 'xl/workbook.xml' ||
            p === 'xl/workbook.bin' ||
            (p.startsWith('xl/') && p.endsWith('.xml'))
        )
      ) {
        return 'xlsx';
      }
      if (paths.includes('content.xml')) {
        const mimeFile = zip.file('mimetype');
        const mime = mimeFile ? (await mimeFile.async('string')).toLowerCase() : '';
        if (mime.includes('spreadsheet') || ext === 'ods') return 'ods';
        if (mime.includes('text') || ext === 'odt') return 'odt';
      }
    } catch {
      // Fall through to extension/text detection
    }
  }

  // 2. OLE2 Compound Binary (legacy Excel .xls vs legacy Word .doc)
  if (hasMagic(bytes, [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1])) {
    const hasWordStream = bytesContainsUtf16Le(bytes, 'WordDocument');
    const hasWorkbookStream =
      bytesContainsUtf16Le(bytes, 'Workbook') || bytesContainsUtf16Le(bytes, 'Book');
    if (hasWorkbookStream && !hasWordStream) return 'xls';
    if (hasWordStream && !hasWorkbookStream) return 'doc';
    if (ext === 'doc') return 'doc';
    return 'xls';
  }

  // 3. RTF
  if (bytesContainsAscii(bytes.subarray(0, 32), '{\\rtf') || ext === 'rtf') {
    return 'rtf';
  }

  // 4. HTML (including MISA/HTKK/bank HTML files saved with .xls or .doc extension)
  const headText = decodeTextBytes(bytes.subarray(0, Math.min(bytes.length, 4096))).trimStart();
  const headLower = headText.toLowerCase();
  if (
    headLower.startsWith('<!doctype html') ||
    headLower.startsWith('<html') ||
    headLower.includes('<table') ||
    headLower.includes('<body') ||
    ext === 'html' ||
    ext === 'htm'
  ) {
    const isExcelExt = ext === 'xls' || ext === 'xlsx' || ext === 'ods';
    if (isExcelExt || (headLower.includes('<table') && ext !== 'doc' && !headLower.includes('<h1'))) {
      return 'html-table';
    }
    return 'html-doc';
  }

  // 5. Spreadsheet text formats
  if (ext === 'csv') return 'csv';
  if (ext === 'tsv') return 'tsv';
  if (ext === 'xlsx' || ext === 'xlsm' || ext === 'xltx' || ext === 'xlsb') return 'xlsx';
  if (ext === 'xls') return 'xls';
  if (ext === 'ods') return 'ods';
  if (ext === 'docx' || ext === 'docm' || ext === 'dotx') return 'docx';
  if (ext === 'odt') return 'odt';
  if (ext === 'doc') return 'doc';

  return 'txt';
}

/* ============================================================================
 * 1. OOXML (.docx) RICH PARSER (Paragraphs, Runs, Styles, Tables, Images, Margins)
 * ========================================================================== */

interface DocxStyleDef {
  id: string;
  name?: string;
  basedOn?: string;
  fontFamily?: string;
  fontSizePt?: number;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  color?: string;
  align?: RichAlign;
  headingLevel?: 1 | 2 | 3;
}

function parseBoolProp(propNode: XmlNode | null): boolean | undefined {
  if (!propNode) return undefined;
  const val = getAttr(propNode, 'w:val', 'val');
  if (val === '0' || val === 'false' || val === 'none') return false;
  return true;
}

function parseAlignVal(raw?: string): RichAlign | undefined {
  if (!raw) return undefined;
  const v = raw.toLowerCase();
  if (v === 'center') return 'center';
  if (v === 'right' || v === 'end') return 'right';
  if (v === 'both' || v === 'justify' || v === 'distribute') return 'justify';
  if (v === 'left' || v === 'start') return 'left';
  return undefined;
}

function parseHalfPt(raw?: string): number | undefined {
  if (!raw) return undefined;
  const n = parseInt(raw, 10);
  if (!Number.isFinite(n) || n <= 0) return undefined;
  const pt = Math.round((n / 2) * 2) / 2;
  return pt >= 6 && pt <= 72 ? pt : undefined;
}

function parseTwipToMm(raw?: string): number | undefined {
  if (!raw) return undefined;
  const n = parseInt(raw, 10);
  if (!Number.isFinite(n)) return undefined;
  return Math.round(((n / 1440) * 25.4) * 10) / 10;
}

function parseTwipToPt(raw?: string): number | undefined {
  if (!raw) return undefined;
  const n = parseInt(raw, 10);
  if (!Number.isFinite(n) || n < 0) return undefined;
  return Math.round((n / 20) * 2) / 2;
}

function extractRunProps(rPr: XmlNode | null): Partial<RichTextRun> {
  if (!rPr) return {};
  const out: Partial<RichTextRun> = {};

  const b = parseBoolProp(findFirstChild(rPr, 'b'));
  if (b !== undefined) out.bold = b;
  const i = parseBoolProp(findFirstChild(rPr, 'i'));
  if (i !== undefined) out.italic = i;

  const uNode = findFirstChild(rPr, 'u');
  if (uNode) {
    const uVal = getAttr(uNode, 'w:val', 'val');
    out.underline = uVal !== 'none' && uVal !== '0' && uVal !== 'false';
  }
  const strike = parseBoolProp(findFirstChild(rPr, 'strike'));
  if (strike !== undefined) out.strike = strike;

  const rFonts = findFirstChild(rPr, 'rFonts');
  if (rFonts) {
    const font =
      getAttr(rFonts, 'w:ascii', 'ascii') ||
      getAttr(rFonts, 'w:hAnsi', 'hAnsi') ||
      getAttr(rFonts, 'w:cs', 'cs');
    if (font && font.trim()) out.fontFamily = font.trim();
  }

  const sz = findFirstChild(rPr, 'sz');
  if (sz) {
    const pt = parseHalfPt(getAttr(sz, 'w:val', 'val'));
    if (pt) out.fontSizePt = pt;
  }

  const colorNode = findFirstChild(rPr, 'color');
  if (colorNode) {
    const c = getAttr(colorNode, 'w:val', 'val');
    if (c && c.toLowerCase() !== 'auto' && /^[0-9a-fA-F]{6}$/.test(c)) {
      out.color = c.toUpperCase();
    }
  }

  const highlightNode = findFirstChild(rPr, 'highlight');
  if (highlightNode) {
    const h = getAttr(highlightNode, 'w:val', 'val')?.toLowerCase();
    const map: Record<string, string> = {
      yellow: 'FEF08A',
      green: 'BBF7D0',
      cyan: 'A5F3FC',
      magenta: 'F5D0FE',
      red: 'FECACA',
      lightGray: 'E2E8F0',
    };
    if (h && map[h]) out.highlight = map[h];
  }

  return out;
}

function parseDocxStyles(stylesXml: string | null): {
  defaultFontFamily: string;
  defaultFontSizePt: number;
  stylesById: Map<string, DocxStyleDef>;
} {
  let defaultFontFamily = 'Times New Roman';
  let defaultFontSizePt = 13;
  const stylesById = new Map<string, DocxStyleDef>();
  if (!stylesXml) return { defaultFontFamily, defaultFontSizePt, stylesById };

  const root = parseXml(stylesXml);
  if (!root) return { defaultFontFamily, defaultFontSizePt, stylesById };

  const docDefaults = findFirstChild(root, 'docDefaults');
  if (docDefaults) {
    const rPrDefault = findFirstChild(docDefaults, 'rPrDefault');
    const rPr = rPrDefault ? findFirstChild(rPrDefault, 'rPr') : null;
    const props = extractRunProps(rPr);
    if (props.fontFamily) defaultFontFamily = props.fontFamily;
    if (props.fontSizePt) defaultFontSizePt = props.fontSizePt;
  }

  const styleNodes = getChildElements(root, 'style');
  for (const sNode of styleNodes) {
    const id = getAttr(sNode, 'w:styleId', 'styleId');
    if (!id) continue;
    const nameNode = findFirstChild(sNode, 'name');
    const name = nameNode ? getAttr(nameNode, 'w:val', 'val') : undefined;
    const basedOnNode = findFirstChild(sNode, 'basedOn');
    const basedOn = basedOnNode ? getAttr(basedOnNode, 'w:val', 'val') : undefined;

    const rPr = findFirstChild(sNode, 'rPr');
    const runProps = extractRunProps(rPr);
    const pPr = findFirstChild(sNode, 'pPr');
    const jc = pPr ? findFirstChild(pPr, 'jc') : null;
    const align = jc ? parseAlignVal(getAttr(jc, 'w:val', 'val')) : undefined;

    const lowerName = `${id} ${name ?? ''}`.toLowerCase();
    let headingLevel: 1 | 2 | 3 | undefined;
    if (/\bheading\s*1\b|^title\b/.test(lowerName)) headingLevel = 1;
    else if (/\bheading\s*2\b/.test(lowerName)) headingLevel = 2;
    else if (/\bheading\s*3\b/.test(lowerName)) headingLevel = 3;

    const def: DocxStyleDef = {
      id,
      name,
      basedOn,
      fontFamily: runProps.fontFamily,
      fontSizePt: runProps.fontSizePt,
      bold: runProps.bold,
      italic: runProps.italic,
      underline: runProps.underline,
      color: runProps.color,
      align,
      headingLevel,
    };
    stylesById.set(id, def);

    if (id.toLowerCase() === 'normal') {
      if (def.fontFamily) defaultFontFamily = def.fontFamily;
      if (def.fontSizePt) defaultFontSizePt = def.fontSizePt;
    }
  }

  return { defaultFontFamily, defaultFontSizePt, stylesById };
}

function resolveStyleDef(
  styleId: string | undefined,
  stylesById: Map<string, DocxStyleDef>
): DocxStyleDef | null {
  if (!styleId) return null;
  const chain: DocxStyleDef[] = [];
  const visited = new Set<string>();
  let cur: string | undefined = styleId;
  while (cur && !visited.has(cur)) {
    visited.add(cur);
    const def = stylesById.get(cur);
    if (!def) break;
    chain.push(def);
    cur = def.basedOn;
  }
  if (chain.length === 0) return null;
  const merged: DocxStyleDef = { id: styleId };
  for (let i = chain.length - 1; i >= 0; i--) {
    const d = chain[i];
    if (d.fontFamily) merged.fontFamily = d.fontFamily;
    if (d.fontSizePt) merged.fontSizePt = d.fontSizePt;
    if (d.bold !== undefined) merged.bold = d.bold;
    if (d.italic !== undefined) merged.italic = d.italic;
    if (d.underline !== undefined) merged.underline = d.underline;
    if (d.color) merged.color = d.color;
    if (d.align) merged.align = d.align;
    if (d.headingLevel) merged.headingLevel = d.headingLevel;
  }
  return merged;
}

function findZipEntryCaseInsensitive(zip: JSZip, targetPath: string): JSZip.JSZipObject | null {
  const direct = zip.file(targetPath);
  if (direct) return direct;
  const lower = targetPath.toLowerCase().replace(/^\/+/, '');
  for (const key of Object.keys(zip.files)) {
    if (key.toLowerCase() === lower) {
      return zip.files[key];
    }
  }
  return null;
}

async function resolveMainDocumentPath(zip: JSZip): Promise<string> {
  const rootRels = findZipEntryCaseInsensitive(zip, '_rels/.rels');
  if (rootRels) {
    const relsXml = await rootRels.async('string');
    const parsed = parseXml(relsXml);
    if (parsed) {
      const rels = findAllDescendants(parsed, 'Relationship');
      for (const rel of rels) {
        const type = getAttr(rel, 'Type') ?? '';
        const target = getAttr(rel, 'Target') ?? '';
        if (type.toLowerCase().endsWith('/officedocument') && target) {
          return target.replace(/^\/+/, '');
        }
      }
    }
  }
  return 'word/document.xml';
}

function guessImageMime(path: string): string {
  const ext = getExtension(path);
  if (ext === 'jpg' || ext === 'jpeg') return 'image/jpeg';
  if (ext === 'gif') return 'image/gif';
  if (ext === 'webp') return 'image/webp';
  if (ext === 'bmp') return 'image/bmp';
  return 'image/png';
}

function isBorderVisible(borderNode: XmlNode | null): boolean | undefined {
  if (!borderNode) return undefined;
  const val = getAttr(borderNode, 'w:val', 'val')?.toLowerCase();
  if (!val) return undefined;
  if (val === 'none' || val === 'nil') return false;
  return true;
}

function detectTableBordered(tblNode: XmlNode): boolean {
  const tblPr = findFirstChild(tblNode, 'tblPr');
  const tblBorders = tblPr ? findFirstChild(tblPr, 'tblBorders') : null;
  if (tblBorders) {
    const sides = ['top', 'bottom', 'left', 'right', 'insideH', 'insideV'];
    let anyExplicit = false;
    for (const side of sides) {
      const vis = isBorderVisible(findFirstChild(tblBorders, side));
      if (vis === true) return true;
      if (vis === false) anyExplicit = true;
    }
    if (anyExplicit) return false;
  }

  // Check first row cell borders
  const firstRow = findFirstChild(tblNode, 'tr');
  const firstCell = firstRow ? findFirstChild(firstRow, 'tc') : null;
  const tcPr = firstCell ? findFirstChild(firstCell, 'tcPr') : null;
  const tcBorders = tcPr ? findFirstChild(tcPr, 'tcBorders') : null;
  if (tcBorders) {
    const sides = ['top', 'bottom', 'left', 'right'];
    let anyExplicit = false;
    for (const side of sides) {
      const vis = isBorderVisible(findFirstChild(tcBorders, side));
      if (vis === true) return true;
      if (vis === false) anyExplicit = true;
    }
    if (anyExplicit) return false;
  }

  // If tblStyle mentions Grid or TableGrid, treat as bordered
  const tblStyle = tblPr ? findFirstChild(tblPr, 'tblStyle') : null;
  const styleVal = tblStyle ? (getAttr(tblStyle, 'w:val', 'val') ?? '').toLowerCase() : '';
  if (styleVal.includes('grid') || styleVal.includes('list')) return true;

  // Check if NĐ 30 1x2 header/footer table (borderless)
  const trs = getChildElements(tblNode, 'tr');
  if (trs.length === 1 && getChildElements(trs[0], 'tc').length === 2) {
    const txt = getTextContent(tblNode);
    if (
      txt.toUpperCase().includes('CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM') ||
      /Nơi nhận\s*:/i.test(txt) ||
      /\(Ký,\s*ghi rõ họ tên/i.test(txt)
    ) {
      return false;
    }
  }

  return true;
}

function isNd30HeaderTableCells(matrix: string[][][]): boolean {
  if (matrix.length !== 1 || matrix[0].length !== 2) return false;
  return matrix[0][1].join(' ').toUpperCase().includes('CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM');
}

function isNd30FooterTableCells(matrix: string[][][]): boolean {
  if (matrix.length !== 1 || matrix[0].length !== 2) return false;
  const leftJoined = matrix[0][0].join(' ');
  const rightJoined = matrix[0][1].join(' ');
  return (
    /Nơi nhận\s*:/i.test(leftJoined) || /\(Ký,\s*ghi rõ họ tên/i.test(rightJoined)
  );
}

/**
 * Đọc đầy đủ tệp Word (.docx / .docm / .dotx) bằng cây XML OOXML chuẩn:
 * - Bảo toàn nguyên bản định dạng đoạn văn, font, cỡ chữ, in đậm/nghiêng/gạch chân, màu sắc,
 *   căn lề, thụt đầu dòng, lề trang, bảng biểu (có viền / không viền, gộp ô) và hình ảnh nhúng.
 * - Đồng thời trích xuất sẵn siêu dữ liệu Nghị định 30/2020/NĐ-CP nếu tệp có cấu trúc hành chính.
 */
export async function importDocxFromBytes(
  bytes: Uint8Array,
  fileName: string
): Promise<ImportedDocxDocument> {
  const zip = await JSZip.loadAsync(bytes);
  const mainDocPath = await resolveMainDocumentPath(zip);
  const docFile = findZipEntryCaseInsensitive(zip, mainDocPath);
  if (!docFile) {
    throw new Error('Tệp Word (.docx) không hợp lệ (không tìm thấy nội dung tài liệu).');
  }

  const documentXml = await docFile.async('string');
  const docRoot = parseXml(documentXml);
  if (!docRoot) {
    throw new Error('Không thể phân tích cấu trúc XML của tệp .docx.');
  }

  // Parse styles.xml for document defaults and named styles
  const stylesFile = findZipEntryCaseInsensitive(zip, 'word/styles.xml');
  const stylesXml = stylesFile ? await stylesFile.async('string') : null;
  const { defaultFontFamily, defaultFontSizePt, stylesById } = parseDocxStyles(stylesXml);

  // Load relationships for embedded images
  const imageRelMap = new Map<string, string>();
  const relsPath = mainDocPath.replace(/([^/]+)$/, '_rels/$1.rels');
  const relsFile = findZipEntryCaseInsensitive(zip, relsPath);
  if (relsFile) {
    const relsXml = await relsFile.async('string');
    const relsRoot = parseXml(relsXml);
    if (relsRoot) {
      const rels = findAllDescendants(relsRoot, 'Relationship');
      for (const rel of rels) {
        const id = getAttr(rel, 'Id');
        const target = getAttr(rel, 'Target');
        const type = getAttr(rel, 'Type') ?? '';
        if (!id || !target || !type.includes('/image')) continue;
        const baseDir = mainDocPath.includes('/')
          ? mainDocPath.slice(0, mainDocPath.lastIndexOf('/') + 1)
          : '';
        const resolvedPath = target.startsWith('/')
          ? target.slice(1)
          : `${baseDir}${target.replace(/^\.\//, '')}`;
        const mediaEntry = findZipEntryCaseInsensitive(zip, resolvedPath);
        if (mediaEntry) {
          const mediaBytes = await mediaEntry.async('uint8array');
          const mime = guessImageMime(resolvedPath);
          imageRelMap.set(id, `data:${mime};base64,${bytesToBase64(mediaBytes)}`);
        }
      }
    }
  }

  const bodyNode = findFirstChild(docRoot, 'body') ?? docRoot;

  // Extract page margins from <w:sectPr><w:pgMar>
  const marginsMm: RichPageMarginsMm = { top: 20, right: 20, bottom: 20, left: 25 };
  const sectPr = findFirstChild(bodyNode, 'sectPr') ?? findAllDescendants(bodyNode, 'sectPr')[0];
  if (sectPr) {
    const pgMar = findFirstChild(sectPr, 'pgMar');
    if (pgMar) {
      marginsMm.top = parseTwipToMm(getAttr(pgMar, 'w:top', 'top')) ?? marginsMm.top;
      marginsMm.right = parseTwipToMm(getAttr(pgMar, 'w:right', 'right')) ?? marginsMm.right;
      marginsMm.bottom = parseTwipToMm(getAttr(pgMar, 'w:bottom', 'bottom')) ?? marginsMm.bottom;
      marginsMm.left = parseTwipToMm(getAttr(pgMar, 'w:left', 'left')) ?? marginsMm.left;
    }
  }

  const fontUsage = new Map<string, number>();
  const sizeUsage = new Map<number, number>();
  let blockSeq = 1;

  const trackTypography = (font?: string, sizePt?: number) => {
    if (font) fontUsage.set(font, (fontUsage.get(font) ?? 0) + 1);
    if (sizePt) sizeUsage.set(sizePt, (sizeUsage.get(sizePt) ?? 0) + 1);
  };

  const extractRunNodesFromContainer = (node: XmlNode): XmlNode[] => {
    const result: XmlNode[] = [];
    for (const child of node.children) {
      if (!isXmlNode(child)) continue;
      if (child.localName === 'del' || child.localName === 'moveFrom') continue;
      if (child.localName === 'r') {
        result.push(child);
      } else if (
        child.localName === 'hyperlink' ||
        child.localName === 'ins' ||
        child.localName === 'smartTag' ||
        child.localName === 'fldSimple' ||
        child.localName === 'sdt' ||
        child.localName === 'sdtContent'
      ) {
        result.push(...extractRunNodesFromContainer(child));
      } else if (child.localName === 'AlternateContent') {
        const choice = findFirstChild(child, 'Choice') ?? findFirstChild(child, 'Fallback');
        if (choice) result.push(...extractRunNodesFromContainer(choice));
      }
    }
    return result;
  };

  const parseParagraphNode = (
    pNode: XmlNode
  ): { paragraph: RichParagraphBlock; images: RichBlock[] } => {
    const pPr = findFirstChild(pNode, 'pPr');
    const pStyleNode = pPr ? findFirstChild(pPr, 'pStyle') : null;
    const styleId = pStyleNode ? getAttr(pStyleNode, 'w:val', 'val') : undefined;
    const resolvedStyle = resolveStyleDef(styleId, stylesById);

    const jcNode = pPr ? findFirstChild(pPr, 'jc') : null;
    const align =
      parseAlignVal(jcNode ? getAttr(jcNode, 'w:val', 'val') : undefined) ??
      resolvedStyle?.align;

    const indNode = pPr ? findFirstChild(pPr, 'ind') : null;
    const indentFirstLineMm = indNode
      ? parseTwipToMm(getAttr(indNode, 'w:firstLine', 'firstLine'))
      : undefined;
    const indentLeftMm = indNode
      ? parseTwipToMm(getAttr(indNode, 'w:left', 'left', 'w:start', 'start'))
      : undefined;

    const spacingNode = pPr ? findFirstChild(pPr, 'spacing') : null;
    const spaceBeforePt = spacingNode
      ? parseTwipToPt(getAttr(spacingNode, 'w:before', 'before'))
      : undefined;
    const spaceAfterPt = spacingNode
      ? parseTwipToPt(getAttr(spacingNode, 'w:after', 'after'))
      : undefined;

    const numPrNode = pPr ? findFirstChild(pPr, 'numPr') : null;
    const listType: 'bullet' | 'number' | undefined = numPrNode ? 'bullet' : undefined;

    const pShd = pPr ? findFirstChild(pPr, 'shd') : null;
    const pBgRaw = pShd ? getAttr(pShd, 'w:fill', 'fill') : undefined;
    const backgroundColor =
      pBgRaw && pBgRaw.toLowerCase() !== 'auto' && pBgRaw.toUpperCase() !== 'FFFFFF'
        ? pBgRaw.toUpperCase()
        : undefined;

    const runs: RichTextRun[] = [];
    const images: RichBlock[] = [];
    const runNodes = extractRunNodesFromContainer(pNode);

    for (const rNode of runNodes) {
      const rPr = findFirstChild(rNode, 'rPr');
      const rProps = extractRunProps(rPr);

      // Check for embedded drawings/images inside this run
      const drawings = findAllDescendants(rNode, 'drawing');
      for (const drawing of drawings) {
        const blip = findAllDescendants(drawing, 'blip')[0];
        const embedId = blip ? getAttr(blip, 'r:embed', 'embed') : undefined;
        if (embedId && imageRelMap.has(embedId)) {
          const extent = findAllDescendants(drawing, 'extent')[0];
          const cx = extent ? parseInt(getAttr(extent, 'cx') ?? '0', 10) : 0;
          const cy = extent ? parseInt(getAttr(extent, 'cy') ?? '0', 10) : 0;
          // 1 inch = 914400 EMU = 96 CSS px
          const widthPx = cx > 0 ? Math.round((cx / 914400) * 96) : 280;
          const heightPx = cy > 0 ? Math.round((cy / 914400) * 96) : 160;
          images.push({
            type: 'image',
            id: `img-${blockSeq++}`,
            dataUrl: imageRelMap.get(embedId)!,
            widthPx,
            heightPx,
            align: align ?? 'center',
          });
        }
      }

      // Extract run text, tabs, and explicit line breaks
      let runText = '';
      for (const child of rNode.children) {
        if (!isXmlNode(child)) continue;
        if (child.localName === 't') {
          runText += getTextContent(child);
        } else if (child.localName === 'tab') {
          runText += '\t';
        } else if (child.localName === 'br' || child.localName === 'cr') {
          runText += '\n';
        }
      }

      if (runText.length > 0) {
        const fontFamily = rProps.fontFamily ?? resolvedStyle?.fontFamily ?? defaultFontFamily;
        const fontSizePt = rProps.fontSizePt ?? resolvedStyle?.fontSizePt ?? defaultFontSizePt;
        trackTypography(fontFamily, fontSizePt);
        runs.push({
          text: runText,
          bold: rProps.bold ?? resolvedStyle?.bold,
          italic: rProps.italic ?? resolvedStyle?.italic,
          underline: rProps.underline ?? resolvedStyle?.underline,
          strike: rProps.strike,
          fontFamily,
          fontSizePt,
          color: rProps.color ?? resolvedStyle?.color,
          highlight: rProps.highlight,
        });
      }
    }

    const paragraph: RichParagraphBlock = {
      type: 'paragraph',
      id: `p-${blockSeq++}`,
      runs,
      align,
      headingLevel: resolvedStyle?.headingLevel,
      indentFirstLineMm,
      indentLeftMm,
      spaceBeforePt,
      spaceAfterPt,
      listType,
      backgroundColor,
    };

    return { paragraph, images };
  };

  const parseTableNode = (tblNode: XmlNode): { tableBlock: RichTableBlock; plainMatrix: string[][][] } => {
    const bordered = detectTableBordered(tblNode);
    const tblGrid = findFirstChild(tblNode, 'tblGrid');
    let colWidthsPercent: number[] | undefined;
    if (tblGrid) {
      const cols = getChildElements(tblGrid, 'gridCol').map((c) =>
        parseInt(getAttr(c, 'w:w', 'w') ?? '0', 10)
      );
      const total = cols.reduce((a, b) => a + b, 0);
      if (total > 0) {
        colWidthsPercent = cols.map((w) => Math.round((w / total) * 1000) / 10);
      }
    }

    const trNodes = getChildElements(tblNode, 'tr');
    const rows: RichTableCell[][] = [];
    const plainMatrix: string[][][] = [];

    for (const tr of trNodes) {
      const tcNodes = getChildElements(tr, 'tc');
      const rowCells: RichTableCell[] = [];
      const plainRow: string[][] = [];

      tcNodes.forEach((tc, colIdx) => {
        const tcPr = findFirstChild(tc, 'tcPr');
        const gridSpanNode = tcPr ? findFirstChild(tcPr, 'gridSpan') : null;
        const colSpan = gridSpanNode
          ? parseInt(getAttr(gridSpanNode, 'w:val', 'val') ?? '1', 10)
          : 1;
        const shdNode = tcPr ? findFirstChild(tcPr, 'shd') : null;
        const fillRaw = shdNode ? getAttr(shdNode, 'w:fill', 'fill') : undefined;
        const backgroundColor =
          fillRaw && fillRaw.toLowerCase() !== 'auto' && fillRaw.toUpperCase() !== 'FFFFFF'
            ? fillRaw.toUpperCase()
            : undefined;

        const cellParagraphs: RichParagraphBlock[] = [];
        const plainLines: string[] = [];

        const walkCellChildren = (parent: XmlNode) => {
          for (const ch of parent.children) {
            if (!isXmlNode(ch)) continue;
            if (ch.localName === 'p') {
              const { paragraph } = parseParagraphNode(ch);
              cellParagraphs.push(paragraph);
              const t = paragraph.runs.map((r) => r.text).join('').trim();
              if (t) plainLines.push(t);
            } else if (ch.localName === 'sdt') {
              const content = findFirstChild(ch, 'sdtContent');
              if (content) walkCellChildren(content);
            } else if (ch.localName === 'tbl') {
              // Nested table inside a cell: flatten readable rows into cell paragraphs
              const nested = parseTableNode(ch);
              for (const nr of nested.plainMatrix) {
                const line = nr.map((c) => c.join(' ')).filter(Boolean).join(' | ');
                if (line) {
                  plainLines.push(line);
                  cellParagraphs.push({
                    type: 'paragraph',
                    id: `p-${blockSeq++}`,
                    runs: [{ text: line, fontFamily: defaultFontFamily, fontSizePt: defaultFontSizePt }],
                  });
                }
              }
            }
          }
        };
        walkCellChildren(tc);

        rowCells.push({
          paragraphs: cellParagraphs,
          colSpan: colSpan > 1 ? colSpan : undefined,
          backgroundColor,
          widthPercent: colWidthsPercent?.[colIdx],
        });
        plainRow.push(plainLines);
      });

      if (rowCells.length > 0) {
        rows.push(rowCells);
        plainMatrix.push(plainRow);
      }
    }

    return {
      tableBlock: {
        type: 'table',
        id: `tbl-${blockSeq++}`,
        rows,
        bordered,
        colWidthsPercent,
      },
      plainMatrix,
    };
  };

  // Walk body blocks (unwrapping <w:sdt><w:sdtContent>)
  const blocks: RichBlock[] = [];
  let parentOrganization = '';
  let organization = '';
  let docNumber = '';
  let locationDate = '';
  let title = '';
  let docAbstract = '';
  let signerAuthority = '';
  let signerTitle = '';
  let signerName = '';
  let recipients = '';
  let isNd30Like = false;
  const nd30BodyParagraphs: string[] = [];
  const extractedTables: ImportedSpreadsheetSheet[] = [];

  const walkBodyNodes = (parent: XmlNode) => {
    for (const child of parent.children) {
      if (!isXmlNode(child)) continue;

      if (child.localName === 'sdt') {
        const sdtContent = findFirstChild(child, 'sdtContent');
        if (sdtContent) walkBodyNodes(sdtContent);
        continue;
      }

      if (child.localName === 'p') {
        const { paragraph, images } = parseParagraphNode(child);
        const text = paragraph.runs.map((r) => r.text).join('').trim();
        if (images.length > 0) {
          blocks.push(...images);
        }
        if (text.length > 0 || images.length === 0) {
          blocks.push(paragraph);
        }
        if (text && !/^[_─—-]{4,}$/.test(text)) {
          nd30BodyParagraphs.push(text);
        }
        continue;
      }

      if (child.localName === 'tbl') {
        const { tableBlock, plainMatrix } = parseTableNode(child);
        if (tableBlock.rows.length === 0) continue;
        blocks.push(tableBlock);

        if (!organization && isNd30HeaderTableCells(plainMatrix)) {
          isNd30Like = true;
          const leftLines = plainMatrix[0][0].filter((l) => !/^[_─-]+$/.test(l));
          const rightLines = plainMatrix[0][1].filter((l) => !/^[_─-]+$/.test(l));
          const numIdx = leftLines.findIndex((l) => /^Số\s*:/i.test(l));
          if (numIdx >= 0) {
            docNumber = leftLines[numIdx].replace(/^Số\s*:\s*/i, '').trim();
          }
          const orgLines = leftLines.filter((_, idx) => idx !== numIdx);
          if (orgLines.length >= 2) {
            parentOrganization = orgLines[0];
            organization = orgLines[1];
          } else if (orgLines.length === 1) {
            organization = orgLines[0];
          }
          const dateLine = rightLines.find((l) => /ngày\s+\d+/i.test(l));
          if (dateLine) locationDate = dateLine;
          continue;
        }

        if (isNd30FooterTableCells(plainMatrix)) {
          isNd30Like = true;
          const leftLines = plainMatrix[0][0];
          const rightLines = plainMatrix[0][1];
          const recLines = leftLines.filter((l) => !/^Nơi nhận\s*:?$/i.test(l));
          if (recLines.length > 0) recipients = recLines.join('\n');

          const sigLines = rightLines.filter((l) => !/^\(Ký,/i.test(l));
          if (sigLines.length >= 3) {
            signerAuthority = sigLines[0];
            signerTitle = sigLines[1];
            signerName = sigLines[sigLines.length - 1];
          } else if (sigLines.length === 2) {
            signerTitle = sigLines[0];
            signerName = sigLines[1];
          } else if (sigLines.length === 1) {
            signerTitle = sigLines[0];
          }
          continue;
        }

        // Data table inside Word document
        const matrix = plainMatrix.map((r) => r.map((cellLines) => cellLines.join(' ')));
        const maxCols = Math.max(1, ...matrix.map((r) => r.length));
        const padded = matrix.map((r) =>
          Array.from({ length: maxCols }, (_, i) => r[i] ?? '')
        );
        const grid: SpreadsheetCell[][] = padded.map((r, rIdx) =>
          r.map((val) => ({ value: val, bold: rIdx === 0 }))
        );
        extractedTables.push({
          id: `docx-tbl-${extractedTables.length + 1}`,
          name: `Bảng ${extractedTables.length + 1}`,
          headers: padded[0] ?? ['Cột 1'],
          rows: padded.slice(1),
          grid,
        });
        for (const r of padded) {
          const line = r.filter(Boolean).join(' | ');
          if (line) nd30BodyParagraphs.push(line);
        }
      }
    }
  };
  walkBodyNodes(bodyNode);

  // Determine detected fonts & dominant font size
  const detectedFonts = Array.from(fontUsage.entries())
    .sort((a, b) => b[1] - a[1])
    .map(([f]) => f);
  if (detectedFonts.length === 0 && defaultFontFamily) {
    detectedFonts.push(defaultFontFamily);
  }

  let detectedSizePt: number | null = null;
  let maxSizeCount = 0;
  for (const [pt, count] of sizeUsage.entries()) {
    if (count > maxSizeCount) {
      maxSizeCount = count;
      detectedSizePt = pt;
    }
  }
  if (detectedSizePt === null) detectedSizePt = defaultFontSizePt;

  // Extract title & abstract for NĐ 30 metadata view
  const remainingBody = [...nd30BodyParagraphs];
  if (remainingBody.length > 0) {
    const first = remainingBody[0];
    const isShortUpperTitle =
      first.length <= 80 &&
      first === first.toUpperCase() &&
      /[A-ZÀ-Ỹ]/.test(first) &&
      !/^CHƯƠNG\s+/i.test(first) &&
      !/^I+\.\s+/.test(first);

    if (isShortUpperTitle) {
      title = remainingBody.shift() ?? '';
      if (
        remainingBody.length > 0 &&
        (/^Về việc\b/i.test(remainingBody[0]) ||
          (organization &&
            remainingBody[0].length <= 140 &&
            !/^Căn cứ\b/i.test(remainingBody[0]) &&
            !/^Kính gửi\b/i.test(remainingBody[0]) &&
            !/^Điều\s+\d+/i.test(remainingBody[0])))
      ) {
        docAbstract = remainingBody.shift() ?? '';
      }
    }
  }

  if (!title) {
    title = stripExtension(fileName).replace(/[_-]+/g, ' ') || 'Văn bản Word';
  }

  const bodyFontSizePt: 13 | 14 = detectedSizePt === 13 ? 13 : 14;
  const richDoc: RichWordDocument = {
    fileName,
    sourceFormat: 'docx',
    title,
    defaultFontFamily: detectedFonts[0] ?? defaultFontFamily,
    defaultFontSizePt: detectedSizePt ?? defaultFontSizePt,
    marginsMm,
    blocks:
      blocks.length > 0
        ? blocks
        : [
            {
              type: 'paragraph',
              id: 'p-empty',
              runs: [{ text: '', fontFamily: defaultFontFamily, fontSizePt: defaultFontSizePt }],
            },
          ],
    detectedFonts,
    detectedSizePt,
    isNd30Like,
  };

  return {
    fileName,
    parentOrganization,
    organization,
    docNumber,
    locationDate,
    title,
    docAbstract,
    bodyText: remainingBody.join('\n'),
    signerAuthority,
    signerTitle,
    signerName,
    recipients,
    bodyFontSizePt,
    detectedFonts,
    detectedSizePt,
    paragraphCount: remainingBody.length,
    tables: extractedTables,
    richDoc,
  };
}

/* ============================================================================
 * 2. ODT, RTF, HTML, Legacy .DOC, and Plain Text -> RichWordDocument Parsers
 * ========================================================================== */

async function importOdtFromBytes(
  bytes: Uint8Array,
  fileName: string
): Promise<ImportedDocxDocument> {
  const zip = await JSZip.loadAsync(bytes);
  const contentFile = findZipEntryCaseInsensitive(zip, 'content.xml');
  if (!contentFile) {
    throw new Error('Tệp .odt không hợp lệ (không tìm thấy content.xml).');
  }
  const xml = await contentFile.async('string');
  const root = parseXml(xml);
  const blocks: RichBlock[] = [];
  let seq = 1;

  if (root) {
    const textRoot = findAllDescendants(root, 'text')[0] ?? root;
    for (const child of textRoot.children) {
      if (!isXmlNode(child)) continue;
      if (child.localName === 'h' || child.localName === 'p') {
        const text = getTextContent(child).trim();
        const level =
          child.localName === 'h'
            ? (Math.min(3, Math.max(1, parseInt(getAttr(child, 'outline-level') ?? '1', 10))) as
                | 1
                | 2
                | 3)
            : undefined;
        blocks.push({
          type: 'paragraph',
          id: `odt-p-${seq++}`,
          headingLevel: level,
          runs: [{ text, bold: Boolean(level), fontFamily: 'Times New Roman', fontSizePt: 14 }],
        });
      } else if (child.localName === 'table') {
        const trNodes = findAllDescendants(child, 'table-row');
        const rows: RichTableCell[][] = trNodes.map((tr) =>
          getChildElements(tr, 'table-cell').map((tc) => ({
            paragraphs: [
              {
                type: 'paragraph' as const,
                id: `odt-c-${seq++}`,
                runs: [
                  {
                    text: getTextContent(tc).trim(),
                    fontFamily: 'Times New Roman',
                    fontSizePt: 13,
                  },
                ],
              },
            ],
          }))
        );
        if (rows.length > 0) {
          blocks.push({ type: 'table', id: `odt-t-${seq++}`, rows, bordered: true });
        }
      }
    }
  }

  return buildDocumentResultFromRichDoc({
    fileName,
    sourceFormat: 'odt',
    title: stripExtension(fileName) || 'Tài liệu ODT',
    defaultFontFamily: 'Times New Roman',
    defaultFontSizePt: 14,
    marginsMm: { top: 20, right: 20, bottom: 20, left: 25 },
    blocks,
    detectedFonts: ['Times New Roman'],
    detectedSizePt: 14,
    isNd30Like: false,
  });
}

function decodeRtfToLines(rtf: string): string[] {
  // Remove header groups like fonttbl, colortbl, stylesheet, info
  let cleaned = rtf.replace(/\{\\\*?[a-z]+[^}]*\}/gi, (m) =>
    /\\(fonttbl|colortbl|stylesheet|info|pict|header|footer|object)\b/i.test(m) ? '' : m
  );
  // Decode Unicode \uN? escapes (handles Vietnamese diacritics in RTF)
  cleaned = cleaned.replace(/\\u(-?\d+)\??/g, (_, numStr: string) => {
    let code = parseInt(numStr, 10);
    if (code < 0) code += 65536;
    return String.fromCharCode(code);
  });
  cleaned = cleaned.replace(/\\'([0-9a-fA-F]{2})/g, (_, hex: string) =>
    String.fromCharCode(parseInt(hex, 16))
  );
  cleaned = cleaned
    .replace(/\\par\b/g, '\n')
    .replace(/\\line\b/g, '\n')
    .replace(/\\tab\b/g, '\t')
    .replace(/\\[a-z]+-?\d*\s?/gi, '')
    .replace(/[{}]/g, '');

  return cleaned
    .split('\n')
    .map((l) => l.trim())
    .filter((l) => l.length > 0);
}

function extractLegacyDocTextLines(bytes: Uint8Array): string[] {
  // Best-effort extraction of readable UTF-16LE Vietnamese/Latin runs from OLE2 .doc
  const lines: string[] = [];
  let current = '';
  for (let i = 0; i + 1 < bytes.length; i += 2) {
    const code = bytes[i] | (bytes[i + 1] << 8);
    const isVietnameseOrLatin =
      code === 0x000d ||
      code === 0x000a ||
      code === 0x0009 ||
      (code >= 0x0020 && code <= 0x007e) ||
      (code >= 0x00c0 && code <= 0x024f) ||
      (code >= 0x1e00 && code <= 0x1eff) ||
      code === 0x2013 ||
      code === 0x2014 ||
      code === 0x201c ||
      code === 0x201d;

    if (isVietnameseOrLatin) {
      if (code === 0x000d || code === 0x000a) {
        const trimmed = current.trim();
        if (trimmed.length >= 4 && !/^(Root Entry|WordDocument|1Table|0Table|SummaryInformation|DocumentSummaryInformation|CompObj|Microsoft Word)/i.test(trimmed)) {
          lines.push(trimmed);
        }
        current = '';
      } else {
        current += String.fromCharCode(code);
      }
    } else {
      const trimmed = current.trim();
      if (trimmed.length >= 8 && /[a-zA-ZÀ-ỹ]{3,}/.test(trimmed) && !/^(Root Entry|WordDocument|1Table|0Table|SummaryInformation|DocumentSummaryInformation|CompObj|Microsoft Word|Times New Roman|Calibri|Cambria|Normal)/i.test(trimmed)) {
        lines.push(trimmed);
      }
      current = '';
    }
  }
  return Array.from(new Set(lines)).slice(0, 400);
}

function importHtmlDocumentFromText(html: string, fileName: string): ImportedDocxDocument {
  // Strip script/style blocks safely
  const safe = html
    .replace(/<script[\s\S]*?<\/script>/gi, '')
    .replace(/<style[\s\S]*?<\/style>/gi, '');

  const blocks: RichBlock[] = [];
  let seq = 1;

  // Extract tables and block text using XML/HTML tolerant parser
  const parsed = parseXml(`<root>${safe}</root>`);
  const walk = (node: XmlNode) => {
    for (const child of node.children) {
      if (!isXmlNode(child)) continue;
      const tag = child.localName.toLowerCase();
      if (tag === 'table') {
        const trs = findAllDescendants(child, 'tr');
        const rows: RichTableCell[][] = trs.map((tr) =>
          getChildElements(tr).filter((c) => ['td', 'th'].includes(c.localName.toLowerCase())).map((td) => ({
            paragraphs: [
              {
                type: 'paragraph' as const,
                id: `htm-c-${seq++}`,
                runs: [
                  {
                    text: getTextContent(td).replace(/\s+/g, ' ').trim(),
                    bold: td.localName.toLowerCase() === 'th',
                    fontFamily: 'Times New Roman',
                    fontSizePt: 13,
                  },
                ],
              },
            ],
          }))
        ).filter((r) => r.length > 0);
        if (rows.length > 0) {
          blocks.push({ type: 'table', id: `htm-t-${seq++}`, rows, bordered: true });
        }
      } else if (['p', 'h1', 'h2', 'h3', 'li'].includes(tag)) {
        const text = getTextContent(child).replace(/\s+/g, ' ').trim();
        if (text) {
          const level = tag === 'h1' ? 1 : tag === 'h2' ? 2 : tag === 'h3' ? 3 : undefined;
          blocks.push({
            type: 'paragraph',
            id: `htm-p-${seq++}`,
            headingLevel: level,
            listType: tag === 'li' ? 'bullet' : undefined,
            runs: [{ text, bold: Boolean(level), fontFamily: 'Times New Roman', fontSizePt: 14 }],
          });
        }
      } else {
        walk(child);
      }
    }
  };
  if (parsed) walk(parsed);

  if (blocks.length === 0) {
    const fallbackLines = safe
      .replace(/<[^>]+>/g, '\n')
      .split('\n')
      .map((l) => l.trim())
      .filter(Boolean);
    for (const line of fallbackLines) {
      blocks.push({
        type: 'paragraph',
        id: `htm-f-${seq++}`,
        runs: [{ text: line, fontFamily: 'Times New Roman', fontSizePt: 14 }],
      });
    }
  }

  return buildDocumentResultFromRichDoc({
    fileName,
    sourceFormat: 'html',
    title: stripExtension(fileName) || 'Tài liệu HTML',
    defaultFontFamily: 'Times New Roman',
    defaultFontSizePt: 14,
    marginsMm: { top: 20, right: 20, bottom: 20, left: 25 },
    blocks,
    detectedFonts: ['Times New Roman'],
    detectedSizePt: 14,
    isNd30Like: false,
  });
}

function buildDocumentResultFromRichDoc(richDoc: RichWordDocument): ImportedDocxDocument {
  const plain = richDocumentToPlainText(richDoc);
  const lines = plain.split('\n').filter((l) => l.trim().length > 0);
  const tables: ImportedSpreadsheetSheet[] = [];

  for (const b of richDoc.blocks) {
    if (b.type !== 'table') continue;
    const matrix = b.rows.map((r) =>
      r.map((cell) =>
        cell.paragraphs
          .map((p) => p.runs.map((run) => run.text).join('').trim())
          .filter(Boolean)
          .join(' ')
      )
    );
    const maxCols = Math.max(1, ...matrix.map((r) => r.length));
    const padded = matrix.map((r) =>
      Array.from({ length: maxCols }, (_, i) => r[i] ?? '')
    );
    tables.push({
      id: `doc-tbl-${tables.length + 1}`,
      name: `Bảng ${tables.length + 1}`,
      headers: padded[0] ?? ['Cột 1'],
      rows: padded.slice(1),
      grid: padded.map((r, rIdx) => r.map((v) => ({ value: v, bold: rIdx === 0 }))),
    });
  }

  return {
    fileName: richDoc.fileName,
    parentOrganization: '',
    organization: '',
    docNumber: '',
    locationDate: '',
    title: richDoc.title,
    docAbstract: '',
    bodyText: plain,
    signerAuthority: '',
    signerTitle: '',
    signerName: '',
    recipients: '',
    bodyFontSizePt: richDoc.defaultFontSizePt === 13 ? 13 : 14,
    detectedFonts: richDoc.detectedFonts,
    detectedSizePt: richDoc.detectedSizePt,
    paragraphCount: lines.length,
    tables,
    richDoc,
  };
}

/* ============================================================================
 * 3. EXCEL / SPREADSHEET PARSER, LIVE FORMULA ENGINE & EXPORTER
 * ========================================================================== */

export function colIndexToLetter(index: number): string {
  let n = index;
  let result = '';
  while (n >= 0) {
    result = String.fromCharCode((n % 26) + 65) + result;
    n = Math.floor(n / 26) - 1;
  }
  return result;
}

export function letterToColIndex(letters: string): number {
  let result = 0;
  const upper = letters.toUpperCase();
  for (let i = 0; i < upper.length; i++) {
    result = result * 26 + (upper.charCodeAt(i) - 64);
  }
  return result - 1;
}

function parseNumericCellValue(raw: string): number | null {
  const trimmed = raw.trim();
  if (!trimmed) return null;
  // Support standard numbers like 1250.5 or Vietnamese thousands 1.500.000
  if (/^-?\d{1,3}(\.\d{3})+(,\d+)?$/.test(trimmed)) {
    const normalized = trimmed.replace(/\./g, '').replace(',', '.');
    const n = Number(normalized);
    return Number.isFinite(n) ? n : null;
  }
  const normalized = trimmed.replace(/,/g, '');
  if (/^-?\d+(\.\d+)?$/.test(normalized)) {
    const n = Number(normalized);
    return Number.isFinite(n) ? n : null;
  }
  return null;
}

/**
 * Evaluates common Excel formulas (=SUM, =AVERAGE, =COUNT, =MIN, =MAX, and + - * / arithmetic)
 * live against a sheet's grid without requiring eval().
 */
export function evaluateSpreadsheetFormula(
  formula: string,
  grid: SpreadsheetCell[][],
  depth = 0
): string {
  if (depth > 8) return '#REF!';
  const trimmed = formula.trim();
  if (!trimmed.startsWith('=')) return trimmed;
  const expr = trimmed.slice(1).trim();
  if (!expr) return '';

  const getCellNum = (colLetters: string, rowNumStr: string): number => {
    const c = letterToColIndex(colLetters);
    const r = parseInt(rowNumStr, 10) - 1;
    const cell = grid[r]?.[c];
    if (!cell) return 0;
    const valStr = cell.formula
      ? evaluateSpreadsheetFormula(cell.formula, grid, depth + 1)
      : cell.value;
    return parseNumericCellValue(valStr) ?? 0;
  };

  const getRangeNums = (startRef: string, endRef: string): number[] => {
    const m1 = startRef.match(/^([A-Z]+)(\d+)$/i);
    const m2 = endRef.match(/^([A-Z]+)(\d+)$/i);
    if (!m1 || !m2) return [];
    const c1 = Math.min(letterToColIndex(m1[1]), letterToColIndex(m2[1]));
    const c2 = Math.max(letterToColIndex(m1[1]), letterToColIndex(m2[1]));
    const r1 = Math.min(parseInt(m1[2], 10) - 1, parseInt(m2[2], 10) - 1);
    const r2 = Math.max(parseInt(m1[2], 10) - 1, parseInt(m2[2], 10) - 1);
    const nums: number[] = [];
    for (let r = r1; r <= r2; r++) {
      for (let c = c1; c <= c2; c++) {
        const cell = grid[r]?.[c];
        if (!cell) continue;
        const valStr = cell.formula
          ? evaluateSpreadsheetFormula(cell.formula, grid, depth + 1)
          : cell.value;
        const num = parseNumericCellValue(valStr);
        if (num !== null) nums.push(num);
      }
    }
    return nums;
  };

  const collectFuncArgs = (argsStr: string): number[] => {
    const nums: number[] = [];
    const tokens = argsStr.split(/[,;]/).map((t) => t.trim()).filter(Boolean);
    for (const tok of tokens) {
      if (tok.includes(':')) {
        const [a, b] = tok.split(':');
        nums.push(...getRangeNums(a.trim(), b.trim()));
      } else if (/^[A-Z]+\d+$/i.test(tok)) {
        const m = tok.match(/^([A-Z]+)(\d+)$/i)!;
        nums.push(getCellNum(m[1], m[2]));
      } else {
        const n = parseNumericCellValue(tok);
        if (n !== null) nums.push(n);
      }
    }
    return nums;
  };

  // Replace aggregate functions SUM/AVERAGE/COUNT/MIN/MAX
  const resolvedFuncs = expr.replace(
    /\b(SUM|AVERAGE|AVG|COUNT|MIN|MAX)\s*\(([^()]*)\)/gi,
    (_, fnName: string, args: string) => {
      const nums = collectFuncArgs(args);
      const fn = fnName.toUpperCase();
      if (fn === 'SUM') return String(nums.reduce((a, b) => a + b, 0));
      if (fn === 'AVERAGE' || fn === 'AVG') {
        return nums.length > 0
          ? String(nums.reduce((a, b) => a + b, 0) / nums.length)
          : '0';
      }
      if (fn === 'COUNT') return String(nums.length);
      if (fn === 'MIN') return nums.length > 0 ? String(Math.min(...nums)) : '0';
      if (fn === 'MAX') return nums.length > 0 ? String(Math.max(...nums)) : '0';
      return '0';
    }
  );

  // Replace standalone cell refs like A1, B2
  const resolvedRefs = resolvedFuncs.replace(/\b([A-Z]+)(\d+)\b/gi, (_, col: string, row: string) =>
    String(getCellNum(col, row))
  );

  // Safe recursive-descent arithmetic evaluator (numbers, +, -, *, /, parentheses)
  const val = safeEvalArithmetic(resolvedRefs);
  if (val === null || !Number.isFinite(val)) return formula;
  return Number.isInteger(val) ? String(val) : String(Math.round(val * 10000) / 10000);
}

function safeEvalArithmetic(expr: string): number | null {
  const tokens = expr.match(/\d+(?:\.\d+)?|[+\-*/()]/g);
  if (!tokens || tokens.join('') !== expr.replace(/\s+/g, '')) return null;
  let pos = 0;

  const parseExpr = (): number => {
    let left = parseTerm();
    while (tokens[pos] === '+' || tokens[pos] === '-') {
      const op = tokens[pos++];
      const right = parseTerm();
      left = op === '+' ? left + right : left - right;
    }
    return left;
  };

  const parseTerm = (): number => {
    let left = parseFactor();
    while (tokens[pos] === '*' || tokens[pos] === '/') {
      const op = tokens[pos++];
      const right = parseFactor();
      left = op === '*' ? left * right : right === 0 ? NaN : left / right;
    }
    return left;
  };

  const parseFactor = (): number => {
    if (tokens[pos] === '+') {
      pos++;
      return parseFactor();
    }
    if (tokens[pos] === '-') {
      pos++;
      return -parseFactor();
    }
    if (tokens[pos] === '(') {
      pos++;
      const v = parseExpr();
      if (tokens[pos] === ')') pos++;
      return v;
    }
    const raw = tokens[pos++];
    return raw !== undefined ? Number(raw) : NaN;
  };

  const result = parseExpr();
  return pos === tokens.length && Number.isFinite(result) ? result : null;
}

export function ensureSheetGrid(sheet: ImportedSpreadsheetSheet): SpreadsheetCell[][] {
  if (sheet.grid && sheet.grid.length > 0) return sheet.grid;
  const allRows = [sheet.headers, ...sheet.rows];
  return allRows.map((row, rIdx) =>
    row.map((val) => ({
      value: val,
      formula: val.trim().startsWith('=') ? val.trim() : undefined,
      bold: rIdx === 0,
    }))
  );
}

export function syncSheetLegacyArrays(sheet: ImportedSpreadsheetSheet): ImportedSpreadsheetSheet {
  const grid = ensureSheetGrid(sheet);
  const headers = (grid[0] ?? []).map((cell, i) => cell.value || `Cột ${i + 1}`);
  const rows = grid.slice(1).map((r) =>
    r.map((cell) =>
      cell.formula ? evaluateSpreadsheetFormula(cell.formula, grid) : cell.value
    )
  );
  return {
    ...sheet,
    grid,
    headers,
    rows,
  };
}

/**
 * Đọc tệp bảng tính Excel (.xlsx, .xlsm, .xls, .ods), HTML-table .xls, hoặc CSV/TSV/TXT
 * giữ nguyên toàn bộ các sheet, tất cả các dòng (kể cả tiêu đề/dòng trống), công thức (=SUM...),
 * vùng gộp ô (!merges), độ rộng cột và tiếng Việt UTF-8.
 */
export function importSpreadsheetFromBytes(
  bytes: Uint8Array,
  fileName: string
): ImportedSpreadsheetWorkbook {
  const ext = getExtension(fileName);
  const baseTitle = stripExtension(fileName) || 'Bảng dữ liệu';

  if (ext === 'txt' || ext === 'md') {
    const text = decodeTextBytes(bytes);
    const parsed = parseListFromText(text);
    const grid: SpreadsheetCell[][] = [
      parsed.headers.map((h) => ({ value: h, bold: true })),
      ...parsed.rows.map((r) => r.map((v) => ({ value: v }))),
    ];
    return {
      fileName,
      title: baseTitle,
      sourceFormat: 'txt',
      sheets: [
        {
          id: 'sheet-1',
          name: 'Sheet 1',
          headers: parsed.headers,
          rows: parsed.rows,
          grid,
        },
      ],
    };
  }

  const headText = decodeTextBytes(bytes.subarray(0, Math.min(bytes.length, 4096))).trimStart().toLowerCase();
  const isHtmlTable =
    headText.startsWith('<!doctype html') ||
    headText.startsWith('<html') ||
    headText.includes('<table');
  const isDelimitedText = ext === 'csv' || ext === 'tsv' || isHtmlTable;

  const workbook = isDelimitedText
    ? XLSX.read(decodeTextBytes(bytes), {
        type: 'string',
        cellFormula: true,
        cellNF: true,
      })
    : XLSX.read(bytes, {
        type: 'array',
        cellFormula: true,
        cellNF: true,
      });

  const sheets: ImportedSpreadsheetSheet[] = [];

  for (let sIdx = 0; sIdx < workbook.SheetNames.length; sIdx++) {
    const sheetName = workbook.SheetNames[sIdx];
    const ws = workbook.Sheets[sheetName];
    if (!ws) continue;

    const ref = ws['!ref'];
    if (!ref) {
      const emptyGrid: SpreadsheetCell[][] = [
        [{ value: 'Cột 1', bold: true }, { value: 'Cột 2', bold: true }, { value: 'Cột 3', bold: true }],
        [{ value: '' }, { value: '' }, { value: '' }],
      ];
      sheets.push(
        syncSheetLegacyArrays({
          id: `sheet-${sIdx + 1}`,
          name: sheetName,
          headers: [],
          rows: [],
          grid: emptyGrid,
        })
      );
      continue;
    }

    const range = XLSX.utils.decode_range(ref);
    const rowCount = Math.min(500, Math.max(1, range.e.r - range.s.r + 1));
    const colCount = Math.min(40, Math.max(1, range.e.c - range.s.c + 1));

    const grid: SpreadsheetCell[][] = [];
    for (let rOffset = 0; rOffset < rowCount; rOffset++) {
      const r = range.s.r + rOffset;
      const rowCells: SpreadsheetCell[] = [];
      for (let cOffset = 0; cOffset < colCount; cOffset++) {
        const c = range.s.c + cOffset;
        const addr = XLSX.utils.encode_cell({ r, c });
        const cellObj = ws[addr] as XLSX.CellObject | undefined;
        if (!cellObj) {
          rowCells.push({ value: '' });
          continue;
        }
        const formula = cellObj.f ? `=${cellObj.f}` : undefined;
        const display =
          cellObj.w !== undefined && cellObj.w !== null
            ? String(cellObj.w).trim()
            : cellObj.v !== undefined && cellObj.v !== null
              ? String(cellObj.v).trim()
              : '';
        rowCells.push({
          value: display,
          formula,
          bold: rOffset === 0,
        });
      }
      grid.push(rowCells);
    }

    // Trim trailing completely empty rows (keep internal blank rows to preserve layout & formula row refs!)
    while (grid.length > 1 && grid[grid.length - 1].every((c) => !c.value && !c.formula)) {
      grid.pop();
    }

    // Evaluate formulas whose cached value is missing
    for (let r = 0; r < grid.length; r++) {
      for (let c = 0; c < grid[r].length; c++) {
        const cell = grid[r][c];
        if (cell.formula && !cell.value) {
          cell.value = evaluateSpreadsheetFormula(cell.formula, grid);
        }
      }
    }

    const merges: SpreadsheetMerge[] = (ws['!merges'] ?? []).map((m) => ({
      sRow: Math.max(0, m.s.r - range.s.r),
      sCol: Math.max(0, m.s.c - range.s.c),
      eRow: Math.max(0, m.e.r - range.s.r),
      eCol: Math.max(0, m.e.c - range.s.c),
    }));

    const colWidths = (ws['!cols'] ?? []).map((col) =>
      col && typeof col.wch === 'number' ? col.wch : 14
    );

    sheets.push(
      syncSheetLegacyArrays({
        id: `sheet-${sIdx + 1}`,
        name: sheetName,
        headers: [],
        rows: [],
        grid,
        merges: merges.length > 0 ? merges : undefined,
        colWidths: colWidths.length > 0 ? colWidths : undefined,
      })
    );
  }

  if (sheets.length === 0) {
    throw new Error('Không tìm thấy dữ liệu trong tệp bảng tính.');
  }

  const sourceFormat: ImportedSpreadsheetWorkbook['sourceFormat'] = isHtmlTable
    ? 'html'
    : ext === 'csv'
      ? 'csv'
      : ext === 'tsv'
        ? 'tsv'
        : ext === 'xls'
          ? 'xls'
          : ext === 'ods'
            ? 'ods'
            : 'xlsx';

  return {
    fileName,
    title: baseTitle,
    sourceFormat,
    sheets,
  };
}

/**
 * Xuất toàn bộ các sheet đã chỉnh sửa thành một tệp Excel (.xlsx) hoàn chỉnh,
 * bảo toàn công thức (=SUM...), giá trị số, vùng gộp ô (!merges) và độ rộng cột.
 */
export function exportWorkbookSheetsToXlsxBlob(
  sheets: ImportedSpreadsheetSheet[]
): Blob {
  const wb = XLSX.utils.book_new();
  const usedNames = new Set<string>();

  for (let i = 0; i < sheets.length; i++) {
    const s = sheets[i];
    const grid = ensureSheetGrid(s);
    const maxCols = Math.max(1, ...grid.map((r) => r.length));
    const ws: XLSX.WorkSheet = {};

    for (let r = 0; r < grid.length; r++) {
      for (let c = 0; c < maxCols; c++) {
        const cell = grid[r]?.[c];
        if (!cell) continue;
        const addr = XLSX.utils.encode_cell({ r, c });
        if (cell.formula && cell.formula.trim().startsWith('=')) {
          const evaluated = evaluateSpreadsheetFormula(cell.formula, grid);
          const numVal = parseNumericCellValue(evaluated);
          ws[addr] =
            numVal !== null
              ? { t: 'n', f: cell.formula.trim().slice(1), v: numVal }
              : { t: 's', f: cell.formula.trim().slice(1), v: evaluated };
        } else {
          const rawVal = cell.value ?? '';
          // Keep leading-zero IDs (like phone numbers 0901...) as strings
          const isLeadingZeroId = /^0\d+$/.test(rawVal.trim());
          const pureNumber = !isLeadingZeroId && /^-?\d+(\.\d+)?$/.test(rawVal.trim());
          ws[addr] = pureNumber
            ? { t: 'n', v: Number(rawVal.trim()) }
            : { t: 's', v: rawVal };
        }
      }
    }

    ws['!ref'] = XLSX.utils.encode_range({
      s: { r: 0, c: 0 },
      e: { r: Math.max(0, grid.length - 1), c: Math.max(0, maxCols - 1) },
    });

    if (s.merges && s.merges.length > 0) {
      ws['!merges'] = s.merges.map((m) => ({
        s: { r: m.sRow, c: m.sCol },
        e: { r: m.eRow, c: m.eCol },
      }));
    }

    ws['!cols'] = Array.from({ length: maxCols }, (_, colIdx) => {
      if (s.colWidths?.[colIdx]) return { wch: s.colWidths[colIdx] };
      const maxLen = Math.max(
        10,
        ...grid.map((r) => (r[colIdx]?.value ?? '').length)
      );
      return { wch: Math.min(44, maxLen + 4) };
    });

    let safeName = (s.name || `Sheet ${i + 1}`)
      .replace(/[\\/?*[\]:]/g, ' ')
      .trim()
      .slice(0, 31);
    if (!safeName) safeName = `Sheet ${i + 1}`;
    while (usedNames.has(safeName)) {
      safeName = `${safeName.slice(0, 27)}_${i + 1}`;
    }
    usedNames.add(safeName);
    XLSX.utils.book_append_sheet(wb, ws, safeName);
  }

  const out = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
  return new Blob([out], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
}

/**
 * Xuất toàn bộ các sheet kèm ảnh đã chèn sang tệp Excel (.xlsx) chuẩn OOXML.
 * Nếu có ảnh đính kèm trong bất kỳ sheet nào, nhúng thực tế vào `xl/media/` và `xl/drawings/`.
 */
export async function exportWorkbookSheetsWithImagesToXlsxBlob(
  sheets: ImportedSpreadsheetSheet[]
): Promise<Blob> {
  const baseBlob = exportWorkbookSheetsToXlsxBlob(sheets);
  const hasImages = sheets.some((s) => (s.images?.length ?? 0) > 0);
  if (!hasImages) {
    return baseBlob;
  }
  const baseBytes = new Uint8Array(await baseBlob.arrayBuffer());
  const enhancedBytes = await injectImagesIntoXlsxBytes(baseBytes, sheets);
  const blobBytes = new Uint8Array(enhancedBytes.byteLength);
  blobBytes.set(enhancedBytes);
  return new Blob([blobBytes], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
}

/* ============================================================================
 * 4. UNIFIED OFFICE FILE ROUTER (Magic Bytes + Structure + Extension)
 * ========================================================================== */

/**
 * Bộ nhận diện và nhập tệp văn phòng hợp nhất:
 * - Tự động nhận diện bằng chữ ký nhị phân (magic bytes), cấu trúc ZIP bên trong và nội dung,
 *   không phụ thuộc hoàn toàn vào đuôi file.
 * - Hỗ trợ: .docx, .docm, .dotx, .odt, .rtf, .doc, .html, .xlsx, .xlsm, .xls, .ods, .csv, .tsv, .txt, .md.
 */
export async function importOfficeFileFromBytes(
  bytes: Uint8Array,
  fileName: string
): Promise<ImportedOfficeResult> {
  if (!bytes || bytes.length === 0) {
    throw new Error(`Tệp "${fileName}" đang rỗng (0 byte).`);
  }

  const format = await detectOfficeFormat(bytes, fileName);

  if (format === 'docx') {
    const document = await importDocxFromBytes(bytes, fileName);
    return { kind: 'document', document };
  }

  if (format === 'odt') {
    const document = await importOdtFromBytes(bytes, fileName);
    return { kind: 'document', document };
  }

  if (format === 'rtf') {
    const raw = decodeTextBytes(bytes);
    const lines = decodeRtfToLines(raw);
    const blocks: RichBlock[] = lines.map((line, idx) => ({
      type: 'paragraph',
      id: `rtf-p-${idx + 1}`,
      runs: [{ text: line, fontFamily: 'Times New Roman', fontSizePt: 14 }],
    }));
    const document = buildDocumentResultFromRichDoc({
      fileName,
      sourceFormat: 'rtf',
      title: stripExtension(fileName) || 'Tài liệu RTF',
      defaultFontFamily: 'Times New Roman',
      defaultFontSizePt: 14,
      marginsMm: { top: 20, right: 20, bottom: 20, left: 25 },
      blocks,
      detectedFonts: ['Times New Roman'],
      detectedSizePt: 14,
      isNd30Like: false,
    });
    return { kind: 'document', document };
  }

  if (format === 'doc') {
    const lines = extractLegacyDocTextLines(bytes);
    if (lines.length === 0) {
      throw new Error(
        'Tệp Word đời cũ (.doc 97-2003) có định dạng nhị phân phức tạp. Hãy lưu lại dưới dạng .docx trong Microsoft Word hoặc Google Docs rồi mở lại.'
      );
    }
    const blocks: RichBlock[] = lines.map((line, idx) => ({
      type: 'paragraph',
      id: `doc-p-${idx + 1}`,
      runs: [{ text: line, fontFamily: 'Times New Roman', fontSizePt: 14 }],
    }));
    const document = buildDocumentResultFromRichDoc({
      fileName,
      sourceFormat: 'doc',
      title: stripExtension(fileName) || 'Tài liệu Word (.doc)',
      defaultFontFamily: 'Times New Roman',
      defaultFontSizePt: 14,
      marginsMm: { top: 20, right: 20, bottom: 20, left: 25 },
      blocks,
      detectedFonts: ['Times New Roman'],
      detectedSizePt: 14,
      isNd30Like: false,
      warningMessage:
        'Tệp Word cũ (.doc) đã được trích xuất nội dung để sửa tiếp. Nên nhấn "Xuất Word (.docx)" để lưu sang định dạng chuẩn mới.',
    });
    return { kind: 'document', document };
  }

  if (format === 'html-doc') {
    const document = importHtmlDocumentFromText(decodeTextBytes(bytes), fileName);
    return { kind: 'document', document };
  }

  if (
    format === 'xlsx' ||
    format === 'xls' ||
    format === 'ods' ||
    format === 'csv' ||
    format === 'tsv' ||
    format === 'html-table'
  ) {
    const workbook = importSpreadsheetFromBytes(bytes, fileName);
    if (format === 'xlsx') {
      const imagesBySheet = await extractImagesFromXlsxBytes(bytes);
      if (imagesBySheet.size > 0) {
        workbook.sheets = workbook.sheets.map((sheet, idx) => {
          const found = imagesBySheet.get(idx);
          return found && found.length > 0 ? { ...sheet, images: found } : sheet;
        });
      }
    }
    return { kind: 'spreadsheet', workbook };
  }

  // Plain text / Markdown
  const text = decodeTextBytes(bytes).replace(/\r\n/g, '\n');
  const lines = text.split('\n').filter((l) => l.trim().length > 0);
  const hasDelimitedTable =
    lines.length >= 2 &&
    lines.every(
      (l) => l.includes('\t') || l.split(',').length >= 3 || l.split(';').length >= 3
    );

  if (hasDelimitedTable) {
    const workbook = importSpreadsheetFromBytes(bytes, fileName);
    return { kind: 'spreadsheet', workbook };
  }

  const blocks: RichBlock[] = text.split('\n').map((line, idx) => ({
    type: 'paragraph',
    id: `txt-p-${idx + 1}`,
    runs: [{ text: line, fontFamily: 'Times New Roman', fontSizePt: 14 }],
  }));

  const document = buildDocumentResultFromRichDoc({
    fileName,
    sourceFormat: 'txt',
    title: stripExtension(fileName) || 'Văn bản',
    defaultFontFamily: 'Times New Roman',
    defaultFontSizePt: 14,
    marginsMm: { top: 20, right: 20, bottom: 20, left: 25 },
    blocks,
    detectedFonts: ['Times New Roman'],
    detectedSizePt: 14,
    isNd30Like: false,
  });

  return { kind: 'document', document };
}
