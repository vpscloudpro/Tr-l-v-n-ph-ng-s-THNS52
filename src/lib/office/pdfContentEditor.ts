import {
  PDFArray,
  PDFDict,
  PDFDocument,
  PDFName,
  PDFObject,
  PDFRawStream,
  PDFRef,
  StandardFonts,
  decodePDFRawStream,
  rgb,
  type PDFFont,
} from 'pdf-lib';
import fontkit from '@pdf-lib/fontkit';
import type { ExtractedTextItem } from '../../types/office';
import { decodeImageDataUrl } from './officeImageHelpers';

export type RealPdfFontFamily = 'Times New Roman' | 'Arial';

export interface EditablePdfTextSpan {
  str: string;
  x: number;
  y: number;
  width: number;
  height: number;
}

export interface EditablePdfTextBlock {
  id: string;
  pageNumber: number; // 1-based
  originalText: string;
  x: number; // PDF points from left
  y: number; // PDF baseline Y from bottom
  width: number; // PDF points
  height: number; // PDF points
  pageWidth: number;
  pageHeight: number;
  fontName?: string;
  fontFamily: RealPdfFontFamily;
  fontSizePt: number;
  bold: boolean;
  italic: boolean;
  textColorHex: string;
  bgColorHex: string;
  spans: EditablePdfTextSpan[];
}

export interface PdfRealTextEdit {
  blockId: string;
  pageNumber: number;
  originalText: string;
  /** Empty string deletes the original text block from the PDF content stream */
  newText: string;
  x: number;
  y: number;
  width: number;
  height: number;
  fontFamily: RealPdfFontFamily;
  fontSizePt: number;
  bold: boolean;
  italic: boolean;
  colorHex: string;
  bgColorHex: string;
  spans: EditablePdfTextSpan[];
}

export interface PdfFreeTextInsertion {
  id: string;
  pageNumber: number;
  xRatio: number; // 0..1 left
  yRatio: number; // 0..1 top-down
  text: string;
  fontFamily: RealPdfFontFamily;
  fontSizePt: number;
  bold: boolean;
  italic: boolean;
  colorHex: string;
}

export interface PdfImageInsertion {
  id: string;
  pageNumber: number; // 1-based
  name: string;
  /** Normalized data:image/png;base64,... or data:image/jpeg;base64,... */
  dataUrl: string;
  xRatio: number; // 0..1 from left
  yRatio: number; // 0..1 from top
  widthRatio: number; // 0..1 of page width
  heightRatio: number; // 0..1 of page height
  opacity?: number; // 0..1 (default 1)
}

export type PdfLineOrientation = 'horizontal' | 'vertical';
export type PdfLineStyle = 'solid' | 'dashed' | 'double';

export interface PdfLineInsertion {
  id: string;
  pageNumber: number; // 1-based
  orientation: PdfLineOrientation;
  style: PdfLineStyle;
  xRatio: number; // 0..1 from left
  yRatio: number; // 0..1 from top
  /** Length as fraction of page width (horizontal) or page height (vertical) */
  lengthRatio: number;
  thicknessPt: number; // 0.5..8 pt
  colorHex: string;
}

export interface ApplyRealPdfEditsResult {
  bytes: Uint8Array;
  streamRemovedCount: number;
  fallbackPatchedCount: number;
  editedCount: number;
  deletedCount: number;
  insertedCount: number;
  insertedImagesCount: number;
  insertedLinesCount: number;
}

export type PdfUnicodeFontVariant =
  | 'serif-regular'
  | 'serif-bold'
  | 'serif-italic'
  | 'serif-bolditalic'
  | 'sans-regular'
  | 'sans-bold'
  | 'sans-italic'
  | 'sans-bolditalic';

export const FONT_VARIANT_PUBLIC_PATHS: Record<PdfUnicodeFontVariant, string> = {
  'serif-regular': '/fonts/DejaVuSerif.ttf',
  'serif-bold': '/fonts/DejaVuSerif-Bold.ttf',
  'serif-italic': '/fonts/DejaVuSerif.ttf',
  'serif-bolditalic': '/fonts/DejaVuSerif-Bold.ttf',
  'sans-regular': '/fonts/DejaVuSans.ttf',
  'sans-bold': '/fonts/DejaVuSans-Bold.ttf',
  'sans-italic': '/fonts/DejaVuSans.ttf',
  'sans-bolditalic': '/fonts/DejaVuSans-Bold.ttf',
};

export function resolveUnicodeFontVariant(
  family: RealPdfFontFamily,
  bold: boolean,
  italic: boolean
): PdfUnicodeFontVariant {
  const prefix = family === 'Times New Roman' ? 'serif' : 'sans';
  if (bold && italic) return `${prefix}-bolditalic`;
  if (bold) return `${prefix}-bold`;
  if (italic) return `${prefix}-italic`;
  return `${prefix}-regular`;
}

export function mapDetectedFamilyToRealPdfFont(family?: string): RealPdfFontFamily {
  const f = (family ?? '').toLowerCase();
  if (
    f.includes('arial') ||
    f.includes('helvetica') ||
    f.includes('sans') ||
    f.includes('calibri') ||
    f.includes('tahoma') ||
    f.includes('verdana') ||
    f.includes('roboto') ||
    f.includes('inter') ||
    f.includes('vietnam')
  ) {
    return 'Arial';
  }
  return 'Times New Roman';
}

export function hexToRgbNormalized(hex: string): { r: number; g: number; b: number } {
  const clean = hex.replace(/^#/, '').trim();
  const full =
    clean.length === 3
      ? clean
          .split('')
          .map((c) => c + c)
          .join('')
      : clean;
  if (!/^[0-9a-fA-F]{6}$/.test(full)) {
    return { r: 0, g: 0, b: 0 };
  }
  return {
    r: Number.parseInt(full.slice(0, 2), 16) / 255,
    g: Number.parseInt(full.slice(2, 4), 16) / 255,
    b: Number.parseInt(full.slice(4, 6), 16) / 255,
  };
}

/**
 * Groups raw pdf.js extracted text items into natural clickable editable blocks:
 * - Merges kerning-split fragments on the same baseline & style into one smooth phrase/line.
 * - Splits distinct table columns/cells when horizontal gap exceeds column threshold.
 */
export function buildEditableTextBlocks(
  items: ExtractedTextItem[],
  pageNumber: number,
  pageWidth: number,
  pageHeight: number
): EditablePdfTextBlock[] {
  const cleaned = items
    .filter((item) => item.str && item.str.trim().length > 0)
    .map((item) => {
      const size = Math.max(6, Math.min(72, item.fontSizePt ?? item.height ?? 12));
      const width = Math.max(
        2,
        item.width > 0 ? item.width : item.str.length * size * 0.52
      );
      return {
        ...item,
        size,
        width,
        height: Math.max(size, item.height || size),
      };
    });

  if (cleaned.length === 0) return [];

  // Sort top-to-bottom (descending PDF Y), then left-to-right (ascending PDF X)
  cleaned.sort((a, b) => {
    const tol = Math.max(2.5, Math.min(a.size, b.size) * 0.3);
    if (Math.abs(b.y - a.y) > tol) return b.y - a.y;
    return a.x - b.x;
  });

  // Group into baseline rows first
  const rows: Array<{ y: number; size: number; items: typeof cleaned }> = [];
  for (const item of cleaned) {
    const row = rows.find(
      (r) => Math.abs(r.y - item.y) <= Math.max(2.5, Math.min(r.size, item.size) * 0.3)
    );
    if (row) {
      row.items.push(item);
    } else {
      rows.push({ y: item.y, size: item.size, items: [item] });
    }
  }

  const blocks: EditablePdfTextBlock[] = [];
  let blockIdx = 0;

  for (const row of rows) {
    row.items.sort((a, b) => a.x - b.x);
    let currentGroup: typeof cleaned = [];

    const flushGroup = () => {
      if (currentGroup.length === 0) return;
      const first = currentGroup[0];
      let text = '';
      let minX = first.x;
      let maxRight = first.x + first.width;
      let ySum = 0;
      let sizeSum = 0;
      let boldChars = 0;
      let italicChars = 0;
      let totalChars = 0;

      for (let i = 0; i < currentGroup.length; i++) {
        const cur = currentGroup[i];
        const prev = i > 0 ? currentGroup[i - 1] : null;
        if (prev) {
          const gap = cur.x - (prev.x + prev.width);
          const spaceThreshold = Math.max(1.4, cur.size * 0.16);
          if (
            gap > spaceThreshold &&
            !text.endsWith(' ') &&
            !cur.str.startsWith(' ')
          ) {
            text += ' ';
          }
        }
        text += cur.str;
        minX = Math.min(minX, cur.x);
        maxRight = Math.max(maxRight, cur.x + cur.width);
        const weight = Math.max(1, cur.str.trim().length);
        ySum += cur.y * weight;
        sizeSum += cur.size * weight;
        if (cur.bold) boldChars += weight;
        if (cur.italic) italicChars += weight;
        totalChars += weight;
      }

      const trimmed = text.replace(/\s+/g, ' ').trim();
      if (!trimmed) {
        currentGroup = [];
        return;
      }

      const avgSize = Math.round((sizeSum / Math.max(1, totalChars)) * 2) / 2;
      const avgY = ySum / Math.max(1, totalChars);

      blocks.push({
        id: `p${pageNumber}-b${blockIdx++}`,
        pageNumber,
        originalText: trimmed,
        x: minX,
        y: avgY,
        width: Math.max(8, maxRight - minX),
        height: Math.max(avgSize, first.height),
        pageWidth,
        pageHeight,
        fontName: first.fontName,
        fontFamily: mapDetectedFamilyToRealPdfFont(first.fontFamily ?? first.fontName),
        fontSizePt: avgSize,
        bold: boldChars > totalChars * 0.45,
        italic: italicChars > totalChars * 0.45,
        textColorHex: '#152B30',
        bgColorHex: '#FFFFFF',
        spans: currentGroup.map((it) => ({
          str: it.str,
          x: it.x,
          y: it.y,
          width: it.width,
          height: it.height,
        })),
      });

      currentGroup = [];
    };

    for (const item of row.items) {
      if (currentGroup.length === 0) {
        currentGroup.push(item);
        continue;
      }
      const prev = currentGroup[currentGroup.length - 1];
      const gap = item.x - (prev.x + prev.width);
      const columnSplitGap = Math.max(12, Math.min(prev.size, item.size) * 1.15);
      const styleChanged =
        Math.abs(item.size - prev.size) > 1.8 ||
        Boolean(item.bold) !== Boolean(prev.bold) ||
        Boolean(item.italic) !== Boolean(prev.italic);

      if (gap > columnSplitGap || styleChanged) {
        flushGroup();
      }
      currentGroup.push(item);
    }
    flushGroup();
  }

  return blocks;
}

/* ============================================================================
 * Pure PDF Content Stream Tokenizer & Surgical Text Operator Removal
 * ============================================================================ */

type PdfTokenKind =
  | 'string'
  | 'hex'
  | 'array'
  | 'dict'
  | 'name'
  | 'number'
  | 'operator';

interface PdfToken {
  kind: PdfTokenKind;
  raw: string;
  start: number;
  end: number;
}

type Matrix6 = [number, number, number, number, number, number];

function multiplyMatrix(m1: Matrix6, m2: Matrix6): Matrix6 {
  // PDF row-vector convention: p' = p * m1 * m2
  return [
    m1[0] * m2[0] + m1[1] * m2[2],
    m1[0] * m2[1] + m1[1] * m2[3],
    m1[2] * m2[0] + m1[3] * m2[2],
    m1[2] * m2[1] + m1[3] * m2[3],
    m1[4] * m2[0] + m1[5] * m2[2] + m2[4],
    m1[4] * m2[1] + m1[5] * m2[3] + m2[5],
  ];
}

function transformPoint(x: number, y: number, m: Matrix6): { x: number; y: number } {
  return {
    x: x * m[0] + y * m[2] + m[4],
    y: x * m[1] + y * m[3] + m[5],
  };
}

function isPdfWhitespace(ch: number): boolean {
  return ch === 0 || ch === 9 || ch === 10 || ch === 12 || ch === 13 || ch === 32;
}

function isPdfDelimiter(ch: number): boolean {
  return (
    ch === 40 || // (
    ch === 41 || // )
    ch === 60 || // <
    ch === 62 || // >
    ch === 91 || // [
    ch === 93 || // ]
    ch === 123 || // {
    ch === 125 || // }
    ch === 47 || // /
    ch === 37 // %
  );
}

function bytesToLatin1(bytes: Uint8Array): string {
  const chunks: string[] = [];
  const step = 0x8000;
  for (let i = 0; i < bytes.length; i += step) {
    const slice = bytes.subarray(i, Math.min(bytes.length, i + step));
    chunks.push(String.fromCharCode(...slice));
  }
  return chunks.join('');
}

function latin1ToBytes(str: string): Uint8Array {
  const out = new Uint8Array(str.length);
  for (let i = 0; i < str.length; i++) {
    out[i] = str.charCodeAt(i) & 0xff;
  }
  return out;
}

function readBalancedLiteralString(src: string, start: number): number {
  let i = start + 1;
  let depth = 1;
  while (i < src.length && depth > 0) {
    const ch = src.charCodeAt(i);
    if (ch === 92) {
      // backslash escape
      i += 2;
      continue;
    }
    if (ch === 40) depth++;
    else if (ch === 41) depth--;
    i++;
  }
  return i;
}

function readBalancedArray(src: string, start: number): number {
  let i = start + 1;
  let depth = 1;
  while (i < src.length && depth > 0) {
    const ch = src.charCodeAt(i);
    if (ch === 40) {
      i = readBalancedLiteralString(src, i);
      continue;
    }
    if (ch === 37) {
      while (i < src.length && src.charCodeAt(i) !== 10 && src.charCodeAt(i) !== 13) i++;
      continue;
    }
    if (ch === 91) depth++;
    else if (ch === 93) depth--;
    i++;
  }
  return i;
}

function readBalancedDict(src: string, start: number): number {
  let i = start + 2;
  let depth = 1;
  while (i < src.length && depth > 0) {
    const ch = src.charCodeAt(i);
    if (ch === 40) {
      i = readBalancedLiteralString(src, i);
      continue;
    }
    if (ch === 60 && src.charCodeAt(i + 1) === 60) {
      depth++;
      i += 2;
      continue;
    }
    if (ch === 62 && src.charCodeAt(i + 1) === 62) {
      depth--;
      i += 2;
      continue;
    }
    i++;
  }
  return i;
}

export function tokenizePdfContentStream(src: string): PdfToken[] {
  const tokens: PdfToken[] = [];
  let i = 0;
  const n = src.length;

  while (i < n) {
    const ch = src.charCodeAt(i);

    if (isPdfWhitespace(ch)) {
      i++;
      continue;
    }

    // Comment
    if (ch === 37) {
      while (i < n && src.charCodeAt(i) !== 10 && src.charCodeAt(i) !== 13) i++;
      continue;
    }

    // Literal string (...)
    if (ch === 40) {
      const end = readBalancedLiteralString(src, i);
      tokens.push({ kind: 'string', raw: src.slice(i, end), start: i, end });
      i = end;
      continue;
    }

    // Dict <<...>> or Hex string <...>
    if (ch === 60) {
      if (src.charCodeAt(i + 1) === 60) {
        const end = readBalancedDict(src, i);
        tokens.push({ kind: 'dict', raw: src.slice(i, end), start: i, end });
        i = end;
      } else {
        let end = i + 1;
        while (end < n && src.charCodeAt(end) !== 62) end++;
        if (end < n) end++;
        tokens.push({ kind: 'hex', raw: src.slice(i, end), start: i, end });
        i = end;
      }
      continue;
    }

    // Array [...]
    if (ch === 91) {
      const end = readBalancedArray(src, i);
      tokens.push({ kind: 'array', raw: src.slice(i, end), start: i, end });
      i = end;
      continue;
    }

    // Name /Foo
    if (ch === 47) {
      let end = i + 1;
      while (
        end < n &&
        !isPdfWhitespace(src.charCodeAt(end)) &&
        !isPdfDelimiter(src.charCodeAt(end))
      ) {
        end++;
      }
      tokens.push({ kind: 'name', raw: src.slice(i, end), start: i, end });
      i = end;
      continue;
    }

    // Number or operator word
    let end = i;
    while (
      end < n &&
      !isPdfWhitespace(src.charCodeAt(end)) &&
      !isPdfDelimiter(src.charCodeAt(end))
    ) {
      end++;
    }
    if (end === i) {
      // Unexpected single delimiter
      i++;
      continue;
    }
    const raw = src.slice(i, end);
    const isNum = /^[+-]?(?:\d+\.?\d*|\.\d+)$/.test(raw);
    tokens.push({
      kind: isNum ? 'number' : 'operator',
      raw,
      start: i,
      end,
    });
    i = end;
  }

  return tokens;
}

function decodePdfLiteralStringText(raw: string): string {
  if (!raw.startsWith('(') || !raw.endsWith(')')) return '';
  const inner = raw.slice(1, -1);
  let out = '';
  for (let i = 0; i < inner.length; i++) {
    const c = inner[i];
    if (c === '\\' && i + 1 < inner.length) {
      const next = inner[i + 1];
      if (next === 'n') {
        out += '\n';
        i++;
      } else if (next === 'r') {
        out += '\r';
        i++;
      } else if (next === 't') {
        out += '\t';
        i++;
      } else if (/[0-7]/.test(next)) {
        const oct = inner.slice(i + 1, i + 4).match(/^[0-7]{1,3}/)?.[0] ?? next;
        out += String.fromCharCode(Number.parseInt(oct, 8));
        i += oct.length;
      } else {
        out += next;
        i++;
      }
    } else {
      out += c;
    }
  }
  return out;
}

function decodePdfHexStringText(raw: string): string {
  if (!raw.startsWith('<') || !raw.endsWith('>')) return '';
  const hex = raw.slice(1, -1).replace(/\s+/g, '');
  if (hex.length < 2) return '';
  const bytes: number[] = [];
  for (let i = 0; i < hex.length; i += 2) {
    const pair = hex.slice(i, i + 2).padEnd(2, '0');
    const val = Number.parseInt(pair, 16);
    if (Number.isFinite(val)) bytes.push(val);
  }
  // Check UTF-16BE BOM or 2-byte big-endian ASCII pattern (00 xx)
  if (bytes.length >= 2 && bytes[0] === 0xfe && bytes[1] === 0xff) {
    let out = '';
    for (let i = 2; i + 1 < bytes.length; i += 2) {
      out += String.fromCharCode((bytes[i] << 8) | bytes[i + 1]);
    }
    return out;
  }
  const looksUtf16Ascii =
    bytes.length >= 4 &&
    bytes.length % 2 === 0 &&
    bytes.filter((b, idx) => idx % 2 === 0 && b === 0).length >= bytes.length / 4;
  if (looksUtf16Ascii) {
    let out = '';
    for (let i = 0; i + 1 < bytes.length; i += 2) {
      out += String.fromCharCode((bytes[i] << 8) | bytes[i + 1]);
    }
    return out;
  }
  return bytes.map((b) => String.fromCharCode(b)).join('');
}

function extractReadableTextFromOperand(token: PdfToken): string {
  if (token.kind === 'string') return decodePdfLiteralStringText(token.raw);
  if (token.kind === 'hex') return decodePdfHexStringText(token.raw);
  if (token.kind === 'array') {
    const innerTokens = tokenizePdfContentStream(token.raw.slice(1, -1));
    let out = '';
    for (const t of innerTokens) {
      if (t.kind === 'string') out += decodePdfLiteralStringText(t.raw);
      else if (t.kind === 'hex') out += decodePdfHexStringText(t.raw);
      else if (t.kind === 'number' && Number(t.raw) < -180) out += ' ';
    }
    return out;
  }
  return '';
}

function normalizeForLooseCompare(s: string): string {
  return s
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[^a-zA-Z0-9]/g, '')
    .toLowerCase();
}

export interface StreamSurgicalRemovalResult {
  modifiedStream: string;
  matchedBlockIds: Set<string>;
}

/**
 * Parses a single PDF content stream, tracks exact CTM & Text Matrix coordinates for every
 * Tj / TJ / ' / " text-showing operator, and surgically neutralizes ONLY the operators whose
 * position (and readable text when available) matches an edited/deleted text block.
 * Non-text graphics (banners, backgrounds, borders, logos) remain 100% untouched.
 */
export function removeMatchedTextFromContentStream(
  streamLatin1: string,
  targets: PdfRealTextEdit[],
  initialCtm: Matrix6 = [1, 0, 0, 1, 0, 0]
): StreamSurgicalRemovalResult {
  const matchedBlockIds = new Set<string>();
  if (targets.length === 0) {
    return { modifiedStream: streamLatin1, matchedBlockIds };
  }

  const tokens = tokenizePdfContentStream(streamLatin1);
  const replacements: Array<{ start: number; end: number; replacement: string }> = [];

  let ctm: Matrix6 = [...initialCtm];
  const ctmStack: Matrix6[] = [];
  let inText = false;
  let tm: Matrix6 = [1, 0, 0, 1, 0, 0];
  let tlm: Matrix6 = [1, 0, 0, 1, 0, 0];
  let leading = 0;

  const operandStack: PdfToken[] = [];

  const matchesAnyTarget = (
    pageX: number,
    pageY: number,
    opText: string
  ): PdfRealTextEdit | null => {
    const normOp = normalizeForLooseCompare(opText);

    for (const target of targets) {
      const yTol = Math.max(4.5, target.height * 0.55);
      const xPad = Math.max(4.5, target.height * 0.55);

      // Check block bounding box OR any constituent raw span coordinate
      const yInRange =
        Math.abs(pageY - target.y) <= yTol ||
        target.spans.some((sp) => Math.abs(pageY - sp.y) <= yTol);
      if (!yInRange) continue;

      const xInRange =
        (pageX >= target.x - xPad && pageX <= target.x + target.width + xPad) ||
        target.spans.some(
          (sp) => pageX >= sp.x - xPad && pageX <= sp.x + sp.width + xPad
        );
      if (!xInRange) continue;

      // If the stream text is readable ASCII/Latin1, guard against accidentally hitting an adjacent column
      if (normOp.length >= 2) {
        const normTarget = normalizeForLooseCompare(target.originalText);
        if (normTarget.length >= 2) {
          const overlaps =
            normTarget.includes(normOp) ||
            normOp.includes(normTarget) ||
            target.spans.some((sp) => {
              const ns = normalizeForLooseCompare(sp.str);
              return ns.length > 0 && (ns.includes(normOp) || normOp.includes(ns));
            });
          // Only reject on text mismatch if operator text is clearly printable Latin text (not CID glyph IDs)
          const isPrintableAscii = /^[\x20-\x7e]+$/.test(opText.trim());
          if (isPrintableAscii && !overlaps) {
            continue;
          }
        }
      }

      return target;
    }

    return null;
  };

  for (const tok of tokens) {
    if (tok.kind !== 'operator') {
      operandStack.push(tok);
      continue;
    }

    const op = tok.raw;

    if (op === 'q') {
      ctmStack.push([...ctm]);
      operandStack.length = 0;
      continue;
    }

    if (op === 'Q') {
      if (ctmStack.length > 0) {
        ctm = ctmStack.pop()!;
      }
      operandStack.length = 0;
      continue;
    }

    if (op === 'cm' && operandStack.length >= 6) {
      const nums = operandStack.slice(-6).map((t) => Number(t.raw));
      if (nums.every((v) => Number.isFinite(v))) {
        ctm = multiplyMatrix(nums as Matrix6, ctm);
      }
      operandStack.length = 0;
      continue;
    }

    if (op === 'BT') {
      inText = true;
      tm = [1, 0, 0, 1, 0, 0];
      tlm = [1, 0, 0, 1, 0, 0];
      operandStack.length = 0;
      continue;
    }

    if (op === 'ET') {
      inText = false;
      operandStack.length = 0;
      continue;
    }

    if (inText) {
      if (op === 'Tm' && operandStack.length >= 6) {
        const nums = operandStack.slice(-6).map((t) => Number(t.raw));
        if (nums.every((v) => Number.isFinite(v))) {
          tm = nums as Matrix6;
          tlm = [...tm];
        }
      } else if ((op === 'Td' || op === 'TD') && operandStack.length >= 2) {
        const tx = Number(operandStack[operandStack.length - 2].raw);
        const ty = Number(operandStack[operandStack.length - 1].raw);
        if (Number.isFinite(tx) && Number.isFinite(ty)) {
          if (op === 'TD') leading = -ty;
          tlm = multiplyMatrix([1, 0, 0, 1, tx, ty], tlm);
          tm = [...tlm];
        }
      } else if (op === 'TL' && operandStack.length >= 1) {
        const tl = Number(operandStack[operandStack.length - 1].raw);
        if (Number.isFinite(tl)) leading = tl;
      } else if (op === 'T*') {
        tlm = multiplyMatrix([1, 0, 0, 1, 0, -leading], tlm);
        tm = [...tlm];
      } else if (op === 'Tj' || op === 'TJ' || op === "'" || op === '"') {
        if (op === "'" || op === '"') {
          tlm = multiplyMatrix([1, 0, 0, 1, 0, -leading], tlm);
          tm = [...tlm];
        }
        const textOperand = operandStack[operandStack.length - 1];
        if (textOperand) {
          const pagePos = transformPoint(0, 0, multiplyMatrix(tm, ctm));
          const readable = extractReadableTextFromOperand(textOperand);
          const matched = matchesAnyTarget(pagePos.x, pagePos.y, readable);
          if (matched) {
            matchedBlockIds.add(matched.blockId);
            if (op === "'" && operandStack.length >= 1) {
              // Preserve the line advance of `'` without drawing text
              replacements.push({
                start: textOperand.start,
                end: tok.end,
                replacement: 'T*',
              });
            } else if (op === '"' && operandStack.length >= 3) {
              const firstArg = operandStack[operandStack.length - 3];
              replacements.push({
                start: firstArg.start,
                end: tok.end,
                replacement: 'T*',
              });
            } else {
              // Neutralize `(...) Tj` or `[...] TJ` cleanly
              replacements.push({
                start: textOperand.start,
                end: tok.end,
                replacement: '() Tj',
              });
            }
          }
        }
      }
    }

    operandStack.length = 0;
  }

  if (replacements.length === 0) {
    return { modifiedStream: streamLatin1, matchedBlockIds };
  }

  // Apply replacements from end to start so byte offsets remain exact
  replacements.sort((a, b) => b.start - a.start);
  let modified = streamLatin1;
  for (const r of replacements) {
    modified = modified.slice(0, r.start) + r.replacement + modified.slice(r.end);
  }

  return { modifiedStream: modified, matchedBlockIds };
}

function decodePdfStreamToLatin1(stream: PDFRawStream): string {
  const decoded = decodePDFRawStream(stream).decode();
  return bytesToLatin1(decoded);
}

function surgicallyEditPageContentStreams(
  pdfDoc: PDFDocument,
  pageIndexZeroBased: number,
  targets: PdfRealTextEdit[]
): Set<string> {
  const matchedIds = new Set<string>();
  if (targets.length === 0) return matchedIds;

  const page = pdfDoc.getPages()[pageIndexZeroBased];
  if (!page) return matchedIds;

  const contentsObj = page.node.get(PDFName.of('Contents'));
  if (!contentsObj) return matchedIds;

  const processStreamRefOrObj = (obj: unknown): PDFRef | null => {
    const resolved = obj instanceof PDFRef ? pdfDoc.context.lookup(obj) : obj;
    if (!(resolved instanceof PDFRawStream)) return null;
    try {
      const latin1 = decodePdfStreamToLatin1(resolved);
      const res = removeMatchedTextFromContentStream(latin1, targets);
      if (res.matchedBlockIds.size === 0) return null;
      for (const id of res.matchedBlockIds) matchedIds.add(id);
      const newStream = pdfDoc.context.flateStream(latin1ToBytes(res.modifiedStream));
      const newRef = pdfDoc.context.register(newStream);
      return newRef;
    } catch {
      return null;
    }
  };

  if (contentsObj instanceof PDFRef) {
    const resolved = pdfDoc.context.lookup(contentsObj);
    if (resolved instanceof PDFRawStream) {
      const newRef = processStreamRefOrObj(resolved);
      if (newRef) {
        page.node.set(PDFName.of('Contents'), newRef);
      }
    } else if (resolved instanceof PDFArray) {
      for (let i = 0; i < resolved.size(); i++) {
        const item = resolved.get(i);
        const newRef = processStreamRefOrObj(item);
        if (newRef) {
          resolved.set(i, newRef);
        }
      }
    }
  } else if (contentsObj instanceof PDFArray) {
    for (let i = 0; i < contentsObj.size(); i++) {
      const item = contentsObj.get(i);
      const newRef = processStreamRefOrObj(item);
      if (newRef) {
        contentsObj.set(i, newRef);
      }
    }
  } else if (contentsObj instanceof PDFRawStream) {
    const newRef = processStreamRefOrObj(contentsObj);
    if (newRef) {
      page.node.set(PDFName.of('Contents'), newRef);
    }
  }

  // If some targets were inside Form XObjects, attempt surgical removal inside /Resources /XObject /Form
  const remaining = targets.filter((t) => !matchedIds.has(t.blockId));
  if (remaining.length > 0) {
    const resources = page.node.lookupMaybe(PDFName.of('Resources'), PDFDict);
    const xObjects = resources?.lookupMaybe(PDFName.of('XObject'), PDFDict);
    if (xObjects) {
      for (const [key, val] of xObjects.entries()) {
        const resolved = val instanceof PDFRef ? pdfDoc.context.lookup(val) : val;
        if (!(resolved instanceof PDFRawStream)) continue;
        const subtype = resolved.dict.get(PDFName.of('Subtype'));
        if (subtype !== PDFName.of('Form')) continue;
        try {
          const latin1 = decodePdfStreamToLatin1(resolved);
          const res = removeMatchedTextFromContentStream(latin1, remaining);
          if (res.matchedBlockIds.size > 0) {
            for (const id of res.matchedBlockIds) matchedIds.add(id);
            const newDict = resolved.dict.clone(pdfDoc.context);
            newDict.delete(PDFName.of('Length'));
            newDict.delete(PDFName.of('Filter'));
            newDict.delete(PDFName.of('DecodeParms'));
            const literalDict: Record<string, PDFObject> = {};
            for (const [dk, dv] of newDict.entries()) {
              literalDict[dk.decodeText()] = dv;
            }
            const newStream = pdfDoc.context.flateStream(
              latin1ToBytes(res.modifiedStream),
              literalDict
            );
            const newRef = pdfDoc.context.register(newStream);
            xObjects.set(key, newRef);
          }
        } catch {
          // Skip non-standard Form XObjects gracefully
        }
      }
    }
  }

  return matchedIds;
}

const browserFontByteCache = new Map<PdfUnicodeFontVariant, Uint8Array>();

export type FontByteLoader = (variant: PdfUnicodeFontVariant) => Promise<Uint8Array | null>;

export async function defaultBrowserFontLoader(
  variant: PdfUnicodeFontVariant
): Promise<Uint8Array | null> {
  const cached = browserFontByteCache.get(variant);
  if (cached) return cached;
  if (typeof fetch === 'undefined') return null;
  try {
    const resp = await fetch(FONT_VARIANT_PUBLIC_PATHS[variant]);
    if (!resp.ok) return null;
    const buf = await resp.arrayBuffer();
    const bytes = new Uint8Array(buf);
    browserFontByteCache.set(variant, bytes);
    return bytes;
  } catch {
    return null;
  }
}

/**
 * Applies REAL vector PDF text edits:
 * 1. Surgically removes the original PDF text operators from the page content stream(s)
 *    so old text is genuinely gone (no ghost text, no ugly whiteout boxes over colored banners).
 * 2. Embeds subsetted TrueType Unicode fonts (Liberation Serif / Liberation Sans) via @pdf-lib/fontkit
 *    and writes crisp, selectable, searchable Vietnamese vector text at the exact original coordinates.
 * 3. Only if an exotic PDF stream could not be matched, applies a tight background-color-matched patch.
 */
export async function applyRealPdfTextEdits(
  sourceBytes: Uint8Array,
  edits: PdfRealTextEdit[],
  insertions: PdfFreeTextInsertion[] = [],
  fontLoader: FontByteLoader = defaultBrowserFontLoader,
  imageInsertions: PdfImageInsertion[] = [],
  lineInsertions: PdfLineInsertion[] = []
): Promise<ApplyRealPdfEditsResult> {
  const pdfDoc = await PDFDocument.load(sourceBytes);
  pdfDoc.registerFontkit(fontkit);

  const pages = pdfDoc.getPages();
  const embeddedFonts = new Map<PdfUnicodeFontVariant, PDFFont>();

  const getFont = async (
    family: RealPdfFontFamily,
    bold: boolean,
    italic: boolean
  ): Promise<PDFFont> => {
    const variant = resolveUnicodeFontVariant(family, bold, italic);
    const existing = embeddedFonts.get(variant);
    if (existing) return existing;

    const ttfBytes = await fontLoader(variant);
    if (ttfBytes && ttfBytes.length > 0) {
      const font = await pdfDoc.embedFont(ttfBytes, { subset: true });
      embeddedFonts.set(variant, font);
      return font;
    }

    // Fallback to StandardFonts only if TTF fetch failed (e.g. offline without cached font)
    const fallbackName =
      family === 'Times New Roman'
        ? bold && italic
          ? StandardFonts.TimesRomanBoldItalic
          : bold
            ? StandardFonts.TimesRomanBold
            : italic
              ? StandardFonts.TimesRomanItalic
              : StandardFonts.TimesRoman
        : bold && italic
          ? StandardFonts.HelveticaBoldOblique
          : bold
            ? StandardFonts.HelveticaBold
            : italic
              ? StandardFonts.HelveticaOblique
              : StandardFonts.Helvetica;
    const fallback = await pdfDoc.embedFont(fallbackName);
    embeddedFonts.set(variant, fallback);
    return fallback;
  };

  // Group edits by 1-based page number
  const editsByPage = new Map<number, PdfRealTextEdit[]>();
  for (const edit of edits) {
    const list = editsByPage.get(edit.pageNumber) ?? [];
    list.push(edit);
    editsByPage.set(edit.pageNumber, list);
  }

  let streamRemovedCount = 0;
  let fallbackPatchedCount = 0;
  let editedCount = 0;
  let deletedCount = 0;

  for (const [pageNumber, pageEdits] of editsByPage.entries()) {
    const pageIdx = pageNumber - 1;
    const page = pages[pageIdx];
    if (!page) continue;

    // 1. Surgical removal of old text operators from the real PDF content stream
    const matchedIds = surgicallyEditPageContentStreams(pdfDoc, pageIdx, pageEdits);

    // 2. Draw real selectable Unicode vector text in place
    for (const edit of pageEdits) {
      const removedInStream = matchedIds.has(edit.blockId);
      if (removedInStream) {
        streamRemovedCount++;
      } else {
        fallbackPatchedCount++;
        // Tight color-matched patch ONLY when stream removal couldn't match an exotic encoding
        const bg = hexToRgbNormalized(edit.bgColorHex || '#FFFFFF');
        page.drawRectangle({
          x: Math.max(0, edit.x - 1.5),
          y: Math.max(0, edit.y - edit.fontSizePt * 0.28),
          width: edit.width + 3,
          height: edit.fontSizePt * 1.28,
          color: rgb(bg.r, bg.g, bg.b),
        });
      }

      const trimmedNew = edit.newText.trim();
      if (!trimmedNew) {
        deletedCount++;
        continue;
      }

      editedCount++;
      const font = await getFont(edit.fontFamily, edit.bold, edit.italic);
      const fg = hexToRgbNormalized(edit.colorHex || '#000000');
      const lines = edit.newText.split('\n');
      const lineHeight = edit.fontSizePt * 1.25;

      lines.forEach((line, idx) => {
        if (!line) return;
        page.drawText(line, {
          x: edit.x,
          y: edit.y - idx * lineHeight,
          size: edit.fontSizePt,
          font,
          color: rgb(fg.r, fg.g, fg.b),
        });
      });
    }
  }

  // 3. Optional free-placed real vector text insertions (e.g., adding new note on blank margin / scan)
  let insertedCount = 0;
  for (const ins of insertions) {
    const page = pages[ins.pageNumber - 1];
    if (!page || !ins.text.trim()) continue;
    const { width, height } = page.getSize();
    const font = await getFont(ins.fontFamily, ins.bold, ins.italic);
    const fg = hexToRgbNormalized(ins.colorHex || '#000000');
    const x = Math.max(8, Math.min(width - 24, ins.xRatio * width));
    const yBaseline = Math.max(
      ins.fontSizePt,
      height - ins.yRatio * height - ins.fontSizePt * 0.85
    );
    const lines = ins.text.split('\n');
    const lineHeight = ins.fontSizePt * 1.28;

    lines.forEach((line, idx) => {
      if (!line) return;
      page.drawText(line, {
        x,
        y: yBaseline - idx * lineHeight,
        size: ins.fontSizePt,
        font,
        color: rgb(fg.r, fg.g, fg.b),
      });
    });
    insertedCount++;
  }

  // 4. Real embedded raster image insertions (PNG / JPEG drawn into PDF page XObjects)
  let insertedImagesCount = 0;
  for (const imgIns of imageInsertions) {
    const page = pages[imgIns.pageNumber - 1];
    if (!page) continue;
    const decoded = decodeImageDataUrl(imgIns.dataUrl);
    if (!decoded) continue;

    const embeddedImage =
      decoded.mime === 'image/jpeg'
        ? await pdfDoc.embedJpg(decoded.bytes)
        : await pdfDoc.embedPng(decoded.bytes);

    const { width: pageW, height: pageH } = page.getSize();
    const drawW = Math.max(8, Math.min(pageW, imgIns.widthRatio * pageW));
    const drawH = Math.max(8, Math.min(pageH, imgIns.heightRatio * pageH));
    const drawX = Math.max(0, Math.min(pageW - drawW, imgIns.xRatio * pageW));
    const drawY = Math.max(0, Math.min(pageH - drawH, pageH - (imgIns.yRatio * pageH + drawH)));
    const opacity =
      typeof imgIns.opacity === 'number'
        ? Math.max(0.05, Math.min(1, imgIns.opacity))
        : 1;

    page.drawImage(embeddedImage, {
      x: drawX,
      y: drawY,
      width: drawW,
      height: drawH,
      opacity,
    });
    insertedImagesCount++;
  }

  // 5. Real vector line insertions (horizontal & vertical: solid, dashed, double)
  let insertedLinesCount = 0;
  for (const lineIns of lineInsertions) {
    const page = pages[lineIns.pageNumber - 1];
    if (!page) continue;
    const { width: pageW, height: pageH } = page.getSize();
    const thickness = Math.max(0.5, Math.min(10, lineIns.thicknessPt || 1.5));
    const fg = hexToRgbNormalized(lineIns.colorHex || '#152B30');
    const color = rgb(fg.r, fg.g, fg.b);
    const dashArray = lineIns.style === 'dashed' ? [Math.max(4, thickness * 3), Math.max(3, thickness * 2)] : undefined;

    if (lineIns.orientation === 'horizontal') {
      const len = Math.max(12, Math.min(pageW, lineIns.lengthRatio * pageW));
      const x1 = Math.max(0, Math.min(pageW - len, lineIns.xRatio * pageW));
      const x2 = x1 + len;
      const y = Math.max(thickness, Math.min(pageH - thickness, pageH - lineIns.yRatio * pageH));
      if (lineIns.style === 'double') {
        const gap = Math.max(2.2, thickness * 1.4);
        const halfThick = Math.max(0.6, thickness * 0.65);
        page.drawLine({ start: { x: x1, y: y + gap / 2 }, end: { x: x2, y: y + gap / 2 }, thickness: halfThick, color });
        page.drawLine({ start: { x: x1, y: y - gap / 2 }, end: { x: x2, y: y - gap / 2 }, thickness: halfThick, color });
      } else {
        page.drawLine({ start: { x: x1, y }, end: { x: x2, y }, thickness, color, dashArray });
      }
    } else {
      const len = Math.max(12, Math.min(pageH, lineIns.lengthRatio * pageH));
      const x = Math.max(thickness, Math.min(pageW - thickness, lineIns.xRatio * pageW));
      const yTop = Math.max(len, Math.min(pageH, pageH - lineIns.yRatio * pageH));
      const yBottom = Math.max(0, yTop - len);
      if (lineIns.style === 'double') {
        const gap = Math.max(2.2, thickness * 1.4);
        const halfThick = Math.max(0.6, thickness * 0.65);
        page.drawLine({ start: { x: x - gap / 2, y: yTop }, end: { x: x - gap / 2, y: yBottom }, thickness: halfThick, color });
        page.drawLine({ start: { x: x + gap / 2, y: yTop }, end: { x: x + gap / 2, y: yBottom }, thickness: halfThick, color });
      } else {
        page.drawLine({ start: { x, y: yTop }, end: { x, y: yBottom }, thickness, color, dashArray });
      }
    }
    insertedLinesCount++;
  }

  const outBytes = await pdfDoc.save();
  return {
    bytes: outBytes,
    streamRemovedCount,
    fallbackPatchedCount,
    editedCount,
    deletedCount,
    insertedCount,
    insertedImagesCount,
    insertedLinesCount,
  };
}
