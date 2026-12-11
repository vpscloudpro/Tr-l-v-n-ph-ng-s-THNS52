import type {
  ExtractedTextItem,
  PdfTypographySummary,
  StyledPdfLine,
} from '../../types/office';

/**
 * Quy chuẩn thể thức & kỹ thuật trình bày văn bản hành chính Việt Nam
 * theo Nghị định 30/2020/NĐ-CP (Phụ lục I).
 */
export const ND30_SPEC = {
  fontFamily: 'Times New Roman',
  webFontStack: '"Times New Roman", "Tinos", Georgia, serif',
  paperA4Mm: { width: 210, height: 297 },
  // Lề chuẩn NĐ 30/2020/NĐ-CP: Trên 20-25mm, Dưới 20-25mm, Trái 30-35mm, Phải 15-20mm
  marginsMm: {
    top: 20,
    bottom: 20,
    left: 30,
    right: 20,
  },
  firstLineIndentCm: 1.27, // 1 cm hoặc 1,27 cm (1 tab chuẩn)
  paragraphSpacingPt: 6, // tối thiểu 6 pt
  lineSpacingMultiple: 1.15, // từ đơn đến 1.5 dòng
  sizesPt: {
    parentOrg: 12,
    orgName: 12,
    docNumber: 13,
    nationalMotto: 12,
    mottoSub: 13,
    locationDate: 13,
    docType: 14,
    abstract: 14,
    bodyDefault: 14 as 13 | 14,
    recipientsTitle: 12,
    recipientsBody: 11,
    signerTitle: 14,
    signerName: 14,
    pageNumber: 13,
  },
} as const;

export function mmToTwips(mm: number): number {
  return Math.round((mm / 25.4) * 1440);
}

export function cmToTwips(cm: number): number {
  return mmToTwips(cm * 10);
}

export function ptToHalfPt(pt: number): number {
  return Math.round(pt * 2);
}

/**
 * Định dạng địa danh và ngày tháng ban hành theo NĐ 30/2020/NĐ-CP (Phụ lục I, mục 4):
 * - Ngày dưới 10 (1..9) phải ghi thêm số 0 ở trước: "ngày 05"
 * - Tháng 1 và tháng 2 phải ghi thêm số 0 ở trước: "tháng 01", "tháng 02"
 * - Tháng 3 đến 12 không ghi số 0 phía trước: "tháng 3", "tháng 11"
 */
export function formatNd30LocationDate(city: string, date: Date): string {
  const day = date.getDate();
  const month = date.getMonth() + 1;
  const year = date.getFullYear();

  const dayStr = day < 10 ? `0${day}` : String(day);
  const monthStr = month <= 2 ? `0${month}` : String(month);
  const cleanCity = city.trim() || 'Hà Nội';
  return `${cleanCity}, ngày ${dayStr} tháng ${monthStr} năm ${year}`;
}

export interface Nd30DocumentPayload {
  parentOrganization?: string;
  organization: string;
  docNumber: string;
  locationDate: string;
  title: string;
  docAbstract?: string;
  bodyText: string;
  signerAuthority?: string;
  signerTitle?: string;
  signerName?: string;
  recipients?: string;
  bodyFontSizePt?: 13 | 14;
}

export interface Nd30ComplianceReport {
  compliant: boolean;
  passedCount: number;
  totalChecks: number;
  issues: string[];
}

/**
 * Kiểm tra nhanh tính hợp chuẩn thể thức cơ bản của văn bản theo NĐ 30/2020/NĐ-CP.
 */
export function validateNd30Document(doc: Nd30DocumentPayload): Nd30ComplianceReport {
  const issues: string[] = [];
  const totalChecks = 6;

  if (!doc.organization.trim()) {
    issues.push('Thiếu tên cơ quan/tổ chức ban hành');
  }
  if (!doc.docNumber.trim() || !doc.docNumber.includes('/')) {
    issues.push('Số, ký hiệu nên theo mẫu "Số/Ký hiệu-Cơ quan" (VD: 01/TB-THNS52)');
  }
  if (!doc.locationDate.trim() || !/ngày\s+\d{2}\s+tháng\s+\d{1,2}\s+năm\s+\d{4}/i.test(doc.locationDate)) {
    issues.push('Địa danh, thời gian nên theo mẫu "Địa danh, ngày 05 tháng 02 năm 2026"');
  }
  if (!doc.title.trim()) {
    issues.push('Thiếu tên loại văn bản');
  }
  const sizePt = doc.bodyFontSizePt ?? 14;
  if (sizePt !== 13 && sizePt !== 14) {
    issues.push('Cỡ chữ nội dung phải từ 13 đến 14 pt');
  }
  if (!doc.signerTitle?.trim() || !doc.signerName?.trim()) {
    issues.push('Thiếu chức vụ hoặc họ tên người ký');
  }

  return {
    compliant: issues.length === 0,
    passedCount: totalChecks - issues.length,
    totalChecks,
    issues,
  };
}

export type AdminLineRole =
  | 'empty'
  | 'divider'
  | 'chapter'
  | 'article'
  | 'roman-heading'
  | 'salutation'
  | 'list-item'
  | 'body';

export type AdminDividerStyle = 'solid' | 'double' | 'dashed';

export interface ParsedAdminLine {
  role: AdminLineRole;
  raw: string;
  leadBold?: string;
  restText?: string;
  dividerStyle?: AdminDividerStyle;
  indent: boolean;
  bold: boolean;
  centered: boolean;
}

/**
 * Phân tích vai trò từng dòng nội dung văn bản hành chính để tự động định dạng
 * đúng chuẩn NĐ 30/2020/NĐ-CP (Chương, Điều, Mục I., Kính gửi:, gạch đầu dòng, đoạn văn thụt 1.27cm).
 */
export function parseAdminBodyLine(rawLine: string): ParsedAdminLine {
  const trimmed = rawLine.trim();
  if (!trimmed) {
    return { role: 'empty', raw: '', indent: false, bold: false, centered: false };
  }

  // Đường kẻ ngang phân cách: --- (nét liền), === (nét đôi), - - - / ... (nét đứt)
  if (/^={3,}$/.test(trimmed)) {
    return {
      role: 'divider',
      raw: trimmed,
      dividerStyle: 'double',
      indent: false,
      bold: false,
      centered: true,
    };
  }
  if (/^(-\s+-\s+-(\s+-)*|\.{4,})$/.test(trimmed)) {
    return {
      role: 'divider',
      raw: trimmed,
      dividerStyle: 'dashed',
      indent: false,
      bold: false,
      centered: true,
    };
  }
  if (/^[-_─━]{3,}$/.test(trimmed)) {
    return {
      role: 'divider',
      raw: trimmed,
      dividerStyle: 'solid',
      indent: false,
      bold: false,
      centered: true,
    };
  }

  if (/^CHƯƠNG\s+[IVXLCDM\d]+/i.test(trimmed)) {
    return { role: 'chapter', raw: trimmed, indent: false, bold: true, centered: true };
  }

  // Điều 1. Tên điều...
  const articleMatch = trimmed.match(/^(Điều\s+\d+\.?\s*[^\n]*)$/i);
  if (articleMatch) {
    return {
      role: 'article',
      raw: trimmed,
      leadBold: trimmed,
      indent: true,
      bold: true,
      centered: false,
    };
  }

  // I. NỘI DUNG THẢO LUẬN / II. KẾT LUẬN
  if (/^[IVXLCDM]+\.\s+[A-ZÀ-Ỹ0-9]/.test(trimmed)) {
    return {
      role: 'roman-heading',
      raw: trimmed,
      indent: true,
      bold: true,
      centered: false,
    };
  }

  // Kính gửi: ...
  const salutationMatch = trimmed.match(/^(Kính gửi:)\s*(.*)$/i);
  if (salutationMatch) {
    return {
      role: 'salutation',
      raw: trimmed,
      leadBold: salutationMatch[1],
      restText: salutationMatch[2],
      indent: true,
      bold: false,
      centered: false,
    };
  }

  // Căn cứ ... (NĐ 30: căn cứ ban hành in nghiêng hoặc đứng thụt đầu dòng)
  if (/^[-•+]\s+/.test(trimmed) || /^\d+\.\s+/.test(trimmed)) {
    return {
      role: 'list-item',
      raw: trimmed,
      indent: true,
      bold: false,
      centered: false,
    };
  }

  return {
    role: 'body',
    raw: trimmed,
    indent: true,
    bold: false,
    centered: false,
  };
}

/**
 * Nhận diện tên font chuẩn, đậm (bold) và nghiêng (italic) từ metadata của PDF (pdf.js).
 */
export function detectPdfFontMetadata(
  fontName?: string,
  styleFontFamily?: string,
  rawHeightPt?: number
): {
  family: string;
  fontSizePt: number;
  bold: boolean;
  italic: boolean;
} {
  const combined = `${fontName ?? ''} ${styleFontFamily ?? ''}`.trim();
  const lower = combined.toLowerCase();

  const bold =
    /\b(bold|semibold|demi|heavy|black|extrabold)\b/i.test(combined) ||
    /[-_,](bd|b|bold|sb|black)\b/i.test(combined) ||
    /bold/i.test(lower);

  const italic =
    /\b(italic|oblique|slanted)\b/i.test(combined) ||
    /[-_,](it|i|ob|italic)\b/i.test(combined) ||
    /italic|oblique/i.test(lower);

  let family = 'Times New Roman';
  if (/times|tinos|vnitime|georgia|cambria|garamond/i.test(lower)) {
    family = 'Times New Roman';
  } else if (/arial|helvetica|arimo|liberation\s*sans/i.test(lower)) {
    family = 'Arial';
  } else if (/calibri|carlito/i.test(lower)) {
    family = 'Calibri';
  } else if (/be\s*vietnam/i.test(lower)) {
    family = 'Be Vietnam Pro';
  } else if (/roboto/i.test(lower)) {
    family = 'Roboto';
  } else if (/tahoma|verdana|segoe/i.test(lower)) {
    family = 'Tahoma';
  } else if (/courier|consolas|mono/i.test(lower)) {
    family = 'Courier New';
  } else if (/sans-serif/i.test(lower)) {
    family = 'Arial';
  } else if (/(?<!sans-)serif/i.test(lower)) {
    family = 'Times New Roman';
  } else if (styleFontFamily && styleFontFamily.trim() && !/^g_d\d+_f\d+$/i.test(styleFontFamily)) {
    const first = styleFontFamily.split(',')[0].replace(/['"]/g, '').trim();
    if (first && !/^(sans-serif|serif|monospace)$/i.test(first)) {
      family = first;
    }
  }

  const clampedPt =
    rawHeightPt && Number.isFinite(rawHeightPt) && rawHeightPt > 4
      ? Math.round(Math.max(7, Math.min(48, rawHeightPt)) * 2) / 2
      : 12;

  return { family, fontSizePt: clampedPt, bold, italic };
}

/**
 * Nhóm các phần tử chữ trích xuất từ 1 trang PDF thành các dòng có nhận diện
 * font chữ, cỡ chữ (pt), đậm, nghiêng, căn lề (trái/giữa/phải) và cấp tiêu đề.
 */
export function buildStyledPdfLines(
  items: ExtractedTextItem[],
  pageWidthPt = 595.28,
  rowTolerance = 4.5
): { lines: StyledPdfLine[]; summary: PdfTypographySummary } {
  const valid = items
    .map((it) => ({ ...it, str: it.str.replace(/\s+/g, ' ').trim() }))
    .filter((it) => it.str.length > 0);

  if (valid.length === 0) {
    return {
      lines: [],
      summary: {
        detectedFonts: [],
        minSizePt: 0,
        maxSizePt: 0,
        bodySizePt: 13,
        hasBold: false,
        hasItalic: false,
      },
    };
  }

  const sorted = [...valid].sort((a, b) => {
    if (Math.abs(b.y - a.y) > rowTolerance) return b.y - a.y;
    return a.x - b.x;
  });

  const grouped: Array<{ y: number; items: ExtractedTextItem[] }> = [];
  for (const item of sorted) {
    const row = grouped.find((g) => Math.abs(g.y - item.y) <= rowTolerance);
    if (row) {
      row.items.push(item);
    } else {
      grouped.push({ y: item.y, items: [item] });
    }
  }

  // Compute dominant body font size (weighted by character length)
  const sizeHistogram = new Map<number, number>();
  const fontSet = new Set<string>();
  let minSizePt = Number.POSITIVE_INFINITY;
  let maxSizePt = 0;
  let hasBold = false;
  let hasItalic = false;

  for (const it of valid) {
    const size = Math.round(it.fontSizePt ?? it.height ?? 12);
    const fam = it.fontFamily || 'Times New Roman';
    fontSet.add(fam);
    minSizePt = Math.min(minSizePt, size);
    maxSizePt = Math.max(maxSizePt, size);
    if (it.bold) hasBold = true;
    if (it.italic) hasItalic = true;
    sizeHistogram.set(size, (sizeHistogram.get(size) ?? 0) + it.str.length);
  }

  let bodySizePt = 12;
  let bestWeight = -1;
  for (const [sz, weight] of sizeHistogram.entries()) {
    if (weight > bestWeight) {
      bestWeight = weight;
      bodySizePt = sz;
    }
  }

  const lines: StyledPdfLine[] = grouped.map((row) => {
    const ordered = [...row.items].sort((a, b) => a.x - b.x);
    let combinedText = '';
    for (let i = 0; i < ordered.length; i++) {
      const cur = ordered[i];
      if (i === 0) {
        combinedText = cur.str;
      } else {
        const prev = ordered[i - 1];
        const gap = cur.x - (prev.x + prev.width);
        combinedText += gap > 14 ? '   ' + cur.str : ' ' + cur.str;
      }
    }

    const totalChars = ordered.reduce((acc, it) => acc + it.str.length, 0) || 1;
    const boldChars = ordered.reduce((acc, it) => acc + (it.bold ? it.str.length : 0), 0);
    const italicChars = ordered.reduce((acc, it) => acc + (it.italic ? it.str.length : 0), 0);
    const weightedSize =
      ordered.reduce((acc, it) => acc + (it.fontSizePt ?? it.height ?? 12) * it.str.length, 0) /
      totalChars;
    const fontSizePt = Math.round(weightedSize * 2) / 2;

    const first = ordered[0];
    const last = ordered[ordered.length - 1];
    const leftX = first.x;
    const rightX = last.x + (last.width || last.str.length * fontSizePt * 0.5);
    const lineWidth = Math.max(0, rightX - leftX);
    const leftMargin = leftX;
    const rightMargin = Math.max(0, pageWidthPt - rightX);

    let alignment: 'left' | 'center' | 'right' = 'left';
    if (
      lineWidth < pageWidthPt * 0.78 &&
      leftMargin > 65 &&
      Math.abs(leftMargin - rightMargin) <= 36
    ) {
      alignment = 'center';
    } else if (lineWidth < pageWidthPt * 0.55 && leftMargin > pageWidthPt * 0.42 && rightMargin < 95) {
      alignment = 'right';
    }

    const bold = boldChars / totalChars >= 0.55;
    const italic = italicChars / totalChars >= 0.55;
    const isHeading =
      fontSizePt >= bodySizePt + 2 ||
      (bold && combinedText.length <= 90 && combinedText === combinedText.toUpperCase());

    return {
      text: combinedText.trim(),
      fontFamily: first.fontFamily || 'Times New Roman',
      fontSizePt,
      bold,
      italic,
      alignment,
      indentLeftPt: Math.max(0, Math.round(leftX)),
      isHeading,
      y: row.y,
    };
  });

  return {
    lines,
    summary: {
      detectedFonts: Array.from(fontSet),
      minSizePt: Number.isFinite(minSizePt) ? minSizePt : 0,
      maxSizePt,
      bodySizePt,
      hasBold,
      hasItalic,
    },
  };
}
