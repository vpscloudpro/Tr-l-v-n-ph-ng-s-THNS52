import {
  AlignmentType,
  BorderStyle,
  Document,
  ImageRun,
  Packer,
  Paragraph,
  ShadingType,
  Table,
  TableCell,
  TableRow,
  TextRun,
  UnderlineType,
  WidthType,
  convertMillimetersToTwip,
} from 'docx';

export type RichAlign = 'left' | 'center' | 'right' | 'justify';

export interface RichTextRun {
  text: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  fontFamily?: string;
  fontSizePt?: number;
  color?: string;
  highlight?: string;
}

export interface RichParagraphBlock {
  type: 'paragraph';
  id: string;
  runs: RichTextRun[];
  align?: RichAlign;
  headingLevel?: 1 | 2 | 3;
  indentFirstLineMm?: number;
  indentLeftMm?: number;
  spaceBeforePt?: number;
  spaceAfterPt?: number;
  listType?: 'bullet' | 'number';
  backgroundColor?: string;
}

export interface RichTableCell {
  paragraphs: RichParagraphBlock[];
  colSpan?: number;
  rowSpan?: number;
  backgroundColor?: string;
  widthPercent?: number;
}

export interface RichTableBlock {
  type: 'table';
  id: string;
  rows: RichTableCell[][];
  bordered: boolean;
  colWidthsPercent?: number[];
}

export interface RichImageBlock {
  type: 'image';
  id: string;
  dataUrl: string;
  widthPx: number;
  heightPx: number;
  align?: RichAlign;
  alt?: string;
}

export interface RichDividerBlock {
  type: 'divider';
  id: string;
  style: 'solid' | 'dashed' | 'double';
  color?: string;
  thicknessPt?: number;
  widthPercent?: number;
}

export type RichBlock =
  | RichParagraphBlock
  | RichTableBlock
  | RichImageBlock
  | RichDividerBlock;

export interface RichPageMarginsMm {
  top: number;
  right: number;
  bottom: number;
  left: number;
}

export interface RichWordDocument {
  fileName: string;
  sourceFormat: 'docx' | 'doc' | 'odt' | 'rtf' | 'html' | 'txt';
  title: string;
  defaultFontFamily: string;
  defaultFontSizePt: number;
  marginsMm: RichPageMarginsMm;
  blocks: RichBlock[];
  detectedFonts: string[];
  detectedSizePt: number | null;
  isNd30Like: boolean;
  warningMessage?: string;
}

function escapeHtml(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function sanitizeHexColor(color?: string): string | undefined {
  if (!color) return undefined;
  const cleaned = color.trim().replace(/^#/, '');
  if (/^[0-9a-fA-F]{6}$/.test(cleaned)) {
    return cleaned.toUpperCase();
  }
  if (/^[0-9a-fA-F]{3}$/.test(cleaned)) {
    return cleaned
      .split('')
      .map((c) => c + c)
      .join('')
      .toUpperCase();
  }
  return undefined;
}

function cssColorToHex(cssColor: string | undefined | null): string | undefined {
  if (!cssColor) return undefined;
  const trimmed = cssColor.trim();
  if (!trimmed || trimmed === 'transparent' || trimmed === 'rgba(0, 0, 0, 0)') {
    return undefined;
  }
  const directHex = sanitizeHexColor(trimmed);
  if (directHex) return directHex;
  const rgbMatch = trimmed.match(/rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/i);
  if (rgbMatch) {
    const hex = [rgbMatch[1], rgbMatch[2], rgbMatch[3]]
      .map((n) => Math.max(0, Math.min(255, parseInt(n, 10))).toString(16).padStart(2, '0'))
      .join('')
      .toUpperCase();
    return hex;
  }
  return undefined;
}

function renderRunToHtml(run: RichTextRun, defaultFont: string, defaultSizePt: number): string {
  const styles: string[] = [];
  if (run.fontFamily && run.fontFamily !== defaultFont) {
    styles.push(`font-family:'${escapeHtml(run.fontFamily)}',serif`);
  }
  if (run.fontSizePt && Math.abs(run.fontSizePt - defaultSizePt) >= 0.4) {
    styles.push(`font-size:${run.fontSizePt}pt`);
  }
  const hexColor = sanitizeHexColor(run.color);
  if (hexColor && hexColor !== '000000') {
    styles.push(`color:#${hexColor}`);
  }
  const hexHighlight = sanitizeHexColor(run.highlight);
  if (hexHighlight) {
    styles.push(`background-color:#${hexHighlight}`);
  }

  let content = escapeHtml(run.text).replace(/\n/g, '<br/>').replace(/\t/g, '&emsp;&emsp;');
  if (run.bold) content = `<strong>${content}</strong>`;
  if (run.italic) content = `<em>${content}</em>`;
  if (run.underline) content = `<u>${content}</u>`;
  if (run.strike) content = `<s>${content}</s>`;

  if (styles.length > 0) {
    return `<span style="${styles.join(';')}">${content}</span>`;
  }
  return content;
}

function renderParagraphToHtml(
  block: RichParagraphBlock,
  defaultFont: string,
  defaultSizePt: number
): string {
  const styles: string[] = [];
  if (block.align) styles.push(`text-align:${block.align}`);
  if (block.indentFirstLineMm && block.indentFirstLineMm > 0) {
    styles.push(`text-indent:${block.indentFirstLineMm.toFixed(1)}mm`);
  }
  if (block.indentLeftMm && block.indentLeftMm > 0) {
    styles.push(`margin-left:${block.indentLeftMm.toFixed(1)}mm`);
  }
  const spaceBefore = block.spaceBeforePt ?? 0;
  const spaceAfter = block.spaceAfterPt ?? 4;
  styles.push(`margin-top:${spaceBefore}pt`);
  styles.push(`margin-bottom:${spaceAfter}pt`);
  const bg = sanitizeHexColor(block.backgroundColor);
  if (bg) styles.push(`background-color:#${bg};padding:2pt 4pt`);

  const innerHtml =
    block.runs.length > 0
      ? block.runs.map((r) => renderRunToHtml(r, defaultFont, defaultSizePt)).join('')
      : '<br/>';

  const prefix = block.listType === 'bullet' ? '• ' : '';
  const tag =
    block.headingLevel === 1
      ? 'h1'
      : block.headingLevel === 2
        ? 'h2'
        : block.headingLevel === 3
          ? 'h3'
          : 'p';

  if (block.headingLevel) {
    styles.push('font-weight:700');
  }

  const listAttr = block.listType ? ` data-list-type="${block.listType}"` : '';
  return `<${tag}${listAttr} style="${styles.join(';')}">${prefix}${innerHtml}</${tag}>`;
}

export function richDocumentToHtml(doc: RichWordDocument): string {
  const parts: string[] = [];
  for (const block of doc.blocks) {
    if (block.type === 'paragraph') {
      parts.push(renderParagraphToHtml(block, doc.defaultFontFamily, doc.defaultFontSizePt));
    } else if (block.type === 'divider') {
      const hex = sanitizeHexColor(block.color) ?? '1E293B';
      const thick = Math.max(1, Math.min(6, block.thicknessPt ?? 1.5));
      const widthPct = Math.max(20, Math.min(100, block.widthPercent ?? 100));
      const cssThick = block.style === 'double' ? Math.max(3, thick * 2) : thick;
      parts.push(
        `<div data-word-divider="true" data-line-style="${block.style}" data-line-color="#${hex}" data-line-thick="${thick}" data-line-width="${widthPct}" contenteditable="false" style="padding:7pt 0;cursor:pointer;text-align:center;"><hr style="border:none;border-top:${cssThick}px ${block.style} #${hex};width:${widthPct}%;margin:0 auto;" /></div>`
      );
    } else if (block.type === 'image') {
      const align = block.align ?? 'center';
      const w = Math.max(24, Math.min(620, Math.round(block.widthPx)));
      parts.push(
        `<p style="text-align:${align};margin:6pt 0;"><img src="${escapeHtml(block.dataUrl)}" alt="${escapeHtml(block.alt ?? 'Ảnh trong tài liệu')}" style="max-width:100%;width:${w}px;height:auto;display:inline-block;" /></p>`
      );
    } else if (block.type === 'table') {
      const borderStyle = block.bordered ? '1px solid #334155' : 'none';
      const cellPad = block.bordered ? '5pt 6pt' : '2pt 4pt';
      const tableAttr = block.bordered ? ' data-bordered="true"' : ' data-bordered="false"';
      const rowsHtml = block.rows
        .map((row) => {
          const cellsHtml = row
            .map((cell) => {
              const cellStyles: string[] = [
                `border:${borderStyle}`,
                `padding:${cellPad}`,
                'vertical-align:top',
              ];
              const bg = sanitizeHexColor(cell.backgroundColor);
              if (bg) cellStyles.push(`background-color:#${bg}`);
              if (cell.widthPercent && cell.widthPercent > 0) {
                cellStyles.push(`width:${cell.widthPercent.toFixed(1)}%`);
              }
              const cs = cell.colSpan && cell.colSpan > 1 ? ` colspan="${cell.colSpan}"` : '';
              const rs = cell.rowSpan && cell.rowSpan > 1 ? ` rowspan="${cell.rowSpan}"` : '';
              const inner =
                cell.paragraphs.length > 0
                  ? cell.paragraphs
                      .map((p) =>
                        renderParagraphToHtml(p, doc.defaultFontFamily, doc.defaultFontSizePt)
                      )
                      .join('')
                  : '<p style="margin:0;"><br/></p>';
              return `<td${cs}${rs} style="${cellStyles.join(';')}">${inner}</td>`;
            })
            .join('');
          return `<tr>${cellsHtml}</tr>`;
        })
        .join('');
      parts.push(
        `<table${tableAttr} style="width:100%;border-collapse:collapse;margin:8pt 0;table-layout:auto;"><tbody>${rowsHtml}</tbody></table>`
      );
    }
  }
  return parts.join('\n');
}

export function richDocumentToPlainText(doc: RichWordDocument): string {
  const lines: string[] = [];
  for (const block of doc.blocks) {
    if (block.type === 'paragraph') {
      const txt = block.runs.map((r) => r.text).join('').trim();
      lines.push(txt);
    } else if (block.type === 'table') {
      for (const row of block.rows) {
        const line = row
          .map((cell) =>
            cell.paragraphs
              .map((p) => p.runs.map((r) => r.text).join('').trim())
              .filter(Boolean)
              .join(' ')
          )
          .filter(Boolean)
          .join(' | ');
        if (line) lines.push(line);
      }
    }
  }
  return lines.join('\n').replace(/\n{3,}/g, '\n\n').trim();
}

function parsePtValue(raw: string | undefined | null): number | undefined {
  if (!raw) return undefined;
  const trimmed = raw.trim().toLowerCase();
  if (trimmed.endsWith('pt')) {
    const val = parseFloat(trimmed);
    return Number.isFinite(val) && val > 0 ? Math.round(val * 2) / 2 : undefined;
  }
  if (trimmed.endsWith('px')) {
    const val = parseFloat(trimmed) * 0.75;
    return Number.isFinite(val) && val > 0 ? Math.round(val * 2) / 2 : undefined;
  }
  return undefined;
}

function parseMmValue(raw: string | undefined | null): number | undefined {
  if (!raw) return undefined;
  const trimmed = raw.trim().toLowerCase();
  if (trimmed.endsWith('mm')) {
    const v = parseFloat(trimmed);
    return Number.isFinite(v) ? v : undefined;
  }
  if (trimmed.endsWith('cm')) {
    const v = parseFloat(trimmed) * 10;
    return Number.isFinite(v) ? v : undefined;
  }
  if (trimmed.endsWith('px')) {
    const v = (parseFloat(trimmed) * 25.4) / 96;
    return Number.isFinite(v) ? v : undefined;
  }
  return undefined;
}

function normalizeAlign(raw: string | undefined | null): RichAlign | undefined {
  if (!raw) return undefined;
  const lower = raw.trim().toLowerCase();
  if (lower === 'center' || lower === 'right' || lower === 'justify' || lower === 'left') {
    return lower;
  }
  if (lower === 'both') return 'justify';
  return undefined;
}

/**
 * Browser-side DOM serializer: reads the edited contentEditable A4 document container
 * and produces structured RichBlock[] preserving inline formatting, alignment, headings,
 * lists, bordered/borderless tables, and embedded images.
 */
export function extractRichBlocksFromElement(
  container: HTMLElement,
  defaultFontFamily: string,
  defaultFontSizePt: number
): RichBlock[] {
  const blocks: RichBlock[] = [];
  let seq = 1;

  interface ActiveStyle {
    bold?: boolean;
    italic?: boolean;
    underline?: boolean;
    strike?: boolean;
    fontFamily?: string;
    fontSizePt?: number;
    color?: string;
    highlight?: string;
  }

  const collectRuns = (node: Node, style: ActiveStyle, out: RichTextRun[]) => {
    if (node.nodeType === 3 /* TEXT_NODE */) {
      const text = node.textContent ?? '';
      if (text.length > 0) {
        out.push({
          text,
          bold: style.bold,
          italic: style.italic,
          underline: style.underline,
          strike: style.strike,
          fontFamily: style.fontFamily,
          fontSizePt: style.fontSizePt,
          color: style.color,
          highlight: style.highlight,
        });
      }
      return;
    }

    if (node.nodeType !== 1 /* ELEMENT_NODE */) return;
    const el = node as HTMLElement;
    const tag = el.tagName.toLowerCase();

    if (tag === 'br') {
      out.push({ text: '\n', ...style });
      return;
    }

    if (tag === 'img') {
      return;
    }

    const nextStyle: ActiveStyle = { ...style };
    if (tag === 'b' || tag === 'strong') nextStyle.bold = true;
    if (tag === 'i' || tag === 'em') nextStyle.italic = true;
    if (tag === 'u') nextStyle.underline = true;
    if (tag === 's' || tag === 'strike' || tag === 'del') nextStyle.strike = true;

    const inline = el.style;
    if (inline.fontWeight === 'bold' || parseInt(inline.fontWeight, 10) >= 600) {
      nextStyle.bold = true;
    }
    if (inline.fontStyle === 'italic') nextStyle.italic = true;
    if (inline.textDecoration?.includes('underline')) nextStyle.underline = true;
    if (inline.textDecoration?.includes('line-through')) nextStyle.strike = true;

    if (inline.fontFamily) {
      const firstFamily = inline.fontFamily.split(',')[0]?.replace(/['"]/g, '').trim();
      if (firstFamily) nextStyle.fontFamily = firstFamily;
    } else if (tag === 'font' && el.getAttribute('face')) {
      nextStyle.fontFamily = el.getAttribute('face')!.trim();
    }

    const parsedPt = parsePtValue(inline.fontSize);
    if (parsedPt) nextStyle.fontSizePt = parsedPt;

    const hexColor = cssColorToHex(inline.color || (tag === 'font' ? el.getAttribute('color') : null));
    if (hexColor) nextStyle.color = hexColor;

    const hexBg = cssColorToHex(inline.backgroundColor);
    if (hexBg) nextStyle.highlight = hexBg;

    for (let i = 0; i < el.childNodes.length; i++) {
      collectRuns(el.childNodes[i], nextStyle, out);
    }
  };

  const elementToParagraph = (el: HTMLElement, listType?: 'bullet' | 'number'): RichParagraphBlock => {
    const tag = el.tagName.toLowerCase();
    const headingLevel: 1 | 2 | 3 | undefined =
      tag === 'h1' ? 1 : tag === 'h2' ? 2 : tag === 'h3' ? 3 : undefined;
    const baseStyle: ActiveStyle = {
      fontFamily: defaultFontFamily,
      fontSizePt:
        headingLevel === 1
          ? Math.max(defaultFontSizePt + 2, 16)
          : headingLevel === 2
            ? Math.max(defaultFontSizePt + 1, 15)
            : defaultFontSizePt,
      bold: headingLevel ? true : undefined,
    };

    const runs: RichTextRun[] = [];
    collectRuns(el, baseStyle, runs);

    // Strip single trailing newline from <br> placeholder in empty paragraph
    if (runs.length === 1 && runs[0].text === '\n') {
      runs.length = 0;
    }

    const align =
      normalizeAlign(el.style.textAlign) ??
      normalizeAlign(el.getAttribute('align'));

    return {
      type: 'paragraph',
      id: `p-${seq++}`,
      runs,
      align,
      headingLevel,
      indentFirstLineMm: parseMmValue(el.style.textIndent),
      indentLeftMm: parseMmValue(el.style.marginLeft),
      spaceBeforePt: parsePtValue(el.style.marginTop),
      spaceAfterPt: parsePtValue(el.style.marginBottom) ?? 4,
      listType:
        listType ??
        (el.getAttribute('data-list-type') === 'bullet'
          ? 'bullet'
          : el.getAttribute('data-list-type') === 'number'
            ? 'number'
            : undefined),
      backgroundColor: cssColorToHex(el.style.backgroundColor),
    };
  };

  const processChildNode = (node: Node) => {
    if (node.nodeType === 3) {
      const txt = (node.textContent ?? '').trim();
      if (txt) {
        blocks.push({
          type: 'paragraph',
          id: `p-${seq++}`,
          runs: [{ text: txt, fontFamily: defaultFontFamily, fontSizePt: defaultFontSizePt }],
        });
      }
      return;
    }
    if (node.nodeType !== 1) return;
    const el = node as HTMLElement;
    const tag = el.tagName.toLowerCase();

    if (tag === 'table') {
      const borderedAttr = el.getAttribute('data-bordered');
      const bordered = borderedAttr !== 'false';
      const rows: RichTableCell[][] = [];
      const trNodes = el.querySelectorAll(':scope > tr, :scope > tbody > tr, :scope > thead > tr');
      trNodes.forEach((tr) => {
        const rowCells: RichTableCell[] = [];
        Array.from(tr.children).forEach((cellEl) => {
          const cellTag = cellEl.tagName.toLowerCase();
          if (cellTag !== 'td' && cellTag !== 'th') return;
          const htmlCell = cellEl as HTMLElement;
          const cellParagraphs: RichParagraphBlock[] = [];
          const blockChildren = Array.from(htmlCell.children).filter((ch) =>
            ['p', 'div', 'h1', 'h2', 'h3', 'li'].includes(ch.tagName.toLowerCase())
          );
          if (blockChildren.length > 0) {
            blockChildren.forEach((ch) =>
              cellParagraphs.push(elementToParagraph(ch as HTMLElement))
            );
          } else {
            cellParagraphs.push(elementToParagraph(htmlCell));
          }
          const colSpan = parseInt(htmlCell.getAttribute('colspan') ?? '1', 10);
          const rowSpan = parseInt(htmlCell.getAttribute('rowspan') ?? '1', 10);
          const widthMatch = htmlCell.style.width?.match(/^([\d.]+)%$/);
          rowCells.push({
            paragraphs: cellParagraphs,
            colSpan: colSpan > 1 ? colSpan : undefined,
            rowSpan: rowSpan > 1 ? rowSpan : undefined,
            backgroundColor: cssColorToHex(htmlCell.style.backgroundColor),
            widthPercent: widthMatch ? parseFloat(widthMatch[1]) : undefined,
          });
        });
        if (rowCells.length > 0) rows.push(rowCells);
      });
      if (rows.length > 0) {
        blocks.push({
          type: 'table',
          id: `tbl-${seq++}`,
          rows,
          bordered,
        });
      }
      return;
    }

    if (tag === 'ul' || tag === 'ol') {
      const listType = tag === 'ol' ? 'number' : 'bullet';
      Array.from(el.children).forEach((li) => {
        if (li.tagName.toLowerCase() === 'li') {
          blocks.push(elementToParagraph(li as HTMLElement, listType));
        }
      });
      return;
    }

    if (tag === 'hr' || el.getAttribute('data-word-divider') === 'true') {
      const rawStyle = el.getAttribute('data-line-style');
      const style: 'solid' | 'dashed' | 'double' =
        rawStyle === 'dashed' || rawStyle === 'double' ? rawStyle : 'solid';
      const color = cssColorToHex(el.getAttribute('data-line-color')) ?? '1E293B';
      const thicknessPt = Math.max(
        1,
        Math.min(6, parseFloat(el.getAttribute('data-line-thick') ?? '1.5') || 1.5)
      );
      const widthPercent = Math.max(
        20,
        Math.min(100, parseFloat(el.getAttribute('data-line-width') ?? '100') || 100)
      );
      blocks.push({
        type: 'divider',
        id: `div-${seq++}`,
        style,
        color,
        thicknessPt,
        widthPercent,
      });
      return;
    }

    const extractImageBlock = (
      img: HTMLImageElement,
      containerAlign?: RichAlign
    ): RichImageBlock | null => {
      const src = img.getAttribute('src') ?? '';
      if (!src) return null;
      const dataW = parseFloat(img.getAttribute('data-natural-w') ?? '');
      const dataH = parseFloat(img.getAttribute('data-natural-h') ?? '');
      const natW = img.naturalWidth || (Number.isFinite(dataW) && dataW > 0 ? dataW : 0);
      const natH = img.naturalHeight || (Number.isFinite(dataH) && dataH > 0 ? dataH : 0);
      const styleW = parseFloat(img.style.width);
      const widthPx = Math.max(
        48,
        Math.round(
          (Number.isFinite(styleW) && styleW > 0 ? styleW : 0) ||
            img.width ||
            natW ||
            320
        )
      );
      const heightPx =
        natW > 0 && natH > 0
          ? Math.max(32, Math.round((widthPx * natH) / natW))
          : img.height || 180;
      return {
        type: 'image',
        id: `img-${seq++}`,
        dataUrl: src,
        widthPx,
        heightPx,
        align: containerAlign ?? 'center',
        alt: img.getAttribute('alt') ?? undefined,
      };
    };

    // Check if paragraph/container contains embedded images
    const imgs = el.querySelectorAll('img');
    if (imgs.length > 0) {
      const hasText = (el.textContent ?? '').trim().length > 0;
      const align = normalizeAlign(el.style.textAlign) ?? 'center';
      if (hasText) {
        blocks.push(elementToParagraph(el));
      }
      imgs.forEach((img) => {
        const imgBlock = extractImageBlock(img as HTMLImageElement, align);
        if (imgBlock) blocks.push(imgBlock);
      });
      return;
    }

    if (tag === 'img') {
      const imgBlock = extractImageBlock(el as HTMLImageElement, 'center');
      if (imgBlock) blocks.push(imgBlock);
      return;
    }

    blocks.push(elementToParagraph(el));
  };

  for (let i = 0; i < container.childNodes.length; i++) {
    processChildNode(container.childNodes[i]);
  }

  return blocks;
}

function toDocxAlign(align?: RichAlign) {
  switch (align) {
    case 'center':
      return AlignmentType.CENTER;
    case 'right':
      return AlignmentType.RIGHT;
    case 'justify':
      return AlignmentType.JUSTIFIED;
    default:
      return AlignmentType.LEFT;
  }
}

function decodeBase64DataUrl(dataUrl: string): {
  bytes: Uint8Array;
  type: 'png' | 'jpg' | 'gif' | 'bmp';
} | null {
  const match = dataUrl.match(/^data:image\/([a-zA-Z0-9+.-]+);base64,(.+)$/);
  if (!match) return null;
  const mimeSub = match[1].toLowerCase();
  const type: 'png' | 'jpg' | 'gif' | 'bmp' =
    mimeSub === 'jpeg' || mimeSub === 'jpg'
      ? 'jpg'
      : mimeSub === 'gif'
        ? 'gif'
        : mimeSub === 'bmp'
          ? 'bmp'
          : 'png';

  const b64 = match[2];
  let binary: string;
  if (typeof atob === 'function') {
    binary = atob(b64);
  } else {
    binary = Buffer.from(b64, 'base64').toString('binary');
  }
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return { bytes, type };
}

function buildDocxParagraph(
  block: RichParagraphBlock,
  defaultFont: string,
  defaultSizePt: number
): Paragraph {
  const runs: TextRun[] = [];
  const prefix = block.listType === 'bullet' ? '• ' : '';

  if (block.runs.length === 0) {
    runs.push(
      new TextRun({
        text: prefix,
        font: defaultFont,
        size: Math.round(defaultSizePt * 2),
      })
    );
  } else {
    block.runs.forEach((run, idx) => {
      const font = run.fontFamily || defaultFont;
      const sizePt = run.fontSizePt || defaultSizePt;
      const color = sanitizeHexColor(run.color);
      const rawText = idx === 0 ? `${prefix}${run.text}` : run.text;
      const lines = rawText.split('\n');
      lines.forEach((linePart, lineIdx) => {
        runs.push(
          new TextRun({
            text: linePart,
            break: lineIdx > 0 ? 1 : undefined,
            bold: run.bold || (block.headingLevel ? true : undefined),
            italics: run.italic,
            underline: run.underline ? { type: UnderlineType.SINGLE } : undefined,
            strike: run.strike,
            font,
            size: Math.round(sizePt * 2),
            color,
          })
        );
      });
    });
  }

  return new Paragraph({
    alignment: toDocxAlign(block.align),
    indent:
      block.indentFirstLineMm || block.indentLeftMm
        ? {
            firstLine: block.indentFirstLineMm
              ? convertMillimetersToTwip(block.indentFirstLineMm)
              : undefined,
            left: block.indentLeftMm
              ? convertMillimetersToTwip(block.indentLeftMm)
              : undefined,
          }
        : undefined,
    spacing: {
      before: Math.round((block.spaceBeforePt ?? 0) * 20),
      after: Math.round((block.spaceAfterPt ?? 4) * 20),
      line: 276,
    },
    children: runs,
  });
}

/**
 * Exports an edited RichWordDocument back to a genuine Microsoft Word (.docx) file
 * preserving original margins, fonts, sizes, bold/italic/underline/colors, alignments,
 * bordered & borderless tables, and embedded images.
 */
export async function exportRichDocumentToDocx(doc: RichWordDocument): Promise<Blob> {
  const children: Array<Paragraph | Table> = [];

  for (const block of doc.blocks) {
    if (block.type === 'paragraph') {
      children.push(
        buildDocxParagraph(block, doc.defaultFontFamily, doc.defaultFontSizePt)
      );
    } else if (block.type === 'divider') {
      const hex = sanitizeHexColor(block.color) ?? '1E293B';
      const thickPt = Math.max(1, Math.min(6, block.thicknessPt ?? 1.5));
      const borderStyle =
        block.style === 'double'
          ? BorderStyle.DOUBLE
          : block.style === 'dashed'
            ? BorderStyle.DASHED
            : BorderStyle.SINGLE;
      children.push(
        new Paragraph({
          spacing: { before: 100, after: 140 },
          border: {
            bottom: {
              style: borderStyle,
              size: Math.max(6, Math.round(thickPt * 6)),
              color: hex,
              space: 4,
            },
          },
          children: [new TextRun({ text: '', size: 4 })],
        })
      );
    } else if (block.type === 'image') {
      const decoded = decodeBase64DataUrl(block.dataUrl);
      if (decoded) {
        children.push(
          new Paragraph({
            alignment: toDocxAlign(block.align ?? 'center'),
            spacing: { before: 120, after: 120 },
            children: [
              new ImageRun({
                data: decoded.bytes,
                type: decoded.type,
                transformation: {
                  width: Math.max(40, Math.min(540, Math.round(block.widthPx))),
                  height: Math.max(30, Math.min(720, Math.round(block.heightPx))),
                },
              }),
            ],
          })
        );
      }
    } else if (block.type === 'table') {
      const borderSpec = block.bordered
        ? { style: BorderStyle.SINGLE, size: 4, color: '475569' }
        : { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' };

      const tableRows = block.rows.map(
        (row) =>
          new TableRow({
            children: row.map((cell) => {
              const fillHex = sanitizeHexColor(cell.backgroundColor);
              return new TableCell({
                columnSpan: cell.colSpan,
                rowSpan: cell.rowSpan,
                width: cell.widthPercent
                  ? { size: Math.round(cell.widthPercent), type: WidthType.PERCENTAGE }
                  : undefined,
                shading: fillHex
                  ? { type: ShadingType.CLEAR, fill: fillHex }
                  : undefined,
                borders: {
                  top: borderSpec,
                  bottom: borderSpec,
                  left: borderSpec,
                  right: borderSpec,
                },
                margins: {
                  top: 60,
                  bottom: 60,
                  left: 100,
                  right: 100,
                },
                children:
                  cell.paragraphs.length > 0
                    ? cell.paragraphs.map((p) =>
                        buildDocxParagraph(p, doc.defaultFontFamily, doc.defaultFontSizePt)
                      )
                    : [new Paragraph({ children: [new TextRun('')] })],
              });
            }),
          })
      );

      children.push(
        new Table({
          width: { size: 100, type: WidthType.PERCENTAGE },
          rows: tableRows,
        })
      );
    }
  }

  if (children.length === 0) {
    children.push(
      new Paragraph({
        children: [
          new TextRun({
            text: '',
            font: doc.defaultFontFamily,
            size: Math.round(doc.defaultFontSizePt * 2),
          }),
        ],
      })
    );
  }

  const wordDoc = new Document({
    sections: [
      {
        properties: {
          page: {
            size: {
              width: convertMillimetersToTwip(210),
              height: convertMillimetersToTwip(297),
            },
            margin: {
              top: convertMillimetersToTwip(doc.marginsMm.top),
              right: convertMillimetersToTwip(doc.marginsMm.right),
              bottom: convertMillimetersToTwip(doc.marginsMm.bottom),
              left: convertMillimetersToTwip(doc.marginsMm.left),
            },
          },
        },
        children,
      },
    ],
  });

  return Packer.toBlob(wordDoc);
}
