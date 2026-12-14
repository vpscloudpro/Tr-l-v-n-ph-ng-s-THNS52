import React, { useEffect, useRef, useState } from 'react';
import {
  AlignCenter,
  AlignJustify,
  AlignLeft,
  AlignRight,
  Bold,
  Download,
  FilePlus2,
  FileText,
  FileUp,
  ImagePlus,
  Italic,
  List,
  Minus,
  Plus,
  Printer,
  Table2,
  Trash2,
  Underline,
  X,
} from 'lucide-react';
import { A4_PAPER_PX, mmToCssPx } from '../../lib/office/paperPreview';
import {
  exportRichDocumentToDocx,
  extractRichBlocksFromElement,
  richDocumentToHtml,
  type RichWordDocument,
} from '../../lib/office/richDocModel';
import {
  importOfficeFileFromBytes,
  type ImportedSpreadsheetSheet,
} from '../../lib/office/officeImporters';
import {
  computeFittedImageBox,
  readUploadedImageFile,
} from '../../lib/office/officeImageHelpers';
import { triggerBlobDownload } from '../../lib/office/officeExports';
import { PaperPreviewViewport } from './PaperPreviewViewport';

interface RichWordEditorProps {
  doc: RichWordDocument;
  docRevision: number;
  extractedTables?: ImportedSpreadsheetSheet[];
  onPrintHtml: (htmlContent: string) => void;
  onStatus: (message: string) => void;
  onError: (message: string | null) => void;
  onConvertToNd30?: (currentDoc: RichWordDocument) => void;
  onOpenTablesInExcel?: (tables: ImportedSpreadsheetSheet[], title: string) => void;
}

const FONT_OPTIONS = [
  'Times New Roman',
  'Arial',
  'Calibri',
  'Georgia',
  'Tahoma',
  'Verdana',
];

const SIZE_PT_OPTIONS = [11, 12, 13, 14, 15, 16, 18, 20];

const ACCEPT_APPEND_FILES =
  '.docx,.doc,.docm,.dotx,.odt,.rtf,.xlsx,.xlsm,.xls,.ods,.csv,.tsv,.txt,.md,.html,.htm,' +
  'application/vnd.openxmlformats-officedocument.wordprocessingml.document,' +
  'application/msword,' +
  'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,' +
  'application/vnd.ms-excel,text/csv,text/plain';

function escapeHtmlBasic(str: string): string {
  return str
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

export const RichWordEditor: React.FC<RichWordEditorProps> = ({
  doc,
  docRevision,
  extractedTables = [],
  onPrintHtml,
  onStatus,
  onError,
  onConvertToNd30,
  onOpenTablesInExcel,
}) => {
  const editorRef = useRef<HTMLDivElement | null>(null);
  const latestHtmlRef = useRef<string>('');
  const appendFileInputRef = useRef<HTMLInputElement>(null);
  const imageInputRef = useRef<HTMLInputElement>(null);
  const selectedImgRef = useRef<HTMLImageElement | null>(null);
  const selectedDividerRef = useRef<HTMLElement | null>(null);
  const activeTableRef = useRef<HTMLTableElement | null>(null);

  const [exportFileName, setExportFileName] = useState<string>(() =>
    doc.fileName.replace(/\.[^.]+$/, '') || doc.title || 'Van_ban'
  );
  const [activeFont, setActiveFont] = useState<string>(doc.defaultFontFamily || 'Times New Roman');
  const [activeSizePt, setActiveSizePt] = useState<number>(doc.defaultFontSizePt || 14);
  const [isExporting, setIsExporting] = useState<boolean>(false);
  const [selectedImgState, setSelectedImgState] = useState<{
    widthPx: number;
    align: 'left' | 'center' | 'right';
    alt: string;
  } | null>(null);
  const [selectedDividerState, setSelectedDividerState] = useState<{
    style: 'solid' | 'dashed' | 'double';
    widthPct: number;
    thicknessPt: number;
    color: string;
  } | null>(null);
  const [activeTableState, setActiveTableState] = useState<{
    rowIndex: number;
    colIndex: number;
    rowCount: number;
    colCount: number;
    bordered: boolean;
  } | null>(null);

  const clearSelectedImageHighlight = () => {
    if (selectedImgRef.current) {
      selectedImgRef.current.style.outline = '';
      selectedImgRef.current.style.outlineOffset = '';
      selectedImgRef.current = null;
    }
    setSelectedImgState(null);
  };

  const clearSelectedDividerHighlight = () => {
    if (selectedDividerRef.current) {
      selectedDividerRef.current.style.outline = '';
      selectedDividerRef.current.style.backgroundColor = '';
      selectedDividerRef.current = null;
    }
    setSelectedDividerState(null);
  };

  const clearActiveTableHighlight = () => {
    if (activeTableRef.current) {
      activeTableRef.current.style.outline = '';
      activeTableRef.current.style.outlineOffset = '';
      activeTableRef.current = null;
    }
    setActiveTableState(null);
  };

  const clearAllSelectionHighlights = () => {
    clearSelectedImageHighlight();
    clearSelectedDividerHighlight();
    clearActiveTableHighlight();
  };

  const syncLatestHtmlFromDom = () => {
    if (editorRef.current) {
      latestHtmlRef.current = editorRef.current.innerHTML;
    }
  };

  const attachEditorNode = (node: HTMLDivElement | null) => {
    editorRef.current = node;
    if (node && node.innerHTML === '') {
      node.innerHTML = latestHtmlRef.current || richDocumentToHtml(doc);
    }
  };

  // Sync HTML into contentEditable ONLY when a new file/revision is loaded
  useEffect(() => {
    setExportFileName(doc.fileName.replace(/\.[^.]+$/, '') || doc.title || 'Van_ban');
    setActiveFont(doc.defaultFontFamily || 'Times New Roman');
    setActiveSizePt(doc.defaultFontSizePt || 14);
    clearAllSelectionHighlights();
    const initialHtml = richDocumentToHtml(doc);
    latestHtmlRef.current = initialHtml;
    if (editorRef.current) {
      editorRef.current.innerHTML = initialHtml;
    }
  }, [doc, docRevision]);

  const buildCurrentRichDoc = (): RichWordDocument => {
    const el = editorRef.current;
    const blocks = el
      ? extractRichBlocksFromElement(el, activeFont, activeSizePt)
      : doc.blocks;
    return {
      ...doc,
      fileName: `${exportFileName.trim() || 'Van_ban'}.docx`,
      title: exportFileName.trim() || doc.title,
      defaultFontFamily: activeFont,
      defaultFontSizePt: activeSizePt,
      blocks,
    };
  };

  const execFormat = (command: string, value?: string) => {
    editorRef.current?.focus();
    try {
      document.execCommand(command, false, value);
    } catch {
      // Ignore unsupported execCommand in restricted environments
    }
  };

  const applyFontSizePt = (pt: number) => {
    setActiveSizePt(pt);
    const el = editorRef.current;
    if (!el) return;
    el.focus();
    const sel = window.getSelection();
    if (sel && sel.rangeCount > 0 && !sel.isCollapsed && el.contains(sel.anchorNode)) {
      const range = sel.getRangeAt(0);
      const span = document.createElement('span');
      span.style.fontSize = `${pt}pt`;
      try {
        range.surroundContents(span);
      } catch {
        const frag = range.extractContents();
        span.appendChild(frag);
        range.insertNode(span);
      }
      sel.removeAllRanges();
    }
  };

  const applyFontFamily = (font: string) => {
    setActiveFont(font);
    execFormat('fontName', font);
  };

  const appendHtmlBlock = (htmlSnippet: string, message: string) => {
    const el = editorRef.current;
    if (!el) return;
    const wrapper = document.createElement('div');
    wrapper.innerHTML = htmlSnippet;
    while (wrapper.firstChild) {
      el.appendChild(wrapper.firstChild);
    }
    latestHtmlRef.current = el.innerHTML;
    el.focus();
    onStatus(message);
  };

  const handleAppendParagraph = () => {
    appendHtmlBlock(
      `<p style="margin-top:4pt;margin-bottom:4pt;font-family:'${escapeHtmlBasic(activeFont)}',serif;font-size:${activeSizePt}pt;">[Nhập đoạn nội dung bổ sung tại đây]</p>`,
      'Đã thêm đoạn văn mới vào cuối tài liệu.'
    );
  };

  const handleAppendArticle = () => {
    const text = editorRef.current?.innerText ?? '';
    let maxNum = 0;
    const regex = /(?:^|\n)\s*Điều\s+(\d+)/gi;
    let match: RegExpExecArray | null = regex.exec(text);
    while (match) {
      const n = parseInt(match[1], 10);
      if (!Number.isNaN(n) && n > maxNum) maxNum = n;
      match = regex.exec(text);
    }
    const nextNum = maxNum + 1;
    appendHtmlBlock(
      `<p style="text-align:justify;text-indent:12.7mm;margin-top:4pt;margin-bottom:4pt;font-family:'${escapeHtmlBasic(activeFont)}',serif;font-size:${activeSizePt}pt;"><strong>Điều ${nextNum}.</strong> [Nhập nội dung điều khoản bổ sung]</p>`,
      `Đã bổ sung Điều ${nextNum} vào cuối văn bản.`
    );
  };

  const syncTableStateFromElement = (
    table: HTMLTableElement,
    rowIndex = 0,
    colIndex = 0
  ) => {
    if (activeTableRef.current && activeTableRef.current !== table) {
      activeTableRef.current.style.outline = '';
      activeTableRef.current.style.outlineOffset = '';
    }
    activeTableRef.current = table;
    table.style.outline = '1.5px dashed #009E8F';
    table.style.outlineOffset = '2px';

    const rows = Array.from(table.rows);
    const rowCount = rows.length;
    const colCount = rows.reduce((max, r) => Math.max(max, r.cells.length), 0);
    const bordered = table.getAttribute('data-bordered') !== 'false';
    setActiveTableState({
      rowIndex: Math.max(0, Math.min(Math.max(0, rowCount - 1), rowIndex)),
      colIndex: Math.max(0, Math.min(Math.max(0, colCount - 1), colIndex)),
      rowCount,
      colCount,
      bordered,
    });
  };

  const handleInsertTable = () => {
    const el = editorRef.current;
    if (!el) return;
    const cellStyle = `border:1px solid #334155;padding:5pt 6pt;vertical-align:top;font-family:'${escapeHtmlBasic(activeFont)}',serif;font-size:${Math.max(11, activeSizePt - 1)}pt;`;
    const tableHtml = `
      <table data-bordered="true" style="width:100%;border-collapse:collapse;margin:8pt 0;table-layout:auto;">
        <tbody>
          <tr>
            <td style="${cellStyle}background-color:#F1F5F9;"><strong>STT</strong></td>
            <td style="${cellStyle}background-color:#F1F5F9;"><strong>Nội dung</strong></td>
            <td style="${cellStyle}background-color:#F1F5F9;"><strong>Ghi chú</strong></td>
          </tr>
          <tr>
            <td style="${cellStyle}">1</td>
            <td style="${cellStyle}">Nhập dữ liệu</td>
            <td style="${cellStyle}"></td>
          </tr>
          <tr>
            <td style="${cellStyle}">2</td>
            <td style="${cellStyle}">Nhập dữ liệu</td>
            <td style="${cellStyle}"></td>
          </tr>
        </tbody>
      </table>
    `;
    const wrapper = document.createElement('div');
    wrapper.innerHTML = tableHtml.trim();
    const insertedTable = wrapper.querySelector('table');
    if (insertedTable) {
      el.appendChild(insertedTable);
      const spacer = document.createElement('p');
      spacer.innerHTML = '<br/>';
      el.appendChild(spacer);
      clearSelectedImageHighlight();
      clearSelectedDividerHighlight();
      syncTableStateFromElement(insertedTable, 0, 0);
    }
    onStatus('Đã chèn bảng mới 3×3. Dùng thanh điều khiển bảng phía trên để tăng/giảm dòng, cột.');
  };

  const applyDividerVisuals = (
    container: HTMLElement,
    style: 'solid' | 'dashed' | 'double',
    widthPct: number,
    thicknessPt: number,
    color: string
  ) => {
    container.setAttribute('data-word-divider', 'true');
    container.setAttribute('data-line-style', style);
    container.setAttribute('data-line-width', String(widthPct));
    container.setAttribute('data-line-thick', String(thicknessPt));
    container.setAttribute('data-line-color', color);
    const hr = container.querySelector('hr');
    if (hr) {
      const effectivePt = style === 'double' ? Math.max(3, thicknessPt * 2) : thicknessPt;
      hr.style.border = 'none';
      hr.style.borderTop = `${effectivePt}pt ${style} ${color}`;
      hr.style.width = `${widthPct}%`;
      hr.style.margin = '0 auto';
      hr.style.pointerEvents = 'none';
    }
  };

  const selectDividerElement = (divEl: HTMLElement) => {
    clearSelectedImageHighlight();
    clearActiveTableHighlight();
    if (selectedDividerRef.current && selectedDividerRef.current !== divEl) {
      selectedDividerRef.current.style.outline = '';
      selectedDividerRef.current.style.backgroundColor = '';
    }
    selectedDividerRef.current = divEl;
    divEl.style.outline = '1.5px solid #009E8F';
    divEl.style.backgroundColor = 'rgba(0, 158, 143, 0.06)';

    const rawStyle = divEl.getAttribute('data-line-style');
    const style: 'solid' | 'dashed' | 'double' =
      rawStyle === 'dashed' || rawStyle === 'double' ? rawStyle : 'solid';
    const widthPct = Math.max(20, Math.min(100, Number(divEl.getAttribute('data-line-width')) || 100));
    const thicknessPt = Math.max(0.5, Math.min(6, Number(divEl.getAttribute('data-line-thick')) || 1.5));
    const color = divEl.getAttribute('data-line-color') || '#000000';
    setSelectedDividerState({ style, widthPct, thicknessPt, color });
  };

  const handleInsertDivider = () => {
    const el = editorRef.current;
    if (!el) return;
    const divEl = document.createElement('div');
    divEl.setAttribute('contenteditable', 'false');
    divEl.style.margin = '10pt 0';
    divEl.style.padding = '4px 0';
    divEl.style.cursor = 'pointer';
    const hr = document.createElement('hr');
    divEl.appendChild(hr);
    applyDividerVisuals(divEl, 'solid', 100, 1.5, '#000000');

    const sel = window.getSelection();
    let insertedAtCursor = false;
    if (sel && sel.rangeCount > 0 && el.contains(sel.anchorNode)) {
      let node: Node | null = sel.anchorNode;
      while (node && node.parentNode !== el) {
        node = node.parentNode;
      }
      if (node && node.parentNode === el) {
        el.insertBefore(divEl, node.nextSibling);
        insertedAtCursor = true;
      }
    }
    if (!insertedAtCursor) {
      el.appendChild(divEl);
    }
    if (!divEl.nextSibling) {
      const p = document.createElement('p');
      p.innerHTML = '<br/>';
      el.appendChild(p);
    }
    selectDividerElement(divEl);
    onStatus('Đã chèn đường kẻ ngang vào văn bản Word. Chọn kiểu nét, độ rộng hoặc màu ở thanh phía trên.');
  };

  const handleUpdateSelectedDivider = (
    patch: Partial<{ style: 'solid' | 'dashed' | 'double'; widthPct: number; thicknessPt: number; color: string }>
  ) => {
    const divEl = selectedDividerRef.current;
    if (!divEl || !selectedDividerState) return;
    const next = { ...selectedDividerState, ...patch };
    applyDividerVisuals(divEl, next.style, next.widthPct, next.thicknessPt, next.color);
    setSelectedDividerState(next);
  };

  const handleDeleteSelectedDivider = () => {
    const divEl = selectedDividerRef.current;
    if (!divEl) return;
    divEl.remove();
    selectedDividerRef.current = null;
    setSelectedDividerState(null);
    onStatus('Đã xóa đường kẻ khỏi văn bản Word.');
  };

  const handleTableAddRow = () => {
    const table = activeTableRef.current;
    if (!table || !activeTableState) return;
    const rows = Array.from(table.rows);
    const refRow = rows[activeTableState.rowIndex] ?? rows[rows.length - 1];
    const colCount = Math.max(1, activeTableState.colCount);
    const insertIdx = Math.min(rows.length, activeTableState.rowIndex + 1);
    const tbody = refRow?.parentElement?.tagName.toLowerCase() === 'tbody'
      ? (refRow.parentElement as HTMLTableSectionElement)
      : table.tBodies[0] ?? table;
    const newRow = document.createElement('tr');
    const defaultBorder = activeTableState.bordered ? 'border:1px solid #334155;' : 'border:none;';
    for (let c = 0; c < colCount; c++) {
      const td = document.createElement('td');
      const sourceCell = refRow?.cells[c] ?? refRow?.cells[0];
      if (sourceCell && sourceCell.getAttribute('style')) {
        td.setAttribute('style', sourceCell.getAttribute('style')!.replace(/background-color\s*:[^;]+;?/gi, ''));
      } else {
        td.setAttribute('style', `${defaultBorder}padding:4pt 6pt;vertical-align:top;`);
      }
      td.innerHTML = '<br/>';
      newRow.appendChild(td);
    }
    if (refRow && refRow.parentElement === tbody) {
      tbody.insertBefore(newRow, refRow.nextSibling);
    } else {
      tbody.appendChild(newRow);
    }
    syncTableStateFromElement(table, insertIdx, activeTableState.colIndex);
    onStatus(`Đã thêm 1 dòng vào bảng (${table.rows.length} dòng × ${colCount} cột).`);
  };

  const handleTableRemoveRow = () => {
    const table = activeTableRef.current;
    if (!table || !activeTableState || table.rows.length <= 1) return;
    const targetIdx = Math.max(0, Math.min(table.rows.length - 1, activeTableState.rowIndex));
    table.deleteRow(targetIdx);
    const nextIdx = Math.min(targetIdx, table.rows.length - 1);
    syncTableStateFromElement(table, nextIdx, activeTableState.colIndex);
    onStatus(`Đã giảm 1 dòng (còn ${table.rows.length} dòng × ${activeTableState.colCount} cột).`);
  };

  const handleTableAddCol = () => {
    const table = activeTableRef.current;
    if (!table || !activeTableState) return;
    const rows = Array.from(table.rows);
    const insertCol = activeTableState.colIndex + 1;
    const defaultBorder = activeTableState.bordered ? 'border:1px solid #334155;' : 'border:none;';
    rows.forEach((row, rIdx) => {
      const refCell = row.cells[activeTableState.colIndex] ?? row.cells[row.cells.length - 1];
      const tag = refCell?.tagName.toLowerCase() === 'th' ? 'th' : 'td';
      const cell = document.createElement(tag);
      if (refCell && refCell.getAttribute('style')) {
        cell.setAttribute('style', refCell.getAttribute('style')!);
      } else {
        cell.setAttribute('style', `${defaultBorder}padding:4pt 6pt;vertical-align:top;`);
      }
      cell.innerHTML = rIdx === 0 ? `<strong>Cột ${row.cells.length + 1}</strong>` : '<br/>';
      if (refCell && refCell.nextSibling) {
        row.insertBefore(cell, refCell.nextSibling);
      } else {
        row.appendChild(cell);
      }
    });
    syncTableStateFromElement(table, activeTableState.rowIndex, insertCol);
    onStatus(`Đã thêm 1 cột vào bảng (${table.rows.length} dòng × ${activeTableState.colCount + 1} cột).`);
  };

  const handleTableRemoveCol = () => {
    const table = activeTableRef.current;
    if (!table || !activeTableState || activeTableState.colCount <= 1) return;
    const targetCol = activeTableState.colIndex;
    Array.from(table.rows).forEach((row) => {
      if (row.cells.length > 1) {
        const idx = Math.min(targetCol, row.cells.length - 1);
        row.deleteCell(idx);
      }
    });
    const nextCols = Array.from(table.rows).reduce((m, r) => Math.max(m, r.cells.length), 1);
    syncTableStateFromElement(table, activeTableState.rowIndex, Math.min(targetCol, nextCols - 1));
    onStatus(`Đã giảm 1 cột (còn ${table.rows.length} dòng × ${nextCols} cột).`);
  };

  const handleTableToggleBorders = () => {
    const table = activeTableRef.current;
    if (!table || !activeTableState) return;
    const nextBordered = !activeTableState.bordered;
    table.setAttribute('data-bordered', nextBordered ? 'true' : 'false');
    Array.from(table.querySelectorAll('td, th')).forEach((cell) => {
      (cell as HTMLElement).style.border = nextBordered ? '1px solid #334155' : 'none';
    });
    syncTableStateFromElement(table, activeTableState.rowIndex, activeTableState.colIndex);
    onStatus(nextBordered ? 'Đã bật kẻ khung bảng.' : 'Đã ẩn khung viền bảng.');
  };

  const handleDeleteActiveTable = () => {
    const table = activeTableRef.current;
    if (!table) return;
    table.remove();
    activeTableRef.current = null;
    setActiveTableState(null);
    onStatus('Đã xóa bảng khỏi văn bản Word.');
  };

  const handleAppendFromFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    onError(null);
    try {
      const bytes = new Uint8Array(await file.arrayBuffer());
      const res = await importOfficeFileFromBytes(bytes, file.name);
      if (res.kind === 'document') {
        const html = richDocumentToHtml(res.document.richDoc);
        appendHtmlBlock(html, `Đã chèn bổ sung nội dung từ "${file.name}" giữ nguyên định dạng.`);
      } else {
        // Convert first sheet of imported Excel/CSV into a real editable table inside Word!
        const sheet = res.workbook.sheets[0];
        const allRows = sheet.grid
          ? sheet.grid.map((r) => r.map((c) => c.value))
          : [sheet.headers, ...sheet.rows];
        const cellStyle = `border:1px solid #334155;padding:4pt 6pt;vertical-align:top;font-size:${Math.max(11, activeSizePt - 1)}pt;`;
        const rowsHtml = allRows
          .map(
            (r, rIdx) =>
              `<tr>${r
                .map(
                  (cell) =>
                    `<td style="${cellStyle}${rIdx === 0 ? 'background-color:#F1F5F9;font-weight:700;' : ''}">${escapeHtmlBasic(cell)}</td>`
                )
                .join('')}</tr>`
          )
          .join('');
        appendHtmlBlock(
          `<table data-bordered="true" style="width:100%;border-collapse:collapse;margin:8pt 0;"><tbody>${rowsHtml}</tbody></table>`,
          `Đã chèn bảng dữ liệu từ "${file.name}" (${allRows.length} dòng) vào tài liệu Word.`
        );
      }
    } catch (err) {
      onError(err instanceof Error ? err.message : 'Không thể đọc tệp để chèn bổ sung.');
    }
  };

  const selectImageElement = (img: HTMLImageElement) => {
    if (selectedImgRef.current && selectedImgRef.current !== img) {
      selectedImgRef.current.style.outline = '';
      selectedImgRef.current.style.outlineOffset = '';
    }
    selectedImgRef.current = img;
    img.style.outline = '2px solid #009E8F';
    img.style.outlineOffset = '2px';

    const parent = img.closest('p, div') as HTMLElement | null;
    const rawAlign = parent?.style.textAlign;
    const align: 'left' | 'center' | 'right' =
      rawAlign === 'left' || rawAlign === 'right' ? rawAlign : 'center';
    const currentWidth = Math.max(
      80,
      Math.min(
        600,
        Math.round(parseFloat(img.style.width) || img.getBoundingClientRect().width || img.naturalWidth || 340)
      )
    );
    setSelectedImgState({
      widthPx: currentWidth,
      align,
      alt: img.getAttribute('alt') || 'Ảnh chèn',
    });
  };

  const detectSelectionContext = (target: HTMLElement | null) => {
    if (!target || !editorRef.current?.contains(target)) return;

    if (target.tagName.toLowerCase() === 'img') {
      clearSelectedDividerHighlight();
      clearActiveTableHighlight();
      selectImageElement(target as HTMLImageElement);
      return;
    }

    const dividerEl = target.closest('[data-word-divider="true"]') as HTMLElement | null;
    if (dividerEl && editorRef.current.contains(dividerEl)) {
      selectDividerElement(dividerEl);
      return;
    }

    clearSelectedImageHighlight();
    clearSelectedDividerHighlight();

    const cellEl = target.closest('td, th') as HTMLTableCellElement | null;
    const tableEl = target.closest('table') as HTMLTableElement | null;
    if (tableEl && editorRef.current.contains(tableEl)) {
      const rowEl = cellEl?.closest('tr') as HTMLTableRowElement | null;
      syncTableStateFromElement(
        tableEl,
        rowEl ? rowEl.rowIndex : 0,
        cellEl ? cellEl.cellIndex : 0
      );
    } else if (activeTableRef.current) {
      clearActiveTableHighlight();
    }
  };

  const handleEditorClick = (e: React.MouseEvent<HTMLDivElement>) => {
    detectSelectionContext(e.target as HTMLElement | null);
  };

  const handleEditorKeyUp = () => {
    const sel = window.getSelection();
    if (!sel || !sel.anchorNode) return;
    const anchorEl =
      sel.anchorNode.nodeType === Node.ELEMENT_NODE
        ? (sel.anchorNode as HTMLElement)
        : sel.anchorNode.parentElement;
    if (anchorEl && anchorEl.closest('table')) {
      detectSelectionContext(anchorEl);
    }
  };

  const handleUpdateSelectedImageWidth = (widthPx: number) => {
    const img = selectedImgRef.current;
    if (!img) return;
    const clamped = Math.max(60, Math.min(600, Math.round(widthPx)));
    img.style.width = `${clamped}px`;
    img.style.height = 'auto';
    setSelectedImgState((prev) => (prev ? { ...prev, widthPx: clamped } : prev));
  };

  const handleUpdateSelectedImageAlign = (align: 'left' | 'center' | 'right') => {
    const img = selectedImgRef.current;
    if (!img) return;
    const parent = img.closest('p, div') as HTMLElement | null;
    if (parent && parent !== editorRef.current) {
      parent.style.textAlign = align;
    } else if (editorRef.current) {
      const p = document.createElement('p');
      p.setAttribute('data-word-image', 'true');
      p.style.textAlign = align;
      p.style.margin = '8pt 0';
      img.parentNode?.insertBefore(p, img);
      p.appendChild(img);
    }
    setSelectedImgState((prev) => (prev ? { ...prev, align } : prev));
  };

  const handleDeleteSelectedImage = () => {
    const img = selectedImgRef.current;
    if (!img) return;
    const parent = img.parentElement;
    if (
      parent &&
      parent !== editorRef.current &&
      (parent.textContent ?? '').trim().length === 0 &&
      parent.querySelectorAll('img').length === 1
    ) {
      parent.remove();
    } else {
      img.remove();
    }
    selectedImgRef.current = null;
    setSelectedImgState(null);
    onStatus('Đã xóa ảnh khỏi văn bản Word.');
  };

  const handleUploadWordImages = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = Array.from(e.target.files ?? []);
    e.target.value = '';
    if (files.length === 0) return;
    onError(null);

    const el = editorRef.current;
    if (!el) return;

    try {
      let lastInsertedImg: HTMLImageElement | null = null;
      for (const file of files) {
        const uploaded = await readUploadedImageFile(file, 1600);
        const fitted = computeFittedImageBox(uploaded.width, uploaded.height, 420, 420);

        const p = document.createElement('p');
        p.setAttribute('data-word-image', 'true');
        p.style.textAlign = 'center';
        p.style.margin = '8pt 0';

        const img = document.createElement('img');
        img.src = uploaded.dataUrl;
        img.alt = uploaded.name;
        img.setAttribute('data-natural-w', String(uploaded.width));
        img.setAttribute('data-natural-h', String(uploaded.height));
        img.style.width = `${fitted.width}px`;
        img.style.height = 'auto';
        img.style.maxWidth = '100%';
        img.style.display = 'inline-block';
        img.style.cursor = 'pointer';
        p.appendChild(img);

        // Insert after the current cursor block if cursor is inside editor, otherwise append at end
        const sel = window.getSelection();
        let insertedAtCursor = false;
        if (sel && sel.rangeCount > 0 && el.contains(sel.anchorNode)) {
          let node: Node | null = sel.anchorNode;
          while (node && node.parentNode !== el) {
            node = node.parentNode;
          }
          if (node && node.parentNode === el) {
            el.insertBefore(p, node.nextSibling);
            insertedAtCursor = true;
          }
        }
        if (!insertedAtCursor) {
          el.appendChild(p);
        }
        lastInsertedImg = img;
      }

      if (lastInsertedImg) {
        selectImageElement(lastInsertedImg);
      }
      onStatus(
        files.length === 1
          ? `Đã chèn ảnh "${files[0].name}" vào văn bản Word. Nhấn vào ảnh để đổi kích thước hoặc căn lề.`
          : `Đã chèn ${files.length} ảnh vào văn bản Word.`
      );
    } catch (err) {
      onError(err instanceof Error ? err.message : 'Không thể tải ảnh lên văn bản Word.');
    }
  };

  const handleExportDocx = async () => {
    setIsExporting(true);
    onError(null);
    clearAllSelectionHighlights();
    try {
      const current = buildCurrentRichDoc();
      const blob = await exportRichDocumentToDocx(current);
      const safeName = (exportFileName.trim() || 'Van_ban').replace(/\s+/g, '_');
      triggerBlobDownload(blob, `${safeName}.docx`);
      onStatus(`Đã xuất tệp Word "${safeName}.docx" giữ nguyên định dạng, đường kẻ và ảnh đã chèn.`);
    } catch (err) {
      onError(err instanceof Error ? err.message : 'Không thể xuất tệp Word (.docx).');
    } finally {
      setIsExporting(false);
    }
  };

  const handlePrint = () => {
    clearAllSelectionHighlights();
    const innerHtml = editorRef.current?.innerHTML ?? richDocumentToHtml(doc);
    const { top, right, bottom, left } = doc.marginsMm;
    const html = `
      <style>
        @page { size: A4 portrait; margin: ${top}mm ${right}mm ${bottom}mm ${left}mm; }
        body { margin: 0; }
      </style>
      <div style="width:210mm;min-height:297mm;padding:${top}mm ${right}mm ${bottom}mm ${left}mm;font-family:'${escapeHtmlBasic(activeFont)}','Times New Roman',serif;font-size:${activeSizePt}pt;line-height:1.35;color:#000000;background:#ffffff;box-sizing:border-box;">
        ${innerHtml}
      </div>
    `;
    onPrintHtml(html);
  };

  const sourceLabel = doc.sourceFormat.toUpperCase();
  const fontSummary = doc.detectedFonts[0]
    ? `${doc.detectedFonts[0]} ${doc.detectedSizePt ?? doc.defaultFontSizePt}pt`
    : `${activeFont} ${activeSizePt}pt`;

  const editorToolbarSlot = (
    <div className="min-w-0 max-w-full space-y-2 p-2 sm:space-y-2.5 sm:p-3">
      <div className="flex min-w-0 flex-col gap-1.5 lg:flex-row lg:items-center lg:justify-between lg:gap-2">
          <div className="flex min-w-0 flex-1 items-center gap-2">
            <div className="min-w-0 flex-1">
              <label htmlFor="rich-doc-filename" className="sr-only">
                Tên tệp văn bản xuất ra
              </label>
              <input
                id="rich-doc-filename"
                type="text"
                value={exportFileName}
                onChange={(e) => setExportFileName(e.target.value)}
                className="h-8 w-full rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] px-2.5 text-xs font-bold text-[#152B30] sm:h-9 sm:rounded-xl sm:px-3 sm:text-sm dark:border-[#1E353A] dark:bg-[#0D1A1E] dark:text-[#EBF7F5]"
              />
            </div>
            <span
              data-testid="rich-word-meta"
              className="hidden shrink-0 font-mono-num text-xs text-[#526C72] sm:inline dark:text-[#93B0B5]"
            >
              {sourceLabel} · {fontSummary} · Lề {Math.round(doc.marginsMm.left)}-{Math.round(doc.marginsMm.top)}mm
            </span>
          </div>

          <div className="flex items-center gap-1 overflow-x-auto pb-0.5 sm:flex-wrap sm:gap-1.5 sm:overflow-visible sm:pb-0">
            <button
              type="button"
              onClick={handleExportDocx}
              disabled={isExporting}
              data-testid="rich-word-export-docx"
              className="inline-flex min-h-[32px] shrink-0 items-center gap-1 rounded-lg bg-[#009E8F] px-2.5 text-xs font-semibold text-white whitespace-nowrap hover:bg-[#008679] disabled:opacity-60 sm:min-h-[36px] sm:gap-1.5 sm:px-3"
            >
              <Download className="h-3.5 w-3.5" aria-hidden="true" />
              <span>{isExporting ? 'Đang xuất...' : 'Xuất Word (.docx)'}</span>
            </button>
            <button
              type="button"
              onClick={handlePrint}
              className="inline-flex min-h-[32px] shrink-0 items-center gap-1 rounded-lg border border-[#DCE7E6] px-2 text-xs font-semibold whitespace-nowrap hover:bg-[#EBF5F3] sm:min-h-[36px] sm:gap-1.5 sm:px-2.5 dark:border-[#1E353A] dark:hover:bg-[#172D32]"
            >
              <Printer className="h-3.5 w-3.5" aria-hidden="true" />
              <span>In / PDF</span>
            </button>
            {onConvertToNd30 && (
              <button
                type="button"
                onClick={() => onConvertToNd30(buildCurrentRichDoc())}
                className="inline-flex min-h-[32px] shrink-0 items-center gap-1 rounded-lg border border-[#DCE7E6] px-2 text-xs font-semibold text-[#152B30] whitespace-nowrap hover:bg-[#EBF5F3] sm:min-h-[36px] sm:gap-1.5 sm:px-2.5 dark:border-[#1E353A] dark:text-[#EBF7F5] dark:hover:bg-[#172D32]"
              >
                <FileText className="h-3.5 w-3.5" aria-hidden="true" />
                <span>Khung NĐ 30</span>
              </button>
            )}
            {extractedTables.length > 0 && onOpenTablesInExcel && (
              <button
                type="button"
                onClick={() => onOpenTablesInExcel(extractedTables, exportFileName)}
                className="inline-flex min-h-[32px] shrink-0 items-center gap-1 rounded-lg border border-[#DCE7E6] px-2 text-xs font-semibold text-[#152B30] whitespace-nowrap hover:bg-[#EBF5F3] sm:min-h-[36px] sm:gap-1.5 sm:px-2.5 dark:border-[#1E353A] dark:text-[#EBF7F5] dark:hover:bg-[#172D32]"
              >
                <Table2 className="h-3.5 w-3.5" aria-hidden="true" />
                <span>Mở {extractedTables.length} bảng Excel</span>
              </button>
            )}
          </div>
        </div>

        {doc.warningMessage && (
          <p className="rounded-lg border border-[#D97706]/35 bg-[#FEF3C7]/60 px-2.5 py-1.5 text-[11px] text-[#92400E] sm:rounded-xl sm:px-3 sm:py-2 sm:text-xs dark:bg-[#3B2608]/50 dark:text-[#FCD34D]">
            {doc.warningMessage}
          </p>
        )}

        {/* Rich Text Formatting & Direct Append Toolbar */}
        <div className="flex items-center gap-1 overflow-x-auto border-t border-[#E6EFEF] pt-1.5 pb-0.5 sm:flex-wrap sm:gap-1.5 sm:overflow-visible sm:pt-2 sm:pb-0 dark:border-[#1B3136]">
          <select
            aria-label="Chọn phông chữ"
            value={FONT_OPTIONS.includes(activeFont) ? activeFont : 'Times New Roman'}
            onChange={(e) => applyFontFamily(e.target.value)}
            className="h-7 shrink-0 rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] px-1.5 text-[11px] font-medium text-[#152B30] sm:h-8 sm:px-2 sm:text-xs dark:border-[#1E353A] dark:bg-[#0D1A1E] dark:text-[#EBF7F5]"
          >
            {FONT_OPTIONS.map((f) => (
              <option key={f} value={f}>
                {f}
              </option>
            ))}
          </select>

          <select
            aria-label="Chọn cỡ chữ (pt)"
            value={SIZE_PT_OPTIONS.includes(Math.round(activeSizePt)) ? Math.round(activeSizePt) : 14}
            onChange={(e) => applyFontSizePt(Number(e.target.value))}
            className="h-7 shrink-0 rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] px-1.5 font-mono-num text-[11px] font-semibold text-[#152B30] sm:h-8 sm:px-2 sm:text-xs dark:border-[#1E353A] dark:bg-[#0D1A1E] dark:text-[#EBF7F5]"
          >
            {SIZE_PT_OPTIONS.map((sz) => (
              <option key={sz} value={sz}>
                {sz}pt
              </option>
            ))}
          </select>

          <div className="inline-flex shrink-0 items-center rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] p-0.5 dark:border-[#1E353A] dark:bg-[#0D1A1E]">
            <button
              type="button"
              onMouseDown={(e) => e.preventDefault()}
              onClick={() => execFormat('bold')}
              aria-label="In đậm"
              title="In đậm"
              className="flex h-7 w-7 items-center justify-center rounded hover:bg-white sm:h-8 sm:w-8 dark:hover:bg-[#172D32]"
            >
              <Bold className="h-3.5 w-3.5" aria-hidden="true" />
            </button>
            <button
              type="button"
              onMouseDown={(e) => e.preventDefault()}
              onClick={() => execFormat('italic')}
              aria-label="In nghiêng"
              title="In nghiêng"
              className="flex h-7 w-7 items-center justify-center rounded hover:bg-white sm:h-8 sm:w-8 dark:hover:bg-[#172D32]"
            >
              <Italic className="h-3.5 w-3.5" aria-hidden="true" />
            </button>
            <button
              type="button"
              onMouseDown={(e) => e.preventDefault()}
              onClick={() => execFormat('underline')}
              aria-label="Gạch chân"
              title="Gạch chân"
              className="flex h-7 w-7 items-center justify-center rounded hover:bg-white sm:h-8 sm:w-8 dark:hover:bg-[#172D32]"
            >
              <Underline className="h-3.5 w-3.5" aria-hidden="true" />
            </button>
          </div>

          <div className="inline-flex shrink-0 items-center rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] p-0.5 dark:border-[#1E353A] dark:bg-[#0D1A1E]">
            <button
              type="button"
              onMouseDown={(e) => e.preventDefault()}
              onClick={() => execFormat('justifyLeft')}
              aria-label="Căn trái"
              title="Căn trái"
              className="flex h-7 w-7 items-center justify-center rounded hover:bg-white sm:h-8 sm:w-8 dark:hover:bg-[#172D32]"
            >
              <AlignLeft className="h-3.5 w-3.5" aria-hidden="true" />
            </button>
            <button
              type="button"
              onMouseDown={(e) => e.preventDefault()}
              onClick={() => execFormat('justifyCenter')}
              aria-label="Căn giữa"
              title="Căn giữa"
              className="flex h-7 w-7 items-center justify-center rounded hover:bg-white sm:h-8 sm:w-8 dark:hover:bg-[#172D32]"
            >
              <AlignCenter className="h-3.5 w-3.5" aria-hidden="true" />
            </button>
            <button
              type="button"
              onMouseDown={(e) => e.preventDefault()}
              onClick={() => execFormat('justifyRight')}
              aria-label="Căn phải"
              title="Căn phải"
              className="flex h-7 w-7 items-center justify-center rounded hover:bg-white sm:h-8 sm:w-8 dark:hover:bg-[#172D32]"
            >
              <AlignRight className="h-3.5 w-3.5" aria-hidden="true" />
            </button>
            <button
              type="button"
              onMouseDown={(e) => e.preventDefault()}
              onClick={() => execFormat('justifyFull')}
              aria-label="Căn đều hai bên"
              title="Căn đều"
              className="flex h-7 w-7 items-center justify-center rounded hover:bg-white sm:h-8 sm:w-8 dark:hover:bg-[#172D32]"
            >
              <AlignJustify className="h-3.5 w-3.5" aria-hidden="true" />
            </button>
            <button
              type="button"
              onMouseDown={(e) => e.preventDefault()}
              onClick={() => execFormat('insertUnorderedList')}
              aria-label="Danh sách gạch đầu dòng"
              title="Danh sách"
              className="flex h-7 w-7 items-center justify-center rounded hover:bg-white sm:h-8 sm:w-8 dark:hover:bg-[#172D32]"
            >
              <List className="h-3.5 w-3.5" aria-hidden="true" />
            </button>
          </div>

          <div className="flex shrink-0 items-center gap-1 sm:ml-auto sm:flex-wrap sm:gap-1.5">
            <button
              type="button"
              onClick={handleAppendParagraph}
              data-testid="rich-append-para-btn"
              className="inline-flex min-h-[30px] shrink-0 items-center gap-1 rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] px-2 text-[11px] font-semibold text-[#152B30] whitespace-nowrap hover:border-[#009E8F] sm:min-h-[32px] sm:px-2.5 sm:text-xs dark:border-[#1E353A] dark:bg-[#0D1A1E] dark:text-[#EBF7F5]"
            >
              <FilePlus2 className="h-3.5 w-3.5" aria-hidden="true" />
              <span>+ Đoạn</span>
            </button>
            <button
              type="button"
              onClick={handleAppendArticle}
              data-testid="rich-append-article-btn"
              className="inline-flex min-h-[30px] shrink-0 items-center gap-1 rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] px-2 text-[11px] font-semibold text-[#152B30] whitespace-nowrap hover:border-[#009E8F] sm:min-h-[32px] sm:px-2.5 sm:text-xs dark:border-[#1E353A] dark:bg-[#0D1A1E] dark:text-[#EBF7F5]"
            >
              <span>+ Điều</span>
            </button>
            <button
              type="button"
              onClick={handleInsertTable}
              data-testid="rich-insert-table-btn"
              className="inline-flex min-h-[30px] shrink-0 items-center gap-1 rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] px-2 text-[11px] font-semibold text-[#152B30] whitespace-nowrap hover:border-[#009E8F] sm:min-h-[32px] sm:px-2.5 sm:text-xs dark:border-[#1E353A] dark:bg-[#0D1A1E] dark:text-[#EBF7F5]"
            >
              <Table2 className="h-3.5 w-3.5" aria-hidden="true" />
              <span>+ Bảng</span>
            </button>
            <button
              type="button"
              onClick={handleInsertDivider}
              data-testid="rich-insert-divider-btn"
              className="inline-flex min-h-[30px] shrink-0 items-center gap-1 rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] px-2 text-[11px] font-semibold text-[#152B30] whitespace-nowrap hover:border-[#009E8F] sm:min-h-[32px] sm:px-2.5 sm:text-xs dark:border-[#1E353A] dark:bg-[#0D1A1E] dark:text-[#EBF7F5]"
            >
              <Minus className="h-3.5 w-3.5" aria-hidden="true" />
              <span>+ Đường kẻ</span>
            </button>
            <button
              type="button"
              onClick={() => imageInputRef.current?.click()}
              data-testid="rich-insert-image-btn"
              className="inline-flex min-h-[30px] shrink-0 items-center gap-1 rounded-lg border border-[#009E8F]/40 bg-[#EBF5F3] px-2 text-[11px] font-semibold text-[#007A6E] whitespace-nowrap hover:bg-[#DCEFED] sm:min-h-[32px] sm:px-2.5 sm:text-xs dark:border-[#22D7BE]/40 dark:bg-[#172D32] dark:text-[#22D7BE]"
            >
              <ImagePlus className="h-3.5 w-3.5" aria-hidden="true" />
              <span>+ Ảnh</span>
            </button>
            <input
              ref={imageInputRef}
              type="file"
              accept="image/*"
              multiple
              onChange={handleUploadWordImages}
              data-testid="rich-insert-image-input"
              className="hidden"
              aria-label="Tải ảnh lên để chèn vào văn bản Word"
            />
            <button
              type="button"
              onClick={() => appendFileInputRef.current?.click()}
              data-testid="rich-append-file-btn"
              className="inline-flex min-h-[30px] shrink-0 items-center gap-1 rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] px-2 text-[11px] font-semibold text-[#152B30] whitespace-nowrap hover:border-[#009E8F] sm:min-h-[32px] sm:px-2.5 sm:text-xs dark:border-[#1E353A] dark:bg-[#0D1A1E] dark:text-[#EBF7F5]"
            >
              <FileUp className="h-3.5 w-3.5" aria-hidden="true" />
              <span>Chèn file</span>
            </button>
            <input
              ref={appendFileInputRef}
              type="file"
              accept={ACCEPT_APPEND_FILES}
              onChange={handleAppendFromFile}
              data-testid="rich-append-file-input"
              className="hidden"
              aria-label="Chèn bổ sung nội dung từ tệp Word, Excel hoặc text vào tài liệu hiện tại"
            />
          </div>
        </div>

        {/* Selected Image Quick Resize & Alignment Bar */}
        {selectedImgState && (
          <div
            data-testid="rich-image-controls"
            className="flex flex-wrap items-center gap-2 rounded-xl border border-[#009E8F]/40 bg-[#EBF5F3] px-2.5 py-2 text-xs dark:border-[#22D7BE]/40 dark:bg-[#14292E]"
          >
            <span className="max-w-[130px] truncate font-semibold text-[#007A6E] dark:text-[#22D7BE]">
              Ảnh: {selectedImgState.alt}
            </span>
            <label className="flex min-w-[140px] flex-1 items-center gap-2">
              <span className="shrink-0 font-mono-num text-[11px] font-semibold text-[#314A50] dark:text-[#C4D8DC]">
                Rộng {selectedImgState.widthPx}px
              </span>
              <input
                type="range"
                min={80}
                max={600}
                step={10}
                value={selectedImgState.widthPx}
                onChange={(e) => handleUpdateSelectedImageWidth(Number(e.target.value))}
                aria-label="Chỉnh chiều rộng ảnh trong Word"
                className="pb-slider w-full"
              />
            </label>
            <div className="inline-flex items-center gap-0.5 rounded-lg border border-[#DCE7E6] bg-white p-0.5 dark:border-[#1E353A] dark:bg-[#101F23]">
              {(
                [
                  ['30%', 180],
                  ['55%', 320],
                  ['80%', 470],
                  ['100%', 580],
                ] as const
              ).map(([label, px]) => (
                <button
                  key={label}
                  type="button"
                  onClick={() => handleUpdateSelectedImageWidth(px)}
                  className="rounded px-1.5 py-0.5 font-mono-num text-[10px] font-semibold text-[#314A50] hover:bg-[#EBF5F3] dark:text-[#C4D8DC] dark:hover:bg-[#172D32]"
                >
                  {label}
                </button>
              ))}
            </div>
            <div className="inline-flex items-center gap-0.5 rounded-lg border border-[#DCE7E6] bg-white p-0.5 dark:border-[#1E353A] dark:bg-[#101F23]">
              {(
                [
                  ['left', 'Căn trái ảnh', AlignLeft],
                  ['center', 'Căn giữa ảnh', AlignCenter],
                  ['right', 'Căn phải ảnh', AlignRight],
                ] as const
              ).map(([val, label, Icon]) => (
                <button
                  key={val}
                  type="button"
                  onClick={() => handleUpdateSelectedImageAlign(val)}
                  aria-label={label}
                  aria-pressed={selectedImgState.align === val}
                  className={`flex h-6 w-6 items-center justify-center rounded ${
                    selectedImgState.align === val
                      ? 'bg-[#009E8F] text-white'
                      : 'text-[#526C72] hover:bg-[#EBF5F3] dark:text-[#93B0B5]'
                  }`}
                >
                  <Icon className="h-3.5 w-3.5" aria-hidden="true" />
                </button>
              ))}
            </div>
            <button
              type="button"
              onClick={handleDeleteSelectedImage}
              data-testid="rich-delete-image-btn"
              className="inline-flex min-h-[26px] items-center gap-1 rounded-lg border border-[#DC3545]/40 bg-white px-2 text-[11px] font-semibold text-[#DC3545] hover:bg-[#DC3545]/10 dark:bg-[#101F23]"
            >
              <Trash2 className="h-3 w-3" aria-hidden="true" />
              <span>Xóa ảnh</span>
            </button>
            <button
              type="button"
              onClick={clearSelectedImageHighlight}
              aria-label="Đóng thanh chỉnh ảnh"
              className="flex h-6 w-6 items-center justify-center rounded text-[#526C72] hover:text-[#152B30] dark:text-[#93B0B5]"
            >
              <X className="h-3.5 w-3.5" aria-hidden="true" />
            </button>
          </div>
        )}

        {/* Selected Divider Quick Style & Width Bar */}
        {selectedDividerState && (
          <div
            data-testid="rich-divider-controls"
            className="flex flex-wrap items-center gap-2 rounded-xl border border-[#009E8F]/40 bg-[#EBF5F3] px-2.5 py-2 text-xs dark:border-[#22D7BE]/40 dark:bg-[#14292E]"
          >
            <span className="font-semibold text-[#007A6E] dark:text-[#22D7BE]">
              Đường kẻ
            </span>
            <div className="inline-flex items-center gap-0.5 rounded-lg border border-[#DCE7E6] bg-white p-0.5 dark:border-[#1E353A] dark:bg-[#101F23]">
              {(
                [
                  ['solid', 'Nét liền'],
                  ['dashed', 'Nét đứt'],
                  ['double', 'Nét đôi'],
                ] as const
              ).map(([st, label]) => (
                <button
                  key={st}
                  type="button"
                  onClick={() => handleUpdateSelectedDivider({ style: st })}
                  className={`rounded px-2 py-0.5 text-[11px] font-semibold ${
                    selectedDividerState.style === st
                      ? 'bg-[#009E8F] text-white'
                      : 'text-[#314A50] hover:bg-[#EBF5F3] dark:text-[#C4D8DC]'
                  }`}
                >
                  {label}
                </button>
              ))}
            </div>
            <div className="inline-flex items-center gap-0.5 rounded-lg border border-[#DCE7E6] bg-white p-0.5 dark:border-[#1E353A] dark:bg-[#101F23]">
              {[30, 55, 80, 100].map((pct) => (
                <button
                  key={pct}
                  type="button"
                  onClick={() => handleUpdateSelectedDivider({ widthPct: pct })}
                  className={`rounded px-1.5 py-0.5 font-mono-num text-[10.5px] font-semibold ${
                    selectedDividerState.widthPct === pct
                      ? 'bg-[#009E8F] text-white'
                      : 'text-[#314A50] hover:bg-[#EBF5F3] dark:text-[#C4D8DC]'
                  }`}
                >
                  {pct}%
                </button>
              ))}
            </div>
            <div className="inline-flex items-center gap-0.5 rounded-lg border border-[#DCE7E6] bg-white p-0.5 dark:border-[#1E353A] dark:bg-[#101F23]">
              {[1, 2, 3].map((pt) => (
                <button
                  key={pt}
                  type="button"
                  onClick={() => handleUpdateSelectedDivider({ thicknessPt: pt })}
                  className={`rounded px-1.5 py-0.5 font-mono-num text-[10.5px] font-semibold ${
                    Math.round(selectedDividerState.thicknessPt) === pt
                      ? 'bg-[#009E8F] text-white'
                      : 'text-[#314A50] hover:bg-[#EBF5F3] dark:text-[#C4D8DC]'
                  }`}
                >
                  {pt}pt
                </button>
              ))}
            </div>
            <input
              type="color"
              value={selectedDividerState.color}
              onChange={(e) => handleUpdateSelectedDivider({ color: e.target.value })}
              aria-label="Màu đường kẻ Word"
              className="h-6 w-8 cursor-pointer rounded border border-[#DCE7E6] bg-white p-0.5 dark:border-[#1E353A] dark:bg-[#101F23]"
            />
            <button
              type="button"
              onClick={handleDeleteSelectedDivider}
              data-testid="rich-delete-divider-btn"
              className="inline-flex min-h-[26px] items-center gap-1 rounded-lg border border-[#DC3545]/40 bg-white px-2 text-[11px] font-semibold text-[#DC3545] hover:bg-[#DC3545]/10 dark:bg-[#101F23]"
            >
              <Trash2 className="h-3 w-3" aria-hidden="true" />
              <span>Xóa kẻ</span>
            </button>
            <button
              type="button"
              onClick={clearSelectedDividerHighlight}
              aria-label="Đóng thanh chỉnh đường kẻ"
              className="flex h-6 w-6 items-center justify-center rounded text-[#526C72] hover:text-[#152B30] dark:text-[#93B0B5]"
            >
              <X className="h-3.5 w-3.5" aria-hidden="true" />
            </button>
          </div>
        )}

        {/* Active Table Row/Column Control Bar (works on BOTH newly created and imported Word tables) */}
        {activeTableState && (
          <div
            data-testid="rich-table-controls"
            className="flex flex-wrap items-center gap-1.5 sm:gap-2 rounded-xl border border-[#009E8F]/40 bg-[#EBF5F3] px-2.5 py-2 text-xs dark:border-[#22D7BE]/40 dark:bg-[#14292E]"
          >
            <span
              data-testid="rich-table-dimensions"
              className="font-mono-num font-semibold text-[#007A6E] dark:text-[#22D7BE]"
            >
              Bảng: {activeTableState.rowCount} dòng × {activeTableState.colCount} cột
            </span>

            {/* Row -/+ Stepper */}
            <div className="inline-flex items-center rounded-lg border border-[#DCE7E6] bg-white p-0.5 dark:border-[#1E353A] dark:bg-[#101F23]">
              <button
                type="button"
                onClick={handleTableRemoveRow}
                disabled={activeTableState.rowCount <= 1}
                data-testid="rich-table-remove-row-btn"
                title="Giảm 1 dòng tại vị trí đang chọn"
                className="inline-flex min-h-[24px] items-center gap-0.5 rounded px-1.5 text-[11px] font-semibold text-[#314A50] hover:bg-[#FEE2E2] hover:text-[#DC3545] disabled:opacity-35 dark:text-[#C4D8DC]"
              >
                <Minus className="h-3 w-3" aria-hidden="true" />
                <span>Dòng</span>
              </button>
              <span className="px-1 font-mono-num text-[11px] font-bold text-[#152B30] dark:text-[#EBF7F5]">
                {activeTableState.rowCount}
              </span>
              <button
                type="button"
                onClick={handleTableAddRow}
                data-testid="rich-table-add-row-btn"
                title="Tăng thêm 1 dòng ngay dưới dòng đang chọn"
                className="inline-flex min-h-[24px] items-center gap-0.5 rounded px-1.5 text-[11px] font-semibold text-[#007A6E] hover:bg-[#EBF5F3] dark:text-[#22D7BE] dark:hover:bg-[#172D32]"
              >
                <Plus className="h-3 w-3" aria-hidden="true" />
                <span>Dòng</span>
              </button>
            </div>

            {/* Column -/+ Stepper */}
            <div className="inline-flex items-center rounded-lg border border-[#DCE7E6] bg-white p-0.5 dark:border-[#1E353A] dark:bg-[#101F23]">
              <button
                type="button"
                onClick={handleTableRemoveCol}
                disabled={activeTableState.colCount <= 1}
                data-testid="rich-table-remove-col-btn"
                title="Giảm 1 cột tại vị trí đang chọn"
                className="inline-flex min-h-[24px] items-center gap-0.5 rounded px-1.5 text-[11px] font-semibold text-[#314A50] hover:bg-[#FEE2E2] hover:text-[#DC3545] disabled:opacity-35 dark:text-[#C4D8DC]"
              >
                <Minus className="h-3 w-3" aria-hidden="true" />
                <span>Cột</span>
              </button>
              <span className="px-1 font-mono-num text-[11px] font-bold text-[#152B30] dark:text-[#EBF7F5]">
                {activeTableState.colCount}
              </span>
              <button
                type="button"
                onClick={handleTableAddCol}
                data-testid="rich-table-add-col-btn"
                title="Tăng thêm 1 cột ngay cạnh cột đang chọn"
                className="inline-flex min-h-[24px] items-center gap-0.5 rounded px-1.5 text-[11px] font-semibold text-[#007A6E] hover:bg-[#EBF5F3] dark:text-[#22D7BE] dark:hover:bg-[#172D32]"
              >
                <Plus className="h-3 w-3" aria-hidden="true" />
                <span>Cột</span>
              </button>
            </div>

            <button
              type="button"
              onClick={handleTableToggleBorders}
              className="inline-flex min-h-[26px] items-center rounded-lg border border-[#DCE7E6] bg-white px-2 text-[11px] font-semibold text-[#314A50] hover:border-[#009E8F] dark:border-[#1E353A] dark:bg-[#101F23] dark:text-[#C4D8DC]"
            >
              {activeTableState.bordered ? 'Ẩn khung' : 'Kẻ khung'}
            </button>

            <button
              type="button"
              onClick={handleDeleteActiveTable}
              data-testid="rich-table-delete-btn"
              className="inline-flex min-h-[26px] items-center gap-1 rounded-lg border border-[#DC3545]/40 bg-white px-2 text-[11px] font-semibold text-[#DC3545] hover:bg-[#DC3545]/10 dark:bg-[#101F23]"
            >
              <Trash2 className="h-3 w-3" aria-hidden="true" />
              <span>Xóa bảng</span>
            </button>

            <button
              type="button"
              onClick={clearActiveTableHighlight}
              aria-label="Đóng thanh chỉnh bảng"
              className="ml-auto flex h-6 w-6 items-center justify-center rounded text-[#526C72] hover:text-[#152B30] dark:text-[#93B0B5]"
            >
              <X className="h-3.5 w-3.5" aria-hidden="true" />
            </button>
          </div>
        )}
    </div>
  );

  return (
    <div className="min-w-0 max-w-full">
      {/* Direct WYSIWYG A4 Editing Canvas + Persistent Toolbar inside True-Size PaperPreviewViewport */}
      <PaperPreviewViewport
        paper={A4_PAPER_PX}
        showPageBreaks
        paperLabel={`Chạm trực tiếp vào trang A4 để sửa · ${activeFont} ${activeSizePt}pt`}
        topSlot={editorToolbarSlot}
      >
        <div
          ref={attachEditorNode}
          contentEditable
          suppressContentEditableWarning
          spellCheck={false}
          onInput={syncLatestHtmlFromDom}
          onClick={handleEditorClick}
          onKeyUp={(e) => {
            syncLatestHtmlFromDom();
            handleEditorKeyUp(e);
          }}
          data-testid="rich-word-canvas"
          aria-label="Trang soạn thảo trực tiếp văn bản Word khổ A4"
          style={{
            width: `${A4_PAPER_PX.widthPx}px`,
            minHeight: `${A4_PAPER_PX.heightPx}px`,
            paddingTop: `${mmToCssPx(doc.marginsMm.top)}px`,
            paddingRight: `${mmToCssPx(doc.marginsMm.right)}px`,
            paddingBottom: `${mmToCssPx(doc.marginsMm.bottom)}px`,
            paddingLeft: `${mmToCssPx(doc.marginsMm.left)}px`,
            fontFamily: `'${activeFont}', 'Times New Roman', Georgia, serif`,
            fontSize: `${activeSizePt}pt`,
            lineHeight: 1.35,
            color: '#000000',
            boxSizing: 'border-box',
            outline: 'none',
          }}
          className="bg-white focus:ring-2 focus:ring-[#009E8F]/40"
        />
      </PaperPreviewViewport>
    </div>
  );
};
