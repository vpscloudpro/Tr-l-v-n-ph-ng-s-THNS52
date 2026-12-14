import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlignCenter,
  AlignLeft,
  AlignRight,
  Bold,
  Download,
  FilePlus2,
  FileSpreadsheet,
  FileUp,
  Image as ImageIcon,
  ImagePlus,
  MapPin,
  Maximize2,
  Minimize2,
  Minus,
  PaintBucket,
  Plus,
  Search,
  Trash2,
  Upload,
  X,
} from 'lucide-react';
import { parseListFromText } from '../../lib/office/documentTemplates';
import {
  exportListTableToDocx,
  exportTableToCsvBlob,
  triggerBlobDownload,
} from '../../lib/office/officeExports';
import {
  colIndexToLetter,
  ensureSheetGrid,
  evaluateSpreadsheetFormula,
  exportWorkbookSheetsWithImagesToXlsxBlob,
  importSpreadsheetFromBytes,
  syncSheetLegacyArrays,
  type ImportedSpreadsheetSheet,
  type SpreadsheetCell,
  type SpreadsheetImageItem,
} from '../../lib/office/officeImporters';
import {
  computeAspectHeight,
  computeFittedImageBox,
  extractImagesFromXlsxBytes,
  readUploadedImageFile,
} from '../../lib/office/officeImageHelpers';
import {
  insertSpreadsheetColumn,
  insertSpreadsheetRow,
  removeSpreadsheetColumn,
  removeSpreadsheetRow,
  toggleRowDividerBorder,
  type SpreadsheetBorderStyle,
} from '../../lib/office/officeTableHelpers';

const ACCEPT_SPREADSHEET_FILES =
  '.xlsx,.xlsm,.xls,.xlsb,.ods,.csv,.tsv,.txt,.md,.html,.htm,' +
  'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,' +
  'application/vnd.ms-excel,text/csv,text/plain';

interface SpreadsheetEditorProps {
  title: string;
  onChangeTitle: (next: string) => void;
  importedFileName: string | null;
  onClearImportedFileName: () => void;
  sheets: ImportedSpreadsheetSheet[];
  activeSheetId: string;
  onChangeSheets: (
    updater:
      | ImportedSpreadsheetSheet[]
      | ((prev: ImportedSpreadsheetSheet[]) => ImportedSpreadsheetSheet[])
  ) => void;
  onSelectSheet: (sheetId: string) => void;
  onStatus: (msg: string) => void;
  onError: (msg: string | null) => void;
}

function serializeGridToCsvPreview(grid: SpreadsheetCell[][]): string {
  const esc = (s: string) =>
    s.includes(',') || s.includes('"') || s.includes('\n')
      ? `"${s.replace(/"/g, '""')}"`
      : s;
  return grid
    .map((row) => row.map((c) => esc(c.formula ?? c.value)).join(','))
    .join('\n');
}

export const SpreadsheetEditor: React.FC<SpreadsheetEditorProps> = ({
  title,
  onChangeTitle,
  importedFileName,
  onClearImportedFileName,
  sheets,
  activeSheetId,
  onChangeSheets,
  onSelectSheet,
  onStatus,
  onError,
}) => {
  const activeSheet = useMemo(
    () => sheets.find((s) => s.id === activeSheetId) ?? sheets[0],
    [sheets, activeSheetId]
  );

  const grid = useMemo(() => ensureSheetGrid(activeSheet), [activeSheet]);
  const colCount = useMemo(
    () => Math.max(1, ...grid.map((r) => r.length)),
    [grid]
  );

  const [selectedCell, setSelectedCell] = useState<{ row: number; col: number }>({
    row: 0,
    col: 0,
  });
  const [focusedCell, setFocusedCell] = useState<{ row: number; col: number } | null>(null);
  const [searchQuery, setSearchQuery] = useState<string>('');
  const [isFullscreen, setIsFullscreen] = useState<boolean>(false);
  const [rawPasteText, setRawPasteText] = useState<string>(() =>
    serializeGridToCsvPreview(grid)
  );

  useEffect(() => {
    if (!isFullscreen) return;
    const prevOverflow = document.body.style.overflow;
    document.body.style.overflow = 'hidden';

    const handleKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setIsFullscreen(false);
    };
    window.addEventListener('keydown', handleKey);
    return () => {
      document.body.style.overflow = prevOverflow;
      window.removeEventListener('keydown', handleKey);
    };
  }, [isFullscreen]);

  const importWorkbookRef = useRef<HTMLInputElement>(null);
  const appendRowsRef = useRef<HTMLInputElement>(null);
  const appendSheetRef = useRef<HTMLInputElement>(null);
  const insertImageRef = useRef<HTMLInputElement>(null);

  const [isExportingXlsx, setIsExportingXlsx] = useState<boolean>(false);

  const updateActiveSheetGrid = (
    updater: (prevGrid: SpreadsheetCell[][], sheet: ImportedSpreadsheetSheet) => {
      grid: SpreadsheetCell[][];
      name?: string;
      merges?: ImportedSpreadsheetSheet['merges'];
      hasMergesUpdate?: boolean;
    }
  ) => {
    onChangeSheets((prev) =>
      prev.map((sheet) => {
        if (sheet.id !== activeSheet.id) return sheet;
        const currentGrid = ensureSheetGrid(sheet);
        const updated = updater(currentGrid, sheet);
        return syncSheetLegacyArrays({
          ...sheet,
          name: updated.name ?? sheet.name,
          merges: updated.hasMergesUpdate ? updated.merges : sheet.merges,
          grid: updated.grid,
        });
      })
    );
  };

  const handleCellChange = (rowIdx: number, colIdx: number, rawInput: string) => {
    updateActiveSheetGrid((prevGrid) => {
      const nextGrid = prevGrid.map((r, ri) => {
        if (ri !== rowIdx) return r;
        const padded = Array.from({ length: Math.max(colCount, colIdx + 1) }, (_, ci) => ({
          ...(r[ci] ?? { value: '' }),
        }));
        const isFormula = rawInput.trim().startsWith('=');
        padded[colIdx] = {
          ...padded[colIdx],
          value: isFormula ? '' : rawInput,
          formula: isFormula ? rawInput.trim() : undefined,
        };
        return padded;
      });
      // Re-evaluate formulas live so cached .value stays accurate
      for (let r = 0; r < nextGrid.length; r++) {
        for (let c = 0; c < nextGrid[r].length; c++) {
          const cell = nextGrid[r][c];
          if (cell.formula) {
            cell.value = evaluateSpreadsheetFormula(cell.formula, nextGrid);
          }
        }
      }
      return { grid: nextGrid };
    });
  };

  const toggleSelectedCellStyle = (patch: Partial<SpreadsheetCell>) => {
    const { row, col } = selectedCell;
    updateActiveSheetGrid((prevGrid) => {
      const nextGrid = prevGrid.map((r, ri) =>
        ri === row
          ? r.map((c, ci) => (ci === col ? { ...c, ...patch } : c))
          : r
      );
      return { grid: nextGrid };
    });
  };

  const handleAddRow = () => {
    const res = insertSpreadsheetRow(grid, selectedCell.row, colCount, activeSheet.merges);
    updateActiveSheetGrid(() => ({
      grid: res.grid,
      merges: res.merges,
      hasMergesUpdate: true,
    }));
    setSelectedCell({ row: res.nextSelected.row, col: Math.min(selectedCell.col, colCount - 1) });
  };

  const handleDeleteRow = (rowIdx: number) => {
    if (grid.length <= 1) return;
    const res = removeSpreadsheetRow(grid, rowIdx, selectedCell.col, activeSheet.merges);
    updateActiveSheetGrid(() => ({
      grid: res.grid,
      merges: res.merges,
      hasMergesUpdate: true,
    }));
    setSelectedCell(res.nextSelected);
  };

  const handleAddColumn = () => {
    const res = insertSpreadsheetColumn(grid, selectedCell.col, colCount, activeSheet.merges);
    updateActiveSheetGrid(() => ({
      grid: res.grid,
      merges: res.merges,
      hasMergesUpdate: true,
    }));
    setSelectedCell({ row: selectedCell.row, col: res.nextSelected.col });
  };

  const handleDeleteColumn = (colIdx: number) => {
    if (colCount <= 1) return;
    const res = removeSpreadsheetColumn(grid, colIdx, selectedCell.row, colCount, activeSheet.merges);
    updateActiveSheetGrid(() => ({
      grid: res.grid,
      merges: res.merges,
      hasMergesUpdate: true,
    }));
    setSelectedCell(res.nextSelected);
  };

  const handleToggleRowDivider = (style: Exclude<SpreadsheetBorderStyle, 'none' | 'all'>) => {
    updateActiveSheetGrid((prevGrid) => ({
      grid: toggleRowDividerBorder(prevGrid, selectedCell.row, colCount, style),
    }));
  };

  const handleToggleCellAllBorder = () => {
    const nextBorder: SpreadsheetBorderStyle | undefined =
      activeCellObj.borderStyle === 'all' ? undefined : 'all';
    toggleSelectedCellStyle({ borderStyle: nextBorder });
  };

  const handleSwitchSheet = (sheetId: string) => {
    const target = sheets.find((s) => s.id === sheetId);
    if (!target) return;
    onSelectSheet(sheetId);
    setSelectedCell({ row: 0, col: 0 });
    setSearchQuery('');
    setRawPasteText(serializeGridToCsvPreview(ensureSheetGrid(target)));
  };

  const handleAddSheet = () => {
    const nextIdx = sheets.length + 1;
    const newGrid: SpreadsheetCell[][] = [
      [
        { value: 'STT', bold: true },
        { value: 'Nội dung', bold: true },
        { value: 'Ghi chú', bold: true },
      ],
      [{ value: '1' }, { value: '' }, { value: '' }],
    ];
    const newSheet = syncSheetLegacyArrays({
      id: `sheet-${Date.now()}`,
      name: `Sheet ${nextIdx}`,
      headers: [],
      rows: [],
      grid: newGrid,
    });
    onChangeSheets((prev) => [...prev, newSheet]);
    onSelectSheet(newSheet.id);
    setSelectedCell({ row: 0, col: 0 });
    setRawPasteText(serializeGridToCsvPreview(newGrid));
    onStatus(`Đã tạo thêm "${newSheet.name}".`);
  };

  const handleDeleteSheet = (sheetId: string) => {
    if (sheets.length <= 1) return;
    const next = sheets.filter((s) => s.id !== sheetId);
    onChangeSheets(next);
    if (activeSheet.id === sheetId) {
      onSelectSheet(next[0].id);
      setRawPasteText(serializeGridToCsvPreview(ensureSheetGrid(next[0])));
    }
  };

  const handleApplyRawPaste = () => {
    const parsed = parseListFromText(rawPasteText);
    const nextGrid: SpreadsheetCell[][] = [
      parsed.headers.map((h) => ({ value: h, bold: true })),
      ...parsed.rows.map((r) =>
        r.map((v) => ({
          value: v.trim().startsWith('=') ? '' : v,
          formula: v.trim().startsWith('=') ? v.trim() : undefined,
        }))
      ),
    ];
    for (let r = 0; r < nextGrid.length; r++) {
      for (let c = 0; c < nextGrid[r].length; c++) {
        if (nextGrid[r][c].formula) {
          nextGrid[r][c].value = evaluateSpreadsheetFormula(nextGrid[r][c].formula!, nextGrid);
        }
      }
    }
    updateActiveSheetGrid(() => ({ grid: nextGrid }));
    onStatus(`Đã cập nhật sheet "${activeSheet.name}" (${nextGrid.length} dòng × ${parsed.headers.length} cột).`);
  };

  const handleImportWorkbookFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    onError(null);
    try {
      const bytes = new Uint8Array(await file.arrayBuffer());
      const wb = importSpreadsheetFromBytes(bytes, file.name);
      if (wb.sourceFormat === 'xlsx') {
        const imagesBySheet = await extractImagesFromXlsxBytes(bytes);
        if (imagesBySheet.size > 0) {
          wb.sheets = wb.sheets.map((sheet, idx) => {
            const found = imagesBySheet.get(idx);
            return found && found.length > 0 ? { ...sheet, images: found } : sheet;
          });
        }
      }
      onChangeTitle(wb.title);
      onChangeSheets(wb.sheets);
      onSelectSheet(wb.sheets[0].id);
      setSelectedCell({ row: 0, col: 0 });
      setSearchQuery('');
      setRawPasteText(serializeGridToCsvPreview(ensureSheetGrid(wb.sheets[0])));
      const firstGrid = ensureSheetGrid(wb.sheets[0]);
      const totalImgs = wb.sheets.reduce((acc, s) => acc + (s.images?.length ?? 0), 0);
      onStatus(
        `Đã mở "${wb.fileName}" (${wb.sheets.length} sheet · ${firstGrid.length} dòng tại "${wb.sheets[0].name}"${totalImgs > 0 ? ` · ${totalImgs} ảnh nhúng` : ''}).`
      );
    } catch (err) {
      onError(err instanceof Error ? err.message : 'Không thể đọc tệp bảng tính.');
    }
  };

  const handleAppendRowsFromFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    onError(null);
    try {
      const bytes = new Uint8Array(await file.arrayBuffer());
      const wb = importSpreadsheetFromBytes(bytes, file.name);
      const incomingGrid = ensureSheetGrid(wb.sheets[0]);
      if (incomingGrid.length === 0) {
        onError(`Không có dữ liệu trong "${file.name}".`);
        return;
      }
      // If incoming first row matches existing first row headers, skip duplicate header row
      const firstExisting = (grid[0] ?? []).map((c) => c.value.trim().toLowerCase()).join('|');
      const firstIncoming = (incomingGrid[0] ?? []).map((c) => c.value.trim().toLowerCase()).join('|');
      const rowsToAppend =
        incomingGrid.length > 1 && firstExisting === firstIncoming
          ? incomingGrid.slice(1)
          : incomingGrid;

      const targetCols = Math.max(
        colCount,
        ...rowsToAppend.map((r) => r.length)
      );
      const padRow = (row: SpreadsheetCell[]) =>
        Array.from({ length: targetCols }, (_, i) => ({ ...(row[i] ?? { value: '' }) }));

      const mergedGrid = [...grid.map(padRow), ...rowsToAppend.map(padRow)];
      updateActiveSheetGrid(() => ({ grid: mergedGrid }));
      setRawPasteText(serializeGridToCsvPreview(mergedGrid));
      onStatus(
        `Đã ghép thêm ${rowsToAppend.length} dòng từ "${file.name}" vào sheet "${activeSheet.name}".`
      );
    } catch (err) {
      onError(err instanceof Error ? err.message : 'Không thể ghép dòng từ tệp đã chọn.');
    }
  };

  const handleAppendSheetsFromFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    onError(null);
    try {
      const bytes = new Uint8Array(await file.arrayBuffer());
      const wb = importSpreadsheetFromBytes(bytes, file.name);
      const stamped = wb.sheets.map((s, idx) => ({
        ...s,
        id: `sheet-${Date.now()}-${idx}`,
      }));
      onChangeSheets((prev) => [...prev, ...stamped]);
      onSelectSheet(stamped[0].id);
      setRawPasteText(serializeGridToCsvPreview(ensureSheetGrid(stamped[0])));
      onStatus(
        `Đã thêm ${stamped.length} sheet mới từ "${file.name}" vào bảng tính hiện tại.`
      );
    } catch (err) {
      onError(err instanceof Error ? err.message : 'Không thể thêm sheet từ tệp đã chọn.');
    }
  };

  const updateActiveSheetImages = (
    updater: (prevImages: SpreadsheetImageItem[]) => SpreadsheetImageItem[]
  ) => {
    onChangeSheets((prev) =>
      prev.map((sheet) => {
        if (sheet.id !== activeSheet.id) return sheet;
        return {
          ...sheet,
          images: updater(sheet.images ?? []),
        };
      })
    );
  };

  const handleUploadSheetImages = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = Array.from(e.target.files ?? []);
    e.target.value = '';
    if (files.length === 0) return;
    onError(null);
    try {
      const added: SpreadsheetImageItem[] = [];
      for (let i = 0; i < files.length; i++) {
        const uploaded = await readUploadedImageFile(files[i], 1400);
        const fitted = computeFittedImageBox(uploaded.width, uploaded.height, 260, 200);
        added.push({
          id: `sheet-img-${Date.now()}-${i}`,
          name: uploaded.name,
          dataUrl: uploaded.dataUrl,
          anchorRow: selectedCell.row,
          anchorCol: selectedCell.col,
          widthPx: fitted.width,
          heightPx: fitted.height,
        });
      }
      updateActiveSheetImages((prev) => [...prev, ...added]);
      const cellAddr = `${colIndexToLetter(selectedCell.col)}${selectedCell.row + 1}`;
      onStatus(
        added.length === 1
          ? `Đã chèn ảnh "${added[0].name}" gắn tại ô ${cellAddr} của "${activeSheet.name}".`
          : `Đã chèn ${added.length} ảnh gắn tại ô ${cellAddr} của "${activeSheet.name}".`
      );
    } catch (err) {
      onError(err instanceof Error ? err.message : 'Không thể tải ảnh lên bảng tính Excel.');
    }
  };

  const handleResizeSheetImage = (imageId: string, newWidthPx: number) => {
    const clampedW = Math.max(60, Math.min(520, Math.round(newWidthPx)));
    updateActiveSheetImages((prev) =>
      prev.map((img) =>
        img.id === imageId
          ? {
              ...img,
              widthPx: clampedW,
              heightPx: computeAspectHeight(clampedW, img.widthPx, img.heightPx),
            }
          : img
      )
    );
  };

  const handleReanchorSheetImageToSelectedCell = (imageId: string) => {
    updateActiveSheetImages((prev) =>
      prev.map((img) =>
        img.id === imageId
          ? { ...img, anchorRow: selectedCell.row, anchorCol: selectedCell.col }
          : img
      )
    );
    const cellAddr = `${colIndexToLetter(selectedCell.col)}${selectedCell.row + 1}`;
    onStatus(`Đã gắn ảnh vào ô ${cellAddr}.`);
  };

  const handleDeleteSheetImage = (imageId: string) => {
    updateActiveSheetImages((prev) => prev.filter((img) => img.id !== imageId));
    onStatus('Đã xóa ảnh khỏi sheet.');
  };

  const handleExportXlsx = async () => {
    setIsExportingXlsx(true);
    onError(null);
    try {
      const blob = await exportWorkbookSheetsWithImagesToXlsxBlob(sheets);
      triggerBlobDownload(blob, `${title.replace(/\s+/g, '_') || 'bang_tinh'}.xlsx`);
      const totalImgs = sheets.reduce((acc, s) => acc + (s.images?.length ?? 0), 0);
      onStatus(
        `Đã xuất Excel (.xlsx) gồm ${sheets.length} sheet${totalImgs > 0 ? ` và ${totalImgs} ảnh nhúng` : ''} (giữ công thức & cấu trúc).`
      );
    } catch (err) {
      onError(err instanceof Error ? err.message : 'Không thể xuất tệp Excel (.xlsx).');
    } finally {
      setIsExportingXlsx(false);
    }
  };

  const handleExportCsv = () => {
    const synced = syncSheetLegacyArrays(activeSheet);
    const blob = exportTableToCsvBlob(synced.headers, synced.rows);
    triggerBlobDownload(
      blob,
      `${(activeSheet.name || title || 'bang_tinh').replace(/\s+/g, '_')}.csv`
    );
    onStatus(`Đã xuất sheet "${activeSheet.name}" sang CSV (UTF-8).`);
  };

  const handleExportDocx = async () => {
    const synced = syncSheetLegacyArrays(activeSheet);
    const dataRowBorders = grid.slice(1).map((r) => r[0]?.borderStyle);
    const blob = await exportListTableToDocx(
      `${title || 'BẢNG DỮ LIỆU'} — ${activeSheet.name}`,
      synced.headers,
      synced.rows,
      activeSheet.images ?? [],
      dataRowBorders
    );
    triggerBlobDownload(blob, `${title.replace(/\s+/g, '_') || 'bang_tinh'}.docx`);
    onStatus(`Đã xuất bảng "${activeSheet.name}" sang Word (.docx) khổ A4.`);
  };

  const filteredRowIndices = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    if (!q) return grid.map((_, idx) => idx);
    return grid
      .map((row, idx) => ({ row, idx }))
      .filter(({ row, idx }) =>
        idx === 0 ||
        row.some(
          (cell) =>
            cell.value.toLowerCase().includes(q) ||
            (cell.formula ?? '').toLowerCase().includes(q)
        )
      )
      .map(({ idx }) => idx);
  }, [grid, searchQuery]);

  const mergeLayout = useMemo(() => {
    const anchors = new Map<string, { colSpan: number; rowSpan: number }>();
    const covered = new Set<string>();
    if (searchQuery.trim() || !activeSheet.merges?.length) {
      return { anchors, covered };
    }
    for (const m of activeSheet.merges) {
      const startRow = Math.max(0, Math.min(m.sRow, grid.length - 1));
      const endRow = Math.max(startRow, Math.min(m.eRow, grid.length - 1));
      const startCol = Math.max(0, Math.min(m.sCol, colCount - 1));
      const endCol = Math.max(startCol, Math.min(m.eCol, colCount - 1));
      const rowSpan = endRow - startRow + 1;
      const colSpan = endCol - startCol + 1;
      if (rowSpan === 1 && colSpan === 1) continue;
      anchors.set(`${startRow}:${startCol}`, { colSpan, rowSpan });
      for (let r = startRow; r <= endRow; r++) {
        for (let c = startCol; c <= endCol; c++) {
          if (r === startRow && c === startCol) continue;
          covered.add(`${r}:${c}`);
        }
      }
    }
    return { anchors, covered };
  }, [activeSheet.merges, grid.length, colCount, searchQuery]);

  const activeSheetImages = activeSheet.images ?? [];
  const imageCountByCell = useMemo(() => {
    const map = new Map<string, number>();
    for (const img of activeSheetImages) {
      const key = `${img.anchorRow}:${img.anchorCol}`;
      map.set(key, (map.get(key) ?? 0) + 1);
    }
    return map;
  }, [activeSheetImages]);

  const activeCellObj = grid[selectedCell.row]?.[selectedCell.col] ?? { value: '' };
  const activeCellAddr = `${colIndexToLetter(selectedCell.col)}${selectedCell.row + 1}`;
  const formulaBarValue = activeCellObj.formula ?? activeCellObj.value;
  const activeFormulaResult = activeCellObj.formula
    ? evaluateSpreadsheetFormula(activeCellObj.formula, grid)
    : null;

  return (
    <div className="space-y-3">
      <div className="grid grid-cols-1 gap-3 lg:grid-cols-[310px_minmax(0,1fr)] lg:gap-4">
        {/* Helper / Paste / Append Panel (Below Table on Mobile, Left on Desktop) */}
        <section className="order-2 min-w-0 space-y-2.5 rounded-xl border border-[#DCE7E6] bg-white p-3 sm:rounded-2xl sm:p-4 lg:order-1 dark:border-[#1E353A] dark:bg-[#101F23]">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <h2 className="text-xs font-bold text-[#152B30] sm:text-sm dark:text-[#EBF7F5]">
              Quản lý tệp Excel
            </h2>
            <button
              type="button"
              onClick={() => importWorkbookRef.current?.click()}
              className="inline-flex min-h-[30px] items-center gap-1 rounded-lg bg-[#EBF5F3] px-2.5 text-[11px] font-semibold text-[#007A6E] hover:bg-[#DCEFED] sm:min-h-[34px] sm:text-xs whitespace-nowrap dark:bg-[#172D32] dark:text-[#22D7BE]"
            >
              <Upload className="h-3.5 w-3.5" aria-hidden="true" />
              <span>Mở .xlsx/.xls/.csv</span>
            </button>
            <input
              ref={importWorkbookRef}
              type="file"
              accept={ACCEPT_SPREADSHEET_FILES}
              onChange={handleImportWorkbookFile}
              className="sr-only"
              aria-label="Mở tệp Excel, CSV hoặc text để chỉnh sửa trực tiếp"
            />
          </div>

          {importedFileName && (
            <div
              data-testid="imported-excel-banner"
              className="flex items-center justify-between gap-2 rounded-lg border border-[#009E8F]/35 bg-[#EBF5F3] px-2.5 py-1.5 text-xs sm:rounded-xl sm:px-3 dark:border-[#22D7BE]/35 dark:bg-[#14292E]"
            >
              <span className="truncate font-semibold text-[#152B30] dark:text-[#EBF7F5]">
                Đang sửa: {importedFileName}
              </span>
              <button
                type="button"
                onClick={onClearImportedFileName}
                aria-label="Đóng tên tệp bảng tính"
                className="text-[#526C72] hover:text-[#152B30] dark:text-[#93B0B5]"
              >
                <X className="h-3.5 w-3.5" aria-hidden="true" />
              </button>
            </div>
          )}

          <div className="grid grid-cols-2 gap-2 lg:grid-cols-1">
            <label className="block">
              <span className="text-[11px] font-semibold text-[#314A50] sm:text-xs dark:text-[#B9D0D4]">
                Tên tệp xuất (.xlsx)
              </span>
              <input
                type="text"
                value={title}
                onChange={(e) => onChangeTitle(e.target.value)}
                className="mt-1 h-8 w-full rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] px-2.5 text-xs sm:h-9 sm:rounded-xl sm:px-3 sm:text-sm dark:border-[#1E353A] dark:bg-[#0D1A1E]"
              />
            </label>

            <label className="block">
              <span className="text-[11px] font-semibold text-[#314A50] sm:text-xs dark:text-[#B9D0D4]">
                Tên sheet hiện tại
              </span>
              <input
                type="text"
                value={activeSheet.name}
                onChange={(e) =>
                  updateActiveSheetGrid((g) => ({ grid: g, name: e.target.value }))
                }
                className="mt-1 h-8 w-full rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] px-2.5 text-xs font-semibold sm:h-9 sm:rounded-xl sm:px-3 dark:border-[#1E353A] dark:bg-[#0D1A1E]"
              />
            </label>
          </div>

          {/* Append from another file */}
          <div className="space-y-1.5 border-t border-[#E6EFEF] pt-2.5 dark:border-[#1B3136]">
            <div className="text-[11px] font-bold text-[#526C72] sm:text-xs dark:text-[#93B0B5]">
              Bổ sung dữ liệu từ file khác
            </div>
            <div className="grid grid-cols-2 gap-1.5 lg:grid-cols-1">
              <button
                type="button"
                onClick={() => appendRowsRef.current?.click()}
                data-testid="excel-append-rows-btn"
                className="inline-flex min-h-[34px] w-full items-center justify-center gap-1.5 rounded-lg border border-[#009E8F]/40 bg-[#EBF5F3] px-2.5 text-[11px] font-semibold text-[#007A6E] hover:bg-[#DCEFED] sm:min-h-[38px] sm:rounded-xl sm:text-xs whitespace-nowrap dark:border-[#22D7BE]/40 dark:bg-[#172D32] dark:text-[#22D7BE]"
              >
                <FileUp className="h-3.5 w-3.5 shrink-0" aria-hidden="true" />
                <span>Ghép thêm dòng</span>
              </button>
              <button
                type="button"
                onClick={() => appendSheetRef.current?.click()}
                data-testid="excel-append-sheet-btn"
                className="inline-flex min-h-[34px] w-full items-center justify-center gap-1.5 rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] px-2.5 text-[11px] font-semibold text-[#152B30] hover:border-[#009E8F] sm:min-h-[38px] sm:rounded-xl sm:text-xs whitespace-nowrap dark:border-[#1E353A] dark:bg-[#0D1A1E] dark:text-[#EBF7F5]"
              >
                <FilePlus2 className="h-3.5 w-3.5 shrink-0" aria-hidden="true" />
                <span>Thêm sheet từ file</span>
              </button>
            </div>
            <input
              ref={appendRowsRef}
              type="file"
              accept={ACCEPT_SPREADSHEET_FILES}
              onChange={handleAppendRowsFromFile}
              data-testid="excel-append-rows-input"
              className="sr-only"
              aria-label="Ghép thêm dòng từ tệp Excel hoặc CSV vào sheet hiện tại"
            />
            <input
              ref={appendSheetRef}
              type="file"
              accept={ACCEPT_SPREADSHEET_FILES}
              onChange={handleAppendSheetsFromFile}
              className="sr-only"
              aria-label="Nhập thêm sheet mới từ tệp Excel hoặc CSV"
            />
          </div>

          <label className="block border-t border-[#E6EFEF] pt-2.5 dark:border-[#1B3136]">
            <span className="text-[11px] font-semibold text-[#314A50] sm:text-xs dark:text-[#B9D0D4]">
              Dán nhanh CSV / Tab / Text vào sheet
            </span>
            <textarea
              rows={4}
              value={rawPasteText}
              onChange={(e) => setRawPasteText(e.target.value)}
              className="mt-1 w-full rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] p-2 font-mono text-xs leading-relaxed sm:rounded-xl sm:p-2.5 dark:border-[#1E353A] dark:bg-[#0D1A1E]"
            />
          </label>
          <button
            type="button"
            onClick={handleApplyRawPaste}
            className="inline-flex min-h-[34px] w-full items-center justify-center gap-1.5 rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] px-3 text-xs font-semibold text-[#152B30] hover:border-[#009E8F] sm:min-h-[38px] sm:rounded-xl dark:border-[#1E353A] dark:bg-[#0D1A1E] dark:text-[#EBF7F5]"
          >
            <FileSpreadsheet className="h-3.5 w-3.5 sm:h-4 sm:w-4" aria-hidden="true" />
            <span>Áp dụng văn bản dán vào sheet</span>
          </button>
        </section>

        {/* Main Editable Multi-Sheet Excel Grid (First Above-the-Fold on Mobile; Single-Tree CSS Fullscreen) */}
        <section
          data-testid="spreadsheet-workspace"
          data-fullscreen={isFullscreen ? 'true' : 'false'}
          role={isFullscreen ? 'dialog' : undefined}
          aria-modal={isFullscreen ? true : undefined}
          aria-label={isFullscreen ? 'Xem và chỉnh sửa bảng tính Excel toàn màn hình' : undefined}
          className={
            isFullscreen
              ? 'fixed inset-0 z-50 flex flex-col gap-2.5 overflow-hidden bg-white p-2.5 sm:gap-3 sm:p-4 dark:bg-[#101F23]'
              : 'order-1 min-w-0 space-y-2.5 rounded-xl border border-[#DCE7E6] bg-white p-2.5 sm:rounded-2xl sm:space-y-3 sm:p-4 lg:order-2 dark:border-[#1E353A] dark:bg-[#101F23]'
          }
        >
          {/* Multi-Sheet Switcher Bar */}
          <div
            data-testid="spreadsheet-sheet-tabs"
            className="flex shrink-0 items-center gap-1 overflow-x-auto border-b border-[#E6EFEF] pb-2 dark:border-[#1B3136]"
          >
            {sheets.map((sheet) => {
              const isActive = sheet.id === activeSheet.id;
              return (
                <div
                  key={sheet.id}
                  className={`inline-flex shrink-0 items-center rounded-lg border text-xs ${
                    isActive
                      ? 'border-[#009E8F] bg-[#EBF5F3] text-[#007A6E] dark:border-[#22D7BE] dark:bg-[#172D32] dark:text-[#22D7BE]'
                      : 'border-[#DCE7E6] bg-[#F6F9F9] text-[#526C72] hover:text-[#152B30] dark:border-[#1E353A] dark:bg-[#0D1A1E] dark:text-[#93B0B5]'
                  }`}
                >
                  <button
                    type="button"
                    onClick={() => handleSwitchSheet(sheet.id)}
                    className="min-h-[28px] px-2.5 text-[11px] font-semibold whitespace-nowrap sm:min-h-[32px] sm:text-xs"
                  >
                    {sheet.name || 'Sheet'}
                  </button>
                  {sheets.length > 1 && (
                    <button
                      type="button"
                      onClick={() => handleDeleteSheet(sheet.id)}
                      aria-label={`Xóa sheet ${sheet.name}`}
                      className="pr-1.5 text-[#526C72] hover:text-[#DC3545] dark:text-[#93B0B5]"
                    >
                      <X className="h-3 w-3 sm:h-3.5 sm:w-3.5" aria-hidden="true" />
                    </button>
                  )}
                </div>
              );
            })}
            <button
              type="button"
              onClick={handleAddSheet}
              data-testid="add-sheet-btn"
              className="inline-flex min-h-[28px] shrink-0 items-center gap-1 rounded-lg border border-dashed border-[#009E8F]/60 px-2 text-[11px] font-semibold text-[#007A6E] hover:bg-[#EBF5F3] whitespace-nowrap sm:min-h-[32px] sm:px-2.5 sm:text-xs dark:text-[#22D7BE] dark:hover:bg-[#172D32]"
            >
              <Plus className="h-3 w-3 sm:h-3.5 sm:w-3.5" aria-hidden="true" />
              <span>Sheet mới</span>
            </button>
          </div>

          {/* Title + Row/Col + Export Toolbar */}
          <div className="flex shrink-0 flex-wrap items-center justify-between gap-2">
            <div className="min-w-0">
              <h2 className="truncate text-sm font-bold text-[#152B30] sm:text-base dark:text-[#EBF7F5]">
                {title || 'Bảng tính Excel'}
              </h2>
              <p className="font-mono-num text-[11px] text-[#526C72] sm:text-xs dark:text-[#93B0B5]">
                {sheets.length} sheet · {grid.length} dòng · {colCount} cột
                {activeSheetImages.length > 0 ? ` · ${activeSheetImages.length} ảnh` : ''}
              </p>
            </div>

            <div className="flex flex-wrap items-center gap-1 sm:gap-1.5">
              {/* Row -/+ Stepper */}
              <div className="inline-flex min-h-[30px] sm:min-h-[34px] items-center rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] p-0.5 dark:border-[#1E353A] dark:bg-[#0D1A1E]">
                <button
                  type="button"
                  onClick={() => handleDeleteRow(selectedCell.row)}
                  disabled={grid.length <= 1}
                  data-testid="remove-row-btn"
                  aria-label="Giảm 1 dòng đang chọn"
                  title="Giảm 1 dòng tại vị trí đang chọn"
                  className="flex h-6 w-6 items-center justify-center rounded text-[#526C72] hover:bg-white hover:text-[#DC3545] disabled:opacity-30 dark:text-[#93B0B5] dark:hover:bg-[#172D32]"
                >
                  <Minus className="h-3 w-3" aria-hidden="true" />
                </button>
                <span className="px-1.5 font-mono-num text-[11px] font-semibold text-[#152B30] whitespace-nowrap sm:text-xs dark:text-[#EBF7F5]">
                  Dòng ({grid.length})
                </span>
                <button
                  type="button"
                  onClick={handleAddRow}
                  data-testid="add-row-btn"
                  aria-label="Tăng thêm 1 dòng"
                  title="Tăng thêm 1 dòng ngay dưới dòng đang chọn"
                  className="flex h-6 w-6 items-center justify-center rounded text-[#007A6E] hover:bg-white dark:text-[#22D7BE] dark:hover:bg-[#172D32]"
                >
                  <Plus className="h-3 w-3" aria-hidden="true" />
                </button>
              </div>

              {/* Column -/+ Stepper */}
              <div className="inline-flex min-h-[30px] sm:min-h-[34px] items-center rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] p-0.5 dark:border-[#1E353A] dark:bg-[#0D1A1E]">
                <button
                  type="button"
                  onClick={() => handleDeleteColumn(selectedCell.col)}
                  disabled={colCount <= 1}
                  data-testid="remove-col-btn"
                  aria-label="Giảm 1 cột đang chọn"
                  title="Giảm 1 cột tại vị trí đang chọn"
                  className="flex h-6 w-6 items-center justify-center rounded text-[#526C72] hover:bg-white hover:text-[#DC3545] disabled:opacity-30 dark:text-[#93B0B5] dark:hover:bg-[#172D32]"
                >
                  <Minus className="h-3 w-3" aria-hidden="true" />
                </button>
                <span className="px-1.5 font-mono-num text-[11px] font-semibold text-[#152B30] whitespace-nowrap sm:text-xs dark:text-[#EBF7F5]">
                  Cột ({colCount})
                </span>
                <button
                  type="button"
                  onClick={handleAddColumn}
                  data-testid="add-col-btn"
                  aria-label="Tăng thêm 1 cột"
                  title="Tăng thêm 1 cột ngay cạnh cột đang chọn"
                  className="flex h-6 w-6 items-center justify-center rounded text-[#007A6E] hover:bg-white dark:text-[#22D7BE] dark:hover:bg-[#172D32]"
                >
                  <Plus className="h-3 w-3" aria-hidden="true" />
                </button>
              </div>
              <button
                type="button"
                onClick={() => insertImageRef.current?.click()}
                data-testid="excel-insert-image-btn"
                title={`Chèn ảnh gắn tại ô ${activeCellAddr}`}
                className="inline-flex min-h-[30px] items-center gap-1 rounded-lg border border-[#009E8F]/40 bg-[#EBF5F3] px-2 text-[11px] font-semibold text-[#007A6E] whitespace-nowrap hover:bg-[#DCEFED] sm:min-h-[34px] sm:px-2.5 sm:text-xs dark:border-[#22D7BE]/40 dark:bg-[#172D32] dark:text-[#22D7BE]"
              >
                <ImagePlus className="h-3 w-3 sm:h-3.5 sm:w-3.5" aria-hidden="true" />
                <span>+ Ảnh</span>
              </button>
              <input
                ref={insertImageRef}
                type="file"
                accept="image/*"
                multiple
                onChange={handleUploadSheetImages}
                data-testid="excel-insert-image-input"
                className="hidden"
                aria-label="Tải ảnh lên để chèn vào sheet Excel hiện tại"
              />
              <button
                type="button"
                onClick={handleExportXlsx}
                disabled={isExportingXlsx}
                data-testid="excel-export-xlsx-btn"
                className="inline-flex min-h-[30px] items-center gap-1 rounded-lg bg-[#009E8F] px-2.5 text-[11px] font-semibold whitespace-nowrap text-white hover:bg-[#008679] disabled:opacity-60 sm:min-h-[34px] sm:gap-1.5 sm:px-3 sm:text-xs"
              >
                <Download className="h-3 w-3 sm:h-3.5 sm:w-3.5" aria-hidden="true" />
                <span>{isExportingXlsx ? 'Đang xuất...' : 'Excel (.xlsx)'}</span>
              </button>
              <button
                type="button"
                onClick={handleExportDocx}
                className="inline-flex min-h-[30px] items-center gap-1 rounded-lg border border-[#DCE7E6] px-2 text-[11px] font-semibold whitespace-nowrap hover:bg-[#EBF5F3] sm:min-h-[34px] sm:px-2.5 sm:text-xs dark:border-[#1E353A] dark:hover:bg-[#172D32]"
              >
                <span>Word</span>
              </button>
              <button
                type="button"
                onClick={handleExportCsv}
                className="inline-flex min-h-[30px] items-center gap-1 rounded-lg border border-[#DCE7E6] px-2 text-[11px] font-semibold whitespace-nowrap hover:bg-[#EBF5F3] sm:min-h-[34px] sm:px-2.5 sm:text-xs dark:border-[#1E353A] dark:hover:bg-[#172D32]"
              >
                <span>CSV</span>
              </button>
              <button
                type="button"
                onClick={() => setIsFullscreen((prev) => !prev)}
                data-testid="spreadsheet-fullscreen-btn"
                aria-label={isFullscreen ? 'Thu nhỏ bảng tính Excel' : 'Phóng to bảng tính Excel toàn màn hình'}
                title={isFullscreen ? 'Thoát toàn màn hình (Esc)' : 'Phóng to xem & sửa toàn màn hình'}
                className={`inline-flex min-h-[30px] items-center gap-1 rounded-lg border px-2 text-[11px] font-semibold whitespace-nowrap transition-colors sm:min-h-[34px] sm:px-2.5 sm:text-xs ${
                  isFullscreen
                    ? 'border-[#009E8F] bg-[#009E8F] text-white hover:bg-[#008679]'
                    : 'border-[#DCE7E6] bg-white text-[#152B30] hover:bg-[#EBF5F3] dark:border-[#1E353A] dark:bg-[#0D1A1E] dark:text-[#EBF7F5] dark:hover:bg-[#172D32]'
                }`}
              >
                {isFullscreen ? (
                  <>
                    <Minimize2 className="h-3.5 w-3.5" aria-hidden="true" />
                    <span className="hidden sm:inline">Thu nhỏ</span>
                  </>
                ) : (
                  <>
                    <Maximize2 className="h-3.5 w-3.5" aria-hidden="true" />
                    <span className="hidden sm:inline">Toàn màn hình</span>
                  </>
                )}
              </button>
            </div>
          </div>

          {/* Formula Bar (fx) + Selected Cell Formatting Controls */}
          <div className="flex shrink-0 flex-wrap items-center gap-1.5 rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] p-1.5 sm:rounded-xl sm:gap-2 sm:p-2 dark:border-[#1E353A] dark:bg-[#0D1A1E]">
            <span
              data-testid="excel-active-cell-addr"
              className="inline-flex min-h-[28px] min-w-[38px] items-center justify-center rounded-md border border-[#DCE7E6] bg-white px-1.5 font-mono-num text-[11px] font-bold text-[#152B30] sm:min-h-[32px] sm:min-w-[44px] sm:rounded-lg sm:px-2 sm:text-xs dark:border-[#1E353A] dark:bg-[#101F23] dark:text-[#EBF7F5]"
            >
              {activeCellAddr}
            </span>
            <span className="font-mono text-xs font-bold italic text-[#007A6E] dark:text-[#22D7BE]">
              fx
            </span>
            <input
              type="text"
              data-testid="excel-formula-bar"
              value={formulaBarValue}
              onChange={(e) =>
                handleCellChange(selectedCell.row, selectedCell.col, e.target.value)
              }
              placeholder="Nhập giá trị hoặc công thức (VD: =SUM(C2:C5))"
              aria-label={`Thanh công thức cho ô ${activeCellAddr}`}
              className="h-7 min-w-[130px] flex-1 rounded-md border border-[#DCE7E6] bg-white px-2 font-mono text-xs text-[#152B30] sm:h-8 sm:rounded-lg sm:px-2.5 dark:border-[#1E353A] dark:bg-[#101F23] dark:text-[#EBF7F5]"
            />
            {activeFormulaResult !== null && (
              <span
                data-testid="excel-formula-result"
                className="inline-flex min-h-[28px] items-center rounded-md border border-[#009E8F]/35 bg-[#EBF5F3] px-2 font-mono-num text-xs font-bold text-[#007A6E] sm:min-h-[32px] sm:rounded-lg sm:px-2.5 dark:border-[#22D7BE]/35 dark:bg-[#172D32] dark:text-[#22D7BE]"
              >
                = {activeFormulaResult}
              </span>
            )}

            <div className="inline-flex items-center gap-0.5 rounded-lg border border-[#DCE7E6] bg-white p-0.5 dark:border-[#1E353A] dark:bg-[#101F23]">
              <button
                type="button"
                onClick={() => toggleSelectedCellStyle({ bold: !activeCellObj.bold })}
                aria-label="In đậm ô đang chọn"
                aria-pressed={Boolean(activeCellObj.bold)}
                className={`flex h-7 w-7 items-center justify-center rounded ${
                  activeCellObj.bold
                    ? 'bg-[#009E8F] text-white'
                    : 'text-[#526C72] hover:bg-[#EBF5F3] dark:text-[#93B0B5]'
                }`}
              >
                <Bold className="h-3.5 w-3.5" aria-hidden="true" />
              </button>
              <button
                type="button"
                onClick={() => toggleSelectedCellStyle({ align: 'left' })}
                aria-label="Căn trái ô"
                className={`flex h-7 w-7 items-center justify-center rounded ${
                  activeCellObj.align === 'left'
                    ? 'bg-[#EBF5F3] text-[#007A6E] dark:bg-[#172D32] dark:text-[#22D7BE]'
                    : 'text-[#526C72] hover:bg-[#EBF5F3] dark:text-[#93B0B5]'
                }`}
              >
                <AlignLeft className="h-3.5 w-3.5" aria-hidden="true" />
              </button>
              <button
                type="button"
                onClick={() => toggleSelectedCellStyle({ align: 'center' })}
                aria-label="Căn giữa ô"
                className={`flex h-7 w-7 items-center justify-center rounded ${
                  activeCellObj.align === 'center'
                    ? 'bg-[#EBF5F3] text-[#007A6E] dark:bg-[#172D32] dark:text-[#22D7BE]'
                    : 'text-[#526C72] hover:bg-[#EBF5F3] dark:text-[#93B0B5]'
                }`}
              >
                <AlignCenter className="h-3.5 w-3.5" aria-hidden="true" />
              </button>
              <button
                type="button"
                onClick={() => toggleSelectedCellStyle({ align: 'right' })}
                aria-label="Căn phải ô"
                className={`flex h-7 w-7 items-center justify-center rounded ${
                  activeCellObj.align === 'right'
                    ? 'bg-[#EBF5F3] text-[#007A6E] dark:bg-[#172D32] dark:text-[#22D7BE]'
                    : 'text-[#526C72] hover:bg-[#EBF5F3] dark:text-[#93B0B5]'
                }`}
              >
                <AlignRight className="h-3.5 w-3.5" aria-hidden="true" />
              </button>
              <button
                type="button"
                onClick={() =>
                  toggleSelectedCellStyle({
                    bgColor: activeCellObj.bgColor ? undefined : 'EBF5F3',
                  })
                }
                aria-label="Tô nền nổi bật cho ô"
                className={`flex h-7 w-7 items-center justify-center rounded ${
                  activeCellObj.bgColor
                    ? 'bg-[#EBF5F3] text-[#007A6E] dark:bg-[#172D32] dark:text-[#22D7BE]'
                    : 'text-[#526C72] hover:bg-[#EBF5F3] dark:text-[#93B0B5]'
                }`}
              >
                <PaintBucket className="h-3.5 w-3.5" aria-hidden="true" />
              </button>
            </div>

            {/* Row & Cell Divider / Border Line Controls */}
            <div className="inline-flex items-center gap-0.5 rounded-lg border border-[#DCE7E6] bg-white p-0.5 dark:border-[#1E353A] dark:bg-[#101F23]">
              <button
                type="button"
                onClick={() => handleToggleRowDivider('bottom')}
                data-testid="excel-row-divider-btn"
                title={`Kẻ đường liền dưới dòng ${selectedCell.row + 1}`}
                aria-pressed={activeCellObj.borderStyle === 'bottom'}
                className={`inline-flex h-7 items-center gap-1 rounded px-1.5 text-[10.5px] font-semibold whitespace-nowrap ${
                  activeCellObj.borderStyle === 'bottom'
                    ? 'bg-[#009E8F] text-white'
                    : 'text-[#526C72] hover:bg-[#EBF5F3] dark:text-[#93B0B5]'
                }`}
              >
                <span className="inline-block w-3 border-b-2 border-current" aria-hidden="true" />
                <span>Kẻ dòng</span>
              </button>
              <button
                type="button"
                onClick={() => handleToggleRowDivider('bottom-double')}
                data-testid="excel-row-double-divider-btn"
                title={`Kẻ nét đôi tổng kết dưới dòng ${selectedCell.row + 1}`}
                aria-pressed={activeCellObj.borderStyle === 'bottom-double'}
                className={`inline-flex h-7 items-center gap-1 rounded px-1.5 text-[10.5px] font-semibold whitespace-nowrap ${
                  activeCellObj.borderStyle === 'bottom-double'
                    ? 'bg-[#009E8F] text-white'
                    : 'text-[#526C72] hover:bg-[#EBF5F3] dark:text-[#93B0B5]'
                }`}
              >
                <span className="inline-block w-3 border-b-4 border-double border-current" aria-hidden="true" />
                <span>Kẻ đôi</span>
              </button>
              <button
                type="button"
                onClick={() => handleToggleRowDivider('bottom-dashed')}
                data-testid="excel-row-dashed-divider-btn"
                title={`Kẻ nét đứt dưới dòng ${selectedCell.row + 1}`}
                aria-pressed={activeCellObj.borderStyle === 'bottom-dashed'}
                className={`inline-flex h-7 items-center gap-1 rounded px-1.5 text-[10.5px] font-semibold whitespace-nowrap ${
                  activeCellObj.borderStyle === 'bottom-dashed'
                    ? 'bg-[#009E8F] text-white'
                    : 'text-[#526C72] hover:bg-[#EBF5F3] dark:text-[#93B0B5]'
                }`}
              >
                <span className="inline-block w-3 border-b-2 border-dashed border-current" aria-hidden="true" />
                <span>Nét đứt</span>
              </button>
              <button
                type="button"
                onClick={handleToggleCellAllBorder}
                data-testid="excel-cell-border-btn"
                title={`Kẻ khung viền đậm cho ô ${activeCellAddr}`}
                aria-pressed={activeCellObj.borderStyle === 'all'}
                className={`inline-flex h-7 items-center rounded px-1.5 text-[10.5px] font-semibold whitespace-nowrap ${
                  activeCellObj.borderStyle === 'all'
                    ? 'bg-[#009E8F] text-white'
                    : 'text-[#526C72] hover:bg-[#EBF5F3] dark:text-[#93B0B5]'
                }`}
              >
                Khung ô
              </button>
            </div>
          </div>

          {/* Search Filter */}
          <div className="relative shrink-0">
            <Search
              className="pointer-events-none absolute left-2.5 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-[#526C72]"
              aria-hidden="true"
            />
            <input
              type="search"
              value={searchQuery}
              onChange={(e) => setSearchQuery(e.target.value)}
              placeholder={`Tìm kiếm trong sheet "${activeSheet.name}"...`}
              aria-label="Tìm kiếm trong bảng tính"
              className="h-8 w-full rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] pl-8 pr-2.5 text-xs sm:h-9 sm:rounded-xl sm:text-sm dark:border-[#1E353A] dark:bg-[#0D1A1E]"
            />
          </div>

          {/* Excel-like Grid with A/B/C Column Letters & 1/2/3 Row Numbers */}
          <div
            className={`rounded-xl border border-[#DCE7E6] dark:border-[#1E353A] ${
              isFullscreen ? 'min-h-0 flex-1 overflow-auto' : 'overflow-x-auto'
            }`}
          >
            <table className="w-full border-collapse text-left text-xs">
              <thead>
                <tr className="border-b border-[#DCE7E6] bg-[#EEF5F4] dark:border-[#1E353A] dark:bg-[#0E1E22]">
                  <th className="w-10 border-r border-[#DCE7E6] px-2 py-1.5 text-center font-mono-num text-[11px] font-semibold text-[#526C72] dark:border-[#1E353A] dark:text-[#86A5AB]">
                    #
                  </th>
                  {Array.from({ length: colCount }).map((_, cIdx) => (
                    <th
                      key={cIdx}
                      className="border-r border-[#DCE7E6] px-2 py-1.5 text-center font-mono-num text-[11px] font-bold text-[#526C72] dark:border-[#1E353A] dark:text-[#93B0B5]"
                    >
                      <div className="flex items-center justify-center gap-1">
                        <span>{colIndexToLetter(cIdx)}</span>
                        {colCount > 1 && (
                          <button
                            type="button"
                            onClick={() => handleDeleteColumn(cIdx)}
                            aria-label={`Xóa cột ${colIndexToLetter(cIdx)}`}
                            className="rounded p-0.5 text-[#7A9499] hover:text-[#DC3545]"
                          >
                            <X className="h-3 w-3" aria-hidden="true" />
                          </button>
                        )}
                      </div>
                    </th>
                  ))}
                  <th className="w-9 px-1.5 py-1.5 text-center text-[11px] font-semibold text-[#526C72] dark:text-[#86A5AB]">
                    Xóa
                  </th>
                </tr>
              </thead>
              <tbody className="divide-y divide-[#E6EFEF] dark:divide-[#1B3136]">
                {filteredRowIndices.map((rIdx) => {
                  const row = grid[rIdx];
                  return (
                    <tr
                      key={rIdx}
                      className="hover:bg-[#F6F9F9]/70 dark:hover:bg-[#15282D]/60"
                    >
                      <td className="border-r border-[#DCE7E6] bg-[#F6F9F9] px-2 py-1.5 text-center font-mono-num text-[11px] font-semibold text-[#526C72] dark:border-[#1E353A] dark:bg-[#0D1A1E] dark:text-[#86A5AB]">
                        {rIdx + 1}
                      </td>
                      {Array.from({ length: colCount }).map((_, cIdx) => {
                        const cellKey = `${rIdx}:${cIdx}`;
                        if (mergeLayout.covered.has(cellKey)) {
                          return null;
                        }
                        const mergeSpan = mergeLayout.anchors.get(cellKey);
                        const cell = row[cIdx] ?? { value: '' };
                        const isSelected =
                          selectedCell.row === rIdx && selectedCell.col === cIdx;
                        const isFocused =
                          focusedCell?.row === rIdx && focusedCell?.col === cIdx;
                        const displayValue = isFocused
                          ? (cell.formula ?? cell.value)
                          : cell.formula
                            ? evaluateSpreadsheetFormula(cell.formula, grid)
                            : cell.value;

                        const alignClass =
                          cell.align === 'center'
                            ? 'text-center'
                            : cell.align === 'right'
                              ? 'text-right'
                              : 'text-left';

                        const cellImgCount = imageCountByCell.get(cellKey) ?? 0;

                        const borderClass =
                          cell.borderStyle === 'bottom'
                            ? 'border-b-2 border-b-[#152B30] dark:border-b-[#EBF7F5]'
                            : cell.borderStyle === 'bottom-double'
                              ? 'border-b-4 border-double border-b-[#152B30] dark:border-b-[#EBF7F5]'
                              : cell.borderStyle === 'bottom-dashed'
                                ? 'border-b-2 border-dashed border-b-[#152B30] dark:border-b-[#EBF7F5]'
                                : cell.borderStyle === 'all'
                                  ? 'border-2 border-[#152B30] dark:border-[#EBF7F5]'
                                  : '';

                        return (
                          <td
                            key={cIdx}
                            colSpan={mergeSpan?.colSpan}
                            rowSpan={mergeSpan?.rowSpan}
                            data-border-style={cell.borderStyle ?? 'none'}
                            style={
                              cell.bgColor
                                ? { backgroundColor: `#${cell.bgColor}` }
                                : undefined
                            }
                            className={`relative border-r border-[#E6EFEF] p-0.5 dark:border-[#1B3136] ${borderClass} ${
                              isSelected ? 'ring-2 ring-inset ring-[#009E8F]' : ''
                            }`}
                          >
                            <input
                              type="text"
                              value={displayValue}
                              title={cell.formula ? `Công thức: ${cell.formula}` : undefined}
                              onFocus={() => {
                                setSelectedCell({ row: rIdx, col: cIdx });
                                setFocusedCell({ row: rIdx, col: cIdx });
                              }}
                              onBlur={() => setFocusedCell(null)}
                              onChange={(e) => handleCellChange(rIdx, cIdx, e.target.value)}
                              aria-label={`Ô ${colIndexToLetter(cIdx)}${rIdx + 1}`}
                              className={`w-full min-w-[96px] rounded bg-transparent px-2 py-1.5 text-xs text-[#152B30] outline-none dark:text-[#EBF7F5] ${
                                cell.bold ? 'font-bold' : 'font-normal'
                              } ${alignClass} ${cellImgCount > 0 ? 'pr-6' : ''}`}
                            />
                            {cellImgCount > 0 && (
                              <span
                                title={`Có ${cellImgCount} ảnh gắn tại ô ${colIndexToLetter(cIdx)}${rIdx + 1}`}
                                className="pointer-events-none absolute right-1 top-1/2 -translate-y-1/2 inline-flex items-center text-[#009E8F] dark:text-[#22D7BE]"
                              >
                                <ImageIcon className="h-3 w-3" aria-hidden="true" />
                              </span>
                            )}
                          </td>
                        );
                      })}
                      <td className="px-1.5 py-1 text-center">
                        <button
                          type="button"
                          onClick={() => handleDeleteRow(rIdx)}
                          aria-label={`Xóa dòng ${rIdx + 1}`}
                          disabled={grid.length <= 1}
                          className="rounded p-1 text-[#526C72] hover:text-[#DC3545] disabled:opacity-30"
                        >
                          <Trash2 className="h-3.5 w-3.5" aria-hidden="true" />
                        </button>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>

          {/* Embedded Sheet Images Strip (Exported natively into OOXML .xlsx drawings) */}
          {activeSheetImages.length > 0 && (
            <div
              data-testid="excel-sheet-images-panel"
              className={`shrink-0 space-y-2 rounded-xl border border-[#009E8F]/35 bg-[#F6FBF9] p-2.5 sm:p-3 dark:border-[#22D7BE]/30 dark:bg-[#0D1E22] ${
                isFullscreen ? 'max-h-[26vh] overflow-y-auto' : ''
              }`}
            >
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div className="flex items-center gap-1.5 text-xs font-bold text-[#152B30] dark:text-[#EBF7F5]">
                  <ImageIcon className="h-3.5 w-3.5 text-[#009E8F] dark:text-[#22D7BE]" aria-hidden="true" />
                  <span>
                    Ảnh nhúng trong &ldquo;{activeSheet.name}&rdquo; ({activeSheetImages.length})
                  </span>
                </div>
                <span className="text-[11px] text-[#526C72] dark:text-[#93B0B5]">
                  Tự động nhúng thật vào tệp Excel (.xlsx) &amp; Word khi xuất
                </span>
              </div>

              <div className="grid grid-cols-1 gap-2 sm:grid-cols-2">
                {activeSheetImages.map((img) => {
                  const anchorAddr = `${colIndexToLetter(img.anchorCol)}${img.anchorRow + 1}`;
                  return (
                    <div
                      key={img.id}
                      data-testid="excel-sheet-image-card"
                      className="flex gap-2.5 rounded-lg border border-[#DCE7E6] bg-white p-2 dark:border-[#1E353A] dark:bg-[#101F23]"
                    >
                      <div className="flex h-16 w-20 shrink-0 items-center justify-center overflow-hidden rounded-md border border-[#E6EFEF] bg-[#F6F9F9] dark:border-[#1B3136] dark:bg-[#0B1518]">
                        <img
                          src={img.dataUrl}
                          alt={img.name}
                          className="max-h-full max-w-full object-contain"
                        />
                      </div>
                      <div className="min-w-0 flex-1 space-y-1.5">
                        <div className="flex items-start justify-between gap-1.5">
                          <div className="min-w-0">
                            <div className="truncate text-xs font-semibold text-[#152B30] dark:text-[#EBF7F5]">
                              {img.name}
                            </div>
                            <div className="font-mono-num text-[10.5px] text-[#526C72] dark:text-[#93B0B5]">
                              Gắn ô <strong className="text-[#007A6E] dark:text-[#22D7BE]">{anchorAddr}</strong> · {img.widthPx}×{img.heightPx}px
                            </div>
                          </div>
                          <button
                            type="button"
                            onClick={() => handleDeleteSheetImage(img.id)}
                            aria-label={`Xóa ảnh ${img.name}`}
                            className="rounded p-1 text-[#526C72] hover:text-[#DC3545] dark:text-[#93B0B5]"
                          >
                            <Trash2 className="h-3.5 w-3.5" aria-hidden="true" />
                          </button>
                        </div>

                        <div className="flex items-center gap-2">
                          <input
                            type="range"
                            min={60}
                            max={480}
                            step={10}
                            value={img.widthPx}
                            onChange={(e) => handleResizeSheetImage(img.id, Number(e.target.value))}
                            aria-label={`Chỉnh chiều rộng ảnh ${img.name}`}
                            className="pb-slider flex-1"
                          />
                          <button
                            type="button"
                            onClick={() => handleReanchorSheetImageToSelectedCell(img.id)}
                            title={`Chuyển vị trí gắn ảnh sang ô đang chọn (${activeCellAddr})`}
                            className="inline-flex min-h-[24px] shrink-0 items-center gap-1 rounded border border-[#DCE7E6] bg-[#F6F9F9] px-1.5 font-mono-num text-[10px] font-semibold text-[#314A50] hover:border-[#009E8F] hover:text-[#007A6E] dark:border-[#1E353A] dark:bg-[#0D1A1E] dark:text-[#C4D8DC]"
                          >
                            <MapPin className="h-2.5 w-2.5" aria-hidden="true" />
                            <span>Ô {activeCellAddr}</span>
                          </button>
                        </div>
                      </div>
                    </div>
                  );
                })}
              </div>
            </div>
          )}
        </section>
      </div>
    </div>
  );
};
