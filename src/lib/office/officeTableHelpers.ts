import type { SpreadsheetCell, SpreadsheetMerge } from './officeImporters';

export type SpreadsheetBorderStyle =
  | 'none'
  | 'bottom'
  | 'bottom-double'
  | 'bottom-dashed'
  | 'all';

export interface TableResizeResult {
  grid: SpreadsheetCell[][];
  merges?: SpreadsheetMerge[];
  nextSelected: { row: number; col: number };
}

/**
 * Inserts a new blank row right after `afterRowIndex` (or at the end if out of bounds).
 */
export function insertSpreadsheetRow(
  grid: SpreadsheetCell[][],
  afterRowIndex: number,
  colCount: number,
  merges?: SpreadsheetMerge[]
): TableResizeResult {
  const safeCols = Math.max(1, colCount);
  const insertAt = Math.max(0, Math.min(grid.length, afterRowIndex + 1));
  const newRow: SpreadsheetCell[] = Array.from({ length: safeCols }, () => ({ value: '' }));
  const nextGrid = [
    ...grid.slice(0, insertAt),
    newRow,
    ...grid.slice(insertAt),
  ];

  const nextMerges = merges?.map((m) => ({
    ...m,
    sRow: m.sRow >= insertAt ? m.sRow + 1 : m.sRow,
    eRow: m.eRow >= insertAt ? m.eRow + 1 : m.eRow,
  }));

  return {
    grid: nextGrid,
    merges: nextMerges && nextMerges.length > 0 ? nextMerges : undefined,
    nextSelected: { row: insertAt, col: 0 },
  };
}

/**
 * Removes row at `rowIndex` while preserving at least 1 row and safely adjusting merges & selection.
 */
export function removeSpreadsheetRow(
  grid: SpreadsheetCell[][],
  rowIndex: number,
  selectedCol: number,
  merges?: SpreadsheetMerge[]
): TableResizeResult {
  if (grid.length <= 1) {
    return {
      grid,
      merges,
      nextSelected: { row: 0, col: Math.max(0, selectedCol) },
    };
  }
  const safeIdx = Math.max(0, Math.min(grid.length - 1, rowIndex));
  const nextGrid = grid.filter((_, r) => r !== safeIdx);

  const nextMerges = merges
    ?.map((m) => {
      if (m.sRow === safeIdx && m.eRow === safeIdx) return null;
      const sRow = m.sRow > safeIdx ? m.sRow - 1 : m.sRow;
      const eRow = m.eRow >= safeIdx ? Math.max(sRow, m.eRow - 1) : m.eRow;
      if (sRow === eRow && m.sCol === m.eCol) return null;
      return { ...m, sRow, eRow };
    })
    .filter((m): m is SpreadsheetMerge => m !== null);

  return {
    grid: nextGrid,
    merges: nextMerges && nextMerges.length > 0 ? nextMerges : undefined,
    nextSelected: {
      row: Math.min(safeIdx, nextGrid.length - 1),
      col: Math.max(0, selectedCol),
    },
  };
}

/**
 * Inserts a new column right after `afterColIndex` across every row.
 */
export function insertSpreadsheetColumn(
  grid: SpreadsheetCell[][],
  afterColIndex: number,
  colCount: number,
  merges?: SpreadsheetMerge[]
): TableResizeResult {
  const safeCols = Math.max(1, colCount);
  const insertAt = Math.max(0, Math.min(safeCols, afterColIndex + 1));

  const nextGrid = grid.map((row, rIdx) => {
    const padded = Array.from({ length: safeCols }, (_, ci) => ({
      ...(row[ci] ?? { value: '' }),
    }));
    const insertedCell: SpreadsheetCell = {
      value: rIdx === 0 ? `Cột ${safeCols + 1}` : '',
      bold: rIdx === 0,
    };
    return [...padded.slice(0, insertAt), insertedCell, ...padded.slice(insertAt)];
  });

  const nextMerges = merges?.map((m) => ({
    ...m,
    sCol: m.sCol >= insertAt ? m.sCol + 1 : m.sCol,
    eCol: m.eCol >= insertAt ? m.eCol + 1 : m.eCol,
  }));

  return {
    grid: nextGrid,
    merges: nextMerges && nextMerges.length > 0 ? nextMerges : undefined,
    nextSelected: { row: 0, col: insertAt },
  };
}

/**
 * Removes column at `colIndex` across every row while preserving at least 1 column.
 */
export function removeSpreadsheetColumn(
  grid: SpreadsheetCell[][],
  colIndex: number,
  selectedRow: number,
  colCount: number,
  merges?: SpreadsheetMerge[]
): TableResizeResult {
  const safeCols = Math.max(1, colCount);
  if (safeCols <= 1) {
    return {
      grid,
      merges,
      nextSelected: { row: Math.max(0, selectedRow), col: 0 },
    };
  }
  const safeIdx = Math.max(0, Math.min(safeCols - 1, colIndex));
  const nextGrid = grid.map((row) => {
    const padded = Array.from({ length: safeCols }, (_, ci) => ({
      ...(row[ci] ?? { value: '' }),
    }));
    return padded.filter((_, c) => c !== safeIdx);
  });

  const nextMerges = merges
    ?.map((m) => {
      if (m.sCol === safeIdx && m.eCol === safeIdx) return null;
      const sCol = m.sCol > safeIdx ? m.sCol - 1 : m.sCol;
      const eCol = m.eCol >= safeIdx ? Math.max(sCol, m.eCol - 1) : m.eCol;
      if (m.sRow === m.eRow && sCol === eCol) return null;
      return { ...m, sCol, eCol };
    })
    .filter((m): m is SpreadsheetMerge => m !== null);

  return {
    grid: nextGrid,
    merges: nextMerges && nextMerges.length > 0 ? nextMerges : undefined,
    nextSelected: {
      row: Math.max(0, Math.min(selectedRow, nextGrid.length - 1)),
      col: Math.min(safeIdx, safeCols - 2),
    },
  };
}

/**
 * Applies or toggles a horizontal divider border across an entire row in the spreadsheet grid.
 */
export function toggleRowDividerBorder(
  grid: SpreadsheetCell[][],
  rowIndex: number,
  colCount: number,
  style: Exclude<SpreadsheetBorderStyle, 'none' | 'all'>
): SpreadsheetCell[][] {
  if (rowIndex < 0 || rowIndex >= grid.length) return grid;
  const safeCols = Math.max(1, colCount);
  const currentRow = grid[rowIndex] ?? [];
  const allMatch = Array.from({ length: safeCols }, (_, c) => currentRow[c]?.borderStyle).every(
    (b) => b === style
  );
  const nextStyle: SpreadsheetBorderStyle | undefined = allMatch ? undefined : style;

  return grid.map((row, rIdx) => {
    if (rIdx !== rowIndex) return row;
    return Array.from({ length: safeCols }, (_, cIdx) => ({
      ...(row[cIdx] ?? { value: '' }),
      borderStyle: nextStyle,
    }));
  });
}
