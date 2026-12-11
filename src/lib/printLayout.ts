import { isComboPhotoSize, PAPER_SIZES } from './constants';
import type {
  PaperSize,
  PhotoSize,
  PlacedPhoto,
  PrintCalibrationSettings,
  PrintLayout,
  PrintLayoutResult,
  PrintPage,
} from '../types/photobooth';

export interface PrintLayoutInput {
  photoSize: Pick<PhotoSize, 'widthMm' | 'heightMm'> & Partial<Pick<PhotoSize, 'id' | 'category'>>;
  layout: PrintLayout;
  calibration?: PrintCalibrationSettings;
}

interface GridOption {
  cols: number;
  rows: number;
  photoW: number;
  photoH: number;
  rotated90: boolean;
}

interface ComboSlotTemplate {
  xMm: number;
  yMm: number;
  widthMm: number;
  heightMm: number;
  rotated90: boolean;
  sizeLabel: '3×4' | '4×6';
  row: number;
  col: number;
}

interface ComboPackingSolution {
  slots: ComboSlotTemplate[];
  count4x6: number;
  count3x4: number;
  bboxWidthMm: number;
  bboxHeightMm: number;
}

function computeGridFit(
  printableW: number,
  printableH: number,
  itemW: number,
  itemH: number,
  gapX: number,
  gapY: number
): { cols: number; rows: number } {
  if (itemW <= 0 || itemH <= 0 || printableW < itemW || printableH < itemH) {
    return { cols: 0, rows: 0 };
  }
  const cols = Math.floor((printableW + gapX + 1e-6) / (itemW + gapX));
  const rows = Math.floor((printableH + gapY + 1e-6) / (itemH + gapY));
  return { cols: Math.max(0, cols), rows: Math.max(0, rows) };
}

function packComboForTarget4x6(params: {
  target4x6: 2 | 4;
  printableW: number;
  printableH: number;
  w46: number;
  h46: number;
  w34: number;
  h34: number;
  gapX: number;
  gapY: number;
}): ComboPackingSolution | null {
  const { target4x6, printableW, printableH, w46, h46, w34, h34, gapX, gapY } = params;
  const shapes: Array<[number, number]> =
    target4x6 === 2
      ? [
          [1, 2],
          [2, 1],
        ]
      : [
          [2, 2],
          [4, 1],
          [1, 4],
        ];

  let best: ComboPackingSolution | null = null;

  const evaluateCandidate = (slots: ComboSlotTemplate[], count3x4: number) => {
    // Combo sheets ("Bộ ảnh thẻ") must include both 4x6 and at least 1 3x4 photo
    if (count3x4 <= 0) return;

    let maxRight = 0;
    let maxBottom = 0;
    for (const s of slots) {
      if (s.xMm + s.widthMm > maxRight) maxRight = s.xMm + s.widthMm;
      if (s.yMm + s.heightMm > maxBottom) maxBottom = s.yMm + s.heightMm;
    }

    if (maxRight > printableW + 1e-5 || maxBottom > printableH + 1e-5) {
      return;
    }

    if (
      !best ||
      count3x4 > best.count3x4 ||
      (count3x4 === best.count3x4 && maxRight * maxBottom < best.bboxWidthMm * best.bboxHeightMm)
    ) {
      best = {
        slots,
        count4x6: target4x6,
        count3x4,
        bboxWidthMm: maxRight,
        bboxHeightMm: maxBottom,
      };
    }
  };

  for (const [bCols, bRows] of shapes) {
    const blockW = bCols * w46 + Math.max(0, bCols - 1) * gapX;
    const blockH = bRows * h46 + Math.max(0, bRows - 1) * gapY;
    if (blockW > printableW + 1e-5 || blockH > printableH + 1e-5) {
      continue;
    }

    const base4x6: ComboSlotTemplate[] = [];
    for (let r = 0; r < bRows; r++) {
      for (let c = 0; c < bCols; c++) {
        base4x6.push({
          xMm: c * (w46 + gapX),
          yMm: r * (h46 + gapY),
          widthMm: w46,
          heightMm: h46,
          rotated90: true,
          sizeLabel: '4×6',
          row: r,
          col: c,
        });
      }
    }

    // Strategy A (Horizontal split):
    // Top-right band next to 4x6 block + full-width bottom band below 4x6 block
    {
      const slots: ComboSlotTemplate[] = [...base4x6];
      let count3x4 = 0;

      const rightStartX = blockW + gapX;
      const rightAvailW = printableW - rightStartX;
      const topRightFit = computeGridFit(rightAvailW, blockH, w34, h34, gapX, gapY);
      for (let r = 0; r < topRightFit.rows; r++) {
        for (let c = 0; c < topRightFit.cols; c++) {
          slots.push({
            xMm: rightStartX + c * (w34 + gapX),
            yMm: r * (h34 + gapY),
            widthMm: w34,
            heightMm: h34,
            rotated90: false,
            sizeLabel: '3×4',
            row: r,
            col: bCols + c,
          });
          count3x4++;
        }
      }

      const bottomStartY = blockH + gapY;
      const bottomAvailH = printableH - bottomStartY;
      const bottomFit = computeGridFit(printableW, bottomAvailH, w34, h34, gapX, gapY);
      for (let r = 0; r < bottomFit.rows; r++) {
        for (let c = 0; c < bottomFit.cols; c++) {
          slots.push({
            xMm: c * (w34 + gapX),
            yMm: bottomStartY + r * (h34 + gapY),
            widthMm: w34,
            heightMm: h34,
            rotated90: false,
            sizeLabel: '3×4',
            row: bRows + r,
            col: c,
          });
          count3x4++;
        }
      }

      evaluateCandidate(slots, count3x4);
    }

    // Strategy B (Vertical split):
    // Left-bottom band directly under 4x6 block + full-height right band beside 4x6 block
    {
      const slots: ComboSlotTemplate[] = [...base4x6];
      let count3x4 = 0;

      const belowStartY = blockH + gapY;
      const belowAvailH = printableH - belowStartY;
      const belowFit = computeGridFit(blockW, belowAvailH, w34, h34, gapX, gapY);
      for (let r = 0; r < belowFit.rows; r++) {
        for (let c = 0; c < belowFit.cols; c++) {
          slots.push({
            xMm: c * (w34 + gapX),
            yMm: belowStartY + r * (h34 + gapY),
            widthMm: w34,
            heightMm: h34,
            rotated90: false,
            sizeLabel: '3×4',
            row: bRows + r,
            col: c,
          });
          count3x4++;
        }
      }

      const rightStartX = blockW + gapX;
      const rightAvailW = printableW - rightStartX;
      const rightFit = computeGridFit(rightAvailW, printableH, w34, h34, gapX, gapY);
      for (let r = 0; r < rightFit.rows; r++) {
        for (let c = 0; c < rightFit.cols; c++) {
          slots.push({
            xMm: rightStartX + c * (w34 + gapX),
            yMm: r * (h34 + gapY),
            widthMm: w34,
            heightMm: h34,
            rotated90: false,
            sizeLabel: '3×4',
            row: r,
            col: bCols + c,
          });
          count3x4++;
        }
      }

      evaluateCandidate(slots, count3x4);
    }
  }

  return best;
}

function calculateComboPrintLayout(params: {
  paperWidthMm: number;
  paperHeightMm: number;
  printableWidthMm: number;
  printableHeightMm: number;
  marginMm: number;
  gapX: number;
  gapY: number;
  scaleX: number;
  scaleY: number;
  offsetX: number;
  offsetY: number;
  layout: PrintLayout;
}): PrintLayoutResult {
  const {
    paperWidthMm,
    paperHeightMm,
    printableWidthMm,
    printableHeightMm,
    marginMm,
    gapX,
    gapY,
    scaleX,
    scaleY,
    offsetX,
    offsetY,
    layout,
  } = params;

  // 4x6 cm placed horizontally (60 x 40 mm), 3x4 cm placed upright (30 x 40 mm)
  const w46 = 60 * scaleX;
  const h46 = 40 * scaleY;
  const w34 = 30 * scaleX;
  const h34 = 40 * scaleY;

  const sol2 = packComboForTarget4x6({
    target4x6: 2,
    printableW: printableWidthMm,
    printableH: printableHeightMm,
    w46,
    h46,
    w34,
    h34,
    gapX,
    gapY,
  });
  const sol4 = packComboForTarget4x6({
    target4x6: 4,
    printableW: printableWidthMm,
    printableH: printableHeightMm,
    w46,
    h46,
    w34,
    h34,
    gapX,
    gapY,
  });

  const supportedCombo4x6Counts: Array<2 | 4> = [];
  if (sol2) supportedCombo4x6Counts.push(2);
  if (sol4) supportedCombo4x6Counts.push(4);

  let chosen: ComboPackingSolution | null = null;
  if (layout.combo4x6Count === 4) {
    chosen = sol4 ?? sol2;
  } else if (layout.combo4x6Count === 2) {
    chosen = sol2 ?? sol4;
  } else {
    chosen = sol4 ?? sol2;
  }

  if (!chosen) {
    return {
      paperWidthMm,
      paperHeightMm,
      photoWidthMm: Number(w34.toFixed(3)),
      photoHeightMm: Number(h34.toFixed(3)),
      rotated90: false,
      rowsPerPage: 0,
      colsPerPage: 0,
      capacityPerPage: 0,
      totalPages: 0,
      pages: [],
      fits: false,
      isCombo: true,
      combo4x6CountPerPage: 0,
      combo3x4CountPerPage: 0,
      supportedCombo4x6Counts,
      errorMessage:
        'Khổ giấy hoặc lề trang hiện tại không đủ để xếp tối thiểu 2 ảnh 4×6 cm nằm ngang và ảnh 3×4 cm. Hãy giảm lề hoặc chọn khổ giấy lớn hơn.',
    };
  }

  const capacityPerPage = chosen.slots.length;
  const requestedQty = Math.max(1, Math.floor(layout.quantity));
  const totalPages = Math.ceil(requestedQty / capacityPerPage);

  const rawStartX = marginMm + (printableWidthMm - chosen.bboxWidthMm) / 2 + offsetX;
  const rawStartY = marginMm + (printableHeightMm - chosen.bboxHeightMm) / 2 + offsetY;
  const startX = Math.max(marginMm, Math.min(paperWidthMm - marginMm - chosen.bboxWidthMm, rawStartX));
  const startY = Math.max(marginMm, Math.min(paperHeightMm - marginMm - chosen.bboxHeightMm, rawStartY));

  const maxRow = chosen.slots.reduce((m, s) => Math.max(m, s.row + 1), 1);
  const maxCol = chosen.slots.reduce((m, s) => Math.max(m, s.col + 1), 1);

  const pages: PrintPage[] = [];
  for (let pageIndex = 0; pageIndex < totalPages; pageIndex++) {
    const remaining = requestedQty - pageIndex * capacityPerPage;
    const countOnPage = Math.min(capacityPerPage, remaining);
    const photos: PlacedPhoto[] = [];

    for (let i = 0; i < countOnPage; i++) {
      const slot = chosen.slots[i];
      photos.push({
        index: pageIndex * capacityPerPage + i,
        pageIndex,
        row: slot.row,
        col: slot.col,
        xMm: Number((startX + slot.xMm).toFixed(3)),
        yMm: Number((startY + slot.yMm).toFixed(3)),
        widthMm: Number(slot.widthMm.toFixed(3)),
        heightMm: Number(slot.heightMm.toFixed(3)),
        rotated90: slot.rotated90,
        sizeLabel: slot.sizeLabel,
      });
    }

    pages.push({
      pageIndex,
      paperWidthMm,
      paperHeightMm,
      printableWidthMm,
      printableHeightMm,
      rows: maxRow,
      cols: maxCol,
      photos,
    });
  }

  return {
    paperWidthMm,
    paperHeightMm,
    photoWidthMm: Number(w34.toFixed(3)),
    photoHeightMm: Number(h34.toFixed(3)),
    rotated90: false,
    rowsPerPage: maxRow,
    colsPerPage: maxCol,
    capacityPerPage,
    totalPages,
    pages,
    fits: true,
    isCombo: true,
    combo4x6CountPerPage: chosen.count4x6,
    combo3x4CountPerPage: chosen.count3x4,
    supportedCombo4x6Counts,
  };
}

export function getOrientedPaperDimensions(
  paper: Pick<PaperSize, 'widthMm' | 'heightMm'>,
  orientation: PrintLayout['orientation']
): { widthMm: number; heightMm: number } {
  const minSide = Math.min(paper.widthMm, paper.heightMm);
  const maxSide = Math.max(paper.widthMm, paper.heightMm);
  return orientation === 'portrait'
    ? { widthMm: minSide, heightMm: maxSide }
    : { widthMm: maxSide, heightMm: minSide };
}

export interface PaperPreviewBox {
  widthPx: number;
  heightPx: number;
  aspectRatio: number;
  scaleFactor: number;
}

/**
 * Computes exact pixel dimensions for the print-sheet preview stage.
 * Guarantees widthPx / heightPx strictly matches paperWidthMm / paperHeightMm
 * (never collapsing to a square) while scaling subtly by real physical paper size
 * relative to A4 (297mm) so switching A6 -> 10x15 -> A5 -> A4 visibly changes the sheet.
 */
export function computePaperPreviewBox(params: {
  paperWidthMm: number;
  paperHeightMm: number;
  maxWidthPx: number;
  maxHeightPx: number;
  referenceMaxSideMm?: number;
}): PaperPreviewBox {
  const safeW = Math.max(1, params.paperWidthMm);
  const safeH = Math.max(1, params.paperHeightMm);
  const maxW = Math.max(80, params.maxWidthPx);
  const maxH = Math.max(80, params.maxHeightPx);
  const refMax = Math.max(100, params.referenceMaxSideMm ?? 297);

  const longestMm = Math.max(safeW, safeH);
  const rawRatio = Math.max(0, Math.min(1, longestMm / refMax));
  // Smooth physical scale factor in [0.64, 1.0]: A6 (~0.82), A5 (~0.89), A4 (1.00)
  const scaleFactor = Number((0.64 + 0.36 * rawRatio).toFixed(4));

  const availW = maxW * scaleFactor;
  const availH = maxH * scaleFactor;
  const aspectRatio = safeW / safeH;

  let widthPx: number;
  let heightPx: number;
  if (availW / availH > aspectRatio) {
    heightPx = availH;
    widthPx = heightPx * aspectRatio;
  } else {
    widthPx = availW;
    heightPx = widthPx / aspectRatio;
  }

  return {
    widthPx: Math.max(40, Math.round(widthPx)),
    heightPx: Math.max(40, Math.round(heightPx)),
    aspectRatio: Number(aspectRatio.toFixed(4)),
    scaleFactor,
  };
}

/**
 * Pure mm-accurate Print Layout Engine for A6 / 10x15 / 4x6in / A5 / A4 sheets.
 * Guarantees no photo ever extends beyond [marginMm, paper - marginMm].
 */
export function calculatePrintLayout(input: PrintLayoutInput): PrintLayoutResult {
  const { photoSize, layout, calibration } = input;
  const paper = PAPER_SIZES[layout.paperId] ?? PAPER_SIZES.A6;
  const { widthMm: paperWidthMm, heightMm: paperHeightMm } = getOrientedPaperDimensions(
    paper,
    layout.orientation
  );

  const scaleX = calibration?.scaleX && calibration.scaleX > 0.5 && calibration.scaleX < 1.5
    ? calibration.scaleX
    : 1;
  const scaleY = calibration?.scaleY && calibration.scaleY > 0.5 && calibration.scaleY < 1.5
    ? calibration.scaleY
    : 1;
  const offsetX = calibration?.offsetXMm ?? 0;
  const offsetY = calibration?.offsetYMm ?? 0;

  const marginMm = Math.max(0, layout.marginMm);
  const gapX = Math.max(0, layout.gapXMm);
  const gapY = Math.max(0, layout.gapYMm);

  const printableWidthMm = Math.max(0, paperWidthMm - marginMm * 2);
  const printableHeightMm = Math.max(0, paperHeightMm - marginMm * 2);

  if (isComboPhotoSize(photoSize)) {
    return calculateComboPrintLayout({
      paperWidthMm,
      paperHeightMm,
      printableWidthMm,
      printableHeightMm,
      marginMm,
      gapX,
      gapY,
      scaleX,
      scaleY,
      offsetX,
      offsetY,
      layout,
    });
  }

  const unrotatedW = photoSize.widthMm * scaleX;
  const unrotatedH = photoSize.heightMm * scaleY;
  const rotatedW = photoSize.heightMm * scaleX;
  const rotatedH = photoSize.widthMm * scaleY;

  const normalFit = computeGridFit(printableWidthMm, printableHeightMm, unrotatedW, unrotatedH, gapX, gapY);
  const rotatedFit = computeGridFit(printableWidthMm, printableHeightMm, rotatedW, rotatedH, gapX, gapY);

  const normalOption: GridOption = {
    cols: normalFit.cols,
    rows: normalFit.rows,
    photoW: unrotatedW,
    photoH: unrotatedH,
    rotated90: false,
  };

  const rotatedOption: GridOption = {
    cols: rotatedFit.cols,
    rows: rotatedFit.rows,
    photoW: rotatedW,
    photoH: rotatedH,
    rotated90: true,
  };

  let chosen: GridOption;
  if (layout.autoRotatePhoto) {
    const normalCap = normalOption.cols * normalOption.rows;
    const rotatedCap = rotatedOption.cols * rotatedOption.rows;
    chosen = rotatedCap > normalCap ? rotatedOption : normalOption;
  } else {
    chosen = layout.rotatePhoto90 ? rotatedOption : normalOption;
  }

  const capacityPerPage = chosen.cols * chosen.rows;
  const requestedQty = Math.max(1, Math.floor(layout.quantity));

  if (capacityPerPage <= 0) {
    return {
      paperWidthMm,
      paperHeightMm,
      photoWidthMm: chosen.photoW,
      photoHeightMm: chosen.photoH,
      rotated90: chosen.rotated90,
      rowsPerPage: 0,
      colsPerPage: 0,
      capacityPerPage: 0,
      totalPages: 0,
      pages: [],
      fits: false,
      errorMessage:
        'Kích thước ảnh hoặc lề trang hiện tại vượt quá vùng in an toàn của khổ giấy. Hãy giảm lề hoặc chọn khổ giấy lớn hơn.',
    };
  }

  const totalPages = Math.ceil(requestedQty / capacityPerPage);
  const pages: PrintPage[] = [];

  for (let pageIndex = 0; pageIndex < totalPages; pageIndex++) {
    const remaining = requestedQty - pageIndex * capacityPerPage;
    const countOnPage = Math.min(capacityPerPage, remaining);

    // Center the actual occupied rows & cols inside printable area
    const usedCols = Math.min(chosen.cols, countOnPage);
    const usedRows = Math.ceil(countOnPage / chosen.cols);

    const gridW = usedCols * chosen.photoW + Math.max(0, usedCols - 1) * gapX;
    const gridH = usedRows * chosen.photoH + Math.max(0, usedRows - 1) * gapY;

    const rawStartX = marginMm + (printableWidthMm - gridW) / 2 + offsetX;
    const rawStartY = marginMm + (printableHeightMm - gridH) / 2 + offsetY;

    // Clamp inside safe print bounds so calibration offset never pushes photo out of safe zone
    const startX = Math.max(marginMm, Math.min(paperWidthMm - marginMm - gridW, rawStartX));
    const startY = Math.max(marginMm, Math.min(paperHeightMm - marginMm - gridH, rawStartY));

    const photos: PlacedPhoto[] = [];
    for (let i = 0; i < countOnPage; i++) {
      const row = Math.floor(i / chosen.cols);
      const col = i % chosen.cols;

      // Center an incomplete final row nicely within usedCols
      const itemsInThisRow = row === usedRows - 1
        ? countOnPage - row * chosen.cols
        : usedCols;
      const rowWidth = itemsInThisRow * chosen.photoW + Math.max(0, itemsInThisRow - 1) * gapX;
      const rowStartX = marginMm + (printableWidthMm - rowWidth) / 2 + offsetX;
      const clampedRowStartX = Math.max(
        marginMm,
        Math.min(paperWidthMm - marginMm - rowWidth, rowStartX)
      );

      const xMm = (usedRows === 1 || itemsInThisRow < usedCols ? clampedRowStartX : startX) +
        col * (chosen.photoW + gapX);
      const yMm = startY + row * (chosen.photoH + gapY);

      photos.push({
        index: pageIndex * capacityPerPage + i,
        pageIndex,
        row,
        col,
        xMm: Number(xMm.toFixed(3)),
        yMm: Number(yMm.toFixed(3)),
        widthMm: Number(chosen.photoW.toFixed(3)),
        heightMm: Number(chosen.photoH.toFixed(3)),
        rotated90: chosen.rotated90,
      });
    }

    pages.push({
      pageIndex,
      paperWidthMm,
      paperHeightMm,
      printableWidthMm,
      printableHeightMm,
      rows: usedRows,
      cols: usedCols,
      photos,
    });
  }

  return {
    paperWidthMm,
    paperHeightMm,
    photoWidthMm: Number(chosen.photoW.toFixed(3)),
    photoHeightMm: Number(chosen.photoH.toFixed(3)),
    rotated90: chosen.rotated90,
    rowsPerPage: chosen.rows,
    colsPerPage: chosen.cols,
    capacityPerPage,
    totalPages,
    pages,
    fits: true,
  };
}

/**
 * Selects a paper size and automatically sets `quantity` to fill 1 full page
 * (`capacityPerPage`) for the current photo size, orientation, margins, gaps, and calibration.
 * For Bộ ảnh thẻ (combo), auto-picks 4 horizontal 4x6 on larger sheets (A5/A4) or 2 on smaller sheets
 * unless an explicit supported `combo4x6Count` is passed.
 */
export function applyPaperSizeWithAutoFill(params: {
  paperId: PrintLayout['paperId'];
  photoSize: Pick<PhotoSize, 'widthMm' | 'heightMm'> & Partial<Pick<PhotoSize, 'id' | 'category'>>;
  layout: PrintLayout;
  calibration?: PrintCalibrationSettings;
  combo4x6Count?: 2 | 4;
}): PrintLayout {
  const probeLayout: PrintLayout = {
    ...params.layout,
    paperId: params.paperId,
    combo4x6Count: params.combo4x6Count,
  };

  if (isComboPhotoSize(params.photoSize)) {
    const probe = calculatePrintLayout({
      photoSize: params.photoSize,
      layout: { ...probeLayout, combo4x6Count: undefined },
      calibration: params.calibration,
    });
    const supported = probe.supportedCombo4x6Counts ?? [];
    const chosenComboCount: 2 | 4 =
      params.combo4x6Count && supported.includes(params.combo4x6Count)
        ? params.combo4x6Count
        : supported.includes(4)
          ? 4
          : 2;

    const finalLayout: PrintLayout = {
      ...probeLayout,
      combo4x6Count: chosenComboCount,
    };
    const computed = calculatePrintLayout({
      photoSize: params.photoSize,
      layout: finalLayout,
      calibration: params.calibration,
    });
    return {
      ...finalLayout,
      quantity: computed.capacityPerPage > 0 ? computed.capacityPerPage : 1,
    };
  }

  const computed = calculatePrintLayout({
    photoSize: params.photoSize,
    layout: probeLayout,
    calibration: params.calibration,
  });
  return {
    ...probeLayout,
    quantity: computed.capacityPerPage > 0 ? computed.capacityPerPage : 1,
  };
}
