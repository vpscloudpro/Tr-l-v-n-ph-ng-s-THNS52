import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  Check,
  Download,
  Eye,
  EyeOff,
  ImagePlus,
  Minus,
  Plus,
  Replace,
  RotateCcw,
  Search,
  Trash2,
  Type,
  ZoomIn,
  ZoomOut,
} from 'lucide-react';
import {
  applyRealPdfTextEdits,
  defaultBrowserFontLoader,
  type EditablePdfTextBlock,
  type PdfFreeTextInsertion,
  type PdfImageInsertion,
  type PdfLineInsertion,
  type PdfLineOrientation,
  type PdfLineStyle,
  type PdfRealTextEdit,
  type RealPdfFontFamily,
} from '../../lib/office/pdfContentEditor';
import { readUploadedImageFile } from '../../lib/office/officeImageHelpers';
import {
  renderPdfPageToCanvas,
  sampleBlockColorsFromCanvas,
  type LoadedPdfDocument,
} from '../../lib/office/pdfBrowserEngine';
import { ND30_SPEC } from '../../lib/office/nd30Format';
import {
  computeEffectiveScale,
  computeFitScale,
  stepPreviewScale,
  type PaperPreviewScaleMode,
} from '../../lib/office/paperPreview';
import { triggerBytesDownload } from '../../lib/office/officeExports';

interface PdfRealTextEditorProps {
  pdfDoc: LoadedPdfDocument;
  pdfBytes: Uint8Array;
  fileName: string;
  currentPage: number;
  numPages: number;
  editableBlocksByPage: EditablePdfTextBlock[][];
  zoomMode: PaperPreviewScaleMode;
  customZoom: number;
  onSetZoomMode: (mode: PaperPreviewScaleMode) => void;
  onSetCustomZoom: (scale: number) => void;
  onPdfBytesUpdated: (newBytes: Uint8Array, statusMsg: string) => Promise<void>;
  onError: (msg: string | null) => void;
}

export const PdfRealTextEditor: React.FC<PdfRealTextEditorProps> = ({
  pdfDoc,
  pdfBytes,
  fileName,
  currentPage,
  numPages,
  editableBlocksByPage,
  zoomMode,
  customZoom,
  onSetZoomMode,
  onSetCustomZoom,
  onPdfBytesUpdated,
  onError,
}) => {
  const [subMode, setSubMode] = useState<'edit-real' | 'insert-new' | 'insert-image' | 'insert-line'>('edit-real');
  const [showGuides, setShowGuides] = useState<boolean>(true);
  const [selectedBlockId, setSelectedBlockId] = useState<string | null>(null);
  const [editsByBlockId, setEditsByBlockId] = useState<Record<string, PdfRealTextEdit>>({});
  const [sampledColors, setSampledColors] = useState<
    Record<string, { textColorHex: string; bgColorHex: string }>
  >({});
  const [isApplying, setIsApplying] = useState<boolean>(false);
  const [hasAppliedAtLeastOnce, setHasAppliedAtLeastOnce] = useState<boolean>(false);

  // Find & Replace state
  const [findQuery, setFindQuery] = useState<string>('');
  const [replaceValue, setReplaceValue] = useState<string>('');
  const [replaceAllPages, setReplaceAllPages] = useState<boolean>(false);
  const [listFilter, setListFilter] = useState<string>('');

  // Optional Insert New Vector Text state (for blank margins / scanned PDFs)
  const [insertions, setInsertions] = useState<PdfFreeTextInsertion[]>([]);
  const [insertText, setInsertText] = useState<string>('');
  const [insertFont, setInsertFont] = useState<RealPdfFontFamily>('Times New Roman');
  const [insertSizePt, setInsertSizePt] = useState<number>(14);
  const [insertBold, setInsertBold] = useState<boolean>(false);
  const [insertColor, setInsertColor] = useState<string>('#152B30');
  const [insertXRatio, setInsertXRatio] = useState<number>(0.12);
  const [insertYRatio, setInsertYRatio] = useState<number>(0.14);

  // Embedded Image Insertions state
  const [imageInsertions, setImageInsertions] = useState<PdfImageInsertion[]>([]);
  const [selectedImageId, setSelectedImageId] = useState<string | null>(null);
  const imageDragRef = useRef<{
    id: string;
    mode: 'move' | 'resize';
    startClientX: number;
    startClientY: number;
    origX: number;
    origY: number;
    origW: number;
    origH: number;
    stageW: number;
    stageH: number;
  } | null>(null);

  // Embedded Vector Line Insertions state
  const [lineInsertions, setLineInsertions] = useState<PdfLineInsertion[]>([]);
  const [selectedLineId, setSelectedLineId] = useState<string | null>(null);
  const lineDragRef = useRef<{
    id: string;
    mode: 'move' | 'resize';
    orientation: PdfLineOrientation;
    startClientX: number;
    startClientY: number;
    origX: number;
    origY: number;
    origLen: number;
    stageW: number;
    stageH: number;
  } | null>(null);

  // Stage sizing & canvas rendering
  const [stageWidth, setStageWidth] = useState<number>(0);
  const [pageNaturalSize, setPageNaturalSize] = useState<{ width: number; height: number }>({
    width: 595,
    height: 842,
  });

  const canvasRef = useRef<HTMLCanvasElement>(null);
  const pageContainerRef = useRef<HTMLDivElement>(null);
  const stageRef = useRef<HTMLDivElement>(null);
  const editTextareaRef = useRef<HTMLTextAreaElement>(null);
  const imageUploadInputRef = useRef<HTMLInputElement>(null);

  // Reset pending edits when a brand-new PDF file or freshly applied PDF loads
  useEffect(() => {
    setEditsByBlockId({});
    setInsertions([]);
    setImageInsertions([]);
    setSelectedImageId(null);
    setLineInsertions([]);
    setSelectedLineId(null);
    setSelectedBlockId(null);
    setSampledColors({});
  }, [pdfDoc]);

  const currentPageBlocks = useMemo(
    () => editableBlocksByPage[currentPage - 1] ?? [],
    [editableBlocksByPage, currentPage]
  );

  // Auto-select first block on page if none selected (keeps desktop/mobile panel immediately useful)
  useEffect(() => {
    if (
      selectedBlockId &&
      currentPageBlocks.some((b) => b.id === selectedBlockId)
    ) {
      return;
    }
    setSelectedBlockId(currentPageBlocks[0]?.id ?? null);
  }, [currentPageBlocks, selectedBlockId]);

  useEffect(() => {
    const stage = stageRef.current;
    if (!stage) return;
    const updateWidth = () => {
      if (stage.clientWidth > 0) setStageWidth(stage.clientWidth);
    };
    updateWidth();
    if (typeof ResizeObserver === 'undefined') return;
    const ro = new ResizeObserver(() => updateWidth());
    ro.observe(stage);
    return () => ro.disconnect();
  }, [pdfDoc]);

  const pdfCssBaseWidth = Math.round(pageNaturalSize.width * (96 / 72));
  const pdfCssBaseHeight = Math.round(pageNaturalSize.height * (96 / 72));
  const effectiveStageWidth = stageWidth > 0 ? stageWidth : 340;
  const pdfFitScale = useMemo(
    () =>
      computeFitScale(
        effectiveStageWidth,
        pdfCssBaseWidth,
        effectiveStageWidth < 520 ? 16 : 32
      ),
    [effectiveStageWidth, pdfCssBaseWidth]
  );
  const effectiveZoom = useMemo(
    () => computeEffectiveScale(zoomMode, pdfFitScale, customZoom),
    [zoomMode, pdfFitScale, customZoom]
  );
  const renderedCanvasCssWidth = Math.max(160, Math.round(pdfCssBaseWidth * effectiveZoom));
  const renderedCanvasCssHeight = Math.max(200, Math.round(pdfCssBaseHeight * effectiveZoom));

  const backingRenderScale = useMemo(() => {
    const target = Math.min(2.4, Math.max(1.8, effectiveZoom * (96 / 72) * 1.25));
    return Math.round(target * 4) / 4;
  }, [effectiveZoom]);

  // Render active page to canvas and sample real foreground/background pixel colors for each text block
  useEffect(() => {
    if (!pdfDoc || !canvasRef.current) return;
    let cancelled = false;

    (async () => {
      try {
        const page = await pdfDoc.getPage(currentPage);
        if (cancelled) return;
        const vp1 = page.getViewport({ scale: 1.0 });
        setPageNaturalSize((prev) =>
          Math.abs(prev.width - vp1.width) > 1 || Math.abs(prev.height - vp1.height) > 1
            ? { width: vp1.width, height: vp1.height }
            : prev
        );
        if (!canvasRef.current) return;
        await renderPdfPageToCanvas(pdfDoc, currentPage, canvasRef.current, backingRenderScale);
        if (cancelled || !canvasRef.current) return;

        const blocks = editableBlocksByPage[currentPage - 1] ?? [];
        if (blocks.length > 0) {
          const colors = sampleBlockColorsFromCanvas(
            canvasRef.current,
            blocks,
            vp1.width,
            vp1.height
          );
          setSampledColors((prev) => ({ ...prev, ...colors }));
        }
      } catch {
        if (!cancelled) {
          onError('Không thể hiển thị trang PDF để chỉnh sửa chữ.');
        }
      }
    })();

    return () => {
      cancelled = true;
    };
  }, [pdfDoc, currentPage, backingRenderScale, editableBlocksByPage, onError]);

  const resolveBlockWithColors = (block: EditablePdfTextBlock): EditablePdfTextBlock => {
    const sampled = sampledColors[block.id];
    if (!sampled) return block;
    return {
      ...block,
      textColorHex: sampled.textColorHex,
      bgColorHex: sampled.bgColorHex,
    };
  };

  const selectedBlock = useMemo(() => {
    if (!selectedBlockId) return null;
    const raw = currentPageBlocks.find((b) => b.id === selectedBlockId);
    return raw ? resolveBlockWithColors(raw) : null;
  }, [currentPageBlocks, selectedBlockId, sampledColors]);

  const activeEdit: PdfRealTextEdit | null = useMemo(() => {
    if (!selectedBlock) return null;
    const existing = editsByBlockId[selectedBlock.id];
    if (existing) return existing;
    return {
      blockId: selectedBlock.id,
      pageNumber: selectedBlock.pageNumber,
      originalText: selectedBlock.originalText,
      newText: selectedBlock.originalText,
      x: selectedBlock.x,
      y: selectedBlock.y,
      width: selectedBlock.width,
      height: selectedBlock.height,
      fontFamily: selectedBlock.fontFamily,
      fontSizePt: selectedBlock.fontSizePt,
      bold: selectedBlock.bold,
      italic: selectedBlock.italic,
      colorHex: selectedBlock.textColorHex,
      bgColorHex: selectedBlock.bgColorHex,
      spans: selectedBlock.spans,
    };
  }, [selectedBlock, editsByBlockId]);

  const upsertEditForBlock = (
    block: EditablePdfTextBlock,
    patch: Partial<PdfRealTextEdit>
  ) => {
    const enriched = resolveBlockWithColors(block);
    setEditsByBlockId((prev) => {
      const current: PdfRealTextEdit = prev[enriched.id] ?? {
        blockId: enriched.id,
        pageNumber: enriched.pageNumber,
        originalText: enriched.originalText,
        newText: enriched.originalText,
        x: enriched.x,
        y: enriched.y,
        width: enriched.width,
        height: enriched.height,
        fontFamily: enriched.fontFamily,
        fontSizePt: enriched.fontSizePt,
        bold: enriched.bold,
        italic: enriched.italic,
        colorHex: enriched.textColorHex,
        bgColorHex: enriched.bgColorHex,
        spans: enriched.spans,
      };
      const next: PdfRealTextEdit = { ...current, ...patch };
      // If reverted to exact original text & styling, remove from pending map
      const isUnchanged =
        next.newText === enriched.originalText &&
        next.fontFamily === enriched.fontFamily &&
        Math.abs(next.fontSizePt - enriched.fontSizePt) < 0.1 &&
        next.bold === enriched.bold &&
        next.italic === enriched.italic &&
        next.colorHex.toUpperCase() === enriched.textColorHex.toUpperCase();
      if (isUnchanged) {
        const copy = { ...prev };
        delete copy[enriched.id];
        return copy;
      }
      return { ...prev, [enriched.id]: next };
    });
  };

  const handleSelectBlock = (block: EditablePdfTextBlock, shouldFocusInput = true) => {
    setSubMode('edit-real');
    setSelectedBlockId(block.id);
    if (shouldFocusInput) {
      requestAnimationFrame(() => {
        editTextareaRef.current?.focus();
      });
    }
  };

  const handleRevertBlockEdit = (blockId: string) => {
    setEditsByBlockId((prev) => {
      const next = { ...prev };
      delete next[blockId];
      return next;
    });
  };

  const handleDeleteBlockText = (block: EditablePdfTextBlock) => {
    upsertEditForBlock(block, { newText: '' });
  };

  const handleFindAndReplace = () => {
    const needle = findQuery.trim();
    if (!needle) {
      onError('Nhập từ khóa cần tìm trước khi thay thế.');
      return;
    }
    onError(null);
    const lowerNeedle = needle.toLowerCase();
    const targetPages = replaceAllPages
      ? editableBlocksByPage
      : [editableBlocksByPage[currentPage - 1] ?? []];

    let replacedBlocks = 0;
    const updates: Record<string, PdfRealTextEdit> = {};

    for (const blocks of targetPages) {
      for (const rawBlock of blocks) {
        const block = resolveBlockWithColors(rawBlock);
        const existing = editsByBlockId[block.id];
        const sourceText = existing ? existing.newText : block.originalText;
        if (!sourceText.toLowerCase().includes(lowerNeedle)) continue;

        const escaped = needle.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
        const nextText = sourceText.replace(new RegExp(escaped, 'gi'), replaceValue);
        if (nextText !== sourceText) {
          replacedBlocks++;
          updates[block.id] = {
            ...(existing ?? {
              blockId: block.id,
              pageNumber: block.pageNumber,
              originalText: block.originalText,
              x: block.x,
              y: block.y,
              width: block.width,
              height: block.height,
              fontFamily: block.fontFamily,
              fontSizePt: block.fontSizePt,
              bold: block.bold,
              italic: block.italic,
              colorHex: block.textColorHex,
              bgColorHex: block.bgColorHex,
              spans: block.spans,
            }),
            newText: nextText,
          };
        }
      }
    }

    if (replacedBlocks === 0) {
      onError(`Không tìm thấy "${needle}" ${replaceAllPages ? 'trong toàn bộ PDF' : `trên trang ${currentPage}`}.`);
      return;
    }

    setEditsByBlockId((prev) => ({ ...prev, ...updates }));
    const firstId = Object.keys(updates)[0];
    if (firstId && currentPageBlocks.some((b) => b.id === firstId)) {
      setSelectedBlockId(firstId);
    }
  };

  const handleCanvasClickForInsert = (e: React.MouseEvent<HTMLCanvasElement>) => {
    if (subMode !== 'insert-new' || !canvasRef.current) return;
    const rect = canvasRef.current.getBoundingClientRect();
    const xRatio = Math.max(0.02, Math.min(0.88, (e.clientX - rect.left) / rect.width));
    const yRatio = Math.max(0.02, Math.min(0.92, (e.clientY - rect.top) / rect.height));
    setInsertXRatio(Number(xRatio.toFixed(3)));
    setInsertYRatio(Number(yRatio.toFixed(3)));
  };

  const handleAddFreeInsertion = () => {
    if (!insertText.trim()) {
      onError('Nhập nội dung chữ cần chèn thêm.');
      return;
    }
    onError(null);
    setInsertions((prev) => [
      ...prev,
      {
        id: `ins-${Date.now()}`,
        pageNumber: currentPage,
        xRatio: insertXRatio,
        yRatio: insertYRatio,
        text: insertText.trim(),
        fontFamily: insertFont,
        fontSizePt: insertSizePt,
        bold: insertBold,
        italic: false,
        colorHex: insertColor,
      },
    ]);
    setInsertText('');
  };

  const handleUploadPdfImages = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = Array.from(e.target.files ?? []);
    e.target.value = '';
    if (files.length === 0) return;
    onError(null);

    try {
      const pageAspect = pageNaturalSize.width / Math.max(1, pageNaturalSize.height);
      const created: PdfImageInsertion[] = [];
      for (let i = 0; i < files.length; i++) {
        const uploaded = await readUploadedImageFile(files[i], 1800);
        const imgAspect = uploaded.height / Math.max(1, uploaded.width);
        let widthRatio = 0.34;
        let heightRatio = widthRatio * pageAspect * imgAspect;
        if (heightRatio > 0.48) {
          const factor = 0.48 / heightRatio;
          widthRatio *= factor;
          heightRatio = 0.48;
        }
        const offsetStep = (i % 4) * 0.04;
        const xRatio = Math.max(0.04, Math.min(0.96 - widthRatio, 0.5 - widthRatio / 2 + offsetStep));
        const yRatio = Math.max(0.04, Math.min(0.96 - heightRatio, 0.32 + offsetStep));

        created.push({
          id: `pdf-img-${Date.now()}-${i}`,
          pageNumber: currentPage,
          name: uploaded.name,
          dataUrl: uploaded.dataUrl,
          xRatio: Number(xRatio.toFixed(4)),
          yRatio: Number(yRatio.toFixed(4)),
          widthRatio: Number(widthRatio.toFixed(4)),
          heightRatio: Number(heightRatio.toFixed(4)),
          opacity: 1,
        });
      }

      setImageInsertions((prev) => [...prev, ...created]);
      if (created.length > 0) {
        setSelectedImageId(created[created.length - 1].id);
        setSubMode('insert-image');
      }
    } catch (err) {
      onError(err instanceof Error ? err.message : 'Không thể tải ảnh lên trang PDF.');
    }
  };

  const handleUpdateImageInsertion = (
    id: string,
    patch: Partial<PdfImageInsertion>
  ) => {
    setImageInsertions((prev) =>
      prev.map((img) => {
        if (img.id !== id) return img;
        const next = { ...img, ...patch };
        next.xRatio = Math.max(0, Math.min(Math.max(0, 1 - next.widthRatio), next.xRatio));
        next.yRatio = Math.max(0, Math.min(Math.max(0, 1 - next.heightRatio), next.yRatio));
        return next;
      })
    );
  };

  const handleResizePdfImageWidthPct = (id: string, widthPct: number) => {
    setImageInsertions((prev) =>
      prev.map((img) => {
        if (img.id !== id) return img;
        const ratioHPerW = img.heightRatio / Math.max(0.01, img.widthRatio);
        let nextW = Math.max(0.06, Math.min(0.96, widthPct / 100));
        let nextH = nextW * ratioHPerW;
        if (nextH > 0.96) {
          nextH = 0.96;
          nextW = nextH / ratioHPerW;
        }
        return {
          ...img,
          widthRatio: Number(nextW.toFixed(4)),
          heightRatio: Number(nextH.toFixed(4)),
          xRatio: Math.max(0, Math.min(1 - nextW, img.xRatio)),
          yRatio: Math.max(0, Math.min(1 - nextH, img.yRatio)),
        };
      })
    );
  };

  const handleDeletePdfImage = (id: string) => {
    setImageInsertions((prev) => prev.filter((img) => img.id !== id));
    if (selectedImageId === id) {
      setSelectedImageId(null);
    }
  };

  const startImagePointerDrag = (
    e: React.PointerEvent<HTMLElement>,
    img: PdfImageInsertion,
    mode: 'move' | 'resize'
  ) => {
    e.stopPropagation();
    e.preventDefault();
    const box = pageContainerRef.current?.getBoundingClientRect();
    if (!box || box.width <= 0 || box.height <= 0) return;

    setSelectedImageId(img.id);
    setSubMode('insert-image');
    imageDragRef.current = {
      id: img.id,
      mode,
      startClientX: e.clientX,
      startClientY: e.clientY,
      origX: img.xRatio,
      origY: img.yRatio,
      origW: img.widthRatio,
      origH: img.heightRatio,
      stageW: box.width,
      stageH: box.height,
    };

    const handleMove = (ev: PointerEvent) => {
      const drag = imageDragRef.current;
      if (!drag) return;
      const dx = (ev.clientX - drag.startClientX) / drag.stageW;
      const dy = (ev.clientY - drag.startClientY) / drag.stageH;

      setImageInsertions((prev) =>
        prev.map((item) => {
          if (item.id !== drag.id) return item;
          if (drag.mode === 'move') {
            const nx = Math.max(0, Math.min(1 - drag.origW, drag.origX + dx));
            const ny = Math.max(0, Math.min(1 - drag.origH, drag.origY + dy));
            return {
              ...item,
              xRatio: Number(nx.toFixed(4)),
              yRatio: Number(ny.toFixed(4)),
            };
          }
          const ratioHPerW = drag.origH / Math.max(0.01, drag.origW);
          let nextW = Math.max(0.06, Math.min(1 - drag.origX, drag.origW + dx));
          let nextH = nextW * ratioHPerW;
          if (drag.origY + nextH > 1) {
            nextH = Math.max(0.04, 1 - drag.origY);
            nextW = nextH / ratioHPerW;
          }
          return {
            ...item,
            widthRatio: Number(nextW.toFixed(4)),
            heightRatio: Number(nextH.toFixed(4)),
          };
        })
      );
    };

    const handleUp = () => {
      imageDragRef.current = null;
      window.removeEventListener('pointermove', handleMove);
      window.removeEventListener('pointerup', handleUp);
    };

    window.addEventListener('pointermove', handleMove);
    window.addEventListener('pointerup', handleUp);
  };

  const handleAddPdfLine = (orientation: PdfLineOrientation) => {
    onError(null);
    const samePageCount = lineInsertions.filter((l) => l.pageNumber === currentPage).length;
    const step = (samePageCount % 5) * 0.045;
    const created: PdfLineInsertion =
      orientation === 'horizontal'
        ? {
            id: `pdf-line-${Date.now()}-${samePageCount}`,
            pageNumber: currentPage,
            orientation: 'horizontal',
            xRatio: 0.1,
            yRatio: Number(Math.min(0.88, 0.36 + step).toFixed(4)),
            lengthRatio: 0.8,
            thicknessPt: 1.5,
            style: 'solid',
            colorHex: '#000000',
          }
        : {
            id: `pdf-line-${Date.now()}-${samePageCount}`,
            pageNumber: currentPage,
            orientation: 'vertical',
            xRatio: Number(Math.min(0.88, 0.5 + step).toFixed(4)),
            yRatio: 0.16,
            lengthRatio: 0.55,
            thicknessPt: 1.5,
            style: 'solid',
            colorHex: '#000000',
          };
    setLineInsertions((prev) => [...prev, created]);
    setSelectedLineId(created.id);
    setSubMode('insert-line');
  };

  const handleUpdateLineInsertion = (id: string, patch: Partial<PdfLineInsertion>) => {
    setLineInsertions((prev) =>
      prev.map((line) => {
        if (line.id !== id) return line;
        const next: PdfLineInsertion = { ...line, ...patch };
        next.lengthRatio = Math.max(0.06, Math.min(0.98, next.lengthRatio));
        if (next.orientation === 'horizontal') {
          next.xRatio = Math.max(0.01, Math.min(Math.max(0.01, 0.99 - next.lengthRatio), next.xRatio));
          next.yRatio = Math.max(0.02, Math.min(0.98, next.yRatio));
        } else {
          next.xRatio = Math.max(0.02, Math.min(0.98, next.xRatio));
          next.yRatio = Math.max(0.01, Math.min(Math.max(0.01, 0.99 - next.lengthRatio), next.yRatio));
        }
        return next;
      })
    );
  };

  const handleDeletePdfLine = (id: string) => {
    setLineInsertions((prev) => prev.filter((line) => line.id !== id));
    if (selectedLineId === id) {
      setSelectedLineId(null);
    }
  };

  const startLinePointerDrag = (
    e: React.PointerEvent<HTMLElement>,
    line: PdfLineInsertion,
    mode: 'move' | 'resize'
  ) => {
    e.stopPropagation();
    e.preventDefault();
    const box = pageContainerRef.current?.getBoundingClientRect();
    if (!box || box.width <= 0 || box.height <= 0) return;

    setSelectedLineId(line.id);
    setSubMode('insert-line');
    lineDragRef.current = {
      id: line.id,
      mode,
      orientation: line.orientation,
      startClientX: e.clientX,
      startClientY: e.clientY,
      origX: line.xRatio,
      origY: line.yRatio,
      origLen: line.lengthRatio,
      stageW: box.width,
      stageH: box.height,
    };

    const handleMove = (ev: PointerEvent) => {
      const drag = lineDragRef.current;
      if (!drag) return;
      const dx = (ev.clientX - drag.startClientX) / drag.stageW;
      const dy = (ev.clientY - drag.startClientY) / drag.stageH;

      setLineInsertions((prev) =>
        prev.map((item) => {
          if (item.id !== drag.id) return item;
          if (drag.mode === 'move') {
            if (drag.orientation === 'horizontal') {
              const nx = Math.max(0.01, Math.min(0.99 - drag.origLen, drag.origX + dx));
              const ny = Math.max(0.02, Math.min(0.98, drag.origY + dy));
              return { ...item, xRatio: Number(nx.toFixed(4)), yRatio: Number(ny.toFixed(4)) };
            }
            const nx = Math.max(0.02, Math.min(0.98, drag.origX + dx));
            const ny = Math.max(0.01, Math.min(0.99 - drag.origLen, drag.origY + dy));
            return { ...item, xRatio: Number(nx.toFixed(4)), yRatio: Number(ny.toFixed(4)) };
          }
          const nextLen =
            drag.orientation === 'horizontal'
              ? Math.max(0.06, Math.min(0.99 - drag.origX, drag.origLen + dx))
              : Math.max(0.06, Math.min(0.99 - drag.origY, drag.origLen + dy));
          return { ...item, lengthRatio: Number(nextLen.toFixed(4)) };
        })
      );
    };

    const handleUp = () => {
      lineDragRef.current = null;
      window.removeEventListener('pointermove', handleMove);
      window.removeEventListener('pointerup', handleUp);
    };

    window.addEventListener('pointermove', handleMove);
    window.addEventListener('pointerup', handleUp);
  };

  const pendingEditsList = useMemo(() => Object.values(editsByBlockId), [editsByBlockId]);
  const totalPendingChanges =
    pendingEditsList.length + insertions.length + imageInsertions.length + lineInsertions.length;

  const commitPendingChanges = async (downloadAfter: boolean) => {
    if (totalPendingChanges === 0) {
      if (downloadAfter) {
        const base = fileName.replace(/\.pdf$/i, '') || 'tai-lieu';
        triggerBytesDownload(pdfBytes, `${base}_da_sua.pdf`, 'application/pdf');
      } else {
        onError('Chưa có thay đổi nào. Hãy sửa chữ, chèn ảnh hoặc kẻ đường trên trang PDF trước khi áp dụng.');
      }
      return;
    }

    setIsApplying(true);
    onError(null);
    try {
      const result = await applyRealPdfTextEdits(
        pdfBytes,
        pendingEditsList,
        insertions,
        defaultBrowserFontLoader,
        imageInsertions,
        lineInsertions
      );
      const summaryParts: string[] = [];
      if (result.editedCount > 0) summaryParts.push(`sửa ${result.editedCount} đoạn text gốc`);
      if (result.deletedCount > 0) summaryParts.push(`xóa ${result.deletedCount} đoạn text`);
      if (result.insertedCount > 0) summaryParts.push(`chèn ${result.insertedCount} dòng mới`);
      if (result.insertedImagesCount > 0)
        summaryParts.push(`nhúng ${result.insertedImagesCount} ảnh vào PDF`);
      if (result.insertedLinesCount > 0)
        summaryParts.push(`vẽ ${result.insertedLinesCount} đường kẻ vector`);
      const detail =
        result.streamRemovedCount > 0
          ? ` (xử lý trực tiếp ${result.streamRemovedCount} đoạn trong luồng PDF vector)`
          : '';
      const msg = `Đã ${summaryParts.join(', ')}${detail}.`;

      setHasAppliedAtLeastOnce(true);

      if (downloadAfter) {
        const base = fileName.replace(/\.pdf$/i, '') || 'tai-lieu';
        triggerBytesDownload(result.bytes, `${base}_da_sua.pdf`, 'application/pdf');
      }

      // Reload the actual modified PDF bytes live so viewer & text layer reflect the real updated PDF!
      await onPdfBytesUpdated(result.bytes, msg);
    } catch (err) {
      onError(
        err instanceof Error ? err.message : 'Không thể ghi thay đổi vào tệp PDF.'
      );
    } finally {
      setIsApplying(false);
    }
  };

  const filteredPageBlocks = useMemo(() => {
    const q = listFilter.trim().toLowerCase();
    if (!q) return currentPageBlocks;
    return currentPageBlocks.filter((b) => {
      const edited = editsByBlockId[b.id];
      return (
        b.originalText.toLowerCase().includes(q) ||
        (edited?.newText ?? '').toLowerCase().includes(q)
      );
    });
  }, [currentPageBlocks, listFilter, editsByBlockId]);

  const pageInsertions = insertions.filter((ins) => ins.pageNumber === currentPage);
  const pageImageInsertions = imageInsertions.filter((img) => img.pageNumber === currentPage);
  const pageLineInsertions = lineInsertions.filter((line) => line.pageNumber === currentPage);
  const selectedImage =
    imageInsertions.find((img) => img.id === selectedImageId) ??
    pageImageInsertions[0] ??
    null;
  const selectedLine =
    lineInsertions.find((line) => line.id === selectedLineId) ??
    pageLineInsertions[0] ??
    null;

  return (
    <div className="grid grid-cols-1 gap-3 sm:gap-4 lg:grid-cols-[minmax(0,1fr)_350px]">
      {/* Interactive PDF Page Canvas with Clickable Real Text Hitboxes */}
      <div className="min-w-0 overflow-hidden rounded-xl sm:rounded-2xl border border-[#DCE7E6] bg-white dark:border-[#1E353A] dark:bg-[#101F23]">
        <div className="flex flex-wrap items-center justify-between gap-1.5 border-b border-[#E6EFEF] px-2.5 py-1.5 dark:border-[#1B3136]">
          <div className="flex items-center gap-1.5">
            <span className="text-[11px] sm:text-xs font-semibold text-[#152B30] dark:text-[#EBF7F5]">
              {subMode === 'edit-real'
                ? currentPageBlocks.length > 0
                  ? `Chạm trực tiếp chữ trên trang (${currentPageBlocks.length} đoạn)`
                  : 'Trang ảnh scan (không có lớp chữ gốc)'
                : subMode === 'insert-new'
                  ? 'Chạm lên trang để đặt vị trí chèn thêm chữ'
                  : subMode === 'insert-image'
                    ? 'Kéo ảnh để di chuyển · Kéo góc phải dưới để đổi cỡ'
                    : 'Kéo đường kẻ để di chuyển · Kéo chốt tròn để đổi chiều dài'}
            </span>
          </div>

          <div className="flex items-center gap-1">
            {subMode === 'edit-real' && currentPageBlocks.length > 0 && (
              <button
                type="button"
                onClick={() => setShowGuides((v) => !v)}
                aria-pressed={showGuides}
                aria-label={showGuides ? 'Ẩn khung chữ có thể sửa' : 'Hiện khung chữ có thể sửa'}
                className={`inline-flex min-h-[26px] items-center gap-1 rounded-md border px-2 text-[11px] font-semibold whitespace-nowrap transition-colors ${
                  showGuides
                    ? 'border-[#009E8F]/40 bg-[#EBF5F3] text-[#007A6E] dark:border-[#22D7BE]/40 dark:bg-[#172D32] dark:text-[#22D7BE]'
                    : 'border-[#DCE7E6] text-[#526C72] dark:border-[#1E353A] dark:text-[#93B0B5]'
                }`}
              >
                {showGuides ? (
                  <Eye className="h-3.5 w-3.5" aria-hidden="true" />
                ) : (
                  <EyeOff className="h-3.5 w-3.5" aria-hidden="true" />
                )}
                <span className="hidden sm:inline">Khung chữ</span>
              </button>
            )}

            <button
              type="button"
              onClick={() => onSetZoomMode('fit')}
              aria-pressed={zoomMode === 'fit'}
              className={`min-h-[26px] rounded-md px-2 text-[11px] font-semibold whitespace-nowrap transition-colors ${
                zoomMode === 'fit'
                  ? 'bg-[#009E8F] text-white'
                  : 'border border-[#DCE7E6] text-[#526C72] dark:border-[#1E353A] dark:text-[#93B0B5]'
              }`}
            >
              Vừa màn
            </button>
            <button
              type="button"
              onClick={() => onSetZoomMode('actual')}
              aria-pressed={zoomMode === 'actual'}
              className={`min-h-[26px] rounded-md px-2 font-mono-num text-[11px] font-semibold whitespace-nowrap transition-colors ${
                zoomMode === 'actual'
                  ? 'bg-[#009E8F] text-white'
                  : 'border border-[#DCE7E6] text-[#526C72] dark:border-[#1E353A] dark:text-[#93B0B5]'
              }`}
            >
              100%
            </button>
            <button
              type="button"
              onClick={() => {
                onSetCustomZoom(stepPreviewScale(effectiveZoom, 'out'));
                onSetZoomMode('custom');
              }}
              aria-label="Thu nhỏ trang PDF"
              className="flex h-[26px] w-[26px] items-center justify-center rounded-md border border-[#DCE7E6] hover:bg-[#F6F9F9] dark:border-[#1E353A] dark:hover:bg-[#172D32]"
            >
              <ZoomOut className="h-3.5 w-3.5" aria-hidden="true" />
            </button>
            <button
              type="button"
              onClick={() => {
                onSetCustomZoom(stepPreviewScale(effectiveZoom, 'in'));
                onSetZoomMode('custom');
              }}
              aria-label="Phóng to trang PDF"
              className="flex h-[26px] w-[26px] items-center justify-center rounded-md border border-[#DCE7E6] hover:bg-[#F6F9F9] dark:border-[#1E353A] dark:hover:bg-[#172D32]"
            >
              <ZoomIn className="h-3.5 w-3.5" aria-hidden="true" />
            </button>
          </div>
        </div>

        <div
          ref={stageRef}
          data-testid="pdf-real-edit-stage"
          style={{ WebkitOverflowScrolling: 'touch' }}
          className="relative max-h-[56vh] overflow-auto bg-[#E2ECEB] p-1.5 sm:max-h-[720px] sm:p-3.5 dark:bg-[#0B1518]"
        >
          <div
            ref={pageContainerRef}
            style={{
              width: `${renderedCanvasCssWidth}px`,
              height: `${renderedCanvasCssHeight}px`,
              marginLeft: renderedCanvasCssWidth < stageWidth - 16 ? 'auto' : 0,
              marginRight: renderedCanvasCssWidth < stageWidth - 16 ? 'auto' : 0,
            }}
            className="relative shrink-0"
          >
            <canvas
              ref={canvasRef}
              data-testid="pdf-real-edit-canvas"
              onClick={handleCanvasClickForInsert}
              style={{
                width: `${renderedCanvasCssWidth}px`,
                height: `${renderedCanvasCssHeight}px`,
              }}
              className={`block rounded-xs bg-white shadow-md ${
                subMode === 'insert-new' ? 'cursor-crosshair' : 'cursor-default'
              }`}
            />

            {/* Clickable Real PDF Text Blocks Layer */}
            {subMode === 'edit-real' &&
              currentPageBlocks.map((rawBlock) => {
                const block = resolveBlockWithColors(rawBlock);
                const edit = editsByBlockId[block.id];
                const isSelected = selectedBlockId === block.id;
                const isDeleted = edit !== undefined && edit.newText.trim() === '';
                const isEdited = edit !== undefined && !isDeleted;

                const leftPct = (block.x / Math.max(1, block.pageWidth)) * 100;
                const topPdf = block.pageHeight - (block.y + block.height * 0.88);
                const topPct = Math.max(0, (topPdf / Math.max(1, block.pageHeight)) * 100);
                const widthPct = Math.max(
                  2.5,
                  ((block.width + 4) / Math.max(1, block.pageWidth)) * 100
                );
                const heightPct = Math.max(
                  1.6,
                  ((block.height * 1.24) / Math.max(1, block.pageHeight)) * 100
                );

                const previewFontPx = Math.max(
                  7,
                  (edit?.fontSizePt ?? block.fontSizePt) * (96 / 72) * effectiveZoom
                );

                return (
                  <button
                    key={block.id}
                    type="button"
                    data-testid={`pdf-text-block-${block.id}`}
                    data-original-text={block.originalText}
                    onClick={() => handleSelectBlock(block, true)}
                    aria-label={`Sửa chữ "${block.originalText}"`}
                    title={`Nhấn để sửa: ${block.originalText}`}
                    style={{
                      left: `${leftPct}%`,
                      top: `${topPct}%`,
                      minWidth: `${widthPct}%`,
                      minHeight: `${heightPct}%`,
                      backgroundColor: isEdited
                        ? edit.bgColorHex
                        : isDeleted
                          ? block.bgColorHex
                          : undefined,
                    }}
                    className={`absolute flex items-center text-left transition-colors ${
                      isSelected
                        ? 'z-20 rounded-[2px] ring-2 ring-[#009E8F] ring-offset-1'
                        : isEdited
                          ? 'z-10 rounded-[2px] ring-1 ring-[#009E8F]/80'
                          : isDeleted
                            ? 'z-10 rounded-[2px] ring-1 ring-[#DC3545]/80'
                            : showGuides
                              ? 'z-10 rounded-[2px] border border-dashed border-[#009E8F]/45 bg-[#009E8F]/[0.05] hover:border-[#009E8F] hover:bg-[#009E8F]/15'
                              : 'z-10 rounded-[2px] hover:border hover:border-dashed hover:border-[#009E8F] hover:bg-[#009E8F]/15'
                    }`}
                  >
                    {isEdited && (
                      <span
                        style={{
                          color: edit.colorHex,
                          fontFamily:
                            edit.fontFamily === 'Times New Roman'
                              ? ND30_SPEC.webFontStack
                              : 'Arial, Helvetica, sans-serif',
                          fontWeight: edit.bold ? 700 : 400,
                          fontStyle: edit.italic ? 'italic' : 'normal',
                          fontSize: `${previewFontPx}px`,
                          lineHeight: 1.15,
                          whiteSpace: 'pre',
                        }}
                        className="block px-0.5"
                      >
                        {edit.newText}
                      </span>
                    )}
                    {isDeleted && (
                      <span className="block w-full truncate px-1 text-[10px] font-semibold text-[#DC3545] line-through">
                        Đã xóa
                      </span>
                    )}
                  </button>
                );
              })}

            {/* Optional Free-Text Insertion Marker & Previews */}
            {subMode === 'insert-new' && (
              <div
                style={{
                  left: `${insertXRatio * 100}%`,
                  top: `${insertYRatio * 100}%`,
                }}
                className="pointer-events-none absolute z-20 -translate-x-1 -translate-y-1 rounded border-2 border-dashed border-[#009E8F] bg-[#009E8F]/10 px-1.5 py-0.5 text-[10px] font-semibold text-[#007A6E]"
              >
                Vị trí chèn
              </div>
            )}

            {pageInsertions.map((ins) => (
              <div
                key={ins.id}
                style={{
                  left: `${ins.xRatio * 100}%`,
                  top: `${ins.yRatio * 100}%`,
                  color: ins.colorHex,
                  fontFamily:
                    ins.fontFamily === 'Times New Roman'
                      ? ND30_SPEC.webFontStack
                      : 'Arial, Helvetica, sans-serif',
                  fontWeight: ins.bold ? 700 : 400,
                  fontSize: `${Math.max(8, Math.round(ins.fontSizePt * (96 / 72) * effectiveZoom))}px`,
                }}
                className="pointer-events-none absolute z-10 rounded border border-[#009E8F]/60 bg-white/80 px-1 py-0.5"
              >
                {ins.text}
              </div>
            ))}

            {/* Interactive Draggable & Resizable Uploaded Images Layer */}
            {pageImageInsertions.map((img) => {
              const isSelectedImg = selectedImage?.id === img.id;
              return (
                <div
                  key={img.id}
                  data-testid="pdf-image-overlay"
                  onPointerDown={(e) => startImagePointerDrag(e, img, 'move')}
                  style={{
                    left: `${img.xRatio * 100}%`,
                    top: `${img.yRatio * 100}%`,
                    width: `${img.widthRatio * 100}%`,
                    height: `${img.heightRatio * 100}%`,
                    opacity: img.opacity ?? 1,
                    touchAction: 'none',
                  }}
                  className={`absolute z-30 cursor-move select-none ${
                    isSelectedImg
                      ? 'ring-2 ring-[#009E8F] ring-offset-1'
                      : 'ring-1 ring-[#009E8F]/60 hover:ring-2'
                  }`}
                >
                  <img
                    src={img.dataUrl}
                    alt={img.name}
                    draggable={false}
                    className="h-full w-full object-fill pointer-events-none select-none"
                  />
                  {isSelectedImg && (
                    <button
                      type="button"
                      onPointerDown={(e) => startImagePointerDrag(e, img, 'resize')}
                      aria-label={`Kéo để thay đổi kích thước ảnh ${img.name}`}
                      title="Kéo góc để phóng to / thu nhỏ ảnh"
                      className="absolute -bottom-2 -right-2 h-4 w-4 cursor-nwse-resize rounded-full border-2 border-white bg-[#009E8F] shadow-sm"
                    />
                  )}
                </div>
              );
            })}
            {/* Interactive Draggable & Resizable Vector Lines Layer */}
            {pageLineInsertions.map((line) => {
              const isSelectedLn = selectedLine?.id === line.id;
              const isHoriz = line.orientation === 'horizontal';
              const strokePx = Math.max(1, line.thicknessPt * (96 / 72) * effectiveZoom);
              const borderKind =
                line.style === 'double'
                  ? 'double'
                  : line.style === 'dashed'
                    ? 'dashed'
                    : 'solid';
              const effectiveBorderPx =
                line.style === 'double' ? Math.max(3, strokePx * 2.2) : strokePx;

              return (
                <div
                  key={line.id}
                  data-testid="pdf-line-overlay"
                  onPointerDown={(e) => startLinePointerDrag(e, line, 'move')}
                  style={
                    isHoriz
                      ? {
                          left: `${line.xRatio * 100}%`,
                          top: `${line.yRatio * 100}%`,
                          width: `${line.lengthRatio * 100}%`,
                          height: '18px',
                          transform: 'translateY(-50%)',
                          touchAction: 'none',
                        }
                      : {
                          left: `${line.xRatio * 100}%`,
                          top: `${line.yRatio * 100}%`,
                          width: '18px',
                          height: `${line.lengthRatio * 100}%`,
                          transform: 'translateX(-50%)',
                          touchAction: 'none',
                        }
                  }
                  className={`absolute z-30 flex cursor-move select-none items-center justify-center ${
                    isSelectedLn
                      ? 'rounded bg-[#009E8F]/10 ring-1 ring-[#009E8F]'
                      : 'hover:bg-[#009E8F]/10'
                  }`}
                >
                  <div
                    className="pointer-events-none"
                    style={
                      isHoriz
                        ? {
                            width: '100%',
                            height: 0,
                            borderTop: `${effectiveBorderPx}px ${borderKind} ${line.colorHex}`,
                          }
                        : {
                            height: '100%',
                            width: 0,
                            borderLeft: `${effectiveBorderPx}px ${borderKind} ${line.colorHex}`,
                          }
                    }
                  />
                  {isSelectedLn && (
                    <button
                      type="button"
                      onPointerDown={(e) => startLinePointerDrag(e, line, 'resize')}
                      aria-label="Kéo để thay đổi chiều dài đường kẻ"
                      title="Kéo để chỉnh chiều dài đường kẻ"
                      className={`absolute h-4 w-4 rounded-full border-2 border-white bg-[#009E8F] shadow-sm ${
                        isHoriz
                          ? '-right-2 top-1/2 -translate-y-1/2 cursor-ew-resize'
                          : '-bottom-2 left-1/2 -translate-x-1/2 cursor-ns-resize'
                      }`}
                    />
                  )}
                </div>
              );
            })}
          </div>
        </div>
      </div>

      {/* Right / Bottom Inspector Panel */}
      <aside className="min-w-0 space-y-2.5 rounded-xl sm:rounded-2xl border border-[#DCE7E6] bg-white p-3 sm:p-3.5 dark:border-[#1E353A] dark:bg-[#101F23]">
        {/* Sub-mode switch: Real Text Edit vs Insert Text vs Insert Image vs Insert Line */}
        <div
          role="tablist"
          aria-label="Kiểu chỉnh sửa PDF"
          className="grid grid-cols-2 sm:grid-cols-4 gap-1 rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] p-0.5 dark:border-[#1E353A] dark:bg-[#0D1A1E]"
        >
          <button
            type="button"
            role="tab"
            aria-selected={subMode === 'edit-real'}
            onClick={() => setSubMode('edit-real')}
            data-testid="pdf-submode-real-edit"
            className={`inline-flex min-h-[30px] items-center justify-center gap-1 rounded-md px-1 text-[11px] font-semibold whitespace-nowrap transition-colors ${
              subMode === 'edit-real'
                ? 'bg-[#009E8F] text-white'
                : 'text-[#526C72] hover:text-[#152B30] dark:text-[#93B0B5]'
            }`}
          >
            <Type className="h-3 w-3 shrink-0" aria-hidden="true" />
            <span>Sửa chữ</span>
          </button>
          <button
            type="button"
            role="tab"
            aria-selected={subMode === 'insert-new'}
            onClick={() => setSubMode('insert-new')}
            data-testid="pdf-submode-insert-new"
            className={`inline-flex min-h-[30px] items-center justify-center gap-1 rounded-md px-1 text-[11px] font-semibold whitespace-nowrap transition-colors ${
              subMode === 'insert-new'
                ? 'bg-[#009E8F] text-white'
                : 'text-[#526C72] hover:text-[#152B30] dark:text-[#93B0B5]'
            }`}
          >
            <Plus className="h-3 w-3 shrink-0" aria-hidden="true" />
            <span>Chèn chữ</span>
          </button>
          <button
            type="button"
            role="tab"
            aria-selected={subMode === 'insert-image'}
            onClick={() => setSubMode('insert-image')}
            data-testid="pdf-submode-insert-image"
            className={`inline-flex min-h-[30px] items-center justify-center gap-1 rounded-md px-1 text-[11px] font-semibold whitespace-nowrap transition-colors ${
              subMode === 'insert-image'
                ? 'bg-[#009E8F] text-white'
                : 'text-[#526C72] hover:text-[#152B30] dark:text-[#93B0B5]'
            }`}
          >
            <ImagePlus className="h-3 w-3 shrink-0" aria-hidden="true" />
            <span>Chèn ảnh</span>
          </button>
          <button
            type="button"
            role="tab"
            aria-selected={subMode === 'insert-line'}
            onClick={() => setSubMode('insert-line')}
            data-testid="pdf-submode-insert-line"
            className={`inline-flex min-h-[30px] items-center justify-center gap-1 rounded-md px-1 text-[11px] font-semibold whitespace-nowrap transition-colors ${
              subMode === 'insert-line'
                ? 'bg-[#009E8F] text-white'
                : 'text-[#526C72] hover:text-[#152B30] dark:text-[#93B0B5]'
            }`}
          >
            <Minus className="h-3 w-3 shrink-0" aria-hidden="true" />
            <span>Đường kẻ</span>
          </button>
        </div>

        {subMode === 'edit-real' ? (
          <>
            {currentPageBlocks.length === 0 ? (
              <div className="rounded-xl border border-[#D97706]/35 bg-[#FEF3C7]/50 p-3.5 text-xs leading-relaxed text-[#92400E] dark:bg-[#3B2608]/40 dark:text-[#FCD34D]">
                Trang {currentPage} là ảnh scan không có lớp văn bản gốc để chọn sửa trực tiếp. Bạn
                có thể chuyển sang mục <strong>Chèn thêm chữ</strong> để viết bổ sung văn bản vector.
              </div>
            ) : (
              <>
                {/* Selected Real Text Block Editor */}
                {selectedBlock && activeEdit && (
                  <div className="space-y-3 rounded-xl border border-[#009E8F]/30 bg-[#F6FBF9] p-3 dark:border-[#22D7BE]/25 dark:bg-[#0D1E22]">
                    <div className="flex items-start justify-between gap-2">
                      <div className="min-w-0">
                        <div className="text-[11px] font-semibold text-[#007A6E] dark:text-[#22D7BE]">
                          Đang sửa chữ gốc (Trang {currentPage})
                        </div>
                        <p
                          data-testid="pdf-selected-original-text"
                          className="mt-0.5 truncate text-[11px] text-[#526C72] dark:text-[#93B0B5]"
                          title={selectedBlock.originalText}
                        >
                          Gốc: {selectedBlock.originalText}
                        </p>
                      </div>
                      <div className="flex shrink-0 items-center gap-1">
                        {editsByBlockId[selectedBlock.id] && (
                          <button
                            type="button"
                            onClick={() => handleRevertBlockEdit(selectedBlock.id)}
                            aria-label="Hoàn tác đoạn chữ đang chọn"
                            title="Hoàn tác về chữ gốc"
                            className="flex h-8 w-8 items-center justify-center rounded-lg border border-[#DCE7E6] bg-white text-[#526C72] hover:text-[#152B30] dark:border-[#1E353A] dark:bg-[#101F23] dark:text-[#93B0B5]"
                          >
                            <RotateCcw className="h-3.5 w-3.5" aria-hidden="true" />
                          </button>
                        )}
                        <button
                          type="button"
                          onClick={() => handleDeleteBlockText(selectedBlock)}
                          data-testid="pdf-delete-block-btn"
                          aria-label="Xóa đoạn chữ gốc này khỏi PDF"
                          title="Xóa đoạn chữ này"
                          className="flex h-8 w-8 items-center justify-center rounded-lg border border-[#DCE7E6] bg-white text-[#526C72] hover:border-[#DC3545] hover:text-[#DC3545] dark:border-[#1E353A] dark:bg-[#101F23] dark:text-[#93B0B5]"
                        >
                          <Trash2 className="h-3.5 w-3.5" aria-hidden="true" />
                        </button>
                      </div>
                    </div>

                    <textarea
                      ref={editTextareaRef}
                      rows={2}
                      data-testid="pdf-real-edit-input"
                      aria-label="Nội dung chữ thay thế trực tiếp trên PDF"
                      value={activeEdit.newText}
                      onChange={(e) =>
                        upsertEditForBlock(selectedBlock, { newText: e.target.value })
                      }
                      placeholder="Nhập nội dung mới (để trống để xóa chữ này)..."
                      className="w-full rounded-xl border border-[#DCE7E6] bg-white p-2.5 text-sm text-[#152B30] focus:border-[#009E8F] focus:outline-none dark:border-[#1E353A] dark:bg-[#101F23] dark:text-[#EBF7F5]"
                    />

                    {/* Compact Style Controls matching real detected font/size/color */}
                    <div className="grid grid-cols-[1fr_68px_38px_38px] items-center gap-1.5">
                      <select
                        value={activeEdit.fontFamily}
                        onChange={(e) =>
                          upsertEditForBlock(selectedBlock, {
                            fontFamily: e.target.value as RealPdfFontFamily,
                          })
                        }
                        aria-label="Phông chữ sửa trên PDF"
                        className="min-h-[36px] rounded-lg border border-[#DCE7E6] bg-white px-2 text-xs font-semibold text-[#152B30] dark:border-[#1E353A] dark:bg-[#101F23] dark:text-[#EBF7F5]"
                      >
                        <option value="Arial">Arial (Không chân)</option>
                        <option value="Times New Roman">Times New Roman</option>
                      </select>

                      <input
                        type="number"
                        min={6}
                        max={64}
                        step={0.5}
                        value={activeEdit.fontSizePt}
                        onChange={(e) =>
                          upsertEditForBlock(selectedBlock, {
                            fontSizePt: Math.max(6, Number(e.target.value) || selectedBlock.fontSizePt),
                          })
                        }
                        aria-label="Cỡ chữ (pt)"
                        className="min-h-[36px] rounded-lg border border-[#DCE7E6] bg-white px-2 font-mono-num text-xs font-semibold text-[#152B30] dark:border-[#1E353A] dark:bg-[#101F23] dark:text-[#EBF7F5]"
                      />

                      <button
                        type="button"
                        onClick={() =>
                          upsertEditForBlock(selectedBlock, { bold: !activeEdit.bold })
                        }
                        aria-pressed={activeEdit.bold}
                        aria-label="Chữ đậm"
                        className={`flex h-[36px] w-[38px] items-center justify-center rounded-lg border text-xs font-bold transition-colors ${
                          activeEdit.bold
                            ? 'border-[#009E8F] bg-[#009E8F] text-white'
                            : 'border-[#DCE7E6] bg-white text-[#152B30] dark:border-[#1E353A] dark:bg-[#101F23] dark:text-[#EBF7F5]'
                        }`}
                      >
                        B
                      </button>

                      <input
                        type="color"
                        value={activeEdit.colorHex}
                        onChange={(e) =>
                          upsertEditForBlock(selectedBlock, { colorHex: e.target.value })
                        }
                        aria-label="Màu chữ"
                        title={`Màu chữ (${activeEdit.colorHex})`}
                        className="h-[36px] w-[38px] cursor-pointer rounded-lg border border-[#DCE7E6] bg-white p-0.5 dark:border-[#1E353A] dark:bg-[#101F23]"
                      />
                    </div>
                  </div>
                )}

                {/* Find & Replace Real Text */}
                <div className="space-y-2 rounded-xl border border-[#DCE7E6] bg-[#F6F9F9] p-3 dark:border-[#1E353A] dark:bg-[#0D1A1E]">
                  <div className="flex items-center justify-between gap-2">
                    <span className="inline-flex items-center gap-1.5 text-xs font-bold text-[#152B30] dark:text-[#EBF7F5]">
                      <Replace className="h-3.5 w-3.5 text-[#009E8F]" aria-hidden="true" />
                      <span>Tìm &amp; thay thế</span>
                    </span>
                    {numPages > 1 && (
                      <label className="inline-flex cursor-pointer items-center gap-1.5 text-[11px] text-[#526C72] dark:text-[#93B0B5]">
                        <input
                          type="checkbox"
                          checked={replaceAllPages}
                          onChange={(e) => setReplaceAllPages(e.target.checked)}
                          className="h-3.5 w-3.5 accent-[#009E8F]"
                        />
                        <span>Mọi trang</span>
                      </label>
                    )}
                  </div>
                  <div className="grid grid-cols-2 gap-1.5">
                    <input
                      type="text"
                      data-testid="pdf-find-input"
                      value={findQuery}
                      onChange={(e) => setFindQuery(e.target.value)}
                      placeholder="Tìm chữ gốc..."
                      aria-label="Tìm chữ gốc trong PDF"
                      className="min-h-[36px] rounded-lg border border-[#DCE7E6] bg-white px-2.5 text-xs dark:border-[#1E353A] dark:bg-[#101F23]"
                    />
                    <input
                      type="text"
                      data-testid="pdf-replace-input"
                      value={replaceValue}
                      onChange={(e) => setReplaceValue(e.target.value)}
                      placeholder="Thay bằng..."
                      aria-label="Chữ thay thế"
                      className="min-h-[36px] rounded-lg border border-[#DCE7E6] bg-white px-2.5 text-xs dark:border-[#1E353A] dark:bg-[#101F23]"
                    />
                  </div>
                  <button
                    type="button"
                    data-testid="pdf-replace-all-btn"
                    onClick={handleFindAndReplace}
                    className="inline-flex min-h-[34px] w-full items-center justify-center gap-1.5 rounded-lg border border-[#009E8F]/40 bg-[#EBF5F3] px-3 text-xs font-semibold text-[#007A6E] hover:bg-[#DCEFED] dark:border-[#22D7BE]/40 dark:bg-[#172D32] dark:text-[#22D7BE]"
                  >
                    <Replace className="h-3.5 w-3.5" aria-hidden="true" />
                    <span>Thay thế trong {replaceAllPages ? 'toàn bộ PDF' : `trang ${currentPage}`}</span>
                  </button>
                </div>

                {/* Clickable List of Real Text Blocks on Current Page (super handy on mobile) */}
                <div className="space-y-1.5">
                  <div className="relative">
                    <Search
                      className="pointer-events-none absolute left-2.5 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-[#526C72]"
                      aria-hidden="true"
                    />
                    <input
                      type="search"
                      value={listFilter}
                      onChange={(e) => setListFilter(e.target.value)}
                      placeholder={`Lọc ${currentPageBlocks.length} đoạn chữ trên trang ${currentPage}...`}
                      aria-label="Lọc danh sách đoạn chữ trên trang PDF"
                      className="min-h-[36px] w-full rounded-xl border border-[#DCE7E6] bg-[#F6F9F9] pl-8 pr-2.5 text-xs dark:border-[#1E353A] dark:bg-[#0D1A1E]"
                    />
                  </div>
                  <div className="max-h-44 space-y-1 overflow-y-auto pr-0.5">
                    {filteredPageBlocks.map((block) => {
                      const edit = editsByBlockId[block.id];
                      const active = selectedBlockId === block.id;
                      const isDeleted = edit !== undefined && edit.newText.trim() === '';
                      const isEdited = edit !== undefined && !isDeleted;
                      return (
                        <button
                          key={block.id}
                          type="button"
                          onClick={() => handleSelectBlock(block, true)}
                          className={`flex w-full items-center justify-between gap-2 rounded-lg border px-2.5 py-1.5 text-left text-xs transition-colors ${
                            active
                              ? 'border-[#009E8F] bg-[#EBF5F3] font-semibold text-[#152B30] dark:border-[#22D7BE] dark:bg-[#172D32] dark:text-[#EBF7F5]'
                              : 'border-transparent bg-[#F6F9F9] text-[#314A50] hover:border-[#DCE7E6] dark:bg-[#0D1A1E] dark:text-[#C4D8DC] dark:hover:border-[#1E353A]'
                          }`}
                        >
                          <span className={`truncate ${isDeleted ? 'text-[#DC3545] line-through' : ''}`}>
                            {isEdited ? edit.newText : block.originalText}
                          </span>
                          {isEdited && (
                            <span className="shrink-0 font-mono-num text-[10px] font-bold text-[#007A6E] dark:text-[#22D7BE]">
                              Sửa
                            </span>
                          )}
                          {isDeleted && (
                            <span className="shrink-0 font-mono-num text-[10px] font-bold text-[#DC3545]">
                              Xóa
                            </span>
                          )}
                        </button>
                      );
                    })}
                  </div>
                </div>
              </>
            )}
          </>
        ) : subMode === 'insert-new' ? (
          /* Optional Secondary Mode: Insert Brand-New Vector Text */
          <div className="space-y-3 rounded-xl border border-[#DCE7E6] bg-[#F6F9F9] p-3 dark:border-[#1E353A] dark:bg-[#0D1A1E]">
            <textarea
              rows={2}
              value={insertText}
              onChange={(e) => setInsertText(e.target.value)}
              placeholder="Nhập nội dung chữ mới (hỗ trợ đầy đủ tiếng Việt)..."
              aria-label="Nội dung chữ chèn thêm vào PDF"
              className="w-full rounded-xl border border-[#DCE7E6] bg-white p-2.5 text-sm dark:border-[#1E353A] dark:bg-[#101F23]"
            />
            <div className="grid grid-cols-[1fr_68px_38px_38px] items-center gap-1.5">
              <select
                value={insertFont}
                onChange={(e) => setInsertFont(e.target.value as RealPdfFontFamily)}
                aria-label="Phông chữ chèn thêm"
                className="min-h-[36px] rounded-lg border border-[#DCE7E6] bg-white px-2 text-xs font-semibold dark:border-[#1E353A] dark:bg-[#101F23]"
              >
                <option value="Times New Roman">Times New Roman</option>
                <option value="Arial">Arial</option>
              </select>
              <input
                type="number"
                min={8}
                max={48}
                value={insertSizePt}
                onChange={(e) => setInsertSizePt(Math.max(8, Number(e.target.value) || 14))}
                aria-label="Cỡ chữ chèn thêm (pt)"
                className="min-h-[36px] rounded-lg border border-[#DCE7E6] bg-white px-2 font-mono-num text-xs font-semibold dark:border-[#1E353A] dark:bg-[#101F23]"
              />
              <button
                type="button"
                onClick={() => setInsertBold((b) => !b)}
                aria-pressed={insertBold}
                aria-label="In đậm chữ chèn thêm"
                className={`flex h-[36px] w-[38px] items-center justify-center rounded-lg border text-xs font-bold ${
                  insertBold
                    ? 'border-[#009E8F] bg-[#009E8F] text-white'
                    : 'border-[#DCE7E6] bg-white dark:border-[#1E353A] dark:bg-[#101F23]'
                }`}
              >
                B
              </button>
              <input
                type="color"
                value={insertColor}
                onChange={(e) => setInsertColor(e.target.value)}
                aria-label="Màu chữ chèn thêm"
                className="h-[36px] w-[38px] cursor-pointer rounded-lg border border-[#DCE7E6] bg-white p-0.5 dark:border-[#1E353A] dark:bg-[#101F23]"
              />
            </div>
            <p className="font-mono-num text-[11px] text-[#526C72] dark:text-[#93B0B5]">
              Vị trí chạm: X {Math.round(insertXRatio * 100)}% · Y {Math.round(insertYRatio * 100)}%
            </p>
            <button
              type="button"
              onClick={handleAddFreeInsertion}
              className="inline-flex min-h-[38px] w-full items-center justify-center gap-1.5 rounded-xl border border-[#009E8F] bg-[#EBF5F3] px-3 text-xs font-semibold text-[#007A6E] hover:bg-[#DCEFED] dark:border-[#22D7BE] dark:bg-[#172D32] dark:text-[#22D7BE]"
            >
              <Plus className="h-3.5 w-3.5" aria-hidden="true" />
              <span>Đặt dòng chữ mới vào trang {currentPage}</span>
            </button>
            {insertions.length > 0 && (
              <ul className="space-y-1 pt-1">
                {insertions.map((ins) => (
                  <li
                    key={ins.id}
                    className="flex items-center justify-between gap-2 rounded-lg bg-white px-2.5 py-1.5 text-xs dark:bg-[#101F23]"
                  >
                    <span className="truncate">
                      <strong>Tr.{ins.pageNumber}:</strong> {ins.text}
                    </span>
                    <button
                      type="button"
                      onClick={() =>
                        setInsertions((prev) => prev.filter((item) => item.id !== ins.id))
                      }
                      aria-label={`Xóa dòng chèn ${ins.text}`}
                      className="text-[#526C72] hover:text-[#DC3545]"
                    >
                      <Trash2 className="h-3.5 w-3.5" aria-hidden="true" />
                    </button>
                  </li>
                ))}
              </ul>
            )}
          </div>
        ) : subMode === 'insert-image' ? (
          /* Mode 3: Upload & Embed Images (Logo, Chữ ký, Con dấu, Minh họa) onto PDF Page */
          <div className="space-y-3 rounded-xl border border-[#DCE7E6] bg-[#F6F9F9] p-3 dark:border-[#1E353A] dark:bg-[#0D1A1E]">
            <button
              type="button"
              data-testid="pdf-upload-image-btn"
              onClick={() => imageUploadInputRef.current?.click()}
              className="inline-flex min-h-[38px] w-full items-center justify-center gap-1.5 rounded-xl border border-[#009E8F] bg-[#EBF5F3] px-3 text-xs font-semibold text-[#007A6E] hover:bg-[#DCEFED] dark:border-[#22D7BE] dark:bg-[#172D32] dark:text-[#22D7BE]"
            >
              <ImagePlus className="h-4 w-4" aria-hidden="true" />
              <span>Tải ảnh lên trang {currentPage} (PNG, JPG, WebP)</span>
            </button>
            <input
              ref={imageUploadInputRef}
              type="file"
              accept="image/*"
              multiple
              onChange={handleUploadPdfImages}
              data-testid="pdf-upload-image-input"
              className="hidden"
              aria-label="Tải ảnh lên để chèn vào trang PDF hiện tại"
            />

            {selectedImage ? (
              <div className="space-y-2.5 rounded-xl border border-[#009E8F]/30 bg-white p-2.5 dark:border-[#22D7BE]/30 dark:bg-[#101F23]">
                <div className="flex items-center justify-between gap-2">
                  <div className="min-w-0">
                    <div className="truncate text-xs font-bold text-[#152B30] dark:text-[#EBF7F5]">
                      {selectedImage.name}
                    </div>
                    <div className="font-mono-num text-[10.5px] text-[#526C72] dark:text-[#93B0B5]">
                      Trang {selectedImage.pageNumber} · X {Math.round(selectedImage.xRatio * 100)}% · Y {Math.round(selectedImage.yRatio * 100)}%
                    </div>
                  </div>
                  <button
                    type="button"
                    onClick={() => handleDeletePdfImage(selectedImage.id)}
                    data-testid="pdf-delete-image-btn"
                    aria-label={`Xóa ảnh ${selectedImage.name}`}
                    className="flex h-7 w-7 shrink-0 items-center justify-center rounded-lg border border-[#DCE7E6] text-[#526C72] hover:border-[#DC3545] hover:text-[#DC3545] dark:border-[#1E353A] dark:text-[#93B0B5]"
                  >
                    <Trash2 className="h-3.5 w-3.5" aria-hidden="true" />
                  </button>
                </div>

                <label className="block">
                  <div className="mb-1 flex justify-between text-[11px] font-semibold text-[#314A50] dark:text-[#C4D8DC]">
                    <span>Kích thước ảnh</span>
                    <span className="font-mono-num">{Math.round(selectedImage.widthRatio * 100)}% bề rộng trang</span>
                  </div>
                  <input
                    type="range"
                    min={8}
                    max={92}
                    step={1}
                    value={Math.round(selectedImage.widthRatio * 100)}
                    onChange={(e) =>
                      handleResizePdfImageWidthPct(selectedImage.id, Number(e.target.value))
                    }
                    aria-label="Chỉnh kích thước ảnh chèn trên PDF"
                    className="pb-slider w-full"
                  />
                </label>

                <label className="block">
                  <div className="mb-1 flex justify-between text-[11px] font-semibold text-[#314A50] dark:text-[#C4D8DC]">
                    <span>Độ rõ nét (Opacity)</span>
                    <span className="font-mono-num">{Math.round((selectedImage.opacity ?? 1) * 100)}%</span>
                  </div>
                  <input
                    type="range"
                    min={20}
                    max={100}
                    step={5}
                    value={Math.round((selectedImage.opacity ?? 1) * 100)}
                    onChange={(e) =>
                      handleUpdateImageInsertion(selectedImage.id, {
                        opacity: Number(e.target.value) / 100,
                      })
                    }
                    aria-label="Chỉnh độ mờ rõ của ảnh trên PDF"
                    className="pb-slider w-full"
                  />
                </label>
              </div>
            ) : (
              <p className="text-xs leading-relaxed text-[#526C72] dark:text-[#93B0B5]">
                Hỗ trợ chèn chữ ký nền trong (PNG), logo, ảnh minh họa hoặc con dấu trực tiếp vào
                tệp PDF. Kéo ảnh trên trang để định vị rồi nhấn <strong>Áp dụng vào PDF</strong>.
              </p>
            )}

            {imageInsertions.length > 0 && (
              <ul className="space-y-1">
                {imageInsertions.map((img) => {
                  const active = selectedImage?.id === img.id;
                  return (
                    <li
                      key={img.id}
                      className={`flex items-center justify-between gap-2 rounded-lg border px-2 py-1.5 text-xs ${
                        active
                          ? 'border-[#009E8F] bg-[#EBF5F3] dark:border-[#22D7BE] dark:bg-[#172D32]'
                          : 'border-transparent bg-white dark:bg-[#101F23]'
                      }`}
                    >
                      <button
                        type="button"
                        onClick={() => setSelectedImageId(img.id)}
                        className="flex min-w-0 flex-1 items-center gap-2 text-left"
                      >
                        <img
                          src={img.dataUrl}
                          alt=""
                          className="h-6 w-8 shrink-0 rounded object-contain bg-[#F6F9F9] dark:bg-[#0B1518]"
                        />
                        <span className="truncate">
                          <strong>Tr.{img.pageNumber}:</strong> {img.name}
                        </span>
                      </button>
                      <button
                        type="button"
                        onClick={() => handleDeletePdfImage(img.id)}
                        aria-label={`Xóa ảnh ${img.name}`}
                        className="text-[#526C72] hover:text-[#DC3545]"
                      >
                        <Trash2 className="h-3.5 w-3.5" aria-hidden="true" />
                      </button>
                    </li>
                  );
                })}
              </ul>
            )}
          </div>
        ) : (
          /* Mode 4: Insert & Drag Vector Lines (Horizontal & Vertical Rules) onto PDF Page */
          <div className="space-y-3 rounded-xl border border-[#DCE7E6] bg-[#F6F9F9] p-3 dark:border-[#1E353A] dark:bg-[#0D1A1E]">
            <div className="grid grid-cols-2 gap-1.5">
              <button
                type="button"
                data-testid="pdf-add-hline-btn"
                onClick={() => handleAddPdfLine('horizontal')}
                className="inline-flex min-h-[36px] items-center justify-center gap-1.5 rounded-xl border border-[#009E8F] bg-[#EBF5F3] px-2.5 text-xs font-semibold text-[#007A6E] hover:bg-[#DCEFED] dark:border-[#22D7BE] dark:bg-[#172D32] dark:text-[#22D7BE]"
              >
                <Minus className="h-3.5 w-3.5" aria-hidden="true" />
                <span>+ Kẻ ngang</span>
              </button>
              <button
                type="button"
                data-testid="pdf-add-vline-btn"
                onClick={() => handleAddPdfLine('vertical')}
                className="inline-flex min-h-[36px] items-center justify-center gap-1.5 rounded-xl border border-[#009E8F] bg-[#EBF5F3] px-2.5 text-xs font-semibold text-[#007A6E] hover:bg-[#DCEFED] dark:border-[#22D7BE] dark:bg-[#172D32] dark:text-[#22D7BE]"
              >
                <span className="inline-block h-3.5 w-[2px] bg-current" aria-hidden="true" />
                <span>+ Kẻ dọc</span>
              </button>
            </div>

            {selectedLine ? (
              <div className="space-y-2.5 rounded-xl border border-[#009E8F]/30 bg-white p-2.5 dark:border-[#22D7BE]/30 dark:bg-[#101F23]">
                <div className="flex items-center justify-between gap-2">
                  <div className="min-w-0">
                    <div className="truncate text-xs font-bold text-[#152B30] dark:text-[#EBF7F5]">
                      {selectedLine.orientation === 'horizontal' ? 'Đường kẻ ngang' : 'Đường kẻ dọc'}
                    </div>
                    <div className="font-mono-num text-[10.5px] text-[#526C72] dark:text-[#93B0B5]">
                      Trang {selectedLine.pageNumber} · Dài {Math.round(selectedLine.lengthRatio * 100)}% · Dày {selectedLine.thicknessPt}pt
                    </div>
                  </div>
                  <button
                    type="button"
                    onClick={() => handleDeletePdfLine(selectedLine.id)}
                    data-testid="pdf-delete-line-btn"
                    aria-label="Xóa đường kẻ đang chọn"
                    className="flex h-7 w-7 shrink-0 items-center justify-center rounded-lg border border-[#DCE7E6] text-[#526C72] hover:border-[#DC3545] hover:text-[#DC3545] dark:border-[#1E353A] dark:text-[#93B0B5]"
                  >
                    <Trash2 className="h-3.5 w-3.5" aria-hidden="true" />
                  </button>
                </div>

                <div className="grid grid-cols-[1fr_42px] items-center gap-1.5">
                  <div className="grid grid-cols-3 gap-1 rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] p-0.5 dark:border-[#1E353A] dark:bg-[#0D1A1E]">
                    {(
                      [
                        ['solid', 'Nét liền'],
                        ['dashed', 'Nét đứt'],
                        ['double', 'Nét đôi'],
                      ] as [PdfLineStyle, string][]
                    ).map(([st, label]) => (
                      <button
                        key={st}
                        type="button"
                        onClick={() => handleUpdateLineInsertion(selectedLine.id, { style: st })}
                        className={`min-h-[28px] rounded-md text-[11px] font-semibold transition-colors ${
                          selectedLine.style === st
                            ? 'bg-[#009E8F] text-white'
                            : 'text-[#526C72] hover:text-[#152B30] dark:text-[#93B0B5]'
                        }`}
                      >
                        {label}
                      </button>
                    ))}
                  </div>
                  <input
                    type="color"
                    value={selectedLine.colorHex}
                    onChange={(e) =>
                      handleUpdateLineInsertion(selectedLine.id, { colorHex: e.target.value })
                    }
                    aria-label="Màu đường kẻ PDF"
                    title={`Màu đường kẻ (${selectedLine.colorHex})`}
                    className="h-[32px] w-[42px] cursor-pointer rounded-lg border border-[#DCE7E6] bg-white p-0.5 dark:border-[#1E353A] dark:bg-[#101F23]"
                  />
                </div>

                <label className="block">
                  <div className="mb-1 flex justify-between text-[11px] font-semibold text-[#314A50] dark:text-[#C4D8DC]">
                    <span>Chiều dài</span>
                    <span className="font-mono-num">{Math.round(selectedLine.lengthRatio * 100)}%</span>
                  </div>
                  <input
                    type="range"
                    min={8}
                    max={96}
                    step={1}
                    value={Math.round(selectedLine.lengthRatio * 100)}
                    onChange={(e) =>
                      handleUpdateLineInsertion(selectedLine.id, {
                        lengthRatio: Number(e.target.value) / 100,
                      })
                    }
                    aria-label="Chỉnh chiều dài đường kẻ trên PDF"
                    className="pb-slider w-full"
                  />
                </label>

                <label className="block">
                  <div className="mb-1 flex justify-between text-[11px] font-semibold text-[#314A50] dark:text-[#C4D8DC]">
                    <span>Độ dày nét</span>
                    <span className="font-mono-num">{selectedLine.thicknessPt} pt</span>
                  </div>
                  <input
                    type="range"
                    min={0.5}
                    max={6}
                    step={0.5}
                    value={selectedLine.thicknessPt}
                    onChange={(e) =>
                      handleUpdateLineInsertion(selectedLine.id, {
                        thicknessPt: Number(e.target.value),
                      })
                    }
                    aria-label="Chỉnh độ dày đường kẻ trên PDF"
                    className="pb-slider w-full"
                  />
                </label>
              </div>
            ) : (
              <p className="text-xs leading-relaxed text-[#526C72] dark:text-[#93B0B5]">
                Nhấn <strong>+ Kẻ ngang</strong> hoặc <strong>+ Kẻ dọc</strong> để tạo đường phân
                cách, kẻ chân chữ ký hoặc chia cột trực tiếp lên trang PDF vector.
              </p>
            )}

            {lineInsertions.length > 0 && (
              <ul className="space-y-1">
                {lineInsertions.map((line, idx) => {
                  const active = selectedLine?.id === line.id;
                  return (
                    <li
                      key={line.id}
                      className={`flex items-center justify-between gap-2 rounded-lg border px-2 py-1.5 text-xs ${
                        active
                          ? 'border-[#009E8F] bg-[#EBF5F3] dark:border-[#22D7BE] dark:bg-[#172D32]'
                          : 'border-transparent bg-white dark:bg-[#101F23]'
                      }`}
                    >
                      <button
                        type="button"
                        onClick={() => setSelectedLineId(line.id)}
                        className="flex min-w-0 flex-1 items-center gap-2 text-left"
                      >
                        <span
                          className="h-2.5 w-2.5 shrink-0 rounded-full border border-black/20"
                          style={{ backgroundColor: line.colorHex }}
                        />
                        <span className="truncate">
                          <strong>Tr.{line.pageNumber}:</strong>{' '}
                          {line.orientation === 'horizontal' ? 'Kẻ ngang' : 'Kẻ dọc'} #{idx + 1} (
                          {line.thicknessPt}pt)
                        </span>
                      </button>
                      <button
                        type="button"
                        onClick={() => handleDeletePdfLine(line.id)}
                        aria-label={`Xóa đường kẻ số ${idx + 1}`}
                        className="text-[#526C72] hover:text-[#DC3545]"
                      >
                        <Trash2 className="h-3.5 w-3.5" aria-hidden="true" />
                      </button>
                    </li>
                  );
                })}
              </ul>
            )}
          </div>
        )}

        {/* Primary Commit & Download Actions */}
        <div className="space-y-1.5 border-t border-[#E6EFEF] pt-2.5 dark:border-[#1B3136]">
          <div className="flex items-center justify-between text-xs text-[#526C72] dark:text-[#93B0B5]">
            <span>Thay đổi chờ ghi:</span>
            <strong
              data-testid="pdf-pending-edits-count"
              className="font-mono-num text-[#152B30] dark:text-[#EBF7F5]"
            >
              {totalPendingChanges} mục
            </strong>
          </div>

          <div className="grid grid-cols-2 gap-1.5 lg:grid-cols-1">
            <button
              type="button"
              data-testid="pdf-apply-real-edits-btn"
              onClick={() => commitPendingChanges(false)}
              disabled={isApplying || totalPendingChanges === 0}
              className="inline-flex min-h-[36px] sm:min-h-[38px] w-full items-center justify-center gap-1.5 rounded-lg bg-[#009E8F] px-3 text-xs sm:text-sm font-semibold text-white hover:bg-[#008679] disabled:opacity-40 whitespace-nowrap"
            >
              <Check className="h-3.5 w-3.5" aria-hidden="true" />
              <span>{isApplying ? 'Đang ghi...' : 'Áp dụng vào PDF'}</span>
            </button>

            <button
              type="button"
              data-testid="pdf-download-edited-btn"
              onClick={() => commitPendingChanges(true)}
              disabled={isApplying || (totalPendingChanges === 0 && !hasAppliedAtLeastOnce)}
              className="inline-flex min-h-[36px] sm:min-h-[38px] w-full items-center justify-center gap-1.5 rounded-lg border border-[#009E8F] px-3 text-xs sm:text-sm font-semibold text-[#007A6E] hover:bg-[#EBF5F3] disabled:opacity-40 whitespace-nowrap dark:border-[#22D7BE] dark:text-[#22D7BE] dark:hover:bg-[#172D32]"
            >
              <Download className="h-3.5 w-3.5" aria-hidden="true" />
              <span>Lưu &amp; Tải PDF</span>
            </button>
          </div>
        </div>
      </aside>
    </div>
  );
};
