import type {
  OcrEngineMode,
  OcrLanguageMode,
  OcrPageResult,
  OcrPresetMode,
  OcrTextBlock,
} from '../../types/office';
import {
  extractStructuredMetadataFromOcr,
  normalizeOcrResult,
  type OcrWordBox,
} from '../../lib/office/ocrHelpers';
import { prepareImageForOcr } from '../../lib/office/scanProcessor';

export interface RunOcrOptions {
  engine: OcrEngineMode;
  mode: OcrPresetMode;
  language: OcrLanguageMode;
}

export interface OcrProgressUpdate {
  percent: number;
  label: string;
}

export interface OcrServiceError extends Error {
  errorCode?: string;
}

/**
 * Calls server-side /api/ai/ocr (Gemini 4 Hydrogen Vision) for high-accuracy
 * Vietnamese OCR, layout/table extraction, key-field extraction, and bounding boxes.
 */
export async function runAiOcrOnImage(
  imageDataUrl: string,
  options: Pick<RunOcrOptions, 'mode' | 'language'>,
  onProgress?: (update: OcrProgressUpdate) => void
): Promise<OcrPageResult> {
  onProgress?.({ percent: 22, label: 'Đang gửi trang tài liệu tới bộ máy OCR AI...' });

  const response = await fetch('/api/ai/ocr', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      imageDataUrl,
      mode: options.mode,
      language: options.language,
    }),
  });

  onProgress?.({ percent: 78, label: 'Đang phân tích văn bản, bảng biểu & bố cục...' });

  const payload = await response.json().catch(() => null);
  if (!response.ok) {
    const err = new Error(
      payload?.message || 'Không thể nhận diện văn bản qua OCR AI lúc này.'
    ) as OcrServiceError;
    err.errorCode = payload?.errorCode;
    throw err;
  }

  onProgress?.({ percent: 100, label: 'Hoàn tất nhận diện OCR AI' });
  return normalizeOcrResult(payload, 'ai');
}

/**
 * Runs client-side on-device OCR via Tesseract.js WASM (works privately on-device
 * and offline once language data is cached in IndexedDB).
 */
export async function runOfflineOcrOnImage(
  imageDataUrl: string,
  options: Pick<RunOcrOptions, 'language' | 'mode'>,
  onProgress?: (update: OcrProgressUpdate) => void
): Promise<OcrPageResult> {
  onProgress?.({ percent: 8, label: 'Đang tối ưu độ nét ảnh & tách khung bảng...' });

  const prepared = await prepareImageForOcr(imageDataUrl);
  const { width, height } = prepared;

  onProgress?.({ percent: 16, label: 'Đang khởi tạo bộ máy OCR trên máy...' });
  const { createWorker, PSM } = await import('tesseract.js');
  const tessLang =
    options.language === 'en' ? 'eng' : options.language === 'vi' ? 'vie' : 'vie+eng';

  const worker = await createWorker(tessLang, 1, {
    logger: (m: { status?: string; progress?: number }) => {
      if (typeof m.progress === 'number') {
        const pct = Math.min(95, Math.max(18, Math.round(18 + m.progress * 76)));
        const label =
          m.status === 'recognizing text'
            ? `Đang nhận diện ký tự tiếng Việt (${Math.round(m.progress * 100)}%)...`
            : 'Đang nạp gói ngôn ngữ tiếng Việt...';
        onProgress?.({ percent: pct, label });
      }
    },
  });

  try {
    await worker.setParameters({
      tessedit_pageseg_mode: options.mode === 'layout' ? PSM.SINGLE_BLOCK : PSM.AUTO,
      preserve_interword_spaces: '1',
    });

    const result = await worker.recognize(prepared.dataUrl, {}, { blocks: true });
    const data = result.data;

    const blocks: OcrTextBlock[] = [];
    const wordLines: OcrWordBox[][] = [];
    const cleanLines: string[] = [];
    let blockIdx = 0;

    const rawBlocks = data.blocks ?? [];
    for (const blk of rawBlocks) {
      for (const para of blk.paragraphs ?? []) {
        for (const line of para.lines ?? []) {
          const text = (line.text ?? '').replace(/\s+/g, ' ').trim();
          if (!text) continue;
          // Filter out decorative border/artifact noise (tiny low-confidence scraps)
          const lineConf = typeof line.confidence === 'number' ? line.confidence : 80;
          const alnumLen = text.replace(/[^0-9A-Za-zÀ-ỹ]/g, '').length;
          if ((lineConf < 42 && text.length <= 12) || alnumLen < 2) {
            continue;
          }

          cleanLines.push(text);
          blockIdx += 1;
          const bb = line.bbox;
          const bbox: [number, number, number, number] | undefined =
            bb && width > 0 && height > 0
              ? [
                  Math.round((bb.y0 / height) * 1000),
                  Math.round((bb.x0 / width) * 1000),
                  Math.round((bb.y1 / height) * 1000),
                  Math.round((bb.x1 / width) * 1000),
                ]
              : undefined;
          blocks.push({
            id: `tess-${blockIdx}`,
            text,
            type:
              text === text.toUpperCase() && text.length >= 5 && text.length <= 85
                ? 'heading'
                : 'paragraph',
            bbox,
          });

          const rowWords: OcrWordBox[] = [];
          for (const w of line.words ?? []) {
            const wt = (w.text ?? '').trim();
            if (!wt || !w.bbox) continue;
            // Ignore vertical/horizontal table border lines read as single "|" or "_"
            if (/^[|_—–\-=]+$/.test(wt)) continue;
            rowWords.push({
              text: wt,
              x0: Math.round((w.bbox.x0 / width) * 1000),
              y0: Math.round((w.bbox.y0 / height) * 1000),
              x1: Math.round((w.bbox.x1 / width) * 1000),
              y1: Math.round((w.bbox.y1 / height) * 1000),
            });
          }
          if (rowWords.length > 0) {
            wordLines.push(rowWords);
          }
        }
      }
    }

    const fullText = cleanLines.length > 0 ? cleanLines.join('\n') : (data.text ?? '').trim();
    const structured = extractStructuredMetadataFromOcr(fullText, wordLines);

    onProgress?.({ percent: 100, label: 'Hoàn tất nhận diện OCR trên máy' });

    return normalizeOcrResult(
      {
        fullText,
        language:
          options.language === 'en'
            ? 'Tiếng Anh'
            : options.language === 'vi'
              ? 'Tiếng Việt'
              : 'Việt - Anh',
        documentType: structured.documentType,
        suggestedTitle: structured.suggestedTitle,
        confidence: typeof data.confidence === 'number' ? data.confidence : 85,
        blocks,
        tables: structured.tables,
        keyFields: structured.keyFields,
      },
      'offline'
    );
  } finally {
    await worker.terminate();
  }
}

export async function runOcrOnScannedPage(
  imageDataUrl: string,
  options: RunOcrOptions,
  onProgress?: (update: OcrProgressUpdate) => void
): Promise<OcrPageResult> {
  if (options.engine === 'offline') {
    return runOfflineOcrOnImage(imageDataUrl, options, onProgress);
  }
  return runAiOcrOnImage(imageDataUrl, options, onProgress);
}

let cachedFontBytesPromise: Promise<Uint8Array | undefined> | null = null;

/**
 * Loads bundled DejaVuSans.ttf once from /fonts/DejaVuSans.ttf for embedding
 * invisible Vietnamese Unicode text layers inside Searchable PDFs.
 */
export function loadVietnameseSearchablePdfFont(): Promise<Uint8Array | undefined> {
  if (!cachedFontBytesPromise) {
    cachedFontBytesPromise = fetch('/fonts/DejaVuSans.ttf')
      .then((res) => (res.ok ? res.arrayBuffer() : undefined))
      .then((buf) => (buf ? new Uint8Array(buf) : undefined))
      .catch(() => undefined);
  }
  return cachedFontBytesPromise;
}
