import type { PrintAdapter, PrintAdapterResult, PrintJobPayload } from './printAdapter';

const DYNAMIC_PRINT_STYLE_ID = 'pb-print-page-style';

export function buildDynamicPrintPageCss(widthMm: number, heightMm: number): string {
  const safeW = Number.isFinite(widthMm) && widthMm > 0 ? Number(widthMm.toFixed(2)) : 105;
  const safeH = Number.isFinite(heightMm) && heightMm > 0 ? Number(heightMm.toFixed(2)) : 148;
  return `@media print { @page { size: ${safeW}mm ${safeH}mm; margin: 0; } }`;
}

export function applyDynamicPrintPageRule(widthMm: number, heightMm: number): void {
  if (typeof document === 'undefined' || !document.head) return;
  let styleEl = document.getElementById(DYNAMIC_PRINT_STYLE_ID) as HTMLStyleElement | null;
  if (!styleEl) {
    styleEl = document.createElement('style');
    styleEl.id = DYNAMIC_PRINT_STYLE_ID;
    document.head.appendChild(styleEl);
  }
  styleEl.textContent = buildDynamicPrintPageCss(widthMm, heightMm);
}

export function isEmbeddedInIframe(
  win?: { self?: unknown; top?: unknown } | null
): boolean {
  const target = win ?? (typeof window !== 'undefined' ? window : null);
  if (!target) return false;
  try {
    return target.self !== target.top;
  } catch {
    // Accessing window.top across origins throws SecurityError -> embedded in an iframe
    return true;
  }
}

export function canPrintPdfInIframe(env?: {
  pdfViewerEnabled?: boolean;
  userAgent?: string;
  isEmbedded?: boolean;
}): boolean {
  const embedded = env?.isEmbedded ?? isEmbeddedInIframe();
  // Never nest a hidden blob: PDF iframe inside an already-embedded iframe:
  // Chrome loses transient user activation across async onload/setTimeout and PDFium silently drops print().
  if (embedded) {
    return false;
  }

  const nav = typeof navigator !== 'undefined' ? navigator : undefined;
  const pdfEnabled =
    env?.pdfViewerEnabled ??
    (nav as (Navigator & { pdfViewerEnabled?: boolean }) | undefined)?.pdfViewerEnabled;
  const ua = env?.userAgent ?? nav?.userAgent ?? '';

  // Mobile browsers (iOS Safari, Android Chrome) cannot reliably print inline PDFs inside hidden iframes
  if (/Android|iPhone|iPad|iPod|Mobile/i.test(ua)) {
    return false;
  }

  return pdfEnabled === true;
}

export function printPdfIframeSync(
  iframe: { contentWindow?: { focus?: () => void; print?: () => void } | null } | null
): PrintAdapterResult | null {
  const win = iframe?.contentWindow;
  if (!win || typeof win.print !== 'function') {
    return null;
  }

  try {
    win.focus?.();
    win.print();
    return {
      status: 'dialog-opened',
      message:
        'Đã mở hộp thoại in của trình duyệt bằng tệp PDF chuẩn mm thực tế (giống bản Xuất PDF). Hãy chọn máy in, kiểm tra đúng khổ giấy và tỷ lệ 100% trước khi xác nhận in.',
    };
  } catch {
    return null;
  }
}

export interface PrintRuntimeWindow {
  self?: unknown;
  top?: unknown;
  focus?: () => void;
  print?: () => void;
  addEventListener?: (type: string, listener: () => void) => void;
  removeEventListener?: (type: string, listener: () => void) => void;
}

export class SystemPrintAdapter implements PrintAdapter {
  readonly id = 'system-print';
  readonly name = 'Hộp thoại in trình duyệt';

  isAvailable(win?: PrintRuntimeWindow | null): boolean {
    const target = win ?? (typeof window !== 'undefined' ? window : null);
    return Boolean(target && typeof target.print === 'function');
  }

  executeSync(
    job: PrintJobPayload,
    runtime?: {
      win?: PrintRuntimeWindow | null;
      now?: () => number;
    }
  ): PrintAdapterResult {
    const targetWin = runtime?.win ?? (typeof window !== 'undefined' ? window : null);
    if (!this.isAvailable(targetWin) || !targetWin?.print) {
      return {
        status: 'unavailable',
        message:
          'Trình duyệt hiện tại không hỗ trợ hộp thoại in trực tiếp. Vui lòng chọn Xuất PDF để in bằng ứng dụng hệ thống.',
      };
    }

    // Apply exact physical paper size rule synchronously before opening native print dialog
    applyDynamicPrintPageRule(job.layoutResult.paperWidthMm, job.layoutResult.paperHeightMm);

    const now = runtime?.now ?? (() => Date.now());
    const embedded = isEmbeddedInIframe(targetWin);

    let beforePrintFired = false;
    let afterPrintFired = false;
    const onBeforePrint = () => {
      beforePrintFired = true;
    };
    const onAfterPrint = () => {
      afterPrintFired = true;
    };

    targetWin.addEventListener?.('beforeprint', onBeforePrint);
    targetWin.addEventListener?.('afterprint', onAfterPrint);

    const startedAt = now();
    try {
      try {
        targetWin.focus?.();
      } catch {
        // Ignore focus restriction inside sandboxed frames
      }

      // Trigger browser's native print dialog synchronously inside the click gesture stack
      targetWin.print();
    } catch {
      return {
        status: 'blocked',
        message:
          'Khung xem trước hiện tại đang chặn hộp thoại in của trình duyệt. Hãy mở ứng dụng ở tab trình duyệt riêng để in trực tiếp, hoặc bấm Xuất PDF để tải tệp chuẩn mm về in ngay.',
      };
    } finally {
      targetWin.removeEventListener?.('beforeprint', onBeforePrint);
      targetWin.removeEventListener?.('afterprint', onAfterPrint);
    }

    const elapsedMs = now() - startedAt;
    const dialogObserved = beforePrintFired || afterPrintFired || elapsedMs >= 150;

    // Inside a sandboxed iframe missing `allow-modals` (e.g. embedded preview panes),
    // Chromium ignores window.print() silently without throwing or firing beforeprint.
    if (embedded && !dialogObserved) {
      return {
        status: 'blocked',
        message:
          'Khung xem trước (iframe) đang chặn hộp thoại in của trình duyệt (thiếu quyền allow-modals). Hãy mở ứng dụng ở tab trình duyệt riêng để dùng nút In ngay, hoặc bấm Xuất PDF để tải tệp chuẩn mm về in ngay.',
      };
    }

    return {
      status: 'dialog-opened',
      message:
        'Đã mở hộp thoại in của trình duyệt với bản in chuẩn mm (300 DPI). Hãy chọn máy in của bạn (hoặc Lưu dưới dạng PDF), kiểm tra đúng khổ giấy và tỷ lệ 100% trước khi xác nhận in.',
    };
  }

  async execute(job: PrintJobPayload): Promise<PrintAdapterResult> {
    return this.executeSync(job);
  }
}

