import assert from 'node:assert/strict';
import test from 'node:test';
import { DEFAULT_PRINT_LAYOUT, PHOTO_SIZE_PRESETS } from '../../lib/constants.ts';
import { calculatePrintLayout } from '../../lib/printLayout.ts';
import {
  buildDynamicPrintPageCss,
  canPrintPdfInIframe,
  isEmbeddedInIframe,
  printPdfIframeSync,
  SystemPrintAdapter,
} from './systemPrintAdapter.ts';

function makeJob() {
  const photoSize = PHOTO_SIZE_PRESETS[1];
  const layout = { ...DEFAULT_PRINT_LAYOUT };
  const layoutResult = calculatePrintLayout({ photoSize, layout });
  return {
    projectName: 'test',
    photoDataUrl: '',
    photoSize,
    layout,
    layoutResult,
  };
}

test('buildDynamicPrintPageCss generates exact mm @page rule', () => {
  assert.equal(
    buildDynamicPrintPageCss(105, 148),
    '@media print { @page { size: 105mm 148mm; margin: 0; } }'
  );
  assert.equal(
    buildDynamicPrintPageCss(297, 210),
    '@media print { @page { size: 297mm 210mm; margin: 0; } }'
  );
});

test('buildDynamicPrintPageCss falls back safely on invalid dimensions', () => {
  assert.equal(
    buildDynamicPrintPageCss(Number.NaN, -5),
    '@media print { @page { size: 105mm 148mm; margin: 0; } }'
  );
});

test('isEmbeddedInIframe detects standalone, iframe, and cross-origin SecurityError', () => {
  const same = {};
  assert.equal(isEmbeddedInIframe({ self: same, top: same }), false);
  assert.equal(isEmbeddedInIframe({ self: {}, top: {} }), true);
  const crossOriginWin = {
    self: {},
    get top() {
      throw new Error('Blocked cross-origin frame');
    },
  };
  assert.equal(isEmbeddedInIframe(crossOriginWin), true);
});

test('canPrintPdfInIframe disables nested PDF iframes on mobile, no-pdf-viewer, or embedded iframes', () => {
  assert.equal(
    canPrintPdfInIframe({
      pdfViewerEnabled: true,
      userAgent: 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) Chrome/130.0.0.0',
      isEmbedded: false,
    }),
    true
  );
  assert.equal(
    canPrintPdfInIframe({
      pdfViewerEnabled: true,
      userAgent: 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) Chrome/130.0.0.0',
      isEmbedded: true,
    }),
    false
  );
  assert.equal(
    canPrintPdfInIframe({
      pdfViewerEnabled: true,
      userAgent: 'Mozilla/5.0 (iPhone; CPU iPhone OS 17_0 like Mac OS X) Mobile/15E148',
      isEmbedded: false,
    }),
    false
  );
  assert.equal(
    canPrintPdfInIframe({
      pdfViewerEnabled: false,
      userAgent: 'Mozilla/5.0 (Macintosh; Intel Mac OS X 14_0) Safari/605.1.15',
      isEmbedded: false,
    }),
    false
  );
});

test('printPdfIframeSync calls contentWindow.print synchronously and handles errors gracefully', () => {
  let focused = 0;
  let printed = 0;
  const ok = printPdfIframeSync({
    contentWindow: {
      focus: () => {
        focused++;
      },
      print: () => {
        printed++;
      },
    },
  });
  assert.equal(focused, 1);
  assert.equal(printed, 1);
  assert.equal(ok?.status, 'dialog-opened');
  assert.ok(ok?.message.includes('PDF'));

  const failed = printPdfIframeSync({
    contentWindow: {
      print: () => {
        throw new Error('Blocked');
      },
    },
  });
  assert.equal(failed, null);
});

test('SystemPrintAdapter returns unavailable cleanly when window.print is absent', () => {
  const adapter = new SystemPrintAdapter();
  assert.equal(adapter.isAvailable(), false);
  const res = adapter.executeSync(makeJob());
  assert.equal(res.status, 'unavailable');
  assert.equal(res.message.toLowerCase().includes('epson'), false);
});

test('SystemPrintAdapter detects sandboxed iframe silently ignoring window.print()', () => {
  const adapter = new SystemPrintAdapter();
  let printCalls = 0;
  const res = adapter.executeSync(makeJob(), {
    win: {
      self: {},
      top: {}, // Embedded in iframe
      addEventListener: () => undefined,
      removeEventListener: () => undefined,
      print: () => {
        printCalls++;
        // Simulates Chromium sandbox without allow-modals: returns immediately, no beforeprint
      },
    },
    now: () => 1000,
  });
  assert.equal(printCalls, 1);
  assert.equal(res.status, 'blocked');
  assert.ok(res.message.includes('allow-modals'));
});

test('SystemPrintAdapter succeeds inside iframe when allow-modals fires beforeprint', () => {
  const adapter = new SystemPrintAdapter();
  const listeners = new Map<string, Set<() => void>>();
  const res = adapter.executeSync(makeJob(), {
    win: {
      self: {},
      top: {}, // Embedded in iframe
      addEventListener: (type, fn) => {
        if (!listeners.has(type)) listeners.set(type, new Set());
        listeners.get(type)?.add(fn);
      },
      removeEventListener: (type, fn) => {
        listeners.get(type)?.delete(fn);
      },
      print: () => {
        listeners.get('beforeprint')?.forEach((fn) => fn());
        listeners.get('afterprint')?.forEach((fn) => fn());
      },
    },
    now: () => 1000,
  });
  assert.equal(res.status, 'dialog-opened');
});

test('SystemPrintAdapter returns blocked when window.print throws SecurityError', () => {
  const adapter = new SystemPrintAdapter();
  const same = {};
  const res = adapter.executeSync(makeJob(), {
    win: {
      self: same,
      top: same,
      print: () => {
        throw new Error('SecurityError');
      },
    },
  });
  assert.equal(res.status, 'blocked');
});
