/**
 * MediaPipe's Emscripten WASM build writes C++ `INFO:` diagnostics
 * (e.g. "INFO: Created TensorFlow Lite XNNPACK delegate for CPU.")
 * to `stderr`, which browsers surface as `console.error`.
 *
 * This ref-counted guard downgrades ONLY those known informational TFLite/WASM
 * `INFO:` lines to `console.info` while MediaPipe initializes/runs, preserving
 * all genuine errors untouched.
 */

let activeGuards = 0;
let originalConsoleError: typeof console.error | null = null;

export function isBenignTfliteInfoLog(args: unknown[]): boolean {
  if (args.length === 0) return false;
  const first = args[0];
  if (typeof first !== 'string') return false;
  return (
    first.startsWith('INFO: Created TensorFlow Lite XNNPACK delegate') ||
    first.startsWith('INFO: Initialized TensorFlow Lite runtime') ||
    /^INFO:\s+.*TensorFlow Lite/i.test(first)
  );
}

function acquireGuard(): void {
  if (typeof console === 'undefined' || typeof console.error !== 'function') {
    return;
  }
  if (activeGuards === 0) {
    originalConsoleError = console.error;
    console.error = (...args: unknown[]) => {
      if (isBenignTfliteInfoLog(args)) {
        if (typeof console.info === 'function') {
          console.info(...args);
        }
        return;
      }
      originalConsoleError?.apply(console, args);
    };
  }
  activeGuards++;
}

function releaseGuard(): void {
  if (activeGuards === 0) return;
  activeGuards = Math.max(0, activeGuards - 1);
  if (activeGuards === 0 && originalConsoleError) {
    console.error = originalConsoleError;
    originalConsoleError = null;
  }
}

export function withMutedTfliteInfoLogsSync<T>(task: () => T): T {
  acquireGuard();
  try {
    return task();
  } finally {
    releaseGuard();
  }
}

export async function withMutedTfliteInfoLogs<T>(task: () => Promise<T>): Promise<T> {
  acquireGuard();
  try {
    return await task();
  } finally {
    releaseGuard();
  }
}
