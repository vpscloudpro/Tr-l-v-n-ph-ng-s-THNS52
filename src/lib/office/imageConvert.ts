import type { ImageOutputFormat } from '../../types/office';

export function formatFileSize(bytes: number): string {
  if (!Number.isFinite(bytes) || bytes <= 0) return '0 B';
  if (bytes < 1024) return `${Math.round(bytes)} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

export function calculateTargetDimensions(
  srcWidth: number,
  srcHeight: number,
  maxWidth: number | null,
  maxHeight: number | null,
  keepAspect = true
): { width: number; height: number } {
  const safeW = Math.max(1, Math.round(srcWidth));
  const safeH = Math.max(1, Math.round(srcHeight));

  if (!maxWidth && !maxHeight) {
    return { width: safeW, height: safeH };
  }

  if (!keepAspect) {
    return {
      width: Math.max(1, Math.round(maxWidth ?? safeW)),
      height: Math.max(1, Math.round(maxHeight ?? safeH)),
    };
  }

  const ratioW = maxWidth ? maxWidth / safeW : Infinity;
  const ratioH = maxHeight ? maxHeight / safeH : Infinity;
  const scale = Math.min(1, ratioW, ratioH);

  return {
    width: Math.max(1, Math.round(safeW * scale)),
    height: Math.max(1, Math.round(safeH * scale)),
  };
}

export function buildConvertedFileName(
  originalName: string,
  targetFormat: ImageOutputFormat
): string {
  const ext = targetFormat === 'jpeg' ? 'jpg' : targetFormat;
  const cleaned = originalName.trim() || 'image';
  const dotIdx = cleaned.lastIndexOf('.');
  const base = dotIdx > 0 ? cleaned.slice(0, dotIdx) : cleaned;
  return `${base}.${ext}`;
}

export function computeCompressionRatioPercent(originalBytes: number, newBytes: number): number {
  if (!Number.isFinite(originalBytes) || originalBytes <= 0) return 0;
  return Math.round(((originalBytes - newBytes) / originalBytes) * 100);
}

/**
 * Encodes raw RGBA ImageData into an uncompressed 24-bit Windows BMP Blob
 * so BMP format conversion works reliably across all browsers.
 */
export function encodeImageDataToBmpBlob(imageData: ImageData): Blob {
  const { width, height, data } = imageData;
  const rowStride = Math.ceil((width * 3) / 4) * 4;
  const pixelArraySize = rowStride * height;
  const fileSize = 54 + pixelArraySize;
  const buffer = new ArrayBuffer(fileSize);
  const view = new DataView(buffer);

  // BITMAPFILEHEADER
  view.setUint8(0, 0x42); // 'B'
  view.setUint8(1, 0x4d); // 'M'
  view.setUint32(2, fileSize, true);
  view.setUint32(6, 0, true);
  view.setUint32(10, 54, true);

  // BITMAPINFOHEADER
  view.setUint32(14, 40, true);
  view.setInt32(18, width, true);
  view.setInt32(22, height, true); // bottom-up
  view.setUint16(26, 1, true);
  view.setUint16(28, 24, true); // 24-bit RGB
  view.setUint32(30, 0, true);
  view.setUint32(34, pixelArraySize, true);
  view.setInt32(38, 2835, true); // 72 DPI
  view.setInt32(42, 2835, true);
  view.setUint32(46, 0, true);
  view.setUint32(50, 0, true);

  const bytes = new Uint8Array(buffer);
  for (let y = 0; y < height; y++) {
    const srcRow = height - 1 - y;
    const dstRowOffset = 54 + y * rowStride;
    for (let x = 0; x < width; x++) {
      const srcIdx = (srcRow * width + x) * 4;
      const dstIdx = dstRowOffset + x * 3;
      bytes[dstIdx] = data[srcIdx + 2]; // B
      bytes[dstIdx + 1] = data[srcIdx + 1]; // G
      bytes[dstIdx + 2] = data[srcIdx]; // R
    }
  }

  return new Blob([buffer], { type: 'image/bmp' });
}
