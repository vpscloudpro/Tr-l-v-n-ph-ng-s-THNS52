import { FilesetResolver, FaceLandmarker } from '@mediapipe/tasks-vision';
import {
  withMutedTfliteInfoLogs,
  withMutedTfliteInfoLogsSync,
} from '../../lib/mediapipeLogGuard';
import type { FaceAnalysisResult, FaceMakeupLandmarks } from '../../types/photobooth';

const OUTER_LIP_INDICES = [
  61, 185, 40, 39, 37, 0, 267, 269, 270, 409, 291, 375, 321, 405, 314, 17, 84, 181, 91, 146,
];
const INNER_LIP_INDICES = [
  78, 191, 80, 81, 82, 13, 312, 311, 310, 415, 308, 324, 318, 402, 317, 14, 87, 178, 88, 95,
];
const LEFT_EYEBROW_INDICES = [70, 63, 105, 66, 107, 55, 65, 52, 53, 46];
const RIGHT_EYEBROW_INDICES = [300, 293, 334, 296, 336, 285, 295, 282, 283, 276];

let landmarkerPromise: Promise<FaceLandmarker | null> | null = null;

async function getFaceLandmarker(): Promise<FaceLandmarker | null> {
  if (landmarkerPromise) return landmarkerPromise;

  landmarkerPromise = withMutedTfliteInfoLogs(async () => {
    try {
      const vision = await FilesetResolver.forVisionTasks('/mediapipe/wasm');
      // Use official MediaPipe model if reachable; falls back gracefully offline
      const landmarker = await FaceLandmarker.createFromOptions(vision, {
        baseOptions: {
          modelAssetPath:
            'https://storage.googleapis.com/mediapipe-models/face_landmarker/face_landmarker/float16/1/face_landmarker.task',
          delegate: 'CPU',
        },
        runningMode: 'IMAGE',
        numFaces: 2,
      });
      return landmarker;
    } catch {
      return null;
    }
  });

  return landmarkerPromise;
}

/**
 * Deterministic local skin-chrominance + symmetry portrait analyzer.
 * Used as zero-latency offline fallback when MediaPipe .task model cannot be fetched.
 */
export function analyzePortraitPixelsLocally(
  canvas: HTMLCanvasElement
): FaceAnalysisResult {
  const ctx = canvas.getContext('2d', { willReadFrequently: true });
  if (!ctx) {
    return {
      faceCount: 0,
      rollDegrees: 0,
      lightingScore: 0.5,
      statusCode: 'no-face',
      message: 'Đưa khuôn mặt vào giữa khung',
      engine: 'local-analyzer',
    };
  }

  const w = canvas.width;
  const h = canvas.height;
  const { data } = ctx.getImageData(0, 0, w, h);

  let totalLum = 0;
  let skinCount = 0;
  let minX = w;
  let maxX = 0;
  let minY = h;
  let maxY = 0;
  let sumX = 0;
  let sumY = 0;

  // Focus upper-middle 72% where portrait head resides
  const startY = Math.floor(h * 0.06);
  const endY = Math.floor(h * 0.78);
  const startX = Math.floor(w * 0.12);
  const endX = Math.floor(w * 0.88);
  let samples = 0;

  for (let y = startY; y < endY; y += 2) {
    for (let x = startX; x < endX; x += 2) {
      const idx = (y * w + x) * 4;
      const r = data[idx];
      const g = data[idx + 1];
      const b = data[idx + 2];
      const lum = (0.299 * r + 0.587 * g + 0.114 * b) / 255;
      totalLum += lum;
      samples++;

      // YCbCr skin chrominance bounds
      const cb = 128 - 0.168736 * r - 0.331264 * g + 0.5 * b;
      const cr = 128 + 0.5 * r - 0.418688 * g - 0.081312 * b;
      if (cb >= 77 && cb <= 127 && cr >= 133 && cr <= 175 && r > 60) {
        skinCount++;
        sumX += x;
        sumY += y;
        if (x < minX) minX = x;
        if (x > maxX) maxX = x;
        if (y < minY) minY = y;
        if (y > maxY) maxY = y;
      }
    }
  }

  const lightingScore = samples > 0 ? totalLum / samples : 0.5;
  if (lightingScore < 0.24) {
    return {
      faceCount: skinCount > 30 ? 1 : 0,
      rollDegrees: 0,
      lightingScore,
      statusCode: 'low-light',
      message: 'Ánh sáng chưa đủ',
      engine: 'local-analyzer',
    };
  }

  const skinRatio = skinCount / Math.max(1, samples);
  if (skinRatio < 0.035) {
    return {
      faceCount: 0,
      rollDegrees: 0,
      lightingScore,
      statusCode: 'no-face',
      message: 'Đưa khuôn mặt vào giữa khung',
      engine: 'local-analyzer',
    };
  }

  const cx = sumX / skinCount / w;
  const cy = sumY / skinCount / h;
  const boxW = Math.max(0.15, (maxX - minX) / w);
  const boxH = Math.max(0.18, (maxY - minY) / h);

  const faceBox = {
    x: Math.max(0, cx - boxW / 2),
    y: Math.max(0, cy - boxH / 2),
    width: Math.min(1, boxW),
    height: Math.min(1, boxH),
  };

  if (boxH < 0.22) {
    return {
      faceCount: 1,
      faceBox,
      rollDegrees: 0,
      lightingScore,
      statusCode: 'closer',
      message: 'Di chuyển gần hơn',
      engine: 'local-analyzer',
    };
  }

  if (Math.abs(cx - 0.5) > 0.14 || cy < 0.22 || cy > 0.62) {
    return {
      faceCount: 1,
      faceBox,
      rollDegrees: 0,
      lightingScore,
      statusCode: 'center',
      message: 'Đưa khuôn mặt vào giữa khung',
      engine: 'local-analyzer',
    };
  }

  return {
    faceCount: 1,
    faceBox,
    leftEye: { x: cx - boxW * 0.2, y: cy - boxH * 0.12 },
    rightEye: { x: cx + boxW * 0.2, y: cy - boxH * 0.12 },
    rollDegrees: 0,
    lightingScore,
    statusCode: 'ready',
    message: 'Sẵn sàng chụp',
    engine: 'local-analyzer',
  };
}

export async function analyzePortraitImage(
  source: HTMLVideoElement | HTMLImageElement | HTMLCanvasElement
): Promise<FaceAnalysisResult> {
  // Draw downscaled frame onto tiny analysis canvas
  const analysisCanvas = document.createElement('canvas');
  const targetW = 192;
  const srcW =
    source instanceof HTMLVideoElement
      ? source.videoWidth || 480
      : source instanceof HTMLImageElement
        ? source.naturalWidth || 480
        : source.width;
  const srcH =
    source instanceof HTMLVideoElement
      ? source.videoHeight || 640
      : source instanceof HTMLImageElement
        ? source.naturalHeight || 640
        : source.height;
  const targetH = Math.max(120, Math.round((targetW * srcH) / Math.max(1, srcW)));
  analysisCanvas.width = targetW;
  analysisCanvas.height = targetH;

  const ctx = analysisCanvas.getContext('2d', { willReadFrequently: true });
  if (!ctx) {
    return analyzePortraitPixelsLocally(analysisCanvas);
  }
  ctx.drawImage(source, 0, 0, targetW, targetH);

  // Measure average frame brightness
  const pixels = ctx.getImageData(0, 0, targetW, targetH).data;
  let lumSum = 0;
  for (let i = 0; i < pixels.length; i += 16) {
    lumSum += (0.299 * pixels[i] + 0.587 * pixels[i + 1] + 0.114 * pixels[i + 2]) / 255;
  }
  const lightingScore = lumSum / Math.max(1, Math.ceil(pixels.length / 16));

  const landmarker = await getFaceLandmarker();
  if (landmarker) {
    try {
      const result = withMutedTfliteInfoLogsSync(() => landmarker.detect(analysisCanvas));
      const faces = result.faceLandmarks ?? [];

      if (faces.length === 0) {
        return {
          faceCount: 0,
          rollDegrees: 0,
          lightingScore,
          statusCode: lightingScore < 0.24 ? 'low-light' : 'no-face',
          message: lightingScore < 0.24 ? 'Ánh sáng chưa đủ' : 'Đưa khuôn mặt vào giữa khung',
          engine: 'mediapipe',
        };
      }

      if (faces.length > 1) {
        return {
          faceCount: faces.length,
          rollDegrees: 0,
          lightingScore,
          statusCode: 'multi-face',
          message: 'Phát hiện nhiều khuôn mặt — Chỉ giữ 1 người trong khung',
          engine: 'mediapipe',
        };
      }

      const lm = faces[0];
      let minX = 1;
      let maxX = 0;
      let minY = 1;
      let maxY = 0;
      for (const pt of lm) {
        if (pt.x < minX) minX = pt.x;
        if (pt.x > maxX) maxX = pt.x;
        if (pt.y < minY) minY = pt.y;
        if (pt.y > maxY) maxY = pt.y;
      }

      // MediaPipe eye outer corners: 33 (left eye), 263 (right eye)
      const leftEye = lm[33] ?? { x: minX + (maxX - minX) * 0.3, y: minY + (maxY - minY) * 0.4 };
      const rightEye = lm[263] ?? { x: minX + (maxX - minX) * 0.7, y: minY + (maxY - minY) * 0.4 };

      const dx = rightEye.x - leftEye.x;
      const dy = rightEye.y - leftEye.y;
      const rollDegrees = Number(((Math.atan2(dy, dx) * 180) / Math.PI).toFixed(1));

      const faceBox = {
        x: minX,
        y: minY,
        width: maxX - minX,
        height: maxY - minY,
      };
      const centerX = minX + faceBox.width / 2;
      const centerY = minY + faceBox.height / 2;

      if (lightingScore < 0.24) {
        return {
          faceCount: 1,
          faceBox,
          leftEye,
          rightEye,
          rollDegrees,
          lightingScore,
          statusCode: 'low-light',
          message: 'Ánh sáng chưa đủ',
          engine: 'mediapipe',
        };
      }
      if (faceBox.height < 0.24) {
        return {
          faceCount: 1,
          faceBox,
          leftEye,
          rightEye,
          rollDegrees,
          lightingScore,
          statusCode: 'closer',
          message: 'Di chuyển gần hơn',
          engine: 'mediapipe',
        };
      }
      if (Math.abs(centerX - 0.5) > 0.14 || centerY < 0.24 || centerY > 0.62) {
        return {
          faceCount: 1,
          faceBox,
          leftEye,
          rightEye,
          rollDegrees,
          lightingScore,
          statusCode: 'center',
          message: 'Đưa khuôn mặt vào giữa khung',
          engine: 'mediapipe',
        };
      }
      if (Math.abs(rollDegrees) > 5) {
        return {
          faceCount: 1,
          faceBox,
          leftEye,
          rightEye,
          rollDegrees,
          lightingScore,
          statusCode: 'straighten',
          message: 'Giữ đầu thẳng',
          engine: 'mediapipe',
        };
      }

      return {
        faceCount: 1,
        faceBox,
        leftEye,
        rightEye,
        rollDegrees,
        lightingScore,
        statusCode: 'ready',
        message: 'Sẵn sàng chụp',
        engine: 'mediapipe',
      };
    } catch {
      // Fall through to local pixel analyzer
    }
  }

  return analyzePortraitPixelsLocally(analysisCanvas);
}

/**
 * Extracts normalized lip & eyebrow polygon contours from a composed portrait canvas
 * using MediaPipe FaceLandmarker when available. Returns null offline so the pure
 * local pixel-ROI fallback runs seamlessly.
 */
export async function detectFaceMakeupLandmarks(
  canvas: HTMLCanvasElement
): Promise<FaceMakeupLandmarks | null> {
  const landmarker = await getFaceLandmarker();
  if (!landmarker) return null;

  try {
    // Downscale detection input for fast consistent landmark inference
    const targetW = Math.min(320, Math.max(120, canvas.width));
    const targetH = Math.max(
      120,
      Math.round((targetW * canvas.height) / Math.max(1, canvas.width))
    );

    const probeCanvas = document.createElement('canvas');
    probeCanvas.width = targetW;
    probeCanvas.height = targetH;
    const ctx = probeCanvas.getContext('2d', { willReadFrequently: true });
    if (!ctx) return null;
    ctx.drawImage(canvas, 0, 0, targetW, targetH);

    const result = withMutedTfliteInfoLogsSync(() => landmarker.detect(probeCanvas));
    const faces = result.faceLandmarks ?? [];
    if (faces.length === 0) return null;

    const lm = faces[0];
    const pick = (indices: number[]) =>
      indices
        .map((idx) => lm[idx])
        .filter((pt): pt is NonNullable<typeof pt> => Boolean(pt))
        .map((pt) => ({ x: pt.x, y: pt.y }));

    const outerLips = pick(OUTER_LIP_INDICES);
    const innerLips = pick(INNER_LIP_INDICES);
    const leftEyebrow = pick(LEFT_EYEBROW_INDICES);
    const rightEyebrow = pick(RIGHT_EYEBROW_INDICES);

    if (outerLips.length < 6 || leftEyebrow.length < 4 || rightEyebrow.length < 4) {
      return null;
    }

    return {
      outerLips,
      innerLips,
      leftEyebrow,
      rightEyebrow,
    };
  } catch {
    return null;
  }
}
