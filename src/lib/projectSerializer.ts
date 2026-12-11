import {
  DEFAULT_APP_SETTINGS,
  DEFAULT_CALIBRATION,
  DEFAULT_EDIT_STATE,
  DEFAULT_PRINT_LAYOUT,
  PHOTO_SIZE_PRESETS,
} from './constants';
import { applyPaperSizeWithAutoFill } from './printLayout';
import type {
  AppSettings,
  PhotoProject,
  PrintCalibrationSettings,
  SourceImage,
} from '../types/photobooth';

export function createNewProject(
  sourceImage: SourceImage,
  settings: AppSettings = DEFAULT_APP_SETTINGS,
  name?: string
): PhotoProject {
  const now = Date.now();
  const defaultSize =
    PHOTO_SIZE_PRESETS.find((s) => s.id === settings.defaultPhotoSizeId) ?? PHOTO_SIZE_PRESETS[1];

  const initialLayout = applyPaperSizeWithAutoFill({
    paperId: settings.defaultPaperId,
    photoSize: defaultSize,
    layout: {
      ...DEFAULT_PRINT_LAYOUT,
      paperId: settings.defaultPaperId,
      marginMm: settings.defaultMarginMm,
    },
    calibration: settings.calibration,
  });

  return {
    version: 1,
    id: `proj_${now}_${Math.random().toString(36).slice(2, 8)}`,
    name: name?.trim() || `Ảnh thẻ ${new Date(now).toLocaleDateString('vi-VN')}`,
    createdAt: now,
    updatedAt: now,
    sourceImage,
    editState: structuredClone(DEFAULT_EDIT_STATE),
    photoSize: structuredClone(defaultSize),
    printLayout: initialLayout,
  };
}

export function normalizeLoadedProject(raw: unknown): PhotoProject | null {
  if (!raw || typeof raw !== 'object') return null;
  const candidate = raw as Partial<PhotoProject>;
  if (!candidate.id || !candidate.sourceImage || !candidate.sourceImage.dataUrl) {
    return null;
  }

  const comboPreset = PHOTO_SIZE_PRESETS.find((p) => p.category === 'combo');
  const normalizedPhotoSize =
    candidate.photoSize?.id === 'vn-passport' && comboPreset
      ? structuredClone(comboPreset)
      : candidate.photoSize ?? structuredClone(PHOTO_SIZE_PRESETS[1]);

  return {
    version: 1,
    id: String(candidate.id),
    name: String(candidate.name || 'Ảnh thẻ chưa đặt tên'),
    createdAt: Number(candidate.createdAt || Date.now()),
    updatedAt: Number(candidate.updatedAt || Date.now()),
    sourceImage: candidate.sourceImage,
    editState: {
      ...structuredClone(DEFAULT_EDIT_STATE),
      ...(candidate.editState ?? {}),
      crop: {
        ...DEFAULT_EDIT_STATE.crop,
        ...(candidate.editState?.crop ?? {}),
      },
      background: {
        ...DEFAULT_EDIT_STATE.background,
        ...(candidate.editState?.background ?? {}),
      },
      lighting: {
        ...DEFAULT_EDIT_STATE.lighting,
        ...(candidate.editState?.lighting ?? {}),
      },
      beauty: {
        ...DEFAULT_EDIT_STATE.beauty,
        ...(candidate.editState?.beauty ?? {}),
      },
      outfit: {
        ...DEFAULT_EDIT_STATE.outfit,
        ...(candidate.editState?.outfit ?? {}),
        overlayTransform: {
          ...DEFAULT_EDIT_STATE.outfit.overlayTransform,
          ...(candidate.editState?.outfit?.overlayTransform ?? {}),
        },
      },
    },
    photoSize: normalizedPhotoSize,
    printLayout: {
      ...DEFAULT_PRINT_LAYOUT,
      ...(candidate.printLayout ?? {}),
    },
    editedDataUrl: candidate.editedDataUrl,
    thumbnailDataUrl: candidate.thumbnailDataUrl,
  };
}

export function duplicateProjectRecord(project: PhotoProject): PhotoProject {
  const now = Date.now();
  return {
    ...structuredClone(project),
    id: `proj_${now}_${Math.random().toString(36).slice(2, 8)}`,
    name: `${project.name} (Bản sao)`,
    createdAt: now,
    updatedAt: now,
  };
}

export function computeCalibrationFromMeasurements(params: {
  measured100MmX: number;
  measured30MmW: number;
  measured40MmH: number;
  offsetXMm: number;
  offsetYMm: number;
}): PrintCalibrationSettings {
  const safe100 = params.measured100MmX > 80 && params.measured100MmX < 120
    ? params.measured100MmX
    : 100;
  const safe30 = params.measured30MmW > 20 && params.measured30MmW < 40
    ? params.measured30MmW
    : 30;
  const safe40 = params.measured40MmH > 28 && params.measured40MmH < 52
    ? params.measured40MmH
    : 40;

  // Blend ruler 100mm and box 30mm for horizontal scale accuracy
  const scaleXFromRuler = 100 / safe100;
  const scaleXFromBox = 30 / safe30;
  const scaleX = Number(((scaleXFromRuler + scaleXFromBox) / 2).toFixed(4));
  const scaleY = Number((40 / safe40).toFixed(4));

  return {
    scaleX: Math.max(0.85, Math.min(1.15, scaleX)),
    scaleY: Math.max(0.85, Math.min(1.15, scaleY)),
    offsetXMm: Math.max(-10, Math.min(10, Number(params.offsetXMm.toFixed(2)))),
    offsetYMm: Math.max(-10, Math.min(10, Number(params.offsetYMm.toFixed(2)))),
    lastMeasured100MmX: safe100,
    lastMeasured30x40W: safe30,
    lastMeasured30x40H: safe40,
    updatedAt: Date.now(),
  };
}

export function resetCalibration(): PrintCalibrationSettings {
  return { ...DEFAULT_CALIBRATION };
}
