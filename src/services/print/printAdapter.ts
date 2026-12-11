import type {
  PhotoSize,
  PrintCalibrationSettings,
  PrintLayout,
  PrintLayoutResult,
} from '../../types/photobooth';

export interface PrintJobPayload {
  projectName: string;
  photoDataUrl: string;
  /** Optional size-specific image data URLs keyed by PlacedPhoto.sizeLabel (e.g. '3×4', '4×6') */
  photoDataUrls?: Record<string, string>;
  photoSize: PhotoSize;
  layout: PrintLayout;
  layoutResult: PrintLayoutResult;
  calibration?: PrintCalibrationSettings;
}

export interface PrintAdapterResult {
  status: 'exported' | 'dialog-opened' | 'blocked' | 'unavailable';
  fileName?: string;
  blobUrl?: string;
  message: string;
}

export interface PrintAdapter {
  readonly id: string;
  readonly name: string;
  isAvailable(): boolean;
  execute(job: PrintJobPayload): Promise<PrintAdapterResult>;
}
