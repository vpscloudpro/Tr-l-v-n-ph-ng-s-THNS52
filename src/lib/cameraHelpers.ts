import type { CameraFacing } from '../types/photobooth';

/**
 * ID photo capture defaults to true un-mirrored orientation
 * so preview and captured portrait match real left/right orientation.
 */
export const DEFAULT_CAMERA_MIRROR = false;

export interface CameraDeviceOption {
  deviceId: string;
  label: string;
  inferredFacing: CameraFacing | 'unknown';
}

export interface CameraSwitchTarget {
  facing: CameraFacing;
  deviceId?: string;
}

export function shouldMirrorCameraFrame(mirrorEnabled: boolean): boolean {
  return Boolean(mirrorEnabled);
}

export function inferCameraFacingFromLabel(label: string): CameraFacing | 'unknown' {
  const normalized = label.toLowerCase();
  if (!normalized.trim()) return 'unknown';

  const frontHints = ['front', 'user', 'selfie', 'facetime', 'trước', 'truoc', 'integrated'];
  const backHints = ['back', 'rear', 'environment', 'world', 'sau', 'wide', 'ultra', 'tele'];

  if (backHints.some((kw) => normalized.includes(kw))) {
    return 'environment';
  }
  if (frontHints.some((kw) => normalized.includes(kw))) {
    return 'user';
  }
  return 'unknown';
}

export function formatCameraDeviceLabel(
  rawLabel: string,
  inferredFacing: CameraFacing | 'unknown',
  index: number,
  sameFacingOrder: number
): string {
  const trimmed = rawLabel.trim();
  if (trimmed) {
    // Keep concise readable label while surfacing front/back hint
    if (inferredFacing === 'user' && !/trước|front|selfie/i.test(trimmed)) {
      return `Cam trước · ${trimmed}`;
    }
    if (inferredFacing === 'environment' && !/sau|back|rear/i.test(trimmed)) {
      return `Cam sau · ${trimmed}`;
    }
    return trimmed;
  }

  if (inferredFacing === 'user') {
    return sameFacingOrder > 1 ? `Camera trước ${sameFacingOrder}` : 'Camera trước';
  }
  if (inferredFacing === 'environment') {
    return sameFacingOrder > 1 ? `Camera sau ${sameFacingOrder}` : 'Camera sau';
  }
  return `Camera ${index + 1}`;
}

export function buildCameraDeviceOptions(
  devices: Array<{ kind: string; deviceId: string; label?: string }>
): CameraDeviceOption[] {
  const videoInputs = devices.filter(
    (d) => d.kind === 'videoinput' && typeof d.deviceId === 'string' && d.deviceId.length > 0
  );

  let frontCount = 0;
  let backCount = 0;
  let unknownCount = 0;

  return videoInputs.map((d, index) => {
    const rawLabel = d.label ?? '';
    const inferredFacing = inferCameraFacingFromLabel(rawLabel);
    let sameFacingOrder = 1;
    if (inferredFacing === 'user') {
      frontCount += 1;
      sameFacingOrder = frontCount;
    } else if (inferredFacing === 'environment') {
      backCount += 1;
      sameFacingOrder = backCount;
    } else {
      unknownCount += 1;
      sameFacingOrder = unknownCount;
    }

    return {
      deviceId: d.deviceId,
      inferredFacing,
      label: formatCameraDeviceLabel(rawLabel, inferredFacing, index, sameFacingOrder),
    };
  });
}

/**
 * Returns an ordered fallback chain of MediaStreamConstraints so mobile browsers
 * (iOS Safari, Android Chrome multi-lens phones) reliably switch between front,
 * rear, or specific camera lenses without getting stuck on the previous device.
 */
export function buildCameraConstraints(target: CameraSwitchTarget): MediaStreamConstraints[] {
  if (target.deviceId) {
    return [
      {
        audio: false,
        video: {
          deviceId: { exact: target.deviceId },
          width: { ideal: 1920 },
          height: { ideal: 2560 },
        },
      },
      {
        audio: false,
        video: {
          deviceId: { exact: target.deviceId },
        },
      },
      {
        audio: false,
        video: {
          facingMode: { ideal: target.facing },
        },
      },
    ];
  }

  return [
    {
      audio: false,
      video: {
        facingMode: { exact: target.facing },
        width: { ideal: 1920 },
        height: { ideal: 2560 },
      },
    },
    {
      audio: false,
      video: {
        facingMode: { ideal: target.facing },
        width: { ideal: 1920 },
        height: { ideal: 2560 },
      },
    },
    {
      audio: false,
      video: {
        facingMode: { ideal: target.facing },
      },
    },
    {
      audio: false,
      video: true,
    },
  ];
}

/**
 * Computes the next camera target when tapping the quick switch camera button.
 * Prefers switching to the opposite facing lens if available, or cycles across
 * enumerated devices on multi-camera mobile devices.
 */
export function pickNextCameraTarget(params: {
  currentFacing: CameraFacing;
  currentDeviceId?: string;
  devices: CameraDeviceOption[];
}): CameraSwitchTarget {
  const { currentFacing, currentDeviceId, devices } = params;
  const nextFacing: CameraFacing = currentFacing === 'user' ? 'environment' : 'user';

  if (devices.length <= 1) {
    return { facing: nextFacing, deviceId: undefined };
  }

  const oppositeMatch = devices.find(
    (d) => d.inferredFacing === nextFacing && d.deviceId !== currentDeviceId
  );
  if (oppositeMatch) {
    return { facing: nextFacing, deviceId: oppositeMatch.deviceId };
  }

  const currentIdx = devices.findIndex((d) => d.deviceId === currentDeviceId);
  if (currentIdx >= 0) {
    const nextDevice = devices[(currentIdx + 1) % devices.length];
    return {
      facing: nextDevice.inferredFacing === 'unknown' ? nextFacing : nextDevice.inferredFacing,
      deviceId: nextDevice.deviceId,
    };
  }

  return { facing: nextFacing, deviceId: undefined };
}
