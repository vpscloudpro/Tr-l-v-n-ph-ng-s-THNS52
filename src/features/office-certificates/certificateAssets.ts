import type { InvitationOrientation } from '../../types/office';
import { getCertificateVectorAssetMap } from '../../lib/office/certificateVectors';

const LANDSCAPE_ASSETS = getCertificateVectorAssetMap('landscape');
const PORTRAIT_ASSETS = getCertificateVectorAssetMap('portrait');

export function getCertificateAssetMap(orientation: InvitationOrientation): Record<string, string> {
  return orientation === 'landscape' ? LANDSCAPE_ASSETS : PORTRAIT_ASSETS;
}
