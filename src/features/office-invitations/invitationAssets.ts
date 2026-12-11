import bgTrongDongPortrait from '../../assets/images/invite_bg_trong_dong_1795664740368.jpg';
import bgHanhChinhPortrait from '../../assets/images/invite_bg_hanh_chinh_1795664742312.jpg';
import bgSinhNhatPortrait from '../../assets/images/invite_bg_sinh_nhat_1795664744170.jpg';
import bgMoiHopPortrait from '../../assets/images/invite_bg_moi_hop_1795664744238.jpg';

import bgTrongDongLandscape from '../../assets/images/invite_land_trong_dong_1795666579638.jpg';
import bgHanhChinhLandscape from '../../assets/images/invite_land_hanh_chinh_1795666580767.jpg';
import bgSinhNhatLandscape from '../../assets/images/invite_land_sinh_nhat_1795666582625.jpg';
import bgMoiHopLandscape from '../../assets/images/invite_land_moi_hop_1795666582741.jpg';
import type { InvitationOrientation } from '../../types/office';

export interface OrientationAssetPair {
  portrait: string;
  landscape: string;
}

export const INVITATION_BG_ASSETS: Record<string, OrientationAssetPair> = {
  'bg-trong-dong': {
    portrait: bgTrongDongPortrait,
    landscape: bgTrongDongLandscape,
  },
  'bg-hanh-chinh': {
    portrait: bgHanhChinhPortrait,
    landscape: bgHanhChinhLandscape,
  },
  'bg-sinh-nhat': {
    portrait: bgSinhNhatPortrait,
    landscape: bgSinhNhatLandscape,
  },
  'bg-moi-hop': {
    portrait: bgMoiHopPortrait,
    landscape: bgMoiHopLandscape,
  },
};

export function getOrientationAssetMap(
  orientation: InvitationOrientation
): Record<string, string> {
  const result: Record<string, string> = {};
  for (const [id, pair] of Object.entries(INVITATION_BG_ASSETS)) {
    result[id] = pair[orientation];
  }
  return result;
}
