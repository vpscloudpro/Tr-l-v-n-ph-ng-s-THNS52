import type { InvitationOrientation } from '../../types/office';

export type CertificateVectorPresetId =
  | 'cert-bg-co-dien'
  | 'cert-bg-giao-duc'
  | 'cert-bg-doanh-nghiep'
  | 'cert-bg-hoc-thuat'
  | 'cert-bg-trong-dong';

function toSvgDataUri(svg: string): string {
  return `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg.trim())}`;
}

function getDimensions(orientation: InvitationOrientation): { W: number; H: number } {
  return orientation === 'landscape' ? { W: 1400, H: 990 } : { W: 990, H: 1400 };
}

function buildTrongDongWatermark(cx: number, cy: number, radius: number, color: string, opacity: number): string {
  const rays: string[] = [];
  const rayCount = 14;
  for (let i = 0; i < rayCount; i++) {
    const angle = (i * 360) / rayCount;
    const rad = (angle * Math.PI) / 180;
    const radL = ((angle - 6) * Math.PI) / 180;
    const radR = ((angle + 6) * Math.PI) / 180;
    const rInner = radius * 0.22;
    const rOuter = radius * 0.56;
    const x1 = (cx + Math.cos(radL) * rInner).toFixed(1);
    const y1 = (cy + Math.sin(radL) * rInner).toFixed(1);
    const xTip = (cx + Math.cos(rad) * rOuter).toFixed(1);
    const yTip = (cy + Math.sin(rad) * rOuter).toFixed(1);
    const x2 = (cx + Math.cos(radR) * rInner).toFixed(1);
    const y2 = (cy + Math.sin(radR) * rInner).toFixed(1);
    rays.push(`<polygon points="${x1},${y1} ${xTip},${yTip} ${x2},${y2}" fill="${color}"/>`);
  }

  const dots: string[] = [];
  const dotCount = 36;
  const rDot = radius * 0.72;
  for (let i = 0; i < dotCount; i++) {
    const rad = ((i * 360) / dotCount) * (Math.PI / 180);
    dots.push(
      `<circle cx="${(cx + Math.cos(rad) * rDot).toFixed(1)}" cy="${(cy + Math.sin(rad) * rDot).toFixed(1)}" r="2.8" fill="${color}"/>`
    );
  }

  return `
    <g opacity="${opacity}">
      <circle cx="${cx}" cy="${cy}" r="${(radius * 0.2).toFixed(1)}" fill="${color}"/>
      <circle cx="${cx}" cy="${cy}" r="${(radius * 0.58).toFixed(1)}" fill="none" stroke="${color}" stroke-width="2"/>
      <circle cx="${cx}" cy="${cy}" r="${(radius * 0.64).toFixed(1)}" fill="none" stroke="${color}" stroke-width="1.2" stroke-dasharray="6 5"/>
      <circle cx="${cx}" cy="${cy}" r="${(radius * 0.8).toFixed(1)}" fill="none" stroke="${color}" stroke-width="2.2"/>
      <circle cx="${cx}" cy="${cy}" r="${(radius * 0.92).toFixed(1)}" fill="none" stroke="${color}" stroke-width="1.4" stroke-dasharray="10 6"/>
      <circle cx="${cx}" cy="${cy}" r="${radius.toFixed(1)}" fill="none" stroke="${color}" stroke-width="2.6"/>
      ${rays.join('')}
      ${dots.join('')}
    </g>
  `;
}

function buildLotusWatermark(cx: number, cy: number, scale: number, color: string, opacity: number): string {
  return `
    <g transform="translate(${cx},${cy}) scale(${scale})" opacity="${opacity}" fill="none" stroke="${color}" stroke-width="1.8">
      <circle cx="0" cy="0" r="118" stroke-dasharray="6 5" stroke-width="1.2"/>
      <circle cx="0" cy="0" r="106" stroke-width="1.8"/>
      <path d="M0 -72 C-20 -36 -20 12 0 46 C20 12 20 -36 0 -72 Z" fill="${color}" fill-opacity="0.22"/>
      <path d="M0 46 C-34 30 -54 -4 -42 -42 C-20 -20 -8 8 0 46 Z" fill="${color}" fill-opacity="0.16"/>
      <path d="M0 46 C34 30 54 -4 42 -42 C20 -20 8 8 0 46 Z" fill="${color}" fill-opacity="0.16"/>
      <path d="M0 50 C-52 46 -84 22 -86 -12 C-54 -4 -26 16 0 50 Z" fill="${color}" fill-opacity="0.12"/>
      <path d="M0 50 C52 46 84 22 86 -12 C54 -4 26 16 0 50 Z" fill="${color}" fill-opacity="0.12"/>
      <line x1="-68" y1="64" x2="68" y2="64" stroke-width="1.6"/>
      <circle cx="0" cy="64" r="3.5" fill="${color}"/>
    </g>
  `;
}

function buildCornerSquare(x: number, y: number, size: number, crimson: string, gold: string, paper: string): string {
  const half = size / 2;
  const cx = x + half;
  const cy = y + half;
  return `
    <g>
      <rect x="${x}" y="${y}" width="${size}" height="${size}" fill="${paper}" stroke="${crimson}" stroke-width="2.4"/>
      <rect x="${x + 4}" y="${y + 4}" width="${size - 8}" height="${size - 8}" fill="${crimson}" fill-opacity="0.08" stroke="${gold}" stroke-width="1.4"/>
      <polygon points="${cx},${y + 8} ${x + size - 8},${cy} ${cx},${y + size - 8} ${x + 8},${cy}" fill="${gold}" fill-opacity="0.35" stroke="${crimson}" stroke-width="1.2"/>
      <circle cx="${cx}" cy="${cy}" r="4.2" fill="${crimson}"/>
      <circle cx="${cx}" cy="${cy}" r="1.8" fill="${gold}"/>
    </g>
  `;
}

/**
 * 1. Phôi Hành Chính Đỏ Vàng Chuẩn (UBND / Cơ quan nhà nước)
 * Slim offset-printed crimson & antique-gold fretwork border (~5.8% margin), crisp white outer bleed.
 */
function buildCoDienSvg(orientation: InvitationOrientation): string {
  const { W, H } = getDimensions(orientation);
  const m = 34; // clean white outer paper bleed (~7mm on A4)
  const band = 26; // slim traditional fretwork band (~5.5mm)
  const inner = m + band + 10; // inner paper area starts at ~70px (5.0% X / 7.0% Y)
  const cs = 42; // compact traditional corner square
  const cx = W / 2;
  const cy = H / 2;

  return `
<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}">
  <defs>
    <radialGradient id="paperGlow" cx="50%" cy="50%" r="70%">
      <stop offset="0%" stop-color="#FFFFFF"/>
      <stop offset="100%" stop-color="#FBF6E8"/>
    </radialGradient>
    <pattern id="fretPat" width="24" height="24" patternUnits="userSpaceOnUse">
      <rect width="24" height="24" fill="#9E1B1E"/>
      <path d="M2 2 H22 V22 H6 V8 H16 V16 H10 V12" fill="none" stroke="#E2BC63" stroke-width="1.4"/>
    </pattern>
  </defs>

  <!-- Crisp certificate paper -->
  <rect width="${W}" height="${H}" fill="#FFFDF8"/>

  <!-- Outer hairline & slim crimson-gold fretwork ring -->
  <rect x="${m - 5}" y="${m - 5}" width="${W - (m - 5) * 2}" height="${H - (m - 5) * 2}" fill="none" stroke="#9E1B1E" stroke-width="2.2"/>
  <rect x="${m}" y="${m}" width="${W - m * 2}" height="${H - m * 2}" fill="url(#fretPat)" stroke="#C69A3B" stroke-width="1.5"/>

  <!-- Clean inner paper sheet -->
  <rect x="${m + band}" y="${m + band}" width="${W - (m + band) * 2}" height="${H - (m + band) * 2}" fill="url(#paperGlow)" stroke="#C69A3B" stroke-width="1.5"/>
  <rect x="${m + band + 5}" y="${m + band + 5}" width="${W - (m + band + 5) * 2}" height="${H - (m + band + 5) * 2}" fill="none" stroke="#9E1B1E" stroke-width="1.8"/>
  <rect x="${inner}" y="${inner}" width="${W - inner * 2}" height="${H - inner * 2}" fill="none" stroke="#D5AE56" stroke-width="0.9"/>

  <!-- Compact 4-corner traditional medallions -->
  ${buildCornerSquare(m - 3, m - 3, cs, '#9E1B1E', '#C69A3B', '#FFFDF8')}
  ${buildCornerSquare(W - m + 3 - cs, m - 3, cs, '#9E1B1E', '#C69A3B', '#FFFDF8')}
  ${buildCornerSquare(m - 3, H - m + 3 - cs, cs, '#9E1B1E', '#C69A3B', '#FFFDF8')}
  ${buildCornerSquare(W - m + 3 - cs, H - m + 3 - cs, cs, '#9E1B1E', '#C69A3B', '#FFFDF8')}

  <!-- Subtle offset-printed center watermark -->
  ${buildTrongDongWatermark(cx, cy + 8, Math.min(W, H) * 0.25, '#C49A3A', 0.065)}
</svg>`;
}

/**
 * 2. Phôi Nhà Trường / Học Sinh (Vàng Đồng – Đỏ Son)
 * Real Vietnamese school diploma border: slim gold-red guilloche wave + concave inner diploma corners.
 */
function buildGiaoDucSvg(orientation: InvitationOrientation): string {
  const { W, H } = getDimensions(orientation);
  const m = 34;
  const band = 24;
  const inX = m + band + 8;
  const inY = m + band + 8;
  const r = 24; // subtle concave corner arc
  const cx = W / 2;
  const cy = H / 2;

  const innerNotchedPath = `
    M ${inX + r} ${inY}
    L ${W - inX - r} ${inY}
    A ${r} ${r} 0 0 0 ${W - inX} ${inY + r}
    L ${W - inX} ${H - inY - r}
    A ${r} ${r} 0 0 0 ${W - inX - r} ${H - inY}
    L ${inX + r} ${H - inY}
    A ${r} ${r} 0 0 0 ${inX} ${H - inY - r}
    L ${inX} ${inY + r}
    A ${r} ${r} 0 0 0 ${inX + r} ${inY}
    Z
  `;

  return `
<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}">
  <defs>
    <radialGradient id="eduPaper" cx="50%" cy="50%" r="72%">
      <stop offset="0%" stop-color="#FFFFFF"/>
      <stop offset="100%" stop-color="#FBF7EB"/>
    </radialGradient>
    <pattern id="guillocheEdu" width="28" height="28" patternUnits="userSpaceOnUse">
      <rect width="28" height="28" fill="#F8EED3"/>
      <path d="M0 14 Q7 2 14 14 T28 14" fill="none" stroke="#B68224" stroke-width="1.3"/>
      <path d="M0 14 Q7 26 14 14 T28 14" fill="none" stroke="#B52326" stroke-width="1"/>
      <path d="M14 0 Q2 7 14 14 T14 28" fill="none" stroke="#B68224" stroke-width="1.1"/>
      <path d="M14 0 Q26 7 14 14 T14 28" fill="none" stroke="#B52326" stroke-width="0.9"/>
      <circle cx="14" cy="14" r="2" fill="#B52326"/>
    </pattern>
  </defs>

  <rect width="${W}" height="${H}" fill="#FFFDF9"/>

  <!-- Outer crisp gold & crimson border -->
  <rect x="${m - 4}" y="${m - 4}" width="${W - (m - 4) * 2}" height="${H - (m - 4) * 2}" fill="none" stroke="#B68224" stroke-width="2.6"/>
  <rect x="${m}" y="${m}" width="${W - m * 2}" height="${H - m * 2}" fill="url(#guillocheEdu)" stroke="#B52326" stroke-width="1.4"/>

  <!-- Inner clean paper & classic concave diploma frame -->
  <rect x="${m + band}" y="${m + band}" width="${W - (m + band) * 2}" height="${H - (m + band) * 2}" fill="url(#eduPaper)" stroke="#B68224" stroke-width="1.8"/>
  <path d="${innerNotchedPath}" fill="none" stroke="#B52326" stroke-width="1.4"/>

  <!-- Small neat gold corner stars in the concave brackets -->
  <circle cx="${inX + 8}" cy="${inY + 8}" r="4.5" fill="#B68224"/>
  <circle cx="${W - inX - 8}" cy="${inY + 8}" r="4.5" fill="#B68224"/>
  <circle cx="${inX + 8}" cy="${H - inY - 8}" r="4.5" fill="#B68224"/>
  <circle cx="${W - inX - 8}" cy="${H - inY - 8}" r="4.5" fill="#B68224"/>

  <!-- Delicate lotus academic watermark -->
  ${buildLotusWatermark(cx, cy + 12, Math.min(W, H) / 480, '#C49635', 0.075)}
</svg>`;
}

/**
 * 3. Phôi Doanh Nghiệp Tối Giản (Xanh Navy – Vàng Kim)
 * Sleek modern corporate award: crisp white paper, double navy/gold hairline frame, slim architectural corner accents.
 */
function buildDoanhNghiepSvg(orientation: InvitationOrientation): string {
  const { W, H } = getDimensions(orientation);
  const m = 38;
  const cx = W / 2;
  const cy = H / 2;
  const accentLen = 108;

  return `
<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}">
  <rect width="${W}" height="${H}" fill="#FFFFFF"/>

  <!-- Sleek double hairline corporate border -->
  <rect x="${m}" y="${m}" width="${W - m * 2}" height="${H - m * 2}" fill="none" stroke="#153059" stroke-width="3"/>
  <rect x="${m + 8}" y="${m + 8}" width="${W - (m + 8) * 2}" height="${H - (m + 8) * 2}" fill="none" stroke="#C19A44" stroke-width="1.4"/>
  <rect x="${m + 14}" y="${m + 14}" width="${W - (m + 14) * 2}" height="${H - (m + 14) * 2}" fill="none" stroke="#153059" stroke-width="0.8" stroke-opacity="0.45"/>

  <!-- Slim architectural navy & gold corner L-brackets (top-left & bottom-right) -->
  <path d="M ${m - 1} ${m + accentLen} L ${m - 1} ${m - 1} L ${m + accentLen} ${m - 1} L ${m + accentLen - 12} ${m + 11} L ${m + 11} ${m + 11} L ${m + 11} ${m + accentLen - 12} Z" fill="#153059"/>
  <path d="M ${m + 15} ${m + accentLen - 28} L ${m + 15} ${m + 15} L ${m + accentLen - 28} ${m + 15}" fill="none" stroke="#C19A44" stroke-width="2.5"/>

  <path d="M ${W - m + 1} ${H - m - accentLen} L ${W - m + 1} ${H - m + 1} L ${W - m - accentLen} ${H - m + 1} L ${W - m - accentLen + 12} ${H - m - 11} L ${W - m - 11} ${H - m - 11} L ${W - m - 11} ${H - m - accentLen + 12} Z" fill="#153059"/>
  <path d="M ${W - m - 15} ${H - m - accentLen + 28} L ${W - m - 15} ${H - m - 15} L ${W - m - accentLen + 28} ${H - m - 15}" fill="none" stroke="#C19A44" stroke-width="2.5"/>

  <!-- Subtle corner L-ticks on top-right & bottom-left -->
  <path d="M ${W - m - 48} ${m + 14} L ${W - m - 14} ${m + 14} L ${W - m - 14} ${m + 48}" fill="none" stroke="#C19A44" stroke-width="2.2"/>
  <path d="M ${m + 48} ${H - m - 14} L ${m + 14} ${H - m - 14} L ${m + 14} ${H - m - 48}" fill="none" stroke="#C19A44" stroke-width="2.2"/>

  <!-- Top & bottom center gold diamond pin -->
  <polygon points="${cx},${m + 1} ${cx + 7},${m + 8} ${cx},${m + 15} ${cx - 7},${m + 8}" fill="#C19A44"/>
  <polygon points="${cx},${H - m - 15} ${cx + 7},${H - m - 8} ${cx},${H - m - 1} ${cx - 7},${H - m - 8}" fill="#C19A44"/>

  <!-- Very subtle geometric crest watermark -->
  <g opacity="0.04" stroke="#153059" fill="none">
    <circle cx="${cx}" cy="${cy}" r="${Math.min(W, H) * 0.22}" stroke-width="2"/>
    <circle cx="${cx}" cy="${cy}" r="${Math.min(W, H) * 0.19}" stroke-width="1" stroke-dasharray="6 4"/>
  </g>
</svg>`;
}

/**
 * 4. Phôi Chứng Nhận Đào Tạo (Xanh Ngọc Lục – Vàng Cổ Điển)
 * Academic certificate style: crisp off-white paper, slim fine-line forest emerald & gold security lattice border.
 */
function buildHocThuatSvg(orientation: InvitationOrientation): string {
  const { W, H } = getDimensions(orientation);
  const m = 34;
  const band = 22;
  const cs = 36;
  const cx = W / 2;
  const cy = H / 2;

  return `
<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}">
  <defs>
    <pattern id="acadLattice" width="16" height="16" patternUnits="userSpaceOnUse">
      <rect width="16" height="16" fill="#164A37"/>
      <path d="M0 8 L8 0 L16 8 L8 16 Z" fill="none" stroke="#D2AE5C" stroke-width="1.05"/>
      <circle cx="8" cy="8" r="1.4" fill="#E6C97D"/>
    </pattern>
  </defs>

  <rect width="${W}" height="${H}" fill="#FCFDFB"/>

  <!-- Outer emerald & gold guilloche lattice ring -->
  <rect x="${m - 4}" y="${m - 4}" width="${W - (m - 4) * 2}" height="${H - (m - 4) * 2}" fill="none" stroke="#164A37" stroke-width="2.2"/>
  <rect x="${m}" y="${m}" width="${W - m * 2}" height="${H - m * 2}" fill="url(#acadLattice)" stroke="#B58E3E" stroke-width="1.4"/>

  <!-- Inner clean paper & fine double rule -->
  <rect x="${m + band}" y="${m + band}" width="${W - (m + band) * 2}" height="${H - (m + band) * 2}" fill="#FCFDFB" stroke="#B58E3E" stroke-width="1.5"/>
  <rect x="${m + band + 6}" y="${m + band + 6}" width="${W - (m + band + 6) * 2}" height="${H - (m + band + 6) * 2}" fill="none" stroke="#164A37" stroke-width="1.4"/>
  <rect x="${m + band + 11}" y="${m + band + 11}" width="${W - (m + band + 11) * 2}" height="${H - (m + band + 11) * 2}" fill="none" stroke="#B58E3E" stroke-width="0.8"/>

  <!-- Compact 4-corner academic emerald-gold squares -->
  ${buildCornerSquare(m - 2, m - 2, cs, '#164A37', '#C8A24A', '#FCFDFB')}
  ${buildCornerSquare(W - m + 2 - cs, m - 2, cs, '#164A37', '#C8A24A', '#FCFDFB')}
  ${buildCornerSquare(m - 2, H - m + 2 - cs, cs, '#164A37', '#C8A24A', '#FCFDFB')}
  ${buildCornerSquare(W - m + 2 - cs, H - m + 2 - cs, cs, '#164A37', '#C8A24A', '#FCFDFB')}

  <!-- Subtle academic seal watermark -->
  <g opacity="0.055" stroke="#164A37" fill="none">
    <circle cx="${cx}" cy="${cy + 10}" r="${Math.min(W, H) * 0.23}" stroke-width="2"/>
    <circle cx="${cx}" cy="${cy + 10}" r="${Math.min(W, H) * 0.2}" stroke-width="1.2" stroke-dasharray="5 4"/>
    <circle cx="${cx}" cy="${cy + 10}" r="${Math.min(W, H) * 0.14}" stroke-width="1.2"/>
  </g>
</svg>`;
}

/**
 * 5. Phôi Đoàn Thể Trống Đồng (Đỏ Đô – Vàng Đồng)
 * Slim Đông Sơn geometric border + clean crisp Trống đồng sun watermark in center.
 */
function buildTrongDongSvg(orientation: InvitationOrientation): string {
  const { W, H } = getDimensions(orientation);
  const m = 34;
  const band = 22;
  const cs = 38;
  const cx = W / 2;
  const cy = H / 2;

  return `
<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}">
  <defs>
    <pattern id="dongSonBand" width="22" height="22" patternUnits="userSpaceOnUse">
      <rect width="22" height="22" fill="#8B1A1E"/>
      <circle cx="11" cy="11" r="6.5" fill="none" stroke="#E0B658" stroke-width="1.2"/>
      <circle cx="11" cy="11" r="2" fill="#E0B658"/>
      <path d="M0 0 L4 4 M22 0 L18 4 M0 22 L4 18 M22 22 L18 18" stroke="#E0B658" stroke-width="1"/>
    </pattern>
  </defs>

  <rect width="${W}" height="${H}" fill="#FDF9EE"/>

  <!-- Slim Đông Sơn double border -->
  <rect x="${m - 4}" y="${m - 4}" width="${W - (m - 4) * 2}" height="${H - (m - 4) * 2}" fill="none" stroke="#8B1A1E" stroke-width="2.4"/>
  <rect x="${m}" y="${m}" width="${W - m * 2}" height="${H - m * 2}" fill="url(#dongSonBand)" stroke="#C29234" stroke-width="1.4"/>

  <!-- Inner parchment paper & double rule -->
  <rect x="${m + band}" y="${m + band}" width="${W - (m + band) * 2}" height="${H - (m + band) * 2}" fill="#FDF9EE" stroke="#C29234" stroke-width="1.5"/>
  <rect x="${m + band + 6}" y="${m + band + 6}" width="${W - (m + band + 6) * 2}" height="${H - (m + band + 6) * 2}" fill="none" stroke="#8B1A1E" stroke-width="1.5" stroke-dasharray="10 4"/>
  <rect x="${m + band + 11}" y="${m + band + 11}" width="${W - (m + band + 11) * 2}" height="${H - (m + band + 11) * 2}" fill="none" stroke="#C29234" stroke-width="0.9"/>

  <!-- Compact 4-corner bronze medallions -->
  ${buildCornerSquare(m - 2, m - 2, cs, '#8B1A1E', '#C29234', '#FDF9EE')}
  ${buildCornerSquare(W - m + 2 - cs, m - 2, cs, '#8B1A1E', '#C29234', '#FDF9EE')}
  ${buildCornerSquare(m - 2, H - m + 2 - cs, cs, '#8B1A1E', '#C29234', '#FDF9EE')}
  ${buildCornerSquare(W - m + 2 - cs, H - m + 2 - cs, cs, '#8B1A1E', '#C29234', '#FDF9EE')}

  <!-- Crisp Trống đồng Lạc Việt watermark -->
  ${buildTrongDongWatermark(cx, cy + 10, Math.min(W, H) * 0.27, '#B88425', 0.08)}
</svg>`;
}

export function buildCertificateVectorSvg(
  presetId: CertificateVectorPresetId,
  orientation: InvitationOrientation
): string {
  switch (presetId) {
    case 'cert-bg-co-dien':
      return buildCoDienSvg(orientation);
    case 'cert-bg-giao-duc':
      return buildGiaoDucSvg(orientation);
    case 'cert-bg-doanh-nghiep':
      return buildDoanhNghiepSvg(orientation);
    case 'cert-bg-hoc-thuat':
      return buildHocThuatSvg(orientation);
    case 'cert-bg-trong-dong':
      return buildTrongDongSvg(orientation);
  }
}

export function getCertificateVectorAssetMap(
  orientation: InvitationOrientation
): Record<CertificateVectorPresetId, string> {
  return {
    'cert-bg-co-dien': toSvgDataUri(buildCoDienSvg(orientation)),
    'cert-bg-giao-duc': toSvgDataUri(buildGiaoDucSvg(orientation)),
    'cert-bg-doanh-nghiep': toSvgDataUri(buildDoanhNghiepSvg(orientation)),
    'cert-bg-hoc-thuat': toSvgDataUri(buildHocThuatSvg(orientation)),
    'cert-bg-trong-dong': toSvgDataUri(buildTrongDongSvg(orientation)),
  };
}
