import type { ScanFilterMode } from '../../types/office';

function loadImage(dataUrl: string): Promise<HTMLImageElement> {
  return new Promise((resolve, reject) => {
    const img = new Image();
    img.onload = () => resolve(img);
    img.onerror = () => reject(new Error('Không thể đọc hình ảnh tài liệu.'));
    img.src = dataUrl;
  });
}

/**
 * Applies document enhancement filters and 90-degree increments rotation to a scanned image.
 */
export async function processScannedDocumentImage(
  sourceDataUrl: string,
  filter: ScanFilterMode,
  rotationDeg: number
): Promise<{ dataUrl: string; width: number; height: number }> {
  const img = await loadImage(sourceDataUrl);
  const normalizedRot = ((rotationDeg % 360) + 360) % 360;
  const swap = normalizedRot === 90 || normalizedRot === 270;

  const maxSide = 1800;
  const scale = Math.min(1, maxSide / Math.max(img.naturalWidth, img.naturalHeight));
  const srcW = Math.max(1, Math.round(img.naturalWidth * scale));
  const srcH = Math.max(1, Math.round(img.naturalHeight * scale));

  const outW = swap ? srcH : srcW;
  const outH = swap ? srcW : srcH;

  const canvas = document.createElement('canvas');
  canvas.width = outW;
  canvas.height = outH;
  const ctx = canvas.getContext('2d', { willReadFrequently: true });
  if (!ctx) throw new Error('Không thể xử lý ảnh scan trên trình duyệt.');

  ctx.fillStyle = '#FFFFFF';
  ctx.fillRect(0, 0, outW, outH);

  ctx.save();
  ctx.translate(outW / 2, outH / 2);
  ctx.rotate((normalizedRot * Math.PI) / 180);
  ctx.drawImage(img, -srcW / 2, -srcH / 2, srcW, srcH);
  ctx.restore();

  if (filter !== 'original') {
    const imageData = ctx.getImageData(0, 0, outW, outH);
    const d = imageData.data;

    for (let i = 0; i < d.length; i += 4) {
      const r = d[i];
      const g = d[i + 1];
      const b = d[i + 2];
      const lum = 0.299 * r + 0.587 * g + 0.114 * b;

      if (filter === 'grayscale') {
        const v = Math.min(255, Math.max(0, Math.round((lum - 128) * 1.15 + 134)));
        d[i] = v;
        d[i + 1] = v;
        d[i + 2] = v;
      } else if (filter === 'bw') {
        // High-contrast crisp document binarization
        const v = lum > 162 ? 255 : lum < 110 ? 20 : Math.round(((lum - 110) / 52) * 235 + 20);
        d[i] = v;
        d[i + 1] = v;
        d[i + 2] = v;
      } else if (filter === 'document') {
        // Auto-white paper background boost while keeping colored stamps/signatures vivid
        const contrast = 1.28;
        const lift = 18;
        const nr = Math.min(255, Math.max(0, Math.round((r - 128) * contrast + 128 + lift)));
        const ng = Math.min(255, Math.max(0, Math.round((g - 128) * contrast + 128 + lift)));
        const nb = Math.min(255, Math.max(0, Math.round((b - 128) * contrast + 128 + lift)));
        d[i] = nr;
        d[i + 1] = ng;
        d[i + 2] = nb;
      }
    }

    ctx.putImageData(imageData, 0, 0);
  }

  return {
    dataUrl: canvas.toDataURL('image/jpeg', 0.9),
    width: outW,
    height: outH,
  };
}

/**
 * Prepares a crisp, upscaled, high-contrast grayscale image optimized specifically for
 * Vietnamese diacritic OCR (Tesseract LSTM works best around 30-36px character height).
 */
export async function prepareImageForOcr(
  sourceDataUrl: string
): Promise<{ dataUrl: string; width: number; height: number }> {
  const img = await loadImage(sourceDataUrl);
  const targetHeight = Math.min(2600, Math.max(img.naturalHeight, 2100));
  const scale = Math.min(2.4, Math.max(1, targetHeight / Math.max(1, img.naturalHeight)));
  const outW = Math.max(1, Math.round(img.naturalWidth * scale));
  const outH = Math.max(1, Math.round(img.naturalHeight * scale));

  const canvas = document.createElement('canvas');
  canvas.width = outW;
  canvas.height = outH;
  const ctx = canvas.getContext('2d', { willReadFrequently: true });
  if (!ctx) return { dataUrl: sourceDataUrl, width: img.naturalWidth, height: img.naturalHeight };

  ctx.imageSmoothingEnabled = true;
  ctx.imageSmoothingQuality = 'high';
  ctx.fillStyle = '#FFFFFF';
  ctx.fillRect(0, 0, outW, outH);
  ctx.drawImage(img, 0, 0, outW, outH);

  const imageData = ctx.getImageData(0, 0, outW, outH);
  const d = imageData.data;
  const gray = new Uint8Array(outW * outH);

  for (let p = 0, i = 0; i < d.length; p++, i += 4) {
    const lum = 0.299 * d[i] + 0.587 * d[i + 1] + 0.114 * d[i + 2];
    // Clean white background lift + crisp dark ink while keeping anti-aliased edges for diacritics
    let v = Math.round((lum - 140) * 1.45 + 155);
    if (v > 228) v = 255;
    else if (v < 24) v = 0;
    else v = Math.min(255, Math.max(0, v));
    gray[p] = v;
  }

  // Suppress long continuous horizontal & vertical ruled table/frame lines
  // (Prevents Tesseract from treating bordered tables as non-text graphics)
  const DARK_THRESHOLD = 195;
  const minHorizRun = Math.round(outW * 0.22);
  const minVertRun = Math.round(outH * 0.14);
  const lineMask = new Uint8Array(outW * outH);

  // Horizontal long runs
  for (let y = 0; y < outH; y++) {
    const rowOffset = y * outW;
    let runStart = -1;
    for (let x = 0; x <= outW; x++) {
      const isDark = x < outW && gray[rowOffset + x] < DARK_THRESHOLD;
      if (isDark && runStart === -1) {
        runStart = x;
      } else if (!isDark && runStart !== -1) {
        if (x - runStart >= minHorizRun) {
          for (let rx = runStart; rx < x; rx++) {
            lineMask[rowOffset + rx] = 1;
            if (y > 0) lineMask[(y - 1) * outW + rx] = 1;
            if (y + 1 < outH) lineMask[(y + 1) * outW + rx] = 1;
          }
        }
        runStart = -1;
      }
    }
  }

  // Vertical long runs
  for (let x = 0; x < outW; x++) {
    let runStart = -1;
    for (let y = 0; y <= outH; y++) {
      const isDark = y < outH && gray[y * outW + x] < DARK_THRESHOLD;
      if (isDark && runStart === -1) {
        runStart = y;
      } else if (!isDark && runStart !== -1) {
        if (y - runStart >= minVertRun) {
          for (let ry = runStart; ry < y; ry++) {
            lineMask[ry * outW + x] = 1;
            if (x > 0) lineMask[ry * outW + (x - 1)] = 1;
            if (x + 1 < outW) lineMask[ry * outW + (x + 1)] = 1;
          }
        }
        runStart = -1;
      }
    }
  }

  for (let p = 0, i = 0; i < d.length; p++, i += 4) {
    const v = lineMask[p] ? 255 : gray[p];
    d[i] = v;
    d[i + 1] = v;
    d[i + 2] = v;
  }
  ctx.putImageData(imageData, 0, 0);

  return {
    dataUrl: canvas.toDataURL('image/png'),
    width: outW,
    height: outH,
  };
}

/**
 * Generates a realistic sample photographed paper document (slightly warm paper lighting)
 * so users on desktop without a webcam can immediately test Scan filters, rotation, and PDF merging.
 */
export function createSampleScanPageDataUrl(pageNumber = 1): string {
  const canvas = document.createElement('canvas');
  canvas.width = 900;
  canvas.height = 1272;
  const ctx = canvas.getContext('2d');
  if (!ctx) return '';

  // Slightly warm off-white paper tint so filters show visible improvement
  const grad = ctx.createLinearGradient(0, 0, 900, 1272);
  grad.addColorStop(0, '#F5F1E6');
  grad.addColorStop(1, '#E8E2D4');
  ctx.fillStyle = grad;
  ctx.fillRect(0, 0, 900, 1272);

  ctx.strokeStyle = '#C9C2B3';
  ctx.lineWidth = 3;
  ctx.strokeRect(48, 48, 804, 1176);

  if (pageNumber % 2 === 0) {
    ctx.fillStyle = '#1E293B';
    ctx.font = '700 26px "Be Vietnam Pro", Arial, sans-serif';
    ctx.textAlign = 'center';
    ctx.fillText(`BẢNG KÊ CHỨNG TỪ BÀN GIAO (TRANG ${pageNumber})`, 450, 130);

    ctx.fillStyle = '#475569';
    ctx.font = '500 18px "Be Vietnam Pro", Arial, sans-serif';
    ctx.fillText('Kèm theo Biên bản số: BB-2026/THNS52 · Ngày 22/11/2026', 450, 170);

    // Draw bordered Vietnamese table for realistic Table OCR extraction
    const tableX = 82;
    const tableY = 230;
    const colWidths = [70, 340, 130, 196];
    const tableW = colWidths.reduce((a, b) => a + b, 0);
    const rowH = 56;
    const headers = ['STT', 'Loại chứng từ / Hồ sơ', 'Số lượng', 'Ghi chú'];
    const rows = [
      ['01', 'Hóa đơn GTGT đầu vào T11', '25 tờ', 'Bản gốc có dấu'],
      ['02', 'Phiếu thu - Phiếu chi tuần 3', '14 bộ', 'Đã ký duyệt'],
      ['03', 'Hợp đồng VPP năm 2026', '02 bản', 'Lưu hành chính'],
      ['04', 'Bảng chấm công & công tác phí', '04 trang', 'Chờ hạch toán'],
      ['05', 'Tổng cộng hồ sơ bàn giao', '45 tài liệu', 'Đầy đủ nguyên vẹn'],
    ];

    // Header row
    ctx.fillStyle = '#E2E8F0';
    ctx.fillRect(tableX, tableY, tableW, rowH);
    ctx.strokeStyle = '#334155';
    ctx.lineWidth = 1.5;
    ctx.strokeRect(tableX, tableY, tableW, rowH);

    ctx.fillStyle = '#0F172A';
    ctx.font = '700 18px "Be Vietnam Pro", Arial, sans-serif';
    ctx.textAlign = 'left';
    let cx = tableX;
    headers.forEach((h, idx) => {
      if (idx > 0) {
        ctx.beginPath();
        ctx.moveTo(cx, tableY);
        ctx.lineTo(cx, tableY + rowH * (rows.length + 1));
        ctx.stroke();
      }
      ctx.fillText(h, cx + 14, tableY + 36);
      cx += colWidths[idx];
    });

    rows.forEach((row, rIdx) => {
      const ry = tableY + rowH * (rIdx + 1);
      ctx.strokeRect(tableX, ry, tableW, rowH);
      ctx.font =
        rIdx === rows.length - 1
          ? '700 17px "Be Vietnam Pro", Arial, sans-serif'
          : '400 17px "Be Vietnam Pro", Arial, sans-serif';
      let rx = tableX;
      row.forEach((cell, cIdx) => {
        ctx.fillText(cell, rx + 14, ry + 35);
        rx += colWidths[cIdx];
      });
    });

    ctx.fillStyle = '#1E293B';
    ctx.font = '400 19px "Be Vietnam Pro", Arial, sans-serif';
    ctx.fillText('Người lập bảng: Nguyễn Minh Quân', 96, 650);
    ctx.fillText('Người kiểm tra: Trần Thị Thu Hà', 96, 692);
    ctx.fillText('Xác nhận đã đối chiếu đầy đủ số liệu và chữ ký hợp lệ.', 96, 750);

    return canvas.toDataURL('image/jpeg', 0.92);
  }

  ctx.fillStyle = '#1E293B';
  ctx.font = '700 28px "Be Vietnam Pro", Arial, sans-serif';
  ctx.textAlign = 'center';
  ctx.fillText(`BIÊN BẢN BÀN GIAO HỒ SƠ (TRANG ${pageNumber})`, 450, 140);

  ctx.fillStyle = '#475569';
  ctx.font = '500 18px "Be Vietnam Pro", Arial, sans-serif';
  ctx.fillText('Số: BB-2026/THNS52  ·  Ngày 22 tháng 11 năm 2026', 450, 180);

  ctx.textAlign = 'left';
  ctx.fillStyle = '#1E293B';
  ctx.font = '400 20px "Be Vietnam Pro", Arial, sans-serif';
  const lines = [
    'Bên giao: Phòng Hành chính - Quản trị THNS52',
    'Bên nhận: Phòng Kế toán Tài chính',
    '',
    'Danh mục tài liệu bàn giao đợt 2 tháng 11/2026:',
    '1. Tập hóa đơn đầu vào số 000120 - 000145 (25 tờ)',
    '2. Phiếu thu, phiếu chi tuần 3 tháng 11 (14 bộ chứng từ)',
    '3. Hợp đồng cung cấp dịch vụ văn phòng phẩm năm 2026 (02 bản gốc)',
    '4. Bảng chấm công và đề xuất thanh toán công tác phí (04 trang)',
    '',
    'Tình trạng hồ sơ: Đầy đủ chữ ký xác nhận, không rách nát.',
    'Biên bản được lập thành 02 bản và quét lưu trữ điện tử PDF.',
  ];

  let y = 260;
  for (const line of lines) {
    ctx.fillText(line, 96, y);
    y += 42;
  }

  // Red office stamp simulation
  ctx.save();
  ctx.strokeStyle = 'rgba(204, 34, 41, 0.78)';
  ctx.lineWidth = 4;
  ctx.beginPath();
  ctx.arc(650, 960, 74, 0, Math.PI * 2);
  ctx.stroke();
  ctx.beginPath();
  ctx.arc(650, 960, 62, 0, Math.PI * 2);
  ctx.lineWidth = 1.5;
  ctx.stroke();
  ctx.fillStyle = 'rgba(204, 34, 41, 0.85)';
  ctx.textAlign = 'center';
  ctx.font = '700 16px "Be Vietnam Pro", Arial, sans-serif';
  ctx.fillText('ĐÃ KIỂM DUYỆT', 650, 954);
  ctx.font = '600 14px "Be Vietnam Pro", Arial, sans-serif';
  ctx.fillText('OFFICE THNS52', 650, 976);
  ctx.restore();

  return canvas.toDataURL('image/jpeg', 0.92);
}
