import JSZip from 'jszip';

export interface DecodedOfficeImage {
  bytes: Uint8Array;
  mime: 'image/png' | 'image/jpeg';
  ext: 'png' | 'jpeg';
  base64: string;
}

export interface SpreadsheetImageItem {
  id: string;
  name: string;
  /** Normalized data:image/png;base64,... or data:image/jpeg;base64,... */
  dataUrl: string;
  /** 0-based Excel row index */
  anchorRow: number;
  /** 0-based Excel column index */
  anchorCol: number;
  /** Display width in CSS pixels (1 px = 9525 EMU in OOXML) */
  widthPx: number;
  /** Display height in CSS pixels */
  heightPx: number;
}

export interface UploadedImageResult {
  name: string;
  dataUrl: string;
  width: number;
  height: number;
}

const EMU_PER_PX = 9525;

function base64ToBytes(b64: string): Uint8Array {
  const clean = b64.replace(/\s+/g, '');
  if (typeof Buffer !== 'undefined') {
    return new Uint8Array(Buffer.from(clean, 'base64'));
  }
  const binary = atob(clean);
  const out = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    out[i] = binary.charCodeAt(i);
  }
  return out;
}

function bytesToBase64(bytes: Uint8Array): string {
  if (typeof Buffer !== 'undefined') {
    return Buffer.from(bytes).toString('base64');
  }
  let binary = '';
  const chunk = 0x8000;
  for (let i = 0; i < bytes.length; i += chunk) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunk));
  }
  return btoa(binary);
}

function escapeXmlAttr(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/"/g, '&quot;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

/**
 * Decodes a data:image/png or data:image/jpeg base64 URL into raw bytes.
 */
export function decodeImageDataUrl(dataUrl: string): DecodedOfficeImage | null {
  const match = dataUrl.match(/^data:image\/(png|jpe?g);base64,(.+)$/i);
  if (!match) return null;
  const sub = match[1].toLowerCase();
  const base64 = match[2].replace(/\s+/g, '');
  if (!base64) return null;
  const isJpeg = sub === 'jpg' || sub === 'jpeg';
  return {
    bytes: base64ToBytes(base64),
    mime: isJpeg ? 'image/jpeg' : 'image/png',
    ext: isJpeg ? 'jpeg' : 'png',
    base64,
  };
}

/**
 * Fits a natural image size inside maxW × maxH while strictly preserving aspect ratio.
 */
export function computeFittedImageBox(
  naturalWidth: number,
  naturalHeight: number,
  maxWidth: number,
  maxHeight: number
): { width: number; height: number } {
  const nw = Math.max(1, Number.isFinite(naturalWidth) ? naturalWidth : 1);
  const nh = Math.max(1, Number.isFinite(naturalHeight) ? naturalHeight : 1);
  const scale = Math.min(maxWidth / nw, maxHeight / nh, 1);
  return {
    width: Math.max(1, Math.round(nw * scale)),
    height: Math.max(1, Math.round(nh * scale)),
  };
}

/**
 * Resizes an image box to a target width while keeping its aspect ratio intact.
 */
export function computeAspectHeight(
  targetWidth: number,
  currentWidth: number,
  currentHeight: number
): number {
  const safeW = Math.max(1, currentWidth);
  const safeH = Math.max(1, currentHeight);
  return Math.max(16, Math.round((targetWidth * safeH) / safeW));
}

/**
 * Normalizes any browser-supported uploaded image file (PNG, JPG, WebP, GIF, BMP, SVG)
 * into a crisp PNG (preserving transparency) or JPEG base64 Data URL capped at maxDimension.
 */
export async function readUploadedImageFile(
  file: File,
  maxDimension = 1800
): Promise<UploadedImageResult> {
  if (!file.type.startsWith('image/') && !/\.(png|jpe?g|webp|gif|bmp|svg)$/i.test(file.name)) {
    throw new Error('Vui lòng chọn tệp ảnh hợp lệ (PNG, JPG, WebP, GIF).');
  }

  const rawDataUrl = await new Promise<string>((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(String(reader.result ?? ''));
    reader.onerror = () => reject(new Error('Không thể đọc tệp ảnh đã chọn.'));
    reader.readAsDataURL(file);
  });

  if (typeof document === 'undefined' || typeof Image === 'undefined') {
    return {
      name: file.name,
      dataUrl: rawDataUrl,
      width: 400,
      height: 300,
    };
  }

  const img = await new Promise<HTMLImageElement>((resolve, reject) => {
    const el = new Image();
    el.onload = () => resolve(el);
    el.onerror = () => reject(new Error('Trình duyệt không thể giải mã tệp ảnh này.'));
    el.src = rawDataUrl;
  });

  const naturalW = Math.max(1, img.naturalWidth || img.width || 400);
  const naturalH = Math.max(1, img.naturalHeight || img.height || 300);
  const fitted = computeFittedImageBox(naturalW, naturalH, maxDimension, maxDimension);

  const isAlreadyCleanJpeg =
    (file.type === 'image/jpeg' || file.type === 'image/jpg') &&
    fitted.width === naturalW &&
    fitted.height === naturalH &&
    /^data:image\/jpe?g;base64,/i.test(rawDataUrl);

  const isAlreadyCleanPng =
    file.type === 'image/png' &&
    fitted.width === naturalW &&
    fitted.height === naturalH &&
    /^data:image\/png;base64,/i.test(rawDataUrl);

  if (isAlreadyCleanJpeg || isAlreadyCleanPng) {
    return {
      name: file.name,
      dataUrl: rawDataUrl,
      width: naturalW,
      height: naturalH,
    };
  }

  const canvas = document.createElement('canvas');
  canvas.width = fitted.width;
  canvas.height = fitted.height;
  const ctx = canvas.getContext('2d');
  if (!ctx) {
    return {
      name: file.name,
      dataUrl: rawDataUrl,
      width: fitted.width,
      height: fitted.height,
    };
  }

  const keepJpeg = file.type === 'image/jpeg' || file.type === 'image/jpg';
  if (keepJpeg) {
    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(0, 0, fitted.width, fitted.height);
  }
  ctx.drawImage(img, 0, 0, fitted.width, fitted.height);

  const outDataUrl = keepJpeg
    ? canvas.toDataURL('image/jpeg', 0.92)
    : canvas.toDataURL('image/png');

  return {
    name: file.name,
    dataUrl: outDataUrl,
    width: fitted.width,
    height: fitted.height,
  };
}

/**
 * Post-processes an XLSX workbook ZIP generated by SheetJS CE to inject standard OOXML DrawingML
 * embedded images (`xl/media/imageN.*`, `xl/drawings/drawingM.xml`, `_rels`, worksheet `<drawing/>`,
 * and `[Content_Types].xml`). Opens cleanly in Microsoft Excel, LibreOffice Calc, and Google Sheets.
 */
export async function injectImagesIntoXlsxBytes(
  xlsxBytes: Uint8Array,
  sheetsWithImages: Array<{ images?: SpreadsheetImageItem[] }>
): Promise<Uint8Array> {
  const hasAnyImages = sheetsWithImages.some(
    (s) => Array.isArray(s.images) && s.images.length > 0
  );
  if (!hasAnyImages) {
    return xlsxBytes;
  }

  const zip = await JSZip.loadAsync(xlsxBytes);
  const contentTypesFile = zip.file('[Content_Types].xml');
  if (!contentTypesFile) {
    return xlsxBytes;
  }

  let contentTypesXml = await contentTypesFile.async('string');
  let globalImageIndex = 1;
  let globalDrawingIndex = 1;
  const usedExtensions = new Set<'png' | 'jpeg'>();
  const drawingOverrides: string[] = [];

  for (let sheetIdx = 0; sheetIdx < sheetsWithImages.length; sheetIdx++) {
    const images = (sheetsWithImages[sheetIdx].images ?? []).filter(
      (img) => decodeImageDataUrl(img.dataUrl) !== null
    );
    if (images.length === 0) continue;

    const sheetNum = sheetIdx + 1;
    const sheetPath = `xl/worksheets/sheet${sheetNum}.xml`;
    const sheetFile = zip.file(sheetPath);
    if (!sheetFile) continue;

    const drawingNum = globalDrawingIndex++;
    const drawingRelId = `rIdDrawing${drawingNum}`;
    const drawingFileName = `drawing${drawingNum}.xml`;
    const drawingPath = `xl/drawings/${drawingFileName}`;
    const drawingRelsPath = `xl/drawings/_rels/${drawingFileName}.rels`;
    const sheetRelsPath = `xl/worksheets/_rels/sheet${sheetNum}.xml.rels`;

    const drawingRelsEntries: string[] = [];
    const anchorXmlEntries: string[] = [];

    images.forEach((img, localIdx) => {
      const decoded = decodeImageDataUrl(img.dataUrl);
      if (!decoded) return;

      const mediaNum = globalImageIndex++;
      const mediaFileName = `image${mediaNum}.${decoded.ext}`;
      zip.file(`xl/media/${mediaFileName}`, decoded.bytes);
      usedExtensions.add(decoded.ext);

      const relId = `rId${localIdx + 1}`;
      drawingRelsEntries.push(
        `<Relationship Id="${relId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${mediaFileName}"/>`
      );

      const col = Math.max(0, Math.round(img.anchorCol));
      const row = Math.max(0, Math.round(img.anchorRow));
      const cx = Math.max(EMU_PER_PX * 24, Math.round(img.widthPx * EMU_PER_PX));
      const cy = Math.max(EMU_PER_PX * 24, Math.round(img.heightPx * EMU_PER_PX));
      const picId = localIdx + 2;
      const safeName = escapeXmlAttr(img.name || `Picture ${localIdx + 1}`);

      anchorXmlEntries.push(
        `<xdr:oneCellAnchor>` +
          `<xdr:from><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>` +
          `<xdr:ext cx="${cx}" cy="${cy}"/>` +
          `<xdr:pic>` +
            `<xdr:nvPicPr>` +
              `<xdr:cNvPr id="${picId}" name="${safeName}"/>` +
              `<xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr>` +
            `</xdr:nvPicPr>` +
            `<xdr:blipFill>` +
              `<a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="${relId}"/>` +
              `<a:stretch><a:fillRect/></a:stretch>` +
            `</xdr:blipFill>` +
            `<xdr:spPr>` +
              `<a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>` +
              `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>` +
            `</xdr:spPr>` +
          `</xdr:pic>` +
          `<xdr:clientData/>` +
        `</xdr:oneCellAnchor>`
      );
    });

    if (anchorXmlEntries.length === 0) continue;

    // 1. Write xl/drawings/drawingM.xml
    const drawingXml =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">` +
      anchorXmlEntries.join('') +
      `</xdr:wsDr>`;
    zip.file(drawingPath, drawingXml);

    // 2. Write xl/drawings/_rels/drawingM.xml.rels
    const drawingRelsXml =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      drawingRelsEntries.join('') +
      `</Relationships>`;
    zip.file(drawingRelsPath, drawingRelsXml);

    // 3. Attach or merge xl/worksheets/_rels/sheetK.xml.rels
    const existingSheetRelsFile = zip.file(sheetRelsPath);
    const drawingRelEntry = `<Relationship Id="${drawingRelId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/${drawingFileName}"/>`;
    if (existingSheetRelsFile) {
      const existingRels = await existingSheetRelsFile.async('string');
      if (!existingRels.includes(`Id="${drawingRelId}"`)) {
        zip.file(
          sheetRelsPath,
          existingRels.replace('</Relationships>', `${drawingRelEntry}</Relationships>`)
        );
      }
    } else {
      zip.file(
        sheetRelsPath,
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
          `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${drawingRelEntry}</Relationships>`
      );
    }

    // 4. Add xmlns:r (if absent) and <drawing r:id="..."/> inside xl/worksheets/sheetK.xml
    let sheetXml = await sheetFile.async('string');
    if (!sheetXml.includes('xmlns:r=')) {
      sheetXml = sheetXml.replace(
        '<worksheet ',
        '<worksheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
      );
    }
    if (!sheetXml.includes(`<drawing r:id="${drawingRelId}"`)) {
      sheetXml = sheetXml.replace(
        '</worksheet>',
        `<drawing r:id="${drawingRelId}"/></worksheet>`
      );
    }
    zip.file(sheetPath, sheetXml);

    drawingOverrides.push(
      `<Override PartName="/xl/drawings/${drawingFileName}" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>`
    );
  }

  // 5. Register PNG/JPEG defaults and drawing overrides in [Content_Types].xml
  for (const ext of usedExtensions) {
    const mime = ext === 'jpeg' ? 'image/jpeg' : 'image/png';
    if (!new RegExp(`Extension="${ext}"`, 'i').test(contentTypesXml)) {
      contentTypesXml = contentTypesXml.replace(
        '</Types>',
        `<Default Extension="${ext}" ContentType="${mime}"/></Types>`
      );
    }
  }
  for (const ov of drawingOverrides) {
    if (!contentTypesXml.includes(ov)) {
      contentTypesXml = contentTypesXml.replace('</Types>', `${ov}</Types>`);
    }
  }
  zip.file('[Content_Types].xml', contentTypesXml);

  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

function resolveRelativeZipPath(baseFilePath: string, target: string): string {
  const cleanTarget = target.replace(/^\/+/, '');
  if (target.startsWith('/')) return cleanTarget;
  const baseParts = baseFilePath.split('/').slice(0, -1);
  for (const part of target.split('/')) {
    if (!part || part === '.') continue;
    if (part === '..') {
      baseParts.pop();
    } else {
      baseParts.push(part);
    }
  }
  return baseParts.join('/');
}

/**
 * Extracts embedded images (`xl/drawings/` + `xl/media/`) from an `.xlsx` file,
 * keyed by 0-based worksheet index (`0` = sheet1, `1` = sheet2, ...).
 */
export async function extractImagesFromXlsxBytes(
  xlsxBytes: Uint8Array
): Promise<Map<number, SpreadsheetImageItem[]>> {
  const result = new Map<number, SpreadsheetImageItem[]>();
  let zip: JSZip;
  try {
    zip = await JSZip.loadAsync(xlsxBytes);
  } catch {
    return result;
  }

  const sheetRelsEntries = Object.keys(zip.files).filter((name) =>
    /^xl\/worksheets\/_rels\/sheet\d+\.xml\.rels$/i.test(name)
  );

  for (const sheetRelsPath of sheetRelsEntries) {
    const numMatch = sheetRelsPath.match(/sheet(\d+)\.xml\.rels$/i);
    if (!numMatch) continue;
    const sheetIdx = parseInt(numMatch[1], 10) - 1;
    if (sheetIdx < 0) continue;

    const sheetRelsXml = await zip.file(sheetRelsPath)?.async('string');
    if (!sheetRelsXml) continue;

    const drawingMatches = [
      ...sheetRelsXml.matchAll(
        /<Relationship[^>]*Type="[^"]*\/drawing"[^>]*Target="([^"]+)"[^>]*\/?>/gi
      ),
      ...sheetRelsXml.matchAll(
        /<Relationship[^>]*Target="([^"]+)"[^>]*Type="[^"]*\/drawing"[^>]*\/?>/gi
      ),
    ];
    const drawingTargets = Array.from(new Set(drawingMatches.map((m) => m[1])));
    const sheetImages: SpreadsheetImageItem[] = [];

    for (const drawingTarget of drawingTargets) {
      const drawingPath = resolveRelativeZipPath(
        `xl/worksheets/sheet${sheetIdx + 1}.xml`,
        drawingTarget
      );
      const drawingXml = await zip.file(drawingPath)?.async('string');
      if (!drawingXml) continue;

      const drawingBaseName = drawingPath.split('/').pop() ?? '';
      const drawingDir = drawingPath.slice(0, drawingPath.length - drawingBaseName.length);
      const drawingRelsPath = `${drawingDir}_rels/${drawingBaseName}.rels`;
      const drawingRelsXml = await zip.file(drawingRelsPath)?.async('string');
      if (!drawingRelsXml) continue;

      const relMap = new Map<string, string>();
      const relRegex = /<Relationship\b([^>]+)\/?>/gi;
      let rm: RegExpExecArray | null = relRegex.exec(drawingRelsXml);
      while (rm) {
        const attrs = rm[1];
        const idMatch = attrs.match(/Id="([^"]+)"/i);
        const targetMatch = attrs.match(/Target="([^"]+)"/i);
        if (idMatch && targetMatch) {
          relMap.set(idMatch[1], resolveRelativeZipPath(drawingPath, targetMatch[1]));
        }
        rm = relRegex.exec(drawingRelsXml);
      }

      const anchorRegex =
        /<(?:xdr:)?(?:oneCellAnchor|twoCellAnchor)\b[^>]*>([\s\S]*?)<\/(?:xdr:)?(?:oneCellAnchor|twoCellAnchor)>/gi;
      let am: RegExpExecArray | null = anchorRegex.exec(drawingXml);
      let imgSeq = 0;
      while (am) {
        const block = am[1];
        const embedMatch = block.match(/r:embed="([^"]+)"/i);
        if (embedMatch) {
          const mediaPath = relMap.get(embedMatch[1]);
          const mediaFile = mediaPath ? zip.file(mediaPath) : null;
          if (mediaPath && mediaFile) {
            const mediaBytes = await mediaFile.async('uint8array');
            const lower = mediaPath.toLowerCase();
            const mime = lower.endsWith('.jpg') || lower.endsWith('.jpeg')
              ? 'image/jpeg'
              : 'image/png';
            const dataUrl = `data:${mime};base64,${bytesToBase64(mediaBytes)}`;

            const colMatch = block.match(/<(?:xdr:)?from>[\s\S]*?<(?:xdr:)?col>(\d+)<\/(?:xdr:)?col>/i);
            const rowMatch = block.match(/<(?:xdr:)?from>[\s\S]*?<(?:xdr:)?row>(\d+)<\/(?:xdr:)?row>/i);
            const extMatch = block.match(/<(?:xdr:|a:)?ext\b[^>]*cx="(\d+)"[^>]*cy="(\d+)"/i);
            const nameMatch = block.match(/<(?:xdr:)?cNvPr\b[^>]*name="([^"]+)"/i);

            const widthPx = extMatch
              ? Math.max(40, Math.min(800, Math.round(Number(extMatch[1]) / EMU_PER_PX)))
              : 220;
            const heightPx = extMatch
              ? Math.max(40, Math.min(800, Math.round(Number(extMatch[2]) / EMU_PER_PX)))
              : 160;

            sheetImages.push({
              id: `xlsx-img-${sheetIdx}-${imgSeq++}-${Date.now()}`,
              name: nameMatch?.[1] || mediaPath.split('/').pop() || `Ảnh ${imgSeq}`,
              dataUrl,
              anchorRow: rowMatch ? parseInt(rowMatch[1], 10) : 0,
              anchorCol: colMatch ? parseInt(colMatch[1], 10) : 0,
              widthPx,
              heightPx,
            });
          }
        }
        am = anchorRegex.exec(drawingXml);
      }
    }

    if (sheetImages.length > 0) {
      result.set(sheetIdx, sheetImages);
    }
  }

  return result;
}
