import test from 'node:test';
import assert from 'node:assert/strict';
import {
  CERTIFICATE_BACKGROUND_PRESETS,
  CERTIFICATE_CLIPART_PRESETS,
  CERTIFICATE_TEMPLATES,
  createCertificateFromTemplate,
  reflowCertificateForOrientation,
} from './certificateEngine';
import { createNewImageElement, getInvitationPaperDimensions } from './invitationEngine';
import { buildInvitationPdfBytes, buildInvitationPrintHtml } from './invitationExport';

test('getInvitationPaperDimensions computes exact A5, A4, and A3 certificate sizes in landscape and portrait', () => {
  const a4Land = getInvitationPaperDimensions('A4', 'landscape');
  assert.equal(a4Land.widthMm, 297);
  assert.equal(a4Land.heightMm, 210);
  assert.ok(a4Land.aspectRatio > 1.4);

  const a3Land = getInvitationPaperDimensions('A3', 'landscape');
  assert.equal(a3Land.widthMm, 420);
  assert.equal(a3Land.heightMm, 297);

  const a5Port = getInvitationPaperDimensions('A5', 'portrait');
  assert.equal(a5Port.widthMm, 148);
  assert.equal(a5Port.heightMm, 210);
});

test('all 5 certificate templates produce valid landscape and portrait layouts strictly inside [0..100]', () => {
  assert.equal(CERTIFICATE_TEMPLATES.length, 5);
  assert.ok(CERTIFICATE_BACKGROUND_PRESETS.filter((b) => b.category === 'artwork').length >= 4);
  assert.ok(CERTIFICATE_CLIPART_PRESETS.length >= 6);

  for (const tpl of CERTIFICATE_TEMPLATES) {
    for (const orientation of ['landscape', 'portrait'] as const) {
      const cert = createCertificateFromTemplate(tpl.id, { orientation });
      assert.equal(cert.orientation, orientation);
      assert.equal(cert.templateId, tpl.id);
      assert.ok(cert.front.elements.length >= 6, `${tpl.id} front should have rich certificate fields`);
      assert.ok(cert.back.elements.length >= 2, `${tpl.id} back should have achievement details`);

      for (const side of [cert.front, cert.back]) {
        for (const el of side.elements) {
          assert.ok(el.x >= 0 && el.x <= 100, `${tpl.id} ${orientation} ${el.id} x out of bounds`);
          assert.ok(el.y >= 0 && el.y <= 100, `${tpl.id} ${orientation} ${el.id} y out of bounds`);
          assert.ok(
            el.x + el.width <= 100.01,
            `${tpl.id} ${orientation} ${el.id} right edge exceeds 100`
          );
          assert.ok(
            el.y + el.height <= 100.01,
            `${tpl.id} ${orientation} ${el.id} bottom edge exceeds 100`
          );
        }
      }
    }
  }
});

test('reflowCertificateForOrientation preserves edited recipient text, color, and custom stamp aspect ratio across Ngang <-> Dọc', () => {
  const base = createCertificateFromTemplate('cert-co-quan-hanh-chinh');
  assert.equal(base.orientation, 'landscape');
  assert.equal(base.paperSize, 'A4');

  // Customize recipient name & color, and add a square custom red stamp image
  const customStamp = createNewImageElement(
    base.front.elements,
    'data:image/png;base64,iVBORw0KGgo=',
    'Con dấu đơn vị',
    { x: 40, y: 65, width: 14, height: 19.8 } // ~square on A4 landscape (297×210 -> 41.6×41.6 mm)
  );
  const edited = {
    ...base,
    front: {
      ...base.front,
      elements: [
        ...base.front.elements.map((el) =>
          el.id === 'cq-recipient' && el.type === 'text'
            ? { ...el, text: 'PHẠM THỊ THU HƯƠNG', color: '#0F2647' }
            : el
        ),
        customStamp,
      ],
    },
  };

  const portrait = reflowCertificateForOrientation(edited, 'portrait');
  assert.equal(portrait.orientation, 'portrait');

  const portRecipient = portrait.front.elements.find((e) => e.id === 'cq-recipient');
  assert.ok(portRecipient && portRecipient.type === 'text');
  assert.equal(portRecipient.text, 'PHẠM THỊ THU HƯƠNG');
  assert.equal(portRecipient.color, '#0F2647');

  const portStamp = portrait.front.elements.find((e) => e.id === customStamp.id);
  assert.ok(portStamp && portStamp.type === 'image');
  // On portrait (210×297), a square stamp must become wider in % width and shorter in % height
  assert.ok(portStamp.width > customStamp.width);
  assert.ok(portStamp.height < customStamp.height);

  // Reflow back to landscape
  const backToLand = reflowCertificateForOrientation(portrait, 'landscape');
  const landRecipient = backToLand.front.elements.find((e) => e.id === 'cq-recipient');
  assert.ok(landRecipient && landRecipient.type === 'text');
  assert.equal(landRecipient.text, 'PHẠM THỊ THU HƯƠNG');
});

test('buildInvitationPdfBytes & buildInvitationPrintHtml output exact 297mm × 210mm for A4 Landscape certificate', async () => {
  const cert = createCertificateFromTemplate('cert-nhan-vien-xuat-sac');
  // Minimal valid 1×1 PNG data URL
  const tinyPng =
    'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';

  const pdfBytes = await buildInvitationPdfBytes(cert, [tinyPng]);
  assert.ok(pdfBytes.length > 200);

  const printHtml = buildInvitationPrintHtml(cert, [tinyPng]);
  assert.ok(printHtml.includes('size: 297mm 210mm'));
  assert.ok(printHtml.includes('width: 297mm'));
  assert.ok(printHtml.includes('height: 210mm'));
});

test('all 5 crisp vector phôi SVG blanks generate exact ISO A-series aspect ratios for Landscape and Portrait', async () => {
  const { buildCertificateVectorSvg, getCertificateVectorAssetMap } = await import(
    './certificateVectors'
  );
  const presetIds = [
    'cert-bg-co-dien',
    'cert-bg-giao-duc',
    'cert-bg-doanh-nghiep',
    'cert-bg-hoc-thuat',
    'cert-bg-trong-dong',
  ] as const;

  const landMap = getCertificateVectorAssetMap('landscape');
  const portMap = getCertificateVectorAssetMap('portrait');

  for (const id of presetIds) {
    const landSvg = buildCertificateVectorSvg(id, 'landscape');
    const portSvg = buildCertificateVectorSvg(id, 'portrait');
    assert.ok(landSvg.includes('width="1400" height="990"'), `${id} landscape dimensions`);
    assert.ok(portSvg.includes('width="990" height="1400"'), `${id} portrait dimensions`);
    assert.ok(landMap[id].startsWith('data:image/svg+xml;charset=utf-8,'));
    assert.ok(portMap[id].startsWith('data:image/svg+xml;charset=utf-8,'));
  }
});
