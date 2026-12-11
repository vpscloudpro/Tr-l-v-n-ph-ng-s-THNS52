import test from 'node:test';
import assert from 'node:assert/strict';
import { PDFDocument } from 'pdf-lib';
import {
  applyBackgroundDrag,
  applyBackgroundResize,
  applyElementDrag,
  applyElementResize,
  clampBackgroundTransform,
  clampElementBox,
  computeInitialBackgroundTransform,
  computeInvitationFontScale,
  createInvitationFromTemplate,
  createNewImageElement,
  createNewTextElement,
  duplicateInvitationElement,
  getInvitationPaperDimensions,
  INVITATION_BACKGROUND_PRESETS,
  INVITATION_CLIPART_PRESETS,
  INVITATION_FRAME_PRESETS,
  INVITATION_TEMPLATES,
  reflowDesignForOrientation,
  reorderElementLayer,
  scaleBackgroundTransform,
} from './invitationEngine';
import { buildInvitationPdfBytes, buildInvitationPrintHtml } from './invitationExport';

// Tiny 1x1 valid PNG data URL for pdf-lib round-trip testing
const SAMPLE_PNG_1X1 =
  'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';

test('getInvitationPaperDimensions computes exact mm and 300 DPI dimensions for A6, A5, A4', () => {
  const a6p = getInvitationPaperDimensions('A6', 'portrait');
  assert.equal(a6p.widthMm, 105);
  assert.equal(a6p.heightMm, 148);
  assert.ok(a6p.exportWidthPx300 >= 1230 && a6p.exportWidthPx300 <= 1250);

  const a5l = getInvitationPaperDimensions('A5', 'landscape');
  assert.equal(a5l.widthMm, 210);
  assert.equal(a5l.heightMm, 148);
  assert.ok(a5l.aspectRatio > 1.4);

  const a4p = getInvitationPaperDimensions('A4', 'portrait');
  assert.equal(a4p.widthMm, 210);
  assert.equal(a4p.heightMm, 297);
});

test('all four required template categories and built-in assets exist', () => {
  const categories = new Set(INVITATION_TEMPLATES.map((t) => t.category));
  assert.ok(categories.has('doan-the'));
  assert.ok(categories.has('hanh-chinh'));
  assert.ok(categories.has('sinh-nhat'));
  assert.ok(categories.has('moi-hop'));

  assert.ok(INVITATION_BACKGROUND_PRESETS.some((b) => b.id === 'bg-trong-dong'));
  assert.ok(INVITATION_BACKGROUND_PRESETS.some((b) => b.id === 'bg-sinh-nhat'));
  assert.ok(INVITATION_FRAME_PRESETS.length >= 5);
  assert.ok(INVITATION_CLIPART_PRESETS.length >= 5);
});

test('applyElementDrag snaps to horizontal/vertical center and clamps within canvas', () => {
  const box = { x: 20, y: 20, width: 40, height: 20 };
  // Moving x by +9.5 puts center at 29.5 + 20 = 49.5 -> snaps to 50 (x = 30)
  const snapped = applyElementDrag(box, 9.5, 0, 1.5);
  assert.equal(snapped.snappedX, true);
  assert.equal(snapped.x, 30);

  // Moving far out of bounds clamps cleanly
  const clamped = applyElementDrag(box, 200, -100, 1.5);
  assert.equal(clamped.x, 60);
  assert.equal(clamped.y, 0);
});

test('applyElementResize handles all corners/edges and enforces minimum size', () => {
  const box = { x: 20, y: 20, width: 40, height: 30 };

  const se = applyElementResize(box, 'se', 15, 10);
  assert.equal(se.width, 55);
  assert.equal(se.height, 40);
  assert.equal(se.x, 20);
  assert.equal(se.y, 20);

  const nw = applyElementResize(box, 'nw', -10, -5);
  assert.equal(nw.x, 10);
  assert.equal(nw.y, 15);
  assert.equal(nw.width, 50);
  assert.equal(nw.height, 35);

  // Shrinking past min size stops at MIN_BOX_W / MIN_BOX_H
  const tiny = applyElementResize(box, 'e', -90, 0);
  assert.equal(tiny.width, 8);
  assert.deepEqual(clampElementBox({ x: -10, y: 120, width: 4, height: 2 }), {
    x: 0,
    y: 96,
    width: 8,
    height: 4,
  });
});

test('element creation, duplication, and layer reordering maintain unique IDs and z-order', () => {
  const design = createInvitationFromTemplate('doan-the-dai-hoi');
  const initialCount = design.front.elements.length;

  const addedTxt = createNewTextElement(design.front.elements, { text: 'Ghi chú mới' });
  const addedImg = createNewImageElement([...design.front.elements, addedTxt], SAMPLE_PNG_1X1, 'Logo');
  const list = [...design.front.elements, addedTxt, addedImg];
  assert.equal(list.length, initialCount + 2);
  assert.ok(addedImg.zIndex > addedTxt.zIndex);

  const { nextElements, createdId } = duplicateInvitationElement(list, addedTxt.id);
  assert.ok(createdId && createdId !== addedTxt.id);
  assert.equal(nextElements.length, initialCount + 3);

  const movedBack = reorderElementLayer(nextElements, createdId!, 'back');
  const target = movedBack.find((e) => e.id === createdId);
  assert.equal(target?.zIndex, 1);
});

test('buildInvitationPdfBytes produces exact mm PDF pages for 1-sided and 2-sided cards', async () => {
  const design = createInvitationFromTemplate('sinh-nhat-am-ap', {
    paperSize: 'A6',
    orientation: 'portrait',
    sideMode: 'double',
  });

  const pdfBytes = await buildInvitationPdfBytes(design, [SAMPLE_PNG_1X1, SAMPLE_PNG_1X1]);
  const loaded = await PDFDocument.load(pdfBytes);
  assert.equal(loaded.getPageCount(), 2);

  const p1 = loaded.getPage(0);
  const { width, height } = p1.getSize();
  // A6 = 105x148mm => 297.64 x 419.53 pt
  assert.ok(Math.abs(width - (105 * 72) / 25.4) < 0.5);
  assert.ok(Math.abs(height - (148 * 72) / 25.4) < 0.5);

  const printHtml = buildInvitationPrintHtml(design, [SAMPLE_PNG_1X1, SAMPLE_PNG_1X1]);
  assert.ok(printHtml.includes('size: 105mm 148mm'));
  assert.ok(printHtml.includes('page-break-after: always'));
});

test('computeInvitationFontScale scales by short edge so Portrait and Landscape have identical physical text scale', () => {
  const portraitScale = computeInvitationFontScale(500, 707);
  const landscapeScale = computeInvitationFontScale(707, 500);
  assert.equal(portraitScale, 1);
  assert.equal(landscapeScale, 1);

  const editorLandscapeScale = computeInvitationFontScale(680, 479);
  assert.ok(editorLandscapeScale > 0.94 && editorLandscapeScale < 0.97);
});

test('all 5 templates build valid native portrait and landscape layouts within canvas bounds', () => {
  for (const tpl of INVITATION_TEMPLATES) {
    for (const orientation of ['portrait', 'landscape'] as const) {
      const design = createInvitationFromTemplate(tpl.id, { orientation });
      assert.equal(design.orientation, orientation);
      assert.equal(design.templateId, tpl.id);

      for (const side of [design.front, design.back]) {
        assert.ok(side.elements.length >= 2, `${tpl.id} ${orientation} should have elements`);
        for (const el of side.elements) {
          assert.ok(el.x >= 0 && el.x + el.width <= 100.1, `${tpl.id} ${el.id} x overflow`);
          assert.ok(el.y >= 0 && el.y + el.height <= 100.1, `${tpl.id} ${el.id} y overflow`);
        }
      }
    }
  }
});

test('reflowDesignForOrientation applies native landscape layout while preserving user edits and custom square image ratio', () => {
  const portrait = createInvitationFromTemplate('doan-the-dai-hoi', { orientation: 'portrait' });
  // Edit title text & add a custom visually square image on portrait (aspect = 148/210 = 0.7048)
  const dimsP = getInvitationPaperDimensions(portrait.paperSize, 'portrait');
  const dimsL = getInvitationPaperDimensions(portrait.paperSize, 'landscape');
  const customImg = createNewImageElement(portrait.front.elements, SAMPLE_PNG_1X1, 'Logo đơn vị', {
    x: 40,
    y: 40,
    width: 20,
    height: Number((20 * dimsP.aspectRatio).toFixed(2)), // visually 1:1 square on portrait
  });

  const edited = {
    ...portrait,
    front: {
      ...portrait.front,
      elements: [
        ...portrait.front.elements.map((el) =>
          el.id === 'dt-title' && el.type === 'text'
            ? { ...el, text: 'THƯ MỜI ĐẶC BIỆT', color: '#112233' }
            : el
        ),
        customImg,
      ],
    },
  };

  const landscape = reflowDesignForOrientation(edited, 'landscape');
  assert.equal(landscape.orientation, 'landscape');

  // Edited text & color must be preserved while adopting landscape coordinates
  const titleL = landscape.front.elements.find((e) => e.id === 'dt-title');
  assert.ok(titleL && titleL.type === 'text');
  assert.equal(titleL.text, 'THƯ MỜI ĐẶC BIỆT');
  assert.equal(titleL.color, '#112233');

  // Landscape Trống đồng splits dt-guest (left col) and dt-details (right col) side by side
  const guestL = landscape.front.elements.find((e) => e.id === 'dt-guest');
  const detailsL = landscape.front.elements.find((e) => e.id === 'dt-details');
  assert.ok(guestL && detailsL);
  assert.ok(guestL.x + guestL.width <= detailsL.x + 2, 'guest and details should sit side-by-side in landscape');

  // Custom image must retain visually ~1:1 square aspect ratio on landscape
  const imgL = landscape.front.elements.find((e) => e.id === customImg.id);
  assert.ok(imgL && imgL.type === 'image');
  const visualRatioL = (imgL.width / imgL.height) * dimsL.aspectRatio;
  assert.ok(Math.abs(visualRatioL - 1) < 0.05, `expected square ratio ~1.0, got ${visualRatioL}`);

  // Round-trip back to portrait keeps user edit & returns stacked layout
  const backToPortrait = reflowDesignForOrientation(landscape, 'portrait');
  const titleP2 = backToPortrait.front.elements.find((e) => e.id === 'dt-title');
  assert.ok(titleP2 && titleP2.type === 'text' && titleP2.text === 'THƯ MỜI ĐẶC BIỆT');
});

test('computeInitialBackgroundTransform preserves natural aspect ratio without cropping or distortion', () => {
  const a4LandscapeRatio = 297 / 210; // ~1.4143

  // Exact ISO A-series match -> 0, 0, 100, 100
  const exact = computeInitialBackgroundTransform(1400, 990, a4LandscapeRatio);
  assert.deepEqual(exact, { x: 0, y: 0, width: 100, height: 100, objectFit: 'fill' });

  // Narrower 4:3 upload -> full height, centered horizontally
  const narrow = computeInitialBackgroundTransform(1200, 900, a4LandscapeRatio);
  assert.equal(narrow.height, 100);
  assert.equal(narrow.y, 0);
  assert.ok(narrow.width > 93 && narrow.width < 95);
  assert.ok(Math.abs(narrow.x + narrow.width / 2 - 50) < 0.05);

  // Wider 16:9 upload -> full width, centered vertically
  const wide = computeInitialBackgroundTransform(1920, 1080, a4LandscapeRatio);
  assert.equal(wide.width, 100);
  assert.equal(wide.x, 0);
  assert.ok(wide.height > 78 && wide.height < 81);
  assert.ok(Math.abs(wide.y + wide.height / 2 - 50) < 0.05);
});

test('applyBackgroundDrag, applyBackgroundResize, and scaleBackgroundTransform support pan, bleed >100%, and safe bounds', () => {
  const base = { x: 10, y: 10, width: 80, height: 80, objectFit: 'fill' as const };

  // Dragging near center snaps cleanly to 50%
  const snapped = applyBackgroundDrag({ ...base, x: 5 }, 4.5, 0, 1.4);
  assert.equal(snapped.snappedX, true);
  assert.equal(snapped.x, 10);

  // Dragging far off-screen still keeps at least 10% visible on the paper
  const clampedPan = applyBackgroundDrag(base, 500, -500);
  assert.equal(clampedPan.x, 90);
  assert.equal(clampedPan.y, -70);

  // Resizing SE outward allows >100% bleed (e.g., cropping off unwanted white scan borders)
  const enlarged = applyBackgroundResize({ x: 0, y: 0, width: 100, height: 100, objectFit: 'fill' }, 'se', 25, 20);
  assert.equal(enlarged.width, 125);
  assert.equal(enlarged.height, 120);

  // Resizing NW inward shrinks and updates x/y cleanly
  const shrunk = applyBackgroundResize(base, 'nw', 15, 10);
  assert.equal(shrunk.x, 25);
  assert.equal(shrunk.y, 20);
  assert.equal(shrunk.width, 65);
  assert.equal(shrunk.height, 70);

  // Center-anchored zoom scales around center (50, 50)
  const zoomed = scaleBackgroundTransform({ x: 0, y: 0, width: 100, height: 100, objectFit: 'fill' }, 1.2);
  assert.equal(zoomed.width, 120);
  assert.equal(zoomed.height, 120);
  assert.equal(zoomed.x, -10);
  assert.equal(zoomed.y, -10);

  // Clamping enforces min 15% and max 250%
  const bounds = clampBackgroundTransform({ x: 0, y: 0, width: 5, height: 400, objectFit: 'cover' });
  assert.equal(bounds.width, 15);
  assert.equal(bounds.height, 250);
});
