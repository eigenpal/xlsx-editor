// Tests of the frame verdict and the pixel reads on synthetic frames. Each injected display
// fault must give its own code, and a correct frame must give `ok`.

import { describe, expect, test } from 'bun:test';
import {
  borderBoxes,
  caretColumns,
  crop,
  darkRows,
  decodePng,
  difference,
  encodePng,
  inkSpan,
  type Image,
  type Rect,
  type Rgb,
} from './pixels.ts';
import { analyzeInputs } from './timeline.ts';
import { judgeFrame, referenceShowsCaret, type DraftView, type GridView } from './verdict.ts';

const WHITE: Rgb = { r: 255, g: 255, b: 255 };
const BLUE: Rgb = { r: 26, g: 115, b: 232 };
const INK: Rgb = { r: 27, g: 26, b: 25 };

function blank(width: number, height: number): Image & { data: Uint8Array } {
  const data = new Uint8Array(width * height * 4).fill(255);
  return { width, height, data };
}

function fill(img: Image, rect: Rect, c: Rgb): void {
  for (let y = rect.y; y < rect.y + rect.height; y += 1)
    for (let x = rect.x; x < rect.x + rect.width; x += 1) {
      const i = (y * img.width + x) * 4;
      img.data[i] = c.r;
      img.data[i + 1] = c.g;
      img.data[i + 2] = c.b;
      img.data[i + 3] = 255;
    }
}

const BOX: Rect = { x: 40, y: 30, width: 120, height: 24 };
const LINE = { top: 34, bottom: 50 };

/**
 * A frame with the editor box, "glyphs" (short blocks of 6 to 10 px, never as tall as the line)
 * at the given columns, and an optional caret.
 */
function frame(opts: {
  box?: Rect;
  glyphs?: readonly number[];
  caret?: number | null;
  extra?: readonly number[];
}): Image {
  const img = blank(220, 100);
  const box = opts.box ?? BOX;
  fill(img, { x: box.x, y: box.y, width: box.width, height: 2 }, BLUE);
  fill(img, { x: box.x, y: box.y + box.height - 2, width: box.width, height: 2 }, BLUE);
  fill(img, { x: box.x, y: box.y, width: 2, height: box.height }, BLUE);
  fill(img, { x: box.x + box.width - 2, y: box.y, width: 2, height: box.height }, BLUE);
  const right = box.x + box.width - 2;
  for (const g of [...(opts.glyphs ?? []), ...(opts.extra ?? [])]) {
    const x0 = box.x - BOX.x + g;
    const x1 = Math.min(x0 + 5, right);
    if (x1 > x0) fill(img, { x: x0, y: 38, width: x1 - x0, height: 8 }, INK);
  }
  if (opts.caret != null)
    fill(img, { x: opts.caret, y: LINE.top, width: 1, height: LINE.bottom - LINE.top }, INK);
  return img;
}

const GLYPHS = [46, 53, 60, 67, 74, 88, 95, 102, 109];
const CARET = 82;

function view(reference: Image, over: Partial<DraftView> = {}): DraftView {
  return {
    kind: 'draft',
    stage: { x: 0, y: 0, width: 220, height: 100 },
    box: BOX,
    borderWidth: 2,
    border: BLUE,
    background: WHITE,
    interior: crop(reference, {
      x: BOX.x + 2,
      y: BOX.y + 2,
      width: BOX.width - 4,
      height: BOX.height - 4,
    }),
    caretX: CARET,
    lineTop: LINE.top,
    lineBottom: LINE.bottom,
    selection: false,
    regions: [],
    ...over,
  };
}

describe('pixel reads', () => {
  test('a PNG round trip keeps every pixel, and an oversized header is refused first', () => {
    const img = frame({ glyphs: GLYPHS, caret: CARET });
    const back = decodePng(encodePng(img));
    expect(difference(back, img, 0).pixels).toBe(0);
    const bad = encodePng(blank(2, 2));
    new DataView(bad.buffer).setUint32(16, 1 << 24);
    expect(() => decodePng(bad)).toThrow('size out of bounds');
  });

  test('the caret is the only column as tall as the line', () => {
    const img = frame({ glyphs: GLYPHS, caret: CARET });
    expect(
      caretColumns(img, { x: BOX.x + 2, y: LINE.top, width: BOX.width - 4, height: 16 }, 12)
    ).toEqual([CARET]);
  });

  test('dark rows count text ink and skip light paint', () => {
    const img = frame({ glyphs: GLYPHS });
    const all = { x: 0, y: 0, width: 220, height: 100 };
    // The glyph rows only: the default skips the blue border of the editor.
    expect(darkRows(img, all)).toBe(8);
    expect(darkRows(img, all, 128)).toBe(BOX.height);
    expect(darkRows(blank(220, 100), all)).toBe(0);
  });

  test('the border box and the ink span', () => {
    const img = frame({ glyphs: GLYPHS });
    expect(borderBoxes(img, { x: 0, y: 0, width: 220, height: 100 }, BLUE)).toEqual([BOX]);
    expect(inkSpan(img, { x: 42, y: 32, width: 116, height: 20 }, WHITE)).toEqual({
      first: 46,
      last: 113,
    });
  });
});

describe('frame verdict', () => {
  const reference = frame({ glyphs: GLYPHS, caret: CARET });
  const expected = view(reference);

  test('the fresh view itself is correct and shows its caret', () => {
    expect(referenceShowsCaret(reference, expected)).toBe(true);
    expect(judgeFrame(reference, expected)).toEqual({
      code: 'ok',
      correct: true,
      blinkOnly: false,
      pixels: 0,
    });
  });

  test('a hidden caret is caret-hidden, and only a blink difference', () => {
    const v = judgeFrame(frame({ glyphs: GLYPHS, caret: null }), expected);
    expect(v.code).toBe('caret-hidden');
    expect(v.blinkOnly).toBe(true);
  });

  test('a stale suffix right of the caret is stale-suffix', () => {
    const v = judgeFrame(frame({ glyphs: GLYPHS, caret: CARET, extra: [91] }), expected);
    expect(v.code).toBe('stale-suffix');
    expect(v.blinkOnly).toBe(false);
  });

  test('a wrong glyph left of the caret is wrong-draft', () => {
    expect(judgeFrame(frame({ glyphs: GLYPHS.slice(1), caret: CARET }), expected).code).toBe(
      'wrong-draft'
    );
  });

  test('a caret at another column is caret-misplaced', () => {
    expect(judgeFrame(frame({ glyphs: GLYPHS, caret: 85 }), expected).code).toBe('caret-misplaced');
  });

  test('a narrower box that cuts the text is glyph-clipped', () => {
    const clipped = frame({ box: { ...BOX, width: 60 }, glyphs: GLYPHS, caret: null });
    expect(judgeFrame(clipped, expected).code).toBe('glyph-clipped');
  });

  test('the same draft one row lower is wrong-active-cell', () => {
    const moved = { ...BOX, y: BOX.y + 30 };
    const img = blank(220, 100);
    const src = frame({ box: moved, glyphs: GLYPHS.map((g) => g), caret: null });
    img.data.set(src.data);
    // Draw the glyphs and the caret of the moved box at the moved rows.
    fill(img, { x: 0, y: 0, width: 220, height: 100 }, WHITE);
    const shifted = frame({ glyphs: GLYPHS, caret: CARET });
    for (let y = 0; y < 70; y += 1)
      img.data.set(shifted.data.subarray(y * 220 * 4, (y + 1) * 220 * 4), (y + 30) * 220 * 4);
    expect(judgeFrame(img, expected).code).toBe('wrong-active-cell');
  });

  test('no editor box is editor-missing', () => {
    expect(judgeFrame(blank(220, 100), expected).code).toBe('editor-missing');
  });

  test('a selection difference is wrong-selection', () => {
    const selected = view(reference, { caretX: null, selection: true });
    expect(judgeFrame(frame({ glyphs: GLYPHS, caret: CARET }), selected).code).toBe('ok');
    expect(judgeFrame(frame({ glyphs: GLYPHS, caret: null }), selected).code).toBe(
      'wrong-selection'
    );
  });

  test('a region difference gives the code of its region', () => {
    const img = frame({ glyphs: GLYPHS, caret: CARET });
    const rect = { x: 0, y: 80, width: 50, height: 10 };
    const regions = [{ code: 'wrong-formula-bar' as const, rect, reference: crop(img, rect) }];
    expect(judgeFrame(img, view(reference, { regions })).code).toBe('ok');
    const changed = frame({ glyphs: GLYPHS, caret: CARET });
    fill(changed, { x: 5, y: 82, width: 4, height: 4 }, INK);
    expect(judgeFrame(changed, view(reference, { regions })).code).toBe('wrong-formula-bar');
    const grid: GridView = {
      kind: 'grid',
      regions: [{ code: 'wrong-cell-paint', rect, reference: crop(img, rect) }],
    };
    expect(judgeFrame(changed, grid).code).toBe('wrong-cell-paint');
  });

  // A blink must never hide a fault: a frame without its caret is a blink only when nothing
  // else differs.
  describe('a missing caret with another difference', () => {
    const rect = { x: 8, y: 4, width: 30, height: 8 };
    const withBar = view(reference, {
      regions: [{ code: 'wrong-formula-bar', rect, reference: crop(reference, rect) }],
    });

    test('a corrupt formula bar fails with its code whether the caret shows or blinks', () => {
      for (const caret of [CARET, null]) {
        const corrupt = frame({ glyphs: GLYPHS, caret });
        fill(corrupt, rect, INK);
        expect(judgeFrame(corrupt, withBar)).toEqual({
          code: 'wrong-formula-bar',
          correct: false,
          blinkOnly: false,
          pixels: 240,
        });
      }
      // Without the fault, the hidden caret stays a blink.
      expect(judgeFrame(frame({ glyphs: GLYPHS, caret: null }), withBar).blinkOnly).toBe(true);
    });

    test('a corrupt frame after the first correct frame fails the input, caret or not', () => {
      const correct = judgeFrame(reference, withBar);
      for (const caret of [CARET, null]) {
        const corrupt = frame({ glyphs: GLYPHS, caret });
        fill(corrupt, rect, INK);
        const [result] = analyzeInputs(
          [{ scheduledAt: 0, dispatchedAt: 1, ackedAt: 5 }],
          [
            { receivedAt: 15, verdicts: new Map([[0, correct]]) },
            { receivedAt: 515, verdicts: new Map([[0, judgeFrame(corrupt, withBar)]]) },
          ]
        );
        expect(result?.outcome).toBe('fail');
      }
    });

    test('a wrong pixel inside the caret window is wrong-draft, not a blink', () => {
      const wrong = frame({ glyphs: GLYPHS, caret: null });
      // Short enough that no caret search takes it for a caret.
      fill(wrong, { x: CARET - 1, y: 38, width: 3, height: 4 }, INK);
      const v = judgeFrame(wrong, expected);
      expect(v.code).toBe('wrong-draft');
      expect(v.blinkOnly).toBe(false);
    });

    test('a wrong cell paint around a blinking caret fails with its code', () => {
      const grid = { x: 170, y: 60, width: 40, height: 30 };
      const withGrid = view(reference, {
        regions: [{ code: 'wrong-cell-paint', rect: grid, reference: crop(reference, grid) }],
      });
      const wrong = frame({ glyphs: GLYPHS, caret: null });
      fill(wrong, { x: 180, y: 70, width: 6, height: 6 }, INK);
      const v = judgeFrame(wrong, withGrid);
      expect(v.code).toBe('wrong-cell-paint');
      expect(v.blinkOnly).toBe(false);
    });
  });
});
