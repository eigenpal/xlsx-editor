// The grid moves while a pointer is down (`grid-motion.ts`): a press commits a draft, and then
// content of the page takes room above the grid, a row gets taller, or the window gets smaller. A
// drag that goes straight to the side then selects the pressed row only. Any other drag ends on
// the row whose heading is beside the pointer (`rowBeside`), as it does after a scroll of the user.
// The status strip of the editor moves nothing: it takes its room at the release
// (`strip-hold.ts`). The standard does not describe a pointer, so these synthetic workbooks hold
// the rule. The browser check `scripts/verify-demo-double-click.ts` drags with a real mouse in both
// demos.
//
// happy-dom lays nothing out, so each test moves the stage and sizes the container by hand, and
// runs the animation frames itself.

import { afterEach, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { Window } from 'happy-dom';
import { buildXlsx, c, row, type FixtureSheet } from '../../../../../scripts/fixtures/builder.ts';
import { createXlsxEditor, type XlsxEditorInstance } from '../index.ts';
import { flushEditor } from './flush-editor.ts';
import type { FontSource } from '../../layout/index.ts';

const fontsDir = join(
  dirname(Bun.resolveSync('@docx-editor.dev/fonts/package.json', import.meta.dir)),
  'assets'
);
const FONTS: FontSource[] = [
  {
    family: 'Carlito',
    bold: false,
    italic: false,
    bytes: new Uint8Array(readFileSync(join(fontsDir, 'Carlito-Regular.ttf'))),
    origin: 'substitute',
  },
];

let editors: XlsxEditorInstance[] = [];
afterEach(() => {
  for (const e of editors) e.destroy();
  editors = [];
});

const COLS = ['B', 'C', 'D', 'E'];
const LEDGER: FixtureSheet = {
  name: 'Ledger',
  headings: true,
  rows: Array.from({ length: 60 }, (_, i) =>
    row(
      i + 1,
      COLS.map((col) => c(`${col}${i + 1}`, i + 1))
    )
  ).join(''),
};
/** The height of a row, in pixels. */
const ROW = 20;
const WINDOW = 410;

interface Point {
  readonly x: number;
  readonly y: number;
}

async function mount(sheet: Partial<FixtureSheet> = {}) {
  const win = new Window();
  const queue: FrameRequestCallback[] = [];
  Object.assign(win, {
    requestAnimationFrame: (cb: FrameRequestCallback) => queue.push(cb),
    cancelAnimationFrame: () => queue.splice(0),
  });
  let resized = false;
  const frame = () => {
    // A browser reports the new size of the container before the frame.
    if (resized) flushEditor(editor);
    resized = false;
    for (let round = 0; round < 10 && queue.length > 0; round += 1)
      for (const cb of queue.splice(0)) cb(0);
  };
  const doc = win.document as unknown as Document;
  const page = doc.createElement('div');
  const host = doc.createElement('div');
  page.appendChild(host);
  doc.body.appendChild(page);
  const editor = createXlsxEditor({ fonts: FONTS });
  editors.push(editor);
  editor.attach(host);
  const scroller = host.querySelector('.xlsx-scroller') as HTMLElement;
  const stage = host.querySelector('.xlsx-stage') as HTMLElement;
  /** Where the grid is in the window, and how high it is. */
  const place = { left: 0, top: 0, height: WINDOW };
  Object.defineProperty(scroller, 'clientWidth', { get: () => 800 });
  Object.defineProperty(scroller, 'clientHeight', { get: () => place.height });
  const rect = stage.getBoundingClientRect();
  let shown = {};
  stage.getBoundingClientRect = () =>
    ({ ...rect, left: place.left, top: place.top, ...shown }) as DOMRect;
  await editor.load(buildXlsx({ sheets: [{ ...LEDGER, ...sheet }] }));
  flushEditor(editor);
  frame();
  const W = win as unknown as typeof globalThis;
  const send = (type: string, at: Point, init: PointerEventInit = {}) =>
    stage.dispatchEvent(
      new W.PointerEvent(type, {
        bubbles: true,
        cancelable: true,
        button: 0,
        pointerId: 1,
        pointerType: 'mouse',
        clientX: at.x,
        clientY: at.y,
        ...init,
      })
    );
  return {
    editor,
    page,
    host,
    scroller,
    place,
    frame,
    send,
    ref: () => editor.snapshot().selectionRef,
    /** The user scrolls the grid to `top`. */
    scroll(top: number) {
      scroller.scrollTop = top;
      scroller.dispatchEvent(new W.Event('scroll'));
    },
    /** Content of `height` pixels above the grid moves it down, and takes its room. */
    message(height: number) {
      place.top += height;
      place.height -= height;
      resized = true;
    },
    /** Type `text` in B3 and leave it open. */
    draft(text: string) {
      editor.select({ row: 2, col: 1 });
      frame();
      scroller.dispatchEvent(new W.KeyboardEvent('keydown', { key: '5', bubbles: true }));
      (host.querySelector('.xlsx-cell-editor') as HTMLTextAreaElement).value = text;
      frame();
      expect(editor.snapshot().editing).toBe(true);
    },
    /** The host page shows the editor at `factor` of its layout size. */
    scale(factor: number) {
      Object.defineProperty(stage, 'offsetWidth', { get: () => 800 });
      Object.defineProperty(stage, 'offsetHeight', { get: () => WINDOW });
      shown = { width: 800 * factor, height: WINDOW * factor };
    },
    key: (key: string) =>
      scroller.dispatchEvent(
        new W.KeyboardEvent('keydown', { key, bubbles: true, cancelable: true })
      ),
  };
}
type Mounted = Awaited<ReturnType<typeof mount>>;

/** The window point of a cell (0-based), from the painted headings. */
function point({ host, place }: Mounted, rowIndex: number, col: number): Point {
  const n = (v: string) => Number.parseFloat(v);
  const middle = (heads: string, line: string, start: 'left' | 'top', size: 'width' | 'height') => {
    const box = host.querySelector(heads) as HTMLElement;
    const head = box.querySelector(line) as HTMLElement;
    expect(head).not.toBeNull();
    return n(box.style[start]) + n(head.style[start]) + n(head.style[size]) / 2;
  };
  return {
    x: place.left + middle('.xlsx-column-heads', `[data-col="${col}"]`, 'left', 'width'),
    y: place.top + middle('.xlsx-row-heads', `[data-row="${rowIndex}"]`, 'top', 'height'),
  };
}
/** The row (1-based) whose painted heading is at the height `y` of the window. */
function rowBeside({ host, place }: Mounted, y: number): number {
  const box = host.querySelector('.xlsx-row-heads') as HTMLElement;
  const n = (v: string) => Number.parseFloat(v);
  const heads = [...box.querySelectorAll('[data-row]')] as HTMLElement[];
  const hit = heads.find((head) => {
    const top = place.top + n(box.style.top) + n(head.style.top);
    return y >= top && y < top + n(head.style.height);
  });
  return Number(hit?.dataset.row) + 1;
}
const right = (at: Point, x: number): Point => ({ x, y: at.y });

const contentOf = (m: Mounted, ref: string) => {
  expect(m.editor.selectReference(ref).ok).toBe(true);
  return m.editor.snapshot().activeCell?.content;
};

describe('a drag to the side after the press moved the grid', () => {
  for (const when of ['before the paint', 'after the paint', 'after the drag started'] as const)
    test(`a message above the grid, ${when}: only the pressed row is selected`, async () => {
      const m = await mount();
      m.draft('55');
      const [at, to] = [point(m, 9, 1), point(m, 9, 3)];
      m.send('pointerdown', at);
      expect(m.editor.snapshot().editing).toBe(false);
      if (when === 'after the paint') m.frame();
      if (when === 'after the drag started') m.send('pointermove', right(at, at.x + 6));
      m.message(47);
      if (when !== 'before the paint') m.frame();
      m.send('pointermove', right(at, at.x + 5));
      expect(m.ref()).toBe('B10');
      m.frame();
      m.send('pointermove', to);
      m.send('pointerup', to);
      expect(m.ref()).toBe('B10:D10');
      expect(m.editor.snapshot().activeCell?.ref).toBe('B10');
      m.frame();
      // Delete clears that row only, and one undo gives it back.
      m.key('Delete');
      expect(m.editor.undo().ok).toBe(true);
      expect(m.ref()).toBe('B10:D10');
      expect(m.editor.redo().ok).toBe(true);
      expect(['B8', 'D9', 'B10', 'D10', 'E10', 'B3'].map((ref) => contentOf(m, ref))).toEqual([
        '8',
        '9',
        '',
        '',
        '10',
        '55',
      ]);
    });

  // Each target is the middle of a cell as it shows after the movement, never a distance from the
  // press.
  for (const [to, ref] of [
    ['D12', 'B10:D12'],
    ['D14', 'B10:D14'],
    ['D6', 'B6:D10'],
    ['B11', 'B10:B11'],
  ] as const)
    for (const steps of [1, 12])
      test(`a drag to ${to} as it shows ends there, in ${steps} moves`, async () => {
        const m = await mount();
        m.draft('55');
        const at = point(m, 9, 1);
        m.send('pointerdown', at);
        m.message(47);
        m.frame();
        const row = Number(to.slice(1));
        const end = point(m, row - 1, to.startsWith('D') ? 3 : 1);
        expect(rowBeside(m, end.y)).toBe(row);
        for (let i = 1; i <= steps; i += 1) {
          const part = (a: number, b: number) => a + ((b - a) * i) / steps;
          m.send('pointermove', { x: part(at.x, end.x), y: part(at.y, end.y) });
          m.frame();
        }
        m.send('pointerup', end);
        expect(m.ref()).toBe(ref);
      });

  test('a drag that left its row reads what is beside the pointer, also at the first height', async () => {
    const m = await mount();
    m.draft('55');
    const at = point(m, 9, 1);
    m.send('pointerdown', at);
    m.message(47);
    m.frame();
    // A small slip past the edge of the row is still a drag to the side.
    m.send('pointermove', { x: at.x + 30, y: at.y + ROW / 2 + 3 });
    m.send('pointermove', { x: at.x + 60, y: at.y - ROW / 2 - 3 });
    expect(m.ref()).toBe('B10:C10');
    m.send('pointermove', point(m, 11, 2));
    expect(m.ref()).toBe('B10:C12');
    m.send('pointermove', point(m, 9, 2));
    expect(m.ref()).toBe('B10:C10');
    m.send('pointermove', right(at, at.x + 60));
    expect(m.ref()).toBe(`B${rowBeside(m, at.y)}:C10`);
  });

  test('a row that moves after a later step of the drag stays the end row', async () => {
    const m = await mount();
    const at = point(m, 9, 1);
    m.send('pointerdown', at);
    const to = point(m, 11, 2);
    m.send('pointermove', to);
    m.message(47);
    m.frame();
    m.send('pointermove', right(to, to.x + 8));
    expect(m.ref()).toBe('B10:C12');
    m.send('pointermove', point(m, 13, 2));
    expect(m.ref()).toBe('B10:C14');
  });

  describe('with rows 1 and 2 frozen and row 13 after them', () => {
    const FROZEN =
      '<pane ySplit="2" topLeftCell="A3" activePane="bottomLeft" state="frozen"/>' +
      '<selection pane="bottomLeft" activeCell="B3" sqref="B3"/>';
    const press = async () => {
      const m = await mount({ viewChildren: FROZEN });
      m.editor.select({ row: 3, col: 1 });
      m.frame();
      m.scroller.dispatchEvent(
        new (m.host.ownerDocument.defaultView as unknown as typeof globalThis).KeyboardEvent(
          'keydown',
          { key: '5', bubbles: true }
        )
      );
      m.frame();
      m.scroll(10 * ROW);
      m.frame();
      expect(rowBeside(m, point(m, 1, 1).y + ROW)).toBe(13);
      const at = point(m, 1, 1);
      m.send('pointerdown', at);
      m.message(47);
      m.frame();
      return { m, at };
    };

    test('a drag from B2 to D2 as it shows selects no row that is out of view', async () => {
      const { m } = await press();
      const to = point(m, 1, 3);
      m.send('pointermove', to);
      m.send('pointerup', to);
      expect(m.ref()).toBe('B2:D2');
      m.key('Delete');
      expect(['B2', 'D2', 'B3', 'B4', 'D12', 'B13', 'D14'].map((ref) => contentOf(m, ref))).toEqual(
        ['', '', '3', '5', '12', '13', '14']
      );
    });

    test('a drag to the side stays on row 2, and D14 as it shows ends on row 14', async () => {
      const { m, at } = await press();
      m.send('pointermove', right(at, point(m, 1, 3).x));
      expect(m.ref()).toBe('B2:D2');
      m.send('pointermove', point(m, 13, 3));
      expect(m.ref()).toBe('B2:D14');
    });
  });

  test('the committed text makes a row above taller', async () => {
    const m = await mount();
    m.draft('one\ntwo\nthree');
    const [at, to] = [point(m, 9, 1), point(m, 9, 3)];
    m.send('pointerdown', at);
    m.frame();
    // Row 10 is lower now, and another row is under the pointer.
    expect(point(m, 9, 1).y).toBeGreaterThan(at.y + ROW);
    m.send('pointermove', to);
    expect(m.ref()).toBe('B10:D10');
    m.send('pointermove', point(m, 11, 3));
    expect(m.ref()).toBe('B10:D12');
  });

  test('the smaller window scrolls to a pressed row near its end', async () => {
    const m = await mount();
    m.draft('55');
    const [at, to] = [point(m, 18, 1), point(m, 18, 3)];
    m.send('pointerdown', at);
    m.message(47);
    m.frame();
    expect(m.scroller.scrollTop).toBeGreaterThan(0);
    m.send('pointermove', to);
    m.frame();
    m.send('pointermove', right(at, to.x + 1));
    expect(m.ref()).toBe('B19:D19');
  });

  test('the smaller window keeps the pressed row in view after its paint', async () => {
    const m = await mount();
    m.draft('55');
    const [at, to] = [point(m, 18, 1), point(m, 18, 3)];
    m.send('pointerdown', at);
    m.frame();
    // The message comes after the paint that shows the pressed row.
    m.message(47);
    m.frame();
    // The window keeps the active cell in view (`window-keep.ts`), before the drag moves.
    const kept = m.scroller.scrollTop;
    expect(kept).toBeGreaterThan(0);
    m.send('pointermove', to);
    m.frame();
    expect(m.scroller.scrollTop).toBe(kept);
    m.send('pointermove', right(at, to.x + 1));
    expect(m.ref()).toBe('B19:D19');
  });

  test('under frozen rows, the smaller window keeps the pressed row in view', async () => {
    const m = await mount({
      viewChildren:
        '<pane ySplit="2" topLeftCell="A3" activePane="bottomLeft" state="frozen"/>' +
        '<selection pane="bottomLeft" activeCell="B3" sqref="B3"/>',
    });
    m.draft('55');
    const [at, to] = [point(m, 18, 1), point(m, 18, 3)];
    m.send('pointerdown', at);
    m.frame();
    m.message(47);
    m.frame();
    expect(m.scroller.scrollTop).toBeGreaterThan(0);
    expect(point(m, 18, 1).y).toBeLessThan(m.place.top + m.place.height);
    // The frozen rows stay at the start of the grid.
    expect(rowBeside(m, m.place.top + 1.5 * ROW)).toBe(1);
    m.send('pointermove', to);
    m.send('pointerup', to);
    expect(m.ref()).toBe('B19:D19');
  });

  for (const end of ['pointerup', 'pointercancel', 'lostpointercapture'] as const)
    test(`a message above and a footer below: ${end} gives the footer its room`, async () => {
      const m = await mount();
      m.draft('55');
      const at = point(m, 9, 1);
      m.send('pointerdown', at);
      m.message(47);
      m.place.height -= 33;
      m.frame();
      // The footer covers the last 33 pixels of the window as the message left it.
      const to = { x: at.x, y: m.place.top + m.place.height + 20 };
      for (const x of [0, 1, 2, 1]) {
        m.send('pointermove', { x: to.x + x, y: to.y });
        m.frame();
      }
      // The row whose first pixels the message left in view is under the pointer: no scroll.
      const ref = m.ref();
      const last = Number(ref?.split(':B')[1]);
      expect(m.scroller.scrollTop).toBeLessThan(ROW);
      m.send(end, to);
      m.frame();
      expect(m.ref()).toBe(ref);
      expect(point(m, last - 1, 1).y).toBeLessThan(m.place.top + m.place.height);
      // The drag is over.
      m.send('pointermove', point(m, 9, 3), { buttons: 0 });
      expect(m.ref()).toBe(ref);
    });

  test('a drag over a footer that came after a message scrolls no further', async () => {
    const m = await mount();
    m.draft('55');
    const at = point(m, 9, 1);
    m.send('pointerdown', at);
    m.message(47);
    m.frame();
    m.place.height -= 33;
    m.frame();
    const y = m.place.top + m.place.height + 20;
    const seen = new Set<string>();
    for (let i = 0; i < 6; i += 1) {
      m.send('pointermove', { x: at.x + 5 + i, y });
      m.frame();
      seen.add(`${m.ref()} ${m.scroller.scrollTop}`);
    }
    expect(seen.size).toBe(1);
    // Past the place where the window ended, the drag scrolls on.
    const before = m.scroller.scrollTop;
    for (let i = 0; i < 3; i += 1) {
      m.send('pointermove', { x: at.x + i, y: WINDOW + 25 });
      m.frame();
    }
    expect(m.scroller.scrollTop).toBeGreaterThan(before + ROW);
  });

  test('in a host that scales the editor, a drag below the window scrolls on', async () => {
    const m = await mount();
    // The host halves the editor: 47 layout pixels are 23.5 window pixels.
    m.scale(0.5);
    const at = point(m, 9, 1);
    m.send('pointerdown', { x: at.x / 2, y: at.y / 2 });
    m.place.top += 23.5;
    m.place.height -= 47;
    m.frame();
    const tops = [0, 1, 2].map((step) => {
      m.send('pointermove', { x: at.x / 2 + 5 + step, y: WINDOW / 2 + 10 });
      m.frame();
      return m.scroller.scrollTop;
    });
    expect(tops[0]).toBeGreaterThan(0);
    expect(tops).toEqual([...new Set(tops)].sort((a, b) => a - b));
  });

  test('a drag over the row headings keeps the pressed row, and ends on the heading below', async () => {
    const m = await mount();
    m.draft('55');
    const at = { x: 8, y: point(m, 9, 1).y };
    m.send('pointerdown', at);
    m.message(47);
    m.frame();
    m.send('pointermove', right(at, 14));
    expect(m.ref()).toBe('A10:XFD10');
    m.send('pointermove', { x: 14, y: point(m, 11, 1).y });
    expect(m.ref()).toBe('A10:XFD12');
  });

  test('a drag of an added range and a Shift press keep their rows', async () => {
    const m = await mount();
    m.draft('55');
    const [at, to] = [point(m, 9, 1), point(m, 9, 3)];
    m.send('pointerdown', at, { ctrlKey: true });
    m.message(47);
    m.frame();
    m.send('pointermove', to, { ctrlKey: true });
    expect(m.ref()).toBe('B3 B10:D10');
    m.send('pointerup', to);
    m.message(-47);
    m.editor.select({ row: 7, col: 1 });
    m.frame();
    m.send('pointerdown', at, { shiftKey: true });
    m.message(47);
    m.frame();
    m.send('pointermove', to);
    expect(m.ref()).toBe('B8:D10');
  });

  test('a cancelled drag ends where it is', async () => {
    const m = await mount();
    m.draft('55');
    const [at, to] = [point(m, 9, 1), point(m, 9, 3)];
    m.send('pointerdown', at);
    m.message(47);
    m.frame();
    m.send('pointermove', to);
    m.send('pointercancel', to);
    m.send('pointermove', { x: to.x, y: to.y + 60 });
    expect(m.ref()).toBe('B10:D10');
  });
});

describe('a scroll of the user during a press', () => {
  test('a drag selects to the row that comes under the pointer', async () => {
    const m = await mount();
    const [at, to] = [point(m, 9, 1), point(m, 9, 3)];
    m.send('pointerdown', at);
    m.scroll(5 * ROW);
    m.frame();
    m.send('pointermove', to);
    expect(m.ref()).toBe('B10:D15');
  });

  test('a scroll of the page around the editor does the same', async () => {
    const m = await mount();
    const [at, to] = [point(m, 9, 1), point(m, 9, 3)];
    m.send('pointerdown', at);
    m.page.scrollTop = 3 * ROW;
    m.place.top = -3 * ROW;
    m.send('pointermove', to);
    expect(m.ref()).toBe('B10:D13');
  });

  test('a scroll and then a movement: the row that the scroll brought stays', async () => {
    const m = await mount();
    const [at, to] = [point(m, 9, 1), point(m, 9, 3)];
    m.send('pointerdown', at);
    m.scroll(5 * ROW);
    m.frame();
    m.message(47);
    m.frame();
    m.send('pointermove', to);
    expect(m.ref()).toBe('B10:D15');
  });

  test('a movement and then a scroll: the drag ends on the row beside the pointer', async () => {
    for (const steps of [1, 100]) {
      const m = await mount();
      const at = point(m, 9, 1);
      m.send('pointerdown', at);
      m.message(47);
      m.frame();
      // A slow scroll comes in steps of 1 pixel.
      for (let i = 1; i <= steps; i += 1) {
        m.scroll((5 * ROW * i) / steps);
        m.frame();
      }
      const to = right(at, point(m, 9, 3).x);
      m.send('pointermove', to);
      expect(rowBeside(m, to.y)).toBe(13);
      expect(m.ref()).toBe('B10:D13');
    }
  });

  test('a drag to the last row in part scrolls to it once', async () => {
    const m = await mount();
    const at = point(m, 9, 1);
    m.send('pointerdown', at);
    const y = m.place.height - 2;
    const last = rowBeside(m, y);
    for (let i = 0; i < 5; i += 1) {
      m.send('pointermove', { x: at.x + 5 + i, y });
      m.frame();
    }
    expect(m.scroller.scrollTop).toBeGreaterThan(0);
    expect(m.scroller.scrollTop).toBeLessThan(ROW);
    expect(m.ref()).toBe(`B10:B${last}`);
  });

  test('a drag below the window scrolls on, also after a message', async () => {
    const m = await mount();
    m.draft('55');
    const at = point(m, 9, 1);
    m.send('pointerdown', at);
    m.message(47);
    m.frame();
    const tops: number[] = [];
    for (const step of [0, 1, 2, 3]) {
      m.send('pointermove', { x: at.x + step, y: m.place.top + m.place.height + 30 });
      m.frame();
      tops.push(m.scroller.scrollTop);
    }
    expect(tops[0]).toBeGreaterThan(0);
    expect(tops).toEqual([...new Set(tops)].sort((a, b) => a - b));
  });
});

describe('the status strip during a press', () => {
  /**
   * An editor with a status strip above or below the grid, in a layout of a host that keeps no room
   * for a message. Its message has the height `HEIGHT`.
   */
  const HEIGHT = '47px';
  async function withStrip(below = false) {
    const m = await mount();
    m.page.className = 'xlsx-editor';
    const strip = m.page.ownerDocument.createElement('div');
    strip.className = 'xlsx-status-strip';
    // The stylesheet gives the height: here a rule, so the inline style is the hold only.
    const sheet = m.page.ownerDocument.createElement('style');
    const rule = (height: string) => (sheet.textContent = `.xlsx-status-strip{height:${height}}`);
    m.page.prepend(sheet, strip);
    if (below) {
      m.page.append(strip);
      strip.getBoundingClientRect = () => ({ top: m.place.top + m.place.height }) as DOMRect;
    }
    rule('0px');
    const held = () => [strip.hasAttribute('data-held'), strip.style.height];
    return { m, held, strip, message: () => rule(HEIGHT) };
  }
  const down = { buttons: 1 };

  test('it keeps its height until the release', async () => {
    const { m, held, message } = await withStrip();
    m.draft('55');
    const at = point(m, 9, 1);
    m.send('pointerdown', at, down);
    message();
    expect(held()).toEqual([true, '0px']);
    m.send('pointermove', point(m, 11, 1), down);
    expect(held()).toEqual([true, '0px']);
    m.send('pointerup', point(m, 11, 1));
    expect(held()).toEqual([false, '']);
    expect(m.ref()).toBe('B10:B12');
  });

  test('the end row stays in view when the strip takes its room', async () => {
    for (const scrolled of [false, true]) {
      const { m, message } = await withStrip();
      m.draft('55');
      const at = point(m, 18, 1);
      m.send('pointerdown', at, down);
      m.frame();
      message();
      // The user scrolled the end row away during the press: the release does not bring it back.
      if (scrolled) m.scroll(30 * ROW);
      m.frame();
      m.send('pointerup', at);
      m.message(47);
      m.frame();
      if (scrolled) expect(m.scroller.scrollTop).toBe(30 * ROW);
      else {
        expect(m.scroller.scrollTop).toBeGreaterThan(0);
        expect(point(m, 18, 1).y).toBeLessThan(m.place.top + m.place.height);
      }
    }
  });

  test('its message grows away from the grid', async () => {
    for (const below of [false, true]) {
      const { m, strip } = await withStrip(below);
      const at = point(m, 9, 1);
      m.send('pointerdown', at, down);
      expect(strip.getAttribute('data-held')).toBe(below ? 'below' : '');
      m.send('pointerup', at);
      expect(strip.hasAttribute('data-held')).toBe(false);
    }
  });

  test('below the grid, a message moves no cell, and only the last rows make it scroll', async () => {
    // The last row that shows whole, and one that the message does not reach.
    for (const [line, scrolls] of [
      [18, true],
      [9, false],
    ] as const) {
      const { m, held, message } = await withStrip(true);
      m.draft('55');
      const at = point(m, line, 1);
      m.send('pointerdown', at, down);
      message();
      m.frame();
      // While the button is down, every cell stays.
      expect([held(), m.scroller.scrollTop]).toEqual([[true, '0px'], 0]);
      expect(point(m, line, 1)).toEqual(at);
      m.send('pointerup', at);
      expect(held()).toEqual([false, '']);
      m.place.height -= 47;
      flushEditor(m.editor);
      m.frame();
      expect(m.ref()).toBe(`B${line + 1}`);
      expect(contentOf(m, 'B3')).toBe('55');
      m.editor.select({ row: line, col: 1 });
      m.frame();
      if (scrolls) {
        expect(m.scroller.scrollTop).toBeGreaterThan(0);
        // As far as the pressed row needs, and no more.
        expect(m.scroller.scrollTop).toBeLessThanOrEqual(47);
        expect(point(m, line, 1).y + ROW / 2).toBeLessThanOrEqual(m.place.top + m.place.height + 1);
      } else {
        expect(m.scroller.scrollTop).toBe(0);
        expect(point(m, line, 1)).toEqual(at);
      }
    }
  });

  test('below the grid, a later click selects the cell at the place that the user saw', async () => {
    const { m, message } = await withStrip(true);
    // D5 with a draft, Enter, and then the message with no button down.
    m.editor.select({ row: 4, col: 3 });
    m.frame();
    const next = point(m, 4, 4);
    m.key('1');
    (m.host.querySelector('.xlsx-cell-editor') as HTMLTextAreaElement).value = '12.6';
    m.editor.commitEdit('down');
    m.frame();
    message();
    m.place.height -= 47;
    flushEditor(m.editor);
    m.frame();
    m.send('pointerdown', next, down);
    m.send('pointerup', next);
    expect(m.ref()).toBe('E5');
    m.key('9');
    (m.host.querySelector('.xlsx-cell-editor') as HTMLTextAreaElement).value = '9';
    m.editor.commitEdit('down');
    expect(['D5', 'E4', 'E5', 'E6'].map((ref) => contentOf(m, ref))).toEqual([
      '12.6',
      '4',
      '9',
      '6',
    ]);
  });

  for (const end of ['pointercancel', 'a move with no button', 'detach'] as const)
    test(`${end} ends the hold`, async () => {
      const { m, held } = await withStrip();
      const at = point(m, 9, 1);
      m.send('pointerdown', at, down);
      expect(held()[0]).toBe(true);
      if (end === 'detach') m.editor.detach();
      else if (end === 'pointercancel') m.send(end, at);
      else m.send('pointermove', at, { buttons: 0 });
      expect(held()).toEqual([false, '']);
    });

  // A dialog of the host page can take the release. The browser then sends no `pointerup` and no
  // `pointercancel`. The window loses the focus, and the stage loses the capture before the next
  // move.
  test('a lost capture ends the hold and the drag, and changes no cell', async () => {
    const { m, held, message } = await withStrip();
    m.draft('55');
    m.send('pointerdown', point(m, 9, 1), down);
    message();
    m.send('pointermove', point(m, 11, 3), down);
    expect(held()).toEqual([true, '0px']);
    m.send('lostpointercapture', point(m, 11, 3));
    expect(held()).toEqual([false, '']);
    m.send('pointermove', point(m, 14, 3), { buttons: 0 });
    expect(m.ref()).toBe('B10:D12');
    expect(contentOf(m, 'B10')).toBe('10');
    // The next press drags again.
    m.send('pointerdown', point(m, 4, 1), down);
    m.send('pointermove', point(m, 5, 2), down);
    m.send('pointerup', point(m, 5, 2));
    expect(m.ref()).toBe('B5:C6');
  });

  test('a window that loses the focus ends the hold only: a drag with the button down goes on', async () => {
    const { m, held, message } = await withStrip();
    m.draft('55');
    m.send('pointerdown', point(m, 9, 1), down);
    message();
    const win = m.host.ownerDocument.defaultView as unknown as Window;
    const blur = () => win.dispatchEvent(new win.Event('blur'));
    // The blur of an element is not one of the window.
    m.scroller.dispatchEvent(new win.Event('blur') as unknown as Event);
    expect(held()).toEqual([true, '0px']);
    blur();
    expect(held()).toEqual([false, '']);
    m.send('pointermove', point(m, 11, 3), down);
    m.send('pointerup', point(m, 11, 3));
    expect(m.ref()).toBe('B10:D12');
    blur();
    expect(m.ref()).toBe('B10:D12');
  });

  test('a lost capture during a resize drag ends the hold and keeps the size', async () => {
    const { m, held } = await withStrip();
    const head = m.host.querySelector('.xlsx-column-heads [data-col="1"]') as HTMLElement;
    const x = point(m, 9, 1).x + Number.parseFloat(head.style.width) / 2;
    m.send('pointerdown', { x, y: 5 }, down);
    m.send('pointermove', { x: x + 40, y: 5 }, down);
    expect(held()[0]).toBe(true);
    // The capture of another pointer says nothing about this drag.
    m.send('lostpointercapture', { x, y: 5 }, { pointerId: 2, pointerType: 'touch' });
    expect(m.host.querySelector('.xlsx-resize-guide')).not.toBeNull();
    expect(held()[0]).toBe(true);
    m.send('lostpointercapture', { x, y: 5 });
    expect(m.host.querySelector('.xlsx-resize-guide')).toBeNull();
    expect(held()).toEqual([false, '']);
    m.send('pointerup', { x: x + 40, y: 5 });
    expect(m.editor.snapshot().canUndo).toBe(false);
  });

  test('a capture that another pointer or element loses ends no drag', async () => {
    const { m, held } = await withStrip();
    m.send('pointerdown', point(m, 9, 1), down);
    m.send('lostpointercapture', point(m, 9, 1), { pointerId: 2 });
    // The event bubbles from an element inside the stage.
    const W = m.host.ownerDocument.defaultView as unknown as typeof globalThis;
    (m.host.querySelector('.xlsx-cell-editor') as HTMLElement).dispatchEvent(
      new W.PointerEvent('lostpointercapture', { bubbles: true, pointerId: 1 })
    );
    expect(held()[0]).toBe(true);
    m.send('pointermove', point(m, 11, 3), down);
    m.send('pointerup', point(m, 11, 3));
    // A normal release sends the event last.
    m.send('lostpointercapture', point(m, 11, 3));
    expect(m.ref()).toBe('B10:D12');
  });

  test('a tap whose capture the page released still selects', async () => {
    const { m } = await withStrip();
    const touch = { pointerId: 2, pointerType: 'touch' };
    m.send('pointerdown', point(m, 9, 1), touch);
    m.send('lostpointercapture', point(m, 9, 1), touch);
    m.send('pointerup', point(m, 9, 1), touch);
    expect(m.ref()).toBe('B10');
  });

  test('a press that starts no drag holds nothing', async () => {
    const { m, held } = await withStrip();
    m.send('pointerdown', { x: 3, y: 3 }, down);
    expect(m.ref()).toBe('A1:XFD1048576');
    expect(held()).toEqual([false, '']);
    m.send('pointerdown', point(m, 9, 1), { pointerType: 'touch', buttons: 1 });
    expect(held()).toEqual([false, '']);
    // A refused commit keeps the draft and shows its reason at once.
    m.draft('=ROUND(101');
    m.send('pointerdown', point(m, 9, 1), down);
    expect(m.editor.snapshot().editing).toBe(true);
    expect(m.editor.snapshot().refusal?.code).toBe('unreadable-formula');
    expect(held()).toEqual([false, '']);
  });

  test('a press that writes a reference in a formula holds the strip until the release', async () => {
    const { m, held, message } = await withStrip();
    m.draft('=1+');
    m.send('pointerdown', point(m, 9, 1), down);
    message();
    expect(held()).toEqual([true, '0px']);
    m.send('pointermove', point(m, 9, 2), down);
    m.send('pointerup', point(m, 9, 2));
    expect(held()).toEqual([false, '']);
    expect(m.editor.snapshot()).toMatchObject({ editText: '=1+B10:C10', refusal: null });
    expect(m.ref()).toBe('B3');
  });
});
