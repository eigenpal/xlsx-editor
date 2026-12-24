// A smaller grid window keeps the active cell that it showed (`window-keep.ts`). The page is a
// model of the frame of a browser: the scroll events arrive first, then the animation frame
// callbacks run, then the size observers deliver. The scroll container cuts and rounds an offset
// as a browser does. The engine is driven directly, in happy-dom.

import { afterEach, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { Window } from 'happy-dom';
import { buildXlsx, c, row, type FixtureSheet } from '../../../../../scripts/fixtures/builder.ts';
import { createXlsxEditor, type XlsxEditorInstance } from '../index.ts';
import { AxisIndex } from '../../layout/axis.ts';
import type { FontSource, SheetGeometry } from '../../layout/index.ts';
import { heldClient, noteWindow, windowKeeper, type KeptView } from '../window-keep.ts';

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

const editors: XlsxEditorInstance[] = [];
afterEach(() => {
  for (const editor of editors.splice(0)) editor.destroy();
});

const WIDE = { width: 1280, height: 640 };
const NARROW = { width: 390, height: 640 };

/** A sheet with a formula in I26, so it shows at 1280 by 640 with no scroll. */
const DATA: FixtureSheet = {
  name: 'S',
  rows: row(1, [c('A1', 1)]) + row(26, [c('I26', 12, { f: 'A1*12' })]) + row(60, [c('Z60', 1)]),
};

type Page = Awaited<ReturnType<typeof page>>;

async function page(sheets: readonly FixtureSheet[] = [DATA], size = WIDE, shadow = false) {
  const win = new Window();
  const frames = new Map<number, () => void>();
  let ids = 0;
  // The grid has an observer, and so do the marks in the text of an open formula.
  const observers = new Set<() => void>();
  Object.assign(win, {
    ResizeObserver: class {
      readonly #run: () => void;
      constructor(run: () => void) {
        this.#run = run;
      }
      observe() {
        observers.add(this.#run);
      }
      disconnect() {
        observers.delete(this.#run);
      }
    },
    requestAnimationFrame: (run: () => void) => (frames.set(++ids, run), ids),
    cancelAnimationFrame: (id: number) => frames.delete(id),
  });
  const doc = win.document as unknown as Document;
  const host = doc.createElement('div');
  if (shadow) {
    const outer = doc.createElement('div');
    doc.body.append(outer);
    outer.attachShadow({ mode: 'open' }).append(host);
  } else doc.body.append(host);
  const editor = createXlsxEditor({ fonts: FONTS });
  editors.push(editor);
  editor.attach(host);
  const find = <T extends HTMLElement>(name: string) => host.querySelector<T>(`.xlsx-${name}`)!;
  const scroller = find('scroller');
  const extent = find('extent');
  const now = { ...size };
  const at = { left: 0, top: 0 };
  let scrolled = false;
  let writes = 0;
  // What the browser lays out after each frame.
  const laid: (() => void)[] = [];
  const px = (v: string) => parseFloat(v || '0');
  const offset = (axis: 'left' | 'top', side: 'width' | 'height') => ({
    get: () => at[axis],
    set: (value: number) => {
      const most = Math.max(0, px(extent.style[side]) - now[side]);
      const next = Math.round(Math.max(0, Math.min(value, most)));
      writes += 1;
      if (next !== at[axis]) scrolled = true;
      at[axis] = next;
    },
  });
  Object.defineProperties(scroller, {
    clientWidth: { get: () => now.width },
    clientHeight: { get: () => now.height },
    scrollLeft: offset('left', 'width'),
    scrollTop: offset('top', 'height'),
  });
  /** Run frames until the page is idle, and return how many painted. */
  const settle = (): number => {
    let painted = 0;
    for (let turn = 0; turn < 20; turn += 1) {
      if (scrolled) {
        scrolled = false;
        scroller.dispatchEvent(new win.Event('scroll') as unknown as Event);
      }
      const due = [...frames.values()];
      if (due.length === 0) return painted;
      frames.clear();
      painted += due.length;
      for (const run of due) run();
      for (const run of laid) run();
    }
    throw new Error('the page does not settle');
  };
  await editor.load(buildXlsx({ sheets }));
  settle();
  writes = 0;
  return {
    editor,
    at,
    settle,
    find,
    writes: () => writes,
    size: () => now,
    laid,
    scroll: (left: number, top: number) => {
      scroller.scrollLeft = left;
      scroller.scrollTop = top;
      settle();
    },
    resize: (to: { width: number; height: number }) => {
      Object.assign(now, to);
      for (const run of [...observers]) run();
      return settle();
    },
    key: (el: HTMLElement, k: string) =>
      el.dispatchEvent(
        new win.KeyboardEvent('keydown', {
          key: k,
          bubbles: true,
          cancelable: true,
        }) as unknown as Event
      ),
    /** Whether the whole active cell lies in the grid area, within one pixel. */
    whole: () => {
      const cell = host.querySelector<HTMLElement>('.xlsx-active-cell');
      if (!cell) return false;
      const grid = cell.parentElement!.style;
      const [x, y] = [px(cell.style.left), px(cell.style.top)];
      return (
        x >= -1 &&
        y >= -1 &&
        x + px(cell.style.width) <= px(grid.width) + 1 &&
        y + px(cell.style.height) <= px(grid.height) + 1
      );
    },
  };
}

/**
 * The field of an open edit as a browser sizes it from `editor.css`: `field-sizing: content`, a
 * border of 2 pixels, a padding of 3 by 1, and `min-width` over `max-width`. A character is 7
 * pixels wide and a line 17.6 high. happy-dom lays nothing out.
 */
function fieldModel(p: Page, dir: 'ltr' | 'rtl' = 'ltr') {
  const input = p.find<HTMLTextAreaElement>('cell-editor');
  const px = (v: string, none = 0) => (v ? parseFloat(v) : none);
  const s = input.style;
  Object.assign(s, { lineHeight: '17.6px', paddingLeft: '3px', paddingRight: '3px' });
  s.direction = dir;
  const lines = () => input.value.split('\n');
  const content = {
    x: () => Math.max(...lines().map((line) => line.length * 7)) + 6,
    y: () => lines().length * 17.6 + 2,
  };
  const outer = {
    x: () => Math.max(px(s.minWidth), Math.min(content.x() + 4, px(s.maxWidth, p.size().width))),
    y: () => Math.max(px(s.minHeight), Math.min(content.y() + 4, px(s.maxHeight, Infinity))),
  };
  const inner = (axis: 'x' | 'y') => outer[axis]() - 4;
  const all = (axis: 'x' | 'y') => Math.max(inner(axis), content[axis]());
  const kept = { x: 0, y: 0 };
  const at = (axis: 'x' | 'y') => {
    const most = all(axis) - inner(axis);
    const back = axis === 'x' && dir === 'rtl';
    kept[axis] = back
      ? Math.max(-most, Math.min(kept[axis], 0))
      : Math.max(0, Math.min(kept[axis], most));
    return kept[axis];
  };
  // The layout of each frame cuts the scroll of the field, also while the field is not seen.
  p.laid.push(() => void [at('x'), at('y')]);
  const size = (of: () => number) => ({ get: () => Math.round(of()) });
  Object.defineProperties(input, {
    offsetWidth: size(outer.x),
    offsetHeight: size(outer.y),
    clientWidth: size(() => inner('x')),
    clientHeight: size(() => inner('y')),
    scrollWidth: size(() => all('x')),
    scrollHeight: size(() => all('y')),
    scrollLeft: { get: () => at('x'), set: (value: number) => (kept.x = value) },
    scrollTop: { get: () => at('y'), set: (value: number) => (kept.y = value) },
  });
  const context: unknown = new Proxy(
    { measureText: (line: string) => ({ width: line.length * 7 }) } as Record<string, unknown>,
    { get: (own, name: string) => own[name] ?? (() => context), set: () => true }
  );
  const canvas = input.ownerDocument.createElement('canvas');
  Object.getPrototypeOf(canvas).getContext = () => context;

  /** The caret in the stage, in pixels: its left edge, and the top and the end of its line. */
  const caret = () => {
    const before = input.value.slice(0, input.selectionStart).split('\n');
    const top = px(s.top) + 3 + (before.length - 1) * 17.6 - at('y');
    return { x: px(s.left) + 5 + before.at(-1)!.length * 7 - at('x'), top, end: top + 17.6 };
  };
  return {
    input,
    caret,
    left: () => px(s.left),
    right: () => px(s.left) + outer.x(),
    bottom: () => px(s.top) + outer.y(),
    hidden: () => all('x') - inner('x'),
    /** Whether the field ends in the window and shows its caret, each within one pixel. */
    shown: () => {
      const { x, top, end } = caret();
      const { width, height } = p.size();
      return (
        x >= px(s.left) + 1 &&
        x <= Math.min(px(s.left) + outer.x() - 1, width) &&
        top >= px(s.top) - 1 &&
        end <= Math.min(px(s.top) + outer.y(), height) + 1 &&
        px(s.left) + outer.x() <= width + 1
      );
    },
    /** Set the text with the caret at its end, as an edit that was open before the change. */
    hold: (text: string) => {
      input.value = text;
      input.setSelectionRange(text.length, text.length);
    },
    /** Type `text` at the end: the browser scrolls the field to the caret, then sends `input`. */
    type: (text: string): number => {
      let painted = 0;
      for (const char of text) {
        input.value += char;
        input.setSelectionRange(input.value.length, input.value.length);
        const line = lines().at(-1)!.length * 7 + 6;
        if (line - at('x') > inner('x')) kept.x = line - inner('x');
        if (content.y() - at('y') > inner('y')) kept.y = content.y() - inner('y');
        input.dispatchEvent(new input.ownerDocument.defaultView!.Event('input'));
        painted += p.settle();
      }
      return painted;
    },
  };
}

describe('the field of an open edit', () => {
  const FROZEN_AB =
    '<pane xSplit="2" topLeftCell="C1" activePane="topRight" state="frozen"/>' +
    '<selection pane="topRight" activeCell="C1" sqref="C1"/>';
  const sheet = (over: Partial<FixtureSheet>): FixtureSheet => ({
    ...DATA,
    headings: true,
    ...over,
  });
  const wideC = '<cols><col min="3" max="3" width="60" customWidth="1"/></cols>';
  const CASES: [string, FixtureSheet, string][] = [
    ['a cell at the end of the window', sheet({}), 'I26'],
    ['a merged title', sheet({ merges: ['B2:I2'] }), 'B2'],
    [
      'a merged range in frozen and other columns',
      sheet({ merges: ['B2:I2'], viewChildren: FROZEN_AB }),
      'B2',
    ],
    ['a wide column', sheet({ cols: wideC }), 'C2'],
    ['a wide column past frozen columns', sheet({ cols: wideC, viewChildren: FROZEN_AB }), 'C2'],
    ['the second frozen column', sheet({ viewChildren: FROZEN_AB }), 'B5'],
    ['a cell past frozen columns', sheet({ viewChildren: FROZEN_AB }), 'I26'],
  ];
  const edit = async (from: FixtureSheet, ref: string, size = WIDE, dir?: 'rtl') => {
    const p = await page([from], size);
    const field = fieldModel(p, dir);
    p.editor.selectReference(ref);
    p.settle();
    p.key(p.find('scroller'), 'F2');
    p.settle();
    return { p, field };
  };

  test.each(CASES)('keeps its caret in a narrower window: %s', async (_name, from, ref) => {
    for (const length of [2, 55, 67]) {
      const { p, field } = await edit(from, ref);
      field.hold('x'.repeat(length));
      p.settle();
      for (const width of [900, 520, 390, 320]) {
        p.resize({ width, height: 640 });
        expect(field.shown()).toBe(true);
        expect(field.right()).toBeLessThanOrEqual(width + 0.01);
      }
      expect(field.input.value).toBe('x'.repeat(length));
    }
  });

  test.each(CASES)(
    'keeps its caret while text grows, with no new size: %s',
    async (_name, from, ref) => {
      const { p, field } = await edit(from, ref, NARROW);
      expect(field.shown()).toBe(true);
      for (let i = 0; i < 70; i += 1) {
        field.type('x');
        expect(field.shown()).toBe(true);
      }
      // The body gave all the room that it has, and the headings and frozen columns stay.
      expect(field.right()).toBeCloseTo(390, 0);
      expect(field.left()).toBeGreaterThanOrEqual(parseFloat(p.find('grid').style.left) - 1);
      expect(p.find('stage').scrollLeft).toBe(0);
    }
  );

  test('takes room from the grid only for text that does not fit', async () => {
    const { p, field } = await edit(sheet({}), 'I26');
    p.resize(NARROW);
    const left = p.at.left;
    field.hold('');
    field.type('12');
    expect(p.at.left).toBe(left);
    field.type('=SUM(A1:A9)*12');
    expect(p.at.left).toBeGreaterThan(left);
    expect(field.hidden()).toBe(0);
    expect(field.shown()).toBe(true);
    // The text now takes the whole body: more of it moves nothing and paints nothing.
    field.type('x'.repeat(60));
    const full = p.at.left;
    expect(field.type('x'.repeat(10))).toBe(0);
    expect(p.at.left).toBe(full);
    expect(p.editor.snapshot().editText).toBe(field.input.value);
  });

  test('an edit that opens with long text shows its caret', async () => {
    const long = '=' + 'A1+'.repeat(20) + 'A1';
    const from = sheet({ rows: row(26, [c('I26', 12, { f: long.slice(1) })]) });
    const { p, field } = await edit(from, 'I26', NARROW);
    expect(field.input.value).toBe(long);
    expect(field.shown()).toBe(true);
    expect(p.at.left).toBeGreaterThan(0);
  });

  test('a user who scrolls the edit to the end of the window keeps that scroll', async () => {
    const { p, field } = await edit(sheet({}), 'I26', { width: 500, height: 640 });
    field.type('x'.repeat(30));
    expect(field.hidden()).toBe(0);
    const start = p.at.left;
    p.scroll(start - 60, 0);
    expect(p.at.left).toBe(start - 60);
    expect(field.shown()).toBe(true);
    expect(field.right()).toBeLessThanOrEqual(500.01);
    expect(field.hidden()).toBeGreaterThan(0);
    // The next key asks for the room again.
    field.type('x');
    expect(field.hidden()).toBe(0);
  });

  test.each(CASES)(
    'shows its caret again after a scroll away and back: %s',
    async (_n, from, ref) => {
      const { p, field } = await edit(from, ref, NARROW);
      field.type('x'.repeat(67));
      const { input } = field;
      const [left, scrolled, caret] = [p.at.left, input.scrollLeft, field.caret()];
      expect(field.shown()).toBe(true);
      expect(scrolled).toBeGreaterThan(0);
      p.scroll(left, 1200);
      expect(input.hasAttribute('data-offscreen')).toBe(true);
      // The unseen field is wider, so the browser cut its scroll.
      expect(input.scrollLeft).toBeLessThan(scrolled);
      p.scroll(left, 0);
      expect(input.hasAttribute('data-offscreen')).toBe(false);
      expect(field.shown()).toBe(true);
      expect(field.caret()).toEqual(caret);
      expect(input.scrollLeft).toBe(scrolled);
      expect(p.at).toEqual({ left, top: 0 });
    }
  );

  test('a scroll that keeps the edit in the window moves neither its text nor its selection', async () => {
    const { p, field } = await edit(sheet({ viewChildren: FROZEN_AB }), 'B5', NARROW);
    field.type('x'.repeat(67));
    const { input } = field;
    // The user looks at the middle of the text, with a backward selection there.
    input.setSelectionRange(20, 30, 'backward');
    input.scrollLeft = 90;
    const state = () => [
      input.scrollLeft,
      input.selectionStart,
      input.selectionEnd,
      input.selectionDirection,
      input.value.length,
    ];
    const before = state();
    for (const [x, y] of [
      [0, 40],
      [200, 40],
      [200, 0],
      [0, 0],
    ] as const) {
      p.scroll(x, y);
      expect(input.hasAttribute('data-offscreen')).toBe(false);
      expect(state()).toEqual(before);
    }
    // Away and back keeps the selection too, with its moving end in view.
    p.scroll(0, 1200);
    p.scroll(0, 0);
    expect(state().slice(1)).toEqual(before.slice(1));
    expect(field.shown()).toBe(true);
    expect(input.ownerDocument.activeElement).toBe(input);
  });

  test('keeps the caret line of many lines in a shorter window, and while lines are added', async () => {
    const { p, field } = await edit(sheet({}), 'B10');
    field.hold(Array(8).fill('line').join('\n'));
    p.settle();
    for (const height of [400, 200, 130]) {
      p.resize({ width: 1280, height });
      expect(field.shown()).toBe(true);
      expect(field.bottom()).toBeLessThanOrEqual(height + 1);
    }
    const q = await edit(sheet({}), 'B24');
    for (let i = 0; i < 12; i += 1) {
      q.field.type('\nx');
      expect(q.field.shown()).toBe(true);
    }
    expect(q.p.at.top).toBeGreaterThan(0);
  });

  test('one line in the last row moves no row, though its field is higher than the row', async () => {
    const { p, field } = await edit(sheet({}), 'I26', { width: 1280, height: 540 });
    const top = p.at.top;
    field.type('123');
    expect(p.at.top).toBe(top);
  });

  test('scrolls text that runs from right to left to its caret', async () => {
    const { p, field } = await edit(sheet({}), 'I26', WIDE, 'rtl');
    field.hold('\u05d0'.repeat(67));
    p.settle();
    p.resize(NARROW);
    expect(field.hidden()).toBeGreaterThan(0);
    expect(field.input.scrollLeft).toBeCloseTo(-field.hidden(), 0);
  });

  test('shows the caret in a shadow root', async () => {
    const p = await page([sheet({})], WIDE, true);
    const field = fieldModel(p);
    p.editor.selectReference('I26');
    p.settle();
    p.key(p.find('scroller'), 'F2');
    field.hold('x'.repeat(67));
    p.settle();
    p.resize(NARROW);
    expect(field.shown()).toBe(true);
    field.type('xx');
    expect(field.shown()).toBe(true);
  });
});

describe('a grid window that gets smaller', () => {
  test('keeps the active cell in a narrower window, and settles', async () => {
    const p = await page();
    p.editor.selectReference('A1');
    p.editor.selectReference('I26');
    p.settle();
    expect(p.at).toEqual({ left: 0, top: 0 });
    // One paint for the size, and one for the scroll event of the container.
    expect(p.resize(NARROW)).toBeLessThanOrEqual(2);
    expect(p.whole()).toBe(true);
    expect(p.at.left).toBeGreaterThan(0);
    expect(p.at.top).toBe(0);
    expect(p.writes()).toBeLessThanOrEqual(2);
    expect(p.editor.snapshot().selectionRef).toBe('I26');
    // The same size again moves nothing.
    const left = p.at.left;
    p.resize(NARROW);
    expect(p.at.left).toBe(left);
  });

  test('keeps the active cell in a shorter window, and moves only that axis', async () => {
    const p = await page();
    p.editor.selectReference('I26');
    p.settle();
    p.resize({ width: 1280, height: 300 });
    expect(p.whole()).toBe(true);
    expect(p.at.top).toBeGreaterThan(0);
    expect(p.at.left).toBe(0);
  });

  test('keeps an open edit in the window, with its text, its caret, and the keyboard', async () => {
    const p = await page();
    p.editor.selectReference('I26');
    p.settle();
    p.key(p.find('scroller'), 'F2');
    const input = p.find<HTMLTextAreaElement>('cell-editor');
    input.value = '=A1*125';
    input.dispatchEvent(new input.ownerDocument.defaultView!.Event('input'));
    input.setSelectionRange(3, 5);
    p.settle();
    p.resize({ width: 390, height: 300 });
    expect(p.whole()).toBe(true);
    expect(input.hasAttribute('data-offscreen')).toBe(false);
    expect(parseFloat(input.style.left)).toBeLessThan(390);
    expect(input.ownerDocument.activeElement).toBe(input);
    expect([input.value, input.selectionStart, input.selectionEnd]).toEqual(['=A1*125', 3, 5]);
    expect(p.editor.snapshot().editing).toBe(true);
    expect(p.editor.snapshot().canUndo).toBe(false);
  });

  test('follows a window that narrows in small steps', async () => {
    const p = await page();
    p.editor.selectReference('I26');
    p.settle();
    for (let width = 1277; width > 120; width -= 7) {
      p.resize({ width, height: 640 });
      expect(p.whole()).toBe(true);
    }
  });

  test('leaves the scroll of a user who moved away from the active cell or the edit', async () => {
    const p = await page();
    p.editor.selectReference('I26');
    p.settle();
    p.key(p.find('scroller'), 'F2');
    p.scroll(0, 900);
    const top = p.at.top;
    expect(top).toBe(900);
    p.resize({ width: 390, height: 300 });
    expect(p.at).toEqual({ left: 0, top });
    expect(p.find('cell-editor').hasAttribute('data-offscreen')).toBe(true);
  });

  test('leaves the scroll when the cell still shows, and when the window grows', async () => {
    const p = await page();
    p.editor.selectReference('I26');
    p.settle();
    p.scroll(200, 100);
    p.resize({ width: 1100, height: 600 });
    expect(p.at).toEqual({ left: 200, top: 100 });
    p.resize(WIDE);
    expect(p.at).toEqual({ left: 200, top: 100 });
  });

  test('keeps the cell of a container that hides and shows again smaller', async () => {
    const p = await page();
    p.editor.selectReference('I26');
    p.settle();
    p.resize({ width: 0, height: 0 });
    p.resize(WIDE);
    expect(p.at).toEqual({ left: 0, top: 0 });
    p.resize({ width: 0, height: 0 });
    p.resize(NARROW);
    expect(p.whole()).toBe(true);
  });

  test('keeps the cell of a sheet that shows again in a smaller window', async () => {
    const p = await page([DATA, { name: 'T', rows: row(1, [c('A1', 1)]) }]);
    p.editor.selectReference('I26');
    p.settle();
    p.editor.setActiveSheet(1);
    p.settle();
    p.resize(NARROW);
    expect(p.at.left).toBe(0);
    p.editor.setActiveSheet(0);
    p.settle();
    expect(p.whole()).toBe(true);
  });

  test('decides with the new rows when an edit and a new size share a paint', async () => {
    const p = await page();
    p.editor.selectReference('I26');
    p.settle();
    // A taller row 2 moves row 26 down in the same frame.
    expect(p.editor.setRowHeight(1, 1, 60).ok).toBe(true);
    p.resize({ width: 1280, height: 560 });
    expect(p.whole()).toBe(true);
  });

  test('keeps the whole of a merged active cell that fits', async () => {
    const p = await page([{ ...DATA, merges: ['H26:I27'] }]);
    p.editor.selectReference('H26');
    p.settle();
    p.resize({ width: 390, height: 300 });
    expect(p.whole()).toBe(true);
  });

  test('scrolls only the body past frozen panes', async () => {
    const frozen: FixtureSheet = {
      ...DATA,
      viewChildren:
        '<pane xSplit="1" ySplit="2" topLeftCell="B3" activePane="bottomRight" state="frozen"/>',
    };
    const p = await page([frozen]);
    p.editor.selectReference('I26');
    p.settle();
    p.resize({ width: 390, height: 300 });
    expect(p.whole()).toBe(true);
    expect(p.at.left).toBeGreaterThan(0);
    // A cell of the frozen row scrolls neither axis when it still shows.
    const q = await page([frozen]);
    q.editor.selectReference('A1');
    q.settle();
    q.scroll(300, 400);
    q.resize({ width: 390, height: 300 });
    expect(q.at).toEqual({ left: 300, top: 400 });
  });
});

describe('a footer that grows when a selection gets totals', () => {
  // Rows of 20 pixels. Row 27 ends at 540, so the last 17 pixels of the window show row 28.
  const TALL = 557;
  const SHORT = 524;
  const numbers = (over: Partial<FixtureSheet> = {}): FixtureSheet => ({
    name: 'S',
    rows: Array.from({ length: 60 }, (_, i) => row(i + 1, [c(`A${i + 1}`, i + 1)])).join(''),
    ...over,
  });
  const frozen = (rows: number) =>
    `<pane ySplit="${rows}" topLeftCell="A${rows + 1}" activePane="bottomLeft" state="frozen"/>`;

  /** A page whose footer takes 33 pixels of the grid while a selection has totals. */
  async function ledger(sheet = numbers(), grows = true) {
    const p = await page([sheet], { width: 390, height: TALL });
    p.editor.subscribe(() => {
      p.size().height = grows && p.editor.snapshot().selectionTotals ? SHORT : TALL;
    });
    const stage = p.find('stage');
    const W = stage.ownerDocument.defaultView!;
    return {
      ...p,
      select: (ref: string) => {
        p.editor.selectReference(ref);
        p.settle();
      },
      press: (key: string, shiftKey = true) => {
        const init = { key, shiftKey, bubbles: true, cancelable: true };
        const event = new W.KeyboardEvent('keydown', init) as unknown as Event;
        p.find('scroller').dispatchEvent(event);
        return p.settle();
      },
      pointer: (type: 'down' | 'move' | 'up' | 'cancel', y: number, shiftKey = false, x = 20) => {
        const init = { bubbles: true, button: 0, pointerId: 1, clientX: x, clientY: y, shiftKey };
        stage.dispatchEvent(new W.PointerEvent(`pointer${type}`, init));
        return p.settle();
      },
      ref: () => p.editor.snapshot().selectionRef,
      /** Whether the whole of a row (1-based) shows, within one pixel, under `band` frozen rows. */
      row: (n: number, band = 0) => {
        const top = (n - 1) * 20 - p.at.top;
        return top >= band * 20 - 1 && top + 20 <= p.size().height + 1;
      },
    };
  }

  test('shows the new row of a selection that Shift+ArrowDown extends', async () => {
    const p = await ledger();
    p.select('A27');
    expect(p.at.top).toBe(0);
    const painted = p.press('ArrowDown');
    expect(p.ref()).toBe('A27:A28');
    expect(p.size().height).toBe(SHORT);
    expect([p.row(27), p.row(28)]).toEqual([true, true]);
    // The least scroll that shows the row, and no more paints after it.
    expect(p.at.top).toBe(28 * 20 - SHORT);
    expect(painted).toBeLessThanOrEqual(2);
    expect(p.resize(p.size())).toBe(1);
    expect(p.at.top).toBe(28 * 20 - SHORT);
    p.press('ArrowDown');
    expect([p.ref(), p.row(29)]).toEqual(['A27:A29', true]);
    // One cell again: the footer gives its room back, and the scroll stays.
    const top = p.at.top;
    p.press('ArrowUp');
    p.press('ArrowUp');
    expect([p.ref(), p.size().height, p.at.top]).toEqual(['A27', TALL, top]);
  });

  test('shows the moving corner when the footer grows after the paint', async () => {
    const p = await page([numbers()], { width: 390, height: TALL });
    p.editor.select({ row: 26, col: 0 }, { row: 27, col: 0 });
    p.settle();
    p.resize({ width: 390, height: SHORT });
    expect(p.at.top).toBe(28 * 20 - SHORT);
  });

  test('a reverse selection shows its moving corner, and the active cell when both fit', async () => {
    const p = await ledger();
    p.select('A27');
    p.press('ArrowUp');
    expect([p.ref(), p.row(26), p.row(27)]).toEqual(['A26:A27', true, true]);
    // The corner goes to the first row. A footer that then grows more never hides it to show the
    // active cell.
    const q = await page([numbers()], { width: 390, height: TALL });
    q.editor.select({ row: 26, col: 0 }, { row: 0, col: 0 });
    q.settle();
    q.resize({ width: 390, height: SHORT });
    expect(q.at.top).toBe(0);
    q.editor.select({ row: 26, col: 0 }, { row: 1, col: 0 });
    q.settle();
    q.resize({ width: 390, height: SHORT - 14 });
    // Row 2 can go to the top edge and no further.
    expect(q.at.top).toBe(20);
  });

  test('a cell that Enter, Tab, or a typed reference moved to stays before the far corner', async () => {
    const p = await page([numbers()], { width: 390, height: TALL });
    p.editor.selectReference('A1:A27');
    p.settle();
    p.resize({ width: 390, height: SHORT });
    expect(p.at.top).toBe(0);
    const q = await ledger();
    q.select('A1:A27');
    q.press('Enter', false);
    q.press('F2', false);
    expect(q.at.top).toBe(0);
    q.press('Escape', false);
    expect([q.ref(), q.at.top]).toEqual(['A1:A27', 0]);
  });

  test('leaves the scroll of a user who moved away from the selection', async () => {
    const p = await page([numbers()], { width: 390, height: TALL });
    p.editor.select({ row: 26, col: 0 }, { row: 27, col: 0 });
    p.settle();
    p.scroll(0, 700);
    p.resize({ width: 390, height: SHORT });
    expect(p.at.top).toBe(700);
    // Only the active cell shows: the corner far under it stays away.
    const q = await page([numbers()], { width: 390, height: TALL });
    q.editor.select({ row: 4, col: 0 }, { row: 49, col: 0 });
    q.settle();
    q.scroll(0, 0);
    q.resize({ width: 390, height: SHORT });
    expect(q.at.top).toBe(0);
  });

  test('scrolls the body under frozen rows, and never for a corner in them', async () => {
    const p = await ledger(numbers({ viewChildren: frozen(2) }));
    p.select('A27');
    p.press('ArrowDown');
    expect([p.row(27, 2), p.row(28, 2)]).toEqual([true, true]);
    const q = await page([numbers({ viewChildren: frozen(2) })], { width: 390, height: TALL });
    q.editor.select({ row: 9, col: 0 }, { row: 0, col: 0 });
    q.settle();
    q.scroll(0, 40);
    q.resize({ width: 390, height: SHORT });
    expect(q.at.top).toBe(40);
  });

  test('shows the whole of a merged range that the corner enters', async () => {
    const p = await ledger(numbers({ merges: ['A28:A29'] }));
    p.select('A27');
    p.press('ArrowDown');
    expect([p.ref(), p.row(27), p.row(28), p.row(29)]).toEqual(['A27:A29', true, true, true]);
  });

  test('keeps the moving column in a narrower window', async () => {
    const p = await page([DATA]);
    p.editor.select({ row: 1, col: 1 }, { row: 1, col: 8 });
    p.settle();
    p.resize(NARROW);
    // Nine columns of 61 pixels end at the edge of the window.
    expect(p.at.left).toBe(9 * 61 - NARROW.width);
  });

  test('a drag to the last row selects no more rows, and shows its corner at the release', async () => {
    for (const end of ['up', 'cancel'] as const) {
      const p = await ledger();
      p.pointer('down', 530);
      expect(p.ref()).toBe('A27');
      p.pointer('move', 545);
      expect(p.ref()).toBe('A27:A28');
      expect(p.size().height).toBe(SHORT);
      // The footer is under the pointer now. A small move in the same row keeps the selection.
      const top = p.at.top;
      for (const y of [546, 547, 548, 547, 546]) p.pointer('move', y);
      expect([p.ref(), p.at.top]).toEqual(['A27:A28', top]);
      p.pointer(end, 546);
      expect([p.ref(), p.row(27), p.row(28)]).toEqual(['A27:A28', true, true]);
      expect(p.at.top).toBe(28 * 20 - SHORT);
      // The drag is over: a later size keeps the corner at once, and a move selects nothing.
      p.pointer('move', 300);
      expect(p.ref()).toBe('A27:A28');
      p.resize({ width: 390, height: 400 });
      expect(p.row(28)).toBe(true);
    }
  });

  test.each([
    [450, 20],
    [10, 20],
    [190, 7],
    [510, 1],
    [510, 10],
  ])('a drag from y %i in steps of %i ends on the row under the pointer', async (from, by) => {
    const p = await ledger();
    p.pointer('down', from);
    for (let y = from + by; y < 550; y += by) p.pointer('move', y);
    p.pointer('move', 550);
    // The window before the drag shows all but 3 pixels of row 28.
    expect([p.ref(), p.at.top]).toEqual([`A${Math.floor(from / 20) + 1}:A28`, 3]);
    p.pointer('up', 550);
    const { selectionRef, selectionTotals: totals } = p.editor.snapshot();
    expect([selectionRef, p.row(28)]).toEqual([`A${Math.floor(from / 20) + 1}:A28`, true]);
    if (from === 450) expect(totals).toMatchObject({ sum: 153, count: 6 });
  });

  test.each([60, 5])(
    'a drag selects the same with a footer that keeps its size, x %i',
    async (x) => {
      // With headings, x 5 is a row heading. The path also leaves the grid, and comes back.
      const path = [465, 480, 500, 520, 535, 545, 556, 565, 580, 550, 530, 400, 545, 556];
      const refs = async (grows: boolean) => {
        const p = await ledger(numbers({ headings: true }), grows);
        p.pointer('down', 450, false, x);
        const out = path.map((y) => {
          p.pointer('move', y, false, x);
          return [p.ref(), p.at.top];
        });
        p.pointer('up', 556, false, x);
        return [...out, p.ref()];
      };
      expect(await refs(true)).toEqual(await refs(false));
    }
  );

  test('a drag up and a Shift press in the last row show their corner at the release', async () => {
    const p = await ledger();
    p.pointer('down', 530);
    p.pointer('move', 510);
    p.pointer('up', 510);
    expect([p.ref(), p.row(26), p.row(27)]).toEqual(['A26:A27', true, true]);
    const q = await ledger();
    q.select('A20');
    q.pointer('down', 545, true);
    q.pointer('up', 545, true);
    expect([q.ref(), q.row(20), q.row(28)]).toEqual(['A20:A28', true, true]);
  });

  test('a press that changes no size paints nothing at its release', async () => {
    const p = await ledger();
    p.pointer('down', 100);
    expect(p.pointer('up', 100)).toBe(0);
  });
});

describe('the keeper of a window', () => {
  // Columns of 50 points and rows of 10, at one pixel for each point.
  const geometry = {
    columns: new AxisIndex(16_384, 50, []),
    rows: new AxisIndex(1_048_576, 10, []),
  } as unknown as SheetGeometry;
  const map = (cols = 0) => ({ geometry, frozen: { rows: 0, cols, firstRow: 0, firstCol: 0 } });
  const cells = (first: number, last = first) => ({
    start: { row: 0, col: first },
    end: { row: 0, col: last },
  });
  /** The scroll after a window of `from` points narrows to `to`. */
  const narrowed = (from: number, to: number, scrollX: number, range = cells(8), cols = 0) => {
    const view: KeptView = { scrollX, scrollY: 0, pendingTopLeft: null };
    noteWindow(view, map(cols), { width: from, height: 100 }, from, 100);
    windowKeeper(view, range, { width: to, height: 100 }, 1)?.(map(cols), to, 100);
    return view.scrollX;
  };

  test('a drag holds the window up to the place where it ended', () => {
    const client = { width: 500, height: 367 };
    const painted = { x: { client: 500, size: 500 }, y: { client: 400, size: 400 } };
    const held = (moved: number, now = client) => {
      const { height, held } = heldClient({ painted }, now, { x: 0, y: moved });
      return [height, held];
    };
    // The footer took 33 pixels: the grid did not move.
    expect(held(0)).toEqual([400, true]);
    // A message above took them, also when the page rounds its place.
    expect(held(33)).toEqual([367, false]);
    expect(held(32.4)).toEqual([367, false]);
    // A message took 20 and the footer 13.
    expect(held(20)).toEqual([380, true]);
    // The grid moved up, or it is larger now: no more than the last window.
    expect(held(-20)).toEqual([400, true]);
    expect(held(0, { width: 500, height: 450 })).toEqual([450, false]);
    // A panel at the side does the same across.
    expect(heldClient({ painted }, { width: 300, height: 400 }, { x: 200, y: 0 })).toEqual({
      width: 300,
      height: 400,
      held: false,
    });
    expect(heldClient({}, client, { x: 0, y: 0 })).toEqual({ ...client, held: false });
  });

  test('does nothing before a first paint, and for a window that is not smaller', () => {
    const view: KeptView = { scrollX: 0, scrollY: 0, pendingTopLeft: null };
    expect(windowKeeper(view, cells(8), { width: 10, height: 10 }, 1)).toBeNull();
    noteWindow(view, map(), { width: 500, height: 100 }, 500, 100);
    expect(windowKeeper(view, cells(8), { width: 500, height: 100 }, 1)).toBeNull();
    expect(windowKeeper(view, cells(8), { width: 900, height: 200 }, 1)).toBeNull();
  });

  test('moves the least that shows the cell, and brings back a cell that the edge cut', () => {
    expect(narrowed(500, 300, 0)).toBe(150);
    // The window ended inside column I, which starts at 400.
    expect(narrowed(430, 420, 0)).toBe(30);
    // A cell wider than the window starts at its edge.
    expect(narrowed(500, 20, 0)).toBe(400);
  });

  test('a cell out of the window, or less than half a pixel in it, stays out', () => {
    expect(narrowed(400, 300, 0)).toBe(0);
    expect(narrowed(400.4, 300, 0)).toBe(0);
    expect(narrowed(500, 300, 450)).toBe(450);
  });

  test('a merged range that does not fit keeps its first column, and never jumps to its start', () => {
    // B1:M1 starts at 50: its first column shows at each width.
    expect(narrowed(500, 300, 0, cells(1, 12))).toBe(0);
    // The window lies in the middle of the range.
    expect(narrowed(500, 300, 200, cells(1, 12))).toBe(200);
    // A range that fits shows whole.
    expect(narrowed(500, 300, 0, cells(7, 9))).toBe(200);
  });

  test('a merged range whose first column is hidden keeps the first column that shows', () => {
    const hidden = {
      columns: new AxisIndex(16_384, 50, [{ first: 5, last: 5, size: 0 }]),
      rows: geometry.rows,
    } as unknown as SheetGeometry;
    const view: KeptView = { scrollX: 0, scrollY: 0, pendingTopLeft: null };
    const at = { geometry: hidden, frozen: map().frozen };
    // F is hidden, so G starts at 250. The range F1:M1 needs 350.
    noteWindow(view, at, { width: 330, height: 100 }, 330, 100);
    windowKeeper(view, cells(5, 12), { width: 260, height: 100 }, 1)?.(at, 260, 100);
    expect(view.scrollX).toBe(40);
  });

  test('the scroll stops at the end of the sheet', () => {
    const last = 16_383;
    const view: KeptView = { scrollX: (last - 3) * 50, scrollY: 0, pendingTopLeft: null };
    noteWindow(view, map(), { width: 200, height: 100 }, 200, 100);
    const field = { naturalWidth: 180, naturalHeight: 10, grown: { x: true, y: false } };
    windowKeeper(view, cells(last), { width: 200, height: 100 }, 1, field)?.(map(), 200, 100);
    expect(view.scrollX).toBe((last - 3) * 50);
  });

  test('a frozen band leaves its own cells alone, and no room leaves the scroll', () => {
    expect(narrowed(500, 300, 40, cells(1), 2)).toBe(40);
    expect(narrowed(500, 300, 0, cells(8), 2)).toBe(150);
    expect(narrowed(500, 100, 0, cells(8), 2)).toBe(0);
  });
});
