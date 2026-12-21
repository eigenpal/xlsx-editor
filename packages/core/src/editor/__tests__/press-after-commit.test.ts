// A press between a commit and the next animation frame (`painted-hit.ts`). A commit drops the
// layout, and the next frame paints the new revision. A press in that gap hit-tests the geometry
// of the last paint, which the user still sees, and selects that cell address with the current
// state: the cell (`x:c/@r`, `CT_Cell`, ECMA-376 Part 1, 18.3.1.4) becomes the active cell of the
// selection (`x:selection/@activeCell`, `CT_Selection`, Part 1, 18.3.1.78). The standard does not
// say when a consumer paints, so these synthetic workbooks hold the timing rule. The next key
// edits that cell, and a save and a reopen keep each value where it was typed.
//
// The animation frames of the window are held, so each test controls when a frame runs. A control
// case presses after the frame runs. The work counters bound a press in the gap to no layout, no
// row height, and no sheet index. A test-only wrapper of the map iterators, and of the cells of a
// sheet index, counts the stored cells that the press reads, such as for the sheet facts: none. So
// its cost does not grow with the sheet. The frame after the press reads none either; the sheet
// facts of an index object that `sheetIndex` did not make read them, which shows that the wrapper
// counts. A sheet
// change, another workbook, a zoom, a number locale change, and a structural edit drop the
// geometry of the last paint, so a press in their gap selects nothing, as before. A scroll also
// waits for the next paint, so a press after a scroll and before the paint selects the cell that
// showed. An undo of a text edit keeps the geometry, and an undo of a structural edit drops it.

import { afterEach, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { Window } from 'happy-dom';
import { buildXlsx, c, row, type FixtureSheet } from '../../../../../scripts/fixtures/builder.ts';
import { createXlsxEditor, type XlsxEditorInstance } from '../index.ts';
import { flushEditor } from './flush-editor.ts';
import { layoutWorkTestRecorder } from '../../layout/sheet-layout.ts';
import { rowHeightTestRecorder } from '../../layout/row-height.ts';
import { sheetIndex, sheetIndexTestRecorder } from '../../store/workbook/sheet-index.ts';
import { parseXmlPart } from '../../store/package/tree.ts';
import { NS } from '../../store/package/namespaces.ts';
import { sheetFacts } from '../sheet-facts.ts';
import { EN_US } from '../../cascade/index.ts';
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

/** The animation frames of a window, held until a test runs them. */
function holdFrames(win: Window) {
  const queue = new Map<number, FrameRequestCallback>();
  let next = 0;
  const w = win as unknown as {
    requestAnimationFrame: (cb: FrameRequestCallback) => number;
    cancelAnimationFrame: (id: number) => void;
  };
  w.requestAnimationFrame = (cb) => {
    next += 1;
    queue.set(next, cb);
    return next;
  };
  w.cancelAnimationFrame = (id) => void queue.delete(id);
  return {
    get pending() {
      return queue.size;
    },
    /** Run the held frames, and the frames that they ask for, up to a bound. */
    run() {
      for (let round = 0; round < 10 && queue.size > 0; round += 1) {
        const due = [...queue.values()];
        queue.clear();
        for (const cb of due) cb(0);
      }
    },
  };
}

/** The stored cells below the window: more than any other map of the run holds. */
const FAR_CELLS = 2000;

/** Rows 1 to 35, each with text in K and L, and stored cells far below the window. */
const ROWS =
  Array.from({ length: 35 }, (_, i) =>
    row(i + 1, [c(`K${i + 1}`, `data-${i + 1}`), c(`L${i + 1}`, `row-${i + 1}`)])
  ).join('') +
  Array.from({ length: FAR_CELLS - 1 }, (_, i) => row(1000 + i, [c(`A${1000 + i}`, i)])).join('') +
  row(60000, [c('A60000', 'far')]);

const SHEET: FixtureSheet = { name: 'S', headings: true, rows: ROWS };
const SECOND: FixtureSheet = { name: 'T', headings: true, rows: row(1, [c('A1', 'second')]) };

async function mount(sheets: readonly FixtureSheet[] = [SHEET]) {
  const win = new Window();
  const frames = holdFrames(win);
  const doc = win.document as unknown as Document;
  const host = doc.createElement('div');
  doc.body.appendChild(host);
  const editor = createXlsxEditor({ fonts: FONTS });
  editors.push(editor);
  editor.attach(host);
  const scroller = host.querySelector('.xlsx-scroller') as HTMLElement;
  Object.defineProperty(scroller, 'clientWidth', { get: () => 1200 });
  Object.defineProperty(scroller, 'clientHeight', { get: () => 400 });
  await editor.load(buildXlsx({ sheets }));
  flushEditor(editor);
  frames.run();
  const input = host.querySelector('.xlsx-cell-editor') as HTMLTextAreaElement;
  return { editor, host, scroller, input, frames };
}

const key = (el: Element, k: string) =>
  el.dispatchEvent(
    new (el.ownerDocument!.defaultView as unknown as typeof globalThis).KeyboardEvent('keydown', {
      key: k,
      bubbles: true,
      cancelable: true,
    })
  );

/** The client point of the middle of a cell, read from the painted headings. */
function cellPoint(host: HTMLElement, rowIndex: number, col: number) {
  const colHead = host.querySelector(`.xlsx-column-heads [data-col="${col}"]`) as HTMLElement;
  const rowHead = host.querySelector(`.xlsx-row-heads [data-row="${rowIndex}"]`) as HTMLElement;
  expect(colHead).not.toBeNull();
  expect(rowHead).not.toBeNull();
  const heads = host.querySelector('.xlsx-column-heads') as HTMLElement;
  const rows = host.querySelector('.xlsx-row-heads') as HTMLElement;
  const n = (v: string) => Number.parseFloat(v);
  return {
    x: n(heads.style.left) + n(colHead.style.left) + n(colHead.style.width) / 2,
    y: n(rows.style.top) + n(rowHead.style.top) + n(rowHead.style.height) / 2,
  };
}

function pointer(host: HTMLElement, type: string, at: { x: number; y: number }) {
  const stage = host.querySelector('.xlsx-stage') as HTMLElement;
  const W = host.ownerDocument.defaultView as unknown as typeof globalThis;
  stage.dispatchEvent(
    new W.PointerEvent(type, {
      bubbles: true,
      cancelable: true,
      button: 0,
      pointerId: 1,
      pointerType: 'mouse',
      clientX: at.x,
      clientY: at.y,
    })
  );
}

const press = (host: HTMLElement, at: { x: number; y: number }) => {
  pointer(host, 'pointerdown', at);
  pointer(host, 'pointerup', at);
};

/** The text of a cell in the accessible rows of the last paint. */
function paintedText(host: HTMLElement, rowIndex: number, col: number): string | null {
  const r = host.querySelector(`.xlsx-a11y-rows [aria-rowindex="${rowIndex + 1}"]`);
  const cell = r?.querySelector(`[aria-colindex="${col + 1}"]`);
  return cell?.textContent ?? null;
}

type MapIterate = (this: Map<unknown, unknown>) => IterableIterator<unknown>;

/**
 * Run `fn`, and count the entries that it reads from each map of at least `FAR_CELLS` entries:
 * the cells of the sheet index. Test-only: it wraps the map iterators of the run, and puts them
 * back after `fn`.
 */
function storedCellsRead(fn: () => void): number {
  let read = 0;
  const restore = [Map.prototype, CELL_VIEW].map((target) => {
    const proto = target as unknown as Record<PropertyKey, MapIterate>;
    const names = ['values', 'keys', 'entries', Symbol.iterator] as const;
    const saved = names.map((n) => proto[n]!);
    const forEach = (target as typeof Map.prototype).forEach;
    names.forEach((n, i) => {
      const raw = saved[i]!;
      proto[n] = function (this: Map<unknown, unknown>) {
        const it = raw.call(this);
        if (this.size < FAR_CELLS) return it;
        return (function* () {
          for (const entry of it) {
            read += 1;
            yield entry;
          }
        })();
      };
    });
    (target as typeof Map.prototype).forEach = function (this: Map<unknown, unknown>, ...args) {
      if (this.size >= FAR_CELLS) read += this.size;
      return forEach.apply(this, args);
    } as typeof forEach;
    return () => {
      names.forEach((n, i) => (proto[n] = saved[i]!));
      (target as typeof Map.prototype).forEach = forEach;
    };
  });
  try {
    fn();
  } finally {
    for (const r of restore) r();
  }
  return read;
}

/** A sheet index of `FAR_CELLS` cells, for the control of `storedCellsRead`. */
function farIndex() {
  const rows = Array.from(
    { length: FAR_CELLS },
    (_, i) => `<row r="${i + 1}"><c r="A${i + 1}"><v>${i}</v></c></row>`
  ).join('');
  const xml = `<worksheet xmlns="${NS.x}"><sheetData>${rows}</sheetData></worksheet>`;
  const parsed = parseXmlPart('/xl/worksheets/sheet9.xml', xml);
  if (!parsed.ok) throw new Error(parsed.reason);
  return sheetIndex(parsed.part);
}
const FAR_INDEX = farIndex();
/** The prototype of the cells of a sheet index, which the wrapper also counts. */
const CELL_VIEW = Object.getPrototypeOf(FAR_INDEX.cells) as object;

/** The work counters that a press in the gap must leave at 0. */
function pressWork() {
  const [layout, heights, index] = [
    layoutWorkTestRecorder(),
    rowHeightTestRecorder(),
    sheetIndexTestRecorder(),
  ];
  for (const r of [layout, heights, index]) r.reset();
  return () => ({ looked: layout.looked, measured: heights.measured, indexed: index.cells });
}
const NO_WORK = { looked: 0, measured: 0, indexed: 0 };

async function contentAfterReopen(bytes: Uint8Array, refs: readonly string[]) {
  const { editor } = await mount();
  expect((await editor.load(bytes)).status).toBe('ready');
  const out: Record<string, string> = {};
  for (const ref of refs) {
    expect(editor.selectReference(ref).ok).toBe(true);
    out[ref] = editor.snapshot().activeCell?.content ?? '';
  }
  return out;
}

/** The last row of the window that shows in full, from the painted row headings. */
function lastFullRow(host: HTMLElement, height: number): number {
  const rows = host.querySelector('.xlsx-row-heads') as HTMLElement;
  const n = (v: string) => Number.parseFloat(v);
  let last = -1;
  for (const head of rows.querySelectorAll<HTMLElement>('[data-row]')) {
    const bottom = n(rows.style.top) + n(head.style.top) + n(head.style.height);
    if (bottom <= height) last = Math.max(last, Number(head.dataset.row));
  }
  return last;
}

const K3 = { row: 2, col: 10 };
const L12 = { row: 11, col: 11 };

/** Select K3, type `text`, and let the draft paint. The frames stay held after it. */
function draft(m: Awaited<ReturnType<typeof mount>>, text: string) {
  m.editor.select(K3);
  m.frames.run();
  key(m.scroller, 'n');
  m.input.value = text;
  m.frames.run();
}

describe('a press between a commit and the next frame', () => {
  for (const [commitKey, movedTo] of [
    ['Enter', 'K4'],
    ['Tab', 'L3'],
  ] as const) {
    test(`after ${commitKey}, a press selects the cell under the pointer, and the next key edits it`, async () => {
      const m = await mount();
      const { editor, host, scroller, input, frames } = m;
      const target = cellPoint(host, L12.row, L12.col);
      draft(m, 'new K3');
      key(input, commitKey);
      expect(editor.snapshot().editing).toBe(false);
      expect(editor.snapshot().activeCell?.ref).toBe(movedTo);
      // The commit waits for a frame to paint: the press falls in the gap.
      expect(frames.pending).toBeGreaterThan(0);
      expect(paintedText(host, K3.row, K3.col)).toBe('data-3');

      const work = pressWork();
      const read = storedCellsRead(() => {
        pointer(host, 'pointermove', target);
        press(host, target);
      });
      // No layout, no row height, no sheet index, no stored cell, and no paint before the frame.
      expect(work()).toEqual(NO_WORK);
      expect(read).toBe(0);
      expect(paintedText(host, K3.row, K3.col)).toBe('data-3');
      expect(editor.snapshot().activeCell?.ref).toBe('L12');
      expect(editor.snapshot().selectionRef).toBe('L12');
      // The frame reads no stored cell either: the sheet facts and the layout of the new
      // revision read the persistent index by row. A read of the cells of a sheet index object
      // that `sheetIndex` did not make (its sheet facts) shows that the wrapper counts.
      expect(storedCellsRead(() => frames.run())).toBe(0);
      expect(storedCellsRead(() => sheetFacts({ ...FAR_INDEX }))).toBeGreaterThanOrEqual(FAR_CELLS);

      // The next key edits L12, not the cell that the commit moved to.
      key(scroller, '7');
      input.value = '77';
      key(input, 'Enter');
      frames.run();
      expect(paintedText(host, K3.row, K3.col)).toBe('new K3');
      expect(paintedText(host, L12.row, L12.col)).toBe('77');
      expect(editor.snapshot().activeCell?.ref).toBe('L13');

      const bytes = editor.save();
      expect(bytes).not.toBeNull();
      expect(await contentAfterReopen(bytes!, ['K3', 'L12', movedTo, 'A60000'])).toEqual({
        K3: 'new K3',
        L12: '77',
        [movedTo]: movedTo === 'K4' ? 'data-4' : 'row-3',
        A60000: 'far',
      });
    });

    test(`control: after ${commitKey} and a frame, the same press selects the same cell`, async () => {
      const m = await mount();
      const target = cellPoint(m.host, L12.row, L12.col);
      draft(m, 'new K3');
      key(m.input, commitKey);
      m.frames.run();
      expect(m.frames.pending).toBe(0);
      press(m.host, target);
      expect(m.editor.snapshot().activeCell?.ref).toBe('L12');
    });
  }

  test('after a commit that makes a row taller, a press selects the cell that showed there', async () => {
    const m = await mount();
    const { editor, host, scroller, input, frames } = m;
    const target = cellPoint(host, L12.row, L12.col);
    // Text with line breaks turns on wrap text, so row 3 grows by two lines at the next paint.
    draft(m, 'one\ntwo\nthree');
    key(input, 'Enter');
    expect(frames.pending).toBeGreaterThan(0);
    press(host, target);
    expect(editor.snapshot().activeCell?.ref).toBe('L12');
    key(scroller, '9');
    input.value = '9151';
    key(input, 'Enter');
    frames.run();
    // The new paint moved L12 down: the old point now shows another cell.
    expect(cellPoint(host, L12.row, L12.col).y).toBeGreaterThan(target.y + 10);
    const bytes = editor.save()!;
    expect(await contentAfterReopen(bytes, ['K3', 'K4', 'L10', 'L12'])).toEqual({
      K3: 'one\ntwo\nthree',
      K4: 'data-4',
      L10: 'row-10',
      L12: '9151',
    });
  });

  test('with a frozen pane and a zoom that painted, a press in the gap selects the cell under the pointer', async () => {
    const m = await mount([
      {
        ...SHEET,
        viewChildren:
          '<pane xSplit="1" ySplit="1" topLeftCell="B2" activePane="bottomRight" state="frozen"/>',
      },
    ]);
    const { editor, host, scroller, input, frames } = m;
    editor.setZoom(1.25);
    frames.run();
    const target = cellPoint(host, 7, 6);
    const frozen = cellPoint(host, 0, 0);
    draft(m, 'new K3');
    key(input, 'Enter');
    expect(frames.pending).toBeGreaterThan(0);
    press(host, target);
    expect(editor.snapshot().activeCell?.ref).toBe('G8');
    // A press in the frozen pane, in the gap of the next commit.
    key(scroller, '5');
    input.value = '5';
    key(input, 'Tab');
    expect(frames.pending).toBeGreaterThan(0);
    press(host, frozen);
    expect(editor.snapshot().activeCell?.ref).toBe('A1');
    frames.run();
    expect(editor.snapshot().zoom).toBe(1.25);
    expect(paintedText(host, 7, 6)).toBe('5');
  });

  for (const kind of ['cell', 'corner'] as const) {
    test(`a ${kind} press in the gap drops the reveal of the commit: the scroll stays`, async () => {
      const m = await mount();
      const { editor, host, scroller, input, frames } = m;
      let last = -1;
      for (let r = 0; r < 40; r += 1) {
        if (host.querySelector(`.xlsx-row-heads [data-row="${r}"]`)) last = r;
      }
      expect(last).toBeGreaterThan(5);
      const target = kind === 'cell' ? cellPoint(host, 4, L12.col) : { x: 2, y: 2 };
      editor.select({ row: last, col: K3.col });
      frames.run();
      const top = scroller.scrollTop;
      key(scroller, 'n');
      input.value = 'bottom';
      frames.run();
      // Enter moves below the window: its reveal waits for the next paint.
      key(input, 'Enter');
      expect(frames.pending).toBeGreaterThan(0);
      press(host, target);
      const ref = kind === 'cell' ? 'L5' : 'A1:XFD1048576';
      expect(editor.snapshot().selectionRef).toBe(ref);
      frames.run();
      expect(editor.snapshot().selectionRef).toBe(ref);
      expect(scroller.scrollTop).toBe(top);
    });
  }

  for (const how of ['ArrowDown', 'F2 and Enter with the text unchanged'] as const) {
    test(`after ${how} scrolls the window, a press before the paint selects the cell that showed`, async () => {
      const m = await mount();
      const { editor, host, scroller, input, frames } = m;
      const last = lastFullRow(host, 400);
      expect(last).toBeGreaterThan(L12.row);
      editor.select({ row: last, col: K3.col });
      frames.run();
      const target = cellPoint(host, L12.row, L12.col);
      const [top, revision] = [scroller.scrollTop, editor.snapshot().revision];
      if (how === 'ArrowDown') key(scroller, 'ArrowDown');
      else {
        key(scroller, 'F2');
        frames.run();
        key(input, 'Enter');
      }
      // The move reveals the row below the window: the scroll changes before the next paint, and
      // the store does not.
      expect(editor.snapshot().activeCell?.ref).toBe(`K${last + 2}`);
      expect(editor.snapshot().revision).toBe(revision);
      expect(scroller.scrollTop).toBeGreaterThan(top);
      expect(frames.pending).toBeGreaterThan(0);
      press(host, target);
      expect(editor.snapshot().selectionRef).toBe('L12');
      frames.run();
      expect(editor.snapshot().selectionRef).toBe('L12');
    });
  }

  test('after a scroll of the scroller, a press before the paint selects the cell that showed', async () => {
    const { editor, host, scroller, frames } = await mount();
    const target = cellPoint(host, L12.row, L12.col);
    const W = host.ownerDocument.defaultView as unknown as typeof globalThis;
    scroller.scrollTop = 60;
    scroller.dispatchEvent(new W.Event('scroll'));
    expect(frames.pending).toBeGreaterThan(0);
    press(host, target);
    expect(editor.snapshot().selectionRef).toBe('L12');
    // After the paint, the same point shows the cell three rows of 20 pixels lower.
    frames.run();
    press(host, target);
    expect(editor.snapshot().selectionRef).toBe('L15');
  });

  test('after an undo of a text edit, a press before the paint selects the cell under the pointer', async () => {
    const m = await mount();
    const { editor, host, scroller, input, frames } = m;
    const target = cellPoint(host, L12.row, L12.col);
    // The first text of the workbook creates its shared string table: the undo removes it.
    draft(m, 'new K3');
    key(input, 'Enter');
    frames.run();
    expect(editor.undo().ok).toBe(true);
    expect(editor.snapshot().activeCell?.ref).toBe('K3');
    expect(frames.pending).toBeGreaterThan(0);
    press(host, target);
    expect(editor.snapshot().selectionRef).toBe('L12');
    key(scroller, '8');
    input.value = '88';
    key(input, 'Enter');
    frames.run();
    expect(await contentAfterReopen(editor.save()!, ['K3', 'L12'])).toEqual({
      K3: 'data-3',
      L12: '88',
    });
  });

  test('a secondary press in the gap opens the menu on the cell under the pointer', async () => {
    const m = await mount();
    const target = cellPoint(m.host, L12.row, L12.col);
    const requests: unknown[] = [];
    m.editor.on('contextMenu', (r) => requests.push(r));
    draft(m, 'new K3');
    key(m.input, 'Enter');
    expect(m.frames.pending).toBeGreaterThan(0);
    const stage = m.host.querySelector('.xlsx-stage') as HTMLElement;
    const W = m.host.ownerDocument.defaultView as unknown as typeof globalThis;
    stage.dispatchEvent(
      new W.MouseEvent('contextmenu', {
        bubbles: true,
        cancelable: true,
        button: 2,
        clientX: target.x,
        clientY: target.y,
      })
    );
    expect(m.editor.snapshot().selectionRef).toBe('L12');
    expect(requests.length).toBe(1);
  });

  test('a press on a column heading in the gap selects the column', async () => {
    const m = await mount();
    const head = cellPoint(m.host, 0, L12.col);
    draft(m, 'new K3');
    key(m.input, 'Enter');
    expect(m.frames.pending).toBeGreaterThan(0);
    press(m.host, { x: head.x, y: 4 });
    expect(m.editor.snapshot().selectionRef).toBe('L1:L1048576');
  });
});

describe('a press before the paint of another scene selects nothing', () => {
  test.each(['edge', 'drag', 'tap'])('a new surface forgets the previous %s', async (gesture) => {
    const { editor, host, frames, scroller } = await mount();
    const doc = host.ownerDocument;
    const W = doc.defaultView!;
    const target = cellPoint(host, 11, 11);
    const head = host.querySelector<HTMLElement>('.xlsx-column-heads [data-col="10"]')!;
    const x = cellPoint(host, 2, 10).x + Number.parseFloat(head.style.width) / 2;
    const point = { x, y: 6 };
    const touch = (element: HTMLElement, type: string) =>
      element.querySelector('.xlsx-stage')!.dispatchEvent(
        new W.PointerEvent(type, {
          bubbles: true,
          pointerId: 1,
          pointerType: 'touch',
          clientX: target.x,
          clientY: target.y,
          button: 0,
        })
      );
    if (gesture === 'edge') {
      press(host, point);
      scroller.scrollLeft = 35;
      scroller.dispatchEvent(new W.Event('scroll'));
      frames.run();
    } else if (gesture === 'drag') pointer(host, 'pointerdown', cellPoint(host, 2, 10));
    else touch(host, 'pointerdown');
    const { selectionRef, revision } = editor.snapshot();
    editor.detach();
    const next = doc.createElement('div');
    doc.body.appendChild(next);
    editor.attach(next);
    const replacement = next.querySelector('.xlsx-scroller')!;
    Object.defineProperty(replacement, 'clientWidth', { value: 1200 });
    Object.defineProperty(replacement, 'clientHeight', { value: 400 });
    if (gesture === 'edge') {
      press(next, point);
      press(next, point);
      next.querySelector('.xlsx-stage')!.dispatchEvent(
        new W.MouseEvent('dblclick', {
          bubbles: true,
          cancelable: true,
          clientX: point.x,
          clientY: point.y,
        })
      );
    }
    frames.run();
    if (gesture === 'drag') pointer(next, 'pointermove', target);
    if (gesture === 'tap') touch(next, 'pointerup');
    expect(editor.snapshot()).toMatchObject({ selectionRef, revision });
  });

  test('a surface that attaches, before it paints', async () => {
    const { editor, host, frames } = await mount();
    const target = cellPoint(host, L12.row, L12.col);
    const before = editor.snapshot().selectionRef;
    // The editor moves to a new surface: it keeps its layout, which the new surface has not shown.
    editor.detach();
    const next = host.ownerDocument.createElement('div');
    host.ownerDocument.body.appendChild(next);
    editor.attach(next);
    const scroller = next.querySelector('.xlsx-scroller') as HTMLElement;
    Object.defineProperty(scroller, 'clientWidth', { get: () => 1200 });
    Object.defineProperty(scroller, 'clientHeight', { get: () => 400 });
    expect(frames.pending).toBeGreaterThan(0);
    press(next, target);
    expect(editor.snapshot().selectionRef).toBe(before);
    // After its paint, the same point selects the cell that shows there.
    frames.run();
    press(next, target);
    expect(editor.snapshot().selectionRef).toBe('L12');
  });

  const cases: readonly [string, (m: Awaited<ReturnType<typeof mount>>) => unknown][] = [
    ['a sheet change', (m) => expect(m.editor.setActiveSheet(1)).toBe(true)],
    [
      'another workbook',
      async (m) => {
        const other = buildXlsx({ sheets: [{ ...SECOND, name: 'Other' }] });
        expect((await m.editor.load(other)).status).toBe('ready');
      },
    ],
    ['a zoom', (m) => m.editor.setZoom(1.75)],
    ['a number locale change', (m) => m.editor.setNumberLocale({ ...EN_US, decimal: ',' })],
    [
      'a structural edit',
      (m) => {
        m.editor.select({ row: 0, col: 0 });
        m.frames.run();
        expect(m.editor.insertRows().ok).toBe(true);
      },
    ],
    [
      'an undo of a structural edit',
      (m) => {
        m.editor.select({ row: 0, col: 0 });
        expect(m.editor.insertRows().ok).toBe(true);
        m.frames.run();
        expect(m.editor.undo().ok).toBe(true);
      },
    ],
  ];
  for (const [name, change] of cases) {
    test(name, async () => {
      const m = await mount([SHEET, SECOND]);
      const target = cellPoint(m.host, L12.row, L12.col);
      draft(m, 'new K3');
      key(m.input, 'Enter');
      await change(m);
      expect(m.frames.pending).toBeGreaterThan(0);
      const before = m.editor.snapshot().selectionRef;
      press(m.host, target);
      expect(m.editor.snapshot().selectionRef).toBe(before);
      // After the paint, the same point selects the cell of the new paint.
      m.frames.run();
      press(m.host, target);
      expect(m.editor.snapshot().selectionRef).not.toBe(before);
    });
  }
});
