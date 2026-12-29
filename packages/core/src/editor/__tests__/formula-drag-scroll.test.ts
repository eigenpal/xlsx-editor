// A formula drag (`formula-draft.ts`) whose pointer rests outside the cells, in a happy-dom
// window: the reference grows and the grid scrolls, one step after each paint, until the drag ends
// or the sheet has no more lines. The frozen rows and columns (`x:pane`, `CT_Pane`, ECMA-376
// Part 1, 18.3.1.66) stay in place, and the drag scrolls the lines that they cover back in first.
// A scroll of the user in the drag moves the end of the range to the cell that comes under the
// pointer. The standard does not say how an editor takes a reference from the pointer, so these
// tests hold the rules.
//
// The timers and the frames of the host window are held here, so a test runs each one and counts
// the ones that wait.

import { afterEach, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { Window } from 'happy-dom';
import { buildXlsx, c, row, type FixtureSheet } from '../../../../../scripts/fixtures/builder.ts';
import { bindFormulaField, createXlsxEditor, type XlsxEditorInstance } from '../index.ts';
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

const editors: XlsxEditorInstance[] = [];
afterEach(() => {
  for (const e of editors.splice(0)) e.destroy();
});

const WIDTH = 600;
const HEIGHT = 300;
const SHEET: FixtureSheet = { name: 'Costs', headings: true, rows: row(1, [c('A1', 1)]) };
const FROZEN =
  '<pane xSplit="1" ySplit="2" topLeftCell="B3" activePane="bottomRight" state="frozen"/>';

/** Hold the timers and the frames of `win`, in place of the ones that it runs. */
function holdClock(win: Window) {
  const timers = new Map<number, () => void>();
  // The marks of 0 ms, which end with their task (`task-mark.ts`), are not steps of a drag.
  const marks = new Map<number, () => void>();
  const frames = new Map<number, (time: number) => void>();
  let next = 0;
  let delay = 0;
  const hold = <T>(into: Map<number, T>, run: T) => (into.set((next += 1), run), next);
  Object.assign(win, {
    setTimeout: (run: () => void, ms = 0) => {
      if (ms <= 0) return hold(marks, run);
      return hold(timers, () => {
        delay = ms;
        run();
      });
    },
    clearTimeout: (id: number) => void (timers.delete(id) || marks.delete(id)),
    requestAnimationFrame: (run: (time: number) => void) => hold(frames, run),
    cancelAnimationFrame: (id: number) => void frames.delete(id),
  });
  const run = (held: Map<number, (time: number) => void>) => {
    for (const mark of marks.values()) mark();
    marks.clear();
    const now = [...held.values()];
    held.clear();
    for (const fn of now) fn(0);
    return now.length;
  };
  return {
    timers,
    frames,
    paint: () => run(frames),
    fire: () => run(timers),
    waiting: () => [timers.size, frames.size],
    lastDelay: () => delay,
  };
}

/** An open edit of `=SUM(` in A1, with the keyboard in the cell editor or in the bar. */
async function open(sheet: Partial<FixtureSheet> = {}, where: 'cell' | 'bar' = 'cell') {
  const win = new Window();
  const clock = holdClock(win);
  const doc = win.document as unknown as Document;
  const host = doc.createElement('div');
  const bar = doc.createElement('textarea');
  doc.body.append(host, bar);
  const editor = createXlsxEditor({ fonts: FONTS });
  editors.push(editor);
  editor.attach(host);
  const scroller = host.querySelector('.xlsx-scroller') as HTMLElement;
  Object.defineProperty(scroller, 'clientWidth', { get: () => WIDTH });
  Object.defineProperty(scroller, 'clientHeight', { get: () => HEIGHT });
  await editor.load(buildXlsx({ sheets: [{ ...SHEET, ...sheet }] }));
  editor.subscribe(() => (bar.value = editor.snapshot().editText ?? bar.value));
  bar.addEventListener('input', () => void editor.setEditText(bar.value));
  bindFormulaField(editor, null, bar);
  const input = host.querySelector('.xlsx-cell-editor') as HTMLTextAreaElement;
  const stage = host.querySelector('.xlsx-stage') as HTMLElement;
  const field = where === 'cell' ? input : bar;
  editor.select({ row: 0, col: 0 });
  editor.beginEdit('=SUM(', 'enter');
  field.focus();
  field.setSelectionRange(5, 5);
  const m = { win, clock, doc, host, bar, editor, scroller, stage, field };
  settle(m);
  return m;
}
type Mounted = Awaited<ReturnType<typeof open>>;

/** Run every frame that waits. No drag is left then. */
function settle(m: Pick<Mounted, 'clock'>): void {
  for (let i = 0; i < 5 && m.clock.frames.size > 0; i += 1) m.clock.paint();
  expect(m.clock.waiting()).toEqual([0, 0]);
}

/** Scroll the container, as a wheel does. The next frame paints it. */
function wheelTo(m: Mounted, left: number, top: number): void {
  m.scroller.scrollLeft = left;
  m.scroller.scrollTop = top;
  m.scroller.dispatchEvent(new m.win.Event('scroll') as unknown as Event);
}

/** Scroll the grid to a cell, and paint it. The edited cell can go out of the window. */
function scrollTo(m: Mounted, left: number, top: number): void {
  wheelTo(m, left, top);
  settle(m);
}

const headings = (m: Mounted, axis: 'row' | 'col') =>
  [...m.host.querySelectorAll<HTMLElement>(`[data-${axis}]`)].map((el) => Number(el.dataset[axis]));

/** The middle of a painted cell, by its 0-based row and column. */
function at(m: Mounted, line: number, col: number) {
  const n = (v: string) => Number.parseFloat(v);
  const [heads, lines] = ['.xlsx-column-heads', '.xlsx-row-heads'].map(
    (s) => m.host.querySelector(s) as HTMLElement
  );
  const x = heads!.querySelector(`[data-col="${col}"]`) as HTMLElement;
  const y = lines!.querySelector(`[data-row="${line}"]`) as HTMLElement;
  return {
    clientX: n(heads!.style.left) + n(x.style.left) + n(x.style.width) / 2,
    clientY: n(lines!.style.top) + n(y.style.top) + n(y.style.height) / 2,
  };
}
type Point = ReturnType<typeof at>;

function pointer(m: Mounted, type: string, p: Point, init: PointerEventInit = {}): void {
  const e = new m.win.PointerEvent(type, {
    bubbles: true,
    cancelable: true,
    pointerId: 1,
    pointerType: 'mouse',
    button: type === 'pointermove' ? -1 : 0,
    buttons: type === 'pointerup' ? 0 : 1,
    ...p,
    ...init,
  } as never);
  m.stage.dispatchEvent(e as unknown as Event);
}

const draft = (m: Mounted) => m.editor.snapshot().editText;
/** The last row number of the draft, such as 9 of `=SUM(B2:B9`. */
const lastRow = (m: Mounted) => Number(/(\d+)$/.exec(draft(m)!)![1]);

/** Paint, then run the timer of the drag. Exactly one of each waits. */
function step(m: Mounted): void {
  expect(m.clock.waiting()).toEqual([0, 1]);
  // Host timers subtract the time between the request and the start of the timer.
  // Hold the clock for this synchronous paint so the test measures the full delay.
  const now = Date.now;
  const start = now();
  try {
    Date.now = () => start;
    m.clock.paint();
  } finally {
    Date.now = now;
  }
  expect(m.clock.waiting()).toEqual([1, 0]);
  m.clock.fire();
}

/** Step until nothing waits. Returns the number of steps that moved the drag. */
function run(m: Mounted, most = 60): number {
  for (let steps = 0; steps < most; steps += 1) {
    m.clock.paint();
    m.clock.fire();
    if (m.clock.frames.size > 0) continue;
    // The last step found no cell to go to: it asked for no paint and no timer.
    expect(m.clock.waiting()).toEqual([0, 0]);
    return steps;
  }
  throw new Error('the drag did not stop');
}

/** Press B2 and move to 3 pixels below the window. */
async function hold(sheet?: Partial<FixtureSheet>, where?: 'cell' | 'bar') {
  const m = await open(sheet, where);
  const from = at(m, 1, 1);
  pointer(m, 'pointerdown', from);
  expect(draft(m)).toBe('=SUM(B2');
  m.clock.paint();
  expect(m.clock.waiting()).toEqual([0, 0]);
  pointer(m, 'pointermove', { ...from, clientY: HEIGHT + 3 });
  return { ...m, from };
}

for (const where of ['cell', 'bar'] as const)
  test(`a pointer at rest below the cells adds a row after each paint, in the ${where}`, async () => {
    const m = await hold(undefined, where);
    const first = lastRow(m);
    for (let i = 1; i <= 20; i += 1) {
      step(m);
      expect(m.clock.lastDelay()).toBe(i === 1 ? 240 : 125);
      expect(draft(m)).toBe(`=SUM(B2:B${first + i}`);
    }
    m.clock.paint();
    expect(headings(m, 'row')).toContain(first + 19);
    expect(m.doc.activeElement).toBe(m.field);
    pointer(m, 'pointerup', { ...m.from, clientY: HEIGHT + 3 });
    settle(m);
    expect(draft(m)).toBe(`=SUM(B2:B${first + 20}`);
  });

test('a pointer farther out takes more rows in one step', async () => {
  const m = await hold();
  const near = lastRow(m);
  step(m);
  expect(lastRow(m) - near).toBe(1);
  pointer(m, 'pointermove', { ...m.from, clientY: HEIGHT + 103 });
  const far = lastRow(m);
  step(m);
  expect(lastRow(m) - far).toBeGreaterThan(3);
});

test('a pointer back over the cells stops, and the drag goes on', async () => {
  const m = await hold();
  step(m);
  m.clock.paint();
  const back = at(m, headings(m, 'row')[5]!, 2);
  pointer(m, 'pointermove', back);
  m.clock.paint();
  expect(m.clock.waiting()).toEqual([0, 0]);
  expect(draft(m)).toMatch(/^=SUM\(B2:C\d+$/);
});

test('the right side adds columns, and the left side takes them back to column A', async () => {
  const m = await open();
  const from = at(m, 1, 1);
  pointer(m, 'pointerdown', from);
  pointer(m, 'pointermove', { ...from, clientX: WIDTH + 3 });
  const seen = new Set<string>();
  for (let i = 0; i < 12; i += 1) {
    step(m);
    seen.add(draft(m)!);
  }
  expect(seen.size).toBe(12);
  expect(draft(m)).toMatch(/^=SUM\(B2:[A-Z]+2$/);
  pointer(m, 'pointermove', { ...from, clientX: -3 });
  run(m);
  expect(draft(m)).toBe('=SUM(A2:B2');
  expect(headings(m, 'col')[0]).toBe(0);
  expect(m.clock.waiting()).toEqual([0, 0]);
});

test('above a scrolled grid the range grows up to row 1, and then nothing waits', async () => {
  const m = await open();
  scrollTo(m, 0, 400);
  const top = headings(m, 'row')[0]!;
  expect(top).toBeGreaterThan(10);
  const from = at(m, top + 4, 1);
  pointer(m, 'pointerdown', from);
  pointer(m, 'pointermove', { ...from, clientY: -3 });
  expect(run(m)).toBeGreaterThan(5);
  expect(draft(m)).toBe(`=SUM(B1:B${top + 5}`);
  expect(m.clock.waiting()).toEqual([0, 0]);
});

describe('frozen panes', () => {
  test('a drag from the frozen rows goes on through the rows that scroll', async () => {
    const m = await hold({ viewChildren: FROZEN });
    const first = lastRow(m);
    for (let i = 0; i < 6; i += 1) step(m);
    m.clock.paint();
    expect(draft(m)).toBe(`=SUM(B2:B${first + 6}`);
    expect(headings(m, 'row').slice(0, 2)).toEqual([0, 1]);
    expect(headings(m, 'row')).toContain(first + 5);
  });

  /** A scrolled sheet with a press on the sixth row and the fourth column that scroll. */
  async function scrolled(left = 400, top = 400) {
    const m = await open({ viewChildren: FROZEN });
    scrollTo(m, left, top);
    const [line, col] = [headings(m, 'row')[7]!, headings(m, 'col')[4]!];
    expect(line).toBeGreaterThan(20);
    const from = at(m, line, col);
    pointer(m, 'pointerdown', from);
    m.clock.paint();
    return { ...m, from, line, col, name: `${String.fromCharCode(65 + col)}${line + 1}` };
  }
  /** The first row and column that show after the frozen ones. */
  const first = (m: Mounted) => [headings(m, 'row')[2]!, headings(m, 'col')[1]!] as const;
  const start = (m: Mounted) => /^=SUM\(([A-Z]+)(\d+)/.exec(draft(m)!)!.slice(1);

  test('over the frozen rows the covered rows scroll in first, one after each paint', async () => {
    const m = await scrolled();
    const [top] = first(m);
    const frozen = at(m, 1, m.col);
    // On the last frozen row, near the first row that scrolls.
    const seam = { ...frozen, clientY: at(m, top, m.col).clientY - 11 };
    pointer(m, 'pointermove', seam);
    const near = Number(start(m)[1]);
    expect([top, top + 1]).toContain(near);
    for (let i = 1; i <= 5; i += 1) {
      step(m);
      expect(Number(start(m)[1])).toBe(near - i);
      // The frozen rows stay, and the edit keeps the keyboard.
      expect(headings(m, 'row').slice(0, 2)).toEqual([0, 1]);
      expect(m.doc.activeElement).toBe(m.field);
    }
    run(m);
    // The last covered row is row 3. Then the frozen row under the pointer comes.
    expect(first(m)[0]).toBe(2);
    expect(m.scroller.scrollTop).toBe(0);
    expect(m.scroller.scrollLeft).toBe(400);
    expect(start(m)[1]).toBe('2');
    expect(m.clock.waiting()).toEqual([0, 0]);
    // Row 1 is one move away.
    pointer(m, 'pointermove', at(m, 0, m.col));
    settle(m);
    expect(start(m)[1]).toBe('1');
    pointer(m, 'pointerup', at(m, 0, m.col));
    settle(m);
    expect(draft(m)).toBe(`=SUM(${m.name.replace(/\d+/, '1')}:${m.name}`);
  });

  test('over the frozen columns the covered columns scroll in first', async () => {
    const m = await scrolled();
    const frozen = at(m, m.line, 0);
    pointer(m, 'pointermove', frozen);
    expect(start(m)[0]).not.toBe('A');
    expect(run(m)).toBeGreaterThan(1);
    expect([m.scroller.scrollLeft, m.scroller.scrollTop]).toEqual([0, 400]);
    expect(draft(m)).toBe(`=SUM(A${m.line + 1}:${m.name}`);
  });

  test('above and left of the window both sides go back to A1', async () => {
    const m = await scrolled();
    pointer(m, 'pointermove', { clientX: -3, clientY: -3 });
    run(m);
    expect(draft(m)).toBe(`=SUM(A1:${m.name}`);
    expect([m.scroller.scrollLeft, m.scroller.scrollTop]).toEqual([0, 0]);
  });

  test('a first row that shows in part does not hold the drag', async () => {
    const m = await scrolled(0, 407);
    const seam = at(m, 1, m.col);
    pointer(m, 'pointermove', { ...seam, clientY: seam.clientY + 9 });
    const was = Number(start(m)[1]);
    step(m);
    expect(Number(start(m)[1])).toBeLessThan(was);
    run(m);
    expect(start(m)[1]).toBe('2');
  });

  test('hidden rows and tall rows after the frozen rows', async () => {
    const line = (n: number, attrs: string) => `<row r="${n}" ${attrs}/>`;
    const hidden = [3, 4, 5].map((n) => line(n, 'hidden="1"')).join('');
    const rows = `${row(1, [c('A1', 1)])}${hidden}${line(6, 'ht="150" customHeight="1"')}`;
    const m = await open({ viewChildren: FROZEN, rows });
    scrollTo(m, 0, 150);
    // The tall row shows in part at the press, below the frozen rows.
    expect(headings(m, 'row')).toContain(5);
    pointer(m, 'pointerdown', at(m, 8, 1));
    const seen = new Set<string>();
    pointer(m, 'pointermove', at(m, 1, 1));
    for (let i = 0; i < 6 && m.clock.frames.size > 0; i += 1) {
      seen.add(draft(m)!);
      m.clock.paint();
      m.clock.fire();
    }
    settle(m);
    seen.add(draft(m)!);
    expect([...seen]).toEqual(['=SUM(B6:B9', '=SUM(B2:B9']);
    expect(m.scroller.scrollTop).toBe(0);
  });

  test('back over the cells that scroll, the drag stops there', async () => {
    const m = await scrolled();
    pointer(m, 'pointermove', at(m, 1, m.col));
    step(m);
    m.clock.paint();
    pointer(m, 'pointermove', m.from);
    settle(m);
    const text = draft(m);
    expect(m.scroller.scrollTop).toBeGreaterThan(0);
    m.clock.fire();
    expect(draft(m)).toBe(text);
  });

  test('a press on a frozen row takes that row, and its drag stays there', async () => {
    const m = await open({ viewChildren: FROZEN });
    scrollTo(m, 0, 400);
    pointer(m, 'pointerdown', at(m, 0, 2));
    expect(draft(m)).toBe('=SUM(C1');
    pointer(m, 'pointermove', at(m, 1, 3));
    settle(m);
    expect(draft(m)).toBe('=SUM(C1:D2');
    // Over the rows that scroll, and back.
    const [top] = first(m);
    pointer(m, 'pointermove', at(m, top + 3, 3));
    pointer(m, 'pointermove', at(m, 0, 3));
    settle(m);
    expect(draft(m)).toBe('=SUM(C1:D1');
    expect(m.scroller.scrollTop).toBe(400);
  });

  test('Shift and a press on a frozen row extends the range at once', async () => {
    const m = await scrolled(0, 400);
    pointer(m, 'pointerup', m.from);
    const row1 = at(m, 0, m.col);
    pointer(m, 'pointerdown', row1, { shiftKey: true });
    pointer(m, 'pointermove', { ...row1, clientX: row1.clientX + 6 }, { shiftKey: true });
    settle(m);
    expect(start(m)[1]).toBe('1');
    expect(m.scroller.scrollTop).toBe(400);
  });
});

describe('a scroll of the user in the drag', () => {
  /** A drag from B2 to the cell of row 5, with its pointer at rest there. */
  async function steady(sheet?: Partial<FixtureSheet>, where?: 'cell' | 'bar') {
    const m = await open(sheet, where);
    pointer(m, 'pointerdown', at(m, 1, 1));
    const rest = at(m, 4, 1);
    pointer(m, 'pointermove', rest);
    settle(m);
    expect(draft(m)).toBe('=SUM(B2:B5');
    return { ...m, rest };
  }
  /** The row number under a point, from the painted headings. */
  const under = (m: Mounted, p: Point) =>
    headings(m, 'row')
      .filter((line) => at(m, line, 1).clientY - 10 <= p.clientY)
      .at(-1)! + 1;

  for (const where of ['cell', 'bar'] as const)
    test(`the range follows the cell under a steady pointer, in the ${where}`, async () => {
      const m = await steady(undefined, where);
      for (const top of [200, 1000, 100]) {
        wheelTo(m, 0, top);
        m.clock.paint();
        expect(m.clock.waiting()).toEqual([1, 0]);
        m.clock.fire();
        expect(lastRow(m)).toBe(under(m, m.rest));
        expect(lastRow(m)).toBeGreaterThan(5);
        settle(m);
        // The drag moves no cell away from the pointer.
        expect(m.scroller.scrollTop).toBe(top);
        expect(m.doc.activeElement).toBe(m.field);
      }
    });

  test('many scrolls before the timer write one time', async () => {
    const m = await steady();
    let writes = 0;
    m.editor.subscribe(() => (writes += 1));
    for (let top = 40; top <= 400; top += 40) {
      wheelTo(m, 0, top);
      m.clock.paint();
      expect(m.clock.waiting()).toEqual([1, 0]);
    }
    const before = writes;
    expect(draft(m)).toBe('=SUM(B2:B5');
    m.clock.fire();
    expect(writes - before).toBeLessThanOrEqual(2);
    expect(lastRow(m)).toBe(under(m, m.rest));
    settle(m);
  });

  test('a slow scroll counts when its small parts add up', async () => {
    const m = await steady();
    for (let top = 1; top <= 33; top += 1) {
      wheelTo(m, 0, top);
      m.clock.paint();
      m.clock.fire();
    }
    settle(m);
    expect(lastRow(m)).toBe(under(m, m.rest));
    expect(lastRow(m)).toBeGreaterThan(5);
  });

  test('a release just after the scroll keeps the cell under the pointer', async () => {
    const m = await steady();
    wheelTo(m, 0, 200);
    m.clock.paint();
    pointer(m, 'pointerup', m.rest);
    settle(m);
    expect(lastRow(m)).toBe(under(m, m.rest));
    expect(m.scroller.scrollTop).toBe(200);
  });

  test('Escape puts back the draft of the press', async () => {
    const m = await steady();
    wheelTo(m, 0, 200);
    m.clock.paint();
    m.clock.fire();
    m.field.dispatchEvent(
      new m.win.KeyboardEvent('keydown', {
        key: 'Escape',
        bubbles: true,
        cancelable: true,
      }) as unknown as Event
    );
    expect(draft(m)).toBe('=SUM(');
    m.clock.paint();
    wheelTo(m, 0, 600);
    settle(m);
    expect(draft(m)).toBe('=SUM(');
  });

  test('one undo takes the whole drag back', async () => {
    const m = await steady();
    for (const top of [200, 400]) {
      wheelTo(m, 0, top);
      m.clock.paint();
      m.clock.fire();
    }
    pointer(m, 'pointerup', m.rest);
    settle(m);
    expect(lastRow(m)).toBeGreaterThan(20);
    m.field.dispatchEvent(
      new m.win.KeyboardEvent('keydown', {
        key: 'z',
        ctrlKey: true,
        bubbles: true,
        cancelable: true,
      }) as unknown as Event
    );
    expect(draft(m)).toBe('=SUM(');
  });

  test('a press that did not move keeps its cell', async () => {
    const m = await open();
    pointer(m, 'pointerdown', at(m, 1, 1));
    wheelTo(m, 0, 200);
    settle(m);
    expect(draft(m)).toBe('=SUM(B2');
    expect(m.scroller.scrollTop).toBe(200);
  });

  test('a window that lost the keyboard does not follow the scroll', async () => {
    const m = await steady();
    m.field.dispatchEvent(new m.win.FocusEvent('blur') as unknown as Event);
    wheelTo(m, 0, 200);
    settle(m);
    expect(draft(m)).toBe('=SUM(B2:B5');
  });

  test('the scroll that shows a row of the drag adds no other row', async () => {
    const m = await open();
    scrollTo(m, 0, 407);
    const line = headings(m, 'row').at(-1)!;
    const from = at(m, line - 5, 1);
    pointer(m, 'pointerdown', from);
    // The last row shows in part, so the drag scrolls it in.
    pointer(m, 'pointermove', { ...from, clientY: HEIGHT - 1 });
    expect(lastRow(m)).toBe(line + 1);
    const top = m.scroller.scrollTop;
    expect(top).toBeGreaterThan(409);
    m.clock.paint();
    expect(m.clock.waiting()).toEqual([0, 0]);
    // A browser rounds the offset, and says so in a scroll event.
    wheelTo(m, 0, top - 0.6);
    settle(m);
    expect(lastRow(m)).toBe(line + 1);
  });

  test('a frozen end stays on its row', async () => {
    const m = await open({ viewChildren: FROZEN });
    pointer(m, 'pointerdown', at(m, 1, 1));
    pointer(m, 'pointermove', at(m, 0, 2));
    settle(m);
    wheelTo(m, 0, 300);
    m.clock.paint();
    m.clock.fire();
    settle(m);
    expect(draft(m)).toBe('=SUM(B1:C2');
  });
});

describe('where the lines end', () => {
  test('the last cell of the sheet', async () => {
    const m = await open();
    m.editor.cancelEdit();
    m.editor.select({ row: 1_048_575, col: 16_383 });
    settle(m);
    m.editor.beginEdit('=SUM(', 'enter');
    settle(m);
    const [rows, cols] = [headings(m, 'row'), headings(m, 'col')];
    pointer(m, 'pointerdown', at(m, rows.at(-4)!, cols.at(-3)!));
    pointer(m, 'pointermove', { clientX: WIDTH + 30, clientY: HEIGHT + 30 });
    run(m);
    expect(draft(m)).toMatch(/:XFD1048576$/);
    expect(m.clock.waiting()).toEqual([0, 0]);
  });

  test('the last column that shows, with every column after it hidden', async () => {
    const m = await open({ cols: '<cols><col min="21" max="16384" width="9" hidden="1"/></cols>' });
    const from = at(m, 1, 1);
    pointer(m, 'pointerdown', from);
    for (const past of [3, 5000]) {
      pointer(m, 'pointermove', { ...from, clientX: WIDTH + past });
      run(m);
      expect(draft(m)).toBe('=SUM(B2:T2');
      expect(m.clock.waiting()).toEqual([0, 0]);
    }
  });

  test('a column that is wider than the window does not hold the drag', async () => {
    const m = await open({
      cols: '<cols><col min="3" max="3" width="200" customWidth="1"/></cols>',
    });
    const from = at(m, 1, 1);
    pointer(m, 'pointerdown', from);
    pointer(m, 'pointermove', { ...from, clientX: WIDTH + 3 });
    expect(draft(m)).toBe('=SUM(B2:C2');
    for (let i = 0; i < 3; i += 1) step(m);
    expect(draft(m)).toBe('=SUM(B2:F2');
  });
});

describe('the end of the drag leaves no step', () => {
  const rest = (m: { from: Point }) => ({ ...m.from, clientY: HEIGHT + 3 });
  type Held = Awaited<ReturnType<typeof hold>>;
  const typed = (m: Held) => {
    m.field.value += ',';
    m.field.dispatchEvent(new m.win.InputEvent('input', { bubbles: true }) as unknown as Event);
  };
  const key = (m: Held) =>
    m.field.dispatchEvent(
      new m.win.KeyboardEvent('keydown', { key: 'Escape', bubbles: true }) as unknown as Event
    );
  const back = '=SUM(';
  const cases: readonly [string, (m: Held) => unknown, string | null | undefined][] = [
    ['the release', (m) => pointer(m, 'pointerup', rest(m)), undefined],
    ['pointercancel', (m) => pointer(m, 'pointercancel', rest(m)), back],
    ['lostpointercapture', (m) => pointer(m, 'lostpointercapture', rest(m)), back],
    ['Escape', key, back],
    ['the keyboard on another control', (m) => m.field.blur(), back],
    ['another zoom', (m) => m.editor.setZoom(1.5), back],
    ['typed text', typed, undefined],
    ['a formula bar field that unmounts', (m) => bindFormulaField(m.editor, m.bar, null), back],
    ['a detached surface', (m) => m.editor.detach(), null],
    ['a destroyed editor', (m) => m.editor.destroy(), null],
  ];
  for (const [name, end, text] of cases)
    // A step waits for its paint, or for its timer.
    for (const painted of [true, false])
      test(`${name}, ${painted ? 'before the timer' : 'before the paint'}`, async () => {
        const m = await hold(undefined, name.startsWith('a formula bar') ? 'bar' : 'cell');
        step(m);
        if (painted) m.clock.paint();
        end(m);
        const after = draft(m);
        if (text !== undefined) expect(after).toBe(text);
        expect(m.clock.timers.size).toBe(0);
        for (let i = 0; i < 4; i += 1) {
          m.clock.paint();
          m.clock.fire();
        }
        expect(draft(m)).toBe(after);
        expect(m.clock.waiting()).toEqual([0, 0]);
      });

  test('a window that loses the keyboard stops the steps, and keeps the range', async () => {
    const m = await hold();
    step(m);
    m.clock.paint();
    const text = draft(m);
    // The field stays the active element of its document.
    m.field.dispatchEvent(new m.win.FocusEvent('blur') as unknown as Event);
    settle(m);
    expect([draft(m), m.doc.activeElement === m.field]).toEqual([text, true]);
  });

  test('an input method that composes stops the steps', async () => {
    const m = await hold();
    step(m);
    m.clock.paint();
    const text = draft(m);
    m.field.dispatchEvent(
      new m.win.Event('compositionstart', { bubbles: true }) as unknown as Event
    );
    m.clock.fire();
    settle(m);
    expect([draft(m), m.field.value]).toEqual([text, text]);
  });
});

test('a selection drag outside the cells starts no timer', async () => {
  const m = await open();
  m.editor.cancelEdit();
  settle(m);
  const from = at(m, 1, 1);
  pointer(m, 'pointerdown', from);
  pointer(m, 'pointermove', { ...from, clientY: HEIGHT + 3 });
  const end = () => m.editor.snapshot().selection?.range.end.row;
  const was = end();
  settle(m);
  expect(end()).toBe(was);
});

describe('the edge of a reference', () => {
  /** Take the lower edge of the row `line` of the range in `text`, at the column `col`. */
  async function grip(text: string, line: number, col: number, left = 0) {
    const m = await open();
    m.editor.setEditText(text);
    m.field.setSelectionRange(text.length, text.length);
    settle(m);
    if (left > 0) scrollTo(m, left, 0);
    const from = at(m, line, col);
    const height = at(m, line + 1, col).clientY - from.clientY;
    const place = { ...from, clientY: from.clientY + height / 2 };
    pointer(m, 'pointerdown', place);
    settle(m);
    expect(draft(m)).toBe(text);
    return { ...m, from };
  }

  test('below the cells it adds a row after each paint, and moves no column', async () => {
    const m = await grip('=SUM(B2:C4', 3, 1);
    // The pointer is also outside the right side, where this edge does not go.
    pointer(m, 'pointermove', { clientX: WIDTH + 50, clientY: HEIGHT + 3 });
    const first = lastRow(m);
    for (let i = 1; i <= 20; i += 1) {
      step(m);
      expect(draft(m)).toBe(`=SUM(B2:C${first + i}`);
    }
    pointer(m, 'pointerup', { clientX: WIDTH + 50, clientY: HEIGHT + 3 });
    settle(m);
    expect(draft(m)).toBe(`=SUM(B2:C${first + 20}`);
    expect(m.scroller.scrollLeft).toBe(0);
    expect(m.scroller.scrollTop).toBeGreaterThan(0);
  });

  test('a range that is wider than the window does not scroll to its last column', async () => {
    const m = await grip('=SUM(B2:AZ4', 3, 10, 400);
    pointer(m, 'pointermove', at(m, 6, 10));
    settle(m);
    expect(draft(m)).toBe('=SUM(B2:AZ7');
    expect(m.scroller.scrollLeft).toBe(400);
    pointer(m, 'pointermove', { ...m.from, clientY: HEIGHT + 3 });
    step(m);
    step(m);
    m.clock.paint();
    expect(m.scroller.scrollLeft).toBe(400);
  });

  test('a press that does not move waits for nothing', async () => {
    const m = await grip('=SUM(B2:C4)', 3, 1);
    expect(m.clock.waiting()).toEqual([0, 0]);
    pointer(m, 'pointerup', m.from);
    settle(m);
    expect(draft(m)).toBe('=SUM(B2:C4)');
  });
});
