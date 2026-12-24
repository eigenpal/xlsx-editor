/** @jsxImportSource react */
// A message that comes between two entries (OpenSpec `workbook-cell-editing`), in happy-dom
// (`bun run test:dom`). The packaged editor has its status strip below the grid, so a click at the
// place where the user saw a cell selects that cell. happy-dom lays nothing out: `layout` gives the
// strip, the grid, and the refusal the boxes that the order of the elements makes. A layout with
// the strip above the grid is the control: there, the same click is on another cell. The Vue twin is
// packages/vue/test/message-below.test.ts.

import { afterAll, afterEach, beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { act, cleanup, fireEvent, render, waitFor } from '@testing-library/react';
import { buildXlsx, c, row } from '../../../../scripts/fixtures/builder.ts';
import { XlsxEditor, type XlsxEditorInstance } from '../index.ts';
import { FONTS } from './toolbar-stubs.tsx';

afterEach(cleanup);

const CSS = join(import.meta.dir, '../../../core/src/styles/editor.css');
/** The height of a row, in pixels. */
const ROW = 20;
/** The room between the formula bar and the footer, in pixels, and the height of a message. */
const ROOM = { top: 100, height: 400 };
const MESSAGE = 29;
/** A layout: the packaged editor, or a host's, with the strip above the grid or in a box under it. */
type Place = 'packaged' | 'above' | 'boxed';
/** The grid paints in the next frame. */
const painted = () =>
  new Promise<void>((done) => requestAnimationFrame(() => requestAnimationFrame(() => done())));
const px = (v: string) => Number.parseFloat(v) || 0;
const box = (top: number, height: number) =>
  ({ left: 0, right: 600, width: 600, top, height, bottom: top + height }) as DOMRect;

/** The height that the stylesheet, or an open message, gives the strip. */
const heightOf = (strip: Element) => px(getComputedStyle(strip).height);

/** Where the strip and the grid of the editor around `el` are, from their order. */
function layout(el: Element) {
  const root = el.closest('.xlsx-editor')!;
  const strip = root.querySelector<HTMLElement>('.xlsx-status-strip');
  const grid = root.querySelector('.xlsx-canvas');
  // Directly after the grid, the stylesheet gives the strip its height. Elsewhere, its text does.
  const kept = strip ? heightOf(strip) + px(strip.style.marginTop) : 0;
  const taken = kept || (strip?.textContent ? MESSAGE : 0);
  const above =
    !!strip &&
    !!grid &&
    (strip.compareDocumentPosition(grid) & Node.DOCUMENT_POSITION_FOLLOWING) !== 0;
  const height = ROOM.height - taken;
  return {
    grid: box(ROOM.top + (above ? taken : 0), height),
    strip: box(ROOM.top + (above ? 0 : height), taken),
  };
}

const proto = HTMLElement.prototype;
const SIZES = {
  clientWidth: () => 600,
  clientHeight(this: HTMLElement) {
    if (this.classList.contains('xlsx-status-strip')) return heightOf(this) - 1;
    return this.classList.contains('xlsx-scroller') ? layout(this).grid.height : 400;
  },
  offsetHeight(this: HTMLElement) {
    return this.classList.contains('xlsx-status-strip') ? heightOf(this) : 0;
  },
} as const;
const names = Object.keys(SIZES) as (keyof typeof SIZES)[];
const own = names.map((k) => Object.getOwnPropertyDescriptor(proto, k));
const { getBoundingClientRect: ownRect } = proto;
const sheet = document.createElement('style');
beforeAll(() => {
  sheet.textContent = readFileSync(CSS, 'utf8');
  document.head.append(sheet);
  for (const k of names) Object.defineProperty(proto, k, { configurable: true, get: SIZES[k] });
  proto.getBoundingClientRect = function (this: HTMLElement) {
    if (this.matches('.xlsx-canvas, .xlsx-scroller, .xlsx-stage')) return layout(this).grid;
    if (this.matches('.xlsx-status-strip')) return layout(this).strip;
    if (this.matches('.xlsx-editor')) return box(0, window.innerHeight);
    if (this.matches('.xlsx-refusal'))
      return box(layout(this).strip.top + px(this.style.top), MESSAGE - 1);
    if (this.matches('.xlsx-cell-editor'))
      return box(layout(this).grid.top + px(this.style.top), px(this.style.height));
    return ownRect.call(this);
  };
});
afterAll(() => {
  sheet.remove();
  // The method is of `Element`: an own one here would hide what another file sets there.
  delete (proto as Partial<HTMLElement>).getBoundingClientRect;
  for (const [i, k] of names.entries()) {
    if (own[i]) Object.defineProperty(proto, k, own[i]);
    else delete (proto as unknown as Record<string, unknown>)[k];
  }
});

// A waste log: the bought and the used amount of each row, and a wasted amount that a formula gives.
const HEADER = row(4, [c('D4', 'Bought'), c('E4', 'Used'), c('F4', 'Wasted')]);
const ROWS = Array.from({ length: 16 }, (_, i) => i + 5).map((r) =>
  row(r, [c(`D${r}`, 100 + r), c(`E${r}`, 50 + r), c(`F${r}`, 50, { f: `D${r}-E${r}` })])
);
const workbook = buildXlsx({
  sheets: [{ name: 'Waste', headings: true, rows: HEADER + ROWS.join('') }],
});

async function open(where: Place = 'packaged') {
  let viewer: XlsxEditorInstance | null = null;
  const props = {
    document: workbook,
    fonts: FONTS,
    onReady: (v: XlsxEditorInstance) => (viewer = v),
  };
  const view = render(
    where !== 'packaged' ? (
      <XlsxEditor.Root {...props}>
        <XlsxEditor.Viewport>
          {where === 'above' && <XlsxEditor.StatusMessage />}
          <XlsxEditor.Content />
          {where === 'boxed' && (
            <div>
              <XlsxEditor.StatusMessage />
            </div>
          )}
        </XlsxEditor.Viewport>
      </XlsxEditor.Root>
    ) : (
      <XlsxEditor {...props} />
    )
  );
  const step = async (run: () => unknown) => act(async () => void run());
  const q = <T extends HTMLElement>(s: string) => view.container.querySelector<T>(s)!;
  await waitFor(() => expect(q('.xlsx-head[data-row="5"]')).not.toBeNull(), { timeout: 5000 });
  const editor = viewer!;
  const input = q<HTMLTextAreaElement>('.xlsx-cell-editor');
  /** The window point of the middle of a cell (0-based), as it shows now. */
  const pointOf = (r: number, col: number) => {
    const [across, down] = [q(`.xlsx-head[data-col="${col}"]`), q(`.xlsx-head[data-row="${r}"]`)];
    const middle = (el: HTMLElement, start: 'left' | 'top', size: 'width' | 'height') =>
      px(el.parentElement!.style[start]) + px(el.style[start]) + px(el.style[size]) / 2;
    return {
      clientX: middle(across, 'left', 'width'),
      clientY: layout(q('.xlsx-canvas')).grid.top + middle(down, 'top', 'height'),
    };
  };
  const click = async (at: { clientX: number; clientY: number }) => {
    const init = { ...at, pointerId: 1, pointerType: 'mouse', button: 0 };
    await step(() => fireEvent.pointerDown(q('.xlsx-grid'), { ...init, buttons: 1 }));
    await step(() => fireEvent.pointerUp(q('.xlsx-grid'), init));
  };
  /** Types `text` over the active cell, and presses Enter. */
  const enter = async (text: string) => {
    await step(() => editor.beginEdit(text));
    await step(() => fireEvent.keyDown(input, { key: 'Enter' }));
  };
  const texts = async (...refs: string[]) => {
    const out: unknown[] = [];
    for (const ref of refs) {
      await step(() => editor.selectReference(ref));
      out.push(editor.snapshot().activeCell?.content);
    }
    return out;
  };
  return { view, editor, q, step, pointOf, click, enter, texts };
}

/** Enters 12.6 in column D of `at` (1-based), clicks where E of row `to` was, and enters 9. */
async function record(where: Place, at = 5, to = at) {
  const m = await open(where);
  const scroller = m.q('.xlsx-scroller');
  await m.step(() => m.editor.select({ row: at - 1, col: 3 }));
  const place = m.pointOf(to - 1, 4);
  const before = [scroller.scrollTop, scroller.clientHeight];
  await m.enter('12.6');
  await waitFor(() => expect(m.q('.xlsx-status-strip').textContent).toContain('out of date'));
  await painted();
  const moved = m.pointOf(to - 1, 4).clientY - place.clientY;
  const grid = [scroller.scrollTop, scroller.clientHeight].map((v, i) => v - before[i]!);
  await m.click(place);
  await m.enter('9');
  return { ...m, moved, grid };
}

test('a message after an entry moves no cell, so the next click is on the cell that shows', async () => {
  const { q, moved, grid, texts } = await record('packaged');
  expect([moved, ...grid]).toEqual([0, 0, 0]);
  expect(q('.xlsx-canvas').nextElementSibling).toBe(q('.xlsx-status-strip'));
  expect(q('.xlsx-status-strip').nextElementSibling).toBe(q('.xlsx-footer'));
  expect(await texts('D5', 'E4', 'E5', 'E6')).toEqual(['12.6', 'Used', '9', '56']);
});

test('control: with the strip above the grid, the same click is on the header', async () => {
  const { moved, texts } = await record('above');
  expect(moved).toBe(MESSAGE);
  expect(await texts('D5', 'E4', 'E5')).toEqual(['12.6', '9', '55']);
});

test('in the last visible row, a message does not scroll the grid from the next click', async () => {
  const m = await open();
  // The last row that shows whole while no message shows.
  const { bottom } = m.q('.xlsx-canvas').getBoundingClientRect();
  let last = 5;
  while (m.pointOf(last, 4).clientY + ROW / 2 <= bottom) last += 1;
  cleanup();
  const { moved, grid, texts } = await record('packaged', last - 1, last);
  expect([moved, ...grid]).toEqual([0, 0, 0]);
  expect(await texts(`D${last - 1}`, `E${last - 1}`, `E${last}`, `E${last + 1}`)).toEqual([
    '12.6',
    String(49 + last),
    '9',
    String(51 + last),
  ]);
  cleanup();
  // The control: a strip in a box of the host keeps no room. Its message takes the last row, and the
  // same click is on the record after the one that the user aimed at.
  const boxed = await record('boxed', last + 1, last + 2);
  expect(boxed.grid[0]).toBeGreaterThan(0);
  expect(boxed.grid[1]).toBe(-MESSAGE);
  expect(await boxed.texts(`E${last + 2}`, `E${last + 3}`)).toEqual([String(52 + last), '9']);
});

test('no message, refusal, or end of one changes the grid', async () => {
  const { editor, q, step, enter } = await open();
  const strip = q('.xlsx-status-strip');
  const shape = () => [
    getComputedStyle(strip).height,
    q('.xlsx-scroller').clientHeight,
    q('.xlsx-scroller').scrollTop,
  ];
  await step(() => editor.select({ row: 8, col: 3 }));
  const empty = shape();
  expect(empty[0]).toBe('29px');
  await enter('=SUM(');
  await waitFor(() => expect(q('.xlsx-refusal')).not.toBeNull());
  expect(shape()).toEqual(empty);
  await step(() => fireEvent.keyDown(q('.xlsx-cell-editor'), { key: 'Escape' }));
  await waitFor(() => expect(q('.xlsx-refusal')).toBeNull());
  expect(shape()).toEqual(empty);
  await enter('12.6');
  await waitFor(() => expect(strip.textContent).toContain('out of date'));
  expect(q('.xlsx-status-more').hidden).toBe(true);
  await enter('=SUM(');
  await waitFor(() => expect(q('.xlsx-refusal')).not.toBeNull());
  expect(shape()).toEqual(empty);
  // The strip keeps a place for the warning beside the refusal, and its live node has the full text.
  const warned = [...strip.querySelectorAll('[data-pinned]')];
  expect(warned.map((el) => el.querySelector('.xlsx-notice-full')!.textContent)).toEqual([
    expect.stringContaining('A corner mark flags them. ƒx means no result.'),
  ]);
  expect(warned[0]!.getAttribute('role')).toBe('status');
  // The stale notice shows its short text now, so the button gives the full one.
  const more = q('.xlsx-status-more');
  await waitFor(() => expect(more.hidden).toBe(false));
  expect([more.getAttribute('aria-label'), more.getAttribute('aria-expanded')]).toEqual([
    'Message details',
    'false',
  ]);
  await step(() => fireEvent.click(more));
  expect([strip.hasAttribute('data-open'), more.getAttribute('aria-expanded')]).toEqual([
    true,
    'true',
  ]);
  expect(shape().slice(1)).toEqual(empty.slice(1));
  // One Escape closes the texts, and the next one ends the edit, its refusal, and the button.
  const escape = () => step(() => fireEvent.keyDown(q('.xlsx-cell-editor'), { key: 'Escape' }));
  await escape();
  expect([strip.hasAttribute('data-open'), q('.xlsx-refusal') !== null]).toEqual([false, true]);
  await escape();
  await waitFor(() => expect(q('.xlsx-refusal')).toBeNull());
  await waitFor(() => expect(more.hidden).toBe(true));
  expect(shape()).toEqual(empty);
});

test('a refused edit stays in view over an on-screen keyboard, and its listeners go with it', async () => {
  const had = Object.getOwnPropertyDescriptor(window, 'visualViewport');
  const seen = Object.assign(new EventTarget(), { offsetTop: 0, height: window.innerHeight });
  let listeners = 0;
  const { addEventListener: add, removeEventListener: remove } = seen;
  seen.addEventListener = (...args: Parameters<typeof add>) => {
    listeners += 1;
    add.apply(seen, args);
  };
  seen.removeEventListener = (...args: Parameters<typeof remove>) => {
    listeners -= 1;
    remove.apply(seen, args);
  };
  Object.defineProperty(window, 'visualViewport', { configurable: true, value: seen });
  try {
    const { view, q, step, editor, enter } = await open();
    await step(() => editor.select({ row: 8, col: 3 }));
    // The keyboard of the open edit leaves the first 300 pixels of the window.
    seen.height = 300;
    await enter('=SUM(');
    const refusal = () => q('.xlsx-refusal');
    await waitFor(() => expect(refusal()).not.toBeNull());
    const field = q('.xlsx-cell-editor').getBoundingClientRect();
    // It is above the open cell editor, which is at the end of the visible part.
    await waitFor(() => expect(refusal().getBoundingClientRect().bottom).toBe(field.top));
    expect(field.bottom).toBeGreaterThan(300 - MESSAGE);
    expect(refusal().hasAttribute('data-lifted')).toBe(true);
    seen.height = window.innerHeight;
    seen.dispatchEvent(new Event('resize'));
    await waitFor(() => expect(refusal().hasAttribute('data-lifted')).toBe(false));
    expect(refusal().style.top).toBe('');
    expect(listeners).toBe(2);
    // Escape ends the edit and its refusal.
    await step(() => fireEvent.keyDown(q('.xlsx-cell-editor'), { key: 'Escape' }));
    await waitFor(() => expect(refusal()).toBeNull());
    expect(listeners).toBe(0);
    // The page removes the editor while a refusal shows.
    await enter('=SUM(');
    await waitFor(() => expect(listeners).toBe(2));
    await step(() => view.unmount());
    expect(listeners).toBe(0);
  } finally {
    if (had) Object.defineProperty(window, 'visualViewport', had);
    else delete (window as { visualViewport?: unknown }).visualViewport;
  }
});
