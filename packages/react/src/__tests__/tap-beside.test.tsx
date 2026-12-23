/** @jsxImportSource react */
// A tap on a cell beside the open cell editor, in happy-dom (`bun run test:dom`). A browser can
// send the tap to the text field near it, and only the point of the event says where the user
// tapped. The tap commits the draft and selects that cell, a double tap edits it, and the name box
// follows, as for a mouse (`tap-beside.test.ts` in `packages/core`). The Vue twin is
// packages/vue/test/tap-beside.test.ts.

import { afterAll, afterEach, beforeAll, expect, test } from 'bun:test';
import { act, cleanup, fireEvent, render, waitFor } from '@testing-library/react';
import { buildXlsx, c, row } from '../../../../scripts/fixtures/builder.ts';
import { XlsxEditor, type XlsxEditorInstance } from '../index.ts';
import { FONTS } from './toolbar-stubs.tsx';

afterEach(cleanup);

// happy-dom gives each element no size: the grid needs a window to paint its cells.
const SIZES = { clientWidth: 600, clientHeight: 400 } as const;
const names = Object.keys(SIZES) as (keyof typeof SIZES)[];
const own = names.map((k) => Object.getOwnPropertyDescriptor(HTMLElement.prototype, k));
beforeAll(() => {
  for (const k of names)
    Object.defineProperty(HTMLElement.prototype, k, { configurable: true, get: () => SIZES[k] });
});
afterAll(() => {
  for (const [i, k] of names.entries()) {
    if (own[i]) Object.defineProperty(HTMLElement.prototype, k, own[i]);
    else delete (HTMLElement.prototype as unknown as Record<string, unknown>)[k];
  }
});

const rows = [1, 2, 3, 4].map((r) => row(r, [c(`A${r}`, `PAY-${r}`), c(`B${r}`, 100 + r)]));
const workbook = buildXlsx({ sheets: [{ name: 'Payments', headings: true, rows: rows.join('') }] });
const px = (v: string) => Number.parseFloat(v);

/** The editor with a draft of 55 in B3. */
async function open() {
  let viewer: XlsxEditorInstance | null = null;
  const view = render(
    <div style={{ height: 400 }}>
      <XlsxEditor document={workbook} fonts={FONTS} onReady={(v) => (viewer = v)} />
    </div>
  );
  const q = <T extends HTMLElement>(s: string) => view.container.querySelector<T>(s)!;
  await waitFor(() => expect(q('.xlsx-head[data-row="3"]')).not.toBeNull(), { timeout: 5000 });
  const editor = viewer!;
  const step = async (run: () => unknown) => act(async () => void run());
  await step(() => editor.select({ row: 2, col: 1 }));
  await step(() => editor.beginEdit('55'));
  const input = q<HTMLTextAreaElement>('.xlsx-cell-editor');
  const [col, line] = [q('.xlsx-head[data-col="1"]'), q('.xlsx-head[data-row="1"]')];
  // The middle of B2.
  const at = {
    clientX: px(col.parentElement!.style.left) + px(col.style.left) + px(col.style.width) / 2,
    clientY: px(line.parentElement!.style.top) + px(line.style.top) + px(line.style.height) / 2,
  };
  /** A tap at B2 that the browser sends to the field, with `on` at its point. */
  const tap = async (on: Element, detail: number) => {
    const { elementFromPoint } = document;
    document.elementFromPoint = () => on;
    const init = { ...at, pointerId: 1, pointerType: 'touch', button: 0 };
    await step(() => fireEvent.pointerDown(input, init));
    await step(() => fireEvent.pointerUp(input, init));
    document.elementFromPoint = elementFromPoint;
    const target = input.hidden ? q('.xlsx-grid') : input;
    await step(() => fireEvent.click(target, { ...at, detail }));
    if (detail === 2) await step(() => fireEvent.doubleClick(target, { ...at, detail }));
  };
  const nameBox = view.getByLabelText('Cell reference') as HTMLInputElement;
  return { editor, q, input, tap, step, nameBox };
}

test('a double tap beside the cell editor keeps the draft and edits the tapped cell', async () => {
  const { editor, q, input, tap, step, nameBox } = await open();
  await tap(q('.xlsx-grid'), 1);
  expect([nameBox.value, input.hidden]).toEqual(['B2', true]);
  await tap(q('.xlsx-grid'), 2);
  expect([nameBox.value, input.hidden, input.value]).toEqual(['B2', false, '102']);
  await step(() => editor.setEditText('1029'));
  await step(() => editor.commitEdit());
  const texts: unknown[] = [];
  for (const r of [1, 2]) {
    await step(() => editor.select({ row: r, col: 1 }));
    texts.push(editor.snapshot().activeCell?.content);
  }
  expect(texts).toEqual(['1029', '55']);
});

test('a double tap on the cell editor stays in it', async () => {
  const { editor, input, tap, nameBox } = await open();
  for (const detail of [1, 2]) await tap(input, detail);
  expect([nameBox.value, input.hidden, input.value]).toEqual(['B3', false, '55']);
  expect(editor.snapshot().editing).toBe(true);
});
