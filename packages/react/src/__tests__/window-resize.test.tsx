/** @jsxImportSource react */
// A smaller editor keeps an open edit in the window: the size watch of the grid runs through the
// React adapter, and the adapter keeps the cell editor, its text, its caret, and the focus.

import { afterAll, afterEach, beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { act, cleanup, fireEvent, render, waitFor } from '@testing-library/react';
import { buildXlsx, c, row } from '../../../../scripts/fixtures/builder.ts';
import { XlsxEditor, type FontSource, type XlsxEditorInstance } from '../index.ts';

const fontsDir = join(
  dirname(
    Bun.resolveSync('@docx-editor.dev/fonts/package.json', join(import.meta.dir, '../../../core'))
  ),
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

// happy-dom lays nothing out: the grid has the size of `size`, and `resized` tells its watchers.
const size = { clientWidth: 1280, clientHeight: 640 };
const proto = HTMLElement.prototype;
const keys = ['clientWidth', 'clientHeight'] as const;
const saved = keys.map((k) => Object.getOwnPropertyDescriptor(Element.prototype, k));
const Observer = window.ResizeObserver;
const watchers = new Set<() => void>();
const resized = () => watchers.forEach((run) => run());
beforeAll(() => {
  keys.forEach((k, i) =>
    Object.defineProperty(proto, k, {
      configurable: true,
      get(this: HTMLElement) {
        if (this.classList.contains('xlsx-scroller')) return size[k];
        return saved[i]?.get?.call(this) ?? 0;
      },
    })
  );
  window.ResizeObserver = class {
    #run: () => void;
    constructor(run: ResizeObserverCallback) {
      this.#run = () => run([], this);
    }
    observe(el: Element) {
      if (el.classList.contains('xlsx-scroller')) watchers.add(this.#run);
    }
    unobserve() {}
    disconnect() {
      watchers.delete(this.#run);
    }
  };
});
afterAll(() => {
  keys.forEach((k) => delete (proto as unknown as Record<string, unknown>)[k]);
  window.ResizeObserver = Observer;
});
afterEach(cleanup);

const workbook = buildXlsx({
  sheets: [{ name: 'S', rows: row(1, [c('A1', 1)]) + row(26, [c('I26', 12, { f: 'A1*12' })]) }],
});

test('a narrower and shorter editor keeps the open edit in the window', async () => {
  let editor: XlsxEditorInstance | null = null;
  const view = render(
    <XlsxEditor document={workbook} fonts={FONTS} onReady={(e) => (editor = e)} />
  );
  const find = <T extends HTMLElement>(name: string) =>
    view.container.querySelector<T>(`.xlsx-${name}`)!;
  await waitFor(() => expect(find('grid').querySelector('canvas')).not.toBeNull(), {
    timeout: 5000,
  });
  await act(async () => void editor!.selectReference('I26'));
  fireEvent.keyDown(find('scroller'), { key: 'F2' });
  const input = find<HTMLTextAreaElement>('cell-editor');
  fireEvent.input(input, { target: { value: '=A1*125' } });
  input.setSelectionRange(3, 5);
  await waitFor(() => expect(parseFloat(input.style.left)).toBeGreaterThan(390));
  expect(find('scroller').scrollLeft).toBe(0);

  Object.assign(size, { clientWidth: 390, clientHeight: 300 });
  await act(async () => resized());
  await waitFor(() => expect(parseFloat(input.style.left)).toBeLessThan(390));
  expect(parseFloat(input.style.top)).toBeLessThan(300);
  // The field ends at the edge of the grid.
  const { left, minWidth, maxWidth } = input.style;
  expect(parseFloat(left) + parseFloat(maxWidth)).toBeCloseTo(390, 1);
  expect(parseFloat(minWidth)).toBeLessThanOrEqual(parseFloat(maxWidth));
  expect(find('scroller').scrollLeft).toBeGreaterThan(0);
  expect(input.hasAttribute('data-offscreen')).toBe(false);
  expect(find('cell-editor')).toBe(input);
  expect(document.activeElement).toBe(input);
  expect([input.value, input.selectionStart, input.selectionEnd]).toEqual(['=A1*125', 3, 5]);
  expect(editor!.snapshot().editText).toBe('=A1*125');
  expect(editor!.snapshot().selectionRef).toBe('I26');
});

// As a browser lays it out, the footer takes 33 pixels of the grid while it has totals.
const TALL = 557;
const SHORT = 524;
const footerSize = (root: ParentNode) => {
  const has = !!root.querySelector('.xlsx-selection-total');
  return { clientWidth: 390, clientHeight: has ? SHORT : TALL };
};
const numbers = buildXlsx({
  sheets: [
    {
      name: 'S',
      rows: Array.from({ length: 60 }, (_, i) => row(i + 1, [c(`A${i + 1}`, i + 1)])).join(''),
    },
  ],
});

test('a footer that grows for the totals leaves the new row of the selection in the window', async () => {
  let editor: XlsxEditorInstance | null = null;
  Object.assign(size, { clientWidth: 390, clientHeight: TALL });
  const view = render(
    <XlsxEditor document={numbers} fonts={FONTS} onReady={(e) => (editor = e)} />
  );
  const find = <T extends HTMLElement>(name: string) =>
    view.container.querySelector<T>(`.xlsx-${name}`)!;
  await waitFor(() => expect(find('grid').querySelector('canvas')).not.toBeNull(), {
    timeout: 5000,
  });
  await act(async () => void editor!.selectReference('A27'));
  expect(find('scroller').scrollTop).toBe(0);

  fireEvent.keyDown(find('scroller'), { key: 'ArrowDown', shiftKey: true });
  expect(editor!.snapshot().selectionRef).toBe('A27:A28');
  expect(find('selection-totals').textContent).toContain('55');
  Object.assign(size, footerSize(view.container));
  expect(size.clientHeight).toBe(SHORT);
  await act(async () => resized());
  // Row 28 ends at 560 pixels: the grid shows it whole, and row 27 too.
  await waitFor(() => expect(find('scroller').scrollTop).toBe(28 * 20 - SHORT));
});
