// The Vue twin of packages/react/src/__tests__/frozen-navigation.test.tsx: Home, End, and
// Mod+Home on a sheet with a frozen row and column. The key moves the active cell, the browser does not scroll the grid,
// and the text fields of the formula bar keep both keys.

import { afterEach, expect, test } from 'bun:test';
import { fireEvent, waitFor } from '@testing-library/react';
import { h, nextTick } from 'vue';
import { buildXlsx, c, row } from '../../../scripts/fixtures/builder.ts';
import { XlsxEditor, type XlsxEditorInstance } from '../src/index.ts';
import { FONTS, mount, unmountAll } from './mount.ts';

afterEach(unmountAll);

const workbook = buildXlsx({
  sheets: [
    {
      name: 'S',
      rows:
        row(1, [c('A1', 'Item'), c('B1', 'Net'), c('C1', 'Gross')]) +
        row(2, [c('A2', 'Paper'), c('B2', 10), c('C2', 12)]),
      viewChildren:
        '<pane xSplit="1" ySplit="1" topLeftCell="B2" activePane="bottomRight" state="frozen"/>',
    },
  ],
});

/** Let the editor paint: the second paint applies the opening scroll of `@topLeftCell`. */
const painted = async () => {
  for (let i = 0; i < 4; i += 1) await new Promise((done) => requestAnimationFrame(done));
};

async function open() {
  let editor: XlsxEditorInstance | null = null;
  const view = mount(() =>
    h('div', { style: { height: '400px' } }, [
      h(XlsxEditor, {
        document: workbook,
        fonts: FONTS,
        onReady: (v: XlsxEditorInstance) => (editor = v),
      }),
    ])
  );
  await waitFor(() => expect(editor?.snapshot().status).toBe('ready'), { timeout: 5000 });
  await nextTick();
  const grid = view.container.querySelector<HTMLElement>('.xlsx-scroller')!;
  editor!.focus();
  await painted();
  return { view, editor: editor!, grid };
}

test('End and Mod+Home move the active cell, and the browser does not scroll', async () => {
  const { editor, grid } = await open();
  editor.select({ row: 1, col: 0 });
  // `fireEvent` returns false when the editor took the key.
  expect(fireEvent.keyDown(grid, { key: 'End' })).toBe(false);
  expect(editor.snapshot().selectionRef).toBe('C2');
  for (const mod of [{ ctrlKey: true }, { metaKey: true }]) {
    editor.select({ row: 1, col: 2 });
    grid.scrollTop = 900;
    fireEvent.scroll(grid);
    await painted();
    expect(grid.scrollTop).toBe(900);
    expect(fireEvent.keyDown(grid, { key: 'Home', ...mod })).toBe(false);
    expect(editor.snapshot().selectionRef).toBe('A1');
    await waitFor(() => expect(grid.scrollTop).toBe(0));
  }
});

test('Home scrolls the columns after a frozen column back, and keeps the scroll of the rows', async () => {
  const { editor, grid } = await open();
  editor.select({ row: 0, col: 2 });
  [grid.scrollLeft, grid.scrollTop] = [900, 700];
  fireEvent.scroll(grid);
  await painted();
  expect([grid.scrollLeft, grid.scrollTop]).toEqual([900, 700]);
  expect(fireEvent.keyDown(grid, { key: 'Home' })).toBe(false);
  expect(editor.snapshot().selectionRef).toBe('A1');
  await waitFor(() => expect(grid.scrollLeft).toBe(0));
  expect(grid.scrollTop).toBe(700);
});

test('the fields of the formula bar keep both keys', async () => {
  const { view, editor } = await open();
  editor.select({ row: 1, col: 0 });
  await nextTick();
  for (const name of ['Cell reference', 'Cell content']) {
    const field = view.getByLabelText(name);
    field.focus();
    expect(fireEvent.keyDown(field, { key: 'End' })).toBe(true);
    expect(fireEvent.keyDown(field, { key: 'Home', ctrlKey: true })).toBe(true);
    expect(editor.snapshot().selectionRef).toBe('A2');
  }
});
