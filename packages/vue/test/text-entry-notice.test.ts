// The notice of entered text that looks like a number or a date, in the Vue adapter: a live
// status node that is mounted before the entry, so a screen reader announces its text. Core gives
// the notice (`text-entries.ts`).

import { afterEach, expect, test } from 'bun:test';
import { waitFor } from '@testing-library/react';
import { h, nextTick } from 'vue';
import { buildXlsx, c, row } from '../../../scripts/fixtures/builder.ts';
import {
  StatusMessage,
  XlsxEditorContent,
  XlsxEditorRoot,
  XlsxEditorViewport,
  type XlsxEditorInstance,
} from '../src/index.ts';
import { FONTS, mount, unmountAll } from './mount.ts';

afterEach(unmountAll);

test('an entry fills the live notice, a correction empties it, and an undo or a paste fills it', async () => {
  const ref: { viewer: XlsxEditorInstance | null } = { viewer: null };
  const book = buildXlsx({
    sheets: [{ name: 'S', rows: row(1, [c('A1', 'Kg')]) + row(2, [c('A2', 3.5)]) }],
  });
  const view = mount(() =>
    h(
      XlsxEditorRoot,
      { document: book, fonts: FONTS, onReady: (v: XlsxEditorInstance) => (ref.viewer = v) },
      {
        default: () =>
          h(XlsxEditorViewport, { style: { height: '400px' } }, () => [
            h(StatusMessage),
            h(XlsxEditorContent),
          ]),
      }
    )
  );
  await waitFor(() => expect(ref.viewer?.snapshot().status).toBe('ready'), { timeout: 5000 });
  await nextTick();
  const viewer = ref.viewer!;
  // The notices of a paste below a table, a replaced formula, and an unknown name come first.
  const node = view.container.querySelectorAll<HTMLElement>(
    '.xlsx-status-strip > .xlsx-notice'
  )[3]!;
  const full = () => node.querySelector('.xlsx-notice-full')?.textContent ?? '';
  expect(node.getAttribute('role')).toBe('status');
  expect(full()).toBe('');
  viewer.enterValue('1,2', { row: 2, col: 0 });
  await nextTick();
  expect(full()).toContain('A3 holds text, not a number');
  viewer.enterValue('1.2', { row: 2, col: 0 });
  await nextTick();
  expect(full()).toBe('');
  viewer.undo();
  await nextTick();
  expect(full()).toContain('A3 holds text, not a number');
  viewer.redo();
  await nextTick();
  expect(full()).toBe('');
  viewer.select({ row: 3, col: 0 });
  viewer.paste({ text: '0,4\n2.5\n7,5' });
  await nextTick();
  expect(full()).toContain('A4 holds text');
  expect(full()).toContain('1 other cell needs a check.');
});
