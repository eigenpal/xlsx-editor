/** @jsxImportSource react */
// The notice of entered text that looks like a number or a date, in the React adapter: a live
// status node that is mounted before the entry, so a screen reader announces its text. Core gives
// the notice (`text-entries.ts`).

import { afterEach, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { act, cleanup, render, waitFor } from '@testing-library/react';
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

afterEach(cleanup);

test('an entry fills the live notice, a correction empties it, and an undo or a paste fills it', async () => {
  const ref: { viewer: XlsxEditorInstance | null } = { viewer: null };
  const book = buildXlsx({
    sheets: [{ name: 'S', rows: row(1, [c('A1', 'Kg')]) + row(2, [c('A2', 3.5)]) }],
  });
  const view = render(
    <XlsxEditor.Root document={book} fonts={FONTS} onReady={(v) => (ref.viewer = v)}>
      <XlsxEditor.Viewport style={{ height: 400 }}>
        <XlsxEditor.StatusMessage />
        <XlsxEditor.Content />
      </XlsxEditor.Viewport>
    </XlsxEditor.Root>
  );
  await waitFor(() => expect(ref.viewer?.snapshot().status).toBe('ready'), { timeout: 5000 });
  const viewer = ref.viewer!;
  // The notices of a paste below a table, a replaced formula, and an unknown name come first.
  const node = view.container.querySelectorAll<HTMLElement>(
    '.xlsx-status-strip > .xlsx-notice'
  )[3]!;
  const full = () => node.querySelector('.xlsx-notice-full')?.textContent ?? '';
  expect(node.getAttribute('role')).toBe('status');
  expect(full()).toBe('');
  act(() => void viewer.enterValue('1,2', { row: 2, col: 0 }));
  expect(full()).toContain('A3 holds text, not a number');
  act(() => void viewer.enterValue('1.2', { row: 2, col: 0 }));
  expect(full()).toBe('');
  act(() => void viewer.undo());
  expect(full()).toContain('A3 holds text, not a number');
  act(() => void viewer.redo());
  expect(full()).toBe('');
  act(() => void viewer.select({ row: 3, col: 0 }));
  act(() => void viewer.paste({ text: '0,4\n2.5\n7,5' }));
  expect(full()).toContain('A4 holds text');
  expect(full()).toContain('1 other cell needs a check.');
});
