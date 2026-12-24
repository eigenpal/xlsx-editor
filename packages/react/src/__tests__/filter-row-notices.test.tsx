/** @jsxImportSource react */
// The notice for a new row in a filtered list has a live status and a close button.

import { afterEach, expect, test } from 'bun:test';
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

afterEach(cleanup);

const STEPS = 'Close the steps for the new row';
const BELOW = 'Close the notice about rows outside the filter';
/** The list A1:B4 with a balance in B, and one link to the balance of row 2. */
const BOOK = buildXlsx({
  sheets: [
    {
      name: 'Bank',
      rows:
        row(1, [c('A1', 'Amount'), c('B1', 'Balance')]) +
        [2, 3, 4]
          .map((r) => row(r, [c(`A${r}`, r), c(`B${r}`, 0, { f: `SUM(A$1:A${r})` })]))
          .join(''),
      beforeMerges: '<autoFilter ref="A1:B4"/>',
    },
    { name: 'Report', rows: row(1, [c('A1', 0, { f: 'Bank!B2' })]) },
  ],
});

/** Two payments of one day, whose total is in row 3, and a report over the totals. */
const DAYS = buildXlsx({
  sheets: [
    {
      name: 'Bank',
      rows:
        row(1, [c('A1', 'Day'), c('B1', 'Amount'), c('C1', 'Total')]) +
        row(2, [c('A2', 1), c('B2', 10)]) +
        row(3, [c('A3', 1), c('B3', 20), c('C3', 0, { f: 'SUMIF(A:A,A3,B:B)' })]) +
        row(4, [c('A4', 2), c('B4', 40), c('C4', 0, { f: 'SUMIF(A:A,A4,B:B)' })]),
      beforeMerges: '<autoFilter ref="A1:C4"/>',
    },
    { name: 'Report', rows: row(1, [c('A1', 0, { f: 'SUM(Bank!C2:C4)' })]) },
  ],
});

async function open(document = BOOK) {
  const ref: { viewer: XlsxEditorInstance | null } = { viewer: null };
  const view = render(
    <XlsxEditor.Root document={document} fonts={FONTS} onReady={(v) => (ref.viewer = v)}>
      <XlsxEditor.Viewport style={{ height: 400 }}>
        <XlsxEditor.StatusMessage />
        <XlsxEditor.Content />
      </XlsxEditor.Viewport>
    </XlsxEditor.Root>
  );
  await waitFor(() => expect(ref.viewer?.snapshot().status).toBe('ready'), { timeout: 5000 });
  return { view, viewer: ref.viewer! };
}

test('the steps of a refused insert show on the other sheet, and a button closes them', async () => {
  const { view, viewer } = await open();
  act(() => void viewer.select({ row: 2, col: 0 }));
  act(() => void viewer.insertRows());
  expect(view.queryByRole('button', { name: STEPS })).toBeNull();
  act(() => void viewer.setActiveSheet(1));
  const button = view.getByRole('button', { name: STEPS });
  const notice = button.closest('.xlsx-notice')!;
  expect(notice.getAttribute('role')).toBe('status');
  expect(notice.textContent).toContain('Report!A1 can be an opening or a closing balance.');
  fireEvent.click(button);
  expect(view.queryByRole('button', { name: STEPS })).toBeNull();
  expect(viewer.snapshot().insertSteps).toBeNull();
});

test('a row below the filter gives its notice, and a button closes it', async () => {
  const { view, viewer } = await open();
  act(() => void viewer.select({ row: 4, col: 0 }));
  act(() => void viewer.insertRows());
  const button = view.getByRole('button', { name: BELOW });
  expect(button.closest('.xlsx-notice')!.textContent).toContain(
    'Row 5 is outside the filter A1:B4.'
  );
  fireEvent.click(button);
  expect(view.queryByRole('button', { name: BELOW })).toBeNull();
});

test('a changed day shows the formula that is missing, and a button closes the notice', async () => {
  const { view, viewer } = await open(DAYS);
  act(() => void viewer.select({ row: 1, col: 0 }));
  act(() => void viewer.enterValue('3'));
  const button = view.getByRole('button', { name: 'Close the steps for row 2' });
  const notice = button.closest('.xlsx-notice')!;
  expect(notice.getAttribute('role')).toBe('status');
  expect(notice.textContent).toContain('Enter =SUMIF(A:A,A2,B:B) in Bank!C2.');
  fireEvent.click(button);
  expect(viewer.snapshot().insertSteps).toBeNull();
  expect(view.queryByRole('button', { name: 'Close the steps for row 2' })).toBeNull();
});
