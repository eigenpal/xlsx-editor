// The notice for a new row in a filtered list has a live status and a close button.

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
  let viewer: XlsxEditorInstance | null = null;
  const { container } = mount(() =>
    h(
      XlsxEditorRoot,
      { document, fonts: FONTS, onReady: (v: XlsxEditorInstance) => (viewer = v) },
      {
        default: () =>
          h(XlsxEditorViewport, { style: { height: '400px' } }, () => [
            h(StatusMessage),
            h(XlsxEditorContent),
          ]),
      }
    )
  );
  await waitFor(() => expect(viewer?.snapshot().status).toBe('ready'), { timeout: 5000 });
  await nextTick();
  const button = (name: string) =>
    container.querySelector<HTMLButtonElement>(`button[aria-label="${name}"]`);
  return { button, viewer: viewer! as XlsxEditorInstance };
}

test('the steps of a refused insert show on the other sheet, and a button closes them', async () => {
  const { button, viewer } = await open();
  viewer.select({ row: 2, col: 0 });
  viewer.insertRows();
  await nextTick();
  expect(button(STEPS)).toBeNull();
  viewer.setActiveSheet(1);
  await nextTick();
  const notice = button(STEPS)!.closest('.xlsx-notice')!;
  expect(notice.getAttribute('role')).toBe('status');
  expect(notice.textContent).toContain('Report!A1 can be an opening or a closing balance.');
  button(STEPS)!.click();
  await nextTick();
  expect(button(STEPS)).toBeNull();
  expect(viewer.snapshot().insertSteps).toBeNull();
});

test('a row below the filter gives its notice, and a button closes it', async () => {
  const { button, viewer } = await open();
  viewer.select({ row: 4, col: 0 });
  viewer.insertRows();
  await nextTick();
  expect(button(BELOW)!.closest('.xlsx-notice')!.textContent).toContain(
    'Row 5 is outside the filter A1:B4.'
  );
  button(BELOW)!.click();
  await nextTick();
  expect(button(BELOW)).toBeNull();
});

test('a changed day shows the formula that is missing, and a button closes the notice', async () => {
  const { button, viewer } = await open(DAYS);
  viewer.select({ row: 1, col: 0 });
  viewer.enterValue('3');
  await nextTick();
  const name = 'Close the steps for row 2';
  const notice = button(name)!.closest('.xlsx-notice')!;
  expect(notice.getAttribute('role')).toBe('status');
  expect(notice.textContent).toContain('Enter =SUMIF(A:A,A2,B:B) in Bank!C2.');
  button(name)!.click();
  await nextTick();
  expect(viewer.snapshot().insertSteps).toBeNull();
  expect(button(name)).toBeNull();
});
