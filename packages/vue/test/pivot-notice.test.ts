// The pivot table notice of the status strip (change `workbook-pivot-tables`, task 1.4): the
// adapter renders the notice that core gives (`statusView`) as a live status node. It shows
// stored output on the report sheet, stale output after a source edit, and stored output again
// after undo. No notice says that a pivot table is current. The workbook is the small synthetic
// worked case of `scripts/fixtures/pivot-report-cases.ts`.
// The Vue twin of the React adapter's `pivot-notice.test.tsx`: Vue renders in the next
// microtask, so a step waits for `nextTick` before it reads the DOM.

import { afterEach, describe, expect, test } from 'bun:test';
import { waitFor } from '@testing-library/react';
import { h, nextTick } from 'vue';
import {
  buildPivotWorkbook,
  PIVOT_REPORT_CASES,
} from '../../../scripts/fixtures/pivot-report-cases.ts';
import {
  StatusMessage,
  XlsxEditorContent,
  XlsxEditorRoot,
  XlsxEditorViewport,
  type XlsxEditorInstance,
} from '../src/index.ts';
import { FONTS, mount, unmountAll } from './mount.ts';

afterEach(unmountAll);

const STORED =
  'The pivot table Sales on Report shows stored values. The editor does not refresh pivot tables. 1 other pivot table shows only stored output.';
const STALE =
  'The pivot table Sales on Report may be out of date. An edit may have changed its source cells. The editor shows stored values. 1 other pivot table can also be out of date.';

async function open(bytes: Uint8Array) {
  let viewer: XlsxEditorInstance | null = null;
  const view = mount(() =>
    h(
      XlsxEditorRoot,
      { document: bytes, fonts: FONTS, onReady: (v: XlsxEditorInstance) => (viewer = v) },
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
  return { view, viewer: viewer! };
}

/** The live status nodes of the strip, in order. */
const notices = (container: HTMLElement) =>
  [...container.querySelectorAll<HTMLElement>('.xlsx-status-strip > .xlsx-notice')].map((n) => ({
    role: n.getAttribute('role'),
    full: n.querySelector('.xlsx-notice-full')?.textContent ?? '',
  }));

/** The text of the pivot table notice after the next render. */
async function pivotText(container: HTMLElement): Promise<string> {
  await nextTick();
  return notices(container)[3]!.full;
}

describe('the pivot table notice of the Vue adapter', () => {
  test('the report sheet shows stored output; a source edit shows stale output; undo restores it', async () => {
    const { view, viewer } = await open(buildPivotWorkbook());
    // The source sheet shows the notice mounted with no text, so a later text is announced.
    expect(notices(view.container)[3]).toEqual({ role: 'status', full: '' });
    viewer.setActiveSheet(1);
    expect(await pivotText(view.container)).toBe(STORED);
    viewer.setActiveSheet(0);
    viewer.enterValue('25', { row: 1, col: 2 });
    expect(await pivotText(view.container)).toBe(STALE);
    viewer.undo();
    viewer.setActiveSheet(1);
    expect(await pivotText(view.container)).toBe(STORED);
    viewer.redo();
    viewer.setActiveSheet(1);
    expect(await pivotText(view.container)).toBe(STALE);
  });

  test('a report with no stored cells shows missing output', async () => {
    const { view, viewer } = await open(PIVOT_REPORT_CASES['missing-output']());
    viewer.setActiveSheet(1);
    expect(await pivotText(view.container)).toBe(
      'The pivot table Sales on Report has no stored cells. Saving keeps the pivot table.'
    );
  });

  test('a cache that states invalid shows stale output from the open', async () => {
    const { view, viewer } = await open(PIVOT_REPORT_CASES['invalid-cache']());
    viewer.setActiveSheet(1);
    expect(await pivotText(view.container)).toContain(
      'may be out of date. The file marks its data for refresh.'
    );
  });
});
