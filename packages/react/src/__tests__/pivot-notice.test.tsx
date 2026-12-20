/** @jsxImportSource react */
// The pivot table notice of the status strip (change `workbook-pivot-tables`, task 1.4): the
// adapter renders the notice that core gives (`statusView`) as a live status node. It shows
// stored output on the report sheet, stale output after a source edit, and stored output again
// after undo. No notice says that a pivot table is current. The workbook is the small synthetic
// worked case of `scripts/fixtures/pivot-report-cases.ts`.

import { afterEach, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { act, cleanup, render, waitFor } from '@testing-library/react';
import {
  buildPivotWorkbook,
  PIVOT_REPORT_CASES,
} from '../../../../scripts/fixtures/pivot-report-cases.ts';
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

const STORED =
  'The pivot table Sales on Report shows stored values. The editor does not refresh pivot tables. 1 other pivot table shows only stored output.';
const STALE =
  'The pivot table Sales on Report may be out of date. An edit may have changed its source cells. The editor shows stored values. 1 other pivot table can also be out of date.';

async function open(bytes: Uint8Array) {
  const ref: { viewer: XlsxEditorInstance | null } = { viewer: null };
  const view = render(
    <XlsxEditor.Root document={bytes} fonts={FONTS} onReady={(v) => (ref.viewer = v)}>
      <XlsxEditor.Viewport style={{ height: 400 }}>
        <XlsxEditor.StatusMessage />
        <XlsxEditor.Content />
      </XlsxEditor.Viewport>
    </XlsxEditor.Root>
  );
  await waitFor(() => expect(ref.viewer?.snapshot().status).toBe('ready'), { timeout: 5000 });
  return { view, viewer: ref.viewer! };
}

/** The live status nodes of the strip, in order. */
const notices = (container: HTMLElement) =>
  [...container.querySelectorAll<HTMLElement>('.xlsx-status-strip > .xlsx-notice')].map((n) => ({
    role: n.getAttribute('role'),
    full: n.querySelector('.xlsx-notice-full')?.textContent ?? '',
  }));

const pivotText = (container: HTMLElement) => notices(container)[1]!.full;

describe('the pivot table notice of the React adapter', () => {
  test('the report sheet shows stored output; a source edit shows stale output; undo restores it', async () => {
    const { view, viewer } = await open(buildPivotWorkbook());
    // The source sheet shows the notice mounted with no text, so a later text is announced.
    expect(notices(view.container)[1]).toEqual({ role: 'status', full: '' });
    act(() => void viewer.setActiveSheet(1));
    expect(pivotText(view.container)).toBe(STORED);
    act(() => void viewer.setActiveSheet(0));
    act(() => void viewer.enterValue('25', { row: 1, col: 2 }));
    expect(pivotText(view.container)).toBe(STALE);
    act(() => void viewer.undo());
    act(() => void viewer.setActiveSheet(1));
    expect(pivotText(view.container)).toBe(STORED);
    act(() => void viewer.redo());
    act(() => void viewer.setActiveSheet(1));
    expect(pivotText(view.container)).toBe(STALE);
  });

  test('a report with no stored cells shows missing output', async () => {
    const { view, viewer } = await open(PIVOT_REPORT_CASES['missing-output']());
    act(() => void viewer.setActiveSheet(1));
    expect(pivotText(view.container)).toBe(
      'The pivot table Sales on Report has no stored cells. Saving keeps the pivot table.'
    );
  });

  test('a cache that states invalid shows stale output from the open', async () => {
    const { view, viewer } = await open(PIVOT_REPORT_CASES['invalid-cache']());
    act(() => void viewer.setActiveSheet(1));
    expect(pivotText(view.container)).toContain(
      'may be out of date. The file marks its data for refresh.'
    );
  });
});
