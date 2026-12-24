/** @jsxImportSource react */
// The formula bar over a cell whose protected sheet hides its content (`CT_CellProtection/@hidden`,
// ECMA-376 Part 1, 18.8.33). The bar shows a note, and no part of the page has the content.

import { afterEach, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { act, cleanup, fireEvent, render, waitFor } from '@testing-library/react';
import { buildXlsx, c, row } from '../../../../scripts/fixtures/builder.ts';
import { XlsxEditor, type FontSource, type GridPoint, type XlsxEditorInstance } from '../index.ts';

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

const xf = (inner: string) =>
  `<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyProtection="1">${inner}</xf>`;
const FORMULA = 'SUM(D1:D2)*977';
/** B1 is locked and hidden, B2 is unlocked and hidden, and B3 is an empty hidden cell. */
const book = (protection: string) =>
  buildXlsx({
    sheets: [
      {
        name: 'Costs',
        headings: true,
        rows: [
          row(1, [c('B1', 14655, { f: FORMULA, s: 1 }), c('D1', 5)]),
          row(2, [c('B2', 14655, { f: FORMULA, s: 2 }), c('D2', 10)]),
          row(3, ['<c r="B3" s="2"/>']),
        ].join(''),
        beforeMerges: protection,
      },
    ],
    styles: {
      cellXfs: [xf('<protection hidden="1"/>'), xf('<protection locked="0" hidden="1"/>')],
    },
  });
const NOTE = 'Content hidden by sheet protection';
const [B1, B2, B3] = [0, 1, 2].map((r) => ({ row: r, col: 1 })) as [
  GridPoint,
  GridPoint,
  GridPoint,
];

/** The page has no part of the formula: no text, no attribute, and no field value. */
function expectNoFormula(root: Element): void {
  const fields = [...root.ownerDocument.querySelectorAll('textarea, input')];
  const values = fields.map((el) => (el as HTMLInputElement).value);
  const page = [root.ownerDocument.documentElement.outerHTML, ...values].join('\n');
  for (const part of ['SUM(', '977']) expect(page).not.toContain(part);
}

async function open(protection: string) {
  let editor: XlsxEditorInstance | null = null;
  const view = render(
    <XlsxEditor document={book(protection)} fonts={FONTS} onReady={(v) => (editor = v)} />
  );
  await waitFor(() => expect(view.getAllByRole('tab').length).toBe(1), { timeout: 5000 });
  const field = view.getByLabelText('Cell content') as HTMLTextAreaElement;
  const run = (change: () => void) => act(async () => change());
  return { ed: editor! as XlsxEditorInstance, field, root: view.container, act: run };
}

describe('the content of a cell that a protected sheet hides', () => {
  test('the bar gives a note in place of the formula, and the grid keeps the value', async () => {
    const { ed, field, root, act } = await open('<sheetProtection sheet="1"/>');
    for (const at of [B1, B2]) {
      await act(() => void ed.select(at));
      expect([field.value, field.placeholder]).toEqual(['', NOTE]);
      const hint = field.getAttribute('aria-describedby')!.split(' ').at(-1)!;
      expect(root.ownerDocument.getElementById(hint)!.textContent).toStartWith(`${NOTE}. `);
      expect(field.title).toBe('');
      expect(root.querySelector('.xlsx-live')!.textContent).toContain('14655');
      expectNoFormula(root);
    }
    await act(() => void ed.select(B3));
    expect([field.value, field.placeholder]).toEqual(['', '']);
  });

  test('a sheet with no protection shows the formula', async () => {
    const { ed, field, act } = await open('');
    await act(() => void ed.select(B1));
    expect([field.value, field.placeholder]).toEqual([`=${FORMULA}`, '']);
  });

  test('the bar opens a blank draft, keeps the cell on a blank Enter, and takes an entry', async () => {
    const { ed, field, root, act } = await open('<sheetProtection sheet="1"/>');
    await act(() => void ed.select(B2));
    await act(() => void ed.beginEdit());
    expect([field.value, field.placeholder, ed.snapshot().editText]).toEqual(['', NOTE, '']);
    expectNoFormula(root);
    await act(() => void fireEvent.keyDown(field, { key: 'Enter' }));
    expect([ed.snapshot().editing, ed.snapshot().canUndo]).toEqual([false, false]);

    await act(() => void ed.select(B2));
    await act(() => void fireEvent.change(field, { target: { value: '88' } }));
    expect([field.value, field.placeholder, ed.snapshot().editText]).toEqual(['88', '', '88']);
    await act(() => void fireEvent.keyDown(field, { key: 'Enter' }));
    await act(() => void ed.select(B2));
    expect([field.value, field.placeholder, ed.snapshot().canUndo]).toEqual(['', NOTE, true]);
    await act(() => void ed.undo());
    expect(field.value).toBe('');
    expectNoFormula(root);
  });

  test('a locked cell takes no text, and view mode shows the note', async () => {
    const { ed, field, root, act } = await open('<sheetProtection sheet="1"/>');
    await act(() => void ed.select(B1));
    await act(() => void fireEvent.change(field, { target: { value: '5' } }));
    expect([field.value, ed.snapshot().refusal?.code]).toEqual(['', 'locked']);
    await act(() => void ed.setMode('view'));
    expect([field.value, field.placeholder, field.readOnly]).toEqual(['', NOTE, true]);
    expectNoFormula(root);
  });
});
