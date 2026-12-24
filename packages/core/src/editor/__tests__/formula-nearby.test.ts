// The proposed numbers above the active cell. Only a direct choice changes the formula.
// All workbooks come from the fixture builder.

import { afterEach, describe, expect, test } from 'bun:test';
import { buildXlsx, c, row, type FixtureSheet } from '../../../../../scripts/fixtures/builder.ts';
import { EN_US } from '../../cascade/index.ts';
import { readXlsx, workbookIndex } from '../../store/index.ts';
import { nearbyNumbers } from '../formula-nearby.ts';
import { flushEditor } from './flush-editor.ts';
import {
  caret,
  click,
  content,
  destroyEditors,
  draft,
  key,
  mount,
  open,
  revision,
  type,
  win,
  type Mounted,
} from './formula-draft-mount.ts';

afterEach(destroyEditors);

const styles = {
  cellXfs: [14, 10, 2, 49, 18].map(
    (n) =>
      '<xf fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" numFmtId="' + n + '"/>'
  ),
};
const paid = (n: number, style = 0) => row(n, [c('B' + n, n, { s: style })]);
const input = row(1, [c('B1', 'Amounts')]) + paid(2) + paid(3);
const pair = (rows = input, extras: Partial<FixtureSheet> = {}, end = 4) => {
  const book = readXlsx(buildXlsx({ sheets: [{ name: 'Log', rows, ...extras }], styles }));
  if (!book.ok) throw new Error('fixture');
  const index = workbookIndex(book.pkg)!;
  return nearbyNumbers(
    { pkg: book.pkg, index, entry: index.sheets[0]! },
    { row: end - 1, col: 1 },
    EN_US
  );
};

describe('the numbers above an empty cell', () => {
  test('two inputs below a label, including zero and a negative amount', () => {
    expect(pair()).toEqual({
      start: { row: 1, col: 1 },
      end: { row: 2, col: 1 },
      ref: 'B2:B3',
      count: 2,
    });
    expect(pair(row(1, [c('B1', 0)]) + row(2, [c('B2', -2.5)]), {}, 3)?.ref).toBe('B1:B2');
    expect(pair(paid(2, 3) + paid(3, 3))?.ref).toBe('B2:B3');
  });
  test('checks the number format that a new total would use', () => {
    for (const s of [1, 2, 4, 5]) {
      const cols = '<cols><col min="2" max="2" style="' + s + '"/></cols>';
      expect(pair(input + row(4, [c('B4', undefined, { s })]))).toBeNull();
      expect(pair(input + row(4, [], 'customFormat="1" s="' + s + '"'))).toBeNull();
      expect(pair(input, { cols })).toBeNull();
      expect(pair(input + row(4, [], 'customFormat="1" s="3"'), { cols })?.ref).toBe('B2:B3');
      expect(pair(input + row(4, [c('B4', undefined, { s: 3 })]), { cols })?.ref).toBe('B2:B3');
    }
    expect(pair(input + row(4, [], 's="1"'))?.ref).toBe('B2:B3');
  });
  test('rejects the last line of a larger group when the limit would cut the group', () => {
    const many = Array.from({ length: 64 }, (_, i) => paid(i + 1)).join('');
    expect(pair(many, {}, 65)?.ref).toBe('B1:B64');
    expect(pair(many + paid(65), {}, 66)).toBeNull();
    expect(pair(many, {}, 1048576)).toBeNull();
  });
  test('never crosses a hidden row, hidden column, merged cell or protected sheet', () => {
    expect(pair(row(1, [c('B1', 1)], 'hidden="1"') + paid(2) + paid(3))).toBeNull();
    expect(
      pair(input, { cols: '<cols><col min="2" max="2" hidden="1" width="8"/></cols>' })
    ).toBeNull();
    expect(pair(input, { merges: ['A2:B2'] })).toBeNull();
    expect(pair(input, { merges: ['B4:C4'] })).toBeNull();
    expect(pair(input, { beforeMerges: '<sheetProtection sheet="1"/>' })).toBeNull();
  });
  test('never includes rows above the first visible frozen row', () => {
    const view = {
      viewAttrs: 'topLeftCell="A3"',
      viewChildren: '<pane ySplit="1" topLeftCell="A4" state="frozen"/>',
    };
    expect(pair(paid(1) + paid(2) + paid(3), view)).toBeNull();
    expect(pair(row(3, [c('B3', 'Paid')]) + paid(4) + paid(5), view, 6)?.ref).toBe('B4:B5');
  });
  test('avoids partial totals below a number kept as text in another script', () => {
    for (const text of ['١٢', '１２.５', 'Ⅳ', 'a'.repeat(300)]) {
      expect(pair(row(1, [c('B1', text)]) + paid(2) + paid(3))).toBeNull();
    }
  });
  test('skips a worksheet with unreadable merges', () => {
    expect(pair(input, { merges: ['invalid'] })).toBeNull();
  });
  test('leaves the choice to the user when a total can be misleading', () => {
    for (const rows of [
      paid(3),
      input + paid(4),
      paid(1) + paid(3),
      paid(2, 1) + paid(3, 1),
      paid(2, 2) + paid(3, 2),
      paid(2, 3) + paid(3),
      row(1, [c('B1', '40')]) + paid(2) + paid(3),
      row(1, [c('B1', 45, { f: 'SUM(D1:D2)' })]) + paid(2) + paid(3),
      row(1, [c('B1', true)]) + paid(2) + paid(3),
    ])
      expect(pair(rows)).toBeNull();
    expect(
      pair('<row r="1"><c r="A1"><f t="array" ref="A1:B3">D1:E3</f></c></row>' + paid(2) + paid(3))
    ).toBeNull();
  });
});

const button = (m: Mounted) => m.doc.querySelector<HTMLButtonElement>('.xlsx-formula-help-range');
const preview = (m: Mounted) => m.doc.querySelector('.xlsx-formula-outline--hover');
function show(m: Mounted) {
  const el = button(m)!;
  const { DOMRect } = win(el);
  el.getBoundingClientRect = () => new DOMRect(15, 15, 100, 18);
  el.closest<HTMLElement>('.xlsx-formula-menu')!.getBoundingClientRect = () =>
    new DOMRect(10, 10, 260, 100);
  return el;
}

for (const where of ['cell', 'bar'] as const)
  describe('insert the suggested range in the ' + where, () => {
    test('a bare equals sign never offers a partial sum or replaces an existing amount', async () => {
      const many = Array.from({ length: 65 }, (_, i) => paid(i + 1)).join('');
      for (const [rows, ref] of [
        [row(1, [c('B1', 1)], 'hidden="1"') + paid(2) + paid(3), 'B4'],
        [row(1, [c('B1', '37.50')]) + paid(2) + paid(3), 'B4'],
        [paid(2) + paid(3) + paid(4), 'B4'],
        [many, 'B66'],
      ] as const) {
        const m = await mount({ sheets: [{ name: 'Log', rows }] });
        m.editor.selectReference(ref);
        flushEditor(m.editor);
        const field = where === 'bar' ? m.bar : m.input;
        if (where === 'cell') m.editor.beginEdit('', 'enter');
        else {
          m.bar.focus();
          m.bar.select();
        }
        type(field, '=');
        flushEditor(m.editor);
        expect(draft(m)).toBe('=');
        expect(m.doc.querySelector('.xlsx-formula-menu-take')).toBeNull();
        expect(preview(m)).toBeNull();
      }
    });
    async function begin(word = '=SUM(') {
      const m = await mount({ sheets: [{ name: 'Log', headings: true, rows: input }] });
      m.editor.selectReference('B4');
      flushEditor(m.editor);
      const field = where === 'bar' ? m.bar : m.input;
      if (where === 'cell') m.editor.beginEdit('', 'enter');
      else m.bar.focus();
      type(field, word);
      flushEditor(m.editor);
      return { ...m, field };
    }
    test('offers a total on = and leaves it in the field for review', async () => {
      const m = await begin('=');
      const rev = revision(m);
      const offer = m.doc.querySelector<HTMLButtonElement>('.xlsx-formula-menu-take')!;
      const { DOMRect } = win(offer);
      const menu = offer.closest<HTMLElement>('.xlsx-formula-menu')!;
      menu.getBoundingClientRect = () => new DOMRect(10, 10, 260, 100);
      offer.getBoundingClientRect = () => new DOMRect(15, 15, 200, 32);
      expect(offer.textContent).toContain('=SUM(B2:B3)');
      expect(offer.textContent).toContain('2 numbers above');
      expect(preview(m)).not.toBeNull();
      expect([draft(m), revision(m)]).toEqual(['=', rev]);
      key(m.field, 'Tab');
      expect(draft(m)).toBe('=SUM(B2:B3)');
      expect(preview(m)).toBeNull();
      key(m.field, 'z', { ctrlKey: true });
      expect(draft(m)).toBe('=');
      key(m.field, 'y', { ctrlKey: true });
      expect(draft(m)).toBe('=SUM(B2:B3)');
      expect(revision(m)).toBe(rev);
      if (where === 'cell') key(m.field, 'Enter');
      else m.editor.commitEdit('down');
      expect([content(m, 'B4'), revision(m)]).toEqual(['=SUM(B2:B3)', rev + 1]);
    });
    test('dismissal stops the preview and a range pick still works', async () => {
      const m = await begin('=');
      const offer = m.doc.querySelector<HTMLButtonElement>('.xlsx-formula-menu-take')!;
      key(m.field, 'Escape');
      flushEditor(m.editor);
      expect(offer.isConnected).toBe(false);
      expect(preview(m)).toBeNull();
      expect(draft(m)).toBe('=');
      click(m, 'B3');
      offer.click();
      expect(draft(m)).toBe('=B3');
    });
    test('announces the cell count with the proposed range', async () => {
      const m = await begin('=COUNT(');
      const take = show(m);
      for (let i = 0; i < 3; i++) {
        await new Promise<void>((done) => win(take).requestAnimationFrame(() => done()));
      }
      const status = take.closest('.xlsx-formula-menu')?.querySelector('[role="status"]');
      for (const message of [status?.textContent, take.getAttribute('aria-label')]) {
        expect(message).toContain('2 numbers above');
        expect(message).toContain('B2:B3');
      }
    });
    test('only previews the cells until Tab, then offers one undo and keeps Enter for the commit', async () => {
      const m = await begin('=SU');
      const rev = revision(m);
      key(m.field, 'Tab');
      expect(button(m)?.textContent).toContain('B2:B3');
      expect(preview(m)).not.toBeNull();
      const take = show(m);
      expect(take.getAttribute('aria-keyshortcuts')).toBe('Tab');
      expect(m.doc.querySelector('.xlsx-formula-help-example code')?.textContent).toBe(
        '=SUM(B2:B3)'
      );
      key(m.field, 'Tab', { repeat: true });
      expect(draft(m)).toBe('=SUM(');
      key(m.field, 'Tab');
      expect([draft(m), caret(m.field), revision(m)]).toEqual(['=SUM(B2:B3)', [11, 11], rev]);
      expect(button(m)).toBeNull();
      expect(preview(m)).toBeNull();
      key(m.field, 'Tab', { repeat: true });
      expect(m.doc.activeElement).toBe(m.field);
      key(m.field, 'z', { ctrlKey: true });
      expect(draft(m)).toBe('=SUM(');
      key(m.field, 'y', { ctrlKey: true });
      expect(draft(m)).toBe('=SUM(B2:B3)');
      if (where === 'cell') key(m.field, 'Enter');
      else m.editor.commitEdit('down');
      expect(revision(m)).toBe(rev + 1);
      expect(content(m, 'B4')).toBe('=SUM(B2:B3)');
    });
    for (const name of ['min', 'MAX', 'Count']) {
      test(name + ' can take the same column without changing the function', async () => {
        const start = '=' + name + '(';
        const m = await begin(start);
        const rev = revision(m);
        expect(button(m)?.textContent).toContain('B2:B3');
        expect(preview(m)).not.toBeNull();
        const take = show(m);
        if (where === 'bar') take.click();
        else key(m.field, 'Tab');
        expect(draft(m)).toBe(start + 'B2:B3)');
        expect(preview(m)).toBeNull();
        key(m.field, 'z', { ctrlKey: true });
        expect([draft(m), revision(m)]).toEqual([start, rev]);
      });
    }
    test('conditional counts, nested calls and later arguments need a manual choice', async () => {
      for (const text of ['=COUNTIF(', '=COUNTA(', '=COUNT(B2,', '=MAX(2,', '=ABS(MIN(']) {
        const m = await begin(text);
        expect(button(m)).toBeNull();
        expect(preview(m)).toBeNull();
        expect(draft(m)).toBe(text);
      }
    });
    test('a press keeps focus and does not write the file. F1 removes the proposal', async () => {
      const m = await begin('=average(');
      const rev = revision(m);
      const old = show(m);
      key(m.field, 'F1');
      expect(button(m)).toBeNull();
      expect(preview(m)).toBeNull();
      old.click();
      expect(draft(m)).toBe('=average(');
      key(m.field, 'F1');
      show(m).click();
      expect([draft(m), revision(m)]).toEqual(['=average(B2:B3)', rev]);
      expect(m.doc.activeElement).toBe(m.field);
      if (where === 'cell') key(m.field, 'Escape');
      else m.editor.cancelEdit();
      expect(content(m, 'B4')).toBe('');
    });
    test('a click on a different cell wins, with no entry from a button that has closed', async () => {
      const m = await begin();
      const old = show(m);
      click(m, 'A1');
      old.click();
      expect(button(m)).toBeNull();
      expect(draft(m)).toBe('=SUM(A1');
    });
    test('leaves other arguments, formulas and adjacent columns alone', async () => {
      const m = await begin('=SUM(B2,');
      expect(button(m)).toBeNull();
      expect(button(await open(where, '=SUM('))).toBeNull();
    });
  });
