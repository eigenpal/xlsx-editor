// An offer below matching rows stays in the draft until the user commits the edit.
import { afterEach, describe, expect, test } from 'bun:test';
import { buildXlsx, c, row, type FixtureSheet } from '../../../../../scripts/fixtures/builder.ts';
import { EN_US } from '../../cascade/index.ts';
import { readXlsx, workbookIndex } from '../../store/index.ts';
import { formulaBelow } from '../formula-column.ts';
import { flushEditor } from './flush-editor.ts';
import {
  caret,
  click,
  content,
  destroyEditors,
  draft,
  key,
  mount,
  revision,
  type,
  win,
  type Mounted,
} from './formula-draft-mount.ts';

afterEach(destroyEditors);
const rate = row(1, [c('A1', 1.5)]);
const amount = (n: number, expression = 'A' + n + '*B' + n + '*$A$1') =>
  row(n, [c('A' + n, n), c('B' + n, 9), c('C' + n, 1, { f: expression })]);
const blank = row(4, [c('A4', 0), c('B4', 9)]);
const before = rate + amount(2) + amount(3);
const rows = before + blank;
const suggestion = '=A4*B4*$A$1';
function below(data = rows, extras: Partial<FixtureSheet> = {}) {
  const cellXfs = ['<xf numFmtId="14" applyNumberFormat="1" xfId="0"/>'];
  const book = readXlsx(
    buildXlsx({ sheets: [{ name: 'Pay', rows: data, ...extras }], styles: { cellXfs } })
  );
  if (!book.ok) throw new Error('fixture');
  const index = workbookIndex(book.pkg)!;
  return formulaBelow({ pkg: book.pkg, index, entry: index.sheets[0]! }, { row: 3, col: 2 }, EN_US);
}

describe('matching arithmetic above a blank cell', () => {
  test('moves only relative references and ignores the stored results', () => {
    expect(below()).toBe(suggestion);
    expect(below(rate + amount(2, '($A2+B2)*A$1') + amount(3, '($A3+B3)*A$1') + blank)).toBe(
      '=($A4+B4)*A$1'
    );
  });
  test('an empty date cell can take its format from a row or column', () => {
    const cols = '<cols><col min="3" max="3" style="1"/></cols>';
    const last = [c('A4', 0), c('B4', 9)];
    expect(below(rows, { cols })).toBeNull();
    expect(below(before + row(4, last, 's="1" customFormat="1"'))).toBeNull();
    const amounts = before + row(4, last, 's="0" customFormat="1"');
    expect(below(amounts, { cols })).toBe(suggestion);
    expect(below(before + row(4, [...last, c('C4')]), { cols })).toBe(suggestion);
  });
  test('requires both formulas and all three rows of numeric inputs', () => {
    for (const data of [
      rate + amount(3) + blank,
      rate + amount(2) + amount(3, 'A3+B3*$A$1') + blank,
      amount(2) + amount(3) + blank,
      before,
      before + row(4, [c('A4', 1)]),
      before + row(4, [c('A4', '1'), c('B4', 2)]),
      before + row(4, [c('A4', 0), c('B4', 9), c('C4', 0)]),
      before + row(4, [c('A4', 1, { f: '1' }), c('B4', 2)]),
    ])
      expect(below(data)).toBeNull();
  });
  test('never offers text, names, calls, ranges or references outside the row and fixed inputs', () => {
    for (const expression of [
      'A?+B?+Name',
      'A?+B?+"memo"',
      'A?*B?+Other!A?',
      'SUM(A?:B?)',
      'A?+B?+C?',
      'A?+B?+A1',
      'A?+A?',
      'A?+',
      'A?+' + 'B?+'.repeat(22) + 'B?',
    ])
      expect(
        below(
          rate +
            amount(2, expression.replaceAll('?', '2')) +
            amount(3, expression.replaceAll('?', '3')) +
            blank
        )
      ).toBeNull();
  });
  test('omits hidden, protected, merged and grouped cells', () => {
    expect(below(rows.replace('<row r="1"', '<row hidden="1" r="1"'))).toBeNull();
    expect(
      below(rows, { cols: '<cols><col min="2" max="2" hidden="1" width="8"/></cols>' })
    ).toBeNull();
    expect(below(rows, { beforeMerges: '<sheetProtection sheet="1"/>' })).toBeNull();
    for (const ref of ['A1:B1', 'C2:D2', 'B4:C4', 'A3:B3'])
      expect(below(rows, { merges: [ref] })).toBeNull();
    expect(below(rows.replace('<f>', '<f t="shared" si="0">'))).toBeNull();
    expect(below(rows.replace('<f>', '<f t="array" ref="C2:C4">'))).toBeNull();
  });
});

const button = (m: Mounted) => m.doc.querySelector<HTMLButtonElement>('.xlsx-formula-menu-take');
function show(m: Mounted) {
  const el = button(m)!;
  const { DOMRect } = win(el);
  el.getBoundingClientRect = () => new DOMRect(15, 15, 190, 32);
  el.closest<HTMLElement>('.xlsx-formula-menu')!.getBoundingClientRect = () =>
    new DOMRect(10, 10, 260, 100);
  return el;
}
for (const where of ['cell', 'bar'] as const)
  describe('offer the formula in the ' + where, () => {
    async function begin() {
      const m = await mount({ sheets: [{ name: 'Pay', headings: true, rows }] });
      m.editor.selectReference('C4');
      flushEditor(m.editor);
      const field = where === 'bar' ? m.bar : m.input;
      if (where === 'cell') m.editor.beginEdit('', 'enter');
      else m.bar.focus();
      type(field, '=');
      flushEditor(m.editor);
      return { ...m, field };
    }
    function tab(m: Mounted, field: HTMLElement, init: KeyboardEventInit = {}) {
      const event = key(field, 'Tab', init);
      // The bar sends unhandled keys to the same command as the input.
      if (field === m.bar && !event.defaultPrevented)
        m.editor.commitEdit(init.shiftKey ? 'left' : 'right');
    }

    test('a pending formula stops a download, a format command and a move', async () => {
      const m = await mount({ sheets: [{ name: 'Pay', headings: true, rows }] });
      m.editor.selectReference('C3');
      flushEditor(m.editor);
      const rev = revision(m);
      const field = where === 'bar' ? m.bar : m.input;
      if (where === 'cell') m.editor.beginEdit('', 'enter');
      else {
        field.focus();
        field.select();
      }
      type(field, '=');
      flushEditor(m.editor);
      expect(m.editor.save()).toBeNull();
      expect(await m.editor.saveInTasks()).toBeNull();
      expect(m.editor.snapshot().refusal?.command).toBe('save');
      flushEditor(m.editor);
      expect(m.host.textContent).toContain('Escape cancels the edit.');
      expect(m.editor.toggleFormat('bold').ok).toBe(false);
      expect(m.editor.selectReference('A1').ok).toBe(false);
      expect([draft(m), revision(m), content(m, 'C3')]).toEqual(['=', rev, '=A3*B3*$A$1']);
      m.editor.cancelEdit();
      expect(m.editor.save()).not.toBeNull();
    });

    test('Tab with no suggestion keeps the first sign and the stored formula', async () => {
      const m = await mount({ sheets: [{ name: 'Pay', headings: true, rows }] });
      m.editor.selectReference('C3');
      flushEditor(m.editor);
      const rev = revision(m);
      const field = where === 'bar' ? m.bar : m.input;
      if (where === 'cell') m.editor.beginEdit('', 'enter');
      else {
        field.focus();
        field.select();
      }
      type(field, '=');
      flushEditor(m.editor);
      expect(button(m)).toBeNull();
      for (const init of [{}, { repeat: true }, { shiftKey: true }]) {
        tab(m, field, init);
        flushEditor(m.editor);
        expect([draft(m), revision(m), caret(field)]).toEqual(['=', rev, [1, 1]]);
        expect(m.doc.activeElement).toBe(field);
        expect(m.editor.snapshot().refusal?.code).toBe('formula-syntax');
      }
      expect(m.host.textContent).toContain('Enter to keep = as text');
      expect(m.host.textContent).toContain('Escape cancels the edit.');
      m.editor.cancelEdit();
      expect([content(m, 'C3'), revision(m)]).toEqual(['=A3*B3*$A$1', rev]);
    });

    test('Tab after dismissal still lets a click add a cell. Enter can store the sign', async () => {
      const m = await begin();
      show(m);
      key(m.field, 'Escape');
      tab(m, m.field);
      flushEditor(m.editor);
      expect(draft(m)).toBe('=');
      expect(button(m)).toBeNull();
      click(m, 'B2');
      expect(draft(m)).toBe('=B2');
      m.editor.cancelEdit();

      const literal = await begin();
      key(literal.field, 'Escape');
      tab(literal, literal.field);
      if (where === 'cell') key(literal.field, 'Enter');
      else literal.editor.commitEdit('down');
      expect(content(literal, 'C4')).toBe('=');
    });

    test('Tab leaves an unchanged equals sign and explicit text alone', async () => {
      const m = await mount({ sheets: [{ name: 'Pay', rows: row(1, [c('A1', '=')]) }] });
      const rev = revision(m);
      const field = where === 'bar' ? m.bar : m.input;
      if (where === 'cell') m.editor.beginEdit();
      else field.focus();
      expect(key(field, 'Tab').defaultPrevented).toBe(where === 'cell');
      if (where === 'bar') m.editor.commitEdit('right');
      expect([draft(m), revision(m)]).toEqual([null, rev]);
      if (where === 'cell') m.editor.beginEdit('', 'enter');
      else {
        field.focus();
        field.select();
      }
      type(field, "'=");
      key(field, 'Tab');
      if (where === 'bar') m.editor.commitEdit('right');
      expect(content(m, 'B1')).toBe('=');
    });

    test('Tab inserts only the draft. Undo restores the equals sign. Enter commits once', async () => {
      const m = await begin();
      const rev = revision(m);
      const el = show(m);
      expect(el.textContent).toContain(suggestion);
      expect(el.getAttribute('aria-keyshortcuts')).toBe('Tab');
      expect(
        el.querySelector('.xlsx-formula-menu-offer-formula')?.hasAttribute('aria-hidden')
      ).toBe(false);
      key(m.field, 'Tab', { repeat: true });
      expect(draft(m)).toBe('=');
      key(m.field, 'Tab');
      expect([draft(m), caret(m.field), revision(m)]).toEqual([
        suggestion,
        [suggestion.length, suggestion.length],
        rev,
      ]);
      expect(button(m)).toBeNull();
      key(m.field, 'Tab', { repeat: true });
      expect(m.doc.activeElement).toBe(m.field);
      key(m.field, 'z', { ctrlKey: true });
      expect(draft(m)).toBe('=');
      key(m.field, 'y', { ctrlKey: true });
      expect(draft(m)).toBe(suggestion);
      if (where === 'cell') key(m.field, 'Enter');
      else m.editor.commitEdit('down');
      expect([content(m, 'C4'), revision(m)]).toEqual([suggestion, rev + 1]);
    });
    test('the buttons take only the visible suggestion on the current panel', async () => {
      const m = await begin();
      const first = show(m);
      const close = m.doc.querySelector<HTMLButtonElement>('.xlsx-formula-menu-hide')!;
      first.dispatchEvent(new (win(first).MouseEvent)('click', { bubbles: true, button: 2 }));
      expect(draft(m)).toBe('=');
      first.getBoundingClientRect = () => new (win(first).DOMRect)(-50, 0, 40, 12);
      first.click();
      expect(draft(m)).toBe('=');
      key(m.field, 'Escape');
      m.field.select();
      type(m.field, '=1');
      m.field.select();
      type(m.field, '=');
      flushEditor(m.editor);
      const next = show(m);
      expect(next).not.toBe(first);
      first.click();
      close.click();
      expect([draft(m), button(m) === next]).toEqual(['=', true]);
      next.querySelector<HTMLElement>('.xlsx-formula-menu-argument')!.click();
      expect(draft(m)).toBe(suggestion);
    });
    test('a press keeps the field open and a previous button cannot change it', async () => {
      const m = await begin();
      const rev = revision(m);
      const el = show(m);
      el.click();
      expect([draft(m), revision(m)]).toEqual([suggestion, rev]);
      expect(m.doc.activeElement).toBe(m.field);
      m.field.select();
      type(m.field, '=SUM(');
      el.click();
      expect(draft(m)).toBe('=SUM(');
    });
    test('Escape hides the suggestion without losing the draft or the next cell pick', async () => {
      const m = await begin();
      const el = show(m);
      key(m.field, 'Escape');
      key(m.field, 'Escape', { repeat: true });
      flushEditor(m.editor);
      expect(button(m)).toBeNull();
      expect(draft(m)).toBe('=');
      click(m, 'B2');
      el.click();
      expect(draft(m)).toBe('=B2');
    });
    test('a point or typed name wins without dismissing first', async () => {
      const m = await begin();
      const el = show(m);
      click(m, 'B3');
      el.click();
      expect(draft(m)).toBe('=B3');
      m.field.select();
      type(m.field, '=SU');
      key(m.field, 'Tab');
      expect(draft(m)).toBe('=SUM(');
    });
  });
