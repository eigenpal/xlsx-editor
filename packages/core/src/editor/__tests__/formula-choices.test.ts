// A function and a worksheet can have the same name. ECMA-376 Part 1 tells them apart by the next
// character: a "(" makes a call (18.17.2.4), and a "!" makes a sheet prefix (18.17.2.3). Before that
// character, the list puts a complete defined name first, then the function, then the worksheet.
import { afterEach, describe, expect, test } from 'bun:test';
import {
  OTHER,
  SHEET,
  active,
  caret,
  chosen,
  content,
  destroyEditors,
  draft,
  key,
  open,
  options,
  revision,
  type,
  type Mounted,
} from './formula-draft-mount.ts';

afterEach(destroyEditors);

const sheets = [SHEET, ...['Index', 'Sum', 'Month', 'Summary'].map((name) => ({ ...OTHER, name }))];
const hint = (m: Mounted) => m.doc.querySelector('.xlsx-formula-menu-signature')?.textContent;
const argument = (m: Mounted) => m.doc.querySelector('.xlsx-formula-menu-argument')?.textContent;
const rows = (m: Mounted) => options(m).map((row) => row.textContent ?? '');

for (const where of ['cell', 'bar'] as const) {
  /** Commit with `accept`. The adapter handles a key that the list leaves to the formula bar. */
  const commit = (m: Mounted & { field: HTMLTextAreaElement }, accept: string) => {
    const event = key(m.field, accept);
    if (where === 'bar') {
      expect(event.defaultPrevented).toBe(false);
      expect(m.editor.commitEdit(accept === 'Tab' ? 'right' : 'down').ok).toBe(true);
    }
    expect(m.editor.snapshot().editing).toBe(false);
  };

  describe(`a function and a worksheet with one name in the ${where}`, () => {
    for (const accept of ['Tab', 'Enter'])
      for (const [typed, name, call, first, rest, stored] of [
        ['=INDEX', 'INDEX', '=INDEX(', 'range', 'B1:B3,2)', '=INDEX(B1:B3,2)'],
        ['=sum', 'SUM', '=SUM(', 'number or range', 'B1:B3)', '=SUM(B1:B3)'],
        ['=B2*MONTH', 'MONTH', '=B2*MONTH(', 'date', 'B1)', '=B2*MONTH(B1)'],
      ] as const)
        test(`${accept} after ${typed} takes the function, with its hint and its undo`, async () => {
          const m = await open(where, typed.slice(0, -1), { sheets });
          const before = revision(m);
          expect(chosen(m)).toBe(name);
          // The last letter keeps the function.
          type(m.field, typed.slice(-1));
          expect(chosen(m)).toBe(name);
          expect(key(m.field, accept).defaultPrevented).toBe(true);
          expect([draft(m), caret(m.field)]).toEqual([call, [call.length, call.length]]);
          expect(options(m)).toHaveLength(0);
          expect(hint(m)?.startsWith(`${name}(`)).toBe(true);
          expect(argument(m)).toBe(first);

          key(m.field, 'z', { ctrlKey: true });
          expect([draft(m), caret(m.field)]).toEqual([typed, [typed.length, typed.length]]);
          key(m.field, 'z', { ctrlKey: true, shiftKey: true });
          expect([draft(m), caret(m.field)]).toEqual([call, [call.length, call.length]]);
          expect(argument(m)).toBe(first);

          expect([revision(m), active(m)]).toEqual([before, { row: 0, col: 3 }]);
          expect(m.doc.activeElement).toBe(m.field);
          type(m.field, rest);
          commit(m, accept);
          expect(content(m, 'D1')).toBe(stored);
        });

    for (const accept of ['Tab', 'Enter']) {
      test(`Down and ${accept} take the worksheet`, async () => {
        const m = await open(where, '=B2*SUM', { sheets });
        expect(rows(m).slice(0, 2)).toEqual([expect.stringMatching(/^SUM\(/), 'Sum Worksheet']);
        // The longer names stay in the list, also the ones of a worksheet.
        expect(rows(m).some((row) => row.startsWith('SUMIF('))).toBe(true);
        expect(rows(m)).toContain('Summary Worksheet');
        key(m.field, 'ArrowDown');
        key(m.field, accept);
        expect(draft(m)).toBe('=B2*Sum!');
        key(m.field, 'z', { ctrlKey: true });
        expect(draft(m)).toBe('=B2*SUM');
      });

      test(`${accept} takes the worksheet in apostrophes or before its mark`, async () => {
        const quoted = await open(where, "='Index", { sheets });
        expect(rows(quoted)).toEqual(['Index Worksheet']);
        key(quoted.field, accept);
        expect(draft(quoted)).toBe('=Index!');
        type(quoted.field, 'A1');
        commit(quoted, accept);
        expect(content(quoted, 'D1')).toBe('=Index!A1');

        const marked = await open(where, '=!A1', { sheets });
        marked.field.setSelectionRange(1, 1);
        type(marked.field, 'Inde');
        expect(rows(marked)).toEqual(['Index Worksheet']);
        key(marked.field, accept);
        expect(draft(marked)).toBe('=Index!A1');
      });

      test(`${accept} commits a complete reference to that worksheet`, async () => {
        const m = await open(where, '=SUM(Sum!A1)', { sheets });
        expect(options(m)).toHaveLength(0);
        commit(m, accept);
        expect(content(m, 'D1')).toBe('=SUM(Sum!A1)');
      });

      test(`${accept} commits a complete defined name before both`, async () => {
        const definedNames = '<definedName name="Sum">Costs!$B$2</definedName>';
        const m = await open(where, '=SUM', { sheets, definedNames });
        expect(rows(m).slice(0, 3)).toEqual([
          'Sum Workbook name',
          expect.stringMatching(/^SUM\(/),
          'Sum Worksheet',
        ]);
        commit(m, accept);
        expect(content(m, 'D1')).toBe('=SUM');
      });

      test(`${accept} commits a complete defined name that the list omits`, async () => {
        const definedNames = '<definedName name="Index">94.15</definedName>';
        const m = await open(where, '=INDEX', { sheets, definedNames });
        expect(options(m)).toHaveLength(0);
        commit(m, accept);
        expect(content(m, 'D1')).toBe('=INDEX');
      });

      test(`${accept} commits a call that has its parenthesis`, async () => {
        const m = await open(where, '=COUNT(B1:B3)', { sheets });
        m.field.setSelectionRange(1, 6);
        type(m.field, 'sum');
        expect(chosen(m)).toBe('SUM');
        expect(rows(m).some((row) => row.includes('Worksheet'))).toBe(false);
        commit(m, accept);
        expect(content(m, 'D1')).toBe('=SUM(B1:B3)');
      });
    }

    test('move to a later function without hiding the first worksheets', async () => {
      const m = await open(where, '=s', { sheets });
      const before = revision(m);
      const list = rows(m);
      expect(list.slice(0, 8)).toContain('Sum Worksheet');
      expect(list.slice(0, 8)).toContain('Summary Worksheet');
      const at = list.findIndex((label) => label.startsWith('SEARCH('));
      expect(at).toBeGreaterThan(7);
      for (let i = 0; i < at; i++) key(m.field, 'ArrowDown');
      expect(chosen(m)).toBe('SEARCH');
      expect(m.field.getAttribute('aria-activedescendant')).toBe(options(m)[at]!.id);
      expect(key(m.field, 'Tab').defaultPrevented).toBe(true);
      expect(draft(m)).toBe('=SEARCH(');
      expect(revision(m)).toBe(before);
      key(m.field, 'z', { ctrlKey: true });
      expect(draft(m)).toBe('=s');
    });

    test('a part of a name keeps the functions before the worksheets', async () => {
      const m = await open(where, '=Mont', { sheets });
      expect(rows(m)).toEqual([expect.stringMatching(/^MONTH\(/), 'Month Worksheet']);
    });
  });
}
