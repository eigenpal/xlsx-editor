// A press on a sheet tab, a rename, or a new sheet while a formula still waits for a reference. The press keeps the edit, the
// field with the keyboard, and its text selection, and says `edit-pending`. A formula that waits for
// nothing commits, and the other sheet shows. An argument is an expression (`argument`, ECMA-376
// Part 1, 18.17.2.4), so an empty one is a place that still waits. The standard does not say what a
// sheet tab does: these tests hold the rules.

import { afterEach, describe, expect, test } from 'bun:test';
import { commitForRename } from '../formula-binding.ts';
import { blankArgumentAt } from '../formula-point.ts';
import { flushEditor } from './flush-editor.ts';
import {
  active,
  caret,
  click,
  content,
  D1,
  destroyEditors,
  draft,
  key,
  mount,
  open,
  revision,
  type,
  type Mounted,
} from './formula-draft-mount.ts';

afterEach(destroyEditors);

/** What a sheet tab of the adapters runs on a press: the sheet, then the keyboard. */
function pressTab(m: Mounted, sheet: number): boolean {
  const shown = m.editor.setActiveSheet(sheet);
  m.editor.focus();
  flushEditor(m.editor);
  return shown;
}

for (const where of ['bar', 'cell'] as const)
  describe(`a sheet tab during a formula in the ${where}`, () => {
    test('a refused press keeps the caret, and the next pick fills that argument', async () => {
      const m = await open(where, '=SUM(,C2');
      m.field.setSelectionRange(5, 5);
      expect(pressTab(m, 1)).toBe(false);
      expect(m.doc.activeElement).toBe(m.field);
      expect([draft(m), caret(m.field)]).toEqual(['=SUM(,C2', [5, 5]]);
      expect(m.editor.snapshot().activeSheet).toBe(0);
      click(m, 'B4');
      expect(draft(m)).toBe('=SUM(B4,C2');
      expect(active(m)).toEqual(D1);
    });

    test('a refused press keeps selected text', async () => {
      const m = await open(where, '=SUM(B2,C2');
      m.field.setSelectionRange(5, 7);
      expect(pressTab(m, 1)).toBe(false);
      expect([m.doc.activeElement === m.field, caret(m.field)]).toEqual([true, [5, 7]]);
      expect([draft(m), m.editor.snapshot().activeSheet]).toEqual(['=SUM(B2,C2', 0]);
    });

    test('a press on the tab of the shown sheet keeps the field and its caret', async () => {
      const m = await open(where, '=SUM(,C2)');
      m.field.setSelectionRange(5, 5);
      expect(pressTab(m, 0)).toBe(true);
      expect([m.doc.activeElement === m.field, caret(m.field)]).toEqual([true, [5, 5]]);
      expect(draft(m)).toBe('=SUM(,C2)');
    });

    test('a picked reference stays open, and the next pick replaces it', async () => {
      const m = await open(where, '=');
      click(m, 'B2');
      const before = revision(m);
      expect(pressTab(m, 1)).toBe(false);
      expect(pressTab(m, 1)).toBe(false);
      const s = m.editor.snapshot();
      expect([s.activeSheet, s.editText, s.refusal?.code]).toEqual([0, '=B2', 'edit-pending']);
      expect([m.doc.activeElement === m.field, caret(m.field)]).toEqual([true, [3, 3]]);
      expect(revision(m)).toBe(before);
      click(m, 'C3');
      expect(draft(m)).toBe('=C3');
      // The reason leaves with the text that it was about.
      expect(m.editor.snapshot().refusal).toBeNull();
      // Typed text ends the pick: the formula is then complete, and the tab commits it.
      type(m.field, '*2');
      expect(pressTab(m, 1)).toBe(true);
      expect(revision(m)).toBe(before + 1);
      m.editor.setActiveSheet(0);
      expect(content(m, 'D1')).toBe('=C3*2');
    });

    test('Enter still commits a picked reference, and Escape cancels it', async () => {
      const m = await open(where, '=');
      click(m, 'B2');
      expect(pressTab(m, 1)).toBe(false);
      expect(m.editor.commitEdit('down').ok).toBe(true);
      expect(content(m, 'D1')).toBe('=B2');
      const n = await open(where, '=');
      click(n, 'B2');
      expect(pressTab(n, 1)).toBe(false);
      if (where === 'cell') key(n.field, 'Escape');
      else n.editor.cancelEdit();
      expect([n.editor.snapshot().editing, content(n, 'D1')]).toEqual([false, '']);
    });

    for (const [text, at] of [
      ['=SUM(B2,)', 8],
      ['=IF(B2>0,,0)', 9],
      ['=ROUND(,2)', 7],
      ['=SUM()', 5],
    ] as const)
      test(`the caret in the empty argument of ${text} keeps the edit open`, async () => {
        const m = await open(where, text);
        m.field.setSelectionRange(at, at);
        const before = revision(m);
        expect(pressTab(m, 1)).toBe(false);
        expect([draft(m), caret(m.field), revision(m)]).toEqual([text, [at, at], before]);
        expect(m.editor.snapshot().refusal?.code).toBe('edit-pending');
        click(m, 'C3');
        expect(draft(m)).toBe(`${text.slice(0, at)}C3${text.slice(at)}`);
      });

    for (const text of ['=B2', '=SUM(B2:B5)', '=IF(B2>0,,0)', '=PI()', 'note'])
      test(`complete text commits and shows the other sheet: ${text}`, async () => {
        const m = await open(where, text);
        expect(pressTab(m, 1)).toBe(true);
        expect([m.editor.snapshot().activeSheet, m.editor.snapshot().editing]).toEqual([1, false]);
        expect(m.doc.activeElement).toBe(m.scroller);
        m.editor.setActiveSheet(0);
        expect(content(m, 'D1')).toBe(text);
      });

    for (const [text, code] of [
      ['=SUM(B2,)', 'edit-pending'],
      ['=', 'formula-syntax'],
    ] as const)
      test(`a new sheet and a rename keep ${text} open`, async () => {
        const m = await open(where, text);
        const at = text === '=' ? 1 : 8;
        m.field.setSelectionRange(at, at);
        const before = revision(m);
        for (const run of [() => m.editor.addSheet(), () => commitForRename(m.editor)]) {
          expect(run().ok).toBe(false);
          flushEditor(m.editor);
          const s = m.editor.snapshot();
          expect([s.refusal?.code, s.sheets.length, revision(m)]).toEqual([code, 2, before]);
          expect([draft(m), caret(m.field)]).toEqual([text, [at, at]]);
          expect(m.doc.activeElement).toBe(m.field);
        }
      });

    test('a new sheet commits a complete formula first', async () => {
      const m = await open(where, '=SUM(B2,B5)');
      expect(m.editor.addSheet().ok).toBe(true);
      expect([m.editor.snapshot().sheets.length, m.editor.snapshot().activeSheet]).toEqual([3, 1]);
      m.editor.setActiveSheet(0);
      expect(content(m, 'D1')).toBe('=SUM(B2,B5)');
    });

    test('an incomplete formula keeps its own reason', async () => {
      const m = await open(where, '=B2+');
      expect(pressTab(m, 1)).toBe(false);
      expect(m.editor.snapshot().refusal?.code).toBe('formula-syntax');
      expect(m.doc.activeElement).toBe(m.field);
    });
  });

test('an unchanged formula with the caret in an empty argument lets the other sheet show', async () => {
  const m = await mount();
  m.editor.select(D1);
  m.editor.enterValue('=IF(B2>0,,0)');
  m.editor.beginEdit();
  m.input.setSelectionRange(9, 9);
  expect(pressTab(m, 1)).toBe(true);
});

test('blankArgumentAt finds the empty argument of a complete formula only', () => {
  const at = (marked: string): boolean => {
    const caret = marked.indexOf('|');
    return blankArgumentAt({ text: marked.replaceAll('|', ''), start: caret, end: caret });
  };
  for (const text of ['=F(1,|)', '=F(|,2)', '=IF(A1, | ,0)', '=SUM(|)', '=1+SUM(B2,MAX( |))'])
    expect([text, at(text)]).toEqual([text, true]);
  for (const text of [
    '|=F(,1)',
    '=F(,1|)',
    '=F(,A|B1,)',
    '=PI(|)',
    '=TODAY(|)',
    // `ROW` takes no argument too, and the list does not know `N`.
    '=ROW(|)',
    '=N(|)',
    '=-|-B2',
    '=|-B2',
    '="(|)"',
    '=SUM(|',
    '=SUM(B2+|)',
    'F(|)',
  ])
    expect([text, at(text)]).toEqual([text, false]);
});
