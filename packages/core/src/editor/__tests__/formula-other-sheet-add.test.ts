// An open formula that shows another sheet (`formula-other-sheet.test.ts`), together with the other
// help of a formula edit: an added argument (`formula-press.ts`), the list of names
// (`formula-names.ts`), a refused commit, the steps of the draft, and the commands on the sheets.
//
// - A press with the platform modifier adds one argument (ECMA-376 Part 1, 18.17.2.4), with the
//   name of the shown sheet (`work-sheet-prefix`, 18.17.2.3). No press drops a reference that the
//   user did not ask to replace.
// - The names in scope are those of the sheet of the formula (`x:definedName/@localSheetId`,
//   `CT_DefinedName`, 18.2.5), also while another sheet shows.
//
// The standard does not say how an editor takes a reference from the pointer: these tests hold the
// rules.

import { afterEach, describe, expect, test } from 'bun:test';
import { Window } from 'happy-dom';
import { c, row } from '../../../../../scripts/fixtures/builder.ts';
import { commitForRename } from '../formula-binding.ts';
import { runToolbarCommand } from '../index.ts';
import { flushEditor } from './flush-editor.ts';
import {
  active,
  caret,
  chosen,
  click,
  clickHeading,
  content,
  D1,
  destroyEditors,
  drag,
  draft,
  hover,
  hovers,
  key,
  open,
  options,
  OTHER,
  outlines,
  press,
  release,
  revision,
  SHEET,
  type,
  type Mounted,
  win,
} from './formula-draft-mount.ts';

afterEach(destroyEditors);

const CTRL = { ctrlKey: true } as const;
const cells = Array.from({ length: 9 }, (_, i) => row(i + 1, [c(`B${i + 1}`, i + 1)])).join('');
const QUOTED = { name: "Bob's costs", headings: true, rows: cells };
const sheets = [SHEET, OTHER, QUOTED];

/** What a sheet tab of the adapters runs on a press: the sheet, then the keyboard. */
function pressTab(m: Mounted, sheet: number): boolean {
  const shown = m.editor.setActiveSheet(sheet);
  m.editor.focus();
  flushEditor(m.editor);
  return shown;
}

const place = (m: Mounted) => {
  const { activeSheet, editSheet } = m.editor.snapshot();
  return [activeSheet, editSheet];
};
const said = (m: Mounted) => m.editor.snapshot().refusal?.code ?? null;
/** Enter or Tab in the field: the adapter of the formula bar runs `commitEdit`. */
const commit = (m: Mounted & { field: HTMLTextAreaElement }, k: 'Enter' | 'Tab' = 'Enter') => {
  const e = key(m.field, k);
  if (m.field === m.bar && !e.defaultPrevented)
    m.editor.commitEdit(k === 'Enter' ? 'down' : 'right');
  flushEditor(m.editor);
};

for (const where of ['bar', 'cell'] as const) {
  describe(`an added argument from another sheet, in the ${where}`, () => {
    test('cells of three sheets go in one call, as one write to the first sheet', async () => {
      const m = await open(where, '=SUM(', { sheets });
      const before = revision(m);
      click(m, 'B2');
      pressTab(m, 2);
      click(m, 'B4', CTRL);
      expect([draft(m), caret(m.field)]).toEqual(["=SUM(B2,'Bob''s costs'!B4", [25, 25]]);
      pressTab(m, 1);
      press(m, 'A1', CTRL);
      drag(m, 'B2', CTRL);
      // The user can let the key go before the button.
      drag(m, 'B3');
      release(m, 'B3');
      expect(draft(m)).toBe("=SUM(B2,'Bob''s costs'!B4,Other!A1:B3");
      pressTab(m, 0);
      click(m, 'C6', CTRL);
      expect(draft(m)).toBe("=SUM(B2,'Bob''s costs'!B4,Other!A1:B3,C6");
      expect([revision(m), active(m), m.doc.activeElement === m.field]).toEqual([before, D1, true]);
      pressTab(m, 1);
      type(m.field, ')');
      commit(m);
      expect([place(m), revision(m)]).toEqual([[0, null], before + 1]);
      expect(content(m, 'D1')).toBe("=SUM(B2,'Bob''s costs'!B4,Other!A1:B3,C6)");
    });

    test('a second press adds the cell once, and a plain or Shift press changes only it', async () => {
      const m = await open(where, '=SUM(', { sheets });
      click(m, 'B2');
      pressTab(m, 2);
      click(m, 'B4', CTRL);
      click(m, 'B4', CTRL);
      expect(draft(m)).toBe("=SUM(B2,'Bob''s costs'!B4");
      click(m, 'B5');
      expect(draft(m)).toBe("=SUM(B2,'Bob''s costs'!B5");
      click(m, 'B7', { shiftKey: true });
      expect(draft(m)).toBe("=SUM(B2,'Bob''s costs'!B5:B7");
      // The same cell of another sheet is another cell.
      pressTab(m, 0);
      click(m, 'B2');
      click(m, 'B2', CTRL);
      expect(draft(m)).toBe('=SUM(B2,B2');
      pressTab(m, 1);
      click(m, 'B2', CTRL);
      expect(draft(m)).toBe('=SUM(B2,B2,Other!B2');
    });

    test('Undo and Redo step an added argument alone, and the sheet stays', async () => {
      const m = await open(where, '=SUM(', { sheets });
      click(m, 'B2');
      pressTab(m, 1);
      press(m, 'B1', CTRL);
      drag(m, 'B4', CTRL);
      release(m, 'B4', CTRL);
      expect(draft(m)).toBe('=SUM(B2,Other!B1:B4');
      key(m.field, 'z', CTRL);
      expect([draft(m), caret(m.field), place(m)]).toEqual(['=SUM(B2', [7, 7], [1, 0]]);
      expect(runToolbarCommand(m.editor, 'history.redo').ok).toBe(true);
      expect([draft(m), place(m)]).toEqual(['=SUM(B2,Other!B1:B4', [1, 0]]);
      expect(runToolbarCommand(m.editor, 'history.undo').ok).toBe(true);
      // The first pick is live again: a plain press moves it to this sheet.
      click(m, 'B3');
      expect([draft(m), place(m), revision(m)]).toEqual(['=SUM(Other!B3', [1, 0], 0]);
    });

    test('Escape in the added drag keeps the earlier pick, and the next one cancels', async () => {
      const m = await open(where, '=SUM(', { sheets });
      click(m, 'B2');
      pressTab(m, 1);
      press(m, 'B1', CTRL);
      drag(m, 'B4', CTRL);
      key(m.field, 'Escape');
      release(m, 'B4', CTRL);
      expect([draft(m), caret(m.field), place(m)]).toEqual(['=SUM(B2', [7, 7], [1, 0]]);
      if (where === 'cell') key(m.field, 'Escape');
      else m.editor.cancelEdit();
      flushEditor(m.editor);
      expect([place(m), revision(m), content(m, 'D1')]).toEqual([[0, null], 0, '']);
    });

    test('a press that cannot add keeps the pick, the sheet, and both selections', async () => {
      for (const text of ['=', '=1+', '=ROUND(']) {
        const m = await open(where, text, { sheets });
        click(m, 'B2');
        pressTab(m, 1);
        const was = m.editor.snapshot().selection;
        for (const init of [CTRL, { altKey: true }, { ctrlKey: true, shiftKey: true }]) {
          click(m, 'B4', init);
          expect([draft(m), said(m), place(m)]).toEqual([`${text}B2`, 'formula-reference', [1, 0]]);
        }
        expect(m.editor.snapshot().selection).toEqual(was);
        expect([revision(m), m.doc.activeElement === m.field]).toEqual([0, true]);
        click(m, 'B4');
        expect([draft(m), said(m)]).toEqual([`${text}Other!B4`, null]);
      }
    });

    test('a press with the modifier adds after a name, a number, or an expression', async () => {
      const definedNames = '<definedName name="Revenue">Costs!$B$1:$B$3</definedName>';
      for (const argument of ['Revenue', '100', 'B2*2', "'Bob''s costs'!B2*2"]) {
        const m = await open(where, '=SUM(', { sheets, definedNames });
        pressTab(m, 1);
        type(m.field, argument);
        flushEditor(m.editor);
        const text = `=SUM(${argument}`;
        click(m, 'B4', CTRL);
        click(m, 'B4', CTRL);
        expect([draft(m), said(m), place(m)]).toEqual([`${text},Other!B4`, null, [1, 0]]);
        key(m.field, 'z', CTRL);
        expect([draft(m), caret(m.field)]).toEqual([text, [text.length, text.length]]);
        expect(runToolbarCommand(m.editor, 'history.redo').ok).toBe(true);
        expect([draft(m), revision(m)]).toEqual([`${text},Other!B4`, 0]);
        pressTab(m, 0);
        click(m, 'C6', CTRL);
        type(m.field, ')');
        commit(m);
        expect(content(m, 'D1')).toBe(`${text},Other!B4,C6)`);
      }
    });

    test('a press with a modifier key on a heading keeps the pick and the shown sheet', async () => {
      const m = await open(where, '=SUM(', { sheets });
      pressTab(m, 1);
      click(m, 'B2');
      const was = m.editor.snapshot().selection;
      for (const on of ['column', 'row', 'corner'] as const)
        for (const init of [CTRL, { altKey: true }, { shiftKey: true }]) {
          clickHeading(m, on, 'B4', init);
          expect([draft(m), said(m), place(m)]).toEqual([
            '=SUM(Other!B2',
            'formula-reference',
            [1, 0],
          ]);
          expect(m.editor.snapshot().selection).toEqual(was);
          expect(m.doc.activeElement === m.field).toBe(true);
        }
      // With no key, the press belongs to the grid, which cannot commit from another sheet.
      clickHeading(m, 'column', 'B4');
      expect([draft(m), said(m), place(m)]).toEqual(['=SUM(Other!B2', 'edit-pending', [1, 0]]);
      expect([m.editor.snapshot().selection, revision(m)]).toEqual([was, 0]);
      // The pick is still live, so the tab of the third sheet shows it.
      m.field.focus();
      click(m, 'B3', CTRL);
      expect(draft(m)).toBe('=SUM(Other!B2,Other!B3');
      expect(pressTab(m, 2)).toBe(true);
    });

    test('a press after the last parenthesis adds a cell from the shown sheet', async () => {
      const m = await open(where, '=SUM(', { sheets });
      pressTab(m, 1);
      click(m, 'B2');
      type(m.field, ')');
      flushEditor(m.editor);
      clickHeading(m, 'column', 'B4', CTRL);
      expect([draft(m), said(m), place(m)]).toEqual([
        '=SUM(Other!B2)',
        'formula-reference',
        [1, 0],
      ]);
      expect(revision(m)).toBe(0);
      click(m, 'B4', CTRL);
      const pair = '=SUM(Other!B2,Other!B4)';
      expect([draft(m), said(m), revision(m)]).toEqual([pair, null, 0]);
      expect([place(m), caret(m.field)]).toEqual([
        [1, 0],
        [pair.length, pair.length],
      ]);
      expect(runToolbarCommand(m.editor, 'history.undo').ok).toBe(true);
      expect([draft(m), place(m)]).toEqual(['=SUM(Other!B2)', [1, 0]]);
      expect(runToolbarCommand(m.editor, 'history.redo').ok).toBe(true);
      expect([draft(m), revision(m)]).toEqual([pair, 0]);
      commit(m);
      expect([content(m, 'D1'), revision(m), place(m)]).toEqual([pair, 1, [0, null]]);
    });

    test('a modifier key alone keeps the shown sheet, and F4 marks the added reference', async () => {
      const m = await open(where, '=SUM(', { sheets });
      click(m, 'B2');
      pressTab(m, 2);
      key(m.field, 'Control', CTRL);
      flushEditor(m.editor);
      expect(place(m)).toEqual([2, 0]);
      hover(m, 'B4');
      expect(hovers(m)).toBe(1);
      click(m, 'B4', CTRL);
      key(m.field, 'F4');
      expect(draft(m)).toBe("=SUM(B2,'Bob''s costs'!$B$4");
      expect([outlines(m), place(m)]).toEqual([1, [2, 0]]);
    });
  });

  describe(`names in a formula that shows another sheet, in the ${where}`, () => {
    const definedNames = [
      '<definedName name="Tax" hidden="1">Costs!$C$1</definedName>',
      '<definedName name="Tax_old">Costs!$C$2</definedName>',
      // The start of a function name (`SUM`) is a name too.
      '<definedName name="Su" hidden="1">Costs!$C$3</definedName>',
      '<definedName name="Fees">OFFSET(Costs!$C$1,0,0,3,1)</definedName>',
      '<definedName name="Fees_old">Costs!$B$1:$B$3</definedName>',
      '<definedName name="Levy_here" localSheetId="0">Costs!$B$1</definedName>',
      '<definedName name="Levy_there" localSheetId="1">Other!$A$1</definedName>',
    ].join('');

    const levies = [
      '<definedName name="Levy" localSheetId="0">Costs!$B$1</definedName>',
      '<definedName name="Levy_2025" localSheetId="0">Costs!$B$2</definedName>',
    ].join('');

    for (const word of ['Tax', 'feES', 'Su'])
      for (const accept of ['Enter', 'Tab'] as const)
        test(`${accept} keeps ${word}, which the list omits`, async () => {
          const m = await open(where, '=', { sheets, definedNames });
          pressTab(m, 1);
          click(m, 'B2');
          type(m.field, `*${word}`);
          flushEditor(m.editor);
          expect([options(m).length, place(m)]).toEqual([0, [1, 0]]);
          commit(m, accept);
          expect([place(m), revision(m)]).toEqual([[0, null], 1]);
          expect(content(m, 'D1')).toBe(`=Other!B2*${word}`);
        });

    test('a whole name takes the place of a move to a longer one', async () => {
      const m = await open(where, '=', { sheets, definedNames: levies });
      pressTab(m, 1);
      click(m, 'B2');
      type(m.field, '*Lev');
      flushEditor(m.editor);
      const first = chosen(m);
      const longer = options(m).find((o) => o.textContent?.startsWith('Levy_2025'))!;
      const rest = { bubbles: true, pointerType: 'mouse', clientX: 5, clientY: 40 };
      longer.dispatchEvent(new (win(m.stage).PointerEvent)('pointermove', rest));
      // The pointer only marks a row. The arrow keys choose one.
      expect([longer.hasAttribute('data-hover'), chosen(m)]).toEqual([true, first]);
      for (let i = 0; i < 8 && chosen(m) !== 'Levy_2025'; i += 1) key(m.field, 'ArrowDown');
      expect([chosen(m), draft(m), place(m)]).toEqual(['Levy_2025', '=Other!B2*Lev', [1, 0]]);
      type(m.field, 'y');
      flushEditor(m.editor);
      expect(chosen(m)).toBe('Levy');
      commit(m);
      expect([content(m, 'D1'), place(m), revision(m)]).toEqual(['=Other!B2*Levy', [0, null], 1]);
    });

    test('the list has the names of the sheet of the formula', async () => {
      const m = await open(where, '=SUM(', { sheets, definedNames });
      pressTab(m, 1);
      type(m.field, 'Lev');
      flushEditor(m.editor);
      const names = () =>
        options(m).map((o) => o.querySelector('.xlsx-formula-menu-name')?.textContent);
      expect([chosen(m), names().includes('Levy_there')]).toEqual(['Levy_here', false]);
      // The name is not on the shown sheet, so the row does not say "this sheet".
      expect(options(m)[0]?.textContent).toBe("Levy_here Name on the formula's sheet");
      expect(m.doc.querySelector('.xlsx-formula-menu')?.hasAttribute('data-away')).toBe(false);
      // The arrow keys and Tab act on the list, not on a cell of either sheet.
      for (const k of ['ArrowDown', 'ArrowUp', 'Tab']) key(m.field, k);
      expect([draft(m), place(m), revision(m)]).toEqual(['=SUM(Levy_here', [1, 0], 0]);
    });
  });

  describe(`a refused commit and the sheet tabs, in the ${where}`, () => {
    test('a tab keeps a reference that a press must not replace', async () => {
      const m = await open(where, '=SUM(', { sheets });
      pressTab(m, 1);
      click(m, 'B2');
      expect(m.editor.commitEdit().ok).toBe(false);
      flushEditor(m.editor);
      const code = said(m);
      expect([place(m), code]).toEqual([[0, 0], 'unreadable-formula']);
      expect(pressTab(m, 1)).toBe(false);
      click(m, 'B4');
      expect([draft(m), place(m), said(m)]).toEqual(['=SUM(Other!B2', [0, 0], code]);
      // An edit ends the hold.
      type(m.field, ',');
      expect(pressTab(m, 2)).toBe(true);
      click(m, 'B4');
      expect(draft(m)).toBe("=SUM(Other!B2,'Bob''s costs'!B4");
    });

    test('a tab shows the other sheet for an empty place, and the press fills it', async () => {
      const m = await open(where, '=SUM(B2,', { sheets });
      expect(m.editor.commitEdit().ok).toBe(false);
      expect(pressTab(m, 2)).toBe(true);
      expect([place(m), draft(m)]).toEqual([[2, 0], '=SUM(B2,']);
      click(m, 'B4');
      expect(draft(m)).toBe("=SUM(B2,'Bob''s costs'!B4");
    });

    test('a tab keeps the typed first end of a range with a live second end', async () => {
      const m = await open(where, '=SUM(B2:', { sheets });
      click(m, 'C3');
      expect(pressTab(m, 1)).toBe(false);
      expect([draft(m), place(m), said(m)]).toEqual(['=SUM(B2:C3', [0, 0], 'edit-pending']);
      click(m, 'C4');
      expect(draft(m)).toBe('=SUM(B2:C4');
    });
  });

  describe(`commands while the ${where} shows another sheet`, () => {
    for (const end of ['', ')'])
      test(`an add and a rename keep the formula and its sheets, with "${end}"`, async () => {
        const m = await open(where, '=SUM(', { sheets });
        pressTab(m, 1);
        click(m, 'B2');
        type(m.field, end);
        flushEditor(m.editor);
        const text = `=SUM(Other!B2${end}`;
        for (const run of [() => m.editor.addSheet(), () => commitForRename(m.editor)]) {
          expect(run().ok).toBe(false);
          flushEditor(m.editor);
          expect([said(m), draft(m), place(m)]).toEqual(['edit-pending', text, [1, 0]]);
          expect([m.editor.snapshot().sheets.length, revision(m)]).toEqual([3, 0]);
          expect([m.doc.activeElement === m.field, caret(m.field)]).toEqual([
            true,
            [text.length, text.length],
          ]);
          m.editor.dismissRefusal();
        }
        if (end) {
          commit(m);
          expect(content(m, 'D1')).toBe(text);
        }
      });

    test('a key on the grid writes to neither sheet', async () => {
      const m = await open(where, '=SUM(', { sheets });
      pressTab(m, 1);
      click(m, 'B2');
      m.scroller.focus();
      for (const k of ['7', 'Delete', 'ArrowDown', 'Enter', 'F2']) key(m.scroller, k);
      flushEditor(m.editor);
      expect([draft(m), revision(m)]).toEqual(['=SUM(Other!B2', 0]);
      m.editor.cancelEdit();
      expect([place(m), content(m, 'D1')]).toEqual([[0, null], '']);
      expect(m.editor.selectReference('Other!A1').ok).toBe(true);
      expect(m.editor.snapshot().activeCell?.content).toBe('1');
    });
  });
}

for (const where of ['bar', 'cell'] as const) {
  test(`in the ${where}, an arrow moves the pick before Enter writes to the first sheet`, async () => {
    const m = await open(where, '=', { sheets });
    pressTab(m, 1);
    click(m, 'B2');
    key(m.field, 'ArrowDown');
    flushEditor(m.editor);
    expect([draft(m), place(m), revision(m)]).toEqual(['=Other!B3', [1, 0], 0]);
    key(m.field, 'ArrowDown', { shiftKey: true });
    flushEditor(m.editor);
    expect([draft(m), place(m), revision(m)]).toEqual(['=Other!B3:B4', [1, 0], 0]);
    commit(m);
    expect([place(m), active(m), revision(m)]).toEqual([[0, null], { row: 1, col: 3 }, 1]);
    expect(content(m, 'D1')).toBe('=Other!B3:B4');
  });
}

test('Command adds a cell of another sheet where Control opens the context menu', async () => {
  const window = new Window();
  Object.defineProperty(window.navigator, 'platform', { value: 'MacIntel' });
  const m = await open('bar', '=SUM(', { sheets, doc: window.document as unknown as Document });
  click(m, 'B2');
  pressTab(m, 2);
  click(m, 'B4', { metaKey: true });
  expect(draft(m)).toBe("=SUM(B2,'Bob''s costs'!B4");
  click(m, 'B5', CTRL);
  expect([draft(m), place(m), revision(m)]).toEqual(["=SUM(B2,'Bob''s costs'!B4", [2, 0], 0]);
});
