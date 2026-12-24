// A sheet tab while the user points at a reference that the formula already has: the caret touches
// it, or the selection is exactly that reference. The other sheet shows, the edit stays in its cell,
// and the next press on a cell replaces the reference. The written one has the name of its sheet
// (`work-sheet-prefix`, ECMA-376 Part 1, 18.17.2.3) and the `$` markers of the old one
// (18.17.2.3.1). All other text stays. No press goes to a cell of the other sheet by surprise, where
// the next digit would replace the source amount. One selected name (18.17.2.5) or number (18.17.2.1)
// is such a place too, as for a press on the same sheet (`formula-selected-operand.test.ts`).
//
// The standard does not say what a sheet tab does in an open formula: these tests hold the rules.

import { afterEach, describe, expect, test } from 'bun:test';
import { c, row } from '../../../../../scripts/fixtures/builder.ts';
import { coversReference } from '../formula-point.ts';
import { bindFormulaField } from '../index.ts';
import { flushEditor } from './flush-editor.ts';
import {
  active,
  caret,
  click,
  content,
  D1,
  destroyEditors,
  drag,
  draft,
  key,
  mount,
  open,
  OTHER,
  press,
  release,
  revision,
  SHEET,
  type,
  type Mounted,
  type Options,
} from './formula-draft-mount.ts';

afterEach(destroyEditors);

const cells = Array.from({ length: 9 }, (_, i) => row(i + 1, [c(`B${i + 1}`, i + 1)])).join('');
const QUOTED = { name: "Bob's costs", headings: true, rows: cells };
const LAST = { name: 'Last', headings: true, rows: cells };
const sheets = [SHEET, OTHER, QUOTED, LAST];
const [COSTS, OTHER_TAB, BOB, LAST_TAB] = [0, 1, 2, 3];

/** What a sheet tab of the adapters runs on a press: the sheet, then the keyboard. */
function pressTab(m: Mounted, sheet: number): boolean {
  const shown = m.editor.setActiveSheet(sheet);
  m.editor.focus();
  flushEditor(m.editor);
  return shown;
}

type Field = Mounted & { field: HTMLTextAreaElement };
const place = (m: Mounted) => {
  const { activeSheet, editSheet } = m.editor.snapshot();
  return [activeSheet, editSheet];
};
const said = (m: Mounted) => m.editor.snapshot().refusal?.code ?? null;
const enter = (m: Field) => {
  if (m.field === m.input) key(m.field, 'Enter');
  else m.editor.commitEdit('down');
  flushEditor(m.editor);
};
const escape = (m: Field) => {
  if (m.field === m.input) key(m.field, 'Escape');
  else m.editor.cancelEdit();
  flushEditor(m.editor);
};

/** The text of a draft with `|` at the caret, or at both ends of the selection. */
function marked(text: string): readonly [string, number, number] {
  const start = text.indexOf('|');
  const end = text.lastIndexOf('|');
  return [text.replaceAll('|', ''), start, end === start ? start : end - 1];
}

/** Type a formula in D1, then put the caret or the selection at the marks. */
async function typed(where: 'cell' | 'bar', text: string, options: Options = { sheets }) {
  const [formula, start, end] = marked(text);
  const m = await open(where, formula, options);
  m.field.setSelectionRange(start, end);
  flushEditor(m.editor);
  return m;
}

/** Store a formula in D1, then take it: with F2 in the cell, or with the keyboard in the bar. */
async function stored(where: 'cell' | 'bar', text: string, options: Options = { sheets }) {
  const [formula, start, end] = marked(text);
  const m = await mount(options);
  m.editor.select(D1);
  m.editor.enterValue(formula);
  flushEditor(m.editor);
  const field = where === 'cell' ? m.input : m.bar;
  if (where === 'cell') key(m.scroller, 'F2');
  else m.bar.focus();
  field.setSelectionRange(start, end);
  flushEditor(m.editor);
  expect(m.doc.activeElement).toBe(field);
  return { ...m, field };
}

for (const where of ['bar', 'cell'] as const) {
  describe(`a sheet tab over a reference of a formula in the ${where}`, () => {
    for (const [text, tab, ref, result] of [
      // The caret at the start, inside, and at the end of the reference.
      ['=SUM(|B2,100)', BOB, 'B4', "=SUM('Bob''s costs'!B4,100)"],
      ['=SUM(B|2,100)', BOB, 'B4', "=SUM('Bob''s costs'!B4,100)"],
      ['=SUM(B2|,100)', BOB, 'B4', "=SUM('Bob''s costs'!B4,100)"],
      ['=SUM(|B2|,100)', BOB, 'B4', "=SUM('Bob''s costs'!B4,100)"],
      ['=|B2|', OTHER_TAB, 'A1', '=Other!A1'],
      ['=B|2+C2*2', OTHER_TAB, 'A1', '=Other!A1+C2*2'],
      // The markers stay, and so does the rest of the text, spaces included.
      ['=SUM( |$B$2| , C3 )/2', BOB, 'B4', "=SUM( 'Bob''s costs'!$B$4 , C3 )/2"],
      ['=SUM(B$2|,$C3)', OTHER_TAB, 'A1', '=SUM(Other!A$1,$C3)'],
      ['=SUM($B2:C$|5,1)', OTHER_TAB, 'A1', '=SUM(Other!$A1,1)'],
      // A reference that names a sheet: the one of the tab, and another one.
      ["=SUM(|'Bob''s costs'!$B2|,C2)", BOB, 'B4', "=SUM('Bob''s costs'!$B4,C2)"],
      ['=SUM(Other!$A$1|,C2)', BOB, 'B4', "=SUM('Bob''s costs'!$B$4,C2)"],
      ["=SUM(|'Bob''s costs'!B2:B4|,C2)", LAST_TAB, 'B3', '=SUM(Last!B3,C2)'],
    ] as const)
      test(`${text}, then ${ref} on the sheet ${tab}`, async () => {
        const m = await typed(where, text);
        const [formula, ...selection] = marked(text);
        const before = revision(m);
        expect(pressTab(m, tab)).toBe(true);
        // The tab changes only the shown sheet.
        expect([place(m), draft(m), said(m)]).toEqual([[tab, 0], formula, null]);
        expect([m.doc.activeElement === m.field, caret(m.field)]).toEqual([true, selection]);
        const source = m.editor.snapshot().selection;
        click(m, ref);
        flushEditor(m.editor);
        expect([draft(m), place(m), revision(m)]).toEqual([result, [tab, 0], before]);
        // The caret goes after the new reference, and no cell of the source sheet is active.
        const after = result.length - (formula.length - endOfReference(formula, selection[1]!));
        expect([m.doc.activeElement === m.field, caret(m.field)]).toEqual([true, [after, after]]);
        expect(m.editor.snapshot().selection).toEqual(source);
        enter(m);
        expect([place(m), revision(m), active(m)]).toEqual([
          [COSTS, null],
          before + 1,
          { row: 1, col: 3 },
        ]);
        expect(content(m, 'D1')).toBe(result);
        expect(m.editor.undo().ok).toBe(true);
        expect(content(m, 'D1')).toBe('');
      });

    test('Shift extends a typed range on its sheet and keeps both markers', async () => {
      const m = await typed(where, "=SUM('Bob''s costs'!$B2:B$4|,C2)");
      const before = revision(m);
      expect(pressTab(m, BOB)).toBe(true);
      click(m, 'B7', { shiftKey: true });
      flushEditor(m.editor);
      const extended = "=SUM('Bob''s costs'!$B2:B$7,C2)";
      expect(draft(m)).toBe(extended);
      expect(revision(m)).toBe(before);
      enter(m);
      expect(content(m, 'D1')).toBe(extended);
      expect(m.editor.undo().ok).toBe(true);
      expect(content(m, 'D1')).toBe('');
    });

    test('Shift cannot move the second end to a different sheet', async () => {
      const m = await typed(where, '=SUM(B2:B4|,C2)');
      const before = revision(m);
      expect(pressTab(m, BOB)).toBe(true);
      click(m, 'B7', { shiftKey: true });
      flushEditor(m.editor);
      expect(draft(m)).toBe('=SUM(B2:B4,C2)');
      expect(said(m)).toBe('formula-reference');
      expect(revision(m)).toBe(before);
      escape(m);
      expect(content(m, 'D1')).toBe('');
    });

    test('a stored formula with a selected reference takes a cell of the other sheet', async () => {
      const m = await stored(where, '=SUM(|$B$2|,100)');
      const before = revision(m);
      expect(pressTab(m, BOB)).toBe(true);
      expect([place(m), draft(m), caret(m.field)]).toEqual([[BOB, 0], '=SUM($B$2,100)', [5, 9]]);
      expect(m.doc.activeElement).toBe(m.field);
      click(m, 'B4');
      // A digit goes in the formula, never in the source cell.
      expect(draft(m)).toBe("=SUM('Bob''s costs'!$B$4,100)");
      type(m.field, '0');
      enter(m);
      expect([content(m, 'D1'), revision(m)]).toEqual([
        "=SUM('Bob''s costs'!$B$40,100)",
        before + 1,
      ]);
      expect(m.editor.selectReference("'Bob''s costs'!B4").ok).toBe(true);
      expect(m.editor.snapshot().activeCell?.content).toBe('4');
    });

    test('a drag there writes a range over the reference, as one undo step', async () => {
      const m = await stored(where, '=SUM(|B2|,C2)');
      pressTab(m, BOB);
      press(m, 'B2');
      drag(m, 'B4');
      drag(m, 'B5');
      release(m, 'B5');
      expect(draft(m)).toBe("=SUM('Bob''s costs'!B2:B5,C2)");
      key(m.field, 'z', { ctrlKey: true });
      expect([draft(m), caret(m.field), place(m)]).toEqual(['=SUM(B2,C2)', [5, 7], [BOB, 0]]);
      key(m.field, 'y', { ctrlKey: true });
      expect(draft(m)).toBe("=SUM('Bob''s costs'!B2:B5,C2)");
      // The pick is live: the next press and the tab of a third sheet replace it only.
      click(m, 'B3');
      pressTab(m, LAST_TAB);
      click(m, 'B6');
      expect(draft(m)).toBe('=SUM(Last!B6,C2)');
    });

    test('Escape after the tab gives back the sheet and the stored formula', async () => {
      for (const picks of [false, true]) {
        const m = await stored(where, '=SUM(|B2|,100)');
        const was = m.editor.snapshot();
        pressTab(m, BOB);
        if (picks) click(m, 'B4');
        escape(m);
        const now = m.editor.snapshot();
        expect([place(m), now.editing, now.revision]).toEqual([[COSTS, null], false, was.revision]);
        expect([now.selection, now.canRedo]).toEqual([was.selection, false]);
        expect(m.doc.activeElement).toBe(m.scroller);
        expect(content(m, 'D1')).toBe('=SUM(B2,100)');
      }
    });

    test('Enter with no pick keeps the stored formula, and writes nothing', async () => {
      const m = await stored(where, '=SUM(|B2|,100)');
      const before = revision(m);
      pressTab(m, BOB);
      enter(m);
      expect([place(m), revision(m), content(m, 'D1')]).toEqual([
        [COSTS, null],
        before,
        '=SUM(B2,100)',
      ]);
    });

    test('back on the first sheet, a press replaces a reference to any sheet', async () => {
      const m = await stored(where, "=SUM(|'Bob''s costs'!$B$2|,100)");
      pressTab(m, BOB);
      expect(pressTab(m, COSTS)).toBe(true);
      expect([place(m), caret(m.field)]).toEqual([
        [COSTS, 0],
        [5, 24],
      ]);
      click(m, 'C3');
      expect([draft(m), place(m)]).toEqual(['=SUM($C$3,100)', [COSTS, 0]]);
      // The pick goes on with a drag, a key, and F4, as each other pick.
      press(m, 'C3');
      drag(m, 'C5');
      release(m, 'C5');
      expect(draft(m)).toBe('=SUM($C$3:$C$5,100)');
      click(m, 'C3');
      key(m.field, 'ArrowDown');
      expect(draft(m)).toBe('=SUM($C$4,100)');
      key(m.field, 'F4');
      expect(draft(m)).toBe('=SUM(C$4,100)');
      enter(m);
      expect(content(m, 'D1')).toBe('=SUM(C$4,100)');
    });

    test('with no tab first, a press over a reference to another sheet still commits', async () => {
      const m = await typed(where, '=SUM(|Other!A1|,100)');
      click(m, 'C3');
      flushEditor(m.editor);
      expect([m.editor.snapshot().editing, active(m)]).toEqual([false, { row: 2, col: 2 }]);
      expect(content(m, 'D1')).toBe('=SUM(Other!A1,100)');
    });

    for (const text of [
      '=SUM(B2,100|)',
      '=SUM(B2,C2)|',
      '=B2+C2|',
      '=SUM(|B2,C2|)',
      '=SU|M(B2,C2)',
      '=SUM(B2,"B|3")',
      '=PI(|)',
    ])
      test(`another place commits the complete formula: ${text}`, async () => {
        const m = await typed(where, text);
        const before = revision(m);
        expect(pressTab(m, BOB)).toBe(true);
        expect([place(m), revision(m)]).toEqual([[BOB, null], before + 1]);
        expect(m.doc.activeElement).toBe(m.scroller);
        m.editor.setActiveSheet(COSTS);
        expect(content(m, 'D1')).toBe(marked(text)[0]);
      });

    test('one end of a range keeps the formula, its selection, and the sheet', async () => {
      const m = await typed(where, '=SUM(B2:|C3|,1)');
      expect(pressTab(m, BOB)).toBe(false);
      expect([place(m), draft(m), said(m)]).toEqual([[COSTS, 0], '=SUM(B2:C3,1)', 'edit-pending']);
      expect([m.doc.activeElement === m.field, caret(m.field)]).toEqual([true, [8, 10]]);
      click(m, 'C5');
      expect([draft(m), said(m)]).toEqual(['=SUM(B2:C5,1)', null]);
    });

    test('a sheet name that is not unique keeps the formula and the sheet', async () => {
      const twins = [SHEET, OTHER, { ...LAST, name: 'other' }];
      const m = await typed(where, '=SUM(|B2|,1)', { sheets: twins });
      expect(pressTab(m, 1)).toBe(false);
      expect([place(m), draft(m), said(m)]).toEqual([[COSTS, 0], '=SUM(B2,1)', 'edit-pending']);
    });

    test('a new sheet and a typed address commit the complete formula first', async () => {
      const m = await typed(where, '=SUM(|B2|,1)');
      expect(m.editor.addSheet().ok).toBe(true);
      expect(place(m)).toEqual([1, null]);
      const n = await typed(where, '=SUM(|B2|,1)');
      expect(n.editor.selectReference('Last!B3').ok).toBe(true);
      expect([place(n), active(n)]).toEqual([[LAST_TAB, null], { row: 2, col: 1 }]);
      expect(content(n, 'Costs!D1')).toBe('=SUM(B2,1)');
    });
  });
}

describe('a sheet tab over a selected name or number', () => {
  const definedNames = '<definedName name="Revenue">Costs!$B$1:$B$3</definedName>';
  const options: Options = { sheets, definedNames };

  for (const where of ['bar', 'cell'] as const) {
    for (const [text, result] of [
      ['=SUM(|Revenue|,1)*2', "=SUM('Bob''s costs'!B4,1)*2"],
      ['=SUM(B2,|100|)', "=SUM(B2,'Bob''s costs'!B4)"],
      ['=|Revenue| *2', "='Bob''s costs'!B4 *2"],
      // Not complete, so a commit would be refused.
      ['=SUM(|Revenue|', "=SUM('Bob''s costs'!B4"],
    ] as const)
      test(`${text} in the ${where} takes a cell of the other sheet`, async () => {
        const m = await typed(where, text, options);
        const [formula, ...selection] = marked(text);
        expect(pressTab(m, BOB)).toBe(true);
        expect([place(m), draft(m), said(m)]).toEqual([[BOB, 0], formula, null]);
        expect([m.doc.activeElement === m.field, caret(m.field)]).toEqual([true, selection]);
        click(m, 'B4');
        const after = result.indexOf('B4') + 2;
        expect([draft(m), caret(m.field), revision(m)]).toEqual([result, [after, after], 0]);
        // The pick is one undo step, and gives the selection back on the shown sheet.
        key(m.field, 'z', { ctrlKey: true });
        expect([draft(m), caret(m.field), place(m)]).toEqual([formula, selection, [BOB, 0]]);
        press(m, 'B2');
        drag(m, 'B4');
        release(m, 'B4');
        expect(draft(m)).toBe(result.replace('B4', 'B2:B4'));
        escape(m);
        expect([place(m), content(m, 'D1'), revision(m)]).toEqual([[COSTS, null], '', 0]);
      });

    test(`a stored formula in the ${where} opens one edit, and Enter writes to its sheet`, async () => {
      const m = await stored(where, '=SUM(|Revenue|,1)', options);
      const before = revision(m);
      expect(pressTab(m, BOB)).toBe(true);
      click(m, 'B4');
      type(m.field, '0');
      enter(m);
      expect([content(m, 'D1'), revision(m), place(m)]).toEqual([
        "=SUM('Bob''s costs'!B40,1)",
        before + 1,
        [COSTS, null],
      ]);
      expect(m.editor.undo().ok).toBe(true);
      expect(content(m, 'D1')).toBe('=SUM(Revenue,1)');
    });

    test(`back on the first sheet, a press in the ${where} replaces it with no sheet name`, async () => {
      const m = await stored(where, '=SUM(|Revenue|,1)', options);
      pressTab(m, BOB);
      expect(pressTab(m, COSTS)).toBe(true);
      click(m, 'C3');
      expect([draft(m), place(m)]).toEqual(['=SUM(C3,1)', [COSTS, 0]]);
    });

    // A press on a cell is refused with these selections too.
    for (const text of [
      '=SUM({1,|2|})',
      '=SUM(|Reve|nue)',
      '=SUM(B2,1|00|)',
      '=IF(B2>1,|"Paid"|,"")',
      '=IF(B2,|TRUE|,1)',
    ])
      test(`${text} in the ${where} takes no reference, and keeps the sheet`, async () => {
        const m = await typed(where, text, options);
        const [formula, ...selection] = marked(text);
        expect(pressTab(m, BOB)).toBe(false);
        expect([place(m), draft(m), said(m)]).toEqual([[COSTS, 0], formula, 'edit-pending']);
        expect([m.doc.activeElement === m.field, caret(m.field)]).toEqual([true, selection]);
        expect(revision(m)).toBe(0);
        // Away from the operand, the complete formula commits.
        m.field.setSelectionRange(formula.length, formula.length);
        expect(pressTab(m, BOB)).toBe(true);
        expect([place(m), revision(m)]).toEqual([[BOB, null], 1]);
      });

    test(`an incomplete formula in the ${where} with a part of a name keeps its own reason`, async () => {
      const m = await typed(where, '=SUM(|Reve|nue', options);
      expect(pressTab(m, BOB)).toBe(false);
      expect([place(m), draft(m), said(m)]).toEqual([
        [COSTS, 0],
        '=SUM(Revenue',
        'unreadable-formula',
      ]);
    });
  }

  test('with no formula bar, the tab keeps the formula', async () => {
    const m = await stored('cell', '=SUM(|Revenue|,1)', options);
    bindFormulaField(m.editor, m.bar, null);
    expect(pressTab(m, BOB)).toBe(false);
    expect([place(m), said(m), caret(m.field)]).toEqual([[COSTS, 0], 'edit-pending', [5, 12]]);
  });
});

describe('a protected worksheet (`x:sheetProtection`, `CT_SheetProtection`, 18.3.1.85)', () => {
  const beforeMerges = '<sheetProtection sheet="1"/>';

  test('a locked cell of the formula bar opens no edit, and the other sheet shows', async () => {
    const rows = row(1, ['<c r="D1"><f>SUM(B2,100)</f><v>1</v></c>']);
    const locked = { name: 'Costs', headings: true, rows, beforeMerges };
    for (const [start, end] of [
      [5, 7],
      [8, 11],
    ] as const) {
      const m = await mount({ sheets: [locked, OTHER] });
      m.editor.select(D1);
      m.bar.focus();
      m.bar.setSelectionRange(start, end);
      flushEditor(m.editor);
      expect(pressTab(m, OTHER_TAB)).toBe(true);
      expect([place(m), said(m), revision(m)]).toEqual([[OTHER_TAB, null], null, 0]);
      m.editor.setActiveSheet(COSTS);
      expect(content(m, 'D1')).toBe('=SUM(B2,100)');
    }
  });

  test('a formula reads the cells of a protected sheet, and writes only to its own', async () => {
    for (const where of ['bar', 'cell'] as const) {
      const m = await typed(where, '=SUM(|', { sheets: [SHEET, { ...OTHER, beforeMerges }] });
      expect(pressTab(m, OTHER_TAB)).toBe(true);
      click(m, 'A1');
      type(m.field, ')');
      enter(m);
      expect([place(m), said(m), content(m, 'D1')]).toEqual([
        [COSTS, null],
        null,
        '=SUM(Other!A1)',
      ]);
    }
  });
});

/** The offset after the reference that ends at or after `at`. */
function endOfReference(text: string, at: number): number {
  return at + /^[\w$:]*/.exec(text.slice(at))![0].length;
}

describe('a stored formula in the formula bar, with no open edit', () => {
  test('the caret alone lets the other sheet show, as a press lets the grid select', async () => {
    const m = await stored('bar', '=SUM(B2|,100)');
    const before = revision(m);
    expect(pressTab(m, BOB)).toBe(true);
    expect([place(m), m.editor.snapshot().editing]).toEqual([[BOB, null], false]);
    expect(revision(m)).toBe(before);
  });

  test('a typed address and a new sheet open no edit over selected text', async () => {
    const m = await stored('bar', '=SUM(|B2|,100)');
    expect(m.editor.selectReference('Last!B3').ok).toBe(true);
    expect([place(m), active(m)]).toEqual([[LAST_TAB, null], { row: 2, col: 1 }]);
    const n = await stored('bar', '=SUM(|B2|,100)');
    expect(n.editor.addSheet().ok).toBe(true);
    expect(place(n)).toEqual([1, null]);
  });

  test('view mode shows the other sheet and opens no edit', async () => {
    const m = await stored('bar', '=SUM(|B2|,100)');
    m.editor.setMode('view');
    expect(pressTab(m, BOB)).toBe(true);
    expect([place(m), said(m)]).toEqual([[BOB, null], null]);
  });
});

test('with no formula bar, the tab keeps a formula that points at a reference', async () => {
  const m = await stored('cell', '=SUM(|B2|,100)');
  bindFormulaField(m.editor, m.bar, null);
  expect(pressTab(m, BOB)).toBe(false);
  expect([place(m), said(m), caret(m.field)]).toEqual([[COSTS, 0], 'edit-pending', [5, 7]]);
  // Away from the references, the same formula lets the sheet show.
  m.field.setSelectionRange(12, 12);
  expect(pressTab(m, BOB)).toBe(true);
  expect(place(m)).toEqual([BOB, null]);
});

test('composed text keeps the sheet', async () => {
  const m = await typed('cell', '=SUM(|B2|,100)');
  const { Event: E } = m.doc.defaultView as unknown as typeof globalThis;
  m.input.dispatchEvent(new E('compositionstart', { bubbles: true }));
  expect(m.editor.setActiveSheet(BOB)).toBe(false);
  expect([place(m), said(m)]).toEqual([[COSTS, 0], 'composing']);
});

test('coversReference finds a reference to any sheet, or one end of a range', () => {
  const covers = (text: string): boolean => {
    const [formula, start, end] = marked(text);
    return coversReference({ text: formula, start, end });
  };
  for (const text of [
    '=|A1',
    '=A1|+1',
    '=SUM(|A1:B2|)',
    '=SUM(A1:|B2|)',
    '=SUM([1]Data!A1|)',
    '=SUM(|Data:Other!A1|)',
    '=SUM(A1|',
  ])
    expect([text, covers(text)]).toEqual([text, true]);
  for (const text of ['=A1|', '|=A1', '=SUM(|)', '="A1|"', '=Rate|+1', '=|A1+B1|', '=1|', 'A1|'])
    expect([text, covers(text)]).toEqual([text, false]);
});
