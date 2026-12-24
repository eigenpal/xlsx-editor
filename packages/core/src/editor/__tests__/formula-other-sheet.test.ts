// An open formula takes references from the cells of another worksheet. A press on a sheet tab shows
// that sheet and keeps the edit, the field with the keyboard, and its caret. Each pick there writes
// the name of the sheet before the reference (`work-sheet-prefix`, ECMA-376 Part 1, 18.17.2.3). The
// commit shows the sheet of the edited cell first and writes there, as one undo step. A cancel puts
// back the sheet, its selection, and its scroll. No other command writes meanwhile.
//
// The active cell (`x:selection/@activeCell`, `CT_Selection`, Part 1, 18.3.1.78) of neither sheet
// moves during the edit. The standard does not say what a sheet tab does in an open formula: these
// tests hold the rules.

import { afterEach, describe, expect, test } from 'bun:test';
import en from '../../../../i18n/en.json';
import { c, row } from '../../../../../scripts/fixtures/builder.ts';
import { editingOf } from '../editing-registry.ts';
import { bindFormulaField, refusalText, type EditResult } from '../index.ts';
import type { EditRoute, EditTarget } from '../editing-host.ts';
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
  outlines,
  pointer,
  press,
  release,
  revision,
  SHEET,
  type,
  win,
  type Mounted,
} from './formula-draft-mount.ts';

afterEach(destroyEditors);

const cells = Array.from({ length: 9 }, (_, i) => row(i + 1, [c(`B${i + 1}`, i + 1)])).join('');
const QUOTED = { name: "Bob's costs", headings: true, rows: cells, merges: ['C3:D4'] };
const LAST = { name: 'Last', headings: true, rows: cells };
const sheets = [SHEET, OTHER, QUOTED, LAST];

/** What a sheet tab of the adapters runs on a press: the sheet, then the keyboard. */
function pressTab(m: Mounted, sheet: number): boolean {
  const shown = m.editor.setActiveSheet(sheet);
  m.editor.focus();
  flushEditor(m.editor);
  return shown;
}

/** The message of the last refusal, from the catalog. */
const message = (m: Mounted) => {
  const { refusal } = m.editor.snapshot();
  const text = (key: string, params?: Readonly<Record<string, string | number>>): string => {
    let node: unknown = en;
    for (const part of key.split('.')) node = (node as Record<string, unknown>)[part];
    return String(node).replace(/\{(\w+)\}/g, (all, k: string) => String(params?.[k] ?? all));
  };
  return refusal ? refusalText(refusal, text) : null;
};
const OPEN_EDIT =
  'a cell edit is still open. Press Enter to finish it or Escape to cancel it, then';
const NOT_SAVED = `The workbook was not saved: ${OPEN_EDIT} save again.`;
const NOT_APPLIED = `The command was not applied: ${OPEN_EDIT} try again.`;

const store = (m: Mounted) => editingOf(m.editor)!.target!.store;
/** The live region of the grid. The argument help of the cell editor has a status of its own. */
const live = (m: Mounted) => m.host.querySelector('.xlsx-surface > .xlsx-live')?.textContent;
const place = (m: Mounted) => {
  const { activeSheet, editSheet } = m.editor.snapshot();
  return [activeSheet, editSheet];
};
/** Enter in the field: the adapter of the formula bar runs `commitEdit`. */
const enter = (m: Mounted & { field: HTMLTextAreaElement }) => {
  if (m.field === m.input) key(m.field, 'Enter');
  else m.editor.commitEdit('down');
  flushEditor(m.editor);
};
const escape = (m: Mounted & { field: HTMLTextAreaElement }) => {
  if (m.field === m.input) key(m.field, 'Escape');
  else m.editor.cancelEdit();
  flushEditor(m.editor);
};

for (const where of ['bar', 'cell'] as const)
  describe(`cells of another sheet in a formula of the ${where}`, () => {
    test('a drag there, the end of the call, and Enter write to the first sheet', async () => {
      const m = await open(where, '=SUM(', { sheets });
      const before = revision(m);
      expect(pressTab(m, 1)).toBe(true);
      expect([place(m), draft(m), caret(m.field)]).toEqual([[1, 0], '=SUM(', [5, 5]]);
      expect(m.doc.activeElement).toBe(m.field);
      expect(live(m)).toBe('Sheet Other. Select cells for the formula in D1 on the sheet Costs.');
      const other = m.editor.snapshot().selection;
      press(m, 'B1');
      drag(m, 'B2');
      drag(m, 'B3');
      expect(draft(m)).toBe('=SUM(Other!B1:B3');
      release(m, 'B3');
      expect([outlines(m), revision(m)]).toEqual([1, before]);
      type(m.field, ')');
      flushEditor(m.editor);
      // The key keeps the sheet: only a commit, a cancel, or a tab goes back.
      expect([place(m), draft(m)]).toEqual([[1, 0], '=SUM(Other!B1:B3)']);
      expect(m.editor.snapshot().selection).toEqual(other);
      expect(revision(m)).toBe(before);
      enter(m);
      expect([place(m), revision(m)]).toEqual([[0, null], before + 1]);
      expect(active(m)).toEqual({ row: 1, col: 3 });
      expect(m.doc.activeElement).toBe(m.scroller);
      expect(content(m, 'D1')).toBe('=SUM(Other!B1:B3)');
      expect(m.editor.undo().ok).toBe(true);
      expect([content(m, 'D1'), m.editor.snapshot().canUndo]).toEqual(['', false]);
      m.editor.setActiveSheet(1);
      expect(m.editor.snapshot().selection).toEqual(other);
      expect(m.editor.snapshot().activeCell?.content).toBe('1');
    });

    test('Alt and a page key pick cells across the tabs and leave the original selection intact', async () => {
      const m = await open(where, '=SUM(', {
        sheets: [SHEET, { ...OTHER, state: 'hidden' }, QUOTED],
      });
      const before = revision(m);
      const page = (k: string) => {
        expect(key(m.field, k, { altKey: true }).defaultPrevented).toBe(true);
        flushEditor(m.editor);
        expect(m.doc.activeElement).toBe(m.field);
      };
      page('PageDown');
      expect([place(m), draft(m), caret(m.field)]).toEqual([[2, 0], '=SUM(', [5, 5]]);
      key(m.field, 'ArrowRight');
      key(m.field, 'ArrowDown', { shiftKey: true });
      expect(draft(m)).toBe("=SUM('Bob''s costs'!B1:B2");
      type(m.field, ',');
      page('PageUp');
      expect([place(m), revision(m)]).toEqual([[0, 0], before]);
      key(m.field, 'ArrowLeft');
      expect(draft(m)).toBe("=SUM('Bob''s costs'!B1:B2,C1");
      type(m.field, ')');
      expect(m.editor.commitEdit('down').ok).toBe(true);
      expect(content(m, 'D1')).toBe("=SUM('Bob''s costs'!B1:B2,C1)");
    });

    test('a page key never commits a complete formula or takes a browser shortcut', async () => {
      const m = await open(where, '=B2*5', { sheets });
      const before = revision(m);
      for (const init of [
        { altKey: true },
        { ctrlKey: true },
        { metaKey: true },
        { altKey: true, shiftKey: true },
      ]) {
        expect(key(m.field, 'PageDown', init).defaultPrevented).toBe(false);
        expect([place(m), draft(m), revision(m)]).toEqual([[0, 0], '=B2*5', before]);
      }
    });

    test('the tab of the first sheet goes back with the edit open', async () => {
      const m = await open(where, '=SUM(', { sheets });
      const before = revision(m);
      pressTab(m, 1);
      click(m, 'B2');
      type(m.field, ',');
      expect(pressTab(m, 0)).toBe(true);
      expect([place(m), m.doc.activeElement === m.field]).toEqual([[0, 0], true]);
      expect(m.input.hasAttribute('data-offscreen')).toBe(false);
      click(m, 'C2');
      expect([draft(m), revision(m)]).toEqual(['=SUM(Other!B2,C2', before]);
      // A complete formula goes back too: only another sheet needs a place for a reference.
      pressTab(m, 1);
      type(m.field, ')');
      expect(pressTab(m, 0)).toBe(true);
      expect([place(m), draft(m)]).toEqual([[0, 0], '=SUM(Other!B2,C2)']);
      enter(m);
      expect(content(m, 'D1')).toBe('=SUM(Other!B2,C2)');
    });

    test('the live pick moves between the sheets', async () => {
      const m = await open(where, '=', { sheets });
      click(m, 'B2');
      pressTab(m, 1);
      click(m, 'B4');
      expect(draft(m)).toBe('=Other!B4');
      pressTab(m, 2);
      click(m, 'B5');
      expect(draft(m)).toBe("='Bob''s costs'!B5");
      pressTab(m, 0);
      click(m, 'C3');
      expect([draft(m), revision(m)]).toEqual(['=C3', 0]);
    });

    test('Shift extends a pick on its own sheet only', async () => {
      const m = await open(where, '=SUM(', { sheets });
      click(m, 'B2');
      pressTab(m, 1);
      click(m, 'B4', { shiftKey: true });
      expect(draft(m)).toBe('=SUM(Other!B4');
      click(m, 'C5', { shiftKey: true });
      expect(draft(m)).toBe('=SUM(Other!B4:C5');
    });

    test('a cancel puts back the sheet, its selection, its scroll, and the history', async () => {
      const m = await mount({
        sheets: [{ ...SHEET, rows: SHEET.rows + row(300, [c('A300', 1)]) }, OTHER],
      });
      m.editor.selectRanges([
        { anchor: { row: 1, col: 1 }, focus: { row: 2, col: 2 } },
        { anchor: D1, focus: { row: 3, col: 4 } },
      ]);
      flushEditor(m.editor);
      const scrollTo = (top: number) => {
        m.scroller.scrollTop = top;
        m.scroller.dispatchEvent(new (win(m.stage).Event)('scroll'));
        flushEditor(m.editor);
      };
      scrollTo(20);
      const was = m.editor.snapshot();
      const field = where === 'cell' ? m.input : m.bar;
      if (where === 'cell') m.editor.beginEdit('', 'enter');
      else field.focus();
      field.setSelectionRange(0, field.value.length);
      type(field, '=SUM(');
      flushEditor(m.editor);
      const top = m.scroller.scrollTop;
      pressTab(m, 1);
      click(m, 'B2');
      scrollTo(60);
      escape({ ...m, field });
      const now = m.editor.snapshot();
      expect([place(m), now.editing, m.doc.activeElement]).toEqual([[0, null], false, m.scroller]);
      expect([now.selection, now.selectionRef]).toEqual([was.selection, was.selectionRef]);
      expect(m.scroller.scrollTop).toBe(top);
      expect([now.revision, now.canUndo, now.canRedo]).toEqual([was.revision, false, false]);
      expect(content(m, 'D1')).toBe('');
      expect(m.host.querySelectorAll('.xlsx-formula-outline').length).toBe(0);
    });

    test('Escape in a drag gives back the draft of the press, on the same sheet', async () => {
      const m = await open(where, '=SUM(', { sheets });
      pressTab(m, 1);
      press(m, 'B1');
      drag(m, 'B4');
      key(m.field, 'Escape');
      expect([draft(m), place(m)]).toEqual(['=SUM(', [1, 0]]);
      // A sheet change in a drag ends it too.
      press(m, 'B1');
      drag(m, 'B4');
      expect(m.editor.setActiveSheet(0)).toBe(true);
      expect([draft(m), place(m)]).toEqual(['=SUM(', [0, 0]]);
    });

    test('nested, empty, and replaced arguments', async () => {
      const m = await open(where, '=IF(MAX(,C2)>0,,B2)', { sheets });
      m.field.setSelectionRange(8, 8);
      expect(pressTab(m, 1)).toBe(true);
      click(m, 'B3');
      expect(draft(m)).toBe('=IF(MAX(Other!B3,C2)>0,,B2)');
      const gap = draft(m)!.indexOf(',,') + 1;
      m.field.setSelectionRange(gap, gap);
      click(m, 'A1');
      expect(draft(m)).toBe('=IF(MAX(Other!B3,C2)>0,Other!A1,B2)');
      // A reference to the first sheet, and one of this sheet with its markers.
      const from = draft(m)!.lastIndexOf('B2');
      m.field.setSelectionRange(from, from + 2);
      click(m, 'B5');
      expect(draft(m)).toBe('=IF(MAX(Other!B3,C2)>0,Other!A1,Other!B5)');
      key(m.field, 'F4');
      expect(draft(m)).toBe('=IF(MAX(Other!B3,C2)>0,Other!A1,Other!$B$5)');
      click(m, 'C6');
      expect(draft(m)).toBe('=IF(MAX(Other!B3,C2)>0,Other!A1,Other!$C$6)');
      enter(m);
      expect(content(m, 'D1')).toBe('=IF(MAX(Other!B3,C2)>0,Other!A1,Other!$C$6)');
    });

    test('undo and redo step the picks on both sheets, and the sheet stays', async () => {
      const m = await open(where, '=SUM(', { sheets });
      click(m, 'B2');
      type(m.field, ',');
      pressTab(m, 1);
      press(m, 'B1');
      drag(m, 'B4');
      release(m, 'B4');
      const undo = () => key(m.field, 'z', { ctrlKey: true });
      const redo = () => key(m.field, 'y', { ctrlKey: true });
      undo();
      expect([draft(m), place(m)]).toEqual(['=SUM(B2,', [1, 0]]);
      redo();
      expect(draft(m)).toBe('=SUM(B2,Other!B1:B4');
      // The redone pick is live: the next press replaces it.
      click(m, 'A1');
      expect(draft(m)).toBe('=SUM(B2,Other!A1');
      undo();
      undo();
      expect([draft(m), caret(m.field), revision(m)]).toEqual(['=SUM(B2,', [8, 8], 0]);
      expect(m.editor.snapshot().canUndo).toBe(false);
    });

    test('only the references to the shown sheet have an outline', async () => {
      const m = await open(where, "=SUM(B2,C2:C4,Other!A1,'Bob''s costs'!B2,", { sheets });
      flushEditor(m.editor);
      expect(outlines(m)).toBe(2);
      pressTab(m, 1);
      expect(outlines(m)).toBe(1);
      pressTab(m, 2);
      expect(outlines(m)).toBe(1);
      pressTab(m, 3);
      expect(outlines(m)).toBe(0);
      pressTab(m, 0);
      expect(outlines(m)).toBe(2);
    });

    test('a complete formula commits to its own sheet, then the third sheet shows', async () => {
      const m = await open(where, '=SUM(', { sheets });
      pressTab(m, 1);
      click(m, 'B2');
      type(m.field, ')');
      const before = revision(m);
      expect(pressTab(m, 3)).toBe(true);
      expect([place(m), revision(m)]).toEqual([[3, null], before + 1]);
      m.editor.setActiveSheet(0);
      expect(content(m, 'D1')).toBe('=SUM(Other!B2)');
    });

    test('a refused commit shows the first sheet with the text, the field, and the reason', async () => {
      const m = await open(where, '=SUM(', { sheets });
      pressTab(m, 1);
      click(m, 'B2');
      type(m.field, ',');
      enter(m);
      expect([place(m), draft(m), revision(m)]).toEqual([[0, 0], '=SUM(Other!B2,', 0]);
      expect(m.editor.snapshot().refusal).not.toBeNull();
      expect([m.doc.activeElement === m.field, caret(m.field)]).toEqual([true, [14, 14]]);
    });

    test('a press that is no pick changes nothing on the shown sheet', async () => {
      const m = await open(where, '=SUM(', { sheets });
      pressTab(m, 1);
      click(m, 'B2');
      type(m.field, ')');
      const was = m.editor.snapshot().selection;
      click(m, 'A1');
      expect([draft(m), place(m), revision(m)]).toEqual(['=SUM(Other!B2)', [1, 0], 0]);
      expect(m.editor.snapshot().selection).toEqual(was);
      expect(m.editor.snapshot().refusal?.code).toBe('edit-pending');
      expect(m.doc.activeElement).toBe(m.field);
    });

    test('a refused save or press there names the keys, and Enter or Escape lets both run', async () => {
      for (const finish of [enter, escape]) {
        const m = await open(where, '=SUM(', { sheets });
        pressTab(m, 1);
        click(m, 'B2');
        type(m.field, ')');
        const { editor } = m;
        const attempts: readonly (readonly [() => unknown, string])[] = [
          [() => expect(editor.save()).toBeNull(), NOT_SAVED],
          [async () => expect(await editor.saveInTasks()).toBeNull(), NOT_SAVED],
          [() => click(m, 'A1'), NOT_APPLIED],
        ];
        for (const [run, text] of attempts) {
          await run();
          expect(message(m)).toBe(text);
          expect([draft(m), place(m), revision(m)]).toEqual(['=SUM(Other!B2)', [1, 0], 0]);
          expect([m.doc.activeElement === m.field, caret(m.field)]).toEqual([true, [14, 14]]);
        }
        finish(m);
        const stored = finish === enter ? '=SUM(Other!B2)' : '';
        expect([place(m), message(m)]).toEqual([[0, null], null]);
        expect(editor.save()).not.toBeNull();
        expect(pressTab(m, 1)).toBe(true);
        click(m, 'A1');
        expect([active(m), message(m)]).toEqual([{ row: 0, col: 0 }, null]);
        editor.setActiveSheet(0);
        expect(content(m, 'D1')).toBe(stored);
      }
    });

    test('Enter after a refused save of an unfinished formula gives the reason of the formula', async () => {
      for (const [text, reason] of [
        ['=SUM(Other!B2', 'closing parenthesis'],
        ['=ROUND(Other!B2)', 'needs “digits”'],
      ] as const) {
        const m = await open(where, '=SUM(', { sheets });
        pressTab(m, 1);
        m.field.setSelectionRange(0, m.field.value.length);
        type(m.field, text);
        expect([m.editor.save(), message(m), place(m)]).toEqual([null, NOT_SAVED, [1, 0]]);
        enter(m);
        expect([draft(m), place(m), revision(m)]).toEqual([text, [0, 0], 0]);
        expect(message(m)).toContain(reason);
        // On its own sheet, the save tries the commit and gives that reason too.
        expect(m.editor.save()).toBeNull();
        expect(message(m)).toStartWith('The workbook was not saved');
        expect(message(m)).toContain(reason);
        expect(draft(m)).toBe(text);
      }
    });

    test('no other command writes, saves, or moves while another sheet shows', async () => {
      const m = await open(where, '=', { sheets });
      pressTab(m, 1);
      click(m, 'B2');
      const { editor } = m;
      const at = { row: 4, col: 4 };
      const commands: Readonly<Record<string, () => EditResult | boolean | Uint8Array | null>> = {
        save: () => editor.save(),
        select: () => editor.select(at),
        view: () => editor.setMode('view'),
        enterValue: () => editor.enterValue('9', at),
        enterActive: () => editor.enterValue('9'),
        enterSameCell: () => editor.enterValue('9', D1),
        clear: () => editor.clearValues(),
        clearAll: () => editor.clearAll(),
        format: () => editor.applyFormat({ bold: true }),
        toggle: () => editor.toggleFormat('bold'),
        insertRows: () => editor.insertRows(),
        deleteRows: () => editor.deleteRows(),
        insertColumns: () => editor.insertColumns(),
        deleteColumns: () => editor.deleteColumns(),
        merge: () => editor.mergeCells(),
        headings: () => editor.setShowHeadings(false),
        width: () => editor.setColumnWidth(0, 0, 20),
        height: () => editor.setRowHeight(0, 0, 40),
        addSheet: () => editor.addSheet(),
        renameShown: () => editor.renameSheet(1, 'New'),
        renameHome: () => editor.renameSheet(0, 'New'),
        deleteShown: () => editor.deleteSheet(1),
        deleteHome: () => editor.deleteSheet(0),
        move: () => editor.moveSheet(0, 2),
        paste: () => editor.paste({ text: '7' }),
        goTo: () => editor.selectReference('Last!B2'),
        goToHere: () => editor.selectReference('C3'),
        redo: () => editor.redo(),
      };
      const was = editor.snapshot();
      for (const [name, run] of Object.entries(commands)) {
        const r = run();
        const done = typeof r === 'object' && r !== null && 'ok' in r ? r.ok : !!r;
        const { refusal, sheets: tabs, selection, mode } = editor.snapshot();
        expect([name, done, refusal?.code]).toEqual([name, false, 'edit-pending']);
        expect([name, place(m), draft(m), revision(m)]).toEqual([name, [1, 0], '=Other!B2', 0]);
        expect([tabs, selection, mode]).toEqual([was.sheets, was.selection, was.mode]);
        editor.dismissRefusal();
      }
      expect([editor.copy().ok, editor.cut().ok, await editor.saveInTasks()]).toEqual([
        false,
        false,
        null,
      ]);
      expect([place(m), draft(m), revision(m)]).toEqual([[1, 0], '=Other!B2', 0]);
      enter(m);
      expect(content(m, 'D1')).toBe('=Other!B2');
    });

    test('pasted text goes in the draft, and never in the shown sheet', async () => {
      const m = await open(where, '=SUM(', { sheets });
      pressTab(m, 1);
      m.field.setSelectionRange(5, 5);
      type(m.field, 'B2)', 'insertFromPaste');
      // A reference with no sheet name is on the sheet of the formula, so it has no outline here.
      flushEditor(m.editor);
      expect([outlines(m), revision(m)]).toEqual([0, 0]);
      enter(m);
      expect([place(m), content(m, 'D1')]).toEqual([[0, null], '=SUM(B2)']);
    });

    test('an unmount commits to the first sheet, and undo in the toolbar cancels', async () => {
      const m = await open(where, '=', { sheets });
      pressTab(m, 1);
      click(m, 'B2');
      m.editor.detach();
      expect([place(m), revision(m)]).toEqual([[0, null], 1]);
      expect(content(m, 'D1')).toBe('=Other!B2');
      const n = await open(where, '=', { sheets });
      pressTab(n, 1);
      expect(n.editor.undo().ok).toBe(true);
      expect([place(n), revision(n), n.editor.snapshot().editing]).toEqual([[0, null], 0, false]);
    });
  });

describe('sheets that a pick can name', () => {
  test('a name with a space and an apostrophe, and a merged cell', async () => {
    const m = await open('bar', '=SUM(', { sheets });
    pressTab(m, 2);
    press(m, 'B1');
    drag(m, 'B4');
    release(m, 'B4');
    expect(draft(m)).toBe("=SUM('Bob''s costs'!B1:B4");
    type(m.field, ',');
    click(m, 'D4');
    expect(draft(m)).toBe("=SUM('Bob''s costs'!B1:B4,'Bob''s costs'!C3");
    type(m.field, ')');
    enter(m);
    expect(content(m, 'D1')).toBe("=SUM('Bob''s costs'!B1:B4,'Bob''s costs'!C3)");
  });

  test('a hidden sheet stays hidden, with the draft as it was', async () => {
    const m = await open('bar', '=SUM(', { sheets: [SHEET, { ...OTHER, state: 'hidden' }] });
    expect(pressTab(m, 1)).toBe(false);
    expect([place(m), draft(m)]).toEqual([[0, 0], '=SUM(']);
  });

  test('two sheets with one name take no pick', async () => {
    const m = await open('bar', '=SUM(,C2)', {
      sheets: [SHEET, OTHER, { ...LAST, name: 'other' }],
    });
    m.field.setSelectionRange(5, 5);
    for (const sheet of [1, 2]) {
      expect(pressTab(m, sheet)).toBe(false);
      expect([place(m), m.editor.snapshot().refusal?.code]).toEqual([[0, 0], 'edit-pending']);
    }
  });

  test('the first formula bar can go while the other sheet shows', async () => {
    const m = await open('cell', '=SUM(', { sheets });
    pressTab(m, 1);
    bindFormulaField(m.editor, m.bar, null);
    click(m, 'B2');
    type(m.field, ')');
    expect(pressTab(m, 0)).toBe(true);
    enter(m);
    expect(content(m, 'D1')).toBe('=SUM(Other!B2)');
  });
});

test('composed text keeps the sheet, and nothing commits it', async () => {
  const m = await open('cell', '=', { sheets });
  pressTab(m, 1);
  m.input.dispatchEvent(new (win(m.input).Event)('compositionstart', { bubbles: true }));
  for (const sheet of [0, 3]) expect(m.editor.setActiveSheet(sheet)).toBe(false);
  expect(m.editor.commitEdit().ok).toBe(false);
  expect(m.editor.snapshot().refusal?.code).toBe('composing');
  expect([place(m), draft(m), revision(m)]).toEqual([[1, 0], '=', 0]);
});

test('a touch points with a tap on the other sheet', async () => {
  const m = await open('bar', '=SUM(', { sheets });
  pressTab(m, 1);
  const touch = { pointerType: 'touch' };
  pointer(m, 'pointerdown', 'B2', { buttons: 1, ...touch });
  expect(draft(m)).toBe('=SUM(');
  pointer(m, 'pointerup', 'B2', touch);
  expect(draft(m)).toBe('=SUM(Other!B2');
});

describe('the workbook changes under a formula that shows another sheet', () => {
  const picked = async () => {
    const m = await open('bar', '=', { sheets });
    pressTab(m, 1);
    click(m, 'B2');
    return m;
  };

  test('a sheet before the first one, and a move: the commit finds its sheet', async () => {
    const m = await picked();
    expect(store(m).transact([{ op: 'addSheet', name: 'New', index: 0 }]).ok).toBe(true);
    expect(store(m).transact([{ op: 'moveSheet', sheet: 'Costs', index: 3 }]).ok).toBe(true);
    flushEditor(m.editor);
    expect([place(m), draft(m)]).toEqual([[1, 3], '=Other!B2']);
    enter(m);
    expect([place(m), content(m, 'D1')]).toEqual([[3, null], '=Other!B2']);
  });

  test('the shown sheet goes: the first one shows, and the lost name does not commit', async () => {
    const m = await picked();
    expect(store(m).transact([{ op: 'deleteSheet', sheet: 'Other' }]).ok).toBe(true);
    flushEditor(m.editor);
    expect([place(m), draft(m)]).toEqual([[0, 0], '=Other!B2']);
    const before = revision(m);
    enter(m);
    expect([draft(m), revision(m)]).toEqual(['=Other!B2', before]);
    expect(m.editor.snapshot().refusal).not.toBeNull();
  });

  test('a new name of the shown sheet: the old one does not commit, the next pick has it', async () => {
    const m = await picked();
    expect(store(m).transact([{ op: 'renameSheet', sheet: 'Other', name: 'Q1 26' }]).ok).toBe(true);
    flushEditor(m.editor);
    const before = revision(m);
    click(m, 'B3');
    expect(draft(m)).toBe("='Q1 26'!B3");
    enter(m);
    expect([content(m, 'D1'), revision(m)]).toEqual(["='Q1 26'!B3", before + 1]);
    const n = await picked();
    store(n).transact([{ op: 'renameSheet', sheet: 'Other', name: 'Q1 26' }]);
    enter(n);
    expect([place(n), draft(n), revision(n)]).toEqual([[0, 0], '=Other!B2', 1]);
  });

  test('the first sheet goes: the edit is dropped with its reason, and writes nowhere', async () => {
    const m = await picked();
    expect(store(m).transact([{ op: 'deleteSheet', sheet: 'Costs' }]).ok).toBe(true);
    flushEditor(m.editor);
    const s = m.editor.snapshot();
    expect([s.editing, s.editSheet, s.refusal?.code]).toEqual([false, null, 'edit-dropped']);
    expect([s.sheets[s.activeSheet]?.name, s.revision]).toEqual(['Other', 1]);
  });

  test('another workbook drops the edit', async () => {
    const m = await picked();
    m.editor.close();
    expect(place(m)).toEqual([-1, null]);
    expect([m.editor.snapshot().editing, m.editor.snapshot().editDropped]).toEqual([false, true]);
  });
});

describe('a connected session', () => {
  /** A route that takes each edit, or refuses it as a session that lost its connection. */
  const connect = (m: Mounted, refuses: boolean) => {
    const sent: { sheet: string; ops: unknown }[] = [];
    const route: EditRoute = {
      workbookClosed: () => {},
      edit: (target: EditTarget, ops) => {
        if (refuses) return { ok: false, refusal: { code: 'not-editable', detail: 'offline' } };
        sent.push({ sheet: target.entry.name, ops });
        return { ok: true };
      },
      step: () => null,
      savesInHost: () => false,
      waiting: () => false,
      useStoredValues: () => true,
      results: () => null,
    };
    editingOf(m.editor)!.route = route;
    return sent;
  };

  test('sends one edit of the first sheet, at the commit', async () => {
    const m = await open('bar', '=', { sheets });
    const sent = connect(m, false);
    pressTab(m, 1);
    click(m, 'B2');
    expect(sent).toEqual([]);
    enter(m);
    expect(sent).toEqual([
      {
        sheet: 'Costs',
        ops: [
          {
            op: 'setCellValue',
            sheet: 'Costs',
            ref: 'D1',
            value: { type: 'formula', text: 'Other!B2' },
          },
        ],
      },
    ]);
  });

  test('a refused edit keeps the draft open on the first sheet', async () => {
    const m = await open('bar', '=', { sheets });
    connect(m, true);
    pressTab(m, 1);
    click(m, 'B2');
    enter(m);
    expect([place(m), draft(m), revision(m)]).toEqual([[0, 0], '=Other!B2', 0]);
    expect(m.editor.snapshot().refusal?.code).toBe('not-editable');
  });
});
