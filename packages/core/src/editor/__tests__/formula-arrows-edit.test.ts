// The arrow keys in a formula that the user corrects (`formula-arrows.ts`), in a happy-dom window:
// after a refused commit, after an operator that the user adds to a stored formula, over a selected
// reference, and with Control or Command. The keys never leave the caret at the start of the text by
// surprise, where the next character would turn the formula into a text.
//
// A stored formula is `x:f` (`CT_CellFormula`, ECMA-376 Part 1, 18.3.1.40), and changes only at a
// commit. The standard does not say how an editor takes a reference from the keyboard, so these
// tests hold the rules.

import { afterEach, describe, expect, test } from 'bun:test';
import { c, row, type FixtureSheet } from '../../../../../scripts/fixtures/builder.ts';
import { runToolbarCommand } from '../index.ts';
import { flushEditor } from './flush-editor.ts';
import {
  active,
  caret,
  click,
  content,
  destroyEditors,
  draft,
  insert,
  key,
  mount,
  open,
  outlines,
  revision,
  type,
  win,
} from './formula-draft-mount.ts';

afterEach(destroyEditors);

const WHERE = ['cell', 'bar'] as const;
type Where = (typeof WHERE)[number];

const GROSS = '=D14*E14+F14*E14*$D$3';
const NET = '=ROUND(G14*$F$3,2)';
const formula = (ref: string, text: string) => `<c r="${ref}"><f>${text.slice(1)}</f><v>1</v></c>`;

/** Rows 11 to 18 have numbers in D, E, and F. G14 and H14 have formulas over them. */
const PAY: FixtureSheet = {
  name: 'Pay',
  headings: true,
  rows: [
    row(3, [c('D3', 1.5), c('F3', 0.7)]),
    ...Array.from({ length: 8 }, (_, i) => {
      const n = i + 11;
      const own = n === 14 ? [formula('G14', GROSS), formula('H14', NET)] : [];
      return row(n, [c(`D${n}`, 20), c(`E${n}`, n), c(`F${n}`, 1), ...own]);
    }),
  ].join(''),
};

/** Open the stored formula of `ref`: F2 in the cell, or the keyboard at the end of the bar. */
async function stored(where: Where, ref: string, typing = true) {
  const m = await mount({ sheets: [PAY], typing });
  m.editor.selectReference(ref);
  flushEditor(m.editor);
  const field = where === 'cell' ? m.input : m.bar;
  if (where === 'cell') m.editor.beginEdit(undefined, 'edit');
  else {
    m.bar.focus();
    m.bar.setSelectionRange(m.bar.value.length, m.bar.value.length);
  }
  return { ...m, field };
}
type Edited = Awaited<ReturnType<typeof stored>>;

const taken = (m: Edited, k: string, init: KeyboardEventInit = {}): boolean =>
  key(m.field, k, init).defaultPrevented;
const commit = (m: Edited, where: Where) =>
  where === 'cell' ? key(m.field, 'Enter') : m.editor.commitEdit('down');

/** Select `text` in the field, as a double-click on it does. */
function select(m: Edited, text: string): void {
  const at = m.field.value.indexOf(text);
  m.field.setSelectionRange(at, at + text.length);
  m.field.dispatchEvent(new (win(m.field).Event)('select'));
}

/** Delete the characters from `start` to `end`, as the Backspace key does. */
function erase(m: Edited, start: number, end: number): void {
  m.field.setSelectionRange(start, end);
  insert(m.field, '');
  m.field.dispatchEvent(
    new (win(m.field).InputEvent)('input', {
      bubbles: true,
      inputType: 'deleteContentBackward',
    })
  );
}

for (const where of WHERE)
  describe(`a formula that the user corrects in the ${where}`, () => {
    for (const typing of [true, false])
      test(`the pick goes on after a refused commit, ${typing ? 'with' : 'without'} the insert command`, async () => {
        const m = await open(where, '=SUM(', { typing });
        const before = revision(m);
        key(m.field, 'ArrowLeft');
        for (const [k, init, text] of [
          ['ArrowDown', {}, '=SUM(C2'],
          ['ArrowUp', { shiftKey: true }, '=SUM(C1:C2'],
          ['ArrowDown', { shiftKey: true }, '=SUM(C2'],
        ] as const) {
          commit(m, where);
          expect(m.editor.snapshot().refusal).not.toBeNull();
          expect(taken(m, k, init)).toBe(true);
          expect([draft(m), caret(m.field)]).toEqual([text, [text.length, text.length]]);
          expect([m.editor.snapshot().refusal, outlines(m)]).toEqual([null, 1]);
        }
        expect(revision(m)).toBe(before);
        type(m.field, ')');
        commit(m, where);
        expect(content(m, 'D1')).toBe('=SUM(C2)');
      });

    test('after a refused commit, F4 pins the pick, and one undo removes the run', async () => {
      const m = await open(where, '=SUM(');
      key(m.field, 'ArrowLeft');
      commit(m, where);
      key(m.field, 'ArrowDown');
      runToolbarCommand(m.editor, 'history.undo');
      expect(draft(m)).toBe('=SUM(');
      runToolbarCommand(m.editor, 'history.redo');
      commit(m, where);
      key(m.field, 'F4');
      key(m.field, 'ArrowDown');
      expect(draft(m)).toBe('=SUM($C$3');
    });

    test('after a refused commit, a moved caret still ends the pick', async () => {
      const m = await open(where, '=SUM(');
      key(m.field, 'ArrowLeft');
      commit(m, where);
      m.field.setSelectionRange(2, 2);
      m.field.dispatchEvent(new (win(m.field).Event)('select'));
      key(m.field, 'ArrowUp', { shiftKey: true });
      expect(draft(m)).toBe('=SUM(C1');
    });

    test('an operator at the end of a stored formula takes a pick', async () => {
      const m = await stored(where, 'G14');
      expect(taken(m, 'ArrowUp')).toBe(false);
      type(m.field, '+');
      expect(taken(m, 'ArrowUp')).toBe(true);
      expect(draft(m)).toBe(`${GROSS}+G13`);
      expect(taken(m, 'ArrowLeft')).toBe(true);
      type(m.field, '*5');
      // Past the pick, the keys move the caret again.
      expect(taken(m, 'ArrowLeft')).toBe(false);
      commit(m, where);
      expect(content(m, 'G14')).toBe(`${GROSS}+F13*5`);
      expect(m.editor.undo().ok).toBe(true);
      expect(content(m, 'G14')).toBe(GROSS);
    });

    test('an undo to the typed operator takes a pick again', async () => {
      const m = await stored(where, 'G14');
      type(m.field, '+');
      key(m.field, 'ArrowUp');
      runToolbarCommand(m.editor, 'history.undo');
      expect(draft(m)).toBe(`${GROSS}+`);
      expect(taken(m, 'ArrowLeft')).toBe(true);
      expect(draft(m)).toBe(`${GROSS}+F14`);
    });

    test('an operator inside a stored formula, and a completed function, take a pick', async () => {
      const m = await stored(where, 'H14');
      m.field.setSelectionRange(10, 10);
      type(m.field, '+');
      key(m.field, 'ArrowUp');
      expect(draft(m)).toBe('=ROUND(G14+H13*$F$3,2)');
      type(m.field, '-SU');
      key(m.field, 'Tab');
      key(m.field, 'ArrowDown');
      expect(draft(m)).toBe('=ROUND(G14+H13-SUM(H15*$F$3,2)');
    });

    test('a place that a deletion or a paste left keeps the caret', async () => {
      const m = await stored(where, 'G14');
      erase(m, 5, 8);
      expect(draft(m)).toBe('=D14*+F14*E14*$D$3');
      expect(taken(m, 'ArrowRight')).toBe(false);
      m.field.setSelectionRange(m.field.value.length, m.field.value.length);
      type(m.field, '+', 'insertFromPaste');
      expect(taken(m, 'ArrowLeft')).toBe(false);
      expect(draft(m)).toBe('=D14*+F14*E14*$D$3+');
    });

    test('the caret keeps its keys away from the typed operator', async () => {
      const m = await stored(where, 'G14');
      type(m.field, '+');
      m.field.setSelectionRange(5, 5);
      for (const k of ['ArrowLeft', 'ArrowUp']) expect(taken(m, k)).toBe(false);
      expect(draft(m)).toBe(`${GROSS}+`);
    });

    test('F2 after the operator keeps the pick, and F2 again gives the caret', async () => {
      const m = await stored(where, 'G14');
      type(m.field, '+');
      key(m.field, 'F2');
      expect(taken(m, 'ArrowUp')).toBe(true);
      key(m.field, 'F2');
      expect(taken(m, 'ArrowUp')).toBe(false);
      expect(taken(m, 'ArrowUp', { ctrlKey: true })).toBe(false);
      expect(draft(m)).toBe(`${GROSS}+G13`);
      // The next operator takes a pick again.
      type(m.field, '-');
      expect(taken(m, 'ArrowDown')).toBe(true);
      expect(draft(m)).toBe(`${GROSS}+G13-G15`);
    });

    test('a composed operator takes a pick only after the composition', async () => {
      const m = await stored(where, 'G14');
      type(m.field, '+', 'insertCompositionText');
      expect(taken(m, 'ArrowUp', { isComposing: true })).toBe(false);
      expect(draft(m)).toBe(`${GROSS}+`);
      expect(taken(m, 'ArrowUp')).toBe(true);
      expect(draft(m)).toBe(`${GROSS}+G13`);
    });

    test('Down and Up move the selected occurrence and come back to it', async () => {
      const m = await stored(where, 'G14');
      const at = GROSS.lastIndexOf('E14');
      m.field.setSelectionRange(at, at + 3);
      m.field.dispatchEvent(new (win(m.field).Event)('select'));
      key(m.field, 'F2');
      expect(taken(m, 'ArrowDown')).toBe(true);
      expect(draft(m)).toBe('=D14*E14+F14*E15*$D$3');
      expect(taken(m, 'ArrowUp')).toBe(true);
      expect(m.field.value).toBe(GROSS);
      expect(m.editor.snapshot().formulaHistory).toBeUndefined();
      commit(m, where);
      expect(content(m, 'G14')).toBe(GROSS);
    });

    test('F2 and an arrow key replace the selected reference', async () => {
      const m = await stored(where, 'H14');
      const [before, at] = [revision(m), active(m)];
      erase(m, NET.length - 2, NET.length - 1);
      type(m.field, '1');
      select(m, 'G14');
      key(m.field, 'F2');
      expect(taken(m, 'ArrowUp')).toBe(true);
      expect(draft(m)).toBe('=ROUND(G13*$F$3,1)');
      expect([active(m), revision(m), m.editor.snapshot().editing]).toEqual([at, before, true]);
      expect(taken(m, 'ArrowLeft')).toBe(true);
      expect(draft(m)).toBe('=ROUND(F13*$F$3,1)');
      runToolbarCommand(m.editor, 'history.undo');
      expect(draft(m)).toBe('=ROUND(G14*$F$3,1)');
      expect(caret(m.field)).toEqual([7, 10]);
      expect(taken(m, 'ArrowDown')).toBe(true);
      commit(m, where);
      expect(content(m, 'H14')).toBe('=ROUND(G15*$F$3,1)');
    });

    test('a selected reference keeps its markers, and a selected range end moves alone', async () => {
      const m = await stored(where, 'H14');
      select(m, '$F$3');
      key(m.field, 'F2');
      key(m.field, 'ArrowUp');
      expect(draft(m)).toBe('=ROUND(G14*$F$2,2)');
      const range = await open(where, '=SUM(B1:B4)');
      select(range, 'B4');
      if (where === 'bar') key(range.field, 'F2');
      key(range.field, 'ArrowDown');
      expect(draft(range)).toBe('=SUM(B1:B5)');
    });

    test('the first arrow leaves the pick on the selected row, across hidden lines', async () => {
      const sheet = {
        ...PAY,
        cols: '<cols><col min="6" max="7" width="9" hidden="1" customWidth="1"/></cols>',
      };
      const m = await open(where, '=SUM(E6)', { sheets: [sheet] });
      select(m, 'E6');
      key(m.field, 'F2');
      expect(taken(m, 'ArrowRight')).toBe(true);
      expect(draft(m)).toBe('=SUM(H6)');
    });

    test('without F2, selected text of a stored formula keeps the caret keys', async () => {
      const m = await stored(where, 'H14');
      select(m, 'G14');
      for (const init of [{}, { shiftKey: true }, { ctrlKey: true }])
        expect(taken(m, 'ArrowUp', init)).toBe(false);
      // F2 twice: the user wants the caret.
      key(m.field, 'F2');
      key(m.field, 'F2');
      expect(taken(m, 'ArrowUp')).toBe(false);
      expect(m.field.value).toBe(NET);
    });

    /** G14 with F14 selected, after moving the pick to F15 and back. */
    async function unchanged(typing = true): Promise<Edited> {
      const m = await stored(where, 'G14', typing);
      select(m, 'F14');
      key(m.field, 'F2');
      expect(taken(m, 'ArrowDown')).toBe(true);
      expect(draft(m)).toBe(GROSS.replace('F14', 'F15'));
      expect(taken(m, 'ArrowUp')).toBe(true);
      return m;
    }
    /** The text with `ref` in the place of F14, and the caret after it. */
    const after = (ref: string) => [GROSS.replace('F14', ref), 9 + ref.length, 9 + ref.length];
    const shown = (m: Edited) => [m.field.value, ...caret(m.field)];

    for (const typing of [true, false])
      test(`a pick of the same cell moves on with the next key, ${typing ? 'with' : 'without'} the insert command`, async () => {
        const m = await unchanged(typing);
        const { revision: before, canUndo } = m.editor.snapshot();
        // The edit is open. A return to the starting point leaves no undo step.
        const { formulaHistory, editing } = m.editor.snapshot();
        expect([shown(m), formulaHistory, editing]).toEqual([after('F14'), undefined, true]);
        for (const ref of ['E14', 'D14', 'C14']) {
          expect(taken(m, 'ArrowLeft')).toBe(true);
          expect([shown(m), draft(m)]).toEqual([after(ref), after(ref)[0] as string]);
        }
        const now = m.editor.snapshot();
        expect([now.revision, now.canUndo, active(m)]).toEqual([
          before,
          canUndo,
          { row: 13, col: 6 },
        ]);
        // The run is one step, back to the selected reference.
        runToolbarCommand(m.editor, 'history.undo');
        expect(shown(m)).toEqual([GROSS, 9, 12]);
        expect(m.editor.snapshot().formulaHistory).toEqual({ canUndo: false, canRedo: true });
        runToolbarCommand(m.editor, 'history.redo');
        expect(shown(m)).toEqual(after('C14'));
        commit(m, where);
        expect(content(m, 'G14')).toBe(after('C14')[0] as string);
        expect(m.editor.undo().ok).toBe(true);
        expect([content(m, 'G14'), m.editor.snapshot().canUndo]).toEqual([GROSS, false]);
      });

    test('Shift extends a pick of the same cell, and F4 pins it', async () => {
      const m = await unchanged();
      expect(taken(m, 'ArrowLeft', { shiftKey: true })).toBe(true);
      expect(shown(m)).toEqual(after('E14:F14'));
      expect(taken(m, 'ArrowUp', { shiftKey: true })).toBe(true);
      expect(shown(m)).toEqual(after('E13:F14'));
      runToolbarCommand(m.editor, 'history.undo');
      expect(shown(m)).toEqual([GROSS, 9, 12]);
      const pinned = await unchanged();
      expect(taken(pinned, 'F4')).toBe(true);
      expect(shown(pinned)).toEqual(after('$F$14'));
      expect(taken(pinned, 'ArrowLeft')).toBe(true);
      expect(shown(pinned)).toEqual(after('$E$14'));
      const jumped = await unchanged();
      expect(taken(jumped, 'ArrowUp', { ctrlKey: true })).toBe(true);
      expect(shown(jumped)).toEqual(after('F11'));
    });

    test('a pick that comes back to the same cell is no step', async () => {
      const m = await unchanged();
      key(m.field, 'ArrowLeft');
      key(m.field, 'ArrowRight');
      expect([shown(m), m.editor.snapshot().formulaHistory]).toEqual([after('F14'), undefined]);
      key(m.field, 'ArrowDown');
      expect(shown(m)).toEqual(after('F15'));
      runToolbarCommand(m.editor, 'history.undo');
      expect(shown(m)).toEqual([GROSS, 9, 12]);
    });

    test('a pick of the same cell changes nothing at a commit, and ends at F2 or a moved caret', async () => {
      const m = await unchanged();
      const before = revision(m);
      key(m.field, 'F2');
      expect(taken(m, 'ArrowLeft')).toBe(false);
      expect(m.field.value).toBe(GROSS);
      const moved = await unchanged();
      moved.field.setSelectionRange(2, 2);
      moved.field.dispatchEvent(new (win(moved.field).Event)('select'));
      expect(taken(moved, 'ArrowLeft', { shiftKey: true })).toBe(false);
      expect(moved.field.value).toBe(GROSS);
      if (where === 'cell') key(m.field, 'Enter');
      else m.editor.commitEdit('down');
      expect([revision(m), m.editor.snapshot().canUndo]).toEqual([before, false]);
    });

    test('a cancel after a pick of the same cell leaves no pick', async () => {
      for (const more of [0, 1]) {
        const m = await unchanged();
        const before = revision(m);
        for (let i = 0; i < more; i += 1) key(m.field, 'ArrowLeft');
        if (where === 'cell') key(m.field, 'Escape');
        else {
          // As the adapters do for Escape: with no open edit, the grid takes the keyboard.
          if (m.editor.snapshot().editing) m.editor.cancelEdit();
          else m.editor.focus();
          m.bar.focus();
          m.bar.setSelectionRange(12, 12);
          expect(taken(m, 'ArrowLeft')).toBe(false);
        }
        const { editing, canUndo } = m.editor.snapshot();
        expect([editing, canUndo, revision(m)]).toEqual([false, false, before]);
        expect(content(m, 'G14')).toBe(GROSS);
      }
    });

    test('typing and a press go on after a pick of the same cell', async () => {
      const m = await unchanged();
      type(m.field, '+1');
      expect(draft(m)).toBe('=D14*E14+F14+1*E14*$D$3');
      const pressed = await unchanged();
      click(pressed, 'E12');
      expect(shown(pressed)).toEqual(after('E12'));
      expect(active(pressed)).toEqual({ row: 13, col: 6 });
      runToolbarCommand(pressed.editor, 'history.undo');
      expect(shown(pressed)).toEqual(after('F14'));
      click(pressed, 'D13', { shiftKey: true });
      expect(shown(pressed)).toEqual(after('D13:F14'));
    });

    test('F2 on a selected reference of a typed formula picks too', async () => {
      const m = await open(where, '=SUM(B1)');
      select(m, 'B1');
      key(m.field, 'F2');
      expect(taken(m, 'ArrowDown')).toBe(true);
      expect(draft(m)).toBe('=SUM(B2)');
    });

    test('Control or Command goes to the edge of the data while a pick is live', async () => {
      for (const mod of [{ ctrlKey: true }, { metaKey: true }]) {
        const m = await open(where, '=SUM(', { sheets: [PAY] });
        click(m, 'D13');
        expect(taken(m, 'ArrowUp', { ...mod, shiftKey: true })).toBe(true);
        expect([draft(m), caret(m.field)]).toEqual(['=SUM(D11:D13', [12, 12]]);
        type(m.field, ',');
        expect(draft(m)).toBe('=SUM(D11:D13,');
        // With no live pick, the key moves the caret.
        expect(taken(m, 'ArrowUp', mod)).toBe(false);
        click(m, 'E12');
        expect(taken(m, 'ArrowDown', mod)).toBe(true);
        expect(draft(m)).toBe('=SUM(D11:D13,E18');
        runToolbarCommand(m.editor, 'history.undo');
        expect(draft(m)).toBe('=SUM(D11:D13,E12');
        if (where === 'cell') key(m.field, 'Escape');
        else m.editor.cancelEdit();
        expect(m.editor.snapshot().editing).toBe(false);
      }
    });

    test('Control goes on after a refused commit, and keeps the draft at the edge', async () => {
      const m = await open(where, '=SUM(');
      key(m.field, 'ArrowLeft');
      commit(m, where);
      expect(taken(m, 'ArrowDown', { ctrlKey: true, shiftKey: true })).toBe(true);
      expect(draft(m)).toBe('=SUM(C1:C6');
      expect(taken(m, 'ArrowDown', { ctrlKey: true })).toBe(true);
      expect(draft(m)).toBe('=SUM(C6');
      for (let i = 0; i < 2; i += 1) expect(taken(m, 'ArrowUp', { ctrlKey: true })).toBe(true);
      expect(draft(m)).toBe('=SUM(C1');
    });
  });

test('in the bar, F2 and an arrow key over an unchanged reference open the edit', async () => {
  const m = await stored('bar', 'H14');
  select(m, '2');
  expect(taken(m, 'F2')).toBe(false);
  select(m, 'G14');
  expect(taken(m, 'F2')).toBe(true);
  expect(m.editor.snapshot().editing).toBe(false);
  expect(taken(m, 'ArrowUp')).toBe(true);
  expect(draft(m)).toBe('=ROUND(G13*$F$3,2)');
  runToolbarCommand(m.editor, 'history.undo');
  expect([m.bar.value, ...caret(m.bar)]).toEqual([NET, 7, 10]);
  m.editor.cancelEdit();
  // The choice of F2 ends with the edit.
  select(m, 'G14');
  expect(taken(m, 'ArrowUp')).toBe(false);
  expect(content(m, 'H14')).toBe(NET);
});

test('in the bar, a pick of the same cell belongs to its cell and its edit', async () => {
  const same = {
    ...PAY,
    rows: row(3, [c('F3', 1), formula('G3', '=F3*2'), formula('H3', '=F3*2')]),
  };
  const m = await mount({ sheets: [same] });
  const pick = () => {
    m.bar.focus();
    m.bar.setSelectionRange(1, 3);
    key(m.bar, 'F2');
    expect(key(m.bar, 'ArrowDown').defaultPrevented).toBe(true);
    expect(m.bar.value).toBe('=F4*2');
    return key(m.bar, 'ArrowUp').defaultPrevented;
  };
  m.editor.selectReference('G3');
  expect([pick(), m.bar.value, ...caret(m.bar)]).toEqual([true, '=F3*2', 3, 3]);
  expect(m.editor.commitEdit().ok).toBe(true);
  // The cell beside it has the same text, so the field keeps the caret.
  m.editor.select({ row: 2, col: 7 });
  m.bar.focus();
  m.bar.setSelectionRange(3, 3);
  key(m.bar, 'ArrowLeft', { shiftKey: true });
  expect([m.bar.value, m.editor.snapshot().editing]).toEqual(['=F3*2', false]);
  // An edit that a cancel ended leaves no pick at the same caret.
  m.editor.selectReference('G3');
  expect(pick()).toBe(true);
  key(m.bar, 'ArrowUp');
  key(m.bar, 'ArrowDown');
  expect([m.bar.value, m.editor.snapshot().editing]).toEqual(['=F3*2', true]);
  m.editor.cancelEdit();
  m.bar.focus();
  m.bar.setSelectionRange(3, 3);
  key(m.bar, 'ArrowLeft', { shiftKey: true });
  expect([m.bar.value, m.editor.snapshot().editing]).toEqual(['=F3*2', false]);
});

test('in the bar, a pick of the same cell in a cell that opens no edit changes nothing', async () => {
  const locked = { ...PAY, beforeMerges: '<sheetProtection sheet="1"/>' };
  const m = await mount({ sheets: [locked] });
  m.editor.selectReference('G14');
  m.bar.focus();
  m.bar.setSelectionRange(9, 12);
  for (const k of ['F2', 'ArrowLeft', 'ArrowLeft']) key(m.bar, k);
  const { editing, refusal } = m.editor.snapshot();
  expect([m.bar.value, editing, refusal?.code]).toEqual([GROSS, false, 'locked']);
});

test('a refused commit of a pick asks for its reason again at a sheet tab', async () => {
  const m = await open('cell', '=SUM(');
  key(m.field, 'ArrowLeft');
  key(m.field, 'Enter');
  const { refusal } = m.editor.snapshot();
  m.editor.setActiveSheet(1);
  expect(m.editor.snapshot().refusal?.code).toBe(refusal!.code);
  expect([draft(m), m.editor.snapshot().activeSheet]).toEqual(['=SUM(C1', 0]);
});
