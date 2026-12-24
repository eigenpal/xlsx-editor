// A press on the grid with the platform modifier while a formula is open (`formula-press.ts`): it
// keeps the last reference and adds one argument to a function that takes a list of them (ECMA-376
// Part 1, 18.17.2.4). Every other press with a modifier key writes nothing and says so. No press
// drops a reference that the user did not ask to replace. The standard does not say how an editor
// takes a reference from the pointer: these tests hold the rules, for both fields.

import { afterEach, describe, expect, spyOn, test } from 'bun:test';
import { Window } from 'happy-dom';
import { c, row, type FixtureSheet } from '../../../../../scripts/fixtures/builder.ts';
import { editingOf } from '../cell-editing.ts';
import { nextArgument } from '../formula-point.ts';
import { listArgumentAt, MAX_ARGUMENTS } from '../formula-suggest.ts';
import { MAX_FORMULA_LENGTH } from '../../store/index.ts';
import { runToolbarCommand } from '../index.ts';
import { flushEditor } from './flush-editor.ts';
import {
  active,
  at,
  caret,
  click,
  clickHeading,
  content,
  D1,
  destroyEditors,
  draft,
  drag,
  hover,
  hovers,
  key,
  type Mounted,
  mount,
  open,
  type Options,
  pointer,
  press,
  release,
  revision,
  SHEET,
  type,
  win,
} from './formula-draft-mount.ts';

afterEach(destroyEditors);

const CTRL = { ctrlKey: true } as const;
const NAMES = '<definedName name="Revenue">Costs!$B$1:$B$3</definedName>';
const said = (m: Mounted) => m.editor.snapshot().refusal?.code ?? null;
const commandKeyDocument = () => {
  const win = new Window();
  Object.defineProperty(win.navigator, 'platform', { value: 'MacIntel' });
  return win.document as unknown as Document;
};

for (const where of ['cell', 'bar'] as const) {
  for (const typing of [true, false])
    describe(`the ${where}, ${typing ? 'with' : 'without'} the insert command`, () => {
      test('each press adds one argument and keeps the earlier ones', async () => {
        const m = await open(where, '=SUM(', { typing });
        const before = revision(m);
        click(m, 'B2');
        click(m, 'B5', CTRL);
        click(m, 'C6', CTRL);
        expect([draft(m), m.field.value]).toEqual(['=SUM(B2,B5,C6', '=SUM(B2,B5,C6']);
        expect([caret(m.field), active(m), revision(m)]).toEqual([[13, 13], D1, before]);
        expect(m.doc.activeElement).toBe(m.field);
        type(m.field, ')');
        expect(m.editor.commitEdit().ok).toBe(true);
        expect(content(m, 'D1')).toBe('=SUM(B2,B5,C6)');
        expect(revision(m)).toBe(before + 1);
      });

      test('a drag changes the added argument only, and Undo takes one step', async () => {
        const m = await open(where, '=SUM(', { typing });
        click(m, 'B2');
        press(m, 'B4', CTRL);
        drag(m, 'C5', CTRL);
        // The user can let the key go before the button.
        drag(m, 'C6');
        release(m, 'C6');
        expect(draft(m)).toBe('=SUM(B2,B4:C6');
        const undo = () => key(m.field, 'z', CTRL);
        undo();
        expect([draft(m), caret(m.field)]).toEqual(['=SUM(B2', [7, 7]]);
        expect(runToolbarCommand(m.editor, 'history.redo').ok).toBe(true);
        expect(draft(m)).toBe('=SUM(B2,B4:C6');
        undo();
        undo();
        expect(draft(m)).toBe('=SUM(');
      });

      test('Escape in the drag restores the text, the caret and the last reference', async () => {
        const m = await open(where, '=SUM(', { typing });
        click(m, 'B2');
        press(m, 'B4', CTRL);
        drag(m, 'C6', CTRL);
        key(m.field, 'Escape');
        release(m, 'C6', CTRL);
        expect([draft(m), caret(m.field)]).toEqual(['=SUM(B2', [7, 7]]);
        click(m, 'C3');
        expect(draft(m)).toBe('=SUM(C3');
      });

      test('the text after the reference stays, also from a selected reference', async () => {
        const m = await open(where, '=SUM($B$1:$B$2 ,C1)*2', { typing });
        m.field.setSelectionRange(5, 14);
        press(m, 'B4', CTRL);
        expect(draft(m)).toBe('=SUM($B$1:$B$2,B4 ,C1)*2');
        key(m.field, 'Escape');
        expect([draft(m), caret(m.field)]).toEqual(['=SUM($B$1:$B$2 ,C1)*2', [5, 14]]);
      });
    });

  describe(`the ${where}`, () => {
    // `|` is the caret, and two of them are a selection.
    const openAt = async (marked: string) => {
      const [from, to] = [marked.indexOf('|'), marked.lastIndexOf('|')];
      const m = await open(where, marked.replaceAll('|', ''), { definedNames: NAMES });
      m.field.setSelectionRange(from, to > from ? to - 1 : from);
      m.field.dispatchEvent(new (win(m.field).Event)('select'));
      return m;
    };

    test('a plain press after an added one replaces only that one, and Shift extends it', async () => {
      const m = await open(where, '=SUM(');
      click(m, 'B2');
      click(m, 'B4', CTRL);
      click(m, 'C5');
      expect(draft(m)).toBe('=SUM(B2,C5');
      click(m, 'C6', { shiftKey: true });
      expect(draft(m)).toBe('=SUM(B2,C5:C6');
    });

    test('a double-click with the modifier adds the cell once', async () => {
      const m = await open(where, '=SUM(');
      click(m, 'B2');
      click(m, 'B4', CTRL);
      click(m, 'B4', CTRL);
      expect(draft(m)).toBe('=SUM(B2,B4');
      press(m, 'B4', CTRL);
      drag(m, 'B6', CTRL);
      release(m, 'B6', CTRL);
      expect(draft(m)).toBe('=SUM(B2,B4:B6');
    });

    test('a typed reference, one of another sheet, and an empty place keep all text', async () => {
      for (const [text, next] of [
        ['=SUM(B2', '=SUM(B2,C6'],
        ['=SUM(Other!A1', '=SUM(Other!A1,C6'],
        ['=SUM(', '=SUM(C6'],
        ['=B1+', '=B1+C6'],
        ['=SUBTOTAL(9,B2', '=SUBTOTAL(9,B2,C6'],
        ['=IF(SUM(B1+B2', '=IF(SUM(B1+B2,C6'],
      ] as const) {
        const m = await open(where, text);
        click(m, 'C6', CTRL);
        expect([draft(m), said(m), active(m)]).toEqual([next, null, D1]);
      }
    });

    test('a comma separates the arguments also where a comma is the decimal separator', async () => {
      const m = await open(where, '');
      m.editor.cancelEdit();
      m.editor.setNumberLocale({ decimal: ',', group: '.' });
      m.editor.beginEdit('', 'enter');
      m.field.focus();
      type(m.field, '=SUM(');
      click(m, 'B2');
      click(m, 'B5', CTRL);
      expect(draft(m)).toBe('=SUM(B2,B5');
    });

    for (const text of ['=', '=1+', '=ROUND(', '=SUM((', '=VLOOKUP(', '=NOSUCH(', '=SUBTOTAL('])
      test(`a press that cannot add after ${text} keeps the pick and says why`, async () => {
        const m = await open(where, text);
        click(m, 'B2');
        const before = [`${text}B2`, revision(m), caret(m.field)];
        click(m, 'B5', CTRL);
        expect([draft(m), revision(m), caret(m.field)]).toEqual(before);
        expect([said(m), active(m)]).toEqual(['formula-reference', D1]);
        expect(m.doc.activeElement).toBe(m.field);
        // The pick stays live, and the next one clears the message.
        click(m, 'C3');
        expect([draft(m), said(m)]).toEqual([`${text}C3`, null]);
      });

    test('Alt and mixed modifiers never replace a pick', async () => {
      const m = await open(where, '=SUM(');
      click(m, 'B2');
      for (const init of [
        { altKey: true },
        { metaKey: true },
        { ctrlKey: true, altKey: true },
        { ctrlKey: true, metaKey: true },
        { ctrlKey: true, shiftKey: true },
        { altKey: true, shiftKey: true },
        { altKey: true, pointerType: 'touch' },
      ]) {
        click(m, 'B5', init);
        drag(m, 'C6', init);
        expect([draft(m), said(m), caret(m.field)]).toEqual([
          '=SUM(B2',
          'formula-reference',
          [7, 7],
        ]);
        expect([active(m), m.doc.activeElement === m.field]).toEqual([D1, true]);
      }
      // No refused press is an undo step.
      key(m.field, 'z', CTRL);
      expect(draft(m)).toBe('=SUM(');
    });

    test('a touch with the modifier adds with a tap', async () => {
      const m = await open(where, '=SUM(');
      click(m, 'B2');
      press(m, 'B5', { ...CTRL, pointerType: 'touch' });
      expect(draft(m)).toBe('=SUM(B2');
      release(m, 'B5', { ...CTRL, pointerType: 'touch' });
      expect(draft(m)).toBe('=SUM(B2,B5');
    });

    test('Command adds a cell where Control opens the context menu', async () => {
      const m = await open(where, '=SUM(', { doc: commandKeyDocument() });
      click(m, 'B2');
      click(m, 'B5', { metaKey: true });
      expect(draft(m)).toBe('=SUM(B2,B5');
      click(m, 'C6', { ctrlKey: true, metaKey: true });
      expect([draft(m), said(m)]).toEqual(['=SUM(B2,B5', 'formula-reference']);
      // The context-menu gesture belongs to the grid: it asks for a commit, as a secondary press.
      click(m, 'C6', CTRL);
      expect([draft(m), said(m), active(m)]).toEqual(['=SUM(B2,B5', 'unreadable-formula', D1]);
    });

    test('a refused commit keeps its reason and takes no more arguments', async () => {
      const m = await open(where, '=SUM(');
      click(m, 'B2');
      expect(m.editor.commitEdit().ok).toBe(false);
      click(m, 'B5', CTRL);
      expect([draft(m), said(m)]).toEqual(['=SUM(B2', 'unreadable-formula']);
    });

    test('after a refused commit, no press with a modifier key asks for another commit', async () => {
      for (const [text, code] of [
        ['=SUM(B2', 'unreadable-formula'],
        ['=NOSUCH(B2', 'unreadable-formula'],
        ['=SUM(Nope!A1)', 'unknown-formula-reference'],
      ] as const) {
        const m = await open(where, text);
        const end = text.endsWith(')') ? text.length - 1 : text.length;
        m.field.setSelectionRange(end, end);
        expect(m.editor.commitEdit().ok).toBe(false);
        const reason = m.editor.snapshot().refusal;
        const before = [text, revision(m), [end, end], D1];
        const commit = spyOn(editingOf(m.editor)!, 'commitOpenEdit');
        for (const init of [CTRL, { altKey: true }, CTRL]) {
          click(m, 'B5', init);
          clickHeading(m, 'column', 'B5', init);
          expect([draft(m), revision(m), caret(m.field), active(m)]).toEqual(before);
          expect(m.editor.snapshot().refusal).toEqual(reason);
          expect([said(m), m.doc.activeElement === m.field]).toEqual([code, true]);
        }
        expect(commit).not.toHaveBeenCalled();
      }
    });

    test('a refused save gives the reason of the text again, not of the save', async () => {
      const m = await open(where, '=SUM(B2');
      expect(await m.editor.save()).toBeNull();
      expect(m.editor.snapshot().refusal?.command).toBe('save');
      click(m, 'B5', CTRL);
      expect([draft(m), said(m)]).toEqual(['=SUM(B2', 'unreadable-formula']);
      expect(m.editor.snapshot().refusal?.command).toBeUndefined();
    });

    test('a refusal that is not about the formula never lets a press commit it', async () => {
      for (const [init, next, code] of [
        [CTRL, '=SUM(B2,B5)', null],
        [{ altKey: true }, '=SUM(B2)', 'formula-reference'],
      ] as const) {
        const m = await openAt('=SUM(B2|)');
        const before = revision(m);
        expect(m.editor.selectReference('???').ok).toBe(false);
        expect(said(m)).toBe('go-to-reference');
        click(m, 'B5', init);
        expect([draft(m), said(m)]).toEqual([next, code]);
        expect([revision(m), active(m)]).toEqual([before, D1]);
      }
      const m = await openAt('=SUM(B2|)');
      expect(m.editor.selectReference('???').ok).toBe(false);
      clickHeading(m, 'column', 'B5', CTRL);
      expect([draft(m), said(m), active(m)]).toEqual(['=SUM(B2)', 'formula-reference', D1]);
    });

    for (const on of ['column', 'row', 'corner'] as const) {
      test(`a press with a modifier key on the ${on} heading keeps the draft and says why`, async () => {
        for (const marked of [
          '=SUM(|',
          '=SUM(B2|',
          '=SUM(B2|)',
          '=SUM(Revenue|)',
          '=SUM(B2,1|00)',
          '=ROUND(B2|,0)',
          '=|',
          '=B1+|',
        ]) {
          const m = await openAt(marked);
          const before = [marked.replaceAll('|', ''), revision(m), caret(m.field), D1];
          for (const init of [
            CTRL,
            CTRL,
            { altKey: true },
            { shiftKey: true },
            { ctrlKey: true, shiftKey: true },
            { ...CTRL, pointerType: 'touch' },
          ]) {
            clickHeading(m, on, 'B5', init);
            expect([draft(m), revision(m), caret(m.field), active(m)]).toEqual(before);
            expect([said(m), m.doc.activeElement === m.field]).toEqual(['formula-reference', true]);
          }
        }
      });

      test(`a pick stays live after a refused press on the ${on} heading`, async () => {
        const m = await open(where, '=SUM(');
        click(m, 'B2');
        clickHeading(m, on, 'B5', CTRL);
        click(m, 'C3', CTRL);
        expect([draft(m), said(m)]).toEqual(['=SUM(B2,C3', null]);
        clickHeading(m, on, 'B5', CTRL);
        click(m, 'C4');
        expect(draft(m)).toBe('=SUM(B2,C4');
      });

      test(`a press on the ${on} heading commits with no key, or after the formula`, async () => {
        const all = { column: 'B1:B1048576', row: 'A5:XFD5', corner: 'A1:XFD1048576' }[on];
        for (const [marked, init] of [
          ['=SUM(B2|)', {}],
          ['=SUM(B2)|', {}],
        ] as const) {
          const m = await openAt(marked);
          clickHeading(m, on, 'B5', init);
          const { editing, selectionRef } = m.editor.snapshot();
          expect([editing, selectionRef?.split(' ').at(-1)]).toEqual([false, all]);
          expect(content(m, 'D1')).toBe('=SUM(B2)');
        }
      });
    }

    test('a complete formula with no parenthesis commits, and the press selects', async () => {
      const m = await open(where, '=B1+B2');
      click(m, 'C3', CTRL);
      expect(m.editor.snapshot().editing).toBe(false);
      expect(m.editor.snapshot().selectionRef).toBe('D1 C3');
      expect(content(m, 'D1')).toBe('=B1+B2');
    });

    for (const [marked, next] of [
      ['=SUM(Revenue|)', '=SUM(Revenue,B5)'],
      ['=SUM(revenue|', '=SUM(revenue,B5'],
      ['=SUM(B2,100|)', '=SUM(B2,100,B5)'],
      ['=SUM(B2*2|)', '=SUM(B2*2,B5)'],
      ['=SUM(B2*2|,C1)+1', '=SUM(B2*2,B5,C1)+1'],
      ['=SUM((B2+1)*2|)', '=SUM((B2+1)*2,B5)'],
      ['=SUM(ROUND(B2*2,0)|)', '=SUM(ROUND(B2*2,0),B5)'],
      ['=IF(SUM(Revenue|)>1,2,3)', '=IF(SUM(Revenue,B5)>1,2,3)'],
    ] as const)
      test(`a press with the modifier adds an argument in ${marked}`, async () => {
        const m = await openAt(marked);
        const text = marked.replaceAll('|', '');
        const [before, from] = [revision(m), caret(m.field)];
        click(m, 'B5', CTRL);
        expect([draft(m), m.field.value, said(m)]).toEqual([next, next, null]);
        expect([revision(m), active(m)]).toEqual([before, D1]);
        expect(m.doc.activeElement).toBe(m.field);
        // The second press of a double-click adds no second one, and a plain press moves the pick.
        click(m, 'B5', CTRL);
        expect(draft(m)).toBe(next);
        click(m, 'C6');
        expect(draft(m)).toBe(next.replace('B5', 'C6'));
        // One Undo for each pick.
        key(m.field, 'z', CTRL);
        key(m.field, 'z', CTRL);
        expect([draft(m), caret(m.field)]).toEqual([text, from]);
      });

    test('the added argument commits with the formula', async () => {
      const m = await openAt('=SUM(Revenue|)');
      const before = revision(m);
      click(m, 'B5', CTRL);
      expect(m.editor.commitEdit().ok).toBe(true);
      expect([content(m, 'D1'), revision(m)]).toEqual(['=SUM(Revenue,B5)', before + 1]);
    });

    for (const marked of [
      '=SUM(Tax|',
      '=SUM(Tax|)',
      '=SUM(Reve|nue)',
      '=SUM(|Revenue|)',
      '=SUM(B2,1|00)',
      '=SUM(B2,|100)',
      '=SUM(B2*|2)',
      '=SUM(100|*2)',
      '=SUM(B2 |)',
      '=SUM((B2*2|))',
      '=(B2*2|)+1',
      '=ROUND(Revenue|,0)',
      '=SUMIFS(Revenue|)',
      '=SUM("a|b")',
      '=SUM("a,|',
      '=SUM({1,2|})',
    ])
      test(`a press with a modifier key in ${marked} keeps the draft and says why`, async () => {
        const m = await openAt(marked);
        const before = [marked.replaceAll('|', ''), revision(m), caret(m.field)];
        // The second press must not go to the grid after the refused one.
        for (const init of [CTRL, CTRL, { altKey: true }]) {
          click(m, 'B5', init);
          expect([draft(m), revision(m), caret(m.field)]).toEqual(before);
          expect([said(m), active(m)]).toEqual(['formula-reference', D1]);
          expect(m.doc.activeElement).toBe(m.field);
        }
      });

    test('a press with no key after a whole argument commits as before', async () => {
      const m = await openAt('=SUM(B2*2|)');
      click(m, 'B5');
      expect([m.editor.snapshot().editing, active(m)]).toEqual([false, { row: 4, col: 1 }]);
      expect(content(m, 'D1')).toBe('=SUM(B2*2)');
    });

    test('a formula at its longest takes no argument and keeps its text', async () => {
      const start = `=SUM("${'x'.repeat(MAX_FORMULA_LENGTH - 10)}",`;
      const m = await open(where, '');
      m.editor.setEditText(`${start})`);
      m.field.focus();
      m.field.setSelectionRange(start.length, start.length);
      click(m, 'B2');
      expect(draft(m)?.length).toBe(MAX_FORMULA_LENGTH + 1);
      click(m, 'B5', CTRL);
      expect([draft(m) === `${start}B2)`, said(m)]).toEqual([true, 'formula-reference']);
    });
  });
}

test('a merged range gives its first cell once', async () => {
  const m = await open('cell', '=SUM(', { sheets: [{ ...SHEET, merges: ['B2:C3'] }] });
  click(m, 'B1');
  click(m, 'C3', CTRL);
  click(m, 'B2', CTRL);
  expect(draft(m)).toBe('=SUM(B1,B2');
});

test('a selected reference of a stored formula opens the edit with the added argument', async () => {
  const m = await mount();
  m.editor.enterValue('=SUM(B1:B2)*2', D1);
  m.editor.select(D1);
  flushEditor(m.editor);
  m.bar.focus();
  m.bar.setSelectionRange(5, 10);
  click(m, 'C4', CTRL);
  expect([draft(m), m.bar.value]).toEqual(['=SUM(B1:B2,C4)*2', '=SUM(B1:B2,C4)*2']);
});

test('a selected reference of a stored formula keeps no heading press from the grid', async () => {
  const m = await mount();
  m.editor.enterValue('=SUM(B1:B2)', D1);
  m.editor.select(D1);
  flushEditor(m.editor);
  m.bar.focus();
  m.bar.setSelectionRange(5, 10);
  clickHeading(m, 'column', 'C4', CTRL);
  expect([m.editor.snapshot().selectionRef, said(m)]).toEqual(['D1 C1:C1048576', null]);
});

test('selected text of a stored formula keeps no press from the grid', async () => {
  const m = await mount();
  m.editor.enterValue('=SUM(B2*100)', D1);
  m.editor.select(D1);
  flushEditor(m.editor);
  m.bar.focus();
  m.bar.setSelectionRange(5, 11);
  click(m, 'C4', CTRL);
  expect([m.editor.snapshot().selectionRef, said(m)]).toEqual(['D1 C4', null]);
});

describe('the caret in a stored formula of the formula bar', () => {
  // `|` is the caret in the bar, over D1, and no edit is open.
  const storedAt = async (marked: string, options: Options = {}) => {
    const text = marked.replaceAll('|', '');
    const m = await mount({ definedNames: NAMES, ...options });
    // A locked cell comes from the file.
    if (!options.sheets) expect(m.editor.enterValue(text, D1).ok).toBe(true);
    m.editor.select(D1);
    flushEditor(m.editor);
    m.bar.focus();
    m.bar.setSelectionRange(marked.indexOf('|'), marked.indexOf('|'));
    m.bar.dispatchEvent(new (win(m.bar).Event)('select'));
    expect([m.bar.value, m.editor.snapshot().editing]).toEqual([text, false]);
    return { ...m, field: m.bar };
  };
  const selected = (m: Mounted) => m.editor.snapshot().selectionRef;
  const editing = (m: Mounted) => m.editor.snapshot().editing;

  for (const typing of [true, false])
    for (const [marked, next] of [
      ['=SUM(Revenue|)', '=SUM(Revenue,B5)'],
      ['=SUM(B2|)', '=SUM(B2,B5)'],
      ['=SUM(B2,100|)', '=SUM(B2,100,B5)'],
      ['=SUM(B2*2|)', '=SUM(B2*2,B5)'],
      ['=SUM(B2*2|,C1)+1', '=SUM(B2*2,B5,C1)+1'],
      ['=IF(SUM(Revenue|)>1,2,3)', '=IF(SUM(Revenue,B5)>1,2,3)'],
    ] as const)
      test(`the modifier adds in ${marked}, ${typing ? 'with' : 'without'} the insert command`, async () => {
        const m = await storedAt(marked, { typing });
        const text = marked.replaceAll('|', '');
        const [before, from] = [revision(m), caret(m.bar)];
        click(m, 'B5', CTRL);
        expect([draft(m), m.bar.value, said(m)]).toEqual([next, next, null]);
        expect([active(m), selected(m), revision(m)]).toEqual([D1, 'D1', before]);
        expect(m.doc.activeElement).toBe(m.bar);
        // The second press of a double-click adds nothing, and one more press adds the next cell.
        click(m, 'B5', CTRL);
        expect(draft(m)).toBe(next);
        click(m, 'C6', CTRL);
        expect(draft(m)).toBe(next.replace('B5', 'B5,C6'));
        key(m.bar, 'z', CTRL);
        key(m.bar, 'z', CTRL);
        expect([draft(m), caret(m.bar), revision(m)]).toEqual([text, from, before]);
        key(m.bar, 'y', CTRL);
        expect(draft(m)).toBe(next);
        expect(m.editor.commitEdit().ok).toBe(true);
        expect([content(m, 'D1'), revision(m)]).toEqual([next, before + 1]);
        expect(m.editor.undo().ok).toBe(true);
        expect(content(m, 'D1')).toBe(text);
      });

  test('a drag adds one range, and Escape restores the text and the caret', async () => {
    const m = await storedAt('=SUM(Revenue|)');
    const before = revision(m);
    press(m, 'B4', CTRL);
    drag(m, 'C6', CTRL);
    expect([draft(m), revision(m)]).toEqual(['=SUM(Revenue,B4:C6)', before]);
    key(m.bar, 'Escape');
    release(m, 'C6', CTRL);
    expect([m.bar.value, caret(m.bar)]).toEqual(['=SUM(Revenue)', [12, 12]]);
    // The edit is open with its first text: a press with no key goes to the grid.
    click(m, 'C3');
    expect([editing(m), selected(m), revision(m)]).toEqual([false, 'C3', before]);
    expect(content(m, 'D1')).toBe('=SUM(Revenue)');
  });

  test('a reference of an earlier edit is not the last pick any more', async () => {
    const m = await storedAt('=SUM(Revenue|)');
    click(m, 'B5', CTRL);
    expect(m.editor.commitEdit().ok).toBe(true);
    flushEditor(m.editor);
    m.bar.focus();
    m.bar.setSelectionRange(15, 15);
    expect([m.bar.value, editing(m)]).toEqual(['=SUM(Revenue,B5)', false]);
    press(m, 'B5', CTRL);
    expect(draft(m)).toBe('=SUM(Revenue,B5,B5)');
    key(m.bar, 'Escape');
    release(m, 'B5', CTRL);
    expect(draft(m)).toBe('=SUM(Revenue,B5)');
    // The user stopped the drag, so this is no second press of a double-click.
    click(m, 'B5', CTRL);
    expect(draft(m)).toBe('=SUM(Revenue,B5,B5)');
  });

  for (const marked of [
    '|=SUM(Revenue)',
    '=B2|',
    '=B2|+1',
    '=ROUND(B2|,0)',
    '=SUM(Reve|nue)',
    '=SUM(B2,1|00)',
    '=SUM(B2*|2)',
    '=SUM(B2,|)',
    '=SUM((B2*2|))',
    '=SUM("a|b")',
    '=SUM(Tax|)',
  ])
    test(`the modifier selects where it cannot add, in ${marked}`, async () => {
      const m = await storedAt(marked);
      const before = revision(m);
      click(m, 'B5', CTRL);
      expect([editing(m), selected(m), said(m)]).toEqual([false, 'D1 B5', null]);
      expect([revision(m), content(m, 'D1')]).toEqual([before, marked.replaceAll('|', '')]);
    });

  test('a formula at its longest takes no argument, and the press selects', async () => {
    // Each text is short: only the whole formula is near the limit.
    const texts = Array.from({ length: 40 }, () => `"${'x'.repeat(200)}"`).join('&');
    const rest = (room: number) => '1'.repeat(MAX_FORMULA_LENGTH - texts.length - 7 - room);
    for (const [room, next] of [
      [1, false],
      [2, true],
    ] as const) {
      const m = await storedAt(`=SUM(${texts}&${rest(room)}|)`);
      click(m, 'B5', CTRL);
      expect([room, editing(m), said(m)]).toEqual([room, next, null]);
      expect(selected(m)).toBe(next ? 'D1' : 'D1 B5');
    }
  });

  test('every other press goes to the grid', async () => {
    for (const [init, ref] of [
      [{}, 'B5'],
      [{ shiftKey: true }, 'B1:D5'],
      [{ altKey: true }, 'B5'],
      [{ ctrlKey: true, metaKey: true }, 'B5'],
    ] as const) {
      const m = await storedAt('=SUM(Revenue|)');
      const before = revision(m);
      hover(m, 'B5');
      expect(hovers(m)).toBe(0);
      click(m, 'B5', init);
      expect([editing(m), selected(m), said(m), revision(m)]).toEqual([false, ref, null, before]);
    }
    for (const [on, ref] of [
      ['column', 'D1 B1:B1048576'],
      ['row', 'D1 A5:XFD5'],
      ['corner', 'A1:XFD1048576'],
    ] as const) {
      const m = await storedAt('=SUM(Revenue|)');
      clickHeading(m, on, 'B5', CTRL);
      expect([editing(m), selected(m), said(m)]).toEqual([false, ref, null]);
    }
  });

  test('a field that is not focused, is read-only, or shows other text starts no edit', async () => {
    for (const change of [
      (m: Mounted) => m.bar.blur(),
      (m: Mounted) => m.editor.focus(),
      (m: Mounted) => {
        m.editor.setMode('view');
        m.bar.readOnly = true;
      },
      // A framework can render the text of a new active cell later.
      (m: Mounted) => {
        m.bar.value = '=SUM(C1)';
        m.bar.setSelectionRange(7, 7);
      },
    ]) {
      const m = await storedAt('=SUM(Revenue|)');
      const before = revision(m);
      change(m);
      click(m, 'B5', CTRL);
      expect([editing(m), selected(m), revision(m)]).toEqual([false, 'D1 B5', before]);
    }
  });

  test('a locked cell stays as it is, and the press selects', async () => {
    const rows = row(1, [c('B1', 1), '<c r="D1"><f>SUM(B1:B2)</f><v>1</v></c>']);
    const beforeMerges = '<sheetProtection sheet="1"/>';
    const sheets = [{ name: 'Costs', headings: true, rows, beforeMerges }];
    const m = await storedAt('=SUM(B1:B2|)', { sheets });
    const before = revision(m);
    click(m, 'B5', CTRL);
    expect([editing(m), selected(m), revision(m)]).toEqual([false, 'D1 B5', before]);
    expect([content(m, 'D1'), said(m)]).toEqual(['=SUM(B1:B2)', null]);
  });

  test('a press under an input method adds nothing and keeps the text', async () => {
    const m = await storedAt('=SUM(Revenue|)');
    m.editor.setEditText('=SUM(Revenue)', { composing: true });
    m.bar.setSelectionRange(12, 12);
    click(m, 'B5', CTRL);
    expect([draft(m), said(m), selected(m)]).toEqual(['=SUM(Revenue)', 'composing', 'D1']);
  });

  test('a context-menu press and a secondary press start no edit', async () => {
    const m = await storedAt('=SUM(Revenue|)', { doc: commandKeyDocument() });
    click(m, 'B5', CTRL);
    expect([editing(m), draft(m)]).toEqual([false, null]);
    m.bar.focus();
    pointer(m, 'pointerdown', 'B5', { button: 2, buttons: 2 });
    expect(editing(m)).toBe(false);
    m.editor.select(D1);
    m.bar.focus();
    m.bar.setSelectionRange(12, 12);
    click(m, 'B5', { metaKey: true });
    expect(draft(m)).toBe('=SUM(Revenue,B5)');
  });

  test('a touch with the modifier adds with a tap, and a pan does nothing', async () => {
    const m = await storedAt('=SUM(Revenue|)');
    const touch = { ...CTRL, pointerType: 'touch' };
    press(m, 'B5', touch);
    drag(m, 'C6', touch);
    release(m, 'C6', touch);
    expect(editing(m)).toBe(false);
    click(m, 'B5', touch);
    expect(draft(m)).toBe('=SUM(Revenue,B5)');
  });
});

test('the modifier key alone does not scroll the picked cells away', async () => {
  const LONG: FixtureSheet = {
    name: 'Costs',
    headings: true,
    rows: Array.from({ length: 80 }, (_, i) => row(i + 1, [c(`B${i + 1}`, i + 1)])).join(''),
  };
  const m = await mount({ sheets: [LONG] });
  m.editor.select({ row: 59, col: 3 });
  flushEditor(m.editor);
  m.editor.beginEdit('', 'enter');
  type(m.input, '=SUM(');
  flushEditor(m.editor);
  m.scroller.scrollTop = 0;
  m.scroller.dispatchEvent(new (win(m.scroller).Event)('scroll'));
  flushEditor(m.editor);
  click(m, 'B2');
  for (const [k, init] of [
    ['Control', CTRL],
    ['Shift', { shiftKey: true }],
  ] as const) {
    key(m.input, k, init);
    flushEditor(m.editor);
    expect([k, m.input.hasAttribute('data-offscreen')]).toEqual([k, true]);
  }
  click(m, 'B5', CTRL);
  expect(draft(m)).toBe('=SUM(B2,B5');
  // A key that acts still shows the cell first.
  key(m.input, 'F4');
  expect(m.input.hasAttribute('data-offscreen')).toBe(false);
});

test('a secondary press writes no reference', async () => {
  const m = await open('cell', '=SUM(');
  click(m, 'B2');
  pointer(m, 'pointerdown', 'B5', { button: 2, buttons: 2, ...at(m, 'B5') });
  expect(draft(m)).toBe('=SUM(B2');
});

describe('nextArgument', () => {
  const next = (marked: string): string | null => {
    const [from, to] = [marked.indexOf('|'), marked.lastIndexOf('|')];
    const text = marked.replaceAll('|', '');
    const known = (name: string) => name === 'Rate';
    const r = nextArgument(text, from, to > from ? to - 1 : from, known);
    return r && `${r.text.slice(0, r.start)}|${r.text.slice(r.end)}`;
  };

  test('goes after the whole argument of a list only', () => {
    for (const [text, result] of [
      ['=SUM(B2|', '=SUM(B2,|'],
      ['=sum(|B2)', '=sum(B2,|)'],
      ['=SUM(B1:B2| , C2)', '=SUM(B1:B2,| , C2)'],
      ['=SUM(|B1:B2|)+1', '=SUM(B1:B2,|)+1'],
      ["=SUM('a,(b'!B2|", "=SUM('a,(b'!B2,|"],
      ['=SUM(-B2|', '=SUM(-B2,|'],
      ['=NPV(B1,B2|)', '=NPV(B1,B2,|)'],
      ['=SUM(Rate|)', '=SUM(Rate,|)'],
      ['=SUM(Data!Rate| )', '=SUM(Data!Rate,| )'],
      ['=SUM(Sales[Net]|)', '=SUM(Sales[Net],|)'],
      ['=SUM(10%|)', '=SUM(10%,|)'],
      ['=SUM((B1,B2)|)', '=SUM((B1,B2),|)'],
      ['=SUM({1,2}|)', '=SUM({1,2},|)'],
      ['=SUM("a""b"|)', '=SUM("a""b",|)'],
    ] as const)
      expect([text, next(text)]).toEqual([text, result]);
    for (const text of [
      '=B2|',
      '=SUM(B2|*2)',
      '=SUM(B2| C2)',
      '=SUM(B2|%)',
      '=SUM(|B1|:B2)',
      '=SUM((B2|',
      '=SUM(B2)|',
      '=NPV(B1|)',
      '=SUMIFS(B1:B2|',
      '=SUM("B2|',
      '=SUM({1,2|})',
      'SUM(B2|',
      '=SUM(|)',
      '=SUM( |)',
      '=SUM(1,|)',
      '=SUM(1 2|)',
      '=SUM(1+|)',
      '=SUM(-|)',
      '=SUM("a"|"b")',
      '=SUM(Rat|)',
      '=SUM(Rat|e)',
      '=SUM([1]!Rate|)',
      '=SUM(MAX|(1))',
      '=NPV(0.1|)',
      '=100|',
    ])
      expect([text, next(text)]).toEqual([text, null]);
  });

  test('stops at the most arguments, also when the others come after the caret', () => {
    const full = (count: number) => Array.from({ length: count }, () => 'B2').join(',');
    expect(next(`=SUM(${full(MAX_ARGUMENTS - 1)}|)`)).not.toBeNull();
    expect(next(`=SUM(${full(MAX_ARGUMENTS)}|)`)).toBeNull();
    expect(next(`=SUM(B2|,MAX(1,2),${full(MAX_ARGUMENTS - 3)})`)).not.toBeNull();
    expect(next(`=SUM(B2|,MAX(1,2),${full(MAX_ARGUMENTS - 2)})`)).toBeNull();
  });

  test('listArgumentAt gives the argument of a list', () => {
    expect([listArgumentAt('=SUM(1,2', 8), listArgumentAt('=IF(1,2', 7)]).toEqual([1, null]);
  });
});
