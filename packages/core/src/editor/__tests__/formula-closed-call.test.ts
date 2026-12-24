// A press with the platform modifier after the user typed the last `)` of an open formula
// (`formula-press.ts`). When the whole formula is one call that takes a list of arguments (ECMA-376
// Part 1, 18.17.2.4), the press adds its reference before that `)`. In every other complete formula
// with a closing parenthesis it says why it adds nothing: the grid would commit the formula without
// the range. The standard does not say how an editor takes a reference from the pointer: these tests
// hold the rules, for both fields.

import { afterEach, describe, expect, spyOn, test } from 'bun:test';
import { Window } from 'happy-dom';
import { editingOf } from '../cell-editing.ts';
import { closedFormula, nextArgumentOfClosed } from '../formula-point.ts';
import { MAX_ARGUMENTS } from '../formula-suggest.ts';
import { runToolbarCommand } from '../index.ts';
import {
  active,
  caret,
  click,
  clickHeading,
  content,
  D1,
  destroyEditors,
  draft,
  drag,
  key,
  type Mounted,
  mount,
  open,
  press,
  release,
  revision,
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
      test('after the last parenthesis, a drag adds a range before it', async () => {
        const m = await open(where, '=SUM(', { typing });
        const before = revision(m);
        press(m, 'B1');
        drag(m, 'B2');
        release(m, 'B2');
        type(m.field, ')');
        press(m, 'B4', CTRL);
        drag(m, 'B6', CTRL);
        // Each step starts from the draft of the press, also when the drag comes back.
        drag(m, 'B5', CTRL);
        release(m, 'B5', CTRL);
        const two = '=SUM(B1:B2,B4:B5)';
        expect([draft(m), m.field.value, caret(m.field)]).toEqual([two, two, [17, 17]]);
        expect([revision(m), active(m), said(m)]).toEqual([before, D1, null]);
        expect(m.doc.activeElement).toBe(m.field);
        // The next press adds one more, and the second press of a double-click adds nothing.
        click(m, 'C6', CTRL);
        click(m, 'C6', CTRL);
        const three = '=SUM(B1:B2,B4:B5,C6)';
        expect([draft(m), caret(m.field)]).toEqual([three, [20, 20]]);
        // One Undo for each pick, with the caret after the parenthesis, and Redo.
        const [undo, redo] = ['z', 'y'].map((k) => () => key(m.field, k, CTRL));
        undo!();
        expect([draft(m), caret(m.field)]).toEqual([two, [17, 17]]);
        undo!();
        expect([draft(m), caret(m.field)]).toEqual(['=SUM(B1:B2)', [11, 11]]);
        redo!();
        expect(runToolbarCommand(m.editor, 'history.redo').ok).toBe(true);
        expect([draft(m), caret(m.field)]).toEqual([three, [20, 20]]);
        // The reference is the last pick again.
        click(m, 'C5', CTRL);
        expect(draft(m)).toBe('=SUM(B1:B2,B4:B5,C6,C5)');
        // The text goes on after the call, not in its last argument.
        type(m.field, '*2');
        expect(m.editor.commitEdit().ok).toBe(true);
        expect(revision(m)).toBe(before + 1);
        expect(content(m, 'D1')).toBe('=SUM(B1:B2,B4:B5,C6,C5)*2');
      });

      test('after the last parenthesis, Escape in the drag restores the draft', async () => {
        const m = await open(where, '=SUM(B1:B2)', { typing });
        press(m, 'B4', CTRL);
        drag(m, 'C6', CTRL);
        expect(draft(m)).toBe('=SUM(B1:B2,B4:C6)');
        key(m.field, 'Escape');
        release(m, 'C6', CTRL);
        expect([draft(m), caret(m.field)]).toEqual(['=SUM(B1:B2)', [11, 11]]);
        expect(m.editor.snapshot().editing).toBe(true);
        // No pick is left, so a press with no key commits the formula.
        click(m, 'C3');
        expect([m.editor.snapshot().editing, content(m, 'D1')]).toEqual([false, '=SUM(B1:B2)']);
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

    for (const [text, next] of [
      ['=SUM(B2)', '=SUM(B2,B5)'],
      ['=sum( Revenue)', '=sum( Revenue,B5)'],
      ['=SUM("a "")",B2*2)', '=SUM("a "")",B2*2,B5)'],
      ["=SUM('O)ther'!A1)", "=SUM('O)ther'!A1,B5)"],
      ['=SUM(ROUND(B2,0),(B2,C2))', '=SUM(ROUND(B2,0),(B2,C2),B5)'],
      ['=SUBTOTAL(9,$B$1:$B$2)', '=SUBTOTAL(9,$B$1:$B$2,B5)'],
    ] as const)
      test(`the modifier adds before the last parenthesis of ${text}`, async () => {
        const m = await openAt(`${text}|`);
        const before = revision(m);
        click(m, 'B5', CTRL);
        const end = next.length;
        expect([draft(m), m.field.value, caret(m.field)]).toEqual([next, next, [end, end]]);
        expect([said(m), revision(m), active(m)]).toEqual([null, before, D1]);
        // Until the text or the caret changes, Shift extends the pick and a plain press moves it.
        click(m, 'B6', { shiftKey: true });
        expect(draft(m)).toBe(next.replace(/B5\)$/, 'B5:B6)'));
        click(m, 'C6');
        expect([draft(m), caret(m.field)]).toEqual([next.replace(/B5\)$/, 'C6)'), [end, end]]);
      });

    for (const marked of [
      '=SUM(B2)*2|',
      '=SUM(B2)%|',
      '=SUM(B2) |',
      '=SUM(B2)+SUM(C2)|',
      '=-SUM(B2)|',
      '=(SUM(B2))|',
      '=(B2,C2)|',
      '=ROUND(B2,0)|',
      '=IF(B2,SUM(C2))|',
      '=SUMIFS(B1:B2,C1:C2,1)|',
      '=PI()|',
      '=SUM()|',
      '=SUM(B2,)|',
      '=SUM(B2 )|',
      '=SUM(Tax)|',
      '=SUM|(B2)',
      '=|SUM(B2)',
      '|=SUM(B2)|',
      '=|SUM(B2)|',
      '=SUM(B2|)|',
      '="a)"&SUM(B2)|',
    ])
      test(`a press with a modifier key in ${marked} never commits the draft`, async () => {
        const m = await openAt(marked);
        const before = [marked.replaceAll('|', ''), revision(m), caret(m.field)];
        const commit = spyOn(editingOf(m.editor)!, 'commitOpenEdit');
        for (const init of [CTRL, CTRL, { altKey: true }, { ctrlKey: true, shiftKey: true }]) {
          click(m, 'B5', init);
          drag(m, 'B6', init);
          clickHeading(m, 'column', 'B5', init);
          expect([draft(m), revision(m), caret(m.field)]).toEqual(before);
          expect([said(m), active(m)]).toEqual(['formula-reference', D1]);
          expect(m.doc.activeElement).toBe(m.field);
        }
        expect(commit).not.toHaveBeenCalled();
      });

    test('after the last parenthesis, no other modifier key adds or commits', async () => {
      const m = await openAt('=SUM(B2)|');
      for (const init of [
        { altKey: true },
        { metaKey: true },
        { ctrlKey: true, altKey: true },
        { ctrlKey: true, metaKey: true },
        { ctrlKey: true, shiftKey: true },
      ]) {
        click(m, 'B5', init);
        expect([draft(m), said(m), active(m)]).toEqual(['=SUM(B2)', 'formula-reference', D1]);
      }
      for (const on of ['column', 'row', 'corner'] as const) {
        clickHeading(m, on, 'B5', CTRL);
        expect([draft(m), said(m), active(m)]).toEqual(['=SUM(B2)', 'formula-reference', D1]);
      }
      // A refused press leaves the place open: the platform modifier can still add there.
      click(m, 'B5', CTRL);
      expect([draft(m), said(m)]).toEqual(['=SUM(B2,B5)', null]);
    });

    test('a press with no key, or with Shift, after the last parenthesis commits', async () => {
      for (const [init, ref] of [
        [{}, 'B5'],
        [{ shiftKey: true }, 'B1:D5'],
      ] as const) {
        const m = await openAt('=SUM(B2)|');
        click(m, 'B5', init);
        const { editing, selectionRef } = m.editor.snapshot();
        expect([editing, selectionRef]).toEqual([false, ref]);
        expect(content(m, 'D1')).toBe('=SUM(B2)');
      }
    });

    test('text that a commit refuses keeps the draft and the reason of the commit', async () => {
      for (const text of ['=SUM(B2))', '=SUM(B2)*', '=SUM(B2 1)', '=SUM(B2)"a', '=SUM(B2])']) {
        const m = await openAt(`${text}|`);
        const before = revision(m);
        const filled = text.endsWith('*');
        for (const init of [CTRL, CTRL]) click(m, 'B5', filled ? { altKey: true } : init);
        expect([draft(m), revision(m), active(m)]).toEqual([text, before, D1]);
        expect(said(m)).not.toBeNull();
        if (!filled) expect(said(m)).not.toBe('formula-reference');
      }
    });

    test('after a refused commit, the last parenthesis takes no argument', async () => {
      const m = await openAt('=SUM(Nope!A1)|');
      expect(m.editor.commitEdit().ok).toBe(false);
      const commit = spyOn(editingOf(m.editor)!, 'commitOpenEdit');
      for (const init of [CTRL, CTRL, { altKey: true }]) {
        click(m, 'B5', init);
        expect([draft(m), said(m)]).toEqual(['=SUM(Nope!A1)', 'unknown-formula-reference']);
      }
      expect(commit).not.toHaveBeenCalled();
    });

    test('after a refusal that is not about the formula, the press only says why', async () => {
      const m = await openAt('=SUM(B2)|');
      expect(m.editor.selectReference('???').ok).toBe(false);
      const before = revision(m);
      press(m, 'B5', CTRL);
      drag(m, 'B6', CTRL);
      release(m, 'B6', CTRL);
      expect([draft(m), said(m)]).toEqual(['=SUM(B2)', 'formula-reference']);
      expect([revision(m), active(m)]).toEqual([before, D1]);
    });

    test('a touch with the modifier adds before the last parenthesis with a tap', async () => {
      const m = await openAt('=SUM(B2)|');
      click(m, 'B5', { ...CTRL, pointerType: 'touch' });
      expect(draft(m)).toBe('=SUM(B2,B5)');
    });

    test('Command adds before the last parenthesis where Control opens a menu', async () => {
      const m = await open(where, '=SUM(B2)', { doc: commandKeyDocument() });
      click(m, 'B5', { metaKey: true });
      expect([draft(m), said(m)]).toEqual(['=SUM(B2,B5)', null]);
    });

    test('an open edit of a stored formula adds before the last parenthesis too', async () => {
      const m = await mount({ definedNames: NAMES });
      expect(m.editor.enterValue('=SUM(B2)', D1).ok).toBe(true);
      m.editor.select(D1);
      m.editor.beginEdit(undefined, 'edit');
      const field = where === 'cell' ? m.input : m.bar;
      field.focus();
      field.setSelectionRange(8, 8);
      click(m, 'B5', CTRL);
      expect(draft(m)).toBe('=SUM(B2,B5)');
    });

    test('Shift and a press on a heading after the last parenthesis commits', async () => {
      const m = await openAt('=SUM(B2)|');
      clickHeading(m, 'column', 'B5', { shiftKey: true });
      expect([m.editor.snapshot().editing, said(m)]).toEqual([false, null]);
      expect(content(m, 'D1')).toBe('=SUM(B2)');
    });
  });
}

describe('the text of a closed call', () => {
  test('nextArgumentOfClosed takes one whole call with the caret after it', () => {
    const closed = (text: string, start = text.length, end = start) =>
      nextArgumentOfClosed(text, start, end, (name) => name === 'Rate');
    expect(closed('=SUM(B2,Rate)')).toEqual({
      text: '=SUM(B2,Rate,)',
      start: 13,
      end: 13,
      after: 1,
    });
    expect(closed('= SUM({1,2},MAX(1))')?.text).toBe('= SUM({1,2},MAX(1),)');
    for (const text of [
      '',
      'SUM(B2)',
      '=B2',
      '=SUM(B2',
      '=SUM(B2))',
      '=SUM(B2)&""',
      '=SUM(")',
      '=()',
    ])
      expect([text, closed(text)]).toEqual([text, null]);
    expect([closed('=SUM(B2)', 7), closed('=SUM(B2)', 0, 8), closed('=SUM(B2)', 9)]).toEqual([
      null,
      null,
      null,
    ]);
  });

  test('closedFormula reads complete text with a closing parenthesis only', () => {
    for (const text of ['=SUM(B2)', '=(B2)*2', '=SUM(B2,)'])
      expect([text, closedFormula(text) !== null]).toEqual([text, true]);
    for (const text of ['SUM(B2)', '=B2', '=")"', '=SUM(B2', '=SUM(B2)*', '=SUM(B2))'])
      expect([text, closedFormula(text)]).toEqual([text, null]);
  });

  test('a call takes no more than the most arguments', () => {
    const full = (count: number) => Array.from({ length: count }, () => 'B2').join(',');
    const closed = (count: number) => {
      const text = `=SUM(${full(count)})`;
      return nextArgumentOfClosed(text, text.length, text.length);
    };
    expect([closed(MAX_ARGUMENTS - 1) !== null, closed(MAX_ARGUMENTS)]).toEqual([true, null]);
  });
});
