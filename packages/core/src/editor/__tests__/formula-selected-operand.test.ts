// A press on the grid after the caret or the selection of a formula was set by hand
// (`formula-press.ts`): the last `)` of a stored formula in the formula bar, and one selected name
// (ECMA-376 Part 1, 18.17.2.5) or number (18.17.2.1). The press changes that place only, or says why
// it does not. It never makes the pressed cell active, where the next key would write over its value.
// The standard does not say how an editor takes a reference from the pointer: these tests hold the
// rules, for both fields.

import { afterEach, describe, expect, test } from 'bun:test';
import { selectedOperand } from '../formula-point.ts';
import { c, row } from '../../../../../scripts/fixtures/builder.ts';
import { flushEditor } from './flush-editor.ts';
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
  hover,
  hovers,
  key,
  type Mounted,
  mount,
  type Options,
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
const editing = (m: Mounted) => m.editor.snapshot().editing;
const B5 = { row: 4, col: 1 };

/**
 * The stored formula `marked` of D1 in a field with the keyboard. `|` is the caret, and two of them
 * are a selection. A press on the field puts it there. The cell editor opens the edit first, and the
 * formula bar opens none.
 */
async function storedIn(where: 'cell' | 'bar', marked: string, options: Options = {}) {
  const text = marked.replaceAll('|', '');
  const m = await mount({ definedNames: NAMES, ...options });
  if (!options.sheets) expect(m.editor.enterValue(text, D1).ok).toBe(true);
  m.editor.select(D1);
  flushEditor(m.editor);
  if (where === 'cell') m.editor.beginEdit(undefined, 'edit');
  const field = where === 'cell' ? m.input : m.bar;
  const [from, to] = [marked.indexOf('|'), marked.lastIndexOf('|')];
  const on = (name: string) =>
    field.dispatchEvent(
      new (win(field).PointerEvent)(name, { bubbles: true, pointerId: 1, pointerType: 'mouse' })
    );
  on('pointerdown');
  field.focus();
  field.setSelectionRange(from, to > from ? to - 1 : from);
  on('pointerup');
  field.dispatchEvent(new (win(field).Event)('select'));
  expect([field.value, editing(m)]).toEqual([text, where === 'cell']);
  return { ...m, field, text };
}

for (const where of ['cell', 'bar'] as const)
  describe(`a stored formula in the ${where}`, () => {
    for (const typing of [true, false]) {
      test(`the modifier adds after the last parenthesis, typing ${typing}`, async () => {
        const m = await storedIn(where, '=SUM(B2,100)|', { typing });
        const before = revision(m);
        click(m, 'B5', CTRL);
        const one = '=SUM(B2,100,B5)';
        expect([draft(m), m.field.value, caret(m.field)]).toEqual([one, one, [15, 15]]);
        expect([said(m), active(m), revision(m)]).toEqual([null, D1, before]);
        expect(m.doc.activeElement).toBe(m.field);
        press(m, 'C4', CTRL);
        drag(m, 'C6', CTRL);
        release(m, 'C6', CTRL);
        expect(draft(m)).toBe('=SUM(B2,100,B5,C4:C6)');
        key(m.field, 'z', CTRL);
        key(m.field, 'z', CTRL);
        expect([draft(m), caret(m.field)]).toEqual([m.text, [12, 12]]);
        key(m.field, 'y', CTRL);
        expect(m.editor.commitEdit().ok).toBe(true);
        expect([content(m, 'D1'), content(m, 'B5')]).toEqual([one, '5']);
        expect(revision(m)).toBe(before + 1);
        expect(m.editor.undo().ok).toBe(true);
        expect(content(m, 'D1')).toBe(m.text);
      });

      for (const [marked, next] of [
        ['=SUM(|Revenue|)', '=SUM(B5)'],
        ['=SUM(B2,|100|)', '=SUM(B2,B5)'],
        ['=ROUND(B2,|2|)', '=ROUND(B2,B5)'],
        ['=SUM(|Tax|,1)*2', '=SUM(B5,1)*2'],
        ['=|Revenue| *2', '=B5 *2'],
        ['=SUM(|Revenue |,2)', '=SUM(B5 ,2)'],
        ['=-|5|%', '=-B5%'],
      ] as const)
        test(`a press replaces only the selection of ${marked}, typing ${typing}`, async () => {
          const m = await storedIn(where, marked, { typing });
          const [before, selected] = [revision(m), caret(m.field)];
          hover(m, 'B5');
          expect(hovers(m)).toBe(1);
          click(m, 'B5');
          const end = next.indexOf('B5') + 2;
          expect([draft(m), m.field.value, caret(m.field)]).toEqual([next, next, [end, end]]);
          expect([said(m), active(m), revision(m)]).toEqual([null, D1, before]);
          expect(m.doc.activeElement).toBe(m.field);
          // The next press moves the pick, and Undo gives the selection back.
          click(m, 'C6');
          expect(draft(m)).toBe(next.replace('B5', 'C6'));
          key(m.field, 'z', CTRL);
          key(m.field, 'z', CTRL);
          expect([draft(m), caret(m.field)]).toEqual([m.text, selected]);
          key(m.field, 'y', CTRL);
          expect(m.editor.commitEdit().ok).toBe(true);
          expect([content(m, 'D1'), content(m, 'B5')]).toEqual([next, '5']);
          expect(revision(m)).toBe(before + 1);
        });
    }

    test('a drag replaces the selection with a range, and Escape gives it back', async () => {
      const m = await storedIn(where, '=SUM(|Revenue|,1)');
      press(m, 'B4');
      drag(m, 'C6');
      expect(draft(m)).toBe('=SUM(B4:C6,1)');
      key(m.field, 'Escape');
      release(m, 'C6');
      expect([draft(m), caret(m.field), active(m)]).toEqual([m.text, [5, 12], D1]);
      click(m, 'B4');
      click(m, 'B6', { shiftKey: true });
      click(m, 'C5', CTRL);
      expect(draft(m)).toBe('=SUM(B4:B6,C5,1)');
    });

    test('a tap replaces the selection too', async () => {
      const m = await storedIn(where, '=SUM(|Revenue|)');
      click(m, 'B5', { pointerType: 'touch' });
      expect([draft(m), active(m)]).toEqual(['=SUM(B5)', D1]);
    });

    test('where a selected number or name takes no reference, the press says why', async () => {
      for (const [marked, init] of [
        ['=SUM({1,|2|})', {}],
        ['=SUM({|1|,2})', { shiftKey: true }],
        ['=SUM(|Revenue|:B2)', {}],
        ['=SUM(|Revenue|)', CTRL],
        ['=|Revenue|*2', CTRL],
        ['=SUM(B2,|100|)', { altKey: true }],
        ['=ROUND(B2,0)|', CTRL],
        ['=SUM(B2)*2|', CTRL],
        ['=SUM(Tax)|', CTRL],
      ] as const) {
        const m = await storedIn(where, marked);
        const before = [m.text, caret(m.field), revision(m), D1];
        for (let n = 0; n < 2; n += 1) {
          click(m, 'B5', init);
          expect([m.field.value, caret(m.field), revision(m), active(m)]).toEqual(before);
          expect([marked, said(m), editing(m)]).toEqual([
            marked,
            'formula-reference',
            where === 'cell',
          ]);
          expect(m.doc.activeElement).toBe(m.field);
        }
        // The next key goes to the formula, not to the pressed cell.
        type(m.field, '7');
        expect(draft(m)).toContain('7');
        m.editor.cancelEdit();
        expect(content(m, 'B5')).toBe('5');
      }
    });

    test('a complete formula with no selection still commits with a plain press', async () => {
      for (const marked of ['=SUM(B2,100)|', '=SUM(Rev|enue)', '|=SUM(B2,100)|']) {
        const m = await storedIn(where, marked);
        click(m, 'B5');
        expect([marked, editing(m), active(m), said(m)]).toEqual([marked, false, B5, null]);
        expect(content(m, 'D1')).toBe(m.text);
      }
    });
  });

test('an open edit keeps a selected string and a part of a name', async () => {
  for (const marked of [
    '=IF(B2>1,|"Paid"|,"")',
    '=IF(B2>1,"|Pa|id","")',
    '=IF(B2>1," | | ","")',
    '=IF(B2,|TRUE|,1)',
    '=SUM(|Rev|enue)',
    '=SUM(B2,1|00|)',
    '=SUM(|B1:B|3)',
    '=SUM($|B|$2)',
    '=SUM(B2:|B|4)',
  ]) {
    const m = await storedIn('cell', marked);
    hover(m, 'B5');
    expect(hovers(m)).toBe(0);
    const selected = caret(m.field);
    click(m, 'B5');
    expect([draft(m), caret(m.field), active(m)]).toEqual([m.text, selected, D1]);
    expect([said(m), content(m, 'B5')]).toEqual(['formula-reference', '5']);
  }
});

test('with no open edit, a press leaves a selected string to the grid', async () => {
  const m = await storedIn('bar', '=IF(B2>1,|"Paid"|,"")');
  click(m, 'B5');
  expect([editing(m), active(m), content(m, 'D1')]).toEqual([false, B5, m.text]);
});

test('a refusal that is not about the formula does not commit over a selection', async () => {
  const m = await storedIn('cell', '=SUM(|Revenue|)');
  expect(m.editor.selectReference('???').ok).toBe(false);
  click(m, 'B5');
  expect([draft(m), said(m), active(m)]).toEqual(['=SUM(B5)', null, D1]);
});

test('a locked cell stays as it is, and the press selects', async () => {
  const rows = row(1, [c('B1', 1), '<c r="D1"><f>ROUND(B1,100)</f><v>1</v></c>']);
  const beforeMerges = '<sheetProtection sheet="1"/>';
  const sheets = [{ name: 'Costs', headings: true, rows, beforeMerges }];
  for (const [marked, init] of [
    ['=ROUND(B1,|100|)', {}],
    ['=ROUND(B1,|100|)', CTRL],
    ['=ROUND(B1,100)|', CTRL],
  ] as const) {
    const m = await storedIn('bar', marked, { sheets });
    click(m, 'B5', init);
    expect([editing(m), active(m), said(m), content(m, 'D1')]).toEqual([false, B5, null, m.text]);
  }
});

test('a heading press after the last parenthesis stays with the grid', async () => {
  const m = await storedIn('bar', '=SUM(B2)|');
  clickHeading(m, 'column', 'B5', CTRL);
  expect([editing(m), said(m)]).toEqual([false, null]);
  expect(m.editor.snapshot().selectionRef).toBe('D1 B1:B1048576');
});

test('selectedOperand reads one name or number, and leaves the rest of the text', () => {
  const at = (marked: string) => {
    const [a, b, z] = marked.split('|') as [string, string, string];
    return selectedOperand(a + b + z, a.length, a.length + b.length);
  };
  expect(at('=SUM(|Rate|')).toEqual({ base: { text: '=SUM(', start: 5, end: 5 } });
  expect(at('=1+|2.5E+3|')).toEqual({ base: { text: '=1+', start: 3, end: 3 } });
  expect(at("=|'My data'!Rate|+1")).toEqual({ base: { text: '=+1', start: 1, end: 1 } });
  expect(at("='My data'!|Rate|+1")).toEqual({ base: null });
  for (const marked of [
    '=|B2|',
    '=SUM(|B2|:B4)',
    '=SUM(B2:|B4|)',
    '=SUM(|B2:B4|)',
    '=|SUM|(1)',
    '=|1+2|',
    '=SUM|(1)|',
    '|=1|',
    '|12|',
    '=1||',
    '="|a|',
  ])
    expect([marked, at(marked)]).toEqual([marked, null]);
});
