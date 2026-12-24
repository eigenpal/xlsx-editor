// The guard on a call that has fewer arguments than its function needs (`formula-arguments.ts`). The
// "Syntax" section of ROUND has two parameters (ECMA-376 Part 1, 18.17.7.278), so `=ROUND(F20)` is
// not complete. An argument with no text, such as the last one of `=ROUND(F20,)`, is the choice of
// the user. The standard does not say how an editor asks for an argument: these tests hold the rules.

import { afterEach, describe, expect, test } from 'bun:test';
import en from '../../../../i18n/en.json' with { type: 'json' };
import { PREDEFINED_FUNCTIONS } from '../../store/formula/predefined-functions.generated.ts';
import { withFormulaCorrection } from '../formula-correction.ts';
import { formulaHintLabels } from '../formula-labels.ts';
import { formulaHint, neededArgument } from '../formula-suggest.ts';
import { refusalText } from '../index.ts';
import { flushEditor } from './flush-editor.ts';
import {
  active,
  click,
  content,
  D1,
  destroyEditors,
  draft,
  key,
  type Mounted,
  mount,
  open,
  OTHER,
  revision,
  SHEET,
  type,
  win,
} from './formula-draft-mount.ts';

afterEach(destroyEditors);

const refusal = (m: Mounted) => m.editor.snapshot().refusal;
const english = (path: string, params?: Readonly<Record<string, string | number>>): string => {
  let node: unknown = en;
  for (const part of path.split('.')) node = (node as Record<string, unknown>)[part];
  return String(node).replace(/\{(\w+)\}/g, (all, k: string) => String(params?.[k] ?? all));
};
const said = (m: Mounted) => refusalText(refusal(m)!, english);

const ROUND = {
  function: 'ROUND',
  argument: 'number-digits',
  signature: 'ROUND(x, number-digits)',
};
const NAMES =
  '<definedName name="Rate">Costs!$B$2</definedName>' +
  '<definedName name="Areas">Costs!$B$1:$B$2,Costs!$C$1</definedName>';

for (const where of ['cell', 'bar'] as const)
  describe(`a call with a missing argument in the ${where}`, () => {
    for (const [name, exit] of [
      ['Enter', (m: Mounted) => m.editor.commitEdit('down')],
      ['a press on another cell', (m: Mounted) => click(m, 'B5')],
      ['a save', (m: Mounted) => m.editor.save()],
    ] as const)
      test(`${name} keeps the draft and names the argument`, async () => {
        const m = await open(where, '=ROUND(B6)');
        const before = revision(m);
        await exit(m);
        flushEditor(m.editor);
        expect([draft(m), revision(m), active(m)]).toEqual(['=ROUND(B6)', before, D1]);
        expect(refusal(m)).toMatchObject({ code: 'formula-syntax', missingArgument: ROUND });
        expect(said(m)).toBe(
          (name === 'a save' ? 'The workbook was not saved. ' : '') +
            'ROUND needs “digits”. Use ROUND(number, digits).'
        );
      });

    for (const text of ['=ROUND(B6', '=ROUND(B6*'])
      test(`${text} asks for the argument and the parenthesis`, async () => {
        const m = await open(where, text);
        expect(m.editor.commitEdit('down').ok).toBe(false);
        expect(refusal(m)).toMatchObject({
          code: 'unreadable-formula',
          formulaCorrection: 'close-parenthesis',
          missingArgument: ROUND,
        });
        const advice =
          'ROUND needs “digits”. Use ROUND(number, digits). ' +
          'Then add each missing closing parenthesis.';
        expect(said(m)).toBe(advice);
        expect(await m.editor.save()).toBeNull();
        expect(said(m)).toBe(`The workbook was not saved. ${advice}`);
        expect(draft(m)).toBe(text);
      });

    test('the argument that the user adds clears the reason and commits', async () => {
      const m = await open(where, '=ROUND(B6)');
      expect(m.editor.commitEdit('down').ok).toBe(false);
      m.field.setSelectionRange(9, 9);
      type(m.field, ',2');
      expect(refusal(m)).toBeNull();
      expect(m.editor.commitEdit('down').ok).toBe(true);
      expect(content(m, 'D1')).toBe('=ROUND(B6,2)');
    });

    test('Escape cancels the edit', async () => {
      const m = await open(where, '=ROUND(B6)');
      expect(m.editor.commitEdit('down').ok).toBe(false);
      if (where === 'cell') key(m.field, 'Escape');
      else m.editor.cancelEdit();
      expect([m.editor.snapshot().editing, content(m, 'D1')]).toEqual([false, '']);
    });

    test('a short call of the stored formula with no `)` asks for the `)` alone', async () => {
      const m = await stored(where, '=ROUND(B6)');
      const before = revision(m);
      eraseLast(m.field);
      expect(draft(m)).toBe('=ROUND(B6');
      expect(m.editor.commitEdit('down').ok).toBe(false);
      expect(refusal(m)).toMatchObject({
        code: 'unreadable-formula',
        formulaCorrection: 'close-parenthesis',
      });
      expect(refusal(m)?.missingArgument).toBeUndefined();
      expect(said(m)).toBe(en.editing.formulaCorrection.parenthesis);
      expect(await m.editor.save()).toBeNull();
      expect(refusal(m)?.missingArgument).toBeUndefined();
      expect(said(m)).toBe(en.editing.formulaCorrection.saveParenthesis);
      expect([draft(m), revision(m)]).toEqual(['=ROUND(B6', before]);
      // One more short call is new, so the message asks for its argument too.
      type(m.field, '+ROUND(B7');
      expect(m.editor.commitEdit('down').ok).toBe(false);
      expect(refusal(m)).toMatchObject({ missingArgument: ROUND });
      m.editor.cancelEdit();
      expect([m.editor.snapshot().editing, content(m, 'D1')]).toEqual([false, '=ROUND(B6)']);
    });

    test('a short call of the stored formula commits after its `)` comes back', async () => {
      const m = await stored(where, '=ROUND(B6)');
      eraseLast(m.field);
      expect(m.editor.commitEdit('down').ok).toBe(false);
      type(m.field, ')*2');
      expect(refusal(m)).toBeNull();
      expect(m.editor.commitEdit('down').ok).toBe(true);
      expect(content(m, 'D1')).toBe('=ROUND(B6)*2');
    });
  });

/** Delete the last character of `field`, as Backspace at the end does. */
function eraseLast(field: HTMLTextAreaElement): void {
  const end = field.value.length;
  field.setRangeText('', end - 1, end, 'end');
  const init = { bubbles: true, inputType: 'deleteContentBackward' };
  field.dispatchEvent(new (win(field).InputEvent)('input', init));
}

/** Open an edit of the stored formula `text` in D1, with the keyboard in the cell or the bar. */
async function stored(where: 'cell' | 'bar', text: string) {
  const m = await mount();
  // `enterValue` has no guard, so the cell holds what a file can hold.
  expect(m.editor.enterValue(text, D1).ok).toBe(true);
  m.editor.select(D1);
  flushEditor(m.editor);
  const field = where === 'cell' ? m.input : m.bar;
  if (where === 'cell') m.editor.beginEdit();
  else m.bar.focus();
  expect(field.value).toBe(text);
  return { ...m, field };
}

/** Commit `text` as a typed edit of D1: the call that misses an argument, or null when it commits. */
async function commit(m: Mounted, text: string): Promise<string | null> {
  m.editor.select(D1);
  m.editor.setEditText(text);
  const done = m.editor.commitEdit();
  const missing = refusal(m)?.missingArgument;
  if (!done.ok) m.editor.cancelEdit();
  else expect([text, content(m, 'D1')]).toEqual([text, text]);
  return done.ok ? null : `${missing?.function} ${missing?.argument}`;
}

test('the first call that is not complete is the one that the reason names', async () => {
  const m = await mount({ definedNames: NAMES, sheets: [SHEET, { ...OTHER, name: 'A,B' }] });
  for (const [text, missing] of [
    ['=round( B6 )', 'ROUND number-digits'],
    ['=ROUND()', 'ROUND x'],
    ['=ROUND(Rate)', 'ROUND number-digits'],
    ['=ROUND(Areas)', 'ROUND number-digits'],
    ['=ROUND((B1,B2))', 'ROUND number-digits'],
    ['=ROUND(SUM(B1,B2))', 'ROUND number-digits'],
    ['=ROUND("a,b")', 'ROUND number-digits'],
    ["=ROUND('A,B'!B1)", 'ROUND number-digits'],
    ['=SUM({1,2},ROUND({1,2}))', 'ROUND number-digits'],
    ['=IF(B1>1,VLOOKUP(B1,B1:C6),ROUND(B2))', 'VLOOKUP col-index-num'],
    // No argument-list, where the function needs at least one argument (18.17.2.4).
    ['=SUM()', 'SUM argument-1'],
    ['=SUM( )', 'SUM argument-1'],
    ['=IF()', 'IF logical-value'],
    ['=SUMIFS(B1:B6,C1:C6)', 'SUMIFS selection-criteria-1'],
    ['=SUBTOTAL(9)', 'SUBTOTAL argument-1'],
  ] as const)
    expect([text, await commit(m, text)]).toEqual([text, missing]);
});

test('valid calls, empty arguments and text that only looks like a call commit', async () => {
  const m = await mount({ definedNames: NAMES });
  for (const text of [
    '=ROUND(B6,2)',
    '=ROUND(SUM(B1:B6),2)',
    // A comma makes the place of an argument, so its missing text is a choice.
    '=ROUND(B6,)',
    '=ROUND(,2)',
    '=ROUND(,)',
    '=IF(B2,,1)',
    '=IF(B2,)',
    '=VLOOKUP(B1,B1:C6,2,)',
    '=PV(1,2,,3)',
    '=SUM(B1,)',
    '=SUM(,)',
    // Options, and functions with no required argument.
    '=INDEX(B1:B6,2)',
    '=LEFT("abc")',
    '=VLOOKUP(B1,B1:C6,2)',
    '=PI()+ROW()+COLUMN()',
    '=TODAY()',
    // Text and names that are not calls.
    '="ROUND(B6)"',
    '=B1&"=SUM()"',
    '=Rate',
    // A function with no argument help.
    '=ACOS()',
  ])
    expect([text, await commit(m, text)]).toEqual([text, null]);
});

test('a call that the stored formula already had stays editable', async () => {
  const m = await mount();
  // `enterValue` has no guard, so the cell holds what a file can hold.
  expect(m.editor.enterValue('=ROUND(B6)', D1).ok).toBe(true);
  expect(await commit(m, '=ROUND(B5)')).toBeNull();
  expect(await commit(m, '=ROUND(B5)+SUM()')).toBe('SUM argument-1');
  expect(content(m, 'D1')).toBe('=ROUND(B5)');
});

test('the stored formula allows as many short calls of a function as it has', async () => {
  const m = await mount({ definedNames: '<definedName name="MAX">Costs!$B$2</definedName>' });
  for (const [old, text, missing] of [
    ['=ROUND(B6)', '=ROUND(B6)+ROUND(B7)', 'ROUND number-digits'],
    ['=ROUND(B6)', '=ROUND(B7)+ROUND(B6)', 'ROUND number-digits'],
    ['=ROUND(B6)', '=ROUND(ROUND(B6))', 'ROUND number-digits'],
    ['=ROUND(B6)', '=round(B6)+ROUND(B7)', 'ROUND number-digits'],
    ['=ROUND(B1)+ROUND(B2)', '=ROUND(B1)+ROUND(B2)+ROUND(B3)', 'ROUND number-digits'],
    // The reason names the argument of the new call, also when that call is first.
    ['=ROUND(B6)', '=ROUND()+ROUND(B6)', 'ROUND x'],
    ['=ROUND(B6)', '=ROUND(B6)+ROUND()', 'ROUND x'],
    // A complete call or another function allows no short call.
    ['=ROUND(B6,1)', '=ROUND(B6)', 'ROUND number-digits'],
    ['=ROUND(B6,)', '=ROUND(B6)', 'ROUND number-digits'],
    ['=ROUNDUP(B6)', '=ROUND(B6)', 'ROUND number-digits'],
    ['="ROUND(B6)"', '=ROUND(B6)', 'ROUND number-digits'],
    // The old calls stay, in another order, in another place, and with other operands.
    ['=ROUND(B6)', '=ROUND(B6)*2', null],
    ['=ROUND(B6)', '=SUM(ROUND(B5),1)', null],
    ['=ROUND(B6)', '=ROUND()', null],
    ['=ROUND(B6)', '=ROUND(B6)+ROUND(B7,)', null],
    ['=ROUND(B6)', '=ROUND(B6)+ROUND(B7,1)', null],
    ['=ROUND(B1)+ROUND(B2)', '=ROUND(B2)+ROUND(B1)', null],
    ['=ROUND(B1)+SUM()', '=SUM()+ROUND(B1)', null],
    ['=ROUND(B1)+ROUND(B2)', '=ROUND(B2)', null],
    ['=ROUND(B6)', '=ROUND(B6)+MAX()+MAX()', null],
  ] as const) {
    expect([old, m.editor.enterValue(old, D1).ok]).toEqual([old, true]);
    expect([old, text, await commit(m, text)]).toEqual([old, text, missing]);
  }
});

test('a name of the workbook with the text of the function has no guard', async () => {
  const m = await mount({ definedNames: '<definedName name="round">2</definedName>' });
  expect(await commit(m, '=ROUND(B6)')).toBeNull();
});

test('the correction of an open formula keeps the advice that is enough', async () => {
  const m = await mount();
  for (const [text, correction, missing] of [
    ['=ROUND(B6,2', 'close-parenthesis', undefined],
    ['=ROUND(B6,', 'close-parenthesis', undefined],
    ['=SUM(B6', 'close-parenthesis', undefined],
    ['=IF(ROUND(B6', 'close-parentheses', 'ROUND'],
    ['=SUM(ROUND(B6)', 'close-parenthesis', 'ROUND'],
    ['=ROUND(B6))', 'extra-parenthesis', undefined],
    ['=ROUND("B6', 'close-string', undefined],
  ] as const) {
    m.editor.select(D1);
    m.editor.setEditText(text);
    expect(m.editor.commitEdit().ok).toBe(false);
    expect([text, refusal(m)?.formulaCorrection, refusal(m)?.missingArgument?.function]).toEqual([
      text,
      correction,
      missing,
    ]);
    m.editor.cancelEdit();
  }
  const refused = { code: 'unreadable-formula' } as const;
  expect(withFormulaCorrection(refused, { draft: '=ROUND(B6', target: null })).toEqual({
    ...refused,
    formulaCorrection: 'close-parenthesis',
  });
});

test('each function names its missing argument in the words of the hint', () => {
  const texts: string[] = [];
  for (const name of PREDEFINED_FUNCTIONS)
    for (let n = 0, missing = neededArgument(name, n); missing; missing = neededArgument(name, ++n))
      for (const code of ['formula-syntax', 'unreadable-formula'] as const)
        for (const command of [undefined, 'save'] as const) {
          const text = refusalText({ code, command, missingArgument: missing }, english);
          const hint = formulaHintLabels(formulaHint(`=${name}(`, name.length + 2)!, english);
          expect(text).toContain(`${name} needs “${hint.args[n]}”. `);
          expect(text).toContain(` Use ${name}(${hint.args.join(', ')}).`);
          texts.push(text);
        }
  expect(texts).toContain('IFERROR needs “if error”. Use IFERROR(value, if error).');
  expect(texts).toContain(
    'SUMIFS needs “condition 1”. ' +
      'Use SUMIFS(sum range, range 1, condition 1, [range 2], [condition 2], …).'
  );
  // The status strip shows each text in full (`refusal-text.test.ts`).
  expect(Math.max(...texts.map((text) => text.length))).toBeLessThan(280);
  // Names that the help does not know, from a host, show as they are.
  const unknown = { function: 'ROUND', argument: 'other', signature: 'ROUND(first, second)' };
  expect(refusalText({ code: 'formula-syntax', missingArgument: unknown }, english)).toBe(
    'ROUND needs “other”. Use ROUND(first, second).'
  );
});

test('the help of each function has its required parameters first', () => {
  for (const name of PREDEFINED_FUNCTIONS) {
    let count = 0;
    while (neededArgument(name, count)) count += 1;
    // No later place is required, so the count of places is enough to find a missing one.
    for (let n = count; n < 8; n += 1)
      expect([name, neededArgument(name, n)]).toEqual([name, null]);
  }
  expect(neededArgument('SUMIFS', 3)).toBeNull();
  expect(neededArgument('IFS', 0)).toBeNull();
});
