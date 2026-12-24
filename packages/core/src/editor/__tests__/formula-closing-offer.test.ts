// The offer to add missing `)` characters after a refused commit (`formula-closing.ts` and
// `formula-closing-offer.ts`). A `)` ends each call and group (ECMA-376 Part 1, 18.17.2 and
// 18.17.2.4). The standard does not say how an editor corrects text: these tests hold the rules.

import { afterEach, describe, expect, test } from 'bun:test';
import { buildXlsx } from '../../../../../scripts/fixtures/builder.ts';
import { readXlsx, workbookIndex } from '../../store/index.ts';
import type { CellEditing } from '../cell-editing.ts';
import { closedFormula, closingFix } from '../formula-closing.ts';
import { takesArguments } from '../formula-suggest.ts';
import { flushEditor } from './flush-editor.ts';
import {
  active,
  caret,
  content,
  D1,
  destroyEditors,
  draft,
  key,
  type Mounted,
  open,
  options,
  revision,
  SHEET,
  type,
  win,
} from './formula-draft-mount.ts';

afterEach(destroyEditors);

const OPEN = '=AVERAGEIF(B1:B6,"Kitchen",C1:C6';
const card = (m: Mounted) => m.doc.querySelector<HTMLElement>('.xlsx-formula-menu-offer');
const take = (m: Mounted) => m.doc.querySelector<HTMLElement>('.xlsx-formula-menu-take')!;
const hide = (m: Mounted) => m.doc.querySelector<HTMLElement>('.xlsx-formula-menu-hide')!;
const refusal = (m: Mounted) => m.editor.snapshot().refusal;
const frame = (m: Mounted) =>
  new Promise<void>((done) => win(m.stage).requestAnimationFrame(() => done()));

type Opened = Awaited<ReturnType<typeof open>>;
/** The key that commits. The bar of these tests has no commit key: its adapter has it. */
function enter(m: Opened): void {
  if (m.field === m.input) key(m.field, 'Enter');
  else m.editor.commitEdit('down');
  flushEditor(m.editor);
}
async function refused(where: 'cell' | 'bar', text: string, options = {}): Promise<Opened> {
  const m = await open(where, text, options);
  enter(m);
  expect(refusal(m)).not.toBeNull();
  return m;
}
/** The text that Ctrl+Enter gives after a refused Enter, or null with no offer. */
async function fixOf(text: string, options = {}): Promise<string | null> {
  const m = await refused('cell', text, options);
  if (!card(m)) return null;
  key(m.field, 'Enter', { ctrlKey: true });
  return draft(m)!;
}

describe('which formulas get the offer', () => {
  for (const [text, added] of [
    [OPEN, ')'],
    ['=SUM(B1:B3', ')'],
    ['=ROUND(B2*C2,2', ')'],
    ['=ROUND(B2*C2,-2', ')'],
    ['=IF(B2>0,ROUND(SUM(B1:B3),1', '))'],
    ['=ABS(ROUND(B1,2', '))'],
    ['=COUNTIFS(B1:B3,1,C1:C3,2', ')'],
    ['=(B2+C2', ')'],
    ['=((B1+C1)*2', ')'],
    ['=TODAY(', ')'],
    ['=SUM({1,2;3,4}', ')'],
    ['=sum(b1:b3', ')'],
    ['=SUM(B1:B3 ', ')'],
    // The space is an operator on references, which `SUM(B1:B3)` does not give.
    ['=SUM(B1:B3 B2:C2', ')'],
  ])
    test(`${text} gets ${added}`, async () => {
      expect(await fixOf(text!)).toBe(text! + added);
    });

  for (const [why, texts] of [
    [
      'another place is possible',
      [
        '=SUM(B1+C1',
        '=ROUND(B1,2+1',
        '=ABS(B1%',
        '=(B1+C1/C2',
        '=MAX(SUM(B1+C1)',
        '=ABS(B1+ROUND(C1,2',
        '=AVERAGE(SUM(B1,C1',
        '=IF(B1>0,SUM(B1,C1',
        '=SUM(INDEX(B1:B6,B2:B5',
      ],
    ],
    [
      'an argument is missing',
      ['=ROUND(B1', '=ROUND(SUM(B1:B3', '=SUM(', '=COUNTIFS(B1:B3,1,C1:C3'],
    ],
    ['an argument is empty', ['=SUM(B1,', '=IF(B1,,2', '=ROUND(SUM(B1,,C1),2', '=SUM(,B1']],
    ['there are too many arguments', ['=ABS(1,2', '=ROUND(ABS(1,2),3']],
    ['a quoted text has a parenthesis', ['=COUNTIF(B1:B3,"a)"', '=COUNTIF(B1:B3,"(a"']],
    ['a quote is open', ['=COUNTIF(B1:B3,"a', '=COUNTIF(B1:B3,"a)']],
    ['the text is malformed', ['=SUM(B1:B3*', '=SUM(B1:B3))', '=SUM({1,2', '=SUM(B1 2', '=B1*(']],
    ['the workbook has no such sheet', ['=SUM(Missing!B1:B3']],
    ['the function is unknown', ['=NOFUNCTION(B1']],
  ] as const)
    describe(why, () => {
      for (const text of texts)
        test(text, async () => {
          const m = await open('cell', text);
          enter(m);
          expect([card(m), draft(m)]).toEqual([null, text]);
          key(m.field, 'Enter', { ctrlKey: true });
          expect(m.editor.snapshot().editText ?? text).toBe(text);
        });
    });

  test('a parenthesis in the name of a sheet is not a missing one', async () => {
    const sheets = [
      { name: 'Costs', headings: true, rows: '' },
      { name: 'Plan (new)', headings: true, rows: '' },
    ];
    expect(await fixOf("=SUM('Plan (new)'!B1:B3", { sheets })).toBe("=SUM('Plan (new)'!B1:B3)");
  });

  test('a long formula with many places ends the search with no offer', async () => {
    const deep = `=${'SUM('.repeat(40)}${Array.from({ length: 60 }, () => 'B1').join(',')}`;
    const m = await refused('cell', deep);
    expect(card(m)).toBeNull();
  });

  test('the whole length and depth of a formula stay in their limits', () => {
    expect(closedFormula(`${'('.repeat(64)}1`)).toMatchObject({ count: 64 });
    expect(closedFormula(`SUM(${'1'.repeat(8188)}`)).toBeNull();
    expect(closedFormula('SUM(1)')).toBeNull();
  });

  test('a call takes a number of arguments', () => {
    const takes = (name: string, counts: number[]) => counts.map((n) => takesArguments(name, n));
    expect(takes('ROUND', [1, 2, 3])).toEqual([false, true, false]);
    expect(takes('averageif', [1, 2, 3, 4])).toEqual([false, true, true, false]);
    expect(takes('SUMIFS', [1, 3, 4, 5])).toEqual([false, true, false, true]);
    expect(takes('SUM', [0, 1, 9])).toEqual([false, true, true]);
    expect(takes('TODAY', [0, 1])).toEqual([true, false]);
    expect(takesArguments('NOFUNCTION', 1)).toBeNull();
  });
});

for (const where of ['cell', 'bar'] as const)
  describe(`the offer in the ${where}`, () => {
    test('a completion supplies both parentheses when there is no argument', async () => {
      const m = await open(where, '=TODAY');
      const before = revision(m);
      key(m.field, 'Tab');
      flushEditor(m.editor);
      expect([draft(m), caret(m.field), revision(m)]).toEqual(['=TODAY()', [8, 8], before]);
      if (where === 'bar') m.editor.commitEdit('down');
      else key(m.field, 'Enter');
      flushEditor(m.editor);
      expect(draft(m)).toBeNull();
      expect(content(m, 'D1')).toBe('=TODAY()');
    });

    test('moves to the unquoted operator of a refused criterion without changing the draft', async () => {
      const value = '=IF(A1,COUNTIF(B1:B6,  >=0),0)';
      const m = await open(where, value);
      const before = revision(m);
      if (where === 'bar') m.editor.commitEdit('down');
      else key(m.field, 'Enter');
      flushEditor(m.editor);
      expect(m.editor.snapshot().refusal?.formulaCorrection).toBe('quote-criterion');
      const offset = value.indexOf('>');
      expect([draft(m), caret(m.field), revision(m)]).toEqual([value, [offset, offset], before]);
      m.field.setSelectionRange(1, 1);
      m.field.dispatchEvent(new (win(m.field).Event)('select'));
      flushEditor(m.editor);
      expect(caret(m.field)).toEqual([1, 1]);
    });

    test('offers only the quotes, with one undo step and no write', async () => {
      const value = '=SUMIF(B1:B6, >=-0.75,C1:C6)';
      const m = await open(where, value);
      const before = revision(m);
      if (where === 'bar') m.editor.commitEdit('down');
      else key(m.field, 'Enter');
      flushEditor(m.editor);
      expect(card(m)?.textContent).toContain('">=-0.75"');
      expect(m.doc.activeElement).toBe(m.field);
      key(m.field, 'Enter', { ctrlKey: true });
      flushEditor(m.editor);
      const fixed = '=SUMIF(B1:B6, ">=-0.75",C1:C6)';
      expect([draft(m), revision(m)]).toEqual([fixed, before]);
      expect(card(m)).toBeNull();
      key(m.field, 'z', { ctrlKey: true });
      flushEditor(m.editor);
      expect([draft(m), revision(m)]).toEqual([value, before]);
    });

    test('Escape hides the comparison suggestion and keeps the invalid draft', async () => {
      const value = '=COUNTIF(B1:B6,>0)';
      const m = await open(where, value);
      if (where === 'bar') m.editor.commitEdit('down');
      else key(m.field, 'Enter');
      flushEditor(m.editor);
      expect(card(m)).not.toBeNull();
      key(m.field, 'Escape');
      flushEditor(m.editor);
      expect(card(m)).toBeNull();
      expect(draft(m)).toBe(value);
      const at = value.indexOf('>');
      type(m.field, value.slice(0, at) + '"' + value.slice(at));
      flushEditor(m.editor);
      expect(key(m.field, 'ArrowRight').defaultPrevented).toBe(false);
      expect(m.editor.snapshot().refusal).toBeNull();
    });

    test('no offer shows before a commit, and Ctrl+Enter then takes none', async () => {
      const m = await open(where, OPEN);
      expect(card(m)).toBeNull();
      const before = revision(m);
      key(m.field, 'Enter', { ctrlKey: true });
      expect([draft(m), revision(m)]).toEqual([OPEN, before]);
    });

    for (const [name, init] of [
      ['Ctrl+Enter', { ctrlKey: true }],
      ['Cmd+Enter', { metaKey: true }],
    ] as const)
      test(`${name} adds the characters in both fields, stores nothing, and is one undo step`, async () => {
        const m = await refused(where, OPEN);
        const before = revision(m);
        const e = key(m.field, 'Enter', init);
        flushEditor(m.editor);
        expect(e.defaultPrevented).toBe(true);
        expect([draft(m), m.input.value, m.bar.value]).toEqual(Array(3).fill(`${OPEN})`));
        expect([revision(m), active(m), refusal(m), card(m)]).toEqual([before, D1, null, null]);
        expect(caret(m.field)).toEqual([OPEN.length + 1, OPEN.length + 1]);
        expect(m.doc.activeElement).toBe(m.field);
        key(m.field, 'z', { ctrlKey: true });
        expect([draft(m), m.field.value, card(m)]).toEqual([OPEN, OPEN, null]);
        key(m.field, 'y', { ctrlKey: true });
        expect(draft(m)).toBe(`${OPEN})`);
        enter(m);
        expect(revision(m)).not.toBe(before);
        expect(content(m, 'D1')).toBe(`${OPEN})`);
      });

    test('a press takes it, and moves neither the focus nor the cell', async () => {
      const m = await refused(where, OPEN);
      const down = new (win(m.field).MouseEvent)('mousedown', { bubbles: true, cancelable: true });
      take(m).firstElementChild!.dispatchEvent(down);
      expect(down.defaultPrevented).toBe(true);
      take(m).click();
      expect([draft(m), active(m), m.doc.activeElement]).toEqual([`${OPEN})`, D1, m.field]);
      expect(card(m)).toBeNull();
    });

    for (const [name, act] of [
      ['Escape', (m: Opened) => void key(m.field, 'Escape')],
      ['a press on the cross', (m: Opened) => hide(m).click()],
    ] as const)
      test(`${name} hides it, and typing continues`, async () => {
        const m = await refused(where, OPEN);
        act(m);
        expect([card(m), draft(m), caret(m.field)[0]]).toEqual([null, OPEN, OPEN.length]);
        // The keyup and the caret events of the field do not bring it back.
        m.field.dispatchEvent(new (win(m.field).Event)('keyup'));
        expect(card(m)).toBeNull();
        type(m.field, ')');
        expect([draft(m), card(m)]).toEqual([`${OPEN})`, null]);
      });

    test('another refused Enter shows a hidden offer again', async () => {
      const m = await refused(where, OPEN);
      key(m.field, 'Escape');
      enter(m);
      expect(card(m)).not.toBeNull();
    });

    test('typing makes it stale', async () => {
      const m = await refused(where, OPEN);
      type(m.field, '0');
      expect(card(m)).toBeNull();
      key(m.field, 'Enter', { ctrlKey: true });
      expect(draft(m) ?? '').not.toContain(')');
    });

    test('it names its action, its key, and its field', async () => {
      const m = await refused(where, '=IF(B2>0,ROUND(SUM(B1:B3),1');
      await frame(m);
      const { textContent: words, id } = take(m);
      expect(words).toContain('Add 2 closing parentheses');
      expect(words).toContain('Ctrl+Enter');
      expect(m.field.getAttribute('aria-describedby')?.split(' ')).toContain(id);
      expect(m.doc.querySelector('.xlsx-formula-menu [role="status"]')?.textContent).toBe(
        'Add 2 closing parentheses: press Ctrl+Enter. To hide this suggestion, press Escape.'
      );
      expect(hide(m).getAttribute('aria-label')).toBe('Hide this suggestion');
      key(m.field, 'Escape');
      expect(m.field.getAttribute('aria-describedby') ?? '').not.toContain(id);
    });
  });

describe('the keys of the offer', () => {
  test('a held key takes no offer, and does not commit after one', async () => {
    const m = await refused('cell', OPEN);
    const before = revision(m);
    key(m.field, 'Enter', { ctrlKey: true, repeat: true });
    expect(draft(m)).toBe(OPEN);
    key(m.field, 'Enter', { ctrlKey: true });
    key(m.field, 'Enter', { ctrlKey: true, repeat: true });
    key(m.field, 'Enter', { repeat: true });
    expect([draft(m), revision(m)]).toEqual([`${OPEN})`, before]);
  });

  test('a held Escape hides the offer and keeps the edit, and the next one cancels it', async () => {
    const m = await refused('cell', OPEN);
    key(m.field, 'Escape');
    key(m.field, 'Escape', { repeat: true });
    expect(draft(m)).toBe(OPEN);
    key(m.field, 'Escape');
    expect(draft(m)).toBeNull();
  });

  test('other chords keep what they do', async () => {
    for (const init of [
      { ctrlKey: true, shiftKey: true },
      { ctrlKey: true, altKey: true },
      { shiftKey: true },
      {},
    ]) {
      const m = await refused('cell', OPEN);
      key(m.field, 'Enter', init);
      expect((draft(m) ?? '').replace('\n', '')).toBe(OPEN);
    }
    const m = await refused('cell', OPEN);
    expect(key(m.field, 'ArrowLeft').defaultPrevented).toBe(false);
    expect([draft(m), card(m) !== null]).toEqual([OPEN, true]);
  });

  test('an input method keeps its Enter', async () => {
    const m = await refused('cell', OPEN);
    key(m.field, 'Enter', { ctrlKey: true, isComposing: true });
    expect(draft(m)).toBe(OPEN);
  });
});

test('only the refusal of a commit for these characters gives an offer', () => {
  const read = readXlsx(buildXlsx({ sheets: [SHEET] }));
  if (!read.ok) throw new Error('the fixture did not open');
  const target = { pkg: read.pkg, index: workbookIndex(read.pkg)!, sheet: 0 };
  const cause = { code: 'unreadable-formula', formulaCorrection: 'close-parenthesis' };
  const fix = (refusal: object | null, refusedBy?: string, draft: string | null = OPEN) =>
    closingFix({ draft, opened: '', target, refusal, refusedBy } as unknown as CellEditing)?.draft;
  expect(fix(cause, 'commit')).toBe(`${OPEN})`);
  expect(fix({ ...cause, command: 'save' })).toBe(`${OPEN})`);
  for (const [refusal, by] of [
    [null, 'commit'],
    [cause, undefined],
    [{ code: 'edit-pending' }, 'commit'],
    [{ ...cause, code: 'formula-syntax' }, 'commit'],
    [{ code: 'unreadable-formula' }, 'commit'],
    [{ ...cause, formulaCorrection: 'close-quote' }, 'commit'],
    [{ ...cause, missingArgument: { function: 'ROUND' } }, 'commit'],
  ] as const)
    expect(fix(refusal, by)).toBeUndefined();
  const criterion = { code: 'formula-syntax', formulaCorrection: 'quote-criterion' };
  for (const draft of [
    '=COUNTIF(B1:B6,>D2)',
    '=COUNTIF(B1:B6,>12+3)',
    '=COUNTIF(B1:B6,>name)',
    '=COUNTIF(B1:B6,>=0.96%)',
    '=COUNTIF(B1:B6,"<5")',
    '=COUNTIF(B1:B6,>0',
    '=SUMIF(B1:B6,>2,C1:C6)+ROUND(A2)',
    '=COUNTIF(B1:B6,>0)+COUNTIF(C1:C6,>0)',
    '=COUNTIF(B1:B6,>12E3)',
    '=COUNTIF(B1:B6,>1.2.3)',
    '=COUNTIF(B1:B6,>12345678901234567890)',
  ])
    expect(fix(criterion, 'commit', draft)).toBeUndefined();
  expect(fix(criterion, 'commit', '=IF(A1,COUNTIF(B1:B6,>0),1)')).toBe(
    '=IF(A1,COUNTIF(B1:B6,">0"),1)'
  );
  expect(fix(criterion, 'commit', '=COUNTIF(B1:B6,<>-2)')).toBe('=COUNTIF(B1:B6,"<>-2")');
  for (const draft of [null, '', 'SUM(B1', `${OPEN})`])
    expect(fix(cause, 'commit', draft)).toBeUndefined();
});

test('a save gives the same offer', async () => {
  const m = await open('cell', OPEN);
  await m.editor.save();
  flushEditor(m.editor);
  expect(refusal(m)).toMatchObject({ code: 'unreadable-formula', command: 'save' });
  expect(card(m)).not.toBeNull();
  expect(options(m)).toEqual([]);
  key(m.field, 'Enter', { ctrlKey: true });
  expect(draft(m)).toBe(`${OPEN})`);
});

test('the card goes with the editor and the edit', async () => {
  const m = await refused('cell', OPEN);
  m.editor.cancelEdit();
  expect(card(m)).toBeNull();
  const n = await refused('cell', OPEN);
  n.editor.destroy();
  expect(card(n)).toBeNull();
});
