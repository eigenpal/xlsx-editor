// The parentheses that belong together in a formula draft (`formula-parentheses.ts`), and their
// marks beside the caret in the cell editor and in the formula bar (`formula-ink.ts`). In the
// texts below, `|` is the caret, and `[ ]` or `< >` in an answer is a pair or a lone parenthesis.

import { afterEach, describe, expect, test } from 'bun:test';
import { MAX_FORMULA_DEPTH, MAX_FORMULA_LENGTH } from '../../store/formula/tokenizer.ts';
import { besideParenthesis, parenthesesAt, parenthesisPairs } from '../formula-parentheses.ts';
import {
  caret,
  destroyEditors,
  draft,
  open,
  outlines,
  revision,
  type,
  win,
  type Mounted,
} from './formula-draft-mount.ts';

afterEach(destroyEditors);

/** `text` with each marked character in `[ ]`, or in `< >` when it is alone. */
function show(text: string, marks: readonly { at: number; paired: boolean }[]): string {
  const at = new Map(marks.map((mark) => [mark.at, mark.paired]));
  return [...text].map((c, i) => (at.has(i) ? (at.get(i) ? `[${c}]` : `<${c}>`) : c)).join('');
}

/** The marks of a draft that has its caret at `|`. */
function marked(draftText: string): string {
  const at = draftText.indexOf('|');
  const text = draftText.slice(0, at) + draftText.slice(at + 1);
  return show(text, parenthesesAt(text, at, parenthesisPairs(text)));
}

describe('the parentheses at the caret', () => {
  test('a `)` shows the call or the group that it ends', () => {
    expect(marked('=ROUND(SUM(A1:A3)|,2)')).toBe('=ROUND(SUM[(]A1:A3[)],2)');
    expect(marked('=ROUND(SUM(A1:A3),2)|')).toBe('=ROUND[(]SUM(A1:A3),2[)]');
    expect(marked('=SUM(A1)*(1+B1)|')).toBe('=SUM(A1)*[(]1+B1[)]');
    expect(marked('=SUM(A1)|*(1+B1)')).toBe('=SUM[(]A1[)]*(1+B1)');
    expect(marked('=PI()|')).toBe('=PI[(][)]');
  });

  test('the one before the caret comes first, then the one after it', () => {
    expect(marked('=((1)|)')).toBe('=([(]1[)])');
    expect(marked('=(|(1))')).toBe('=[(](1)[)]');
    expect(marked('=|((1))')).toBe('=[(](1)[)]');
    expect(marked('=SUM(A1|)')).toBe('=SUM[(]A1[)]');
    expect(marked('=SUM|(A1)')).toBe('=SUM[(]A1[)]');
    expect(marked('=SUM(A|1)')).toBe('=SUM(A1)');
    expect(marked('|=SUM(A1)')).toBe('=SUM(A1)');
  });

  test('a pair shows while another call is still open', () => {
    expect(marked('=ROUND(SUM(A1)|')).toBe('=ROUND(SUM[(]A1[)]');
    expect(marked('=ROUND(SUM(A1)|,')).toBe('=ROUND(SUM[(]A1[)],');
    expect(marked('=SUM((1)|+{1,2')).toBe('=SUM([(]1[)]+{1,2');
  });

  test('one with no other is alone', () => {
    expect(marked('=SUM(A1))|')).toBe('=SUM(A1)<)>');
    expect(marked('=SUM(A1)|)')).toBe('=SUM[(]A1[)])');
    expect(marked('=ROUND(|SUM(A1)')).toBe('=ROUND<(>SUM(A1)');
    expect(marked('=SUM(|{1,2')).toBe('=SUM<(>{1,2');
    expect(marked('=)|')).toBe('=<)>');
    // The text after it still has its pairs.
    expect(marked('=SUM(A1))+MAX(B1)|')).toBe('=SUM(A1))+MAX[(]B1[)]');
    // A string with no end holds the rest of the text, so nothing closes the call.
    expect(marked('=IF(|A1="x)')).toBe('=IF<(>A1="x)');
  });

  test('the last `(` that the user types has no mark before its arguments', () => {
    expect(marked('=SUM(|')).toBe('=SUM(');
    expect(marked('=SUM(|  ')).toBe('=SUM(  ');
    expect(marked('=IF(SUM(|')).toBe('=IF(SUM(');
  });

  test.each([
    ['a string', '=LEN("(a)|")', '=LEN("(a)")'],
    ['a string with a doubled quote', '=LEN("a""(|b)")', '=LEN("a""(b)")'],
    ['a string with no end', '=LEN("(a)|', '=LEN("(a)'],
    ['a sheet name', "=SUM('Costs (1)|'!A1)", "=SUM('Costs (1)'!A1)"],
    ['a sheet name with an apostrophe', "=SUM('It''s (|1)'!A1)", "=SUM('It''s (1)'!A1)"],
    ['a structured reference', '=SUM(Sales[Net (EUR)|])', '=SUM(Sales[Net (EUR)])'],
    ['an escaped bracket', "=SUM(Sales[a'](|b])", "=SUM(Sales[a'](b])"],
  ])('one in %s is text', (_name, text, answer) => {
    expect(marked(text)).toBe(answer);
  });

  test('text in them never changes a pair around it', () => {
    expect(marked('=IF(A1=")",\'S (\'!B1,T[(])|')).toBe('=IF[(]A1=")",\'S (\'!B1,T[(][)]');
  });

  test('nothing is said where the text cannot be read', () => {
    // The pair before that text stays. A `(` whose `)` can be after it has no mark.
    expect(marked('=SUM(A1)|+1A+(2)')).toBe('=SUM[(]A1[)]+1A+(2)');
    expect(marked('=SUM(|A1;B1)')).toBe('=SUM(A1;B1)');
    expect(marked('=SUM(A1;B1)|')).toBe('=SUM(A1;B1)');
    expect(marked('=SUM({1,2)|')).toBe('=SUM({1,2)');
    expect(marked('=SUM(\u0001)|')).toBe('=SUM(\u0001)');
    expect(marked('SUM(A1)|')).toBe('SUM(A1)');
  });

  test('a caret beside no parenthesis needs no read', () => {
    expect(besideParenthesis('=SUM(A1)', 8)).toBe(true);
    expect(besideParenthesis('=SUM(A1)', 4)).toBe(true);
    expect(besideParenthesis('=SUM(A1)', 2)).toBe(false);
    expect(besideParenthesis('=SUM(A1)', 0)).toBe(false);
  });
});

describe('the limits', () => {
  test('the deepest nesting has its pairs, and a deeper one has none that is not sure', () => {
    const n = MAX_FORMULA_DEPTH;
    const deep = `=${'('.repeat(n)}1${')'.repeat(n)}`;
    expect(parenthesisPairs(deep).get(1)).toBe(deep.length - 1);
    expect(parenthesisPairs(`=${'('.repeat(n)}1`).get(1)).toBeNull();
    expect(parenthesisPairs(`=${'('.repeat(n + 1)}1`).size).toBe(0);
  });

  test('many a `)` too many, and a text past the longest formula, end the read', () => {
    const many = parenthesisPairs(`=${')'.repeat(MAX_FORMULA_LENGTH)}`);
    expect(many.size).toBe(8);
    expect([...many.values()].every((other) => other === null)).toBe(true);
    expect(parenthesisPairs(`=(${'1'.repeat(MAX_FORMULA_LENGTH)})`).size).toBe(0);
  });
});

/** The marks that the page shows in the text of the field, as `marked` writes them. */
function shown(m: Mounted & { field: HTMLTextAreaElement }): string {
  const copy = m.field.nextElementSibling?.querySelector('.xlsx-formula-ink-text');
  if (!copy) return '';
  const text = [...copy.childNodes].map((node) => {
    const name = (node as Partial<Element>).className ?? '';
    if (!name.includes('xlsx-formula-ink-pair')) return node.textContent;
    return name.includes('--alone') ? `<${node.textContent}>` : `[${node.textContent}]`;
  });
  return text.join('').slice(0, -1);
}

function moveTo(field: HTMLTextAreaElement, start: number, end = start): void {
  field.setSelectionRange(start, end);
  field.dispatchEvent(new (win(field).KeyboardEvent)('keyup', { key: 'ArrowLeft' }));
}

describe.each(['cell', 'bar'] as const)('the marks in the field (%s)', (where) => {
  test('show the call that a typed `)` ends', async () => {
    const m = await open(where, '=ROUND(SUM(B1:B3)');
    expect(shown(m)).toBe('=ROUND(SUM[(]B1:B3[)]');
    type(m.field, ',2');
    expect(shown(m)).toBe('=ROUND(SUM(B1:B3),2');
    type(m.field, ')');
    expect(shown(m)).toBe('=ROUND[(]SUM(B1:B3),2[)]');
    type(m.field, ')');
    expect(shown(m)).toBe('=ROUND(SUM(B1:B3),2)<)>');
  });

  test('follow the caret, and leave the text, the caret, and the workbook as they are', async () => {
    const text = '=SUM(B1)*(1+C1)';
    const m = await open(where, text);
    const before = revision(m);
    expect(shown(m)).toBe('=SUM(B1)*[(]1+C1[)]');
    moveTo(m.field, 8);
    expect(shown(m)).toBe('=SUM[(]B1[)]*(1+C1)');
    expect(caret(m.field)).toEqual([8, 8]);
    moveTo(m.field, 2);
    expect(shown(m)).toBe(text);
    // Selected text has no caret.
    moveTo(m.field, 4, 8);
    expect(shown(m)).toBe(text);
    expect([m.field.value, draft(m), revision(m)]).toEqual([text, text, before]);
    expect(m.doc.activeElement).toBe(m.field);
    expect(outlines(m)).toBe(2);
  });

  test('show in a formula with no reference, and go with the edit', async () => {
    const m = await open(where, '=ROUND(1.5,0)');
    expect(shown(m)).toBe('=ROUND[(]1.5,0[)]');
    moveTo(m.field, 3);
    expect(m.doc.querySelector('.xlsx-formula-ink')).toBeNull();
    moveTo(m.field, 7);
    expect(shown(m)).toBe('=ROUND[(]1.5,0[)]');
    m.editor.cancelEdit();
    expect(m.doc.querySelector('.xlsx-formula-ink')).toBeNull();
  });

  test('go while an input method writes, and come back after it', async () => {
    const m = await open(where, '=SUM(B1)');
    // An adapter tells the editor about an input method in the bar. The cell editor listens itself.
    const compose = (composing: boolean) => {
      if (where === 'bar') m.editor.setEditText(m.field.value, { composing });
      else {
        const kind = composing ? 'compositionstart' : 'compositionend';
        m.field.dispatchEvent(new (win(m.field).CompositionEvent)(kind, { bubbles: true }));
      }
    };
    compose(true);
    moveTo(m.field, 8);
    expect(m.doc.querySelectorAll('.xlsx-formula-ink-pair')).toHaveLength(0);
    compose(false);
    moveTo(m.field, 8);
    expect(shown(m)).toBe('=SUM[(]B1[)]');
  });

  test('a value that is no formula has none', async () => {
    const m = await open(where, 'Costs (net)');
    expect(m.doc.querySelector('.xlsx-formula-ink')).toBeNull();
  });
});
