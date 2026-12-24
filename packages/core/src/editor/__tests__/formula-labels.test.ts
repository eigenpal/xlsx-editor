import { describe, expect, test } from 'bun:test';
import { en } from '@xlsx-editor.dev/i18n';
import { PREDEFINED_FUNCTIONS } from '../../store/formula/predefined-functions.generated.ts';
import type { EditorTranslate } from '../cell-input.ts';
import { englishText } from '../english.ts';
import { formulaHintLabels, formulaSignatureLabel } from '../formula-labels.ts';
import { formulaHint, formulaSuggestions } from '../formula-suggest.ts';

/** The labeled hint at the end of `draft`. */
function hint(draft: string, t: EditorTranslate = englishText) {
  const found = formulaHint(draft, draft.length);
  if (!found) throw new Error(`no hint for ${draft}`);
  return formulaHintLabels(found, t);
}

/** The labeled hint as the menu writes it, with `<>` around the active argument. */
function line(draft: string): string {
  const { name, args, active } = hint(draft);
  return `${name}(${args.map((arg, i) => (i === active ? `<${arg}>` : arg)).join(', ')})`;
}

/** The labeled signature of `name`. */
const signature = (name: string): string => `${name}(${hint(`=${name}(`).args.join(', ')})`;

/** Every function with a signature. */
const OFFERED = [...PREDEFINED_FUNCTIONS].filter((name) =>
  formulaHint(`=${name}(`, name.length + 2)
);

describe('the words of a signature', () => {
  test.each([
    'SUM(number or range, [number or range], …)',
    'SUMIF(range, condition, [sum range])',
    'SUMIFS(sum range, range 1, condition 1, [range 2], [condition 2], …)',
    'COUNT(value or range, [value or range], …)',
    'COUNTIF(range, condition)',
    'COUNTIFS(range 1, condition 1, [range 2], [condition 2], …)',
    'AVERAGEIF(range, condition, [average range])',
    'SUBTOTAL(function number, range, [range], …)',
    'IF(test, if true, [if false])',
    'IFERROR(value, if error)',
    'AND(test, [test], …)',
    'NOT(test)',
    'ROUND(number, digits)',
    'MOD(number, divisor)',
    'POWER(number, power)',
    'PERCENTILE(range, percentile from 0 to 1)',
    'LARGE(range, position)',
    'VLOOKUP(value to find, table, column number, [approximate match])',
    'INDEX(range, [row number], [column number], [area number])',
    'MATCH(value to find, range to search, [match type])',
    'CHOOSE(position, value 1, [value 2], …)',
    'DATE(year, month, day)',
    'TODAY()',
    'EDATE(start date, number of months)',
    'NETWORKDAYS(start date, end date, [holidays])',
    'DATEVALUE(date as text)',
    'TIMEVALUE(time as text)',
    'TEXT(value, format)',
    'MID(text, start position, number of characters)',
    'CONCATENATE(text, [text], …)',
    'REPLACE(text, start position, number of characters, new text)',
    'FIND(text to find, text to search in, [start position])',
    'EXACT(first text, second text)',
    'PMT(rate per period, number of periods, present value, [future value], [payment timing])',
    'DB(cost, salvage value, useful life, period, [months in first year])',
  ])('%s', (text) => {
    expect(signature(text.slice(0, text.indexOf('(')))).toBe(text);
  });

  test('gives a suggestion the same words as its hint', () => {
    const [sum, sumif] = formulaSuggestions('=su', 3, 3);
    expect(formulaSignatureLabel(sum!, englishText)).toBe(
      'SUM(number or range, [number or range], …)'
    );
    expect(formulaSignatureLabel(sumif!, englishText)).toBe('SUMIF(range, condition, [sum range])');
    for (const name of OFFERED) {
      const typed = name === 'LOG10' ? 'LOG' : name;
      const all = formulaSuggestions(`=${typed}`, typed.length + 1, typed.length + 1);
      const choice = all.find((c) => c.name === name)!;
      expect(formulaSignatureLabel(choice, englishText)).toBe(signature(name));
    }
  });

  test('has a phrase for each parameter, and uses each phrase of the catalog', () => {
    const used = new Set<string>();
    const keys: EditorTranslate = (key) => {
      used.add(key.replace('formulaBar.argument.', ''));
      return '@';
    };
    expect(OFFERED.length).toBeGreaterThan(100);
    for (const name of OFFERED)
      for (const arg of hint(`=${name}(`, keys).args)
        expect(`${name} ${arg}`).toMatch(/^[A-Z0-9]+ (?:@|\[@\]|…)$/);
    expect([...used].sort()).toEqual(Object.keys(en.formulaBar.argument).sort());
  });

  test('keeps each option an option, but for the second place of IF', () => {
    for (const name of OFFERED) {
      const raw = formulaHint(`=${name}(`, name.length + 2)!.args;
      const { args } = hint(`=${name}(`);
      expect(args).toHaveLength(raw.length);
      const differs = raw.flatMap((arg, i) =>
        (arg[0] === '[') === (args[i]![0] === '[') ? [] : [i]
      );
      expect(differs).toEqual(name === 'IF' ? [1] : []);
    }
  });
});

describe('the active argument', () => {
  test.each([
    ['=SUM(', 'SUM(<number or range>, [number or range], …)'],
    ['=SUM(A1,', 'SUM(number or range, <[number or range]>, …)'],
    ['=SUM(A1,B1,', 'SUM(number or range, …, <[number or range]>, …)'],
    ['=SUM(A1,B1,C1,D1,E1,F1,', 'SUM(number or range, …, <[number or range]>, …)'],
    ['=SUMIFS(A:A,', 'SUMIFS(sum range, <range 1>, condition 1, [range 2], [condition 2], …)'],
    [
      '=SUMIFS(A:A,B:B,1,C:C,',
      'SUMIFS(sum range, range 1, condition 1, [range 2], <[condition 2]>, …)',
    ],
    [
      '=SUMIFS(A:A,B:B,1,C:C,2,',
      'SUMIFS(sum range, range 1, condition 1, …, <[range 3]>, [condition 3], …)',
    ],
    [
      '=SUMIFS(A:A,B:B,1,C:C,2,D:D,3,E:E,',
      'SUMIFS(sum range, range 1, condition 1, …, [range 4], <[condition 4]>, …)',
    ],
    ['=SUBTOTAL(', 'SUBTOTAL(<function number>, range, [range], …)'],
    ['=CHOOSE(2,A1,B1,C1,', 'CHOOSE(position, value 1, …, <[value 4]>, …)'],
    ['=IF(A1>1,', 'IF(test, <if true>, [if false])'],
    ['=IF(A1>1,ROUND(B1,2),', 'IF(test, if true, <[if false]>)'],
    // Too many arguments: none is active.
    ['=ROUND(A1,2,', 'ROUND(number, digits)'],
    ['=TODAY(', 'TODAY()'],
    [`=SUM(${','.repeat(4000)}`, 'SUM(number or range, [number or range], …)'],
  ])('%s', (draft, text) => {
    expect(line(draft)).toBe(text);
    const { args, active } = hint(draft);
    expect(active).toBeLessThanOrEqual(args.length);
  });

  test('marks the last argument that a list can have, and none after it', () => {
    expect(hint(`=SUM(${','.repeat(254)}`).active).toBe(2);
    const past = hint(`=SUM(${','.repeat(255)}`);
    expect(past.args[past.active]).toBeUndefined();
  });
});

describe('another language', () => {
  test('takes each phrase and its number from the translator', () => {
    const words: Record<string, string> = {
      'formulaBar.argument.sumRange': 'zakres sumy',
      'formulaBar.argument.rangeNumber': '{n}. zakres',
      'formulaBar.argument.conditionNumber': '{n}. warunek',
    };
    const t: EditorTranslate = (key, params) => words[key]!.replace('{n}', String(params?.['n']));
    expect(hint('=SUMIFS(', t).args).toEqual([
      'zakres sumy',
      '1. zakres',
      '1. warunek',
      '[2. zakres]',
      '[2. warunek]',
      '…',
    ]);
  });

  test('isolates a phrase that reads from right to left, so the arguments keep their order', () => {
    expect(hint('=SUMIF(', () => 'نطاق').args).toEqual([
      '\u2068نطاق\u2069',
      '\u2068نطاق\u2069',
      '[\u2068نطاق\u2069]',
    ]);
  });
});
