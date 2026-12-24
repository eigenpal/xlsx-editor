// What a formula does with the amounts that it names (`structure/amount-uses.ts`), and the typed keys
// that a conditional sum compares (`structure/typed-keys.ts`). ECMA-376 Part 1, 18.17.2.2 (operators)
// and 18.17.7 (functions).

import { describe, expect, test } from 'bun:test';
import { sheetNameKey, workbookIndex, xmlPartOf } from '../index.ts';
import { sheetIndex } from '../workbook/sheet-index.ts';
import { amountUses } from '../structure/amount-uses.ts';
import { keysDiffer, typedKey } from '../structure/typed-keys.ts';
import { book, label, type Cells } from './structure-filter-helpers.ts';

const BANK = sheetNameKey('Bank');
const ctx = {
  edit: { axis: 'rows', kind: 'delete', at: 2, count: 1 },
  sheet: BANK,
  host: BANK,
  order: new Map([[BANK, 0]]),
} as const;
/** The uses of a formula in D3: each range by its columns and rows, with `+` or `-` when it is sure. */
function uses(text: string) {
  const read = amountUses(text, ctx, { row: 2, col: 3 });
  const amounts = read.uses.flatMap(({ read: { top, bottom, left }, amount, sign, sure, keys }) => {
    if (!amount) return [];
    const name = `${'ABCDEF'[left]}${top + 1}:${bottom + 1}`;
    const own = keys?.length ? ` by ${keys.map((k) => 'ABCDEF'[k]).join()}` : '';
    return [`${sure ? (sign === 1 ? '+' : '-') : '?'}${name}${own}`];
  });
  return [read.rule, ...amounts];
}

describe('the amounts of a formula', () => {
  test.each<[string, readonly string[]]>([
    ['SUM(C2:C3)', ['all', '+C2:3']],
    ['C2+C3', ['all', '+C2:2', '+C3:3']],
    ['-(C2-SUM(C$1:C$5))', ['all', '-C2:2', '+C1:5']],
    ['ROUND(SUM(C2:C3),2)', ['all', '+C2:3']],
    ['SUM(C2:C3)*2', ['all', '?C2:3']],
    ['MAX(C2:C3)', ['all', '?C2:3']],
    ['C3/SUM(C2:C5)', ['all', '?C3:3']],
    ['SUMIF(A$2:A$5,A3,C$2:C$5)', ['own', '?C2:5 by A']],
    ['SUMIF(A$2:A$5,1,C$2:C$5)', ['same', '?C2:5']],
    ['SUMIFS(C$2:C$5,A$2:A$5,A3,B$2:B$5,B3)', ['own', '?C2:5 by A,B']],
    ['SUMPRODUCT((A$2:A$5=A3)*C$2:C$5)', ['own', '?C2:5']],
    ['COUNT(C2:C5)', ['all']],
    ['RANK(C3,C$2:C$5)', ['all']],
    ['IF(C3="","",SUM(C$1:C3))', ['all', '+C1:3']],
  ])('%s', (text, expected) => {
    expect(uses(text)).toEqual([...expected]);
  });

  test('a form that takes some amounts in a way that the text does not show is unclear', () => {
    for (const text of [
      'INDEX(C2:C5,3)',
      'VLOOKUP(A3,A2:C5,3,FALSE)',
      'SUMIF(A$2:A$5,"<"&A3,C$2:C$5)',
      'IF(B3=1,SUM(C2:C5),0)',
      'SUM(C$2:C$5)*B3',
      'SUM(C2:C5',
      'SUM(C2:INDEX(C:C,3))',
    ])
      expect([text, uses(text)[0]]).toEqual([text, 'unclear']);
  });

  test('a long or a deep text has an answer, and never an error', () => {
    for (const text of [
      `${'('.repeat(5000)}C2`,
      `C2${'+C2'.repeat(5000)}`,
      `${'-'.repeat(5000)}C2`,
    ])
      expect(() => uses(text)).not.toThrow();
  });
});

describe('the typed keys', () => {
  const keyOf = (cells: Cells) => {
    const pkg = book(cells).package;
    const sheet = workbookIndex(pkg)!.sheets[0]!;
    const [entry] = sheetIndex(xmlPartOf(pkg, sheet.partName)!).cells.values();
    return typedKey(pkg, entry!);
  };

  test('are numbers and plain texts, and not what a criterion can read in another way', () => {
    expect(keyOf({ A1: 7 })).toBe(7);
    expect(keyOf({ A1: label('Rent ') })).toBe('Rent');
    for (const text of ['7', '>5', '=x', 'Re*', 'R?', 'a~', ' ', '-x'])
      expect([text, keyOf({ A1: label(text) })]).toEqual([text, undefined]);
    expect(keyOf({ A1: 'B1' })).toBeUndefined();
  });

  test('differ only when no usual comparison finds them equal', () => {
    const pairs = (list: readonly (readonly [number | string, number | string])[]) =>
      list.map(([a, b]) => [keysDiffer(a, b), keysDiffer(b, a)]);
    const different = [
      [1, 2],
      ['Rent', 'Food'],
      ['Rent', 'Week 1'],
      ['Week 1', 'Week 12'],
    ] as const;
    expect(pairs(different)).toEqual(different.map(() => [true, true]));
    const doubtful = [
      [0.3, 0.1 + 0.2],
      [1, 'Rent'],
      ['Rent', 'RENT'],
      ['Café', 'Cafe'],
      ['ＡＢ', 'ab'],
      ['e-mail', 'email'],
      ['Straße', 'STRASSE'],
      ['Week 1', 'week 01'],
      ['Jan 5', 'January 5'],
      ['Jan 26', 'Jan 2026'],
      ['Jan 5', 'Jan 5 2026'],
    ] as const;
    expect(pairs(doubtful)).toEqual(doubtful.map(() => [false, false]));
  });
});
