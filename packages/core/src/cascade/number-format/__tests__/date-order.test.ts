// The day, month, and year order that a number format code states (`numericDateOrder`), for the
// codes of `x:numFmt/@formatCode` (ECMA-376 Part 1, 18.8.30 and 18.8.31).

import { describe, expect, test } from 'bun:test';
import { hasBareLetters, numericDateOrder } from '../date-order.ts';
import { MAX_CODE_LENGTH } from '../../../store/number-format/parse.ts';

describe('numericDateOrder', () => {
  test('a code with a numeric day and month states their order', () => {
    for (const [code, order] of [
      ['dd/mm/yyyy', 'dmy'],
      ['d/m/yy', 'dmy'],
      ['DD/MM/YYYY', 'dmy'],
      ['mm/dd/yyyy', 'mdy'],
      ['yyyy\\-mm\\-dd', 'ymd'],
      ['dd/mm', 'dm'],
      ['ddmmyyyy', 'dmy'],
      ['dd/mm/yyyy;@', 'dmy'],
      ['[$-809]dd/mm/yyyy;@', 'dmy'],
      ['[Red]dd\\/mm\\/yyyy', 'dmy'],
      ['dd"/"mm"/"yyyy', 'dmy'],
      ['"month "dd/mm/yyyy', 'dmy'],
      ['ddd dd/mm/yyyy', 'dmy'],
      // The `mm` after `hh` or before `ss` is the minutes.
      ['dd/mm/yyyy hh:mm', 'dmy'],
      ['hh:mm dd/mm/yyyy', 'dmy'],
      ['mm:ss dd/mm/yyyy', 'dmy'],
      ['[<1]hh:mm;dd/mm/yyyy', 'dmy'],
      // Text in quotes or after a backslash is not a year.
      ['"Due "dd/mm', 'dm'],
      ['dd/mm "at" hh:mm', 'dm'],
      ['dd/mm hh:mm AM/PM', 'dm'],
      ['dd" of "mm', 'dm'],
      ['\\e dd/mm', 'dm'],
      ['[$e-809]dd/mm', 'dm'],
      ['m"月"d"日"', 'md'],
      ['d"日"m"月"', 'dm'],
      // With a year, the letters outside quotes do not matter.
      ['d日m月yyyy年', 'dmy'],
    ] as const)
      expect([code, numericDateOrder(code)?.order]).toEqual([code, order]);
  });

  test('a code that does not show both as numbers states no order', () => {
    for (const code of [
      'General',
      '0.00',
      '@',
      '',
      'hh:mm',
      'mm:ss',
      '[h]:mm',
      'mm/yyyy',
      'yyyy',
      'd-mmm-yy',
      'dd mmmm yyyy',
      '[$-F800]dddd, mmmm dd, yyyy',
      '"dd/mm/yyyy"',
      // The year of another calendar stays text, so its place is not known.
      '[$-404]e/m/d',
      'd/m/bb',
      'dd/mm/E',
      '"e"e/m/d',
      'B2dd/mm',
      // A letter outside quotes can be such a year.
      'd日m月',
    ])
      expect([code, numericDateOrder(code)]).toEqual([code, undefined]);
  });

  test('a code that is not clear, or that does not parse, states no order', () => {
    for (const code of [
      '[<46000]dd/mm/yyyy;mm/dd/yyyy',
      'dd/mm/yyyy (mm/dd)',
      'dd/mm/yyyy"',
      `dd/mm/yyyy${' '.repeat(MAX_CODE_LENGTH)}`,
    ])
      expect([code, numericDateOrder(code)]).toEqual([code, undefined]);
  });

  test('the separator and the width of the year', () => {
    expect(numericDateOrder('dd.mm.yyyy')).toEqual({ order: 'dmy', dot: true, shortYear: false });
    expect(numericDateOrder('d. m. yy')).toEqual({ order: 'dmy', dot: true, shortYear: true });
    expect(numericDateOrder('dd/mm.yyyy')?.dot).toBe(false);
    expect(numericDateOrder('dd/mm/yyyy hh.mm')?.dot).toBe(false);
  });

  test('quotes, brackets, and escapes hide a letter, also inside each other', () => {
    for (const [code, order] of [
      ['"[e"dd/mm', 'dm'],
      ['"e]"dd/mm', 'dm'],
      ['[$"e]dd/mm', 'dm'],
      ['[$[e]dd/mm', 'dm'],
      ['\\"dd/mm\\"', 'dm'],
      ['\\[dd/mm\\]', 'dm'],
      ['_"dd/mm*"', 'dm'],
      ['\\\\dd/mm', 'dm'],
      ['""dd/mm""', 'dm'],
      ['dd/mm\\', 'dm'],
      // The letter is outside the quotes, the brackets, or the escape.
      ['""e""dd/mm', undefined],
      ['[$x]edd/mm', undefined],
      ['\\"e\\"dd/mm', undefined],
      ['\\[e\\]dd/mm', undefined],
      ['\\\\edd/mm', undefined],
      ['_ee dd/mm', undefined],
    ] as const)
      expect([code, numericDateOrder(code)?.order]).toEqual([code, order]);
  });

  test('a partial code states no order', () => {
    for (const code of ['dd/mm"', 'dd/mm"e', 'dd/mm[', 'dd/mm[$e', '"dd/mm', '[dd/mm', '"e"dd/mm"'])
      expect([code, numericDateOrder(code)]).toEqual([code, undefined]);
  });

  test('the search for a letter takes linear time in a long code', () => {
    // The parser refuses a code over `MAX_CODE_LENGTH`, so this calls the search itself. A search
    // that starts again at each open mark needs minutes for one of these codes.
    const n = 1_000_000;
    for (const [code, letters] of [
      ['['.repeat(n), false],
      ['"'.repeat(n + 1), false],
      ['[$'.repeat(n), false],
      ['"'.repeat(n) + '[e', true],
      ['[]'.repeat(n), false],
      ['""'.repeat(n) + 'e', true],
      ['\\e'.repeat(n), false],
      ['_e*e'.repeat(n), false],
      ['a/'.repeat(n), true],
      ['AM/PM'.repeat(n), false],
      ['d'.repeat(n) + '[' + 'm'.repeat(n), false],
    ] as const)
      expect(hasBareLetters(code)).toBe(letters);
  });
});
