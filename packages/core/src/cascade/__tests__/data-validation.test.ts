// The checked subset of data validation (`x:dataValidation`, `CT_DataValidation`, ECMA-376
// Part 1, 18.3.1.32, with `x:formula1`, 18.3.1.44, and `x:formula2`, 18.3.1.45): which rules are
// read, which values each rule excludes, and how much of a hostile file is read.

import { describe, expect, test } from 'bun:test';
import { buildXlsx } from '../../../../../scripts/fixtures/builder.ts';
import { readXlsx, xmlPartOf, type CellInput } from '../../store/index.ts';
import {
  enteredValue,
  MAX_LIST_CHARS,
  MAX_VALIDATION_RANGES,
  ruleExcludes,
  sheetValidations,
} from '../data-validation.ts';

function root(rules: string) {
  const read = readXlsx(
    buildXlsx({
      sheets: [{ name: 'S', rows: '', afterMerges: `<dataValidations>${rules}</dataValidations>` }],
    })
  );
  if (!read.ok) throw new Error('read');
  return xmlPartOf(read.pkg, '/xl/worksheets/sheet1.xml')!.root;
}

const rule = (attrs: string, f1: string, f2?: string) =>
  `<dataValidation showErrorMessage="1" sqref="A1" ${attrs}><formula1>${f1}</formula1>` +
  `${f2 === undefined ? '' : `<formula2>${f2}</formula2>`}</dataValidation>`;

const num = (value: number): CellInput => ({ type: 'number', value });
const text = (value: string): CellInput => ({ type: 'string', value });
const EMPTY: CellInput = { type: 'empty' };

/** A reader of list items for the numbers and booleans of these cases. */
const readItem = (t: string): CellInput[] =>
  t === 'TRUE'
    ? [{ type: 'boolean', value: true }]
    : t === '10%'
      ? [num(0.1)]
      : t.trim() !== '' && Number.isFinite(Number(t))
        ? [num(Number(t))]
        : [text(t)];

/** The check of the one rule of `xml`, or undefined when the rule is not checked. */
function check(xml: string) {
  const rules = sheetValidations(root(xml));
  return rules.length === 0
    ? undefined
    : (value: CellInput) => ruleExcludes(rules[0]!, enteredValue(value, readItem), readItem);
}

describe('the rules that are read', () => {
  test.each([
    ['no alert', '<dataValidation type="whole" sqref="A1"><formula1>1</formula1></dataValidation>'],
    ['a warning', rule('type="whole" operator="equal" errorStyle="warning"', '1')],
    ['an information alert', rule('type="whole" operator="equal" errorStyle="information"', '1')],
    ['no type', rule('', '1')],
    ['a custom rule', rule('type="custom"', 'A1&gt;0')],
    ['a date rule', rule('type="date" operator="greaterThan"', '45000')],
    ['a text length', rule('type="textLength" operator="lessThan"', '5')],
    ['a list from cells', rule('type="list"', '$D$1:$D$3')],
    ['a list from a name', rule('type="list"', 'Shifts')],
    ['a computed list', rule('type="list"', '"a,b"&amp;",c"')],
    ['a list with no item', rule('type="list"', '" , "')],
    ['a reference operand', rule('type="decimal" operator="lessThan"', 'B1')],
    ['a computed operand', rule('type="decimal" operator="lessThan"', '1+1')],
    ['a text operand', rule('type="decimal" operator="lessThan"', '"5"')],
    ['an unknown operator', rule('type="decimal" operator="near"', '5')],
    ['one end only', rule('type="decimal"', '5')],
    ['a computed end', rule('type="decimal"', '5', 'B1')],
    ['ends in the wrong order', rule('type="decimal"', '9', '1')],
    ['an unreadable flag', rule('type="decimal" operator="equal" allowBlank="maybe"', '1')],
    [
      'an unreadable range',
      '<dataValidation type="whole" operator="equal" showErrorMessage="1" sqref="A1:"><formula1>1</formula1></dataValidation>',
    ],
    [
      'a wrapped rule',
      `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Fallback>${rule('type="whole" operator="equal"', '1')}</mc:Fallback></mc:AlternateContent>`,
    ],
  ])('%s is not checked', (_name, xml) => {
    expect(sheetValidations(root(xml))).toEqual([]);
  });

  test('one element is read once, and a new element is read again', () => {
    const a = root(rule('type="whole" operator="equal"', '1'));
    expect(sheetValidations(a)).toBe(sheetValidations({ ...a }));
    expect(sheetValidations(root(rule('type="whole" operator="equal"', '2')))[0]!.test).toEqual({
      kind: 'whole',
      operator: 'equal',
      a: 2,
      b: 2,
    });
  });

  test('the error text and the operands are decoded', () => {
    const [read] = sheetValidations(
      root(rule('type="list" error="a_x000A_b"', '"say ""hi"",_x0041_"'))
    );
    expect(read!.error).toBe('a\nb');
    expect(read!.test).toEqual({ kind: 'list', items: ['say "hi"', 'A'] });
  });
});

describe('the values that a rule excludes', () => {
  test.each([
    ['between', '1', '3', [1, 2, 3], [0.5, 3.5]],
    ['notBetween', '1', '3', [0, 1, 3, 4], [1.5, 2]],
    ['equal', '2', undefined, [2], [1]],
    ['notEqual', '2', undefined, [1], [2]],
    ['lessThan', '2', undefined, [1], [2, 3]],
    ['lessThanOrEqual', '2', undefined, [1, 2], [3]],
    ['greaterThan', '-2', undefined, [0], [-2, -3]],
    ['greaterThanOrEqual', '1E1', undefined, [10, 11], [9]],
  ] as const)('decimal %s', (operator, a, b, good, bad) => {
    const excludes = check(rule(`type="decimal" operator="${operator}"`, a, b))!;
    for (const n of good) expect(excludes(num(n))).toBe(false);
    for (const n of bad) expect(excludes(num(n))).toBe(true);
  });

  test('between is the default operator', () => {
    const excludes = check(rule('type="whole"', '1', '3'))!;
    expect(excludes(num(2))).toBe(false);
    expect(excludes(num(4))).toBe(true);
  });

  test('whole excludes a fraction, and a number rule excludes words and booleans', () => {
    const excludes = check(rule('type="whole" operator="greaterThan"', '0'))!;
    expect(excludes(num(2))).toBe(false);
    expect(excludes(num(2.5))).toBe(true);
    for (const t of ['two', '#N/A', 'TRUE', '2 kg']) expect(excludes(text(t))).toBe(true);
    expect(excludes({ type: 'boolean', value: true })).toBe(true);
  });

  test('text that reads as a number is checked as that number', () => {
    const excludes = check(rule('type="whole" operator="greaterThan"', '0'))!;
    expect(excludes(text('2'))).toBe(false);
    for (const t of ['-2', '2.5']) expect(excludes(text(t))).toBe(true);
    const list = check(rule('type="list"', '"1,2.50"'))!;
    for (const t of ['1', '1.0', '2.5']) expect(list(text(t))).toBe(false);
    expect(list(text('3'))).toBe(true);
  });

  test('a formula and an ISO date are not checked', () => {
    for (const xml of [rule('type="whole" operator="equal"', '1'), rule('type="list"', '"a"')]) {
      expect(check(xml)!({ type: 'formula', text: '9' })).toBe(false);
      expect(check(xml)!({ type: 'date', iso: '2026-01-01' })).toBe(false);
    }
  });

  test('the letter case and the spaces around a list text do not count', () => {
    const excludes = check(rule('type="list"', '"Early, Late,Night shift"'))!;
    for (const t of ['Early', 'early', 'LATE', ' Late ', 'night shift'])
      expect(excludes(text(t))).toBe(false);
    for (const t of ['Lunch', 'Nightshift', 'Night  shift', 'Early, Late', '#N/A'])
      expect(excludes(text(t))).toBe(true);
    expect(excludes(num(1))).toBe(true);
  });

  test('a list item matches the number or the boolean that it reads as', () => {
    const excludes = check(rule('type="list"', '"1, 2.50,10%,TRUE"'))!;
    for (const n of [1, 2.5, 0.1]) expect(excludes(num(n))).toBe(false);
    expect(excludes(num(3))).toBe(true);
    expect(excludes({ type: 'boolean', value: true })).toBe(false);
    expect(excludes({ type: 'boolean', value: false })).toBe(true);
  });

  test('allowBlank decides an empty value, and empty text is never stricter', () => {
    for (const [type, f] of [
      ['type="list"', '"a,b"'],
      ['type="decimal" operator="greaterThan"', '0'],
    ] as const) {
      const strict = check(rule(type, f))!;
      expect([strict(EMPTY), strict(text(''))]).toEqual([true, true]);
      const loose = check(rule(`${type} allowBlank="1"`, f))!;
      expect([loose(EMPTY), loose(text(''))]).toEqual([false, false]);
    }
  });
});

describe('the work for a hostile file', () => {
  const LONG = 'x'.repeat(8_000);

  test('the list limit counts decoded UTF-16 units, including the quotes', () => {
    // x:formula1 (ST_Formula, ECMA-376 Part 1, 18.3.1.44). The escape decodes to one
    // unit. Each supplementary character uses two. The quotes and comma add three.
    const items = `_x0041_,${'\u{1F350}'.repeat(4094)}`;
    const within = check(rule('type="list"', `"${items}"`))!;
    expect(within(text('A'))).toBe(false);
    expect(within(text('B'))).toBe(true);
    expect(check(rule('type="list"', `"${items}b"`))).toBeUndefined();
  });

  test('spaces before a numeric bound count toward the same 8192-unit limit', () => {
    const limit = (spaces: number) => rule('type="whole"', ' '.repeat(spaces) + '5', '9');
    const within = check(limit(8191))!;
    expect(within(num(5))).toBe(false);
    expect(within(num(4))).toBe(true);
    expect(check(limit(8192))).toBeUndefined();
  });

  test('different lists share one text budget, and a rule past it is not checked', () => {
    const lists = Array.from({ length: 60 }, (_, i) => rule('type="list"', `"${i},${LONG}"`));
    const rules = sheetValidations(
      root(lists.join('') + rule('type="whole" operator="equal"', '1'))
    );
    const read = rules.filter((r) => r.test.kind === 'list').length;
    expect(read).toBe(Math.floor(MAX_LIST_CHARS / (LONG.length + 4)));
    // The rules with no list text stay checked.
    expect(rules.at(-1)!.test.kind).toBe('whole');
  });

  test('one text in many rules counts once, and gives one list', () => {
    const rules = sheetValidations(root(rule('type="list"', `"a,${LONG}"`).repeat(200)));
    expect(rules.length).toBe(200);
    expect(new Set(rules.map((r) => r.test)).size).toBe(1);
  });

  test('all rules share one range budget', () => {
    const many = Array.from({ length: 512 }, () => 'A1').join(' ');
    const xml = rule('type="whole" operator="equal"', '1').replace('sqref="A1"', `sqref="${many}"`);
    const rules = sheetValidations(root(xml.repeat(200)));
    expect(rules.length).toBe(MAX_VALIDATION_RANGES / 512);
  });

  test('the items of many different lists are read once for one reader', () => {
    const lists = Array.from({ length: 300 }, (_, i) => rule('type="list"', `"${i},b,c"`));
    const rules = sheetValidations(root(lists.join('')));
    let reads = 0;
    const counted = (t: string) => {
      reads += 1;
      return readItem(t);
    };
    const pass = (value: CellInput) => {
      const entered = enteredValue(value, counted);
      return rules.filter((r) => ruleExcludes(r, entered, counted)).length;
    };
    expect(pass(text('b'))).toBe(0);
    // One read of the value, and one of each item.
    expect(reads).toBe(1 + 300 * 3);
    reads = 0;
    expect([pass(text('7')), pass(num(7)), pass(text('no'))]).toEqual([299, 299, 300]);
    expect(reads).toBe(2);
    // A new reader, as after a change of the locale, reads the items again.
    expect(ruleExcludes(rules[7]!, enteredValue(num(7), readItem), () => [])).toBe(true);
    // Cells with other date orders use other readers in turn. Each one keeps its own items.
    const other = (t: string) => counted(t).map((i) => (i.type === 'number' ? num(-i.value) : i));
    reads = 0;
    for (let i = 0; i < 5; i += 1) {
      expect(ruleExcludes(rules[7]!, enteredValue(num(7), counted), counted)).toBe(false);
      expect(ruleExcludes(rules[7]!, enteredValue(num(7), other), other)).toBe(true);
    }
    expect(reads).toBe(3);
  });
});
