/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Calculation with x:calcPr/@fullPrecision (CT_CalcPr, ECMA-376 Part 1, 18.2.2). Each expected
// amount is a decimal sum that a reader can check by hand. The first case is the example of
// 18.2.2. No expected value comes from the code under test.
import { describe, expect, test } from 'bun:test';
import type { WorkbookOp } from '@xlsx-editor.dev/core/store';
import { c, row } from '../../../../../scripts/fixtures/builder.ts';
import { undo, writerOf } from '../../workbook-results/__tests__/results-fixtures';
import { saveWorkbookCopy } from '../../workbook-save/save-copy';
import { capture, open } from '../../workbook-source/__tests__/fixtures';
import { readableRevision } from '../../workbook-writer/reader';
import { GraphBudget } from '../budget';
import type { Released } from '../committed-ops';
import { ConnectedCalculation } from '../connected';
import { displayRule, displayedNumber } from '../displayed-precision';
import { book, current, finish, money, REFUSED, workbook } from './displayed-fixtures';

const CURRENCY = '"$"#,##0.00';
function stored(bytes: Uint8Array, last: number) {
  const page = readableRevision(writerOf(bytes).view()!, undefined).cells(
    0,
    { r0: 0, c0: 0, r1: 0, c1: last },
    { row: 0, col: 0 },
    last + 1,
    4096
  );
  if (typeof page === 'string') throw Error(page);
  return page.cells.map((cell) => (cell.value?.kind === 'number' ? cell.value.value : undefined));
}

describe('the calculation of a workbook', () => {
  const amounts = row(1, [
    money('A1', 10.005),
    money('B1', 10.005),
    money('C1', 999, 'A1+B1'),
    money('D1', 999, 'C1*2'),
    money('E1', 999, 'SUM(A1:B1)'),
  ]);
  test('the standard example uses the displayed inputs and keeps the stored inputs', () => {
    const b = book(workbook(amounts, [CURRENCY]));
    expect(b.run()).toMatchObject({ ok: true, diagnostic: null, counts: { current: 3 } });
    // 10.01 + 10.01 = 20.02, then 20.02 * 2 = 40.04.
    expect([2, 3, 4].map((col) => b.value(col))).toMatchObject([20.02, 40.04, 20.02].map(current));
    const saved = saveWorkbookCopy(b.writer, b.ledger, { kind: 'plain', unattended: false });
    if (!saved.ok) throw Error('no saved copy');
    expect(saved).toMatchObject({ caches: 'current', incomplete: false });
    expect(stored(saved.bytes, 4)).toEqual([10.005, 10.005, 20.02, 40.04, 20.02]);
    // The setting and the inputs survive, so a new session gives the same amounts.
    const again = book(saved.bytes);
    expect(again.run()).toMatchObject({ ok: true, counts: { current: 3 } });
    expect(again.value(3)).toMatchObject(current(40.04));
  });
  test('the same conditional sum rounds separately for each destination', () => {
    // Use displayed inputs for COUNTIF and SUMIF (ECMA-376 Part 1, 18.17.7.55 and
    // 18.17.7.307). Each x:f (CT_CellFormula, 18.3.1.40) saves its own rounded
    // result in x:v (ST_Xstring, 18.3.1.96) when fullPrecision is false.
    const sum = 'SUMIF(A1:B1,">10")';
    const rows = row(1, [
      money('A1', 10.005),
      money('B1', 10.005),
      money('C1', 111, sum),
      c('D1', 222, { s: 2, f: sum }),
      money('E1', 333, 'C1+D1'),
      money('F1', 444, 'COUNTIF(A1:B1,">10")'),
      money('G1', 555, 'SUMIF(C1:D1,">20")'),
    ]);
    const b = book(workbook(rows, ['0.00', '0']));
    const columns = [2, 3, 4, 5, 6];
    function check(first: number, expected: number[]) {
      expect(b.run()).toMatchObject({ ok: true, counts: { current: 5 } });
      expect(columns.map(b.value)).toMatchObject(expected.map(current));
      const saved = saveWorkbookCopy(b.writer, b.ledger, { kind: 'plain', unattended: false });
      if (!saved.ok) throw Error('no saved copy');
      expect(saved).toMatchObject({ caches: 'current', incomplete: false });
      expect(stored(saved.bytes, 6)).toEqual([first, 10.005, ...expected]);
      const again = book(saved.bytes);
      expect(again.ledger.published()).toBeNull();
      expect(again.run()).toMatchObject({ ok: true, counts: { current: 5 } });
      expect(columns.map(again.value)).toMatchObject(expected.map(current));
    }
    // Only the amount in C1 exceeds 20. D1 rounds the same sum to a whole number.
    const original = [20.02, 20, 40.02, 2, 20.02];
    check(10.005, original);
    b.set('A1', 10.004);
    check(10.004, [10.01, 10, 20.01, 1, 0]);
    undo(b.writer);
    check(10.005, original);
  });
  test('the default and an explicit true use the stored inputs', () => {
    for (const precision of ['', '1', 'true', ' 1 ']) {
      const b = book(workbook(amounts, [CURRENCY], precision));
      expect(b.run()).toMatchObject({ ok: true, counts: { current: 3 } });
      expect([2, 3].map((col) => b.value(col))).toMatchObject([20.01, 40.02].map(current));
    }
    expect(book(workbook(amounts, [CURRENCY], 'on')).run()).toEqual({
      ok: false,
      code: 'settings-conflict',
    });
  });
  test('a result rounds before its reader uses it', () => {
    // 1.00 / 3 = 0.33, then 0.33 * 3 = 0.99. Full precision gives 1.
    const rows = row(1, [money('A1', 1), money('B1', 0, 'A1/3'), money('C1', 0, 'B1*3')]);
    const b = book(workbook(rows, ['0.00', '0']));
    expect(b.run().ok).toBe(true);
    expect([1, 2].map((col) => b.value(col))).toMatchObject([0.33, 0.99].map(current));
  });
  test('an edit and its undo recalculate the readers only', () => {
    const rows = row(1, [
      money('A1', 1.114),
      money('B1', 0, 'A1*2'),
      money('C1', 0, 'B1+1'),
      money('D1', 0, '2+2'),
    ]);
    const b = book(workbook(rows, ['0.00']));
    expect(b.run()).toMatchObject({ ok: true, counts: { evaluations: 3 } });
    expect(b.value(2)).toMatchObject(current(3.22));
    b.set('A1', 1.115);
    expect(b.run()).toMatchObject({ ok: true, counts: { evaluations: 2, reused: 1 } });
    // 1.12 * 2 = 2.24, and 2.24 + 1 = 3.24.
    expect([1, 2].map((col) => b.value(col))).toMatchObject([2.24, 3.24].map(current));
    undo(b.writer);
    expect(b.run().ok).toBe(true);
    expect(b.value(2)).toMatchObject(current(3.22));
  });
  test('an unverified displayed value publishes nothing, and a correct input recovers', () => {
    const rows = row(1, [money('A1', 2.5), money('B1', 0, 'A1*1.15')]);
    const b = book(workbook(rows, ['0.00']));
    expect(b.run().ok).toBe(true);
    const proof = b.ledger.published();
    // 1.3 * 1.15 is 1.4949999999999999 as a double: 1.49 or 1.50.
    b.set('A1', 1.3);
    expect(b.run()).toEqual(REFUSED);
    expect(b.run()).toEqual(REFUSED);
    expect(b.ledger.published()).toBe(proof);
    b.set('A1', 2);
    expect(b.run()).toMatchObject({ ok: true });
    expect(b.value(1)).toMatchObject(current(2.3));
  });
  test('a number in an unverified format stops the run only when a formula reads it', () => {
    for (const code of ['General', '0%', '0.0,', '0.00E+00', '# ?/?', 'yyyy-mm-dd', '[>1]0.00;0'])
      for (const [text, ok] of [
        ['SUM(A1:B1)', false],
        ['B1*2', true],
      ] as const) {
        const rows = row(1, [c('A1', 2, { s: 2 }), money('B1', 3), money('C1', 0, text)]);
        expect([code, book(workbook(rows, ['0.00', code])).run().ok]).toEqual([code, ok]);
      }
    // The result of a formula needs a verified format too.
    const rows = row(1, [money('A1', 2), c('B1', 0, { f: 'A1*2' })]);
    expect(book(workbook(rows, ['0.00'])).run()).toEqual(REFUSED);
  });
  // The digit placeholders of 18.8.31: `#` shows no insignificant zero, and `?` shows a space.
  const EMPTY_ZEROS = ['#', '#,###', '#.##', '??', '?.??', '"$"#,###', '$#,###', '#,###_);(#,###)'];
  test('an input that shows no digit stops the run', () => {
    const read = (value: number, code: string) => {
      const rows = row(1, [money('A1', value), c('B1', 0, { s: 2, f: 'A1+1' })]);
      const b = book(workbook(rows, [code, '0.00']));
      return [b.run(), b.ledger.published()];
    };
    for (const code of EMPTY_ZEROS)
      for (const value of [0, 0.004, -0.004])
        expect([code, value, ...read(value, code)]).toEqual([code, value, REFUSED, null]);
    // The sign shows alone, like the dash of a zero.
    expect(read(-0.4, '#;-#;"-"')).toEqual([REFUSED, null]);
    expect(read(-0.4, '0;-#;0')).toEqual([REFUSED, null]);
  });
  test('a result that shows no digit stops the run', () => {
    for (const code of EMPTY_ZEROS)
      for (const text of ['A1-5', 'A1-4.996', 'A1-5.004']) {
        const rows = row(1, [c('A1', 5, { s: 2 }), money('B1', 7, text)]);
        const b = book(workbook(rows, [code, '0.00']));
        expect([code, text, b.run(), b.ledger.published()]).toEqual([code, text, REFUSED, null]);
        expect(b.value(1)).toEqual({ state: 'stored' });
      }
  });
  test('a zero with a digit, and another number in each format, keep their values', () => {
    for (const [code, value, shown] of [
      ['#,##0', 0, 0],
      ['#,##0', 0.4, 0],
      ['#,##0', -0.4, 0],
      ['#.00', 0.004, 0],
      ['#.0#', -0.004, 0],
      ['0.##', 0, 0],
      ['0.??', -0.004, 0],
      ['?0', 0, 0],
      ['$#,##0;($#,##0)', -0.4, 0],
      // Each section decides for its own numbers.
      ['0;-#', 0.4, 0],
      ['#;-0;0', -0.4, 0],
      ['#;-#;0', 0, 0],
      // The digits that round away from zero show in every format.
      ['#', 0.5, 1],
      ['#;-#;"-"', -0.5, -1],
      ['#,###', 1234.4, 1234],
      ['#.##', 0.005, 0.01],
      ['??', -12, -12],
      ['$#,###', 1, 1],
    ] as const) {
      const rows = row(1, [
        money('A1', value),
        c('B1', 0, { s: 2, f: 'A1+1' }),
        money('C1', 9, 'A1'),
      ]);
      const b = book(workbook(rows, [code, '0.00']));
      expect([code, value, b.run().ok]).toEqual([code, value, true]);
      expect([1, 2].map((col) => b.value(col))).toMatchObject([shown + 1, shown].map(current));
    }
  });
  test('a refused run is not a cancellation, and each cell keeps its state', () => {
    const rows = row(1, [money('A1', 5), money('B1', 7, 'A1-4'), money('C1', 8, 'A1+1')]);
    const b = book(workbook(rows, ['#,###']));
    b.set('A1', 4);
    const before = b.ledger.status();
    expect(b.value(1)).toEqual({ state: 'stale', previous: null });
    expect(b.run()).toEqual(REFUSED);
    expect(b.ledger.status()).toEqual(before);
    expect(b.value(1)).toEqual({ state: 'stale', previous: null });
    expect(b.ledger.counters()).toMatchObject({ runs: 1, rejected: 1, cancelled: 0 });
    b.set('A1', 6);
    expect(b.run().ok).toBe(true);
    b.set('A1', 4);
    expect(b.run()).toEqual(REFUSED);
    expect(b.value(1)).toEqual({ state: 'stale', previous: { kind: 'number', value: 2 } });
  });
  test('text, logical values, errors and empty cells keep their values', () => {
    const rows = row(1, [
      c('A1', 'ab', { t: 'str' }),
      c('B1', 1, { t: 'b' }),
      c('C1', '#N/A', { t: 'e' }),
      c('D1', '', { t: 'str', f: 'A1&"c"' }),
      money('E1', 0, 'IF(B1,F1+4,0)'),
      c('G1', '', { t: 'e', f: 'C1+1' }),
    ]);
    const b = book(workbook(rows, ['0.00']));
    expect(b.run()).toMatchObject({ ok: true, counts: { current: 3, errors: 1 } });
    expect(b.value(3)).toMatchObject({ value: { kind: 'string', text: 'abc' } });
    expect(b.value(4)).toMatchObject(current(4));
    expect(b.value(6)).toMatchObject({ value: { kind: 'error', code: '#N/A' } });
    const labelled = row(1, [c('A1', 'ab', { t: 'str', s: 2 }), c('B1', '', { f: 'A1&"c"' })]);
    expect(book(workbook(labelled, ['0.00', '0;-0;0;"item "@'])).run()).toEqual(REFUSED);
  });
  test('a rule that can select another number format stops the run', () => {
    const rows = row(1, [money('A1', 1.25), money('B1', 0, 'A1*2')]);
    const numFmt = '<numFmt numFmtId="165" formatCode="0"/>';
    const x14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
    const rule = (type: string) =>
      `<conditionalFormatting sqref="A1"><cfRule type="dataBar" priority="1">${type}</cfRule></conditionalFormatting>`;
    for (const extra of [
      { dxfs: [`<dxf>${numFmt}</dxf>`] },
      { sheet: { ext: `<ext uri="urn:rules" xmlns:r="${x14}"><r:dxf>${numFmt}</r:dxf></ext>` } },
      { sheet: { afterMerges: rule('<dataBar showValue="0"/>') } },
      { sheet: { ext: `<ext uri="urn:rules" xmlns:r="${x14}"><r:iconSet showValue="0"/></ext>` } },
      { dxfs: ['<dxf><font><sz val="20"/></font></dxf>'] },
    ])
      expect(book(workbook(rows, ['0.00'], '0', extra)).run()).toEqual(REFUSED);
    const bold = {
      dxfs: ['<dxf><font><b/></font></dxf>'],
      sheet: { afterMerges: rule('<dataBar/>') },
    };
    expect(book(workbook(rows, ['0.00'], '0', bold)).run().ok).toBe(true);
  });
});

test('a number format change recalculates its readers and its own formula', () => {
  const rows = row(1, [
    money('A1', 2.345),
    money('B1', 0, 'A1*2'),
    money('C1', 0, 'B1+1'),
    money('D1', 0, '2+2'),
  ]);
  const { store, snapshot } = open(workbook(rows, ['0.00', '0.0']));
  const engine = new ConnectedCalculation();
  const events: Released[] = [];
  store.subscribe((change) =>
    events.push({
      fromRevision: change.fromRevision + 1,
      toRevision: change.toRevision + 1,
      change,
    })
  );
  const run = (view = capture(store)) => {
    const at = { revision: store.revision + 1, storeRevision: store.revision, snapshot: view };
    const frame = finish(engine.synchronize(at, events.splice(0), new GraphBudget()));
    const candidate = finish(engine.prepare(frame, {}, new GraphBudget()));
    expect(finish(engine.commit(candidate, new GraphBudget(), () => true))).toBe(true);
    return [1, 2, 3].map((col) => engine.outcome({ sheet: 'Inputs', row: 0, col }));
  };
  const numbers = (...values: number[]) =>
    values.map((value) => ({ kind: 'number' as const, value }));
  const format = (ref: string, code: string): WorkbookOp => ({
    op: 'applyFormat',
    sheet: 'Inputs',
    ref,
    patch: { numberFormat: { code } },
  });
  const apply = (op: WorkbookOp) => {
    const done = store.transact([op]);
    if (!done.ok) throw Error(JSON.stringify(done));
  };
  // 2.35 * 2 = 4.70.
  expect(run(snapshot)).toEqual(numbers(4.7, 5.7, 4));
  // 2.3 * 2 = 4.60.
  apply(format('A1', '0.0'));
  expect(run()).toEqual(numbers(4.6, 5.6, 4));
  // 4.6 shows as 5, and 5 + 1 = 6.
  apply(format('B1', '0'));
  expect(run()).toEqual(numbers(5, 6, 4));
  store.undo();
  expect(run()).toEqual(numbers(4.6, 5.6, 4));
  store.undo();
  expect(run()).toEqual(numbers(4.7, 5.7, 4));
});

describe('number format codes', () => {
  type Places = number | undefined;
  const rule = (...[positive, negative, zero, text]: [Places, Places?, Places?, boolean?]) => ({
    positive,
    negative: negative ?? positive,
    zero: zero ?? positive,
    text: text ?? true,
  });
  const places = (code: string) => {
    const { positive, negative, zero, text } = displayRule(code);
    return {
      positive: positive?.decimals,
      negative: negative?.decimals,
      zero: zero?.decimals,
      text,
    };
  };
  test('a fixed count of decimal places', () => {
    for (const [code, count] of [
      ['0', 0],
      ['#,##0', 0],
      ['0.00', 2],
      ['#.##', 2],
      ['.00', 2],
      ['#,##0.0?', 2],
      ['"$"#,##0.00', 2],
      ['[$€-407] #,##0.00', 2],
      ['[Red]0.000', 3],
      ['#,##0.00;(#,##0.00)', 2],
      ['#,##0.00_);[Red](#,##0.00)', 2],
      ['#,##0.00;[Red]-#,##0.00', 2],
      ['[$kr.-406] #,##0.00', 2],
      ['0.00" DR"', 2],
    ] as const)
      expect([code, places(code)]).toEqual([code, rule(count)]);
    expect(places('0.0;-0.00')).toEqual(rule(1, 2, 1));
  });
  test('a code that hides or changes the number has no verified value', () => {
    const none = { positive: undefined, negative: undefined, zero: undefined };
    for (const code of [
      'General',
      '@',
      '0%',
      '0,',
      '0.0,,',
      '0E+0',
      '# ?/8',
      'h:mm',
      '000-0000',
      '0"5"',
      '"5"0',
      '0*-',
      '',
      '[>=1]0.00;0',
      '0.0.0',
      '"open',
      '0;-0;0;@;0',
      '0'.repeat(256),
    ])
      expect([code, displayRule(code)]).toMatchObject([code, none]);
    // A sign in the positive section, or no sign in the negative one.
    expect(displayRule('-0.00').positive).toBeUndefined();
    expect(places('0.00;0.00')).toEqual({ ...rule(2), negative: undefined });
    expect(places('0.00;')).toEqual({ ...rule(2), negative: undefined });
  });
  test('a zero that shows as another text has no verified value', () => {
    for (const code of [
      '_("$"* #,##0.00_);_("$"* (#,##0.00);_("$"* "-"??_);_(@_)',
      '0.00;-0.00;"-none"',
      '0.00;-0.00;"none"',
      '0.00;-0.00;-',
      '0.00;-0.00;"-"0.00',
      '0.00;-0.00;',
    ])
      expect([code, places(code)]).toEqual([code, { ...rule(2), zero: undefined }]);
    expect(places('0.00;-0.00;0.0')).toEqual(rule(2, 2, 1));
  });
  test('a literal separator next to the digits has no verified value', () => {
    for (const code of [
      '"."00',
      '\\.00',
      '","0.00',
      '"1."[Red]00',
      '0"."',
      '0.00"."',
      '0[Red]\\,',
      '[$.]00',
      '"\u2019"000',
      '"Rs."0.00',
      '"."* .00',
    ])
      expect([code, displayRule(code).positive]).toEqual([code, undefined]);
    // The mark belongs to a word, and a space separates it from the digits.
    expect(places('"No. "0.00" st."')).toEqual(rule(2));
  });
  test('only a 0 placeholder shows a digit for each number', () => {
    for (const [code, digits] of [
      ['#,##0', [true, true, true]],
      ['#.0', [true, true, true]],
      ['.00', [true, true, true]],
      ['?0', [true, true, true]],
      ['#,###', [false, false, false]],
      ['?.?#', [false, false, false]],
      ['0;-#', [true, false, true]],
      ['#;-0;0.0', [false, true, true]],
      // A literal zero is no digit of the number.
      ['"0"#', [undefined, undefined, undefined]],
    ] as const) {
      const { positive, negative, zero } = displayRule(code);
      const shown = [positive, negative, zero].map((s) => s?.zeroDigit);
      expect([code, shown]).toEqual([code, [...digits]]);
    }
  });
  test('text needs a section that shows only the text', () => {
    for (const [code, text] of [
      ['General', true],
      ['0.00', true],
      ['@', true],
      ['0;-0;0;_(@_)', true],
      ['0;-0;0;"item "@', false],
      ['0;-0;0;', false],
      ['"item "@', false],
    ] as const)
      expect([code, displayRule(code).text]).toEqual([code, text]);
  });
});

test('displayed numbers round a half away from zero and refuse an unclear half', () => {
  for (const [value, places, shown] of [
    [10.005, 2, 10.01],
    [-10.005, 2, -10.01],
    [2.5, 0, 3],
    [-2.5, 0, -3],
    [1.005, 2, 1.01],
    [2.344, 2, 2.34],
    [99.995, 2, 100],
    [0.1 + 0.2, 2, 0.3],
    [-0.001, 2, 0],
    [0, 2, 0],
    [1234567.891, 2, 1234567.89],
    [0.1 + 0.2, 20, undefined],
    [1.3 * 1.15, 2, undefined],
    [2.4999999999999996, 0, undefined],
    [12345678901234.56, 2, undefined],
    [1e20, 2, 1e20],
  ] as const) {
    const result = displayedNumber(value, places);
    expect([value, places, result]).toEqual([value, places, shown]);
    expect(Object.is(result, -0)).toBe(false);
  }
});
