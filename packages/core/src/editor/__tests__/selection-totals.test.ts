// The totals of the selected numbers (`selection-totals.ts`): what counts, what withholds the
// totals, the work of one walk, and the words that the chrome shows. The workbooks are synthetic.

import { afterEach, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { Window } from 'happy-dom';
import {
  buildXlsx,
  c,
  row,
  type FixtureSheet,
  type FixtureWorkbook,
} from '../../../../../scripts/fixtures/builder.ts';
import { EN_US } from '../../cascade/index.ts';
import { readXlsx, workbookIndex } from '../../store/index.ts';
import { workProbeTestRecorder } from '../../store/work-probe.ts';
import { sheetIndexTestRecorder } from '../../store/workbook/sheet-index.ts';
import type { GridSelection } from '../../contracts/index.ts';
import { connectedValues, type ConnectedReader } from '../connected-values.ts';
import type { EditRoute } from '../editing-host.ts';
import { selectionTotalsSlice, selectionTotalsView } from '../chrome-status.ts';
import { createXlsxEditor, type FontSource, type XlsxEditorInstance } from '../index.ts';
import { englishText } from '../english.ts';
import { DecimalSum } from '../decimal-sum.ts';
import { readSqref } from '../selection-ranges.ts';
import {
  MAX_TOTAL_CELLS,
  readSelectionTotals,
  selectionTotals,
  totalText,
} from '../selection-totals.ts';

const fontsDir = join(
  dirname(Bun.resolveSync('@docx-editor.dev/fonts/package.json', import.meta.dir)),
  'assets'
);
const FONTS: FontSource[] = [
  {
    family: 'Carlito',
    bold: false,
    italic: false,
    bytes: new Uint8Array(readFileSync(join(fontsDir, 'Carlito-Regular.ttf'))),
    origin: 'substitute',
  },
];

/** The cell formats of the tests, by index: 1 date, 2 elapsed time, 3 percent, 4 currency. */
const STYLES = {
  numFmts: [
    '<numFmt numFmtId="164" formatCode="yyyy\\-mm\\-dd"/>',
    '<numFmt numFmtId="165" formatCode="[h]:mm"/>',
    '<numFmt numFmtId="166" formatCode="&quot;€&quot;#,##0.00"/>',
  ],
  cellXfs: [164, 165, 10, 166].map(
    (id) =>
      `<xf numFmtId="${id}" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>`
  ),
};

const bytesOf = (sheet: Partial<FixtureSheet>, book: Partial<FixtureWorkbook> = {}) =>
  buildXlsx({ sheets: [{ name: 'S', rows: '', ...sheet }], styles: STYLES, ...book });

function open(sheet: Partial<FixtureSheet>, book: Partial<FixtureWorkbook> = {}) {
  const read = readXlsx(bytesOf(sheet, book));
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  const index = workbookIndex(read.pkg)!;
  return { pkg: read.pkg, index, partName: index.sheets[0]!.partName };
}

/** The selection of an `ST_Sqref` value, its first cell active. */
function selected(sqref: string): GridSelection {
  const ranges = readSqref(sqref);
  const active = ranges[0]!.start;
  const one = { sheetIndex: 0, active, anchor: active, range: ranges[0]! };
  return ranges.length > 1 ? { ...one, ranges, activeRange: 0 } : one;
}

type Opened = ReturnType<typeof open>;
const totals = (o: Opened, sqref: string, resultAt?: ConnectedReader) =>
  readSelectionTotals(o.pkg, o.index, o.partName, selected(sqref), EN_US, resultAt);

/** The sum and the count, or the reason. */
function brief(o: Opened, sqref: string, resultAt?: ConnectedReader) {
  const t = totals(o, sqref, resultAt);
  if (!t) return null;
  return t.kind === 'totals' ? [t.sum, t.count] : t.reason;
}

describe('what counts', () => {
  test('two or more cells with a number give the sum, the average, and the count', () => {
    const o = open({ rows: row(1, [c('A1', 1.5), c('B1', 2)]) + row(4, [c('A4', -0.5)]) });
    expect(totals(o, 'A1:B4')).toEqual({
      kind: 'totals',
      sum: 3,
      average: 1,
      count: 3,
      places: 1,
      percent: false,
      approximate: false,
    });
    expect(brief(o, 'A1:A2')).toEqual([1.5, 1]);
  });

  test('one cell, one merged range, and a selection with no number say nothing', () => {
    const o = open({
      rows: row(1, [c('A1', 5), c('D1', 'text')]) + row(2, [c('D2', '7')]),
      merges: ['A1:B2'],
    });
    expect(totals(o, 'A1')).toBeNull();
    expect(totals(o, 'A1:B2')).toBeNull();
    expect(totals(o, 'D1:D2')).toBeNull();
    expect(totals(o, 'F1:H20')).toBeNull();
  });

  test('text, a boolean, a date, and a time do not count', () => {
    const o = open({
      rows: row(1, [
        c('A1', 10),
        c('B1', '20'),
        c('C1', true),
        c('D1', 46_378, { s: 1 }),
        c('E1', 1.5, { s: 2 }),
        c('F1', '2026-12-22', { t: 'd', s: 1 }),
        c('G1', '30', { t: 'str', f: '"30"' }),
      ]),
    });
    expect(brief(o, 'A1:G1')).toEqual([10, 1]);
    expect(totals(o, 'B1:G1')).toBeNull();
  });

  test('a hidden row, a filtered row, and a hidden column do not count', () => {
    const o = open({
      cols: '<cols><col min="3" max="3" width="9" hidden="1" customWidth="1"/></cols>',
      rows:
        row(1, [c('A1', 'Weight'), c('B1', 'Cost'), c('C1', 'Note')]) +
        row(2, [c('A2', 1), c('B2', 10), c('C2', 1000)]) +
        row(3, [c('A3', 2), c('B3', 20), c('C3', 1000)], 'hidden="1"') +
        row(4, [c('A4', 4), c('B4', 40), c('C4', 1000)]) +
        row(5, [c('A5', 8), c('B5', 80), c('C5', 1000)], 'ht="0" customHeight="1"'),
      beforeMerges:
        '<autoFilter ref="A1:C5"><filterColumn colId="0"><filters><filter val="1"/>' +
        '<filter val="4"/></filters></filterColumn></autoFilter>',
    });
    expect(brief(o, 'A2:A5')).toEqual([5, 2]);
    expect(brief(o, 'A1:C5')).toEqual([55, 4]);
    // Whole columns, and rows whose only shown numbers are in two columns.
    expect(brief(o, 'A1:C1048576')).toEqual([55, 4]);
    expect(brief(o, 'A2:XFD4')).toEqual([55, 4]);
    expect(totals(o, 'A3:B3')).toBeNull();
    expect(totals(o, 'C2:C4')).toBeNull();
  });

  test('a cell in two ranges, a covered cell, and a repeated reference count once', () => {
    const o = open({
      rows:
        row(1, [c('A1', 1), c('B1', 2), c('B1', 500)]) +
        row(2, [c('A2', 4), c('B2', 8)]) +
        row(3, [c('A3', 16), c('B3', 32)]),
      merges: ['A2:B3'],
    });
    // `A2:B3` shows 4 only; the values that it covers stay in the file.
    expect(brief(o, 'A1:B3')).toEqual([7, 3]);
    expect(brief(o, 'A1:B1 B1:B3 A1:A3 A1:B3')).toEqual([7, 3]);
    expect(brief(o, 'A1:B1 A1:A1')).toEqual([3, 2]);
  });

  test('a merged range whose top-left cell is on a hidden row still shows its number', () => {
    const rows = (all: string) =>
      row(1, [c('A1', 3)]) + row(2, [c('A2', 5)], 'hidden="1"') + row(3, [c('A3', 9)], all);
    expect(brief(open({ rows: rows(''), merges: ['A2:A3'] }), 'A1:A3')).toEqual([8, 2]);
    expect(brief(open({ rows: rows('hidden="1"'), merges: ['A2:A3'] }), 'A1:A3')).toEqual([3, 1]);
  });

  test('the order of the cells and binary fractions do not change the sum', () => {
    const o = open({
      rows: row(1, [c('A1', 0.1), c('B1', 0.2), c('C1', 0.3)]) + row(2, [c('A2', 1e15)]),
    });
    const t = totals(o, 'A1:C1');
    expect(t?.kind === 'totals' && totalText(t.sum, t.places, false, EN_US)).toBe('0.6');
    expect(brief(o, 'A2:C2 A1:C1')).toEqual(brief(o, 'A1:C1 A2:C2'));
  });
});

describe('the exact decimal sum', () => {
  /** The sum, the average, and the shown sum of one row of numbers. */
  const sumOf = (...values: number[]) => {
    const cells = values.map((v, i) => c(`${String.fromCharCode(65 + i)}1`, v));
    const t = totals(open({ rows: row(1, cells) }), 'A1:Z1');
    if (t?.kind !== 'totals') return t;
    return [t.sum, t.average, totalText(t.sum, t.places, false, EN_US)];
  };

  test('accounts that balance give 0, in each order', () => {
    for (const [a, b, d] of [
      [4.35, 0.1, -4.45],
      [-1999.37, 380.91, 1618.46],
      [1102.76, -688.69, -414.07],
      [0.1, 0.2, -0.3],
    ] as const)
      for (const order of [
        [a, b, d],
        [a, d, b],
        [b, a, d],
        [b, d, a],
        [d, a, b],
        [d, b, a],
      ])
        expect(sumOf(...order)).toEqual([0, 0, '0']);
  });

  test('a long ledger with its reversal gives 0', () => {
    const o = open({
      rows: Array.from({ length: 2000 }, (_, i) => {
        const amount = ((i * 7919) % 1_000_003) / 100;
        return row(i + 1, [c(`A${i + 1}`, amount), c(`B${i + 1}`, -amount)]);
      }).join(''),
    });
    expect(brief(o, 'A1:B2000')).toEqual([0, 4000]);
  });

  test('a small amount that the numbers hold stays', () => {
    expect(sumOf(4.35, 0.1, -4.45, 1e-12)).toEqual([1e-12, 2.5e-13, '1E-12']);
    expect(sumOf(1e-300, 1e-300)).toEqual([2e-300, 1e-300, '2E-300']);
    expect(sumOf(1e15, 0.25, -1e15)).toEqual([0.25, 0.25 / 3, '0.25']);
    expect(sumOf(1e20, 1, -1e20)).toEqual([1, 1 / 3, '1']);
    expect(sumOf(5e-324, 0)).toEqual([5e-324, 0, '4.9407E-324']);
    expect(sumOf(9_007_199_254_740_991, -9_007_199_254_740_990)).toEqual([1, 0.5, '1']);
  });

  test('large amounts keep each difference that their digits can show', () => {
    const shown = (...values: number[]) => {
      const sums = sumOf(...values);
      return Array.isArray(sums) ? sums[2] : sums;
    };
    expect(shown(1_234_567_890_123.45, 1_234_567_890_123.45, -2_469_135_780_246.89)).toBe('0.01');
    expect(shown(1e11 / 3, 1e11 / 3, 1e11 / 3, -99_999_999_999.99)).toBe('0.01');
    // Two doubles near these are 0.00006 and 0.016 apart, so the last digits are not exact.
    expect(shown(1e12 / 3, 1e12 / 3, 1e12 / 3, -999_999_999_999.99)).toBe('0.0099');
    expect(shown(1e15 / 7, -142_857_142_857_142)).toBe('0.8');
    expect(shown(1e6 / 3, -333_333.3333)).toBe('3.33333E-05');
  });

  test('the exact sum of numbers with 17 digits', () => {
    // An independent sum: each number as an integer count of 2^-1074.
    const units = (v: number) => {
      const text = Math.abs(v).toString(2);
      const [int, frac = ''] = text.split('.');
      return BigInt(`0b${int}${frac}`) * 2n ** BigInt(1074 - frac.length) * (v < 0 ? -1n : 1n);
    };
    let seed = 7;
    const random = () => (seed = (seed * 48_271) % 2_147_483_647) / 2_147_483_647;
    for (let i = 0; i < 300; i += 1) {
      const values = Array.from({ length: 5 }, () => ((random() - 0.3) * 1000) / 7);
      const sum = new DecimalSum();
      for (const v of values) sum.add(v);
      const exact = values.reduce((total, v) => total + units(v), 0n);
      // 15 digits give back some of these numbers, and those add as decimal numbers.
      expect(sum.total(6).sum).toBeCloseTo(Number(`${exact * 5n ** 1074n}e-1074`), 11);
    }
  });

  test('a zero total has no sign', () => {
    const zero = totals(open({ rows: row(1, ['<c r="A1"><v>-0</v></c>', c('B1', -0)]) }), 'A1:B1');
    expect(zero).toMatchObject({ kind: 'totals', count: 2 });
    if (zero?.kind !== 'totals') return;
    expect(Object.is(zero.sum, 0)).toBe(true);
    expect(Object.is(zero.average, 0)).toBe(true);
  });

  test('a sum that only passes the largest number on the way is kept', () => {
    expect(sumOf(1.7e308, 1.7e308, -1.7e308)?.[0 as never]).toBe(1.7e308 as never);
    expect(sumOf(1.7e308, 1.7e308)).toEqual({ kind: 'withheld', reason: 'tooLarge' });
    expect(sumOf(-1.7e308, -1.7e308)).toEqual({ kind: 'withheld', reason: 'tooLarge' });
  });
});

/** A typed number, or a stored formula result. */
type Amount = number | { readonly f: string; readonly v: number };
const f = (formula: string, v: number): Amount => ({ f: formula, v });
/** The totals of a column that is stored in a file and read again. */
function columnTotals(amounts: readonly Amount[], s?: number) {
  const style = s === undefined ? {} : { s };
  const rows = amounts.map((a, i) => {
    const ref = `A${i + 1}`;
    return row(i + 1, [
      typeof a === 'number' ? c(ref, a, style) : c(ref, a.v, { ...style, f: a.f }),
    ]);
  });
  return totals(open({ rows: rows.join('') }), `A1:A${amounts.length}`);
}
/** The sum and the average that the footer shows for `totals`. */
function footer(totals: ReturnType<typeof columnTotals>) {
  const view = selectionTotalsView({ ready: true, totals, numberLocale: EN_US }, englishText);
  return view.message ?? view.items.slice(0, 2).map((i) => i.value);
}

describe('computed amounts', () => {
  /** The shown sum of a column that is stored in a file and read again. */
  const shownSum = (...amounts: Amount[]) => {
    const t = columnTotals(amounts);
    if (t?.kind !== 'totals') return t;
    // A sum that shows as 0 is 0, and its average too.
    if (totalText(t.sum, t.places, false, EN_US) === '0')
      expect([t.sum, t.average]).toEqual([0, 0]);
    return totalText(t.sum, t.places, false, EN_US);
  };
  /** Many sets of amounts, always the same ones. */
  const cents = (seed: number, most: number) => {
    let s = seed;
    return () => {
      s = (s * 48_271) % 2_147_483_647;
      return (s % (most * 100)) + 1;
    };
  };

  /** Sets that balance: with 0.01 and 0.000001 added to the last amount, the difference shows. */
  const balanced: Record<string, (next: () => number) => [...Amount[], number]> = {
    'net and tax of a gross amount': (next) => {
      const gross = next() / 100;
      const net = gross / 1.23;
      return [f('C1/1.23', net), f('C1-A1', gross - net), -gross];
    },
    'net, tax as a percentage, and gross': (next) => {
      const gross = next() / 100;
      const net = gross / 1.08;
      return [f('C1/1.08', net), f('A1*0.08', net * 0.08), -gross];
    },
    'three equal shares of a cost': (next) => {
      const cost = next() / 100;
      const share = f('C1/3', cost / 3);
      return [share, share, share, -cost];
    },
    'twelve equal shares of a cost': (next) => {
      const cost = next() / 100;
      return [...Array.from({ length: 12 }, () => f('C1/12', cost / 12)), -cost];
    },
    'a cost split by weight': (next) => {
      const cost = next() / 100;
      const weights = [next() / 1000, next() / 1000, next() / 1000];
      const all = weights.reduce((a, b) => a + b, 0);
      return [...weights.map((w) => f('C1*D1/D9', (cost * w) / all)), -cost];
    },
    'made less sold, and weighed': (next) => {
      const made = next();
      const sold = Math.floor(made * 0.95);
      return [f('C1-D1', made / 100 - sold / 100), -(made - sold) / 100];
    },
    'five open amounts and their control total': (next) => {
      let open = 0;
      const lines = Array.from({ length: 5 }, () => {
        const invoice = next();
        const paid = Math.floor(invoice / ((next() % 5) + 1));
        open += invoice - paid;
        return f('C1-D1', invoice / 100 - paid / 100);
      });
      return [...lines, -open / 100];
    },
    'the cost of the waste': (next) => {
      const made = next();
      const waste = Math.ceil(made * 0.05);
      const price = (next() % 900) + 1;
      const cost = (made / 100 - (made - waste) / 100) * (price / 100);
      return [f('(C1-D1)*E1', cost), -(waste * price) / 10_000];
    },
  };
  for (const [name, make] of Object.entries(balanced))
    test(`${name} balance`, () => {
      const next = cents(21, 9000);
      for (let i = 0; i < 100; i += 1) {
        const set = make(next);
        const last = set.pop() as number;
        expect(shownSum(...set, last)).toBe('0');
        expect(shownSum(last, ...set)).toBe('0');
        expect(shownSum(...set, last, 0.01)).toBe('0.01');
        expect(Number(shownSum(...set, last, 0.000001))).toBeCloseTo(0.000001, 10);
      }
    });

  test('a bill with net 3858.38, tax 887.43, gross 4745.81', () => {
    const net = 4745.81 / 1.23;
    expect(shownSum(f('C1/1.23', net), f('C1-A1', 4745.81 - net), -4745.81)).toBe('0');
    const share = f('C1/3', 3881.84 / 3);
    expect(shownSum(share, share, share, -3881.84)).toBe('0');
    expect(shownSum(f('C1-D1', 200.05 - 196.5), -3.55)).toBe('0');
    // An amount that is paid in full leaves a rest in its cell.
    expect(shownSum(f('0.1+0.2-0.3', 0.1 + 0.2 - 0.3), 5, -5)).toBe('0');
    expect(shownSum(f('0.1+0.2', 0.1 + 0.2), -0.3)).toBe('0');
  });

  test('typed amounts and their computed total balance, and a wrong cent shows', () => {
    const next = cents(5, 900);
    const amounts = Array.from({ length: 2000 }, () => next() / 100);
    const total = f('-SUM(A1:A2000)', -amounts.reduce((a, b) => a + b, 0));
    expect(shownSum(...amounts, total)).toBe('0');
    amounts[700]! += 0.01;
    expect(Number(shownSum(...amounts, total))).toBeCloseTo(0.01, 8);
  });

  test('a small amount among computed amounts that balance stays', () => {
    const third = f('C1/3', 1e6 / 3);
    const minus = f('-C1/3', -1e6 / 3);
    expect(shownSum(third, minus)).toBe('0');
    expect(shownSum(third, minus, 1e-12)).toBe('1E-12');
    expect(shownSum(1e-12, minus, third)).toBe('1E-12');
    expect(shownSum(third, minus, f('D1/3', 1e-12 / 3))).toBe('3.33333E-13');
    const net = 4745.81 / 1.23;
    expect(shownSum(f('C1/1.23', net), f('C1-A1', 4745.81 - net), -4745.81, 1e-12)).toBe('1E-12');
  });

  test('a small sum of small numbers stays, also when no decimal number gives it back', () => {
    expect(shownSum(f('0.1+0.2-0.3', 2 ** -54), 0)).toBe('5.55112E-17');
    expect(shownSum(f('1E-9/3', 1e-9 / 3), f('1E-9/3', 1e-9 / 3))).toBe('6.66667E-10');
  });
});

describe('a difference is never hidden', () => {
  const shown = (...amounts: Amount[]) => footer(columnTotals(amounts));
  // 1/32 of a cent price: a binary fraction that a formula gives exactly.
  const large = f('C1*3.125%', 3_950_617_249 * 0.03125);
  /** 10,000,000,000.05 from a formula, one binary digit too large. */
  const noisy = f('SUM(C1:C9)', 10_000_000_000.05 + 2 ** -19);

  test('an exact result of a large amount and its bank amount', () => {
    expect(shown(large, -123_456_789)).toEqual(['0.03125', '0.015625']);
    expect(shown(large, -123_456_789.1)).toEqual(['-0.06875', '-0.034375']);
    expect(shown(f('C1/64', 12_345_678.015625), -12_345_678.01)).toEqual(['0.005625', '0.0028125']);
    expect(shown(noisy, -10_000_000_000)).toEqual(['0.05', '0.025001']);
    // It balances, but the binary digit of 0.0000019 is larger than the last place of a total.
    expect(shown(noisy, -10_000_000_000, -0.05)).toEqual(['≈ 1.14441E-06', '≈ 3.8147E-07']);
  });

  test('a typed adjustment adds to the difference, and never replaces it', () => {
    expect(shown(large, -123_456_789, -0.03)).toEqual(['0.00125', '0.000416667']);
    expect(shown(large, -123_456_789, 0.05)).toEqual(['0.08125', '0.027083']);
    expect(shown(large, -123_456_789, -0.03125)).toEqual(['0', '0']);
  });

  test('typed numbers are exact with up to 15 digits, however small the difference is', () => {
    expect(shown(123_456_789.03125, -123_456_789)).toEqual(['0.03125', '0.015625']);
    expect(shown(12_345_678.0000001, -12_345_678)).toEqual(['0.0000001', '0.00000005']);
    expect(shown(4745.81, -4745.81, 1e-12)).toEqual(['1E-12', '3.33333E-13']);
    // The same difference from a formula can be only its rounding error.
    expect(shown(f('C1/3', 12_345_678.0000001), -12_345_678)).toEqual(['0', '0']);
  });

  test('a typed amount among computed amounts is marked when their errors can be larger', () => {
    const net = 4745.81 / 1.23;
    const bill = [f('C1/1.23', net), f('C1-A1', 4745.81 - net), -4745.81];
    expect(shown(...bill, 1e-12)).toEqual(['≈ 1E-12', '≈ 2.5E-13']);
    expect(shown(...bill, 0.000001)?.[0]).toBe('0.000001');
    // The typed amount settles the difference of the others: it is not the sum.
    const settled = columnTotals([f('C1/3', 123_456_789.0000003), -123_456_789, -3e-7]);
    expect(settled?.kind === 'totals' && Math.abs(settled.sum)).toBeLessThan(1e-8);
  });

  test('a statement of 20 positions that is short by a real amount', () => {
    let s = 77;
    const next = (most: number) => ((s = (s * 48_271) % 2_147_483_647) % most) + 1;
    for (let i = 0; i < 50; i += 1) {
      const lines = Array.from({ length: 20 }, () => {
        const units = 1_000_000 + next(8_000_000);
        return units * (95 + next(320) / 32);
      });
      const gross = lines.reduce((a, b) => a + b, 0);
      for (const short of [0.01, 1]) {
        const t = columnTotals([
          ...lines.map((v) => f('C1*D1', v)),
          -Math.round((gross - short) * 100) / 100,
        ]);
        if (t?.kind !== 'totals') throw new Error('no totals');
        expect(Math.abs(t.sum - short)).toBeLessThan(0.006);
        // A mark on a whole unit would make each correct difference look like an error.
        if (short === 1) expect(t.approximate).toBe(false);
      }
    }
  });

  test('no count and no size of the numbers hides 0.000001', () => {
    for (const size of [1e3, 1e6, 1e9, 1e12])
      for (const count of [2, 50, 1000]) {
        const sum = new DecimalSum();
        for (let i = 0; i < count; i += 1) sum.add((size + i) / 3);
        for (let i = 0; i < count; i += 1) sum.add(-(size + i) / 3);
        expect(sum.total(6)).toEqual({ sum: 0, approximate: false });
        sum.add(0.000001);
        expect(sum.total(6).sum).toBe(0.000001);
      }
  });

  test('large computed amounts that balance give 0 or a marked difference', () => {
    let marks = 0;
    for (let i = 1; i <= 50; i += 1) {
      const gross = (1_000_000_000_000 + i * 7_919_000_003) / 100;
      const net = gross / 1.23;
      const t = columnTotals([f('C1/1.23', net), f('C1-A1', gross - net), -gross]);
      if (t?.kind !== 'totals') throw new Error('no totals');
      expect(t.approximate).toBe(t.sum !== 0);
      expect(Math.abs(t.sum)).toBeLessThan(0.00001);
      if (t.approximate) marks += 1;
    }
    expect(marks).toBeGreaterThan(0);
  });

  test('percentages show two more places, so their limit is 100 times smaller', () => {
    const amounts = [f('C1/D1', 123_456.00000003), -123_456];
    expect(footer(columnTotals(amounts))).toEqual(['0', '0']);
    expect(footer(columnTotals(amounts, 3))).toEqual(['≈ 0.000003%', '≈ 0.0000015%']);
  });

  test('the words of a marked total: the mark, the hint, and an exact count', () => {
    const totals = columnTotals([noisy, -10_000_000_000, -0.05]);
    const slice = { ready: true, totals, numberLocale: { decimal: ',', group: '.' } };
    const view = selectionTotalsView(slice, englishText);
    expect(view.items.map((i) => i.value)).toEqual(['≈ 1,14441E-06', '≈ 3,8147E-07', '3']);
    expect(view.note).toBe('≈ can include a rounding error. Check the amounts.');
    expect(view.hint).toContain('visible numbers');
    // The mark and the note come from the catalog of the locale.
    const other = selectionTotalsView(slice, (key, values) =>
      key === 'selectionTotals.approximate' ? `ca. ${values?.value}` : key
    );
    expect(other.items.map((i) => i.value)).toEqual(['ca. 1,14441E-06', 'ca. 3,8147E-07', '3']);
    expect(other.note).toBe('selectionTotals.approximateNote');
  });

  test('an exact total and a withheld total have no note', () => {
    const view = (...amounts: Amount[]) =>
      selectionTotalsView(
        { ready: true, totals: columnTotals(amounts), numberLocale: EN_US },
        englishText
      );
    expect(view(large, -123_456_789).note).toBeNull();
    expect(view(4.35, 0.1, -4.45).note).toBeNull();
    expect(view(1.7e308, 1.7e308)).toMatchObject({ items: [], note: null, hint: null });
  });

  test('the narrow layouts never hide or cut a total or the note', () => {
    const css = readFileSync(join(import.meta.dir, '../../styles/editor.css'), 'utf8');
    const rules = css.match(/[^{}]*\.xlsx-selection-total[^{}]*\{[^{}]*\}/g)!;
    expect(rules.length).toBeGreaterThan(5);
    for (const rule of rules)
      expect(rule).not.toMatch(/display:\s*none|overflow|ellipsis|clip-path|visibility/);
  });
});

describe('what withholds the totals', () => {
  const rows =
    row(1, [c('A1', 3), c('B1', 6, { f: 'A1*2' }), c('C1', 'OK', { t: 'str', f: '"OK"' })]) +
    row(2, [c('A2', 4), c('B2', 8, { f: 'A2*2' }), c('C2', 'OK', { t: 'str', f: '"OK"' })]);

  test('a result that can be out of date withholds them; the inputs of the sheet keep theirs', () => {
    expect(brief(open({ rows }), 'A1:B2')).toEqual([21, 4]);
    const stale = open({ rows }, { calcPr: 'fullCalcOnLoad="1"' });
    expect(brief(stale, 'A1:A2')).toEqual([7, 2]);
    expect(brief(stale, 'B1:B2')).toBe('stale');
    // Never the sum of the two inputs alone.
    expect(brief(stale, 'A1:B2')).toBe('stale');
    // A text result can become a number.
    expect(brief(stale, 'A1:A2 C1:C2')).toBe('stale');
    expect(totals(stale, 'C1:C2')).toBeNull();
    expect(brief(open({ rows, calcPr: 'fullCalcOnLoad="1"' }), 'B1:B2')).toBe('stale');
  });

  test('a hidden stale result does not withhold them', () => {
    const o = open(
      { rows, cols: '<cols><col min="2" max="3" hidden="1" width="9"/></cols>' },
      { calcPr: 'fullCalcOnLoad="1"' }
    );
    expect(brief(o, 'A1:C2')).toEqual([7, 2]);
  });

  test('a formula with no stored result withholds them', () => {
    const o = open({ rows: row(1, [c('A1', 3), c('B1', undefined, { f: 'A1*2' })]) });
    expect(brief(o, 'A1:B1')).toBe('incomplete');
    expect(brief(o, 'B1:C1')).toBe('incomplete');
  });

  test('the cells of an array formula go out of date with it', () => {
    const array =
      '<c r="A1"><f t="array" ref="A1:A2">C1:C2*2</f><v>2</v></c>' + c('B1', 1) + c('C1', 1);
    const sheet = { rows: row(1, [array]) + row(2, [c('A2', 4), c('B2', 1), c('C2', 2)]) };
    expect(brief(open(sheet), 'A1:A2')).toEqual([6, 2]);
    const stale = open(sheet, { calcPr: 'fullCalcOnLoad="1"' });
    expect(brief(stale, 'A2:B2')).toBe('stale');
    expect(brief(stale, 'B1:C2')).toEqual([5, 4]);
  });

  test('an error value withholds them', () => {
    const o = open({ rows: row(1, [c('A1', 3), c('B1', '#DIV/0!', { t: 'e', f: '1/0' })]) });
    expect(brief(o, 'A1:B1')).toBe('error');
    expect(totals(o, 'B1:C1')).toBeNull();
  });

  test('a sum past the largest number withholds them', () => {
    const o = open({ rows: row(1, [c('A1', 1.7e308), c('B1', 1.7e308)]) });
    expect(brief(o, 'A1:B1')).toBe('tooLarge');
    const percents = row(1, [c('A1', 1e307, { s: 3 }), c('B1', 1e307, { s: 3 })]);
    expect(brief(open({ rows: percents }), 'A1:B1')).toBe('tooLarge');
  });

  test('a connected session counts its confirmed results and withholds the others', () => {
    const o = open({ rows });
    const confirmed: ConnectedReader = (_r, _c, formula) =>
      formula ? { kind: 'number', value: 100 } : undefined;
    expect(brief(o, 'A1:B2', confirmed)).toEqual([207, 4]);
    const pending: ConnectedReader = (_r, _c, formula) => (formula ? null : undefined);
    expect(brief(o, 'A1:B2', pending)).toBe('stale');
    expect(brief(o, 'A1:A2', pending)).toEqual([7, 2]);
  });
});

describe('the results of a connected session', () => {
  const COUNT = 200;
  /** Column A inputs, column B number formulas, and column C text formulas. */
  const book = (shift = 0) =>
    open({
      rows: Array.from({ length: COUNT }, (_, i) =>
        row(i + 1, [
          c(`A${i + 1}`, 1 + shift),
          c(`B${i + 1}`, 2, { f: `A${i + 1}*2` }),
          c(`C${i + 1}`, 'OK', { t: 'str', f: '"OK"' }),
        ])
      ).join(''),
    });

  /** The loaded view: rows 1 to 128 of A:L. B5 can be stale, and B6 can have no result. */
  interface Session {
    waiting: boolean;
    current: boolean;
    notice: ReturnType<NonNullable<EditRoute['notice']>>;
    stale: boolean;
    missing: boolean;
  }
  function session(o: Opened, sheet = 'S') {
    const s: Session = {
      waiting: false,
      current: true,
      notice: 'visible',
      stale: false,
      missing: false,
    };
    const identity = {};
    const cell = (_name: string, r: number, col: number) => {
      if (r > 127 || (col !== 1 && col !== 2)) return undefined;
      if (r === 5 && s.missing) return undefined;
      const state = r === 4 && s.stale ? ('stale' as const) : ('current' as const);
      return col === 1
        ? { row: r, col, text: '3', valueKind: 'number' as const, state }
        : { row: r, col, text: 'OK', valueKind: 'string' as const, state };
    };
    const route = {
      waiting: () => s.waiting,
      useStoredValues: () => false,
      notice: () => s.notice,
      results: () => ({
        identity,
        sheet,
        range: { top: 0, left: 0, bottom: 127, right: 11 },
        state: s.current ? 'current' : 'stale',
        current: s.current,
        cell,
      }),
    } as unknown as EditRoute;
    const reader = () => connectedValues(route, { pkg: o.pkg }, o.index.sheets[0]);
    return { s, reader, read: (sqref: string) => brief(o, sqref, reader()) };
  }

  test('a current result outside the loaded view is not loaded, not out of date', () => {
    const { s, read } = session(book());
    expect(read('B1:B128')).toEqual([384, 128]);
    expect(read('B1:B200')).toBe('notLoaded');
    expect(read('B150:B160')).toBe('notLoaded');
    // The inputs need no result.
    expect(read('A1:A200')).toEqual([200, 200]);
    // A result that is out of date is the first reason.
    s.stale = true;
    expect(read('B1:B200')).toBe('stale');
    expect(read('B1:B4')).toEqual([12, 4]);
  });

  test('a view with no result for a formula is incomplete', () => {
    const { s, read } = session(book());
    s.missing = true;
    expect(read('B1:B10')).toBe('incomplete');
    expect(read('B1:B200')).toBe('notLoaded');
    s.stale = true;
    expect(read('B1:B10')).toBe('stale');
  });

  test('with no current view, the state of the session gives the reason', () => {
    const { s, read } = session(book());
    s.current = false;
    for (const [notice, reason] of [
      ['receiving', 'notLoaded'],
      ['unconfirmed', 'notLoaded'],
      ['incomplete', 'incomplete'],
      ['stale', 'stale'],
      ['calculating', 'stale'],
      ['failed', 'stale'],
      ['offline', 'stale'],
    ] as const) {
      s.notice = notice;
      expect(read('A1:B2')).toBe(reason);
      expect(read('A1:A2')).toEqual([2, 2]);
    }
    // An edit that waits can change each result.
    s.waiting = true;
    s.notice = 'receiving';
    expect(read('A1:B2')).toBe('stale');
  });

  test('computed results of a session that balance give 0, with all their digits', () => {
    const cost = 3881.84;
    const share = c('A1', 1, { f: 'C1/3' });
    const o = open({
      rows:
        [1, 2, 3].map((r) => row(r, [share.replace('A1', `A${r}`)])).join('') +
        row(4, [c('A4', -cost)]),
    });
    let text = String(cost / 3);
    const route = {
      waiting: () => false,
      useStoredValues: () => false,
      results: () => ({
        sheet: 'S',
        range: { top: 0, left: 0, bottom: 9, right: 9 },
        state: 'current',
        current: true,
        cell: (_: string, r: number, col: number) =>
          r < 3 ? { row: r, col, text, valueKind: 'number', state: 'current' } : undefined,
      }),
    } as unknown as EditRoute;
    const read = () => brief(o, 'A1:A4', connectedValues(route, { pkg: o.pkg }, o.index.sheets[0]));
    expect(read()).toEqual([0, 4]);
    // A new result with a real difference: 1293.95 three times.
    text = '1293.95';
    expect(read()).toEqual([0.01, 4]);
  });

  test('a loaded result of a session keeps its difference from the bank amount', () => {
    const o = open({
      rows: row(1, [c('A1', 7, { f: 'C1*D1' })]) + row(2, [c('A2', -123_456_789)]),
    });
    const loaded =
      (value: number): ConnectedReader =>
      (_r, _c, formula) =>
        formula ? { kind: 'number', value } : undefined;
    expect(footer(totals(o, 'A1:A2', loaded(123_456_789.03125)))).toEqual(['0.03125', '0.015625']);
    // The session computed it, so a difference below the last place is a rounding error.
    expect(footer(totals(o, 'A1:A2', loaded(123_456_789 + 2 ** -26)))).toEqual(['0', '0']);
    // One that shows and can be only the error of a large result has the mark.
    expect(footer(totals(o, 'A1:A2', loaded(123_456_789 + 2 ** -19)))).toEqual([
      '≈ 1.90735E-06',
      '≈ 9.53674E-07',
    ]);
  });

  test('the view of another sheet does not load the results of this one', () => {
    const { s, read } = session(book(), 'Other');
    s.notice = 'unconfirmed';
    expect(read('B1:B2')).toBe('notLoaded');
  });

  test('formulas that show text give no reason with no number', () => {
    const { s, read } = session(book());
    expect(read('C1:C200')).toBeNull();
    s.waiting = true;
    expect(read('C1:C4')).toBeNull();
    // With a number, a result that is missing can become a number.
    expect(read('A1:A4 C1:C4')).toBe('stale');
  });

  test('one selection of one view is read once, and a new view reads it again', () => {
    const o = book();
    const { s, reader } = session(o);
    const probe = workProbeTestRecorder();
    const selection = selected('A1:B10');
    const read = () => {
      probe.reset();
      const t = selectionTotals(o.pkg, o.index, o.partName, selection, EN_US, reader());
      return [t?.kind === 'totals' ? t.sum : t?.reason, probe.snapshot().selectionTotalSteps];
    };
    expect(read()).toEqual([40, 30]);
    expect(read()).toEqual([40, 0]);
    s.waiting = true;
    expect(read()[0]).toBe('stale');
    expect(read()).toEqual(['stale', 0]);
    s.waiting = false;
    expect(read()).toEqual([40, 30]);
    s.current = false;
    s.notice = 'receiving';
    expect(read()[0]).toBe('notLoaded');
    // The stored results are another source than the results of the session.
    const stored = selectionTotals(o.pkg, o.index, o.partName, selection, EN_US);
    expect(stored).toMatchObject({ kind: 'totals', sum: 30 });
  });
});

describe('the work of one walk', () => {
  const probe = workProbeTestRecorder();
  /** The steps of a read after the sheet index and the column sets are built. */
  function steps(o: Opened, sqref: string): number {
    totals(o, sqref);
    probe.reset();
    sheetIndexTestRecorder().reset();
    totals(o, sqref);
    expect(probe.snapshot().columnSetBuilds).toBe(0);
    expect(sheetIndexTestRecorder().builds).toBe(0);
    return probe.snapshot().selectionTotalSteps;
  }
  /** Numbers in columns A and B of `count` rows, and one number at the end of the grid. */
  const long = (count: number) =>
    open({
      rows:
        Array.from({ length: count }, (_, i) =>
          row(i + 1, [c(`A${i + 1}`, 1), c(`B${i + 1}`, 1)])
        ).join('') + row(1_048_576, [c('XFD1048576', 7)]),
    });

  test('the selected cells with content set the work, not the range and not the sheet', () => {
    const small = long(100);
    const large = long(4000);
    for (const o of [small, large]) {
      expect(steps(o, 'A1:B10')).toBe(30);
      // An empty column, whole or not: one step.
      expect(steps(o, 'D1:D1048576')).toBe(1);
      expect(steps(o, 'D1:E1048576')).toBe(2);
      // Whole rows: each row, and its cells.
      expect(steps(o, 'A3:XFD5')).toBe(9);
    }
    expect(steps(small, 'A1:A1048576')).toBe(101);
    expect(steps(large, 'A1:A1048576')).toBe(4001);
    // The whole grid: each column once, and each cell once.
    expect(steps(small, 'A1:XFD1048576')).toBe(16_384 + 201);
    expect(brief(small, 'A1:XFD1048576')).toEqual([207, 201]);
  });

  test('a short selection never reads the whole sheet', () => {
    const o = long(4000);
    probe.reset();
    expect(brief(o, 'A1:B2')).toEqual([4, 4]);
    expect(brief(o, 'A1:A4000')).toEqual([4000, 4000]);
    expect(probe.snapshot().columnSetBuilds).toBe(0);
    expect(probe.snapshot().columnSetCells).toBe(0);
    // A whole column of a long sheet builds the row sets once.
    expect(brief(o, 'A1:A1048576')).toEqual([4000, 4000]);
    expect(brief(o, 'B1:B1048576')).toEqual([4000, 4000]);
    expect(probe.snapshot().columnSetBuilds).toBe(1);
  });

  test('past the limit the walk stops and gives no part of the total', () => {
    const o = long(MAX_TOTAL_CELLS / 2 + 10);
    expect(brief(o, 'A1:B1048576')).toBe('tooMany');
    expect(steps(o, 'A1:B1048576')).toBe(MAX_TOTAL_CELLS + 1);
    expect(brief(o, 'A1:A1048576')).toEqual([MAX_TOTAL_CELLS / 2 + 10, MAX_TOTAL_CELLS / 2 + 10]);
  });

  test('one selection of one revision is read once', () => {
    const o = long(10);
    const selection = selected('A1:B10');
    const read = () => selectionTotals(o.pkg, o.index, o.partName, selection, EN_US);
    const first = read();
    probe.reset();
    expect(read()).toBe(first);
    expect(probe.snapshot().selectionTotalSteps).toBe(0);
  });
});

test('the text of a total: separators, places, percent, and numbers with no short form', () => {
  const text = (v: number, places: number, percent = false) => totalText(v, places, percent, EN_US);
  expect(text(98.82, 2)).toBe('98.82');
  expect(text(46.349999999999994, 2)).toBe('46.35');
  expect(text(1_234_567.5, 2)).toBe('1,234,567.5');
  expect(text(100_000_000.25, 2)).toBe('100,000,000.25');
  expect(text(-1234, 0)).toBe('-1,234');
  expect(text(0, 2)).toBe('0');
  expect(text(10 / 3, 2)).toBe('3.33');
  expect(text(1 / 3, 15)).toBe('0.333333');
  expect(text(0.0000123456, 10)).toBe('1.23456E-05');
  expect(text(0.145428571428571, 15, true)).toBe('14.542857%');
  expect(text(0.0319, 4, true)).toBe('3.19%');
  expect(text(1e20, 0)).toBe('1E+20');
  expect(text(1.5e-12, 13)).toBe('1.5E-12');
  expect(text(-1e-17, 2)).toBe('-1E-17');
  expect(totalText(1_234.5, 1, false, { decimal: ',', group: '$&' })).toBe('1$&234,5');
});

describe('the editor', () => {
  let editor: XlsxEditorInstance | null = null;
  afterEach(() => editor?.destroy());

  async function mount(sheet: Partial<FixtureSheet>, book: Partial<FixtureWorkbook> = {}) {
    editor = createXlsxEditor({ fonts: FONTS });
    await editor.load(bytesOf(sheet, book));
    return editor;
  }
  const shown = (e: XlsxEditorInstance) => {
    const v = selectionTotalsView(selectionTotalsSlice(e.snapshot()), englishText);
    return v.message ?? v.items.map((i) => `${i.label} ${i.value}`).join(', ');
  };
  const at = (r: number, col: number) => ({ row: r - 1, col });

  const waste = {
    rows:
      row(1, [c('A1', 'Butter'), c('B1', 3.5), c('C1', 10, { f: 'B1*2', s: 4 })]) +
      row(2, [c('A2', 'Yeast'), c('B2', 0.25), c('C2', 20, { f: 'B2*2', s: 4 })]) +
      row(3, [c('A3', 'Milk'), c('B3', 'n/a'), c('C3', 0.5, { s: 3 })]),
  };

  test('the totals follow the selection, an edit, and an undo', async () => {
    const e = await mount(waste);
    expect(shown(e)).toBe('');
    e.select(at(1, 1), at(3, 1));
    expect(shown(e)).toBe('Sum 3.75, Average 1.875, Count 2');
    e.select(at(1, 2), at(2, 2));
    expect(shown(e)).toBe('Sum 30, Average 15, Count 2');
    // An edit can change each result, so the costs go; the inputs stay complete.
    e.select(at(1, 1), at(3, 1));
    e.enterValue('1.25', at(3, 1));
    expect(shown(e)).toBe('Sum 5, Average 1.6667, Count 3');
    e.select(at(1, 2), at(2, 2));
    expect(shown(e)).toBe('No totals. A selected formula result can be out of date.');
    e.undo();
    e.select(at(1, 1), at(3, 1));
    expect(shown(e)).toBe('Sum 3.75, Average 1.875, Count 2');
    e.select(at(1, 1));
    expect(shown(e)).toBe('');
    e.selectRanges([{ anchor: at(3, 2) }, { anchor: at(4, 2) }]);
    expect(shown(e)).toBe('Sum 50%, Average 50%, Count 1');
    e.close();
    expect(shown(e)).toBe('');
  });

  test('the totals of a new sheet are its own, and the first sheet has its own again', async () => {
    editor = createXlsxEditor({ fonts: FONTS });
    const numbers = (a: number, b: number) => row(1, [c('A1', a), c('B1', b)]);
    await editor.load(
      buildXlsx({
        sheets: [
          { name: 'One', rows: numbers(1, 2) },
          { name: 'Two', rows: numbers(10, 20) },
        ],
      })
    );
    const e = editor;
    e.select(at(1, 0), at(1, 1));
    expect(shown(e)).toBe('Sum 3, Average 1.5, Count 2');
    e.setActiveSheet(1);
    expect(shown(e)).toBe('');
    e.select(at(1, 0), at(1, 1));
    expect(shown(e)).toBe('Sum 30, Average 15, Count 2');
    e.setActiveSheet(0);
    e.select(at(1, 0), at(1, 1));
    expect(shown(e)).toBe('Sum 3, Average 1.5, Count 2');
  });

  test('a row that an edit takes out of view leaves the totals, and undo brings it back', async () => {
    const e = await mount(waste);
    e.select(at(1, 1), at(3, 1));
    expect(e.setRowHeight(1, 1, 0).ok).toBe(true);
    expect(shown(e)).toBe('Sum 3.5, Average 3.5, Count 1');
    e.undo();
    expect(shown(e)).toBe('Sum 3.75, Average 1.875, Count 2');
  });

  test('typed text hides the totals until it commits, and a selection writes nothing', async () => {
    const e = await mount(waste);
    // An open cell edit needs a surface.
    const host = new Window().document.createElement('div') as unknown as HTMLElement;
    e.attach(host);
    e.select(at(1, 1), at(2, 1));
    expect(e.beginEdit().ok).toBe(true);
    expect(shown(e)).toBe('Sum 3.75, Average 1.875, Count 2');
    expect(e.setEditText('100').ok).toBe(true);
    expect(shown(e)).toBe('');
    e.cancelEdit();
    expect(shown(e)).toBe('Sum 3.75, Average 1.875, Count 2');
    expect(e.snapshot().revision).toBe(0);
    expect(e.snapshot().canUndo).toBe(false);
  });

  test('a new number locale changes the separators', async () => {
    const e = await mount({ rows: row(1, [c('A1', 1000.5), c('B1', 1)]) });
    e.select(at(1, 0), at(1, 1));
    expect(shown(e)).toBe('Sum 1,001.5, Average 500.75, Count 2');
    e.setNumberLocale({ decimal: ',', group: '.' });
    expect(shown(e)).toBe('Sum 1.001,5, Average 500,75, Count 2');
  });

  test('past the limit the reason says what to do, with no total', () => {
    const totals = { kind: 'withheld', reason: 'tooMany' } as const;
    const view = selectionTotalsView({ ready: true, totals, numberLocale: EN_US }, englishText);
    expect(view).toEqual({
      items: [],
      message: 'No totals. The selection has too many cells. Select fewer cells.',
      note: null,
      hint: null,
    });
  });
});
