// The merged ranges (`x:mergeCell`, `CT_MergeCell`, ECMA-376 Part 1, 18.3.1.54) and the array and
// data table formula ranges (`x:f/@ref`, `CT_CellFormula`, 18.3.1.40) that stop a worksheet filter
// (change `workbook-table-editing`, task 2.3): which one a refusal names, and the work of the
// check when a file has many filter columns (`x:filterColumn`, 18.3.2.7) and many ranges. The
// work is a count of reads, never a time.

import { describe, expect, test } from 'bun:test';
import { c, row } from '../../../../../scripts/fixtures/builder.ts';
import { columnLetters } from '../cell-ref.ts';
import { xmlPartOf } from '../package/package.ts';
import { RowItemList } from '../store/row-item-list.ts';
import type { Evaluable } from '../table-edit/filter.ts';
import { keyRangeRejection } from '../table-edit/worksheet-filter.ts';
import {
  BANK,
  bank,
  done,
  filterXml,
  hidden,
  open,
  reapply,
  refusal,
  type BankOptions,
} from './worksheet-filter-helpers.ts';

/** The letters of a zero-based column. */
const letters = (col: number) => columnLetters(col + 1);
const blanks = (...colIds: number[]) =>
  colIds.map((id) => `<filterColumn colId="${id}"><filters blank="1"/></filterColumn>`).join('');
const master = (at: string, ref: string, t = 'array') =>
  `<c r="${at}"><f t="${t}" ref="${ref}">1</f><v>1</v></c>`;
const criterion = (col: number): Evaluable => ({
  col,
  id: col,
  c: { kind: 'values', values: new Set(), blank: true },
});

/** The records of the direct calls: rows 8 and 9, under a header in row 7. */
const RECORDS = {
  subject: {
    sheetName: 'Bank',
    sheetPart: BANK,
    info: { displayName: 'Bank!A7:XFD9', partName: BANK, columns: {} },
  },
  scope: { top: 7, bottom: 8, left: 0, right: 16_383 },
};
const check = (o: BankOptions, criteria: readonly Evaluable[]) =>
  keyRangeRejection(xmlPartOf(bank(o), BANK)!, RECORDS, criteria);

describe('the range that a refusal names', () => {
  test('is the first merged range of the file, not the one of the first filter column', () => {
    const o = { filter: blanks(1, 2), merges: ['D2:D3', 'C3:C4', 'B4:B5'] };
    expect(refusal(open(o), reapply)).toMatchObject({
      code: 'table-overlap',
      subject: 'Bank!C3:C4',
      about: { kind: 'merged-range', name: 'Bank!C3:C4' },
    });
  });

  test('is the array of the first filter column of the file, not the first array', () => {
    const cells = { B2: master('B2', 'B2:B3'), C3: master('C3', 'C3:C4', 'dataTable') };
    const subject = (...colIds: number[]) =>
      refusal(open({ cells, filter: blanks(...colIds) }), reapply).subject;
    expect(subject(1, 2)).toBe('Bank!B2:B3');
    expect(subject(2, 1)).toBe('Bank!C3:C4');
    // The first filter column has no array, so the second one gives the range.
    expect(subject(0, 2, 1)).toBe('Bank!C3:C4');
  });

  test('is a merged range before an array, and an unreadable array before a readable one', () => {
    const cells = { B2: master('B2', 'B2:B3'), B4: master('B4', 'B4:B5:B6') };
    const filter = blanks(1);
    expect(refusal(open({ cells, filter, merges: ['B4:B5'] }), reapply).subject).toBe('Bank!B4:B5');
    expect(refusal(open({ cells, filter }), reapply)).toMatchObject({
      code: 'table-overlap',
      subject: 'Bank',
      detail: 'an array or data table formula range does not read',
    });
  });

  test('is a merged range that does not read, wherever it is', () => {
    const o = { filter: blanks(1), merges: ['D2:D3', 'A1:B2:C3', 'B2:B3'] };
    expect(refusal(open(o), reapply).subject).toBe('Bank!A1:B2:C3');
  });

  test('is the one that a test of each range against each filter column gives', () => {
    let seed = 78;
    const pick = (n: number) => {
      seed = (seed * 1_103_515_245 + 12_345) % 2_147_483_648;
      return Math.floor((seed / 2_147_483_648) * n);
    };
    const seen = { merge: 0, array: 0, none: 0 };
    for (let round = 0; round < 300; round += 1) {
      const count = 1 + pick(4);
      const cols = [...new Set(Array.from({ length: count }, () => pick(12)))];
      // The ends of an array reference can be in any order, as a file can hold it.
      const boxes = Array.from({ length: pick(8) }, () => {
        const [r, col] = [5 + pick(6), pick(12)];
        return [
          r,
          col,
          r + pick(3) - (pick(4) ? 0 : 1),
          col + pick(3) - (pick(4) ? 0 : 1),
        ] as const;
      }).filter((b) => b[3] >= 0);
      const text = (b: readonly [number, number, number, number]) => {
        const [from, to] = [`${letters(b[1])}${b[0] + 1}`, `${letters(b[3])}${b[2] + 1}`];
        return from === to ? from : `${from}:${to}`;
      };
      const asMerges = pick(2) === 0;
      const actual = check(
        asMerges
          ? { merges: boxes.map(text) }
          : {
              after: row(
                30,
                boxes.map((b, i) => master(`${letters(i)}30`, text(b)))
              ),
            },
        cols.map(criterion)
      );
      let expected: string | undefined;
      if (asMerges) {
        const box = boxes.find(
          ([r0, c0, r1, c1]) =>
            r0 !== r1 &&
            Math.min(r0, r1) <= 8 &&
            Math.max(r0, r1) >= 7 &&
            cols.some((col) => Math.min(c0, c1) <= col && Math.max(c0, c1) >= col)
        );
        expected = box && text(box);
      } else {
        const meets = (col: number) =>
          boxes.find(([r0, c0, r1, c1]) => r0 <= 8 && r1 >= 7 && c0 <= col && c1 >= col);
        const col = cols.find((x) => meets(x));
        expected = col === undefined ? undefined : text(meets(col)!);
      }
      expect(actual?.subject).toBe(expected && `Bank!${expected}`);
      seen[expected === undefined ? 'none' : asMerges ? 'merge' : 'array'] += 1;
    }
    // Each outcome occurs, so the comparison is not empty.
    for (const n of Object.values(seen)) expect(n).toBeGreaterThan(30);
  });
});

describe('the work of many filter columns and many ranges', () => {
  const COLUMNS = 1_500;
  /** Filter columns at each even column. The ranges are between them. */
  const even = Array.from({ length: COLUMNS }, (_, i) => i * 2);

  /** The criteria of `cols`, with a count of the reads of a column. */
  function counted(cols: readonly number[]) {
    const work = { reads: 0 };
    const criteria = cols.map((col) => {
      const { id, c: values } = criterion(col);
      return {
        id,
        c: values,
        get col() {
          work.reads += 1;
          return col;
        },
      };
    });
    return { work, criteria };
  }

  /** `run`, with the count of the passes over a list of array ranges that it starts. */
  function passes<T>(run: () => T): { readonly value: T; readonly passes: number } {
    const list = RowItemList.prototype;
    const walk = list[Symbol.iterator];
    let count = 0;
    try {
      list[Symbol.iterator] = function (this: RowItemList<unknown>) {
        count += 1;
        return walk.call(this);
      };
      return { value: run(), passes: count };
    } finally {
      list[Symbol.iterator] = walk;
    }
  }

  const between = even.map((col) => letters(col + 1));
  const merges = between.map((l) => `${l}8:${l}9`);
  const arrays = row(
    8,
    between.map((l) => master(`${l}8`, `${l}8:${l}9`))
  );

  test('merged ranges between the filter columns read each filter column a fixed number of times', () => {
    const { work, criteria } = counted(even);
    expect(check({ merges }, criteria)).toBeUndefined();
    expect(work.reads).toBeLessThanOrEqual(4 * COLUMNS);
    // The last range of the file meets the last filter column only.
    const last = `${letters(even.at(-1)!)}8:${between.at(-1)}9`;
    expect(check({ merges: [...merges, last] }, criteria)?.subject).toBe(`Bank!${last}`);
  });

  test('array ranges between the filter columns are read in a fixed number of passes', () => {
    const { work, criteria } = counted(even);
    const part = xmlPartOf(bank({ after: arrays }), BANK)!;
    const none = passes(() => keyRangeRejection(part, RECORDS, criteria));
    expect(none.value).toBeUndefined();
    expect(none.passes).toBeLessThanOrEqual(2);
    expect(work.reads).toBeLessThanOrEqual(4 * COLUMNS);
    // The last filter column alone is on an array range.
    const some = passes(() =>
      keyRangeRejection(part, RECORDS, [...criteria.slice(0, -1), criterion(even.at(-1)! + 1)])
    );
    expect(some.value?.subject).toBe(`Bank!${merges.at(-1)}`);
    expect(some.passes).toBeLessThanOrEqual(2);
  });

  test('wide array ranges over every filter column but the first cost the same', () => {
    const { work, criteria } = counted(even);
    const end = letters(even.at(-1)!);
    const wide = row(
      8,
      between.map((l) => master(`${l}8`, `B8:${end}9`))
    );
    const part = xmlPartOf(bank({ after: wide }), BANK)!;
    const r = passes(() => keyRangeRejection(part, RECORDS, criteria));
    expect(r.value?.subject).toBe(`Bank!B8:${end}9`);
    expect(r.passes).toBeLessThanOrEqual(2);
    expect(work.reads).toBeLessThanOrEqual(4 * COLUMNS);
  });

  test('the op applies, and its record stays', () => {
    const few = even.slice(0, 20);
    const store = open({
      ref: `A7:${letters(40)}9`,
      filter: blanks(...few),
      merges: few.map((col) => `${letters(col + 1)}8:${letters(col + 1)}9`),
      after: row(8, [c('B8', 'x')]) + row(9, [c('A9', 'x')]),
    });
    const filter = filterXml(store);
    expect(hidden(done(store, reapply))).toEqual([9]);
    expect(filterXml(store)).toBe(filter);
  });
});
