// The master range of a shared group in the cached results write of a save copy (server task
// 2.4). The range is an `@ref` (`ST_Ref`, ECMA-376 Part 1, 18.18.62) read as an A1 reference
// (18.17.2.3.1): `$` markers, column letters in either case, leading zeros in a row, whole
// columns or rows, and ends in either order. Every other spelling names no range, so the group
// has no single master. Master ranges of one sheet shall not overlap (`CT_CellFormula`,
// 18.3.1.40): a sheet where two overlap takes no result for any shared cell. Each workbook is a
// small synthetic fixture; each result is supplied by the test.

import { describe, expect, test } from 'bun:test';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { readXlsx, xmlPartOf, type XlsxPackage } from '../package/package.ts';
import { child, textOf } from '../package/query.ts';
import { saveXlsx } from '../package-write/save.ts';
import { cellKey, sheetIndex } from '../workbook/sheet-index.ts';
import { parseCellRef } from '../cell-ref.ts';
import { createSaveCopyStore } from '../store/document-store.ts';
import {
  cachedResultsWrite,
  type CachedCell,
  type CachedResults,
} from '../store/cached-results.ts';

const S1 = '/xl/worksheets/sheet1.xml';

function open(rows: string): XlsxPackage {
  const read = readXlsx(buildXlsx({ sheets: [{ name: 'S', rows }] }));
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  return read.pkg;
}

function valueOf(pkg: XlsxPackage, ref: string): string | null {
  const read = readXlsx(saveXlsx(pkg));
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  const a = parseCellRef(ref)!;
  const el = sheetIndex(xmlPartOf(read.pkg, S1)!).cells.get(cellKey(a.row, a.col))!.el;
  const v = child(el, 'x:v');
  return v ? textOf(v) : null;
}

const cell = (ref: string, text: string, value: number): CachedCell => ({
  ref,
  formula: { type: 'shared', text },
  result: { type: 'number', value },
});
const write = (pkg: XlsxPackage, cells: CachedCell[]) => {
  const store = createSaveCopyStore(pkg);
  const r: CachedResults = {
    workbookCurrent: false,
    sheets: [{ sheet: 'S', current: false, cells }],
  };
  return { store, result: store.transact([cachedResultsWrite(r)]) };
};

/** B1 is the master of group 7 over `ref`; B2 is a child that spells the group as `si`. */
const group = (ref: string, si = '7') =>
  open(
    row(1, [c('A1', 2), `<c r="B1"><f t="shared" si="7" ref="${ref}">A1*2</f><v>0</v></c>`]) +
      row(2, [c('A2', 4), `<c r="B2"><f t="shared" si="${si}"/><v>0</v></c>`])
  );
const pair = [cell('B1', 'A1*2', 6), cell('B2', 'A2*2', 8)];

describe('a master range in the A1 style', () => {
  test.each([
    'B1:B2',
    '$B$1:$B$2',
    '$B1:B$2',
    'b1:b2',
    'B01:B02',
    'B0001:$b$0002',
    'B2:B1',
    'B:B',
    '$B:$B',
    'A:C',
    '1:2',
    '$2:$1',
  ])('%s holds both cells', (ref) => {
    for (const si of ['7', '+007']) {
      const { store, result } = write(group(ref, si), pair);
      expect(result).toEqual({ ok: true, revision: 1 });
      expect([valueOf(store.package, 'B1'), valueOf(store.package, 'B2')]).toEqual(['6', '8']);
    }
  });

  test.each([
    'B1:B3:B4',
    'B2',
    'B',
    '2',
    'B:2',
    'B1:B',
    'B0:B2',
    'B1:B00',
    'B$:B2',
    '$$B1:B2',
    'B1$:B2',
    '$:B2',
    ' B1:B2',
    'B1:B2 ',
    'B1 :B2',
    '+B1:B2',
    'XFE1:XFE2',
    'B1:B1048577',
    'BBBB1:B2',
    'B1:',
    ':B2',
    '',
  ])('%s names no range for the group, so nothing is written', (ref) => {
    const pkg = group(ref);
    const { store, result } = write(pkg, pair);
    expect(result).toMatchObject({ ok: false, rejection: { code: 'shared-formula' } });
    expect(store.package).toBe(pkg);
    expect(store.revision).toBe(0);
  });

  test('an absolute range of 17 cells and a group spelled +007 take all 17 results', () => {
    const rows = Array.from({ length: 17 }, (_, i) =>
      row(i + 1, [
        c(`A${i + 1}`, 2),
        i === 0
          ? '<c r="B1"><f t="shared" si="7" ref="$B$1:$B$17">A1*2</f><v>0</v></c>'
          : `<c r="B${i + 1}"><f t="shared" si="+007"/><v>0</v></c>`,
      ])
    ).join('');
    const cells = Array.from({ length: 17 }, (_, i) => cell(`B${i + 1}`, `A${i + 1}*2`, i));
    const { store, result } = write(open(rows), cells);
    expect(result).toEqual({ ok: true, revision: 1 });
    expect(valueOf(store.package, 'B17')).toBe('16');
  });
});

describe('master ranges that overlap (18.3.1.40)', () => {
  /** Group 7 at B1 over `seven`, group 8 at C1 over C1:C2, with children in row 2. */
  const two = (seven: string, si = '7') =>
    open(
      row(1, [
        c('A1', 2),
        `<c r="B1"><f t="shared" si="7" ref="${seven}">A1*2</f><v>0</v></c>`,
        '<c r="C1"><f t="shared" si="8" ref="C1:C2">A1*3</f><v>0</v></c>',
      ]) +
        row(2, [
          c('A2', 4),
          `<c r="B2"><f t="shared" si="${si}"/><v>0</v></c>`,
          '<c r="C2"><f t="shared" si="8"/><v>0</v></c>',
        ])
    );
  const four = [
    cell('B1', 'A1*2', 6),
    cell('B2', 'A2*2', 8),
    cell('C1', 'A1*3', 9),
    cell('C2', 'A2*3', 12),
  ];

  test('ranges side by side take every result', () => {
    for (const si of ['7', '+007'])
      expect(write(two('B1:B2', si), four).result).toEqual({ ok: true, revision: 1 });
  });

  test.each(['B1:C2', '$B$1:$C$2', 'B:C', '1:1', 'C2:B1'])(
    'group 7 over %s meets group 8: no shared cell takes a result',
    (seven) => {
      for (const si of ['7', '+007']) {
        const pkg = two(seven, si);
        for (const cells of [four, [cell('C2', 'A2*3', 12)], [cell('B2', 'A2*2', 8)]]) {
          const { store, result } = write(pkg, cells);
          expect(result).toMatchObject({ ok: false, rejection: { code: 'shared-formula' } });
          expect(store.package).toBe(pkg);
        }
      }
    }
  );

  test('a duplicate master or an invalid group still counts; a formula with no si does not', () => {
    const rows = (extra: string) =>
      open(
        row(1, [c('A1', 2), '<c r="B1"><f t="shared" si="7" ref="B1:B3">A1*2</f><v>0</v></c>']) +
          row(2, [c('A2', 4), '<c r="B2"><f t="shared" si="7"/><v>0</v></c>']) +
          row(3, [
            c('A3', 6),
            '<c r="B3"><f t="shared" si="7"/><v>0</v></c>',
            `<c r="C3">${extra}<v>0</v></c>`,
          ])
      );
    const one = [cell('B2', 'A2*2', 8)];
    for (const extra of [
      '<f t="shared" si="9" ref="B3:C3">A3*3</f>',
      '<f t="shared" si="x" ref="A3:C3">A3*3</f>',
    ])
      expect(write(rows(extra), one).result).toMatchObject({
        ok: false,
        rejection: { code: 'shared-formula', subject: 'S!B2' },
      });
    // No @si: a standalone formula (18.3.1.40), not a master, so its @ref meets nothing.
    expect(write(rows('<f t="shared" ref="A3:C3">A3*3</f>'), one).result).toEqual({
      ok: true,
      revision: 1,
    });
  });

  test('many masters side by side cost one sort and a column index', () => {
    // 4,000 one-cell groups in two columns; a pairwise check would compare 8 million pairs.
    const rows = Array.from({ length: 2000 }, (_, i) =>
      row(i + 1, [
        `<c r="B${i + 1}"><f t="shared" si="${2 * i}" ref="B${i + 1}">1</f><v>0</v></c>`,
        `<c r="C${i + 1}"><f t="shared" si="${2 * i + 1}" ref="C${i + 1}">2</f><v>0</v></c>`,
      ])
    ).join('');
    const pkg = open(rows);
    expect(write(pkg, [cell('C2000', '2', 2)]).result).toEqual({ ok: true, revision: 1 });
    const last = row(2001, ['<c r="B2001"><f t="shared" si="9999" ref="B1999:B2001">3</f></c>']);
    expect(write(open(rows + last), [cell('C2000', '2', 2)]).result).toMatchObject({
      ok: false,
      rejection: { code: 'shared-formula', subject: 'S!C2000' },
    });
  });
});
