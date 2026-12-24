// The workbook, the insert, and the evaluator of the tests for a record inserted into a sheet filter.
// The evaluator reads the stored `x:f` text (`CT_CellFormula`, ECMA-376 Part 1, 18.3.1.40) on its own
// and knows only `+`, `-`, `*`, and `SUM`. So an accepted insert is checked by the sum that it gives,
// not by the rules of the store.

import { expect } from 'bun:test';
import { c, row } from '../../../../../scripts/fixtures/builder.ts';
import { attr, child, children, textOf } from '../package/query.ts';
import { readXlsx, type XlsxPackage } from '../package/package.ts';
import { saveXlsx } from '../package-write/save.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import { formulaOf, op, sheetRoot, storeOf } from './structure-helpers.ts';

export type Cells = Readonly<Record<string, number | string>>;

/** A text cell for `book`, such as a header or a label. Another string is a formula. */
export const label = (text: string) => `'${text}`;

/** The sheet Bank with the filter A1:D5, and the sheet Report. A string is a formula, or a `label`. */
export function book(
  bank: Cells,
  report: Cells = {},
  o: { filter?: string; names?: string } = {}
): WorkbookDocumentStore {
  const rows = (cells: Cells) => {
    const byRow = new Map<number, string[]>();
    const order = (ref: string) => Number(/\d+/.exec(ref)![0]) * 100 + ref.charCodeAt(0);
    for (const ref of Object.keys(cells).sort((a, b) => order(a) - order(b))) {
      const v = cells[ref]!;
      const r = Number(/\d+/.exec(ref)![0]);
      const shared = typeof v === 'string' && v.startsWith('<f') ? v : undefined;
      const xml = shared
        ? `<c r="${ref}">${shared}<v>0</v></c>`
        : typeof v === 'string'
          ? v.startsWith("'")
            ? c(ref, v.slice(1))
            : c(ref, 0, { f: v })
          : c(ref, v);
      byRow.set(r, [...(byRow.get(r) ?? []), xml]);
    }
    return [...byRow].map(([r, list]) => row(r, list)).join('');
  };
  return storeOf({
    sheets: [
      {
        name: 'Bank',
        rows: rows({ A1: 0, B1: 0, C1: 0, D1: 0, ...bank }),
        beforeMerges: o.filter ?? '<autoFilter ref="A1:D5"/>',
      },
      { name: 'Report', rows: rows(report) },
    ],
    ...(o.names ? { definedNames: o.names } : {}),
  });
}

/** The amounts of the four records, in C2:C5. */
export const AMOUNTS: Cells = { C2: 10, C3: 20, C4: 40, C5: 80 };
export const NEW = 1000;

/** The value of a cell. A shared child reads its master through the store helper `formulaOf`. */
export function valueOf(pkg: XlsxPackage, sheet: string, ref: string): number {
  const found = children(child(sheetRoot(pkg, sheet), 'x:sheetData'), 'x:row')
    .flatMap((r) => children(r, 'x:c'))
    .find((el) => attr(el, 'r') === ref);
  if (!found) return 0;
  const f = child(found, 'x:f') ? sharedText(pkg, sheet, ref) : undefined;
  if (f === undefined) return Number(textOf(child(found, 'x:v')) || 0);
  let total = 0;
  const read = (text: string): number => {
    const m = /^(?:(\w+)!)?\$?([A-Z]+)\$?(\d+)(?::(?:\w+!)?\$?([A-Z]+)\$?(\d+))?$/.exec(text)!;
    expect([f, text, m !== null]).toEqual([f, text, true]);
    const [, on = sheet, col, from, , to = from] = m;
    let sum = 0;
    for (let r = Number(from); r <= Number(to); r += 1) sum += valueOf(pkg, on, `${col}${r}`);
    return sum;
  };
  const flat = f.replace(/SUM\(([^)]*)\)/g, (_, list: string) => {
    let sum = 0;
    for (const part of list.split(',')) sum += read(part);
    return String(sum);
  });
  const factor = (text: string) => (/^\d+$/.test(text) ? Number(text) : read(text));
  for (const [, sign, term] of flat.matchAll(/([+-]?)([^+-]+)/g))
    total += (sign === '-' ? -1 : 1) * term!.split('*').reduce((n, x) => n * factor(x), 1);
  return total;
}

/** The own text of a formula: the master text of a shared child, moved by the row offset. */
function sharedText(pkg: XlsxPackage, sheet: string, ref: string): string {
  const own = formulaOf(pkg, sheet, ref);
  if (own) return own;
  const cells = children(child(sheetRoot(pkg, sheet), 'x:sheetData'), 'x:row').flatMap((r) =>
    children(r, 'x:c')
  );
  const master = cells.find((el) => attr(child(el, 'x:f'), 'ref') !== undefined)!;
  const by = Number(/\d+/.exec(ref)![0]) - Number(/\d+/.exec(attr(master, 'r')!)![0]);
  return textOf(child(master, 'x:f')).replace(
    /(\$?[A-Z]+)(\$?)(\d+)/g,
    (_, col: string, fixed: string, n: string) => `${col}${fixed}${fixed ? n : Number(n) + by}`
  );
}

export const insert = (at: number) => op('insertRows', 'Bank', at);
export const after = (at: number, r: number) => (r >= at ? r + 1 : r);

/** Insert at `at`: the refusal, which must write nothing, or the package with the new amount. */
export function insertAt(make: () => WorkbookDocumentStore, at: number) {
  const store = make();
  const before = store.package;
  const r = store.transact([insert(at)]);
  if (!r.ok) {
    expect(store.package).toBe(before);
    expect(store.canUndo).toBe(false);
    return { refused: r.rejection };
  }
  const value = { type: 'number', value: NEW } as const;
  expect(store.transact([{ op: 'setCellValue', sheet: 'Bank', ref: `C${at}`, value }]).ok).toBe(
    true
  );
  const read = readXlsx(saveXlsx(store.package));
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  return { pkg: read.pkg };
}

/** `code Sheet!cell` for a refusal, or `ok`, for an insert at each of the rows 2 to 5. */
export function outcomes(make: () => WorkbookDocumentStore): string[] {
  return [2, 3, 4, 5].map((at) => {
    const { refused } = insertAt(make, at);
    return refused ? `${refused.code} ${refused.about?.name}` : 'ok';
  });
}

export const chain = (name: string) => `filter-record-chain ${name}`;
export const starts = (name: string) => `filter-range-start ${name}`;
export const ends = (name: string) => `filter-range-end ${name}`;

/**
 * Insert at `at` as the message says: clear each cell that a refusal names, one after another, until
 * the store takes the row. Returns the named cells. Each refusal must write nothing.
 */
export function clearNamed(store: WorkbookDocumentStore, at: number): string[] {
  const named: string[] = [];
  for (let k = 0; k < 10; k += 1) {
    const before = store.package;
    const r = store.transact([insert(at)]);
    if (r.ok) return named;
    expect(store.package).toBe(before);
    const [sheet, ref] = r.rejection.about!.name!.split('!') as [string, string];
    named.push(`${sheet}!${ref}`);
    expect(store.transact([{ op: 'clearValues', sheet, ref }]).ok).toBe(true);
  }
  throw new Error(`the store still refuses after ${named.join(', ')}`);
}
