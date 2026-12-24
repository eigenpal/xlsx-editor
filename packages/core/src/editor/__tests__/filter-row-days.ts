// Editors with a list of payments that has a total for each day, for the tests of its new rows
// (`filter-row-progress.ts`), and a calculator for them. The calculator reads the saved `x:f` text
// (`CT_CellFormula`, ECMA-376 Part 1, 18.3.1.40) on its own. It knows `+`, `-`, `SUM` (18.17.7.306),
// `SUMIF` (18.17.7.307) and `SUMIFS` (18.17.7.308) with a key, and whole columns. So a test checks the
// amount that a report shows, and not the rules of the editor.

import { expect } from 'bun:test';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import {
  parseCellRef,
  readXlsx,
  sharedFormulaText,
  sheetByName,
  sheetIndex,
  workbookIndex,
  xmlPartOf,
  type XlsxPackage,
} from '../../store/index.ts';
import { plainKey } from '../../store/structure/typed-keys.ts';
import { BANK, mount, said, type Editor } from './filter-row-editor.ts';

/** A number, a formula, or a text that starts with `'`. */
export type Cells = Readonly<Record<string, string | number>>;

const DAYS = ['2026-12-01', '2026-12-01', '2026-12-02', '2026-12-02'];
/** `Bank` with the filter A1:D5, two payments on each of two days, and `Report`. The total is 150. */
export function days(totals: Cells, report: Cells, keys: readonly (string | number)[] = DAYS) {
  const cellOf = (ref: string, v: string | number) =>
    typeof v === 'number'
      ? c(ref, v)
      : v.startsWith("'")
        ? c(ref, v.slice(1))
        : c(ref, 0, { f: v });
  const rowsOf = (cells: Cells) => {
    const byRow = new Map<number, [number, string][]>();
    for (const [ref, v] of Object.entries(cells)) {
      const at = parseCellRef(ref)!;
      byRow.set(at.row, [...(byRow.get(at.row) ?? []), [at.col, cellOf(ref, v)]]);
    }
    return [...byRow]
      .sort(([a], [b]) => a - b)
      .map(([r, list]) =>
        row(
          r + 1,
          list.sort(([a], [b]) => a - b).map(([, xml]) => xml)
        )
      )
      .join('');
  };
  const list: Record<string, string | number> = {
    ...{ A1: "'Date", B1: "'Payment", C1: "'Amount", D1: "'Day total" },
  };
  [10, 20, 40, 80].forEach((v, k) => {
    const key = keys[k]!;
    list[`A${k + 2}`] = typeof key === 'number' || key.startsWith('=') ? key : `'${key}`;
    if (typeof key === 'string' && key.startsWith('=')) list[`A${k + 2}`] = key.slice(1);
    list[`C${k + 2}`] = v;
  });
  return mount(
    buildXlsx({
      sheets: [
        {
          name: 'Bank',
          rows: rowsOf({ ...list, ...totals }),
          beforeMerges: '<autoFilter ref="A1:D5"/>',
        },
        { name: 'Report', rows: rowsOf(report) },
      ],
    })
  );
}

type Value = number | string | undefined;
/** The value of a cell in a workbook, from its formulas and typed values. */
export function valueIn(pkg: XlsxPackage, sheet: string, ref: string): Value {
  const part = xmlPartOf(pkg, sheetByName(workbookIndex(pkg)!, sheet)!.partName)!;
  const { cells } = sheetIndex(part);
  const at = parseCellRef(ref)!;
  const entry = [...cells.values()].find((e) => e.row === at.row && e.col === at.col);
  const f = entry && sharedFormulaText(part, entry);
  if (!entry) return undefined;
  if (f === undefined) return plainKey(pkg, entry);
  /** The values of a reference, by row. A whole column ends at row 20. */
  const read = (text: string): readonly Value[] => {
    const m = /^(?:(\w+)!)?\$?([A-Z]+)\$?(\d*)(?::\$?([A-Z]+)\$?(\d*))?$/.exec(text.trim());
    if (!m) throw new Error(`the calculator does not know ${text} in ${f}`);
    const [, on = sheet, col, from, , to = from] = m;
    const out: Value[] = [];
    for (let r = Number(from || 1); r <= Number(to || 20); r += 1)
      out.push(valueIn(pkg, on, `${col}${r}`));
    return out;
  };
  const add = (list: readonly Value[]) =>
    list.reduce<number>((sum, v) => sum + (typeof v === 'number' ? v : 0), 0);
  const flat = f.replace(/(SUMIFS?|SUM)\(([^()]*)\)/g, (_, name: string, args: string) => {
    const list = args.split(',');
    if (name === 'SUM') return String(add(list.flatMap(read)));
    const [keys, key, amounts] = name === 'SUMIF' ? list : [list[1], list[2], list[0]];
    const [own] = read(key!);
    const found = read(keys!);
    return String(add(read(amounts!).filter((_v, k) => own !== undefined && found[k] === own)));
  });
  let total = 0;
  for (const [, sign, term] of flat.matchAll(/([+-]?)([^+-]+)/g)) {
    const [head, ...factors] = term!.split('*');
    const n = (text: string) => (/^[\d.]+$/.test(text) ? Number(text) : add(read(text)));
    total += (sign === '-' ? -1 : 1) * factors.reduce((x, y) => x * n(y), n(head!));
  }
  return total;
}

/** The value of a cell in a saved workbook. */
export function savedValue(bytes: Uint8Array, sheet: string, ref: string): Value {
  const read = readXlsx(bytes);
  if (!read.ok) throw new Error('not read');
  return valueIn(read.pkg, sheet, ref);
}

/** The sheet, the row and the column of a named cell, for `clear` and `enter`. */
export const placeOf = (e: Editor, name: string) => {
  const [sheet, ref] = name.split('!') as [string, string];
  const { row: r, col } = parseCellRef(ref)!;
  return [e.v.snapshot().sheets.findIndex((s) => s.name === sheet), r + 1, col] as const;
};
export const steps = (e: Editor) => e.v.snapshot().insertSteps;

/** Insert a row above row `r`, and clear each cell that refuses it. Returns these cells. */
export function insertRow(e: Editor, r: number): readonly string[] {
  const cleared: string[] = [];
  while (!e.insert(r).ok) {
    const { refusal } = e.v.snapshot();
    expect(refusal?.unchangeable).toBeUndefined();
    const name = refusal!.about!.name!;
    expect(cleared).not.toContain(name);
    cleared.push(name);
    e.clear(...placeOf(e, name));
  }
  return cleared;
}

/** Enter the payment 1000 of `day` in row `r`. */
export function pay(e: Editor, r: number, day: string | number) {
  e.enter(BANK, r, 0, typeof day === 'number' ? String(day) : `'${day}`);
  e.enter(BANK, r, 2, '1000');
}

/**
 * Do what the notice says until it ends. The clerk enters only a formula that the text shows. For a
 * question, `counts` tells whether the cell must have the payment. Returns each text.
 */
export function follow(e: Editor, counts: (cell: string) => boolean): readonly string[] {
  const texts: string[] = [];
  for (let k = 0; k < 12; k += 1) {
    const now = steps(e);
    if (!now) return texts;
    const text = said(e.v)!;
    expect(texts).not.toContain(text);
    texts.push(text);
    const { totals, cells, formulas, cellFormulas } = now;
    const enter = (cell: string, formula: string) => {
      expect(text).toContain(formula);
      expect(text).toContain(cell);
      e.enter(...placeOf(e, cell), formula);
    };
    if (totals?.state === 'missing' && totals.formula) {
      enter(totals.own, totals.formula);
      continue;
    }
    if (totals?.state === 'twice') {
      expect(text).toContain(`out of ${totals.own}, clear`);
      e.clear(...placeOf(e, totals.own));
      continue;
    }
    expect(totals?.state === 'input' || totals?.state === 'unclear').toBe(false);
    for (const cell of cells) {
      const own = cellFormulas?.find((f) => f.cell === cell) ?? formulas!;
      // The total of a report must have each payment.
      const isTotal = totals !== undefined;
      const [yes, no] = [own.opening ?? own.closing!, own.closing ?? own.opening!];
      enter(cell, isTotal ? yes : counts(cell) ? yes : no);
    }
  }
  throw new Error(`the notice does not end: ${texts.join('\n')}`);
}
