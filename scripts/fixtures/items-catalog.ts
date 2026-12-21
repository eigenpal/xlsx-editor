// Item workbooks as save fixtures: the synthetic inputs of the first cases of the change
// `workbook-pro-modules` (`openspec/changes/workbook-pro-modules/acceptance.md`, "First case
// evidence"). Each one holds the two item lines and the formulas of section 2, "Connected
// workbook", on the worksheet `Items`. The expected data below is written before the build, and
// the tests read the built files against it (`items-catalog.test.ts`). The workbooks are not
// rendered, so they have no reference PDF, and they live in `fixtures/items/`, outside
// `FIXTURES`, as the pivot table reports live in `fixtures/pivot/`.
//
// Each workbook stores its formula results and asks for no calculation. `x:calcPr` (`CT_CalcPr`,
// ECMA-376 Part 1, 18.2.2) states `calcMode="manual"` (`ST_CalcMode`, 18.18.4) and no
// `fullCalcOnLoad`, so a consumer shows the stored values `x:v` (18.3.1.96) of the formulas
// `x:f` (18.3.1.40) until someone asks for a calculation. The strings are items of the shared
// string table (`x:sst`, 18.4.9; Shared String Table Part, 12.3.15). No workbook has an
// external relationship, a connection, a query, a macro, or an embedded control.

import { join } from 'node:path';
import { c, row, type FixtureWorkbook } from './builder.ts';
import type { Fixture } from './catalog.ts';

/** The folder of the item fixtures, relative to the repository root. */
export const ITEMS_FIXTURE_DIR = join('fixtures', 'items');

/** The worksheet of every item workbook. */
export const ITEMS_SHEET = 'Items';

/** The edit of the save check: the quantity of item A changes from 2 to 4, as in each case. */
export const ITEMS_EDIT = { sheet: ITEMS_SHEET, ref: 'B2', value: 4 } as const;

/** One cell as a reader of the file sees it: the stored value and the formula text, if any. */
export interface ItemsCell {
  readonly ref: string;
  readonly value: string | number;
  /** The formula text, with no leading `=`. Absent for a constant. */
  readonly formula?: string;
}

/** The header, the two item lines, and the total of section 2, with the stored results. */
export const ITEMS_CELLS: readonly ItemsCell[] = [
  { ref: 'A1', value: 'Item' },
  { ref: 'B1', value: 'Quantity' },
  { ref: 'C1', value: 'Price' },
  { ref: 'D1', value: 'Total' },
  { ref: 'A2', value: 'A' },
  { ref: 'B2', value: 2 },
  { ref: 'C2', value: 5 },
  { ref: 'D2', value: 10, formula: 'B2*C2' },
  { ref: 'A3', value: 'B' },
  { ref: 'B3', value: 3 },
  { ref: 'C3', value: 7 },
  { ref: 'D3', value: 21, formula: 'B3*C3' },
  { ref: 'D4', value: 31, formula: 'SUM(D2:D3)' },
];

/** The `x:calcPr` attributes of every item workbook: manual calculation, none on load. */
export const ITEMS_CALC_PR = { calcId: '191029', calcMode: 'manual' } as const;

/**
 * The `x:calcPr` attributes of the edited copy of the save check. The store of this base marks
 * a workbook with formulas for a full calculation on load after a value edit
 * (`withFullCalcOnLoad`, `packages/core/src/store/store/calc.ts`). The stored results stay as the
 * file had them. This is the behavior of the base, not a requirement of the cases.
 */
export const ITEMS_EDITED_CALC_PR = { ...ITEMS_CALC_PR, fullCalcOnLoad: '1' } as const;

/** The names of the item fixtures. */
export type ItemsFixtureName = 'items-manual';

/** The result of an explicit calculation after `ITEMS_EDIT`, at a stated cell. */
export interface ItemsCalculated {
  readonly ref: string;
  readonly before: number;
  readonly after: number;
}

/**
 * What a later test of the case expects, from the case table of `acceptance.md`. The fixture
 * tests do not run these steps: no module of this change implements them yet.
 */
export type ItemsOutcome = {
  readonly case: 'quantity.manual';
  /** An explicit calculation at the writer after `ITEMS_EDIT`. */
  readonly calculated: readonly ItemsCalculated[];
  /** The cells that the calculation evaluates, and no other. */
  readonly evaluated: readonly string[];
};

/** The typed expectation of one item fixture. */
export interface ItemsExpectation {
  readonly name: ItemsFixtureName;
  readonly cells: readonly ItemsCell[];
  /** The parts of the package, sorted, with no leading `/`. */
  readonly parts: readonly string[];
  /** The relationships of the worksheet part: `[type suffix, target]`. */
  readonly sheetRels: readonly (readonly [string, string])[];
  /** The parts that no edit touches and that a save copies byte for byte. */
  readonly opaqueParts: readonly string[];
  readonly outcome: ItemsOutcome;
}

/** The parts of an item workbook with no optional object. */
const BASE_PARTS = [
  '[Content_Types].xml',
  '_rels/.rels',
  'xl/_rels/workbook.xml.rels',
  'xl/sharedStrings.xml',
  'xl/styles.xml',
  'xl/theme/theme1.xml',
  'xl/workbook.xml',
  'xl/worksheets/sheet1.xml',
] as const;

export const ITEMS_EXPECTED: Readonly<Record<ItemsFixtureName, ItemsExpectation>> = {
  'items-manual': {
    name: 'items-manual',
    cells: ITEMS_CELLS,
    parts: BASE_PARTS,
    sheetRels: [],
    opaqueParts: ['xl/theme/theme1.xml'],
    outcome: {
      case: 'quantity.manual',
      calculated: [
        { ref: 'D2', before: 10, after: 20 },
        { ref: 'D3', before: 21, after: 21 },
        { ref: 'D4', before: 31, after: 41 },
      ],
      evaluated: ['D2', 'D4'],
    },
  },
};

// ---------------------------------------------------------------- the builder spec

/** The shared strings of the item workbooks, in order. */
const STRINGS = ['Item', 'Quantity', 'Price', 'Total', 'A', 'B'] as const;

/** A cell of `ITEMS_CELLS` as SpreadsheetML: a shared string, a number, or a formula. */
function cellXml(cell: ItemsCell): string {
  if (typeof cell.value === 'string') {
    const index = STRINGS.indexOf(cell.value as (typeof STRINGS)[number]);
    if (index < 0) throw new Error(`items: no shared string "${cell.value}"`);
    return c(cell.ref, index, { t: 's' });
  }
  return c(cell.ref, cell.value, cell.formula === undefined ? {} : { f: cell.formula });
}

/** The `x:row` elements of `ITEMS_CELLS` (18.3.1.73). */
function rowsXml(): string {
  const byRow = new Map<number, string[]>();
  for (const cell of ITEMS_CELLS) {
    const r = Number(cell.ref.slice(1));
    byRow.set(r, [...(byRow.get(r) ?? []), cellXml(cell)]);
  }
  return [...byRow].map(([r, cells]) => row(r, cells)).join('');
}

/** The item workbook of section 2: one worksheet, manual calculation, no optional object. */
export function itemsWorkbook(): FixtureWorkbook {
  return {
    sheets: [{ name: ITEMS_SHEET, rows: rowsXml() }],
    // Plain `x:t` items with no `xml:space`: no item has a leading or trailing space, and
    // `CT_Rst/t` (18.4.8) declares no attribute, so each part is valid with no exception.
    rawStrings: STRINGS.map((s) => `<si><t>${s}</t></si>`),
    calcPr: `calcId="${ITEMS_CALC_PR.calcId}" calcMode="${ITEMS_CALC_PR.calcMode}"`,
  };
}

export const ITEMS_FIXTURES: readonly Fixture[] = [
  {
    name: 'items-manual',
    purpose:
      'Two item lines with stored formula results in manual calculation keep their formulas and values through a quantity edit.',
    workbook: itemsWorkbook,
    edits: [ITEMS_EDIT],
  },
];
