// Runtime evidence for the store consumer sites of the action inventory (change
// `workbook-action-performance`, tasks 1.2 and 1.3, and its diagnostic contract). Each check runs
// one checked production function on a generated workbook, and records the exact result and the
// exact work that the function did. The work comes from the work probe of the store
// (`packages/core/src/store/work-probe.ts`) and from `sheetIndexTestRecorder`, and from a count
// of the calls that the check makes. The checks are a fixed list. They read no file and no
// private data, and they run no code that is not in this repository.
//
// A record names the consumer ID of the inventory, never a fingerprint: the caller resolves the
// ID to the current fingerprint. A record proves a site only when `actual === expected`. Each
// site has a positive check and a fault control with another expected outcome, so a site that
// gives the same answer for every input does not pass (`verifyStoreChecks`).
//
// The table checks (`table-checks.ts`) run here too. Each check starts with cold table caches,
// and a record also observes the table work counters (`store/workbook/table-work.ts`), each as
// `table.<name>`.
//
// The content of the workbooks, by ECMA-376 Part 1 and Part 2:
// - Array and data table formulas: `x:f` with `@t` of `array` or `dataTable` and `@ref`
//   (Part 1, 18.3.1.40, `CT_CellFormula`, `ST_CellFormulaType`).
// - Rows in ascending order of `@r` (Part 1, 18.3.1.73, `CT_Row`).
// - A cell format index `x:c/@s` into `x:cellXfs` (Part 1, 18.3.1.4, `CT_Cell`, and 18.8.10,
//   `CT_CellXfs`), and a shared string index `x:c/@t="s"` into `x:sst` (Part 1, 18.4.9, `CT_Sst`).
// - The sheets that `x:sheets` names (Part 1, 18.2.19, `CT_Sheet`).
// - A content type override that names a part (Part 2, 7.2.3.2.5, Override element).

import { createHash } from 'node:crypto';
import { buildXlsx, c, row, type FixtureWorkbook } from '../../fixtures/builder.ts';
import {
  CONTENT_TYPES_PART,
  readXlsx,
  type PackagePart,
  type XlsxPackage,
} from '../../../packages/core/src/store/package/package.ts';
import { workbookHasFormula } from '../../../packages/core/src/store/store/calc.ts';
import {
  arrayFormulaIn,
  arrayRangeCount,
  withPart,
} from '../../../packages/core/src/store/store/cells.ts';
import { touchedPartViolation } from '../../../packages/core/src/store/store/part-checks.ts';
import { structureBlocker } from '../../../packages/core/src/store/structure/structure.ts';
import {
  workCounterNames,
  workProbeTestRecorder,
} from '../../../packages/core/src/store/work-probe.ts';
import { sheetIndexTestRecorder } from '../../../packages/core/src/store/workbook/sheet-index.ts';
import { tableDefinitionCacheTestHooks } from '../../../packages/core/src/store/workbook/table-definition.ts';
import { tableSheetCacheTestHooks } from '../../../packages/core/src/store/workbook/table-index.ts';
import {
  tableWorkTestRecorder,
  type TableWorkCounter,
} from '../../../packages/core/src/store/workbook/table-work.ts';
import { workbookIndex } from '../../../packages/core/src/store/workbook/workbook-index.ts';
import type { Call, StoreCase } from './check-case.ts';
import { TABLE_CASES, TABLE_CONSUMERS } from './table-checks.ts';
import { SAVE_CASES, SAVE_CONSUMERS } from './save-checks.ts';

export type { StoreCase } from './check-case.ts';

/** One executed check of one consumer site. */
export interface StoreCheck {
  /** The consumer ID of the inventory. */
  readonly id: string;
  /** The stable check ID, from `STORE_CHECK_IDS`. */
  readonly check: string;
  /** The outcome code that the check requires, fixed before the run. */
  readonly expected: string;
  /** The outcome code that the check observed. */
  readonly actual: string;
  /**
   * SHA-256 over the check ID, the workbook bytes, and the transcript of the executed calls: each
   * function name with its arguments, as `encodeArgument` gives them.
   */
  readonly inputDigest: string;
  /** The observed calls: the entry calls of the check, the work counters, the index builds. */
  readonly calls: Readonly<Record<string, number>>;
}

const CORE = 'packages/core/src/store';
const consumer = (file: string, symbol: string, reader: string, n: number) =>
  `consumer:${CORE}/${file}#${symbol}:store.${reader}:${n}`;

const HAS_FORMULA = consumer('store/calc.ts', 'workbookHasFormula', 'workbookIndex', 1);
const RANGES_OF = consumer('store/cells.ts', 'arrayRangesOf', 'sheetIndex', 1);
const COUNT_INDEX = consumer('store/cells.ts', 'arrayRangeCount', 'sheetIndex', 1);
const COUNT_RANGES = consumer('store/cells.ts', 'arrayRangeCount', 'arrayRangesOf', 1);
const IN_INDEX = consumer('store/cells.ts', 'arrayFormulaIn', 'sheetIndex', 1);
const IN_RANGES = consumer('store/cells.ts', 'arrayFormulaIn', 'arrayRangesOf', 1);
const TOUCHED = (reader: string, n: number) =>
  consumer('store/part-checks.ts', 'touchedPartViolation', reader, n);
const TOUCHED_AFTER = TOUCHED('workbookIndex', 1);
const TOUCHED_BEFORE = TOUCHED('workbookIndex', 2);
const TOUCHED_STYLES = TOUCHED('styleLists', 1);
const TOUCHED_STRINGS = TOUCHED('sharedStringItems', 1);
const STRUCTURE = consumer('structure/structure.ts', 'structureBlocker', 'sheetIndex', 1);

const TOUCHED_CALLS = ['touchedPartViolation', 'touchedPartChecks'];
const ROW_CALLS = [...TOUCHED_CALLS, 'touchedSheetParts'];

/**
 * The consumer IDs that the checks cover, each with the calls that every one of its records must
 * show as nonzero. The two `store.arrayRangesOf` sites are unchanged; the same calls cover them.
 */
export const STORE_CONSUMERS: Readonly<Record<string, readonly string[]>> = {
  [HAS_FORMULA]: ['workbookHasFormula', 'workbookFormulaChecks', 'formulaScans'],
  [RANGES_OF]: ['arrayRangesBuilds', 'arrayRangesVisits'],
  [COUNT_INDEX]: ['arrayRangeCount', 'arrayRangesBuilds'],
  [COUNT_RANGES]: ['arrayRangeCount', 'arrayRangesBuilds'],
  [IN_INDEX]: ['arrayFormulaIn', 'arrayRangesBuilds'],
  [IN_RANGES]: ['arrayFormulaIn', 'arrayRangesBuilds'],
  [TOUCHED_AFTER]: TOUCHED_CALLS,
  [TOUCHED_BEFORE]: TOUCHED_CALLS,
  [TOUCHED_STYLES]: ROW_CALLS,
  [TOUCHED_STRINGS]: ROW_CALLS,
  [STRUCTURE]: ['structureBlocker', 'structureChecks', 'structureSheetVisits'],
  ...TABLE_CONSUMERS,
  ...SAVE_CONSUMERS,
};

const sheet = (name: string, rows: string) => ({ name, rows });
/** A raw `x:c` with an `x:f` of `@t` and `@ref`, and a stored value. */
const master = (ref: string, t: string, range: string, text: string, v: number) =>
  `<c r="${ref}"><f t="${t}" ref="${range}">${text}</f><v>${v}</v></c>`;

const plainBook = (cellXfs: number, strings: number, a1: string): FixtureWorkbook => ({
  sheets: [sheet('S', row(1, [a1]))],
  strings: ['a', 'b'].slice(0, strings),
  styles: {
    cellXfs: Array.from(
      { length: cellXfs - 1 },
      () => '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
    ),
  },
});

/** Two masters: `F1:F2` and `C3:C4`, or a first `@ref` of three parts (not an `ST_Ref`). */
const arrayBook = (firstRef: string): FixtureWorkbook => ({
  sheets: [
    sheet(
      'S',
      row(1, [c('A1', 1), master('F1', 'array', firstRef, 'A1:A2*2', 2)]) +
        row(2, [c('A2', 2), c('F2', 4)]) +
        row(3, [master('C3', 'dataTable', 'C3:C4', '', 0)]) +
        row(4, [c('C4', 0)])
    ),
  ],
});
const PLAIN_ARRAY_BOOK: FixtureWorkbook = {
  sheets: [sheet('S', row(1, [c('A1', 1), c('F1', 2)]) + row(2, [c('A2', 2), c('F2', 4)]))],
};

const formulaBook = (formula: boolean): FixtureWorkbook => ({
  sheets: [
    sheet('S', row(1, [c('A1', 1)])),
    sheet('T', row(1, [c('A1', 1), formula ? c('B1', 2, { f: 'A1*2' }) : c('B1', 2)])),
  ],
});

const structureBook = (inOrder: boolean): FixtureWorkbook => ({
  sheets: [
    sheet('S', row(1, [c('A1', 1)])),
    sheet(
      'T',
      inOrder
        ? row(1, [c('A1', 1)]) + row(2, [c('A2', 2)])
        : row(2, [c('A2', 2)]) + row(1, [c('A1', 1)])
    ),
  ],
});

/** A workbook whose package holds one more part, with a content type override for it. */
const EXTRA = '/xl/extra.xml';
const extraBook: FixtureWorkbook = {
  ...plainBook(2, 2, c('A1', 1)),
  extraParts: [[EXTRA, 'application/xml', new TextEncoder().encode('<extra/>')]],
};

const partOf = (pkg: XlsxPackage, name: string): PackagePart => {
  const part = pkg.parts.get(name);
  if (!part) throw new Error(`the generated workbook has no part ${name}`);
  return part;
};
const firstSheet = (pkg: XlsxPackage): string => {
  const name = workbookIndex(pkg)?.sheets[0]?.partName;
  if (!name) throw new Error('the generated workbook has no first sheet');
  return name;
};
const without = (pkg: XlsxPackage, name: string): XlsxPackage => {
  const parts = new Map(pkg.parts);
  parts.delete(name);
  return { parts };
};
const sheetXml = (pkg: XlsxPackage) => {
  const part = partOf(pkg, firstSheet(pkg));
  if (part.kind !== 'xml') throw new Error('the first sheet is not XML');
  return part.xml;
};

/**
 * `touchedPartViolation` over the first sheet: `before` is the first workbook, and `after` is
 * `before` with the first sheet of the second workbook, as an edit of one row leaves it.
 */
function touchSheet([before, edited]: readonly XlsxPackage[], call: Call): unknown {
  const name = firstSheet(before!);
  const after = withPart(before!, partOf(edited!, name));
  return call('touchedPartViolation', touchedPartViolation)(before!, after, [name]);
}

const SHEET1 = '/xl/worksheets/sheet1.xml';

const CASES: readonly StoreCase[] = [
  {
    check: 'store.calc.has-formula.second-sheet',
    ids: [HAS_FORMULA],
    books: [formulaBook(true)],
    // The second call reads the cached scan of each part: two scans in all.
    expected: { result: [true, true], work: { workbookFormulaChecks: 2, formulaScans: 2 } },
    run: ([pkg], call) => [
      call('workbookHasFormula', workbookHasFormula)(pkg!),
      call('workbookHasFormula', workbookHasFormula)(pkg!),
    ],
  },
  {
    check: 'store.calc.has-formula.none',
    ids: [HAS_FORMULA],
    books: [formulaBook(false)],
    expected: { result: [false, false], work: { workbookFormulaChecks: 2, formulaScans: 2 } },
    run: ([pkg], call) => [
      call('workbookHasFormula', workbookHasFormula)(pkg!),
      call('workbookHasFormula', workbookHasFormula)(pkg!),
    ],
  },
  {
    check: 'store.cells.array-ranges.masters',
    ids: [RANGES_OF, COUNT_INDEX, COUNT_RANGES],
    books: [arrayBook('F1:F2')],
    // One build reads the 6 indexed cells once; the second count reads the cache.
    expected: {
      result: [
        { all: 2, unreadable: 0 },
        { all: 2, unreadable: 0 },
      ],
      work: { arrayRangesBuilds: 1, arrayRangesVisits: 6, sheetIndexBuilds: 1, sheetIndexCells: 6 },
    },
    run: ([pkg], call) => {
      const part = sheetXml(pkg!);
      return [
        call('arrayRangeCount', arrayRangeCount)(part),
        call('arrayRangeCount', arrayRangeCount)(part),
      ];
    },
  },
  {
    check: 'store.cells.array-ranges.none',
    ids: [RANGES_OF, COUNT_INDEX, COUNT_RANGES],
    books: [PLAIN_ARRAY_BOOK],
    expected: {
      result: { all: 0, unreadable: 0 },
      work: { arrayRangesBuilds: 1, arrayRangesVisits: 4, sheetIndexBuilds: 1, sheetIndexCells: 4 },
    },
    run: ([pkg], call) => call('arrayRangeCount', arrayRangeCount)(sheetXml(pkg!)),
  },
  {
    check: 'store.cells.array-range-count.unreadable',
    ids: [RANGES_OF, COUNT_INDEX, COUNT_RANGES],
    books: [arrayBook('F1:F2:F3')],
    expected: {
      result: { all: 2, unreadable: 1 },
      work: { arrayRangesBuilds: 1, arrayRangesVisits: 6 },
    },
    run: ([pkg], call) => call('arrayRangeCount', arrayRangeCount)(sheetXml(pkg!)),
  },
  {
    check: 'store.cells.array-formula-in.meets',
    ids: [IN_INDEX, IN_RANGES],
    books: [arrayBook('F1:F2')],
    expected: { result: ['F1:F2', 'C3:C4'], work: { arrayRangesBuilds: 1, arrayRangesVisits: 6 } },
    run: ([pkg], call) => {
      const part = sheetXml(pkg!);
      const inRange = call('arrayFormulaIn', arrayFormulaIn);
      return [inRange(part, 1, 5, 1, 5), inRange(part, 3, 2, 3, 2)];
    },
  },
  {
    check: 'store.cells.array-formula-in.outside',
    ids: [IN_INDEX, IN_RANGES],
    books: [arrayBook('F1:F2')],
    expected: { result: null, work: { arrayRangesBuilds: 1, arrayRangesVisits: 6 } },
    run: ([pkg], call) => call('arrayFormulaIn', arrayFormulaIn)(sheetXml(pkg!), 0, 0, 1, 4),
  },
  {
    check: 'store.part-checks.no-workbook',
    ids: [TOUCHED_AFTER],
    books: [plainBook(2, 2, c('A1', 1))],
    expected: {
      result: 'the package has no workbook part',
      work: { touchedPartChecks: 1, touchedSheetParts: 0 },
    },
    run: ([before], call) => {
      const after = without(before!, workbookIndex(before!)!.mainPart);
      return call('touchedPartViolation', touchedPartViolation)(before!, after, [SHEET1]);
    },
  },
  {
    check: 'store.part-checks.sheet-row',
    ids: [TOUCHED_AFTER],
    books: [plainBook(2, 2, c('A1', 1)), plainBook(2, 2, c('A1', 2))],
    expected: {
      result: null,
      // One row before, then one visit to find the changed rows and one for the row order.
      work: {
        touchedPartChecks: 1,
        touchedSheetParts: 1,
        touchedChangedRows: 1,
        touchedRowVisits: 3,
      },
    },
    run: touchSheet,
  },
  {
    check: 'store.part-checks.dangling-override',
    ids: [TOUCHED_BEFORE],
    books: [plainBook(2, 2, c('A1', 1)), extraBook],
    expected: {
      result: `a workbook relationship or a content type override names ${EXTRA}, which is missing`,
      work: { touchedPartChecks: 1, touchedSheetParts: 0 },
    },
    run: ([before, extra], call) => {
      const after = withPart(before!, partOf(extra!, CONTENT_TYPES_PART));
      return call('touchedPartViolation', touchedPartViolation)(before!, after, [
        CONTENT_TYPES_PART,
      ]);
    },
  },
  {
    check: 'store.part-checks.held-override',
    ids: [TOUCHED_BEFORE],
    books: [extraBook, extraBook],
    // `before` already names the missing part, which only the index of `before` shows.
    expected: { result: null, work: { touchedPartChecks: 1, touchedSheetParts: 0 } },
    run: ([extra, again], call) => {
      const before = without(extra!, EXTRA);
      const after = withPart(before, partOf(without(again!, EXTRA), CONTENT_TYPES_PART));
      return call('touchedPartViolation', touchedPartViolation)(before, after, [
        CONTENT_TYPES_PART,
      ]);
    },
  },
  {
    check: 'store.part-checks.format-index-past',
    ids: [TOUCHED_STYLES],
    books: [plainBook(1, 2, c('A1', 1)), plainBook(1, 2, c('A1', 1, { s: 1 }))],
    expected: {
      result: `${SHEET1}: cell A1: format index 1 is past the cell formats`,
      work: { touchedPartChecks: 1, touchedSheetParts: 1, touchedChangedRows: 1 },
    },
    run: touchSheet,
  },
  {
    check: 'store.part-checks.format-index-in-list',
    ids: [TOUCHED_STYLES],
    books: [plainBook(2, 2, c('A1', 1)), plainBook(2, 2, c('A1', 1, { s: 1 }))],
    expected: {
      result: null,
      work: { touchedPartChecks: 1, touchedSheetParts: 1, touchedChangedRows: 1 },
    },
    run: touchSheet,
  },
  {
    check: 'store.part-checks.string-index-past',
    ids: [TOUCHED_STRINGS],
    books: [plainBook(2, 1, c('A1', 1)), plainBook(2, 1, c('A1', 1, { t: 's' }))],
    expected: {
      result: `${SHEET1}: cell A1: shared string index is past the table`,
      work: { touchedPartChecks: 1, touchedSheetParts: 1, touchedChangedRows: 1 },
    },
    run: touchSheet,
  },
  {
    check: 'store.part-checks.string-index-in-table',
    ids: [TOUCHED_STRINGS],
    books: [plainBook(2, 2, c('A1', 1)), plainBook(2, 2, c('A1', 1, { t: 's' }))],
    expected: {
      result: null,
      work: { touchedPartChecks: 1, touchedSheetParts: 1, touchedChangedRows: 1 },
    },
    run: touchSheet,
  },
  {
    check: 'store.structure.other-sheet-out-of-order',
    ids: [STRUCTURE],
    books: [structureBook(false)],
    expected: {
      result: { code: 'invalid-sheet', detail: 'T: row-out-of-order at 1' },
      work: { structureChecks: 1, structureSheetVisits: 2 },
    },
    run: ([pkg], call) => call('structureBlocker', structureBlocker)(pkg!, 'S'),
  },
  {
    check: 'store.structure.rows-in-order',
    ids: [STRUCTURE],
    books: [structureBook(true)],
    expected: { result: null, work: { structureChecks: 1, structureSheetVisits: 2 } },
    run: ([pkg], call) => call('structureBlocker', structureBlocker)(pkg!, 'S'),
  },
];

/** The fixed checks, in run order: the store, table and save checks. */
export const STORE_CASES: readonly StoreCase[] = [...CASES, ...TABLE_CASES, ...SAVE_CASES];

/** The allowlist of check IDs, in run order. */
export const STORE_CHECK_IDS: readonly string[] = STORE_CASES.map((k) => k.check);

/**
 * An encoder of call arguments for the input digest. A number, a string, a boolean, `null` and
 * `undefined` stay as they are, and an array is encoded item by item. A package, a part or a
 * parsed part that comes from a workbook of the check becomes its origin: the workbook number
 * and the part name. A package that a check composes becomes the origin of each of its parts.
 * Any other value has no stable encoding, so the check fails.
 */
function argumentEncoder(pkgs: readonly XlsxPackage[]): (value: unknown) => unknown {
  const origin = new Map<object, string>();
  pkgs.forEach((pkg, i) => {
    origin.set(pkg, `book${i}`);
    for (const [name, part] of pkg.parts) {
      origin.set(part, `book${i}:${name}`);
      if (part.kind === 'xml') origin.set(part.xml, `book${i}:${name}:xml`);
    }
  });
  const encode = (value: unknown): unknown => {
    if (value === undefined) return { undefined: true };
    if (value === null || typeof value !== 'object') {
      if (typeof value === 'function' || typeof value === 'symbol' || typeof value === 'bigint')
        throw new Error('an argument has no stable encoding');
      return value;
    }
    if (Array.isArray(value)) return value.map(encode);
    const known = origin.get(value);
    if (known) return { from: known };
    const parts = (value as Partial<XlsxPackage>).parts;
    if (parts instanceof Map)
      return {
        package: [...parts]
          .map(([name, part]: [string, PackagePart]) => {
            const from = origin.get(part);
            if (!from) throw new Error('a part of an argument has no origin');
            return [name, from];
          })
          .sort((a, b) => (a[0]! < b[0]! ? -1 : a[0]! > b[0]! ? 1 : 0)),
      };
    throw new Error('an argument has no stable encoding');
  };
  return encode;
}

/** The outcome code: the result, then each pinned counter, by name. */
function outcome(result: unknown, work: Readonly<Record<string, number>>): string {
  const pins = Object.keys(work)
    .sort()
    .map((k) => `;${k}=${work[k]}`);
  return `result=${JSON.stringify(result ?? null)}${pins.join('')}`;
}

/**
 * The table work counters that a record observes, each as `table.<name>`. `cacheEvictions` is
 * left out: the styles cache of the table index shares it, has no reset, and drops an earlier
 * entry only when the collector has released its key, so its count depends on collection.
 */
const TABLE_COUNTERS = (
  Object.keys(tableWorkTestRecorder().snapshot()) as TableWorkCounter[]
).filter((name) => name !== 'cacheEvictions');

function open(bytes: Uint8Array): XlsxPackage {
  const read = readXlsx(bytes);
  if (!read.ok) throw new Error('the generated workbook does not open');
  return read.pkg;
}

/**
 * Runs every check and returns one record for each check and consumer ID. A check that throws
 * gives the outcome `error`, never a pass.
 */
export function storeChecks(cases: readonly StoreCase[] = STORE_CASES): StoreCheck[] {
  const probe = workProbeTestRecorder();
  const index = sheetIndexTestRecorder();
  const tables = tableWorkTestRecorder();
  const definitions = tableDefinitionCacheTestHooks();
  const sheets = tableSheetCacheTestHooks();
  const out: StoreCheck[] = [];
  for (const k of cases) {
    const bytes = k.books.map(buildXlsx);
    const pkgs = bytes.map(open);
    const encode = argumentEncoder(pkgs);
    const entries: Record<string, number> = {};
    // Each executed call, with its arguments as they were at the call: the digest covers them.
    const transcript: unknown[] = [];
    const call: Call =
      (name, fn) =>
      (...args) => {
        entries[name] = (entries[name] ?? 0) + 1;
        transcript.push([name, args.map(encode)]);
        return fn(...args);
      };
    probe.reset();
    index.reset();
    // Each check starts with cold table caches, so a cache hit comes from the check itself.
    definitions.clear();
    sheets.clear();
    tables.reset();
    let actual: string;
    let observed: Record<string, number> = {};
    try {
      const result = k.run(pkgs, call);
      const work = probe.snapshot();
      observed = { sheetIndexBuilds: index.builds, sheetIndexCells: index.cells };
      for (const name of workCounterNames()) observed[name] = work[name];
      const tableWork = tables.snapshot();
      for (const name of TABLE_COUNTERS) observed[`table.${name}`] = tableWork[name];
      const pinned: Record<string, number> = {};
      for (const name of Object.keys(k.expected.work)) pinned[name] = observed[name] ?? Number.NaN;
      actual = outcome(result, pinned);
    } catch {
      actual = 'error';
    }
    const calls: Record<string, number> = { ...entries };
    for (const [name, n] of Object.entries(observed)) if (n !== 0) calls[name] = n;
    const hash = createHash('sha256').update(k.check).update('\0');
    for (const b of bytes) hash.update(createHash('sha256').update(b).digest('hex')).update('\0');
    const inputDigest = hash.update(JSON.stringify(transcript)).digest('hex');
    const expected = outcome(k.expected.result, k.expected.work);
    for (const id of k.ids) out.push({ id, check: k.check, expected, actual, inputDigest, calls });
  }
  return out;
}

/**
 * The problems of a set of records against the consumer IDs, empty when every ID is verified.
 * An ID fails without a record, with a record whose `actual` is not `expected`, with a record
 * that misses a required call, or with one expected outcome only (no fault control).
 */
export function verifyStoreChecks(
  records: readonly StoreCheck[],
  ids: readonly string[] = Object.keys(STORE_CONSUMERS)
): string[] {
  const problems: string[] = [];
  const seen = new Set<string>();
  const allowed = new Set(STORE_CHECK_IDS);
  for (const r of records) {
    const key = `${r.id} ${r.check}`;
    if (seen.has(key)) problems.push(`${key}: duplicate record`);
    seen.add(key);
    if (!allowed.has(r.check)) problems.push(`${key}: check is not in the allowlist`);
    if (!/^[0-9a-f]{64}$/.test(r.inputDigest)) problems.push(`${key}: input digest is not SHA-256`);
  }
  for (const id of ids) {
    const required = STORE_CONSUMERS[id];
    if (!required) {
      problems.push(`${id}: no check covers the site`);
      continue;
    }
    const mine = records.filter((r) => r.id === id);
    if (mine.length === 0) problems.push(`${id}: no record`);
    for (const r of mine) {
      if (r.actual !== r.expected) problems.push(`${id} ${r.check}: outcome is not verified`);
      for (const name of required)
        if (!((r.calls[name] ?? 0) > 0)) problems.push(`${id} ${r.check}: no call of ${name}`);
    }
    if (new Set(mine.map((r) => r.expected)).size < 2)
      problems.push(`${id}: no fault control with another outcome`);
  }
  return problems;
}
