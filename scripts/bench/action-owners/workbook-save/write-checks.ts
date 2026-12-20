// Executed checks of the cached results write of core (server task 2.4; design section 5 of the
// change `server-workbook-calculation`). Each check opens a small synthetic workbook, makes the
// production save-copy store over it (`createSaveCopyStore`), and passes one typed write
// (`cachedResultsWrite`) to its `transact` at base revision 0: the path of the server save copy.
// No result is calculated: each is supplied by the check.
//
// The write reads the workbook index once (`applyCachedResults`), the sheet index of the pinned
// part of each named sheet (`sheetWithResults` through `sheetPart`), and, when the package
// changed, the touched part check of the store (`#writeCachedResults`). By ECMA-376 Part 1: a result goes in `x:v` (`ST_Xstring`, 18.3.1.96)
// of the cell (`x:c`, `CT_Cell`, 18.3.1.4) after its `x:f` (`CT_CellFormula`, 18.3.1.40); a sheet
// that is not current gets `x:sheetCalcPr/@fullCalcOnLoad` (`CT_SheetCalcPr`, 18.3.1.79); a
// current workbook clears `x:calcPr/@fullCalcOnLoad` and sets `@calcCompleted` to 1, and an
// incomplete one keeps both set (`CT_CalcPr`, 18.2.2).
//
// The cases also cover the corrections of the task review: a shared child takes the identity of
// its master text moved by its offset (`ST_CellFormulaType`, 18.18.6), a cached value with an
// element child is refused, and a current sheet with an `x:f` that the cells do not hold
// directly is refused. Each store takes one write.
import {
  attr,
  cachedResultsWrite,
  cellKey,
  child,
  createSaveCopyStore,
  sheetIndex,
  workbookIndex,
  xmlPartOf,
  type CachedResults,
  type XlsxPackage,
} from '../../../../packages/core/src/store/index.ts';
import { readXlsx } from '../../../../packages/core/src/store/package/package.ts';
import { WorkbookDocumentStore } from '../../../../packages/core/src/store/store/document-store.ts';
import { readZip, writeZip } from '../../../../packages/ooxml-core/src/index.ts';
import { buildXlsx, c, row, type FixtureWorkbook } from '../../../fixtures/builder.ts';
import { code, runCase, type Observation } from '../supervisor/observe.ts';
import { loadedIdentity } from './harness.ts';
import { APPLY_BOOK, APPLY_SHEETS, SHEET_CELLS, SHEET_PART, WRITE_PARTS } from './subjects.ts';

/** The harness identity of this family, taken when the module loads: the code that runs. */
export const WRITE_IDENTITY = loadedIdentity('write');

/** The workbooks of the checks. */
export type BookName =
  | 'incomplete'
  | 'complete'
  | 'more'
  | 'shared'
  | 'markup'
  | 'wrapped'
  | 'wrapped-sheet-flag'
  | 'wrapped-book-flag';

const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
/** `inner` inside an element of an ignorable namespace whose content a reader processes. */
export const processed = (inner: string): string =>
  `<u:keep xmlns:mc="${MC}" xmlns:u="urn:synthetic:test" mc:Ignorable="u" mc:ProcessContent="u:keep">${inner}</u:keep>`;

/** The bytes of a workbook with its `x:calcPr` inside a processed element. */
export function withWrappedCalc(bytes: Uint8Array): Uint8Array {
  const zip = readZip(bytes);
  if (!zip.ok) throw new Error('the synthetic workbook does not open');
  const entries = new Map(zip.entries);
  const text = new TextDecoder().decode(entries.get('/xl/workbook.xml')!);
  const next = text.replace(/<calcPr[^>]*>/, (m) => processed(m));
  if (next === text) throw new Error('the synthetic workbook has no calcPr');
  entries.set('/xl/workbook.xml', new TextEncoder().encode(next));
  return writeZip(entries);
}

/** The `x:sheetCalcPr` of `Totals` in `wrapped-sheet-flag`: inside a processed element. */
export const WRAPPED_SHEET_FLAG = processed('<sheetCalcPr fullCalcOnLoad="1"/>');

/** The cells of `Totals` row 1 in the books that change them. */
const TOTALS_ROW: Partial<Record<BookName, readonly string[]>> = {
  // A shared group over B1:C1: the child C1 has the master text moved one column.
  shared: [
    '<c r="B1"><f t="shared" ref="B1:C1" si="0">Inputs!A1*2</f><v>999</v></c>',
    '<c r="C1"><f t="shared" si="0"/><v>1</v></c>',
  ],
  // The cached value of B1 holds an element child.
  markup: ['<c r="B1"><f>Inputs!A1*2</f><v>999<b/></v></c>', '<c r="C1"><f>B1+1</f><v>1</v></c>'],
  // The formula of C1 is inside an element of another namespace: not a direct `x:f`.
  wrapped: [
    '<c r="B1"><f>Inputs!A1*2</f><v>999</v></c>',
    '<c r="C1"><wrap xmlns="urn:example:wrap"><f xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">B1+1</f></wrap><v>1</v></c>',
  ],
};

/**
 * `Inputs!A1` = 2. `Totals!B1` = `Inputs!A1*2` with the old cache 999, `Totals!C1` = `B1+1` with
 * the old cache 1. `incomplete` records an incomplete calculation, `complete` records none.
 * `more` is `incomplete` with the sheet `More`, whose formula `1+1` no write names.
 */
export function saveBook(name: BookName = 'incomplete'): FixtureWorkbook {
  const more = name === 'more';
  const changed = TOTALS_ROW[name];
  return {
    calcPr:
      name === 'complete'
        ? 'calcId="191029"'
        : 'calcId="191029" fullCalcOnLoad="1" calcCompleted="0"',
    sheets: [
      { name: 'Inputs', rows: row(1, [c('A1', 2)]) },
      {
        name: 'Totals',
        ...(name === 'wrapped-sheet-flag' ? { beforeMerges: WRAPPED_SHEET_FLAG } : {}),
        rows: row(
          1,
          changed ?? [
            '<c r="B1"><f>Inputs!A1*2</f><v>999</v></c>',
            '<c r="C1"><f>B1+1</f><v>1</v></c>',
          ]
        ),
      },
      ...(more ? [{ name: 'More', rows: row(1, ['<c r="A1"><f>1+1</f><v>2</v></c>']) }] : []),
    ],
  };
}

/** The bytes of a book: `wrapped-book-flag` is `incomplete` with its `x:calcPr` wrapped. */
export function bookBytes(name: BookName): Uint8Array {
  return name === 'wrapped-book-flag'
    ? withWrappedCalc(buildXlsx(saveBook('incomplete')))
    : buildXlsx(saveBook(name));
}

const num = (value: number) => ({ type: 'number', value }) as const;
const B1 = (value: number | null) =>
  ({
    ref: 'B1',
    formula: { type: 'normal', text: 'Inputs!A1*2' },
    result: value === null ? null : num(value),
  }) as const;
const C1 = (value: number | null) =>
  ({
    ref: 'C1',
    formula: { type: 'normal', text: 'B1+1' },
    result: value === null ? null : num(value),
  }) as const;

const shared = (text: string, ref: string, value: number) =>
  ({ ref, formula: { type: 'shared', text }, result: num(value) }) as const;

/** The results of each case, by name. */
export const RESULTS = {
  /** Both results; the sheet and the workbook are current. */
  current: {
    sheets: [{ sheet: 'Totals', current: true, cells: [B1(4), C1(5)] }],
    workbookCurrent: true,
  },
  /** B1 only; C1 keeps its old cache; the sheet and the workbook are not current. */
  partial: {
    sheets: [{ sheet: 'Totals', current: false, cells: [B1(4), C1(null)] }],
    workbookCurrent: false,
  },
  /** A result for another formula than the cell holds. */
  stale: {
    sheets: [
      {
        sheet: 'Totals',
        current: false,
        cells: [{ ref: 'B1', formula: { type: 'normal', text: 'Inputs!A1*3' }, result: num(6) }],
      },
    ],
    workbookCurrent: false,
  },
  /** A current sheet that names one of its two formulas. */
  unproven: {
    sheets: [{ sheet: 'Totals', current: true, cells: [B1(4)] }],
    workbookCurrent: false,
  },
  /** A text result for B1 on a sheet that is not current: B1 becomes a text cache. */
  text: {
    sheets: [
      {
        sheet: 'Totals',
        current: false,
        cells: [
          {
            ref: 'B1',
            formula: { type: 'normal', text: 'Inputs!A1*2' },
            result: { type: 'string', value: 'ab' },
          },
        ],
      },
    ],
    workbookCurrent: false,
  },
  /** The two cells of the shared group: C1 names the master text moved one column. */
  shared: {
    sheets: [
      {
        sheet: 'Totals',
        current: true,
        cells: [shared('Inputs!A1*2', 'B1', 4), shared('Inputs!B1*2', 'C1', 0)],
      },
    ],
    workbookCurrent: true,
  },
  /** The shared child names the master text without the move. */
  sharedUnmoved: {
    sheets: [
      {
        sheet: 'Totals',
        current: true,
        cells: [shared('Inputs!A1*2', 'B1', 4), shared('Inputs!A1*2', 'C1', 0)],
      },
    ],
    workbookCurrent: true,
  },
  /** No sheet: only the workbook flags of an incomplete calculation. */
  flagsOnly: { sheets: [], workbookCurrent: false },
} satisfies Record<string, CachedResults>;
export type ResultsName = keyof typeof RESULTS;

/** The store that takes a write. A fault control gives another. */
export type StoreStep = (pkg: XlsxPackage) => {
  transact: (
    ops: readonly [ReturnType<typeof cachedResultsWrite>],
    o: { baseRevision: 0 }
  ) =>
    { ok: true; revision: number } | { ok: false; rejection: { code: string; subject?: string } };
  readonly package: XlsxPackage;
};
export const saveCopyStore: StoreStep = (pkg) => createSaveCopyStore(pkg);
/** A live store over the same package: a write sent to the wrong store. */
export const liveStore: StoreStep = (pkg) => new WorkbookDocumentStore(pkg) as never;

/**
 * The stored `x:v` of a cell of a sheet as a small count, `str` for a text cache (`t="str"`,
 * `ST_CellType`, 18.18.11), or `none`. A text value is never copied into a code.
 */
function cached(pkg: XlsxPackage, sheet: string, r: number, col: number): number | string {
  const entry = workbookIndex(pkg)!.sheets.find((s) => s.name === sheet)!;
  const part = xmlPartOf(pkg, entry.partName)!;
  const el = sheetIndex(part).cells.get(cellKey(r, col))?.el;
  if (el && attr(el, 't') === 'str') return 'str';
  const v = el ? child(el, 'x:v') : undefined;
  const text = v?.children.find((n) => n.type === 'text');
  const n = text && 'value' in text ? Number(text.value) : Number.NaN;
  return Number.isSafeInteger(n) && n >= 0 && n <= 9999 ? n : 'none';
}

/** `set` when the flag of a worksheet or of the workbook is `1`, else `none`. */
function flags(pkg: XlsxPackage) {
  const index = workbookIndex(pkg)!;
  const book = child(xmlPartOf(pkg, index.mainPart)!.root, 'x:calcPr');
  const totals = index.sheets.find((s) => s.name === 'Totals')!;
  const sheet = child(xmlPartOf(pkg, totals.partName)!.root, 'x:sheetCalcPr');
  const on = (v: string | undefined) => (v === '1' || v === 'true' ? 'set' : 'none');
  return {
    sheet: on(sheet && attr(sheet, 'fullCalcOnLoad')),
    full: on(book && attr(book, 'fullCalcOnLoad')),
    // `calcCompleted` defaults to true: absent is `set`.
    done: book && attr(book, 'calcCompleted') === '0' ? 'none' : 'set',
  };
}

/** The parts whose object the write replaced. */
const changedParts = (a: XlsxPackage, b: XlsxPackage) =>
  [...b.parts].filter(([name, part]) => a.parts.get(name) !== part).length;

/** One write on `book`, through `store`: its outcome, the caches and flags, and the parts. */
export function writeOutcome(
  book: FixtureWorkbook | Uint8Array,
  results: CachedResults,
  store: StoreStep
): string {
  const read = readXlsx(book instanceof Uint8Array ? book : buildXlsx(book));
  if (!read.ok) throw new Error('the synthetic workbook does not open');
  const s = store(read.pkg);
  const r = s.transact([cachedResultsWrite(results)], { baseRevision: 0 });
  const f = flags(s.package);
  const facts: [string, string | number][] = [
    ['b1', cached(s.package, 'Totals', 0, 1)],
    ['c1', cached(s.package, 'Totals', 0, 2)],
    ['sheet', f.sheet],
    ['full', f.full],
    ['done', f.done],
    ['parts', changedParts(read.pkg, s.package)],
  ];
  if (!r.ok)
    return code([['refused', r.rejection.code], ...facts.slice(0, 2), ['parts', facts[5]![1]]]);
  return code([['rev', r.revision], ...facts]);
}

export interface WriteCase {
  readonly ids: readonly string[];
  readonly check: string;
  readonly role: Observation['role'];
  readonly book: BookName;
  readonly results: ResultsName;
  readonly expected: string;
}

/** The sites of a write that names the sheet `Totals`. */
const NAMED = [APPLY_BOOK, APPLY_SHEETS, SHEET_CELLS, SHEET_PART];
const W = 'workbook-save.write';

// Each outcome is counted by hand from the workbook and the results. A changed part is the
// worksheet `Totals` (new `x:v`, or a new `x:sheetCalcPr`) and the workbook part (new flags).
export const WRITE_CASES: readonly WriteCase[] = [
  {
    // Both caches, no sheet flag, and a current workbook: two parts.
    ids: [...NAMED, WRITE_PARTS],
    check: `${W}.current`,
    role: 'positive',
    book: 'incomplete',
    results: 'current',
    expected: 'rev-1.b1-4.c1-5.sheet-none.full-none.done-set.parts-2',
  },
  {
    // B1 only: C1 keeps 1, the sheet gets its flag, and the workbook flags stay: one part.
    ids: [...NAMED, WRITE_PARTS],
    check: `${W}.partial`,
    role: 'positive',
    book: 'incomplete',
    results: 'partial',
    expected: 'rev-1.b1-4.c1-1.sheet-set.full-set.done-none.parts-1',
  },
  {
    // No sheet is named, on a workbook that records no calculation state: the workbook part
    // gets both flags of an incomplete calculation: one part. No sheet index is read.
    ids: [APPLY_BOOK, WRITE_PARTS],
    check: `${W}.flags-only`,
    role: 'positive',
    book: 'complete',
    results: 'flagsOnly',
    expected: 'rev-1.b1-999.c1-1.sheet-none.full-set.done-none.parts-1',
  },
  {
    // A text result: B1 holds a text cache, C1 keeps 1, the sheet gets its flag, and the workbook
    // flags stay. The touched part check runs on the worksheet and passes: one part.
    ids: [...NAMED, WRITE_PARTS],
    check: `${W}.text-result`,
    role: 'control',
    book: 'incomplete',
    results: 'text',
    expected: 'rev-1.b1-str.c1-1.sheet-set.full-set.done-none.parts-1',
  },
  {
    // The cell holds another formula: refused at B1, nothing changes.
    ids: NAMED,
    check: `${W}.stale-formula`,
    role: 'control',
    book: 'incomplete',
    results: 'stale',
    expected: 'refused-stale-revision.b1-999.c1-1.parts-0',
  },
  {
    // A current sheet whose proof finds C1 without a result: refused, nothing changes.
    ids: NAMED,
    check: `${W}.unproven-sheet`,
    role: 'control',
    book: 'incomplete',
    results: 'unproven',
    expected: 'refused-bad-value.b1-999.c1-1.parts-0',
  },
  {
    // A current workbook with a formula on `More`, which no write names: refused after the sheet
    // write, nothing changes.
    ids: [APPLY_BOOK],
    check: `${W}.unnamed-formula-sheet`,
    role: 'control',
    book: 'more',
    results: 'current',
    expected: 'refused-bad-value.b1-999.c1-1.parts-0',
  },
  {
    // The shared child takes 0, the master 4: the sheet and the workbook are current, two parts.
    ids: [...NAMED, WRITE_PARTS],
    check: `${W}.shared-child`,
    role: 'positive',
    book: 'shared',
    results: 'shared',
    expected: 'rev-1.b1-4.c1-0.sheet-none.full-none.done-set.parts-2',
  },
  {
    // The child identity is the moved master text: the unmoved text is refused at C1.
    ids: NAMED,
    check: `${W}.shared-unmoved`,
    role: 'control',
    book: 'shared',
    results: 'sharedUnmoved',
    expected: 'refused-stale-revision.b1-999.c1-1.parts-0',
  },
  {
    // A result would drop the element child of the cached value of B1: refused, B1 keeps 999.
    ids: NAMED,
    check: `${W}.value-markup`,
    role: 'control',
    book: 'markup',
    results: 'current',
    expected: 'refused-cell-alternate-content.b1-999.c1-1.parts-0',
  },
  {
    // B1 is the only direct formula and has its result, but the part holds the wrapped formula of
    // C1: the sheet cannot be current, nothing changes.
    ids: NAMED,
    check: `${W}.wrapped-formula`,
    role: 'control',
    book: 'wrapped',
    results: 'unproven',
    expected: 'refused-bad-value.b1-999.c1-1.parts-0',
  },
  {
    // The `x:sheetCalcPr` of `Totals` is inside a processed element: its flag has no one place,
    // so the sheet is refused before its cells, nothing changes.
    ids: NAMED,
    check: `${W}.wrapped-sheet-flag`,
    role: 'control',
    book: 'wrapped-sheet-flag',
    results: 'current',
    expected: 'refused-invalid-part.b1-999.c1-1.parts-0',
  },
  {
    // The `x:calcPr` of the workbook is inside a processed element: refused before any sheet is
    // read, nothing changes.
    ids: [APPLY_BOOK],
    check: `${W}.wrapped-book-flag`,
    role: 'control',
    book: 'wrapped-book-flag',
    results: 'current',
    expected: 'refused-invalid-part.b1-999.c1-1.parts-0',
  },
];

/** Runs the write checks. A fault control passes another store, workbook or results. */
export async function writeChecks(
  store: StoreStep = saveCopyStore,
  cases: readonly WriteCase[] = WRITE_CASES,
  variant: (k: WriteCase) => { book: FixtureWorkbook | Uint8Array; results: CachedResults } = (
    k
  ) => ({
    book: bookBytes(k.book),
    results: RESULTS[k.results],
  })
): Promise<Observation[]> {
  const out: Observation[] = [];
  for (const k of cases) {
    const { book, results } = variant(k);
    for (const id of k.ids)
      out.push(
        await runCase({
          id,
          check: k.check,
          adapter: 'core',
          state: 'active',
          role: k.role,
          input: {
            harness: 'save-copy-store',
            source: WRITE_IDENTITY.digest,
            book: k.book,
            results: k.results,
            check: k.check,
          },
          expected: k.expected,
          run: async () => writeOutcome(book, results, store),
        })
      );
  }
  return out;
}
