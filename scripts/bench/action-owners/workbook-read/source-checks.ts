// Executed checks of the reader sites of the workbook source (server task 2.2, design section 2,
// items 1 and 6, and section 3). Each check calls the real functions of
// `packages/server/src/workbook-source` on a committed generated fixture, or on a workbook that
// the fixture builder generates here, and records the result with the work that the store, the
// pivot preview and the source counted. The expected values come from the fixture catalogs
// (`ITEMS_CELLS`, `WORKED_SOURCE`, `SALES`), not from the reader.
//
// The content, by ECMA-376 Part 1:
// - Cells `x:c` (`CT_Cell`, 18.3.1.4) in rows `x:row` (`CT_Row`, 18.3.1.73); strings are items of
//   the shared string table (`x:sst`, `CT_Sst`, 18.4.9) through `@t="s"` (`ST_CellType`,
//   18.18.11); formulas `x:f` (`CT_CellFormula`, 18.3.1.40) with a cached `x:v` (18.3.1.96).
// - `x:calcPr` (`CT_CalcPr`, 18.2.2): `fullCalcOnLoad` marks every stored result stale.
// - Each `x:sheet` names a sheet (`CT_Sheet`, 18.2.19). The package reader of core refuses a
//   package without a workbook part before the snapshot looks it up, so the workbook index check
//   of `openWorkbookSnapshot` refuses no package that core reads; the full calculation workbook
//   is its control.
// - A shared string item `x:si` (`CT_Rst`, 18.4.8) with a child in another namespace hides text
//   that core does not read. The order of the items of `x:sst` (`CT_Sst`, 18.4.9: `x:si` items,
//   then at most one `x:extLst`) is not proven when an item follows `x:extLst`. Either makes the
//   value `unknown` (`valueOpaque`).
// - A text value of more than 64 KiB of UTF-8 is `too-large`, with its length in UTF-16 code
//   units, never cut.
// - A pivot table report's output range is `x:location/@ref` (`CT_Location`, 18.10.1.49).
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import {
  readXlsx,
  sheetNameKey,
  WorkbookDocumentStore,
} from '../../../../packages/core/src/store/index.ts';
import { pivotWorkTestRecorder } from '../../../../packages/core/src/store/pivot/pivot-work.ts';
import { sheetIndexTestRecorder } from '../../../../packages/core/src/store/workbook/sheet-index.ts';
import {
  provenCellSource,
  proofLayer,
} from '../../../../packages/server/src/workbook-source/proven-source.ts';
import {
  MIN_PAGE_BYTES,
  readStoredPage,
  type ReadCell,
  type ReadCursor,
} from '../../../../packages/server/src/workbook-source/read-pages.ts';
import { snapshotCellSource } from '../../../../packages/server/src/workbook-source/sheet-reader.ts';
import {
  captureSnapshot,
  openWorkbookSnapshot,
  sheetIndexOf,
  snapshotState,
  type WorkbookSnapshot,
} from '../../../../packages/server/src/workbook-source/snapshot.ts';
import { buildXlsx, c, row } from '../../../fixtures/builder.ts';
import { ITEMS_CELLS, ITEMS_SHEET } from '../../../fixtures/items-catalog.ts';
import { SALES, WORKED_SOURCE } from '../../../fixtures/pivot-report-cases.ts';
import { code, runCase, type Facet, type Observation } from '../supervisor/observe.ts';
import { loadedIdentity } from './harness.ts';
import { routeCounts, sameCounts } from './package-route.ts';
import {
  CAPTURE,
  CAPTURE_STORE,
  CELL_SOURCE,
  OPEN_CAPTURE,
  OPEN_CHECK,
  PAGE_ITEM_VALUE,
  PAGE_STRINGS,
  PAGE_VALUE,
  REPORT_BOOK,
  REPORT_STRINGS,
  SHEET_DATA,
  SHEET_INDEX,
  VALUE_OPAQUE,
} from './subjects.ts';

/** The harness identity of this family, taken when the module loads: the code that runs. */
export const SOURCE_IDENTITY = loadedIdentity('source');

const ROOT = join(import.meta.dir, '../../../..');
export const ITEMS_PATH = 'fixtures/items/items-manual.xlsx';
export const PIVOT_PATH = 'fixtures/pivot/pivot-shared-cache.xlsx';

const items = () => new Uint8Array(readFileSync(join(ROOT, ITEMS_PATH)));
const pivot = () => new Uint8Array(readFileSync(join(ROOT, PIVOT_PATH)));

/** A1 reference to a 0-based row and column, for the catalog cells only. */
function at(ref: string): { row: number; col: number } {
  const m = /^([A-Z]+)([1-9][0-9]*)$/.exec(ref);
  if (!m) throw new Error('catalog reference');
  let col = 0;
  for (const ch of m[1]!) col = col * 26 + (ch.charCodeAt(0) - 64);
  return { row: Number(m[2]) - 1, col: col - 1 };
}

/** The catalog cells in sheet order. Keep the type and the formula position. */
const CATALOG = ITEMS_CELLS.map((cell) => ({
  ...at(cell.ref),
  value: cell.value,
  formula: cell.formula !== undefined,
})).sort((a, b) => a.row - b.row || a.col - b.col);
const CATALOG_FORMULAS = ITEMS_CELLS.filter((cell) => cell.formula !== undefined).length;
const D4 = ITEMS_CELLS.find((cell) => cell.ref === 'D4')!;
/** The UTF-16 code units of the distinct strings of the catalog: each item is read once. */
const CATALOG_UNITS = [
  ...new Set(ITEMS_CELLS.flatMap((cell) => (typeof cell.value === 'string' ? [cell.value] : []))),
].reduce((n, text) => n + text.length, 0);
const A1 = ITEMS_CELLS.find((cell) => cell.ref === 'A1')!;

/** A generated workbook that asks for a full calculation on load. */
const fullCalcBook = () =>
  buildXlsx({
    calcPr: 'calcId="1" fullCalcOnLoad="1"',
    sheets: [{ name: 'S', rows: row(1, [c('A1', 1), c('B1', 2, { f: 'A1*2' })]) }],
  });

/**
 * A generated workbook whose `x:sheets` (`CT_Sheets`, ECMA-376 Part 1, 18.2.20) holds an element of
 * another namespace after its `x:sheet` (18.2.19): the sheet list has no single order.
 */
const ambiguousBook = () =>
  buildXlsx({
    sheets: [{ name: 'S', rows: row(1, [c('A1', 1)]) }],
    extraSheets: '<q:z xmlns:q="urn:example:q"/>',
  });

/**
 * An element in an ignorable namespace (ECMA-376 Part 3, 7.2; declared on the element itself,
 * 9.2) inside the text of a cell value, `x:v` (18.3.1.96), or of a formula, `x:f` (18.3.1.40).
 * A reader removes it or, when it knows the namespace, reads it, so the text has no single value.
 */
const MARK =
  '<q:z xmlns:q="urn:example:q" ' +
  'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="q"/>';
/**
 * A1 and B1 plain, A2 with a marked value, B2 with a marked formula: the same texts otherwise. A
 * fault control builds it with an empty mark.
 */
export const markupBook = (mark = MARK) =>
  buildXlsx({
    sheets: [
      {
        name: 'S',
        rows:
          '<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f>A1*2</f><v>2</v></c></row>' +
          `<row r="2"><c r="A2"><v>1${mark}</v></c><c r="B2"><f>A1*2${mark}</f><v>2</v></c></row>`,
      },
    ],
  });

/** A generated worksheet whose rows are out of order (`CT_Row` needs ascending `@r`). */
const unorderedBook = () =>
  buildXlsx({
    strings: ['x'],
    sheets: [{ name: 'S', rows: row(2, [c('A2', 2)]) + row(1, [c('A1', 0, { t: 's' })]) }],
  });

/** A text of more than 64 KiB of UTF-8 in fewer than 64 Ki UTF-16 code units. */
export const LONG_UNITS = 40_000;
const LONG_TEXT = '\u00e9'.repeat(LONG_UNITS);

/** A generated worksheet with a long shared string item at A1 and a long inline string at A2. */
const longBook = () =>
  buildXlsx({
    strings: [LONG_TEXT],
    sheets: [{ name: 'S', rows: row(1, [c('A1', 0, { t: 's' })]) + row(2, [c('A2', LONG_TEXT)]) }],
  });

/** A rich text item of two runs, read as one text. */
const RUNS = '<si><r><t>b</t></r><r><t>c</t></r></si>';
/** An item with a child in another namespace: text that core does not read. */
const HIDDEN = '<si><t>b</t><q:z xmlns:q="urn:example:q"/></si>';

/** A generated worksheet whose A2 names the second shared string item. */
const itemBook = (raw: readonly string[]) =>
  buildXlsx({
    strings: ['a'],
    rawStrings: raw,
    sheets: [
      { name: 'S', rows: row(1, [c('A1', 0, { t: 's' })]) + row(2, [c('A2', 1, { t: 's' })]) },
    ],
  });
const runsBook = () => itemBook([RUNS]);
const hiddenBook = () => itemBook([HIDDEN]);
/** `x:extLst` before the second item: the order of the items is not proven. */
const unorderedItems = () => itemBook(['<extLst/>', '<si><t>b</t></si>']);

function open(bytes: Uint8Array) {
  const r = openWorkbookSnapshot(bytes);
  if (!r.ok) throw new Error('open');
  return r;
}

const yes = (b: boolean) => (b ? 'yes' : 'no');

/** Reads every page of a sheet with `maxCells` cells a page. Stops after 32 pages. */
function readAll(snapshot: WorkbookSnapshot, maxCells: number, sheet = 0) {
  const cells: ReadCell[] = [];
  let after: ReadCursor | undefined;
  let pages = 0;
  let visits = 0;
  let units = 0;
  for (; pages < 32;) {
    const r = readStoredPage(snapshot, null, {
      revision: snapshot.revision,
      generation: 0,
      sheet,
      r0: 0,
      c0: 0,
      r1: 1_048_575,
      c1: 16_383,
      maxCells,
      ...(after ? { after } : {}),
    });
    if (!r.ok) return { refusal: r.refusal, cells, pages, visits, units };
    pages += 1;
    visits += r.page.work.keysVisited;
    units += r.page.work.textUnits;
    cells.push(...r.page.cells);
    if (!r.page.next) break;
    after = r.page.next;
  }
  return { refusal: 'none', cells, pages, visits, units };
}

function matchesItems(cells: readonly ReadCell[]): boolean {
  return (
    cells.length === CATALOG.length &&
    CATALOG.every((expected, i) => {
      const cell = cells[i];
      if (
        !cell ||
        cell.row !== expected.row ||
        cell.col !== expected.col ||
        cell.formula !== expected.formula ||
        cell.derived !== null ||
        cell.origin !== 'stored' ||
        cell.stale
      )
        return false;
      const { value } = cell;
      return (
        (value.kind === 'number' || value.kind === 'string') &&
        value.kind === typeof expected.value &&
        value.value === expected.value
      );
    })
  );
}

// ---- Snapshot open and capture -----------------------------------------------------------------

export function openItems(bytes: Uint8Array = items()) {
  const index = sheetIndexTestRecorder();
  index.reset();
  const r = openWorkbookSnapshot(bytes);
  if (!r.ok) return code([['open', r.refusal]]);
  const s = r.snapshot;
  const work = s.work();
  return code([
    ['sheets', s.sheets.length],
    ['name', yes(s.sheets[0]?.name === ITEMS_SHEET)],
    ['stale', yes(s.sheets.some((sheet) => sheet.stale))],
    ['done', s.calc.calcCompleted === null ? 'none' : yes(s.calc.calcCompleted)],
    ['reads', work.packageReads],
    ['stores', work.storeCreations],
    ['index', index.builds],
  ]);
}

/**
 * The counts of the open's package read: equal to an independent read of the same bytes, with
 * one typed cell for each cell of the catalog.
 */
export function openCounts(bytes: Uint8Array = items(), route: typeof routeCounts = routeCounts) {
  const r = openWorkbookSnapshot(bytes);
  if (!r.ok) return code([['open', r.refusal]]);
  return code([
    ['open', 'ok'],
    ['inflation', r.counts.inflation],
    ['route', yes(sameCounts(r.counts, route(bytes)))],
    ['cells', yes(r.counts.cells === ITEMS_CELLS.length)],
  ]);
}

/** A sheet list with no single order: refused, though the package itself reads. */
export function openAmbiguous(bytes: Uint8Array = ambiguousBook()) {
  const r = openWorkbookSnapshot(bytes);
  return code([
    ['open', r.ok ? 'ok' : r.refusal],
    ['route', yes(routeCounts(bytes) !== null)],
  ]);
}

export function openFullCalc(bytes: Uint8Array = fullCalcBook()) {
  const r = openWorkbookSnapshot(bytes);
  if (!r.ok) return code([['open', r.refusal]]);
  return code([
    ['open', 'ok'],
    ['stale', yes(r.snapshot.sheets.every((sheet) => sheet.stale))],
    ['full', yes(r.snapshot.calc.fullCalcOnLoad)],
  ]);
}

export function captureItems(bytes: Uint8Array = items()) {
  const { store, snapshot } = open(bytes);
  const r = captureSnapshot(store);
  if (!r.ok) return code([['capture', r.refusal]]);
  const captured = r.snapshot;
  const work = captured.work();
  const read = readAll(captured, 13);
  return code([
    ['capture', 'ok'],
    ['revision', yes(captured.revision === store.revision && captured !== snapshot)],
    ['reads', work.packageReads],
    ['stores', work.storeCreations],
    ['sheets', captured.sheets.length],
    ['cells', read.cells.length],
  ]);
}

export function captureFullCalc(bytes: Uint8Array = fullCalcBook()) {
  const { store } = open(bytes);
  const r = captureSnapshot(store);
  if (!r.ok) return code([['capture', r.refusal]]);
  return code([
    ['capture', 'ok'],
    ['stale', yes(r.snapshot.sheets.every((sheet) => sheet.stale))],
    ['reads', r.snapshot.work().packageReads],
  ]);
}

/** A store that `openWorkbookSnapshot` did not make has no opened package: no capture. */
export function captureUnknownStore(bytes: Uint8Array = items()) {
  const read = readXlsx(bytes);
  if (!read.ok) return code([['read', 'refused']]);
  const r = captureSnapshot(new WorkbookDocumentStore(read.pkg));
  return code([['capture', r.ok ? 'ok' : r.refusal]]);
}

// ---- Pages, sheet index and cell source --------------------------------------------------------

export function pageItems(bytes: Uint8Array = items()) {
  const { snapshot } = open(bytes);
  const index = sheetIndexTestRecorder();
  index.reset();
  const read = readAll(snapshot, 4);
  const work = snapshot.work();
  if (read.refusal !== 'none') return code([['refusal', read.refusal]]);
  return code([
    ['pages', read.pages],
    ['cells', read.cells.length],
    ['values', yes(matchesItems(read.cells))],
    ['formulas', read.cells.filter((cell) => cell.formula).length],
    ['stale', read.cells.filter((cell) => cell.stale || cell.origin !== 'stored').length],
    ['sorted', work.keysSorted],
    ['index', index.builds],
  ]);
}

/** Two reads of one snapshot: the first scans each item once, the second reads them kept. */
export function pageItemCache(bytes: Uint8Array = items()) {
  const { snapshot } = open(bytes);
  const first = readAll(snapshot, 13);
  const second = readAll(snapshot, 13);
  const same =
    first.refusal === 'none' &&
    second.refusal === 'none' &&
    matchesItems(first.cells) &&
    matchesItems(second.cells);
  return code([
    ['first', yes(first.units === CATALOG_UNITS)],
    ['second', second.units],
    ['same', yes(same)],
  ]);
}

/**
 * The smallest page bound below the first cell: the reader reads the value, then refuses the
 * page. A bound below the smallest page is a bad limit, checked before any read.
 */
export function pageTooSmall(bytes: Uint8Array = items()) {
  const { snapshot } = open(bytes);
  const page = (maxBytes: number) =>
    readStoredPage(snapshot, null, {
      revision: snapshot.revision,
      generation: 0,
      sheet: 0,
      r0: 0,
      c0: 0,
      r1: 0,
      c1: 0,
      maxBytes,
    });
  const below = page(MIN_PAGE_BYTES - 1);
  const sorted = snapshot.work().keysSorted;
  const r = page(MIN_PAGE_BYTES);
  return code([
    ['below', below.ok ? 'ok' : below.refusal],
    ['sorted', sorted],
    ['page', r.ok ? 'ok' : r.refusal],
  ]);
}

/**
 * A long text is `too-large` with its length in UTF-16 code units (not its UTF-8 bytes), from an
 * item and from an inline string.
 */
export function pageTooLarge(bytes: Uint8Array = longBook()) {
  const { snapshot } = open(bytes);
  const read = readAll(snapshot, 4);
  const size = (i: number) => {
    const v = read.cells[i]?.value;
    return v?.kind === 'too-large' ? v.codeUnits : 0;
  };
  return code([
    ['cells', read.cells.length],
    ['a1', read.cells[0]?.value.kind ?? 'none'],
    ['a1-units', yes(size(0) === LONG_UNITS)],
    ['a2', read.cells[1]?.value.kind ?? 'none'],
    ['a2-units', yes(size(1) === LONG_UNITS)],
  ]);
}

/** The values of A1 and A2 of sheet 0 of a generated item workbook, by the page reader. */
function itemValues(bytes: Uint8Array) {
  const { snapshot } = open(bytes);
  const read = readAll(snapshot, 4);
  const kind = (i: number) => read.cells[i]?.value.kind ?? 'none';
  const a2 = read.cells[1]?.value;
  return { read, kind, a2 };
}

/** Proven order and items with runs: both values read, the runs as one text. */
export function opaqueRuns(bytes: Uint8Array = runsBook()) {
  const { kind, a2 } = itemValues(bytes);
  return code([
    ['a1', kind(0)],
    ['a2', kind(1)],
    ['runs', yes(a2?.kind === 'string' && a2.value === 'bc')],
  ]);
}

/** An item that hides text is `unknown`; another item of the same table still reads. */
export function opaqueHidden(bytes: Uint8Array = hiddenBook()) {
  const { kind } = itemValues(bytes);
  return code([
    ['a1', kind(0)],
    ['a2', kind(1)],
  ]);
}

/** Items after `x:extLst`: no index has a single item, so every string cell is `unknown`. */
export function opaqueOrder(bytes: Uint8Array = unorderedItems()) {
  const { kind } = itemValues(bytes);
  return code([
    ['order', 'open'],
    ['a1', kind(0)],
    ['a2', kind(1)],
  ]);
}

export function indexItems(bytes: Uint8Array = items(), ordinal = 0) {
  const { snapshot } = open(bytes);
  const state = snapshotState(snapshot);
  if (!state) return code([['state', 'none']]);
  const recorder = sheetIndexTestRecorder();
  recorder.reset();
  const index = sheetIndexOf(state, ordinal);
  return code([
    ['index', index === undefined ? 'none' : 'ok'],
    ['cells', index?.cells.size ?? 0],
    ['problems', index?.problems.length ?? 0],
    ['builds', recorder.builds],
  ]);
}

export function sourceItems(bytes: Uint8Array = items()) {
  const { snapshot } = open(bytes);
  const source = snapshotCellSource(snapshot);
  if (!source) return code([['source', 'none']]);
  const lookup = source.sheet(sheetNameKey(ITEMS_SHEET));
  if (!lookup || 'unavailable' in lookup) return code([['sheet', 'unavailable']]);
  const a1 = source.cell(lookup.id, at('A1').row, at('A1').col);
  const d4 = source.cell(lookup.id, at('D4').row, at('D4').col);
  const formula = d4.kind === 'formula' ? d4 : undefined;
  const stored = formula?.stored;
  return code([
    ['sheet', 'ok'],
    ['a1', yes(a1.kind === 'string' && a1.text === A1.value)],
    ['text', yes(formula?.text === D4.formula)],
    ['stored', yes(stored?.kind === 'number' && stored.value === D4.value)],
    ['formulas', [...source.formulas()].length],
  ]);
}

/**
 * Text with an element child: the page gives the marked value `unknown`, and the cell source gives
 * the marked formula `unknown`, while the plain cells of the same sheet read.
 */
export function markupText(bytes: Uint8Array = markupBook()) {
  const { snapshot } = open(bytes);
  const page = readAll(snapshot, 4);
  const valueAt = (row: number, col: number) =>
    page.cells.find((cell) => cell.row === row && cell.col === col)?.value.kind ?? 'none';
  const source = snapshotCellSource(snapshot);
  if (!source) return code([['source', 'none']]);
  const id = snapshot.sheets[0]!.id;
  const b1 = source.cell(id, 0, 1);
  return code([
    ['a1', valueAt(0, 0)],
    ['a2', valueAt(1, 0)],
    ['b1', yes(b1.kind === 'formula' && b1.text === 'A1*2')],
    ['b2', source.cell(id, 1, 1).kind],
    ['formulas', [...source.formulas()].length],
  ]);
}

export function sourceUnavailable(bytes: Uint8Array = unorderedBook()) {
  const { snapshot } = open(bytes);
  const source = snapshotCellSource(snapshot);
  if (!source) return code([['source', 'none']]);
  const lookup = source.sheet(sheetNameKey('S'));
  const id = snapshot.sheets[0]!.id;
  return code([
    ['sheet', lookup && 'unavailable' in lookup ? 'unavailable' : lookup ? 'ok' : 'none'],
    ['a1', source.cell(id, 0, 0).kind],
  ]);
}

// ---- Report output and proven source -----------------------------------------------------------

/** The pivot fixture: report output reads as report cells, after one preview for the snapshot. */
export function reportPages(bytes: Uint8Array = pivot()) {
  const { snapshot } = open(bytes);
  const pivotWork = pivotWorkTestRecorder();
  pivotWork.reset();
  const ordinal = (name: string) => snapshot.sheets.findIndex((s) => s.name === name);
  const report = readAll(snapshot, 64, ordinal('Report'));
  const data = readAll(snapshot, 64, ordinal('Data'));
  const first = at(SALES.ref.split(':')[0]!);
  const corner = report.cells.find((cell) => cell.row === first.row && cell.col === first.col);
  return code([
    ['corner', corner?.derived ?? 'none'],
    ['data', data.cells.filter((cell) => cell.derived === 'report').length],
    ['scans', snapshot.work().reportScans],
    ['previews', pivotWork.snapshot().previews],
  ]);
}

/** A workbook with no report: no cell is report output, after the same one preview. */
export function reportNone(bytes: Uint8Array = items()) {
  const { snapshot } = open(bytes);
  const pivotWork = pivotWorkTestRecorder();
  pivotWork.reset();
  const read = readAll(snapshot, 64);
  return code([
    ['corner', 'none'],
    ['cells', read.cells.filter((cell) => cell.derived === 'report').length],
    ['scans', snapshot.work().reportScans],
    ['previews', pivotWork.snapshot().previews],
  ]);
}

/** No proof: a value cell reads after one report scan, a cached formula result is withheld. */
export function provenItems(bytes: Uint8Array = items()) {
  const { snapshot } = open(bytes);
  const pivotWork = pivotWorkTestRecorder();
  pivotWork.reset();
  const r = provenCellSource(snapshot, null);
  if (!r.ok) return code([['proven', r.refusal]]);
  const id = snapshot.sheets[0]!.id;
  const a1 = r.source.cell(id, at('A1').row, at('A1').col);
  const d4 = r.source.cell(id, at('D4').row, at('D4').col);
  const work = r.work();
  return code([
    ['a1', yes(a1.kind === 'string' && a1.text === A1.value)],
    ['d4', d4.kind === 'formula' ? (d4.stored === null ? 'withheld' : 'kept') : d4.kind],
    ['drops', work.importedCacheDrops],
    ['scans', snapshot.work().reportScans],
    ['previews', pivotWork.snapshot().previews],
  ]);
}

/** A proof of the same snapshot gives the D4 result; a proof of another snapshot is refused. */
export function provenProof(bytes: Uint8Array = items(), proven = Number(D4.value)) {
  const { snapshot } = open(bytes);
  const other = open(bytes).snapshot;
  const id = snapshot.sheets[0]!.id;
  const value = { kind: 'number', value: proven } as const;
  const layer = proofLayer(snapshot, 1, [{ sheet: id, ...at('D4'), value }]);
  const foreign = proofLayer(other, 1, [{ sheet: other.sheets[0]!.id, ...at('D4'), value }]);
  if (!layer.ok || !foreign.ok) return code([['layer', 'refused']]);
  const refused = provenCellSource(snapshot, foreign.layer);
  const r = provenCellSource(snapshot, layer.layer);
  if (!r.ok) return code([['proven', r.refusal]]);
  const d4 = r.source.cell(id, at('D4').row, at('D4').col);
  const stored = d4.kind === 'formula' ? d4.stored : null;
  return code([
    ['foreign', refused.ok ? 'ok' : refused.refusal],
    ['d4', yes(stored?.kind === 'number' && stored.value === D4.value)],
    ['proven', r.work().provenReads],
  ]);
}

/** The first output cell of a report is unknown; a source cell outside every report reads. */
export function provenReport(bytes: Uint8Array = pivot()) {
  const { snapshot } = open(bytes);
  const pivotWork = pivotWorkTestRecorder();
  pivotWork.reset();
  const r = provenCellSource(snapshot, null);
  if (!r.ok) return code([['proven', r.refusal]]);
  const sheet = (name: string) => snapshot.sheets.find((s) => s.name === name)!.id;
  const first = at(SALES.ref.split(':')[0]!);
  const output = r.source.cell(sheet('Report'), first.row, first.col);
  const amount = r.source.cell(sheet('Data'), at('C2').row, at('C2').col);
  const work = r.work();
  return code([
    ['output', output.kind],
    ['source', yes(amount.kind === 'number' && amount.value === WORKED_SOURCE[0]![2])],
    ['refusals', work.ownerRefusals],
    ['scans', snapshot.work().reportScans],
    ['previews', pivotWork.snapshot().previews],
  ]);
}

// ---- The fixed cases ---------------------------------------------------------------------------

interface SourceCase {
  readonly check: string;
  readonly ids: readonly string[];
  readonly role: Observation['role'];
  /** The fixture of the case: a committed path, or the name of a generated workbook. */
  readonly fixture: string;
  readonly expected: string;
  readonly body: () => string;
}

const S = 'workbook-read.source';
const f = (facets: readonly (readonly [string, Facet])[]) => code(facets);
const PAGES = [PAGE_STRINGS, PAGE_ITEM_VALUE, PAGE_VALUE];
const REPORT = [REPORT_STRINGS, REPORT_BOOK];

export const SOURCE_CASES: readonly SourceCase[] = [
  {
    check: `${S}.open.items`,
    ids: [OPEN_CHECK, OPEN_CAPTURE, CAPTURE],
    role: 'positive',
    fixture: ITEMS_PATH,
    expected: f([
      ['sheets', 1],
      ['name', 'yes'],
      ['stale', 'no'],
      ['done', 'none'],
      ['reads', 1],
      ['stores', 1],
      ['index', 0],
    ]),
    body: () => openItems(),
  },
  {
    check: `${S}.open.counts`,
    ids: [OPEN_CHECK, OPEN_CAPTURE],
    role: 'positive',
    fixture: ITEMS_PATH,
    expected: 'open-ok.inflation-complete.route-yes.cells-yes',
    body: () => openCounts(),
  },
  {
    check: `${S}.open.ambiguous`,
    ids: [OPEN_CHECK, OPEN_CAPTURE, CAPTURE],
    role: 'control',
    fixture: 'generated:ambiguous',
    expected: 'open-ambiguous-workbook.route-yes',
    body: () => openAmbiguous(),
  },
  {
    check: `${S}.open.full-calc`,
    ids: [OPEN_CHECK, OPEN_CAPTURE, CAPTURE],
    role: 'control',
    fixture: 'generated:full-calc',
    expected: 'open-ok.stale-yes.full-yes',
    body: () => openFullCalc(),
  },
  {
    check: `${S}.capture.items`,
    ids: [CAPTURE_STORE, CAPTURE],
    role: 'positive',
    fixture: ITEMS_PATH,
    expected: 'capture-ok.revision-yes.reads-0.stores-0.sheets-1.cells-13',
    body: () => captureItems(),
  },
  {
    check: `${S}.capture.full-calc`,
    ids: [CAPTURE_STORE, CAPTURE],
    role: 'control',
    fixture: 'generated:full-calc',
    expected: 'capture-ok.stale-yes.reads-0',
    body: () => captureFullCalc(),
  },
  {
    check: `${S}.capture.unknown-store`,
    ids: [CAPTURE_STORE],
    role: 'control',
    fixture: ITEMS_PATH,
    expected: 'capture-unknown-store',
    body: () => captureUnknownStore(),
  },
  {
    check: `${S}.page.items`,
    ids: [...PAGES, SHEET_INDEX],
    role: 'positive',
    fixture: ITEMS_PATH,
    expected: f([
      ['pages', 4],
      ['cells', CATALOG.length],
      ['values', 'yes'],
      ['formulas', CATALOG_FORMULAS],
      ['stale', 0],
      ['sorted', CATALOG.length],
      ['index', 1],
    ]),
    body: () => pageItems(),
  },
  {
    check: `${S}.page.item-cache`,
    ids: [PAGE_STRINGS, PAGE_ITEM_VALUE],
    role: 'positive',
    fixture: ITEMS_PATH,
    expected: 'first-yes.second-0.same-yes',
    body: () => pageItemCache(),
  },
  {
    check: `${S}.page.too-small`,
    ids: [...PAGES, SHEET_INDEX],
    role: 'control',
    fixture: ITEMS_PATH,
    expected: f([
      ['below', 'bad-limit'],
      ['sorted', 0],
      ['page', 'page-too-small'],
    ]),
    body: () => pageTooSmall(),
  },
  {
    check: `${S}.page.too-large`,
    ids: [PAGE_STRINGS, PAGE_ITEM_VALUE, PAGE_VALUE],
    role: 'control',
    fixture: 'generated:long-text',
    expected: f([
      ['cells', 2],
      ['a1', 'too-large'],
      ['a1-units', 'yes'],
      ['a2', 'too-large'],
      ['a2-units', 'yes'],
    ]),
    body: () => pageTooLarge(),
  },
  {
    check: `${S}.opaque.runs`,
    ids: [VALUE_OPAQUE, PAGE_STRINGS],
    role: 'positive',
    fixture: 'generated:item-runs',
    expected: 'a1-string.a2-string.runs-yes',
    body: () => opaqueRuns(),
  },
  {
    check: `${S}.opaque.hidden-text`,
    ids: [VALUE_OPAQUE, PAGE_STRINGS],
    role: 'control',
    fixture: 'generated:item-hidden-text',
    expected: 'a1-string.a2-unknown',
    body: () => opaqueHidden(),
  },
  {
    check: `${S}.opaque.item-order`,
    ids: [VALUE_OPAQUE],
    role: 'control',
    fixture: 'generated:item-order',
    expected: 'order-open.a1-unknown.a2-unknown',
    body: () => opaqueOrder(),
  },
  {
    check: `${S}.sheet-index.items`,
    ids: [SHEET_INDEX],
    role: 'positive',
    fixture: ITEMS_PATH,
    expected: f([
      ['index', 'ok'],
      ['cells', CATALOG.length],
      ['problems', 0],
      ['builds', 1],
    ]),
    body: () => indexItems(),
  },
  {
    check: `${S}.sheet-index.absent`,
    ids: [SHEET_INDEX],
    role: 'control',
    fixture: ITEMS_PATH,
    expected: 'index-none.cells-0.problems-0.builds-0',
    body: () => indexItems(items(), 1),
  },
  {
    check: `${S}.cell-source.items`,
    ids: [CELL_SOURCE, SHEET_DATA],
    role: 'positive',
    fixture: ITEMS_PATH,
    expected: f([
      ['sheet', 'ok'],
      ['a1', 'yes'],
      ['text', 'yes'],
      ['stored', 'yes'],
      ['formulas', CATALOG_FORMULAS],
    ]),
    body: () => sourceItems(),
  },
  {
    check: `${S}.cell-source.markup-text`,
    ids: [PAGE_VALUE, VALUE_OPAQUE, SHEET_DATA, CELL_SOURCE],
    role: 'control',
    fixture: 'generated:markup-text',
    expected: 'a1-number.a2-unknown.b1-yes.b2-unknown.formulas-2',
    body: () => markupText(),
  },
  {
    check: `${S}.cell-source.rows-unordered`,
    ids: [CELL_SOURCE, SHEET_DATA],
    role: 'control',
    fixture: 'generated:rows-unordered',
    expected: 'sheet-unavailable.a1-unknown',
    body: () => sourceUnavailable(),
  },
  {
    check: `${S}.report.pages`,
    ids: REPORT,
    role: 'positive',
    fixture: PIVOT_PATH,
    expected: 'corner-report.data-0.scans-1.previews-1',
    body: () => reportPages(),
  },
  {
    check: `${S}.report.none`,
    ids: REPORT,
    role: 'control',
    fixture: ITEMS_PATH,
    expected: 'corner-none.cells-0.scans-1.previews-1',
    body: () => reportNone(),
  },
  {
    check: `${S}.proven.items`,
    ids: REPORT,
    role: 'positive',
    fixture: ITEMS_PATH,
    expected: 'a1-yes.d4-withheld.drops-1.scans-1.previews-1',
    body: () => provenItems(),
  },
  {
    check: `${S}.proven.proof`,
    ids: REPORT,
    role: 'positive',
    fixture: ITEMS_PATH,
    expected: 'foreign-proof-snapshot.d4-yes.proven-1',
    body: () => provenProof(),
  },
  {
    check: `${S}.proven.report-output`,
    ids: REPORT,
    role: 'positive',
    fixture: PIVOT_PATH,
    expected: 'output-unknown.source-yes.refusals-1.scans-1.previews-1',
    body: () => provenReport(),
  },
];

const fixtureBytes = (name: string): Uint8Array | string =>
  name === ITEMS_PATH ? items() : name === PIVOT_PATH ? pivot() : name;

/** Runs every source case and gives one observation for each case and subject. */
export async function sourceChecks(
  cases: readonly SourceCase[] = SOURCE_CASES
): Promise<Observation[]> {
  const out: Observation[] = [];
  for (const k of cases) {
    const input = {
      harness: 'workbook-source-direct',
      source: SOURCE_IDENTITY.digest,
      fixture: fixtureBytes(k.fixture),
      check: k.check,
    };
    for (const id of k.ids) {
      out.push(
        await runCase({
          id,
          check: k.check,
          adapter: 'server',
          state: 'active',
          role: k.role,
          input,
          expected: k.expected,
          run: async () => k.body(),
        })
      );
    }
  }
  return out;
}
