// The executed checks of the callers outside the pivot table sources whose body the pivot table
// work changed (change `workbook-pivot-tables`, task 1.4):
// - `sheetState` (`editor-model.ts`) gives the pivot table notice of the shown sheet, next to the
//   stale state of formula results and the locked cell checks that read the sheet index and the
//   lock reader.
// - `readWorkbookForLoad` (`load-steps.ts`) keeps the opened package when it holds a report.
// - The automation host (`automation/host.ts`) and the server runtime over it
//   (`packages/editor-api/src/runtime/server.ts`) save the save copy of the store.
// The editor cases are in `editor-cases.ts`. The expected values are worked out by hand from the
// workbooks and the rules of the sources.
//
// ECMA-376 Part 1: `x:calcPr/@fullCalcOnLoad` (`CT_CalcPr`, 18.2.2) makes the stored formula
// results of a sheet stale; `x:sheetProtection/@sheet` (`CT_SheetProtection`, 18.3.1.85) protects
// the cells whose format is locked (`x:protection`, `CT_CellProtection`, 18.8.33).

import { readZip, writeZip } from '../../../../packages/ooxml-core/src/zip.ts';
import { createStoreAutomationHost } from '../../../../packages/core/src/automation/host.ts';
import type {
  AutomationBatchResponse,
  AutomationOperation,
} from '../../../../packages/core/src/automation/protocol.ts';
import type { GridSelection } from '../../../../packages/core/src/contracts/index.ts';
import { EN_US } from '../../../../packages/core/src/cascade/number-format/builtins.ts';
import { pivotNoticeFacts } from '../../../../packages/core/src/editor/pivot-feedback.ts';
import { pivotTablePreview } from '../../../../packages/core/src/store/pivot/pivot-preview.ts';
import type { XlsxPackage } from '../../../../packages/core/src/store/package/package.ts';
import { WorkbookDocumentStore } from '../../../../packages/core/src/store/store/document-store.ts';
import type { WorkbookOp } from '../../../../packages/core/src/store/store/ops.ts';
import { workbookIndex } from '../../../../packages/core/src/store/workbook/workbook-index.ts';
import {
  aliasedCacheWorked,
  BASE_ROWS,
  cellsBook,
  protectedBook,
  reportBook,
  wrappedWorked,
} from './books.ts';
import { num, WORKED, withoutWorkbook, type SourceRuntime } from './cases.ts';
import { EDITOR_CASES } from './editor-cases.ts';
import type { Call, OwnerCase } from './engine.ts';
import {
  HOST_BOOK,
  HOST_INDEX,
  HOST_STYLES,
  LOAD_BOOK,
  SERVER_BOOK,
  SERVER_INDEX,
  SERVER_STYLES,
  STATE_INDEX,
  STATE_LOCK_INDEX,
  STATE_LOCK_STYLES,
} from './sites.ts';

type Case = OwnerCase<SourceRuntime>;

// ---------------------------------------------------------------- sheetState

/** A selection of the range `from` to `to` (0-based), with the active cell at `from`. */
function selection(sheetIndex: number, from: [number, number], to = from): GridSelection {
  const start = { row: from[0], col: from[1] };
  return {
    sheetIndex,
    active: start,
    anchor: start,
    range: { start, end: { row: to[0], col: to[1] } },
  };
}

/**
 * The sheet state of sheet `name`, as the editor reads it with the facts that its load kept, and
 * the fields that the sites decide.
 */
function stateOf(
  pkg: XlsxPackage,
  name: string,
  from: [number, number],
  to: [number, number],
  call: Call,
  rt: SourceRuntime,
  opened: XlsxPackage = pkg
) {
  const index = workbookIndex(pkg);
  if (!index) throw new Error('a generated workbook has no index');
  const at = index.sheets.findIndex((s) => s.name === name);
  const entry = index.sheets[at]!;
  // The facts that the load of `opened` kept; `pkg` is the current revision of that session.
  const facts = pivotNoticeFacts(opened);
  const state = call('sheetState', rt.sheetState)(
    { pkg, index, ...facts },
    { name: entry.name, partName: entry.partName },
    selection(at, from, to),
    EN_US
  );
  const n = state.pivotNotice;
  return {
    stale: state.stale,
    activeCellLocked: state.activeCellLocked,
    selectionContentLocked: state.selectionContentLocked,
    notice: n ? [n.kind, n.name, n.sheet, n.count, n.reason, n.otherStale] : null,
  };
}

const FULL_CALC = () => reportBook({ formula: true, fullCalc: true });

/** The sheet state of `name` after the session edit `Data!C2` = 25 of `opened`. */
function afterSourceEdit(opened: XlsxPackage, name: string, call: Call, rt: SourceRuntime) {
  const store = new WorkbookDocumentStore(opened);
  const edit = call('transact', (o: readonly WorkbookOp[]) => store.transact(o))([
    num('Data', 'C2', 25),
  ]);
  if (!edit.ok) throw new Error('a session edit was refused');
  return stateOf(store.package, name, [0, 0], [0, 0], call, rt, opened);
}

/** The notice of `Data` after a source edit of the worked case, which names both reports. */
const SOURCE_NOTICE = ['stale', 'Sales', 'Report', 2, 'source-edited', 0];
/** The sheet state fields of a sheet with no formula and no protection. */
const PLAIN_STATE = { stale: false, activeCellLocked: false, selectionContentLocked: false };

const STATE_CASES: readonly Case[] = [
  {
    // The stored output of `Sales` and `Filtered` on `Report`, with no edit: the notice says
    // `stored` and names the first report. One summary visits 2 reports, 1 cache and its 1 id.
    check: 'reports.state.stored',
    ids: [STATE_INDEX],
    books: [WORKED],
    expected: {
      result: { ...PLAIN_STATE, notice: ['stored', 'Sales', 'Report', 2, null, 0] },
      work: { noticeSummaries: 1, noticeReports: 2, noticeCaches: 1, noticeCacheIds: 1 },
    },
    run: ([pkg], call, rt) => stateOf(pkg!, 'Report', [2, 0], [2, 0], call, rt),
  },
  {
    // The grand total of `Sales` is inside `mc:AlternateContent`: the preview cannot resolve the
    // stored result (`wrapped-output`), so `Sales` is `unavailable`, never stored or current.
    // `unavailable` comes before `stored`, so the notice names `Sales` only (count 1).
    check: 'reports.state.wrapped',
    ids: [STATE_INDEX],
    books: [wrappedWorked],
    expected: {
      result: { ...PLAIN_STATE, notice: ['unavailable', 'Sales', 'Report', 1, null, 0] },
      work: { noticeSummaries: 1, noticeReports: 2, noticeCaches: 1, noticeCacheIds: 1 },
    },
    run: ([pkg], call, rt) => stateOf(pkg!, 'Report', [2, 0], [2, 0], call, rt),
  },
  {
    // A source edit shows on `Data`: both reports bind the cache of id 5 with certainty. The
    // summary indexes the 1 id of the 1 cache once.
    check: 'reports.state.single-id',
    ids: [STATE_INDEX],
    books: [WORKED],
    expected: {
      result: { ...PLAIN_STATE, notice: SOURCE_NOTICE },
      work: { noticeSummaries: 1, noticeReports: 2, noticeCaches: 1, noticeCacheIds: 1 },
    },
    run: ([pkg], call, rt) => afterSourceEdit(pkg!, 'Data', call, rt),
  },
  {
    // The same edit when the workbook lists the cache part under ids 5 and 6: the reports name
    // id 5, so the binding stays certain and the notice is the same. The summary indexes both
    // ids of the 1 cache once (2), not once for each report.
    check: 'reports.state.alias-ids',
    ids: [STATE_INDEX],
    books: [aliasedCacheWorked],
    expected: {
      result: { ...PLAIN_STATE, notice: SOURCE_NOTICE },
      work: { noticeSummaries: 1, noticeReports: 2, noticeCaches: 1, noticeCacheIds: 2 },
    },
    run: ([pkg], call, rt) => afterSourceEdit(pkg!, 'Data', call, rt),
  },
  {
    // A full calculation on load, and `Data!B2` holds a formula: the sheet index of `Data` counts
    // one formula, so its results are stale. The report `R1` is on `Report`, and its stale reason
    // is not a source edit, so `Data` shows no notice.
    check: 'reports.state.stale-formula',
    ids: [STATE_INDEX],
    books: [FULL_CALC()],
    expected: {
      result: { stale: true, activeCellLocked: false, selectionContentLocked: false, notice: null },
      work: {},
    },
    run: ([pkg], call, rt) => stateOf(pkg!, 'Data', [0, 0], [0, 0], call, rt),
  },
  {
    // The same request on `Report`: its index counts no formula and the part holds none, so no
    // result is stale. The notice names `R1`, stale because its source can hold a formula.
    check: 'reports.state.stale-plain',
    ids: [STATE_INDEX],
    books: [FULL_CALC()],
    expected: {
      result: {
        stale: false,
        activeCellLocked: false,
        selectionContentLocked: false,
        notice: ['stale', 'R1', 'Report', 1, 'source-formula', 0],
      },
      work: {},
    },
    run: ([pkg], call, rt) => stateOf(pkg!, 'Report', [1, 3], [1, 3], call, rt),
  },
  {
    // A protected sheet whose cells take the default format, which is locked: `D2` and the
    // selection `D2:E3` are locked. No pivot table, so no notice.
    check: 'reports.state.locked',
    ids: [STATE_LOCK_INDEX, STATE_LOCK_STYLES],
    books: [protectedBook(false)],
    expected: {
      result: { stale: false, activeCellLocked: true, selectionContentLocked: true, notice: null },
      work: {},
    },
    run: ([pkg], call, rt) => stateOf(pkg!, 'Cells', [1, 3], [2, 4], call, rt),
  },
  {
    // The same sheet with the cells of `D2:E3` on an unlocked format: nothing is locked.
    check: 'reports.state.unlocked',
    ids: [STATE_LOCK_INDEX, STATE_LOCK_STYLES],
    books: [protectedBook(true)],
    expected: {
      result: {
        stale: false,
        activeCellLocked: false,
        selectionContentLocked: false,
        notice: null,
      },
      work: {},
    },
    run: ([pkg], call, rt) => stateOf(pkg!, 'Cells', [1, 3], [2, 4], call, rt),
  },
];

// ---------------------------------------------------------------- readWorkbookForLoad

/** The worked case with no workbook part (`/xl/workbook.xml` removed from the zip). */
function noWorkbookBytes(bytes: Uint8Array): Uint8Array {
  const zip = readZip(bytes);
  if (!zip.ok) throw new Error('the generated workbook does not unzip');
  const entries = new Map(
    [...zip.entries].filter(([name]) => !/^\/?xl\/workbook\.xml$/.test(name))
  );
  return writeZip(entries);
}

async function loadFacts(bytes: Uint8Array, call: Call, rt: SourceRuntime) {
  // The load is always wanted: the transcript records the constant `always` in place of the
  // callback, which has no stable encoding.
  const load = (b: Uint8Array, host: null, _wanted: 'always') =>
    rt.readWorkbookForLoad(b, host, () => true);
  const read = await call('readWorkbookForLoad', load)(bytes, null, 'always');
  if (!read) return null;
  if (!read.ok) return { failure: read.failure };
  return {
    hasReports: read.facts.hasReports,
    keepsOpened: read.facts.openedPackage === read.pkg,
    noneKept: read.facts.openedPackage === null,
    sheets: read.sheets.length,
    first: read.first,
  };
}

const LOAD_CASES: readonly Case[] = [
  {
    // Two sheets with two reports: the facts keep the opened package for the notice.
    check: 'reports.load.reports',
    ids: [LOAD_BOOK],
    books: [WORKED],
    expected: {
      result: { hasReports: true, keepsOpened: true, noneKept: false, sheets: 2, first: 0 },
      work: {},
    },
    run: (_pkgs, call, rt, [bytes]) => loadFacts(bytes!, call, rt),
  },
  {
    // No pivot table: the facts keep no package.
    check: 'reports.load.plain',
    ids: [LOAD_BOOK],
    books: [cellsBook(BASE_ROWS)],
    expected: {
      result: { hasReports: false, keepsOpened: false, noneKept: true, sheets: 1, first: 0 },
      work: {},
    },
    run: (_pkgs, call, rt, [bytes]) => loadFacts(bytes!, call, rt),
  },
  {
    // A negative control: a package with no workbook part fails the read of the package, before
    // the workbook index and the facts of the notice. The load keeps no opened package.
    check: 'reports.load.no-workbook',
    ids: [LOAD_BOOK],
    books: [WORKED],
    expected: {
      result: { failure: { code: 'package', detail: 'not-a-workbook' } },
      work: {},
    },
    run: (_pkgs, call, rt, [bytes]) => loadFacts(noWorkbookBytes(bytes!), call, rt),
  },
];

// ---------------------------------------------------------------- the automation host

const readOp = (sheet: string, address: string): AutomationOperation => ({
  op: 'readRange',
  sheet: { name: sheet },
  address,
  values: true,
});
const writeOp = (sheet: string, address: string, value: number): AutomationOperation => ({
  op: 'writeValues',
  sheet: { name: sheet },
  address,
  values: [[{ type: 'number', value }]],
});

/** The fields of a batch answer that the sites decide. */
function answer(r: AutomationBatchResponse) {
  return {
    ok: r.ok,
    changed: r.changed,
    revision: r.revision,
    results: r.results.map((x) =>
      x.status === 'ok'
        ? ['ok', x.value && 'values' in x.value ? x.value.values : null]
        : x.status === 'error'
          ? ['error', x.error.code, x.error.detail ?? null, x.error.cell ?? null]
          : ['skipped']
    ),
  };
}

/** The reports of saved bytes, read with no opened package. */
function savedReports(rt: SourceRuntime, bytes: Uint8Array) {
  const read = rt.readXlsx(bytes);
  if (!read.ok) return 'unreadable';
  return pivotTablePreview(read.pkg).tables.map((t) => [t.name, t.state, t.stale]);
}

const BOTH_STALE = [
  ['Sales', 'stale', ['cache-invalid']],
  ['Filtered', 'stale', ['cache-invalid']],
];
const BOTH_UNVERIFIED = [
  ['Sales', 'unverified', []],
  ['Filtered', 'unverified', []],
];

/** Opens a host over `bytes`, runs `ops` as one batch, then saves when `save` is set. */
function hostRun(
  bytes: Uint8Array,
  ops: readonly AutomationOperation[],
  save: boolean,
  call: Call,
  rt: SourceRuntime
) {
  const opened = call('openAutomationHost', rt.openAutomationHost)(bytes);
  if (!opened.ok) return { opened: false };
  const host = opened.host;
  try {
    const out: Record<string, unknown> = {};
    if (ops.length > 0) out.answer = answer(call('execute', host.execute)({ operations: ops }));
    if (save) {
      const saved = call('save', host.save)();
      out.saved = saved.ok ? savedReports(rt, saved.bytes) : ['refused', saved.error.code];
    }
    return out;
  } finally {
    host.dispose();
  }
}

const HOST_CASES: readonly Case[] = [
  {
    check: 'reports.host.read',
    ids: [HOST_INDEX, HOST_BOOK],
    books: [WORKED],
    expected: {
      result: { answer: { ok: true, changed: false, revision: 0, results: [['ok', [[10]]]] } },
      work: {},
    },
    run: (_pkgs, call, rt, [bytes]) => hostRun(bytes!, [readOp('Data', 'C2')], false, call, rt),
  },
  {
    // An empty cell reads as an empty string.
    check: 'reports.host.read-empty',
    ids: [HOST_INDEX, HOST_BOOK],
    books: [WORKED],
    expected: {
      result: { answer: { ok: true, changed: false, revision: 0, results: [['ok', [['']]]] } },
      work: {},
    },
    run: (_pkgs, call, rt, [bytes]) => hostRun(bytes!, [readOp('Data', 'A9')], false, call, rt),
  },
  {
    // A source write, then a save: the save copy flags the cache, so both reports are stale.
    check: 'reports.host.write-save',
    ids: [HOST_BOOK],
    books: [WORKED],
    expected: {
      result: {
        answer: { ok: true, changed: true, revision: 1, results: [['ok', null]] },
        saved: BOTH_STALE,
      },
      work: {},
    },
    run: (_pkgs, call, rt, [bytes]) => hostRun(bytes!, [writeOp('Data', 'C2', 25)], true, call, rt),
  },
  {
    // A read, then a save: a read changes nothing, so the save copy flags no cache.
    check: 'reports.host.save-unedited',
    ids: [HOST_INDEX, HOST_BOOK],
    books: [WORKED],
    expected: {
      result: {
        answer: { ok: true, changed: false, revision: 0, results: [['ok', [[10]]]] },
        saved: BOTH_UNVERIFIED,
      },
      work: {},
    },
    run: (_pkgs, call, rt, [bytes]) => hostRun(bytes!, [readOp('Data', 'C2')], true, call, rt),
  },
  {
    // A store whose package has no workbook part: the batch is refused before any operation.
    check: 'reports.host.no-workbook',
    ids: [HOST_BOOK],
    books: [WORKED],
    expected: {
      result: {
        ok: false,
        changed: false,
        revision: 0,
        results: [['error', 'unsupported', 'unreadable-sheet', null]],
      },
      work: {},
    },
    run([pkg], call) {
      const host = createStoreAutomationHost(new WorkbookDocumentStore(withoutWorkbook(pkg!)));
      try {
        return answer(call('execute', host.execute)({ operations: [readOp('Data', 'C2')] }));
      } finally {
        host.dispose();
      }
    },
  },
  {
    // A write of a locked cell of a protected sheet is refused, and names the cell.
    check: 'reports.host.write-locked',
    ids: [HOST_STYLES, HOST_BOOK],
    books: [protectedBook(false)],
    expected: {
      result: {
        answer: {
          ok: false,
          changed: false,
          revision: 0,
          results: [['error', 'transaction-refused', 'locked', 'D2']],
        },
      },
      work: {},
    },
    run: (_pkgs, call, rt, [bytes]) =>
      hostRun(bytes!, [writeOp('Cells', 'D2', 5)], false, call, rt),
  },
  {
    // The same write of an unlocked cell applies.
    check: 'reports.host.write-unlocked',
    ids: [HOST_STYLES, HOST_BOOK],
    books: [protectedBook(true)],
    expected: {
      result: { answer: { ok: true, changed: true, revision: 1, results: [['ok', null]] } },
      work: {},
    },
    run: (_pkgs, call, rt, [bytes]) =>
      hostRun(bytes!, [writeOp('Cells', 'D2', 5)], false, call, rt),
  },
];

// ---------------------------------------------------------------- the server runtime

type Context = Parameters<
  Parameters<Awaited<ReturnType<SourceRuntime['createServer']>>['run']>[0]
>[0];

/** The public code and inner code of a refusal that the runtime throws. */
function refusalOf(e: unknown) {
  const err = e as { code?: unknown; debugInfo?: { innerError?: { code?: unknown } } };
  return ['refused', String(err.code), String(err.debugInfo?.innerError?.code ?? '')];
}

/** Opens a server runtime over `bytes`, runs `body`, then saves when `save` is set. */
async function serverRun(
  bytes: Uint8Array,
  body: { readonly label: string; readonly run: (context: Context) => Promise<unknown> } | null,
  save: boolean,
  call: Call,
  rt: SourceRuntime
) {
  const runtime = await call('createServer', rt.createServer)(bytes);
  try {
    const out: Record<string, unknown> = {};
    // The callback is named by a constant label: the transcript holds the label.
    if (body)
      out.run = await call('run', (_label: string) => runtime.run(body.run))(body.label).catch(
        refusalOf
      );
    if (save) out.saved = savedReports(rt, await call('save', runtime.save)());
    return out;
  } finally {
    runtime.dispose();
  }
}

const readValues = (sheet: string, address: string) => ({
  label: `read ${sheet} ${address}`,
  run: async (context: Context) => {
    const range = context.workbook.worksheets.getItem(sheet).getRange(address).load('values');
    await context.sync();
    return range.values;
  },
});
const writeValue = (sheet: string, address: string, value: number) => ({
  label: `write ${sheet} ${address} ${value}`,
  run: async (context: Context) => {
    context.workbook.worksheets.getItem(sheet).getRange(address).values = [[value]];
    await context.sync();
    return 'written';
  },
});

const SERVER_CASES: readonly Case[] = [
  {
    check: 'reports.server.read',
    ids: [SERVER_INDEX, SERVER_BOOK],
    books: [WORKED],
    expected: { result: { run: [[10]] }, work: {} },
    run: (_pkgs, call, rt, [bytes]) => serverRun(bytes!, readValues('Data', 'C2'), false, call, rt),
  },
  {
    check: 'reports.server.read-empty',
    ids: [SERVER_INDEX, SERVER_BOOK],
    books: [WORKED],
    expected: { result: { run: [['']] }, work: {} },
    run: (_pkgs, call, rt, [bytes]) => serverRun(bytes!, readValues('Data', 'A9'), false, call, rt),
  },
  {
    check: 'reports.server.write-save',
    ids: [SERVER_BOOK],
    books: [WORKED],
    expected: { result: { run: 'written', saved: BOTH_STALE }, work: {} },
    run: (_pkgs, call, rt, [bytes]) =>
      serverRun(bytes!, writeValue('Data', 'C2', 25), true, call, rt),
  },
  {
    // A read, then a save: a read changes nothing, so the save copy flags no cache.
    check: 'reports.server.save-unedited',
    ids: [SERVER_INDEX, SERVER_BOOK],
    books: [WORKED],
    expected: { result: { run: [[10]], saved: BOTH_UNVERIFIED }, work: {} },
    run: (_pkgs, call, rt, [bytes]) => serverRun(bytes!, readValues('Data', 'C2'), true, call, rt),
  },
  {
    // The locked cell refusal of the host, as the public code of the subset and its inner code.
    check: 'reports.server.write-locked',
    ids: [SERVER_STYLES, SERVER_BOOK],
    books: [protectedBook(false)],
    expected: { result: { run: ['refused', 'NotSupported', 'edit.locked'] }, work: {} },
    run: (_pkgs, call, rt, [bytes]) =>
      serverRun(bytes!, writeValue('Cells', 'D2', 5), false, call, rt),
  },
  {
    check: 'reports.server.write-unlocked',
    ids: [SERVER_STYLES, SERVER_BOOK],
    books: [protectedBook(true)],
    expected: { result: { run: 'written' }, work: {} },
    run: (_pkgs, call, rt, [bytes]) =>
      serverRun(bytes!, writeValue('Cells', 'D2', 5), false, call, rt),
  },
];

/** Every case of the callers outside the pivot table sources. */
export const CALLER_CASES: readonly Case[] = [
  ...STATE_CASES,
  ...LOAD_CASES,
  ...HOST_CASES,
  ...SERVER_CASES,
  ...EDITOR_CASES,
];
