// Runtime evidence for the reads of the automation host, the protection check of the store and
// the server runtime of the editor API (change `workbook-action-performance`, task 4.4). The
// guards that keep their work counters out of a shipped build changed the source of each of
// these sites, so each one needs its own verified check:
// - `automation/host.ts`: `createStoreAutomationHost` and, through `execute`, `plan`,
//   `readRange`, `writeOps` and `cellLocked`. A check opens a host over a store, sends one batch
//   that reads values and one batch that writes a value, and gives both responses.
// - `store/sheet-protection.ts#protectionChecks`: a check asks the checker whether a value edit
//   of one cell is refused.
// - `store/sheet-protection.ts#cellContentHidden`: a check asks whether a protected worksheet
//   hides the content of one cell (`x:protection/@hidden`, 18.8.33).
// - `editor-api/src/runtime/server.ts#createServer`: a check opens a runtime over the bytes,
//   loads values and writes a value in one run. The run is synchronous: `context.sync()` sends
//   its batch at the call, and an async function with no `await` settles at once, so
//   `Bun.peek` reads its result.
// Each surface has a check that writes an unlocked cell and a fault control that writes a locked
// one, and each reads other cells, so each site gives two outcomes. A batch is passed as JSON
// text, because a batch is deeper than the plain data that the digest encodes.
//
// The content, by ECMA-376 Part 1: `x:sheetProtection` with `@sheet` true protects the worksheet
// (`CT_SheetProtection`, 18.3.1.85). A cell format `x:xf` (`CT_Xf`, 18.8.45) in `x:cellXfs`
// (18.8.10) with `@applyProtection` and `x:protection/@locked` false (`CT_CellProtection`,
// 18.8.33) unlocks its cells; `@locked` is true when absent, so format 0 is locked. A new cell
// takes the format of its column (`x:col/@style`, `CT_Col`, 18.3.1.13). A cell is `x:c`
// (`CT_Cell`, 18.3.1.4).

import { buildXlsx, c, row, type FixtureWorkbook } from '../../fixtures/builder.ts';
import type { XlsxPackage } from '../../../packages/core/src/store/package/package.ts';
import { WorkbookDocumentStore } from '../../../packages/core/src/store/store/document-store.ts';
import type { WorkbookOp } from '../../../packages/core/src/store/store/ops.ts';
import {
  cellContentHidden,
  protectionChecks,
} from '../../../packages/core/src/store/store/sheet-protection.ts';
import { workbookIndex } from '../../../packages/core/src/store/workbook/workbook-index.ts';
import { createStoreAutomationHost } from '../../../packages/core/src/automation/host.ts';
import type {
  AutomationBatchResponse,
  AutomationHost,
} from '../../../packages/core/src/automation/index.ts';
import { createServer } from '../../../packages/editor-api/src/runtime/server.ts';
import type { XlsxEditorServerRuntime } from '../../../packages/editor-api/src/runtime/runtime.ts';
import { consumerId, sheet, sheetXml, type StoreCase } from './kit.ts';

const host = (symbol: string, reader: string, n = 1) =>
  consumerId('automation/host.ts', symbol, `store.${reader}`, n);

const HOST_BOOK = host('createStoreAutomationHost', 'workbookIndex');
const HOST_SHEET = host('createStoreAutomationHost', 'sheetIndex');
const HOST_STYLES = host('createStoreAutomationHost', 'styleLists');
const PLAN_READ = host('plan', 'sheetIndex', 1);
const PLAN_WRITE = host('plan', 'sheetIndex', 2);
const PLAN_STYLES = host('plan', 'styleLists');
const READ_SHEET = host('readRange', 'sheetIndex');
const WRITE_SHEET = host('writeOps', 'sheetIndex');
const WRITE_STYLES = host('writeOps', 'styleLists');
const LOCK_STYLES = host('cellLocked', 'styleLists');

const protection = (reader: string) =>
  consumerId('store/store/sheet-protection.ts', 'protectionChecks', `store.${reader}`, 1);
const PROTECT_BOOK = protection('workbookIndex');
const PROTECT_SHEET = protection('sheetIndex');
const PROTECT_STYLES = protection('styleLists');

const hiddenRead = (reader: string) =>
  consumerId('store/store/sheet-protection.ts', 'cellContentHidden', `store.${reader}`, 1);
const HIDDEN_SHEET = hiddenRead('sheetIndex');
const HIDDEN_STYLES = hiddenRead('styleLists');

const server = (reader: string) =>
  `consumer:packages/editor-api/src/runtime/server.ts#createServer:store.${reader}:1`;
const SERVER_BOOK = server('workbookIndex');
const SERVER_SHEET = server('sheetIndex');
const SERVER_STYLES = server('styleLists');

/**
 * The consumer IDs of the automation reads, each with the calls that every record must show.
 * A read of values counts `hostValues`, the protection scan of a write `hostGuarded`, and the
 * lock of a cell format `hostLocks`, so each record proves that its read ran.
 */
export const AUTOMATION_CONSUMERS: Readonly<Record<string, readonly string[]>> = {
  [HOST_BOOK]: ['createStoreAutomationHost', 'execute'],
  [HOST_SHEET]: ['execute', 'hostValues'],
  [HOST_STYLES]: ['execute', 'hostLocks'],
  [PLAN_READ]: ['execute', 'hostValues'],
  [PLAN_WRITE]: ['execute', 'hostGuarded'],
  [PLAN_STYLES]: ['execute', 'hostLocks'],
  [READ_SHEET]: ['execute', 'hostValues'],
  [WRITE_SHEET]: ['execute', 'hostGuarded'],
  [WRITE_STYLES]: ['execute', 'hostLocks'],
  [LOCK_STYLES]: ['execute', 'hostLocks'],
  [PROTECT_BOOK]: ['protectionChecks', 'protectionSheetResolves'],
  [PROTECT_SHEET]: ['protectionChecks', 'protectionProtectionReads', 'sheetIndexBuilds'],
  [PROTECT_STYLES]: ['protectionChecks', 'protectionFormatReads'],
  [HIDDEN_SHEET]: ['cellContentHidden', 'protectionProtectionReads', 'sheetIndexBuilds'],
  [HIDDEN_STYLES]: ['cellContentHidden', 'protectionFormatReads'],
  [SERVER_BOOK]: ['createServer', 'run'],
  [SERVER_SHEET]: ['run', 'hostValues'],
  [SERVER_STYLES]: ['run', 'hostLocks'],
};

/**
 * Format 1 unlocks its cells; format 0, the default, is locked. Format 2 has no protection of its
 * own and no `@applyProtection`, so it takes the protection of its cell style 1, which unlocks.
 */
const UNLOCKED_XF =
  '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyProtection="1">' +
  '<protection locked="0"/></xf>';
const STYLE_XF = '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="1"/>';
const UNLOCKED_STYLE =
  '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" applyProtection="1">' +
  '<protection locked="0"/></xf>';

/**
 * Worksheet `Data`: column A takes the unlocked format 1, and its two cells have it too; column
 * B holds locked cells, and C1 has format 2. Row 3 is empty. `guarded` protects the worksheet.
 */
const dataBook = (guarded: boolean): FixtureWorkbook => ({
  sheets: [
    {
      ...sheet(
        'Data',
        row(1, [c('A1', 1, { s: 1 }), c('B1', 2), c('C1', 5, { s: 2 })]) +
          row(2, [c('A2', 3, { s: 1 }), c('B2', 4)])
      ),
      cols: '<cols><col min="1" max="1" width="9" style="1"/></cols>',
      ...(guarded ? { beforeMerges: '<sheetProtection sheet="1"/>' } : {}),
    },
  ],
  styles: { cellXfs: [UNLOCKED_XF, STYLE_XF], cellStyleXfs: [UNLOCKED_STYLE] },
});
const GUARDED = dataBook(true);
const OPEN = dataBook(false);

/**
 * A protected worksheet whose A1 has format 1, which hides its content, A2 format 0, which does
 * not, and A3 format 2, which takes the hidden state of its cell style 1.
 */
const HIDING_XF = UNLOCKED_XF.replace('locked="0"', 'hidden="1"');
const HIDING: FixtureWorkbook = {
  sheets: [
    {
      ...sheet(
        'Data',
        row(1, [c('A1', 1, { s: 1 })]) + row(2, [c('A2', 2)]) + row(3, [c('A3', 3, { s: 2 })])
      ),
      beforeMerges: '<sheetProtection sheet="1"/>',
    },
  ],
  styles: {
    cellXfs: [HIDING_XF, STYLE_XF],
    cellStyleXfs: [UNLOCKED_STYLE.replace('locked="0"', 'hidden="1"')],
  },
};

/** One response, without the revision: the values or the refusal of the first failed result. */
function responseOf(r: AutomationBatchResponse): unknown {
  if (!r.ok) {
    const failed = r.results.find((x) => x.status === 'error');
    const e = failed?.status === 'error' ? failed.error : undefined;
    return ['refused', e?.code ?? null, e?.detail ?? null, e?.cell ?? null];
  }
  return [
    'ok',
    r.changed,
    r.results.map((x) =>
      x.status === 'ok' && x.value && typeof x.value === 'object' && 'values' in x.value
        ? x.value.values
        : null
    ),
  ];
}

/** Reads the values of `read`, then writes 9 to `write`, in two batches of one host. */
const hostRun =
  (read: string, write: string): StoreCase['run'] =>
  ([pkg], call) => {
    const opened: AutomationHost = call('createStoreAutomationHost', (p: XlsxPackage) =>
      createStoreAutomationHost(new WorkbookDocumentStore(p))
    )(pkg!);
    const execute = call('execute', (batch: string) =>
      responseOf(opened.execute(JSON.parse(batch)))
    );
    const sheetOf = { name: 'Data' };
    return [
      execute(
        JSON.stringify({
          operations: [{ op: 'readRange', sheet: sheetOf, address: read, values: true }],
        })
      ),
      execute(
        JSON.stringify({
          operations: [
            {
              op: 'writeValues',
              sheet: sheetOf,
              address: write,
              values: [[{ type: 'number', value: 9 }]],
            },
          ],
        })
      ),
    ];
  };

/** Asks the protection checker whether a value edit of `ref` is refused. */
const protectionRun =
  (ref: string): StoreCase['run'] =>
  ([pkg], call) => {
    const check = call('protectionChecks', protectionChecks)();
    const op: WorkbookOp = {
      op: 'setCellValue',
      sheet: 'Data',
      ref,
      value: { type: 'number', value: 9 },
    };
    return call('protectionCheck', check)(pkg!, op);
  };

/** Asks whether the worksheet hides the content of the cell of column A in a 0-based row. */
const hiddenRun =
  (at: number): StoreCase['run'] =>
  ([pkg], call) =>
    call('cellContentHidden', (p: XlsxPackage, r: number, col: number) =>
      cellContentHidden(p, workbookIndex(p)!, sheetXml(p), r, col)
    )(pkg!, at, 0);

/** The settled value of a promise that settles at once, or a throw. */
function settled<T>(promise: Promise<T>): T {
  // Handled here, so a refusal that the caller reads is no unhandled rejection.
  promise.catch(() => undefined);
  const value = Bun.peek(promise);
  if (value === promise) throw new Error('the promise did not settle at once');
  if (Bun.peek.status(promise) === 'rejected') throw value;
  return value as T;
}

/** Opens a runtime over `book`, loads the values of `read`, then writes 9 to `write`. */
const serverRun =
  (book: FixtureWorkbook, read: string, write: string): StoreCase['run'] =>
  (_pkgs, call) => {
    const runtime: XlsxEditorServerRuntime = call('createServer', () =>
      settled(createServer(buildXlsx(book)))
    )();
    const run = call('run', (readAddress: string, writeAddress: string) => {
      let out: unknown;
      const done = runtime.run((context) => {
        const data = context.workbook.worksheets.getItem('Data');
        const range = data.getRange(readAddress).load('values');
        settled(context.sync());
        const values = range.values;
        data.getRange(writeAddress).values = [[9]];
        try {
          settled(context.sync());
          out = [values, 'written'];
        } catch (error) {
          const e = error as { code?: string; debugInfo?: { innerError?: { code?: string } } };
          out = [values, e.code ?? null, e.debugInfo?.innerError?.code ?? null];
        }
        // The callback does its work before it returns; the promise only carries the result.
        return Promise.resolve(out);
      });
      // The run settles after its callback, a microtask later; every read has happened.
      done.catch(() => undefined).finally(() => runtime.dispose());
      return out;
    });
    return run(read, write);
  };

const HOST_IDS = [
  HOST_BOOK,
  HOST_SHEET,
  HOST_STYLES,
  PLAN_READ,
  PLAN_WRITE,
  PLAN_STYLES,
  READ_SHEET,
  WRITE_SHEET,
  WRITE_STYLES,
  LOCK_STYLES,
];
/** The host sites that a write to an unprotected worksheet reaches: no lock is read. */
const OPEN_HOST_IDS = [HOST_BOOK, HOST_SHEET, PLAN_READ, PLAN_WRITE, READ_SHEET, WRITE_SHEET];
const PROTECT_IDS = [PROTECT_BOOK, PROTECT_SHEET, PROTECT_STYLES];
const HIDDEN_IDS = [HIDDEN_SHEET, HIDDEN_STYLES];
const SERVER_IDS = [SERVER_BOOK, SERVER_SHEET, SERVER_STYLES];

/**
 * The checks. Each expected result follows from the workbook: A3 is a new cell of column A, so
 * it takes the unlocked format 1; B3 takes format 0, which is locked; C1 is unlocked by its cell
 * style. Each read gives the stored values of its row. Each work count is the reads of one batch:
 * two values, one protection scan of the worksheet, and one lock for each format that a write
 * meets. The planner refuses a locked write, so the store reads the protection only for a write
 * that the planner takes: two scans for a taken write, one for a refused one.
 */
export const AUTOMATION_CASES: readonly StoreCase[] = [
  {
    check: 'automation.host.unlocked',
    ids: HOST_IDS,
    books: [GUARDED],
    expected: {
      result: [
        ['ok', false, [[[1, 2]]]],
        ['ok', true, [null]],
      ],
      work: { hostValues: 2, hostGuarded: 1, hostLocks: 1, protectionProtectionReads: 2 },
    },
    run: hostRun('A1:B1', 'A3'),
  },
  {
    check: 'automation.host.locked',
    ids: HOST_IDS,
    books: [GUARDED],
    expected: {
      result: [
        ['ok', false, [[[3, 4]]]],
        ['refused', 'transaction-refused', 'locked', 'B3'],
      ],
      work: { hostValues: 2, hostGuarded: 1, hostLocks: 1, protectionProtectionReads: 1 },
    },
    run: hostRun('A2:B2', 'B3'),
  },
  {
    check: 'automation.host.open-sheet',
    ids: OPEN_HOST_IDS,
    books: [OPEN],
    expected: {
      result: [
        ['ok', false, [[[3, 4]]]],
        ['ok', true, [null]],
      ],
      work: { hostValues: 2, hostGuarded: 1, hostLocks: 0, protectionProtectionReads: 2 },
    },
    run: hostRun('A2:B2', 'B3'),
  },
  {
    check: 'store.protection.unlocked',
    ids: PROTECT_IDS,
    books: [GUARDED],
    expected: {
      result: null,
      work: { protectionSheetResolves: 1, protectionProtectionReads: 1, protectionFormatReads: 1 },
    },
    run: protectionRun('A3'),
  },
  {
    check: 'store.protection.locked',
    ids: PROTECT_IDS,
    books: [GUARDED],
    expected: {
      result: { code: 'locked', detail: 'Data is protected: cell B3 is locked', lock: 'cell' },
      work: { protectionSheetResolves: 1, protectionProtectionReads: 1, protectionFormatReads: 1 },
    },
    run: protectionRun('B3'),
  },
  {
    check: 'store.protection.style-unlocked',
    ids: PROTECT_IDS,
    books: [GUARDED],
    expected: {
      result: null,
      work: { protectionSheetResolves: 1, protectionFormatReads: 1, protectionStyleReads: 1 },
    },
    run: protectionRun('C1'),
  },
  {
    check: 'store.hidden-content.hidden',
    ids: HIDDEN_IDS,
    books: [HIDING],
    expected: {
      result: true,
      work: { protectionProtectionReads: 1, protectionFormatReads: 1, protectionStyleReads: 0 },
    },
    run: hiddenRun(0),
  },
  {
    check: 'store.hidden-content.shown',
    ids: HIDDEN_IDS,
    books: [HIDING],
    expected: {
      result: false,
      work: { protectionProtectionReads: 1, protectionFormatReads: 1 },
    },
    run: hiddenRun(1),
  },
  {
    check: 'store.hidden-content.style-hidden',
    ids: HIDDEN_IDS,
    books: [HIDING],
    expected: {
      result: true,
      work: { protectionProtectionReads: 1, protectionFormatReads: 1, protectionStyleReads: 1 },
    },
    run: hiddenRun(2),
  },
  {
    check: 'editor-api.server.unlocked',
    ids: SERVER_IDS,
    books: [GUARDED],
    expected: {
      result: [[[1, 2]], 'written'],
      work: { hostValues: 2, hostLocks: 1, protectionProtectionReads: 2 },
    },
    run: serverRun(GUARDED, 'A1:B1', 'A3'),
  },
  {
    check: 'editor-api.server.locked',
    ids: SERVER_IDS,
    books: [GUARDED],
    expected: {
      result: [[[3, 4]], 'NotSupported', 'edit.locked'],
      work: { hostValues: 2, hostLocks: 1, protectionProtectionReads: 1 },
    },
    run: serverRun(GUARDED, 'A2:B2', 'B3'),
  },
];
