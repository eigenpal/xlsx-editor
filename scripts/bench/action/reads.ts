// The read inventory of the action work checks (design.md, "Ownership and measurement": "For each
// read record its stable identifier, owner, callers, input identity, result size, invalidation
// and release rule"). Each entry wraps one existing work recorder of the engine and gives each
// counter its unit. The engine keeps only integer counters; the identifiers, units, callers and
// attribution live here, test-side, so no registry or label ships in a package.
//
// A sample reads every counter of every measured read. A read that the engine does not count
// has `status: 'unmeasured'`: a probe writes no work record for it, so a report shows it as
// unknown, never as zero. `workProbeReads` adds the counters of the store work probe
// (`workProbeTestRecorder` in `packages/core/src/store/work-probe.ts`), whose calls a shipped
// build removes. Its table `WORK_PROBE_COUNTERS` names each exact key.
//
// The `source` of an entry is a repository-relative path and symbol for a developer. A report
// never holds it (`schema.ts`).

import { layoutWorkTestRecorder } from '../../../packages/core/src/layout/sheet-layout.ts';
import { rowHeightTestRecorder } from '../../../packages/core/src/layout/row-height.ts';
import { sheetIndexTestRecorder } from '../../../packages/core/src/store/workbook/sheet-index.ts';
import { protectionWorkTestRecorder } from '../../../packages/core/src/store/store/sheet-protection.ts';
import { cellChildTestRecorder } from '../../../packages/core/src/store/store/cells.ts';
import { hostWorkTestRecorder } from '../../../packages/core/src/automation/host-memo.ts';
import {
  workProbeTestRecorder,
  type WorkCounter,
} from '../../../packages/core/src/store/work-probe.ts';
import type { InvalidationReason, Owner, Unit } from './schema.ts';

/** One counter of a read, with its unit. */
export interface ReadCounter {
  /** The key of the counter in its recorder. A report names it by `counterId`. */
  readonly counter: string;
  readonly unit: Unit;
}

/** One read of the inventory. */
export interface ReadEntry {
  /** The stable identifier, for example `store.sheet-index`. */
  readonly id: string;
  readonly owner: Owner;
  /** The repository-relative path and symbol of the owner. Never part of a report. */
  readonly source: string;
  readonly counters: readonly ReadCounter[];
  /** What keys the result, for example the identity of a worksheet part revision. */
  readonly input: string;
  /** The known callers, as caller identifiers. Route discovery checks this list. */
  readonly callers: readonly string[];
  readonly invalidation: readonly InvalidationReason[];
  /** When the owner releases the result. */
  readonly release: 'weak-key' | 'per-call' | 'per-batch' | 'close' | 'none';
  readonly status: 'measured' | 'unmeasured';
  /** The current values of the counters, keyed by counter. Absent for an unmeasured read. */
  readonly sample?: () => Readonly<Record<string, number>>;
}

/** A sample of every measured read: read, then counter, then value. */
export type ReadSample = ReadonlyMap<string, Readonly<Record<string, number>>>;

const sheetIndexWork = sheetIndexTestRecorder();
const rowHeightWork = rowHeightTestRecorder();
const layoutWork = layoutWorkTestRecorder();
const protectionWork = protectionWorkTestRecorder();
const cellChildWork = cellChildTestRecorder();
const hostWork = hostWorkTestRecorder();

/**
 * The values of the counters of a recorder, as a record. A missing counter, or one that is not a
 * whole nonnegative number, throws (`checkedCount`).
 */
const pick = (
  recorder: object,
  counters: readonly ReadCounter[]
): Readonly<Record<string, number>> => {
  const out: Record<string, number> = Object.create(null);
  for (const { counter } of counters)
    out[counter] = checkedCount((recorder as Record<string, unknown>)[counter], counter);
  return out;
};

/** `value` as a counter value: a whole nonnegative number, or a throw that names `counter`. */
function checkedCount(value: unknown, counter: string): number {
  if (typeof value !== 'number' || !Number.isSafeInteger(value) || value < 0)
    throw new Error(`the recorder has no whole nonnegative counter ${counter}`);
  return value;
}

const SHEET_INDEX: readonly ReadCounter[] = [
  { counter: 'builds', unit: 'build' },
  { counter: 'cells', unit: 'cell' },
];
const ROW_HEIGHT: readonly ReadCounter[] = [
  { counter: 'measured', unit: 'row' },
  { counter: 'cached', unit: 'row' },
];
const LAYOUT_WINDOW: readonly ReadCounter[] = [
  { counter: 'looked', unit: 'cell' },
  { counter: 'resolved', unit: 'cell' },
  { counter: 'searches', unit: 'search' },
  { counter: 'searchSteps', unit: 'step' },
  { counter: 'keySteps', unit: 'key' },
  { counter: 'mergesRead', unit: 'range' },
  { counter: 'ruleChecks', unit: 'rule' },
  { counter: 'drawingsRead', unit: 'drawing' },
];
const PROTECTION: readonly ReadCounter[] = [
  { counter: 'sheetResolves', unit: 'sheet' },
  { counter: 'protectionReads', unit: 'part' },
  { counter: 'formatReads', unit: 'format' },
  { counter: 'styleReads', unit: 'format' },
];
const CELL_CHILD: readonly ReadCounter[] = [
  { counter: 'walks', unit: 'call' },
  { counter: 'nodes', unit: 'node' },
];
const HOST: readonly ReadCounter[] = [
  { counter: 'sheets', unit: 'sheet' },
  { counter: 'names', unit: 'item' },
  { counter: 'folds', unit: 'item' },
  { counter: 'values', unit: 'cell' },
  { counter: 'styles', unit: 'cell' },
  { counter: 'rows', unit: 'row' },
  { counter: 'codes', unit: 'format' },
  { counter: 'guarded', unit: 'part' },
  { counter: 'locks', unit: 'format' },
  { counter: 'searches', unit: 'search' },
];

/** The reads that the existing recorders of the engine count. */
export const MEASURED_READS: readonly ReadEntry[] = [
  {
    id: 'store.sheet-index',
    owner: 'store',
    source: 'packages/core/src/store/workbook/sheet-index.ts#sheetIndex',
    counters: SHEET_INDEX,
    input: 'worksheet part revision',
    callers: ['store.transact', 'editor.snapshot', 'layout.window', 'automation.batch'],
    invalidation: ['row-change', 'part-replace', 'structure', 'history'],
    release: 'weak-key',
    status: 'measured',
    sample: () => pick(sheetIndexWork, SHEET_INDEX),
  },
  {
    id: 'layout.row-height',
    owner: 'layout',
    source: 'packages/core/src/layout/row-height.ts#rowAutoHeight',
    counters: ROW_HEIGHT,
    input: 'row element and text context',
    callers: ['layout.window'],
    invalidation: ['row-change', 'font', 'width', 'style', 'zoom'],
    release: 'weak-key',
    status: 'measured',
    sample: () => pick(rowHeightWork, ROW_HEIGHT),
  },
  {
    id: 'layout.window',
    owner: 'layout',
    source: 'packages/core/src/layout/sheet-layout.ts#layoutSheet',
    counters: LAYOUT_WINDOW,
    input: 'sheet index and viewport',
    callers: ['editor.render', 'preview.render', 'fidelity.paint'],
    invalidation: ['row-change', 'pane', 'zoom', 'width', 'font'],
    release: 'per-call',
    status: 'measured',
    sample: () => pick(layoutWork, LAYOUT_WINDOW),
  },
  {
    id: 'store.protection',
    owner: 'store',
    source: 'packages/core/src/store/store/sheet-protection.ts#protectionChecks',
    counters: PROTECTION,
    input: 'worksheet root and cell format index',
    callers: ['store.transact', 'editor.snapshot', 'automation.batch'],
    invalidation: ['permission', 'style', 'part-replace'],
    release: 'per-call',
    status: 'measured',
    sample: () => pick(protectionWork, PROTECTION),
  },
  {
    id: 'store.cell-child',
    owner: 'store',
    source: 'packages/core/src/store/store/cells.ts#holdsWrappedValue',
    counters: CELL_CHILD,
    input: 'cell element',
    callers: ['store.transact', 'editor.snapshot'],
    invalidation: ['row-change'],
    release: 'weak-key',
    status: 'measured',
    sample: () => pick(cellChildWork, CELL_CHILD),
  },
  {
    id: 'automation.host',
    owner: 'automation',
    source: 'packages/core/src/automation/host-memo.ts#readMemo',
    counters: HOST,
    input: 'one automation batch',
    callers: ['automation.batch'],
    invalidation: ['revision'],
    release: 'per-batch',
    status: 'measured',
    sample: () => pick(hostWork, HOST),
  },
];

type WorkProbeRead = {
  readonly read: string;
  readonly owner: Owner;
  readonly unit: Unit;
  readonly source: string;
};

const probeRead =
  (read: string, owner: Owner, source: string) =>
  (unit: Unit): WorkProbeRead => ({
    read,
    owner,
    unit,
    source,
  });
const blocked = probeRead(
  'store.blocked-cells',
  'store',
  'packages/core/src/store/store/clear-range.ts#blockedCells'
);
const masters = probeRead(
  'store.master-cells',
  'store',
  'packages/core/src/store/store/clear-range.ts#masterCells'
);
const arrays = probeRead(
  'store.array-ranges',
  'store',
  'packages/core/src/store/store/cells.ts#arrayRangesOf'
);
const bookFormula = probeRead(
  'store.workbook-formula',
  'store',
  'packages/core/src/store/store/calc.ts#workbookHasFormula'
);
const partFormula = probeRead(
  'store.formula-scan',
  'store',
  'packages/core/src/store/store/calc.ts#partHasFormula'
);
const facts = probeRead(
  'editor.sheet-facts',
  'editor',
  'packages/core/src/editor/sheet-facts.ts#sheetFacts'
);
const hidden = probeRead(
  'editor.hidden-lines',
  'editor',
  'packages/core/src/editor/sheet-facts.ts#hiddenLines'
);
const totals = probeRead(
  'editor.selection-totals',
  'editor',
  'packages/core/src/editor/selection-totals.ts#readSelectionTotals'
);
const keys = probeRead(
  'layout.sorted-keys',
  'layout',
  'packages/core/src/layout/row-keys.ts#sortedKeys'
);
const delta = probeRead(
  'store.row-delta',
  'store',
  'packages/core/src/store/workbook/row-delta.ts#recordRowDelta'
);
const index = probeRead(
  'store.sheet-index-delta',
  'store',
  'packages/core/src/store/workbook/sheet-index.ts#sheetIndex'
);
const columns = probeRead(
  'store.column-sets',
  'store',
  'packages/core/src/store/workbook/column-sets.ts'
);
const itemList = probeRead(
  'store.row-item-list',
  'store',
  'packages/core/src/store/store/row-item-list.ts'
);
const touched = probeRead(
  'store.touched-parts',
  'store',
  'packages/core/src/store/store/part-checks.ts#touchedPartViolation'
);
const stringIndex = probeRead(
  'store.shared-string-index',
  'store',
  'packages/core/src/store/store/shared-strings.ts'
);
const stringCopy = probeRead(
  'store.shared-string-copy',
  'store',
  'packages/core/src/store/store/shared-strings.ts'
);
const structure = probeRead(
  'store.structure-check',
  'store',
  'packages/core/src/store/structure/structure.ts#structureBlocker'
);
const rowAxis = probeRead(
  'layout.row-axis',
  'layout',
  'packages/core/src/layout/row-axis-delta.ts#sheetGeometryOf'
);
const rowAxisCopy = probeRead(
  'layout.row-axis-copy',
  'layout',
  'packages/core/src/layout/axis.ts#axisWithSizes'
);
const historyCharge = probeRead(
  'store.history-charge',
  'store',
  'packages/core/src/store/store/history-charge.ts#inverseCharge'
);
const historyReuse = probeRead(
  'store.history-reuse',
  'store',
  'packages/core/src/store/store/history-record.ts#noteReuse'
);
const historyFit = probeRead(
  'store.history-fit',
  'store',
  'packages/core/src/store/store/history-record.ts#noteHistory'
);
const childCopy = probeRead(
  'store.child-list-copy',
  'store',
  'packages/core/src/store/store/tree-edit.ts#withChild'
);

/**
 * Each counter of the store work probe (`packages/core/src/store/work-probe.ts`), by its exact
 * key, with the read that it belongs to and its unit. The keys equal `workCounterNames()`: a test
 * fails on a key that one side has and the other has not. The report command reads this table.
 */
export const WORK_PROBE_COUNTERS: Readonly<Record<WorkCounter, WorkProbeRead>> = {
  blockedCellsBuilds: blocked('build'),
  blockedCellsDeltas: blocked('step'),
  blockedCellsVisits: blocked('cell'),
  masterCellsBuilds: masters('build'),
  masterCellsDeltas: masters('step'),
  masterCellsVisits: masters('cell'),
  arrayRangesBuilds: arrays('build'),
  arrayRangesDeltas: arrays('step'),
  arrayRangesVisits: arrays('cell'),
  workbookFormulaChecks: bookFormula('call'),
  formulaScans: partFormula('call'),
  formulaFactDeltas: partFormula('step'),
  formulaScanElements: partFormula('node'),
  sheetFactsBuilds: facts('build'),
  sheetFactsVisits: facts('cell'),
  hiddenLinesBuilds: hidden('build'),
  hiddenLinesRows: hidden('row'),
  hiddenLinesCols: hidden('column'),
  selectionTotalSteps: totals('step'),
  sortedKeysBuilds: keys('build'),
  sortedKeysEntries: keys('key'),
  rowDeltaRecords: delta('call'),
  rowDeltaChanges: delta('row'),
  sheetIndexDeltas: index('build'),
  sheetIndexRowsReindexed: index('row'),
  sheetIndexNodesCopied: index('node'),
  sheetIndexSlotsCopied: index('entry'),
  sheetIndexReuses: index('call'),
  sheetIndexFallbacks: index('build'),
  sheetIndexOrderCopies: index('call'),
  sheetIndexOrderEntries: index('key'),
  columnSetBuilds: columns('build'),
  columnSetCells: columns('cell'),
  columnSetUpdates: columns('column'),
  rowItemListCopies: itemList('call'),
  rowItemReferencesCopied: itemList('entry'),
  rowItemsCopied: itemList('item'),
  touchedPartChecks: touched('call'),
  touchedSheetParts: touched('part'),
  touchedRowVisits: touched('row'),
  touchedChangedRows: touched('row'),
  touchedSameRows: touched('part'),
  touchedDeltaParts: touched('part'),
  touchedDeltaMisses: touched('part'),
  touchedDeltaUnproven: touched('part'),
  sharedStringIndexBuilds: stringIndex('build'),
  sharedStringIndexItems: stringIndex('item'),
  sharedStringCopies: stringCopy('call'),
  sharedStringItemsCopied: stringCopy('item'),
  structureChecks: structure('call'),
  structureSheetVisits: structure('sheet'),
  structureSheetReuses: structure('sheet'),
  childListCopies: childCopy('call'),
  childNodesCopied: childCopy('node'),
  rowAxisBuilds: rowAxis('build'),
  rowAxisDeltas: rowAxis('step'),
  rowAxisFallbacks: rowAxis('build'),
  rowAxisBlocksCopied: rowAxisCopy('range'),
  rowAxisSegmentsCopied: rowAxisCopy('item'),
  rowAxisReferencesCopied: rowAxisCopy('entry'),
  historyChargeNodes: historyCharge('node'),
  historyChargeSlots: historyCharge('item'),
  historyChargeReuses: historyReuse('entry'),
  historyEvictions: historyFit('entry'),
};

/** The reads of the work probe, grouped from `WORK_PROBE_COUNTERS`, with no sample yet. */
function workProbeEntries(): ReadEntry[] {
  const out = new Map<string, ReadEntry>();
  for (const [key, c] of Object.entries(WORK_PROBE_COUNTERS) as [WorkCounter, WorkProbeRead][]) {
    const prev = out.get(c.read);
    out.set(c.read, {
      id: c.read,
      owner: c.owner,
      source: c.source,
      counters: [...(prev?.counters ?? []), { counter: key, unit: c.unit }],
      input: 'worksheet part or sheet index revision',
      callers: [],
      invalidation: ['row-change', 'part-replace', 'structure', 'history'],
      release: 'weak-key',
      status: 'unmeasured',
    });
  }
  return [...out.values()];
}

/** The shape of the store work probe recorder that `workProbeReads` reads. */
export interface WorkProbeRecorder {
  snapshot(): Readonly<Record<string, number>>;
}

/**
 * The reads of the store work probe, measured through `recorder`. It throws when a snapshot key
 * has no entry in `WORK_PROBE_COUNTERS`, and a sample throws when a key of that table is missing
 * from the snapshot or is not a whole nonnegative number. A missing counter is never a zero.
 */
export function workProbeReads(
  recorder: WorkProbeRecorder = workProbeTestRecorder()
): readonly ReadEntry[] {
  const check = (snap: Readonly<Record<string, number>>): void => {
    const unknown = Object.keys(snap).filter((k) => !Object.hasOwn(WORK_PROBE_COUNTERS, k));
    if (unknown.length > 0)
      throw new Error(`the work probe has counters with no read entry: ${unknown.join(', ')}`);
    const missing = Object.keys(WORK_PROBE_COUNTERS).filter(
      (k) => !Number.isSafeInteger(snap[k]) || (snap[k] as number) < 0
    );
    if (missing.length > 0)
      throw new Error(`the work probe lacks or breaks counters: ${missing.join(', ')}`);
  };
  check(recorder.snapshot());
  return workProbeEntries().map((entry) => ({
    ...entry,
    status: 'measured' as const,
    sample: () => {
      const snap = recorder.snapshot();
      check(snap);
      const out: Record<string, number> = {};
      for (const { counter } of entry.counters) out[counter] = snap[counter]!;
      return out;
    },
  }));
}

/** The reads of the work probe with no recorder: each one unmeasured, for absent-counter tests. */
export const UNMEASURED_WORK_PROBE_READS: readonly ReadEntry[] = workProbeEntries();

/** An inventory: its reads, and a sample of every measured read at once. */
export interface ReadInventory {
  readonly reads: readonly ReadEntry[];
  sample(): ReadSample;
  entry(id: string): ReadEntry | undefined;
}

/**
 * The counters of `read` in one value of its `sample`, checked: exactly the counters of the
 * entry, each a whole nonnegative number. A missing, extra or invalid counter throws: a sample
 * that does not match its entry is never read as a zero or dropped.
 */
function checkedRecord(read: ReadEntry, value: unknown): Readonly<Record<string, number>> {
  if (typeof value !== 'object' || value === null)
    throw new Error(`${read.id}: the sample is not a record`);
  const names = new Set(read.counters.map((c) => c.counter));
  const extra = Object.keys(value).filter((k) => !names.has(k));
  if (extra.length > 0) throw new Error(`${read.id}: the sample has unknown counters ${extra}`);
  const out: Record<string, number> = Object.create(null);
  for (const { counter } of read.counters) {
    if (!Object.hasOwn(value, counter))
      throw new Error(`${read.id}: the sample lacks the counter ${counter}`);
    out[counter] = checkedCount((value as Record<string, unknown>)[counter], counter);
  }
  return Object.freeze(out);
}

/**
 * An inventory of `reads`. Two entries with one identifier, or one counter twice in one entry,
 * throw. The default is every measured read: the existing recorders and the store work probe.
 * Each sample checks every value (`checkedRecord`).
 */
export function readInventory(
  reads: readonly ReadEntry[] = [...MEASURED_READS, ...workProbeReads()]
): ReadInventory {
  const byId = new Map<string, ReadEntry>();
  for (const r of reads) {
    if (byId.has(r.id)) throw new Error(`two reads named ${r.id}`);
    const names = new Set(r.counters.map((c) => c.counter));
    if (names.size !== r.counters.length) throw new Error(`a counter of ${r.id} appears twice`);
    if ((r.status === 'measured') !== (r.sample !== undefined))
      throw new Error(`${r.id}: a measured read, and only a measured read, has a sample`);
    byId.set(r.id, r);
  }
  return {
    reads,
    entry: (id) => byId.get(id),
    sample() {
      const out = new Map<string, Readonly<Record<string, number>>>();
      for (const r of reads) if (r.sample) out.set(r.id, checkedRecord(r, r.sample()));
      return out;
    },
  };
}

/** The report identifier of a recorder key: `searchSteps` becomes `search-steps`. */
export const counterId = (key: string): string =>
  key.replace(/[A-Z]/g, (c) => `-${c.toLowerCase()}`);

/** One counter change between two samples. */
export interface ReadDelta {
  readonly read: string;
  readonly owner: Owner;
  /** The report identifier of the counter (`counterId`). */
  readonly counter: string;
  readonly unit: Unit;
  /** The change. Negative when a recorder was reset between the samples. */
  readonly count: number;
}

/**
 * The change of every measured counter from `before` to `after`, zero changes included. A
 * measured read or a counter that one sample lacks, a read that the inventory does not measure,
 * and a value that is not a whole nonnegative number throw: a missing value is never a zero.
 */
export function diffSamples(
  inventory: ReadInventory,
  before: ReadSample,
  after: ReadSample
): ReadDelta[] {
  const measured = inventory.reads.filter((r) => r.status === 'measured');
  const ids = new Set(measured.map((r) => r.id));
  for (const [name, sample] of [
    ['before', before],
    ['after', after],
  ] as const)
    for (const id of sample.keys())
      if (!ids.has(id))
        throw new Error(`the ${name} sample has a read with no measured entry: ${id}`);
  const out: ReadDelta[] = [];
  for (const r of measured) {
    const a = before.get(r.id);
    const b = after.get(r.id);
    if (!a || !b) throw new Error(`${r.id}: the ${a ? 'after' : 'before'} sample lacks the read`);
    const va = checkedRecord(r, a);
    const vb = checkedRecord(r, b);
    for (const c of r.counters)
      out.push({
        read: r.id,
        owner: r.owner,
        counter: counterId(c.counter),
        unit: c.unit,
        count: vb[c.counter]! - va[c.counter]!,
      });
  }
  return out;
}
