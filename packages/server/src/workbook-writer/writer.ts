/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The worker writer of one session (server task 2.3; design section 2, steps 2 and 5, and section
// 5 of the change `server-workbook-calculation`). It keeps the live store private to the worker
// and applies a command in two phases:
//
// 1. `prepare` applies one typed command to the private store: an edit through
//    `WorkbookDocumentStore.transact`, or an undo or a redo. The store refuses a batch whole, so a
//    refused command changes nothing and has no ticket. The store change of an applied command
//    waits in a buffer, and no reader sees it.
// 2. `commit`, after the journal reports the command frame durable, advances the logical revision,
//    captures the revision-bound snapshot, records the journal sequence of the history, and
//    releases the buffered change to the subscribers, in commit order: a change that a subscriber
//    commits waits until the current change reached every subscriber. `abandon` after a change disposes the
//    writer: the supervisor reopens it from the journal, because the store cannot drop the change.
//
// Edit checks, in order: the writer state, the base revision (the receipt check ran before, in the
// command module), the allowlist (`allowlist.ts`), then the store in one transaction: the
// protection of the sheet and the workbook (`x:sheetProtection`, `CT_SheetProtection`, ECMA-376
// Part 1, 18.3.1.85; the `locked` property of the cell format, `x:protection`, `CT_CellProtection`,
// 18.8.33, of `x:xf`, `CT_Xf`, 18.8.45; `x:workbookProtection`, `CT_WorkbookProtection`, 18.2.29),
// references, values, formulas, the history limit and the touched parts.
//
// A no-op is a command after which the store revision did not move: the store found no content
// change. It keeps the logical revision, and it is still journaled: an undo or a redo that changes
// no content still moves its history entry, and an undo whose inverse no longer applies clears
// both stacks. Replay applies each journaled command in order to rebuild both stacks. The store
// keeps calculation flags (`x:calcPr`, `CT_CalcPr`, 18.2.2), unknown content and parts as its own
// transactions do: the writer adds no op of its own.
import {
  HISTORY_BYTES_CONNECTED,
  saveXlsx,
  type HistoryOp,
  type PackageReadCounts,
  type HistorySelection,
  type StoreChange,
  type TransactResult,
  type WorkbookDocumentStore,
} from '@xlsx-editor.dev/core/store';
import {
  captureSnapshot,
  openWorkbookSnapshot,
  type WorkbookSnapshot,
} from '../workbook-source/snapshot';
import { copyEdit } from './allowlist';
import { HistorySequences } from './history';
import { recordInput } from './input-write';
import type {
  ChangeCounts,
  CommitResult,
  DurableCommit,
  HistoryEffect,
  PendingTicket,
  PrepareResult,
  ReplayRecord,
  ReplayResult,
  StoreRevision,
  WriterChange,
  WriterCounters,
  WriterInput,
  WriterLimits,
  WriterRefusal,
  WriterRefusalCode,
  WriterRevision,
  WriterStoreCode,
} from './types';

/** The default limits: the connected history limit of core, and 1,024 ops of one edit. */
export const DEFAULT_WRITER_LIMITS: WriterLimits = Object.freeze({
  historyBytes: HISTORY_BYTES_CONNECTED,
  maxOps: 1024,
});

/** The committed state that a reader sees: one logical revision and its snapshot. */
export interface WriterView {
  readonly owner: object;
  readonly revision: WriterRevision;
  readonly storeRevision: StoreRevision;
  /** Null when the committed package has no single sheet list, so no snapshot can be made. */
  readonly snapshot: WorkbookSnapshot | null;
  /** The work of the package read at open. */
  readonly work: PackageReadCounts;
}

export interface WorkbookWriter {
  readonly state: 'ready' | 'pending' | 'disposed';
  /** The committed logical revision. */
  readonly revision: WriterRevision;
  /** The store revision of the committed logical revision. */
  readonly storeRevision: StoreRevision;
  prepare(input: WriterInput): PrepareResult;
  commit(ticket: PendingTicket, durable: DurableCommit): CommitResult;
  abandon(ticket: PendingTicket): 'ready' | 'disposed' | 'unknown-ticket';
  replay(input: WriterInput, record: ReplayRecord): ReplayResult;
  /** The journal sequence of the oldest retained history entry, or null: `journal.promote`. */
  retainedSince(): number | null;
  /** The committed history state. */
  history(): { readonly canUndo: boolean; readonly canRedo: boolean; readonly entries: number };
  /** The committed view, or null after dispose. Never a prepared state. */
  view(): WriterView | null;
  /**
   * The checkpoint image of the committed revision: the package bytes that a save writes, for
   * `journal.checkpoint`. Null while a command is prepared or after dispose. `openWriter` over
   * these bytes at this revision gives the same content with empty history stacks. `snapshot` is
   * the snapshot of the committed view (`view().snapshot`), the same object: a save compares it
   * with its pin, so bytes of another writer at the same revision never pass as these.
   */
  checkpoint(): {
    readonly revision: WriterRevision;
    readonly bytes: Uint8Array;
    readonly snapshot: WorkbookSnapshot | null;
  } | null;
  /** Receive each store change after its durable commit, in order. */
  subscribe(listener: (change: WriterChange) => void): () => void;
  counters(): WriterCounters;
  dispose(): void;
}

export type WriterOpen =
  | { readonly ok: true; readonly writer: WorkbookWriter }
  | {
      readonly ok: false;
      readonly refusal:
        'unreadable-package' | 'no-workbook' | 'ambiguous-workbook' | 'bad-limit' | 'bad-revision';
    };

const isCount = (v: unknown, min: number): v is number =>
  typeof v === 'number' && Number.isSafeInteger(v) && v >= min;

/** The counts of one store change. Each op is read once; an op it cannot place counts as whole. */
export function changeCounts(change: StoreChange): ChangeCounts {
  let cells = 0;
  let rows = 0;
  let effects = 0;
  let whole = false;
  for (const op of change.ops as readonly HistoryOp[]) {
    switch (op.op) {
      case 'setCellValue':
        cells += 1;
        break;
      case 'restoreRow':
        rows += 1;
        break;
      case 'setFullCalcOnLoad':
      case 'dropCalcChain':
      case 'setDimension':
      case 'setCellFormatIndex':
      case 'setFittedRowHeights':
        effects += 1;
        break;
      default:
        // Parts or styles put back whole, or any other op: a reader cannot place it.
        whole = true;
    }
  }
  return Object.freeze({ parts: change.parts.length, cells, rows, effects, wholeWorkbook: whole });
}

interface Pending {
  readonly ticket: PendingTicket;
  readonly kind: 'edit' | 'undo' | 'redo';
  readonly accepted: boolean;
  readonly history: HistoryEffect;
  readonly change: StoreChange | undefined;
  readonly counts: ChangeCounts;
}

const NO_COUNTS: ChangeCounts = Object.freeze({
  parts: 0,
  cells: 0,
  rows: 0,
  effects: 0,
  wholeWorkbook: false,
});

/**
 * Open a writer over the bytes of a checkpoint, at its logical revision: 1 for a new session, the
 * checkpoint revision on replay. One bounded package read (`openWorkbookSnapshot`), no evaluation.
 */
export function openWriter(
  bytes: Uint8Array,
  logicalRevision: number,
  limits: Partial<WriterLimits> = {}
): WriterOpen {
  const historyBytes = limits.historyBytes ?? DEFAULT_WRITER_LIMITS.historyBytes;
  const maxOps = limits.maxOps ?? DEFAULT_WRITER_LIMITS.maxOps;
  if (!isCount(historyBytes, 1) || historyBytes > HISTORY_BYTES_CONNECTED)
    return { ok: false, refusal: 'bad-limit' };
  if (!isCount(maxOps, 1) || maxOps > DEFAULT_WRITER_LIMITS.maxOps)
    return { ok: false, refusal: 'bad-limit' };
  if (!isCount(logicalRevision, 1)) return { ok: false, refusal: 'bad-revision' };
  const opened = openWorkbookSnapshot(bytes, undefined, { historyByteLimit: historyBytes });
  if (!opened.ok) return { ok: false, refusal: opened.refusal };
  if (opened.counts.inflation !== 'complete') return { ok: false, refusal: 'unreadable-package' };
  return {
    ok: true,
    writer: makeWriter(
      opened.store,
      opened.snapshot,
      opened.counts,
      logicalRevision as WriterRevision,
      maxOps
    ),
  };
}

function makeWriter(
  opened: WorkbookDocumentStore,
  first: WorkbookSnapshot,
  work: PackageReadCounts,
  logical: WriterRevision,
  maxOps: number
): WorkbookWriter {
  let store: WorkbookDocumentStore | undefined = opened;
  let state: 'ready' | 'pending' | 'disposed' = 'ready';
  let revision = logical;
  let storeRevision = opened.revision as StoreRevision;
  const owner = Object.freeze({});
  let view: WriterView | null = Object.freeze({
    owner,
    revision,
    storeRevision,
    snapshot: first,
    work,
  });
  let pending: Pending | undefined;
  let lastSequence = 0;
  let committedHistory = { canUndo: opened.canUndo, canRedo: opened.canRedo };
  let replaying = false;
  const sequences = new HistorySequences();
  const listeners = new Set<(change: WriterChange) => void>();
  // The released changes that wait for delivery, in commit order. A listener can prepare and
  // commit the next command: its change waits until the current change reached every listener.
  let outbox: WriterChange[] = [];
  let delivering = false;
  // The store changes of the command in `prepare`, and a change outside it: a fault.
  let staging = false;
  let staged: StoreChange[] = [];
  let foreign = false;
  const unsubscribe = opened.subscribe((change) => {
    if (staging) staged.push(change);
    else foreign = true;
  });

  const c = {
    prepared: 0,
    committed: 0,
    abandoned: 0,
    disposed: 0,
    noOps: 0,
    historyMoves: 0,
    historyClears: 0,
    replayed: 0,
    replayFaults: 0,
    released: 0,
    snapshots: 1,
    cells: 0,
    rows: 0,
    parts: 0,
    effects: 0,
    wholeWorkbook: 0,
    listenerErrors: 0,
    checkpoints: 0,
  };
  const refusedCounts: Partial<Record<WriterRefusalCode, number>> = {};

  const refuse = (code: WriterRefusalCode, storeCode?: WriterStoreCode): WriterRefusal => {
    refusedCounts[code] = (refusedCounts[code] ?? 0) + 1;
    return Object.freeze({ ok: false, code, ...(storeCode ? { storeCode } : {}), revision });
  };

  function dispose(): void {
    if (state === 'disposed') return;
    state = 'disposed';
    c.disposed += 1;
    unsubscribe();
    store = undefined;
    pending = undefined;
    staged = [];
    view = null;
    listeners.clear();
    outbox = [];
  }

  /** Sends each waiting change to every listener, in commit order. One delivery at a time. */
  function deliver(): void {
    if (delivering) return;
    delivering = true;
    try {
      for (let next = outbox.shift(); next !== undefined; next = outbox.shift())
        for (const listener of [...listeners]) {
          try {
            listener(next);
          } catch {
            c.listenerErrors += 1;
          }
        }
    } finally {
      delivering = false;
    }
  }

  /** Run one store step with its changes buffered. */
  function runStaged(run: (s: WorkbookDocumentStore) => TransactResult) {
    const s = store!;
    const before = s.revision;
    staging = true;
    staged = [];
    let result: TransactResult;
    try {
      result = run(s);
    } finally {
      staging = false;
    }
    return { result, moved: s.revision !== before, changes: staged };
  }

  function prepare(input: WriterInput): PrepareResult {
    if (state === 'disposed' || foreign) {
      dispose();
      return refuse('disposed');
    }
    if (state === 'pending') return refuse('busy');
    const { kind, baseRevision } = input as { kind: unknown; baseRevision: unknown };
    if (kind !== 'edit' && kind !== 'undo' && kind !== 'redo') return refuse('malformed');
    if (typeof baseRevision !== 'number') return refuse('malformed');
    if (baseRevision !== revision) return refuse('stale-revision');
    const s = store!;

    let selection: HistorySelection | null;
    let step: ReturnType<typeof runStaged>;
    let history: HistoryEffect;
    let stepRefused: WriterStoreCode | undefined;
    if (kind === 'edit') {
      const edit = copyEdit(input as Extract<WriterInput, { kind: 'edit' }>, maxOps);
      if (typeof edit === 'string') return refuse(edit);
      step = runStaged((st) =>
        st.transact(edit.ops, {
          baseRevision: st.revision,
          ...(edit.selectionBefore ? { selectionBefore: edit.selectionBefore } : {}),
          ...(edit.selectionAfter ? { selectionAfter: edit.selectionAfter } : {}),
          ...(edit.sheet !== undefined ? { sheet: edit.sheet } : {}),
        })
      );
      if (!step.result.ok) {
        if (step.moved || step.changes.length > 0) return faulted();
        return refuse('store-refused', step.result.rejection.code);
      }
      history = step.moved ? 'added' : 'unchanged';
      selection = edit.selectionAfter ?? null;
    } else {
      selection = kind === 'undo' ? s.selectionForUndo() : s.selectionForRedo();
      const had = { canUndo: s.canUndo, canRedo: s.canRedo };
      step = runStaged((st) => (kind === 'undo' ? st.undo() : st.redo()));
      if (!step.result.ok) {
        const code = step.result.rejection.code;
        if (code === 'nothing-to-undo' || code === 'nothing-to-redo')
          return refuse('store-refused', code);
        if (step.moved || step.changes.length > 0) return faulted();
        // The inverse no longer applies: the store cleared both stacks and changed no content.
        // The command is journaled as a no-op, so a replay clears them too.
        history = had.canUndo || had.canRedo ? 'cleared' : 'unchanged';
        stepRefused = code;
        selection = null;
      } else history = 'moved';
    }
    // One published change for a moved revision, none for a no-op.
    if (step.changes.length !== (step.moved ? 1 : 0)) return faulted();
    const change = step.changes[0];
    const ticket = Object.freeze({}) as PendingTicket;
    const counts = change ? changeCounts(change) : NO_COUNTS;
    pending = { ticket, kind, accepted: step.moved, history, change, counts };
    state = 'pending';
    c.prepared += 1;
    return Object.freeze({
      ok: true,
      ticket,
      baseRevision: revision,
      revision: (step.moved ? revision + 1 : revision) as WriterRevision,
      outcome: step.moved ? 'accepted' : 'no-op',
      history,
      ...(stepRefused ? { stepRefused } : {}),
      selection,
      changed: counts,
    });
  }

  /** A store state that the writer cannot explain: dispose, so the supervisor replays. */
  function faulted(): WriterRefusal {
    dispose();
    return refuse('disposed');
  }

  function commit(ticket: PendingTicket, durable: DurableCommit): CommitResult {
    if (state === 'disposed') return { ok: false, fault: 'disposed' };
    if (!pending || pending.ticket !== ticket) return { ok: false, fault: 'unknown-ticket' };
    const { sequence } = durable;
    if (!isCount(sequence, lastSequence + 1)) return { ok: false, fault: 'bad-sequence' };
    const p = pending;
    const s = store!;
    const from = revision;
    const before = view?.snapshot;
    if (p.accepted) {
      revision = (revision + 1) as WriterRevision;
      storeRevision = s.revision as StoreRevision;
      // The snapshot of the committed package, made before any later command changes the store.
      const captured = captureSnapshot(s);
      c.snapshots += 1;
      view = Object.freeze({
        owner,
        revision,
        storeRevision,
        snapshot: captured.ok ? captured.snapshot : null,
        work,
      });
    }
    committedHistory = { canUndo: s.canUndo, canRedo: s.canRedo };
    sequences.apply(p.kind, p.history, sequence, committedHistory);
    lastSequence = sequence;
    pending = undefined;
    state = 'ready';
    c.committed += 1;
    if (!p.accepted) c.noOps += 1;
    if (p.history === 'moved') c.historyMoves += 1;
    if (p.history === 'cleared') c.historyClears += 1;
    if (p.change) {
      if (before && view?.snapshot && before !== view.snapshot)
        recordInput(before, view.snapshot, p.change);
      const released: WriterChange = Object.freeze({
        owner,
        fromRevision: from,
        toRevision: revision,
        sequence,
        replayed: replaying,
        change: Object.freeze({
          ...p.change,
          parts: Object.freeze([...p.change.parts]),
          ops: Object.freeze([...p.change.ops]),
        }),
        counts: p.counts,
      });
      c.released += 1;
      c.cells += p.counts.cells;
      c.rows += p.counts.rows;
      c.parts += p.counts.parts;
      c.effects += p.counts.effects;
      if (p.counts.wholeWorkbook) c.wholeWorkbook += 1;
      outbox.push(released);
    }
    // The revision of this commit: a listener can commit the next command before this returns.
    const committed = revision;
    deliver();
    return { ok: true, revision: committed };
  }

  function abandon(ticket: PendingTicket): 'ready' | 'disposed' | 'unknown-ticket' {
    if (state === 'disposed') return 'disposed';
    if (!pending || pending.ticket !== ticket) return 'unknown-ticket';
    c.abandoned += 1;
    // A change that the store holds cannot be dropped: the supervisor reopens from the journal.
    if (pending.accepted || pending.history !== 'unchanged') {
      dispose();
      return 'disposed';
    }
    pending = undefined;
    state = 'ready';
    return 'ready';
  }

  function replay(input: WriterInput, record: ReplayRecord): ReplayResult {
    const { revision: expected, outcome, sequence } = record;
    const fail = (fault: Exclude<ReplayResult, { ok: true }>['fault']): ReplayResult => {
      c.replayFaults += 1;
      if (fault !== 'busy') dispose();
      return { ok: false, fault };
    };
    if (state === 'disposed') return fail('disposed');
    // Replay rebuilds the journal order before any live command: a listener of a live commit
    // cannot start it while the writer still delivers that commit.
    if (state === 'pending' || delivering) return fail('busy');
    const p = prepare(input);
    if (!p.ok) return fail(p.code === 'disposed' ? 'disposed' : 'refused');
    if (p.outcome !== outcome) return fail('outcome-mismatch');
    if (p.revision !== expected) return fail('revision-mismatch');
    replaying = true;
    let done: CommitResult;
    try {
      done = commit(p.ticket, { sequence });
    } finally {
      replaying = false;
    }
    if (!done.ok) return fail('bad-sequence');
    c.replayed += 1;
    return { ok: true, revision: done.revision };
  }

  const writer: WorkbookWriter = {
    get state() {
      return state;
    },
    get revision() {
      return revision;
    },
    get storeRevision() {
      return storeRevision;
    },
    prepare,
    commit,
    abandon,
    replay,
    retainedSince: () => sequences.retainedSince(),
    history: () => Object.freeze({ ...committedHistory, entries: sequences.entries }),
    view: () => view,
    checkpoint() {
      if (state !== 'ready' || !store || !view) return null;
      // The save copy keeps the flags that a save sets, such as an invalid pivot cache, so a
      // writer reopened from the checkpoint keeps them too.
      const bytes = saveXlsx(store.saveCopy());
      c.checkpoints += 1;
      return Object.freeze({ revision, bytes, snapshot: view.snapshot });
    },
    subscribe(listener) {
      if (state === 'disposed') return () => {};
      listeners.add(listener);
      return () => listeners.delete(listener);
    },
    counters: () => Object.freeze({ ...c, refused: Object.freeze({ ...refusedCounts }) }),
    dispose,
  };
  return Object.freeze(writer);
}
