/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The in-process command processor of the worker (server task 2.3; design section 2, "Edit and
 * result contract", and section 5, "Save and recovery", of the change `server-workbook-calculation`).
 *
 * It joins the command boundary to the worker writer: it decodes untrusted command bytes, computes
 * the content digest, checks the receipt window, prepares the command on the writer, and gives
 * back the canonical journal record. It holds the writer ticket and the window ticket itself, so
 * no ticket leaves it. The caller journals the record and then calls `confirm` with the durable
 * journal sequence, or `abandon`. No transport, no supervisor, no authority, no calculation.
 *
 * Construction and disposal:
 * - `commandProcessor` takes a writer in the `ready` state and owns it from then on. It builds one
 *   receipt window, from the receipt snapshot of the base checkpoint or new at revision 1.
 * - The window revision and the writer revision are equal at every step. A difference, a writer
 *   fault or an unexpected answer closes the processor: it drops a held command and disposes the
 *   writer. The session then reopens from the journal.
 * - `close` does the same on purpose, for a revoked grant or a teardown. Every later call refuses.
 *
 * One step runs at a time. `prepare` and `replay` await a digest, so the processor is `working`
 * from their first line to their answer, and every other call refuses or answers `false` or `null`
 * in that time. Nothing is queued.
 */
import type { HistorySelection } from '@xlsx-editor.dev/core/store';
import type {
  ChangeCounts,
  HistoryEffect,
  PendingTicket,
  WriterRefusalCode,
  WriterStoreCode,
} from '../workbook-writer/types';
import { isRevision } from '../workbook/protocol';
import type { WorkbookWriter } from '../workbook-writer/writer';
import { decodeCommand, positive } from './decode';
import { contentDigest, webCryptoDigest } from './digest';
import { encodeSnapshot } from './encode';
import { commandLimits, type CommandLimits } from './limits';
import { decodeRecord, decodeSnapshot, encodeRecord } from './record';
import type {
  CommandField,
  CommandRefusalCode,
  DigestPort,
  EditReceipt,
  SessionGeneration,
} from './types';
import { ReceiptWindow, type CommandCounters, type CommandTicket } from './window';

/** A session generation: 16 bytes from the supervisor, as 32 lowercase hexadecimal digits. */
const GENERATION_LENGTH = 32;

export type ProcessorRefusalCode =
  | CommandRefusalCode
  /** The store refused the command; `storeCode` names its fixed reason. */
  | 'store-refused'
  /** The writer allowlist refused it (the decoder normally refuses first). */
  | Extract<WriterRefusalCode, 'unsupported-operation' | 'too-many-ops'>
  /** The writer faulted. The processor is closed: reopen from the journal. */
  | 'disposed'
  /** The window and the writer disagree on the revision. The processor is closed. */
  | 'diverged'
  /** The next logical revision cannot travel in a workbook summary. */
  | 'revision-limit';

const REFUSAL_CODES = [
  'malformed',
  'too-large',
  'unsupported-operation',
  'internal-operation',
  'mixed-sheets',
  'too-many-ranges',
  'digest-failed',
  'stale-generation',
  'request-gap',
  'request-reused',
  'request-expired',
  'stale-revision',
  'busy',
  'closed',
  'store-refused',
  'too-many-ops',
  'disposed',
  'diverged',
  'revision-limit',
] as const satisfies readonly ProcessorRefusalCode[];

/** What a prepared command does, as plain data that a reply can carry. */
export interface CommandChange {
  readonly changed: ChangeCounts;
  readonly history: HistoryEffect;
  /** The store reason of an undo or redo whose inverse no longer applied, or null. */
  readonly stepRefused: WriterStoreCode | null;
  /** The selection to show after the command, or null. */
  readonly selection: HistorySelection | null;
}

export type PrepareOutcome =
  /** Applied in the worker, not yet durable: journal `record`, then `confirm` or `abandon`. */
  | {
      readonly kind: 'prepared';
      readonly receipt: EditReceipt;
      readonly record: Uint8Array;
      readonly change: CommandChange;
    }
  /** A retry: the stored receipt. Nothing was applied. */
  | { readonly kind: 'duplicate'; readonly receipt: EditReceipt }
  /** Nothing was applied, and the request id stays free. */
  | {
      readonly kind: 'refused';
      readonly code: ProcessorRefusalCode;
      readonly field?: CommandField;
      readonly storeCode?: WriterStoreCode;
      /** The current logical revision, unchanged. */
      readonly revision: number;
    };

/** The numbers that the open stream gives with each journal command. */
export interface ReplayExpectation {
  readonly sequence: number;
  readonly requestId: number;
  readonly revision: number;
}

export type ProcessorState = 'ready' | 'working' | 'pending' | 'closed';

/** The state of the processor, as numbers. `pending` is the held command, for a confirm check. */
export interface ProcessorStatus {
  readonly state: ProcessorState;
  readonly revision: number;
  readonly lastRequestId: number;
  /** The highest confirmed or replayed journal sequence, or 0. */
  readonly lastSequence: number;
  /** The journal sequence of the oldest retained history entry, or null: `journal.promote`. */
  readonly retainedSince: number | null;
  readonly pending: {
    readonly requestId: number;
    readonly baseRevision: number;
    readonly revision: number;
    readonly outcome: 'accepted' | 'no-op';
  } | null;
}

export interface ProcessorCounters {
  readonly prepares: number;
  readonly prepared: number;
  readonly duplicates: number;
  readonly refused: Readonly<Record<ProcessorRefusalCode, number>>;
  readonly confirmed: number;
  readonly confirmFaults: number;
  readonly abandoned: number;
  readonly replayed: number;
  readonly replayFaults: number;
  readonly snapshots: number;
  readonly closes: number;
  readonly window: CommandCounters;
}

export interface CommandProcessor {
  readonly state: ProcessorState;
  readonly revision: number;
  readonly lastRequestId: number;
  readonly lastSequence: number;
  /** Decode, check and prepare one command from untrusted bytes. */
  prepare(bytes: Uint8Array): Promise<PrepareOutcome>;
  /** Commit the held command after its journal record is durable at `sequence`. */
  confirm(sequence: number): boolean;
  /** Drop the held command: the journal refused it or was not asked. */
  abandon(): void;
  /** Apply one durable journal record, in order, during a reopen. */
  replay(record: Uint8Array, expected: ReplayExpectation): Promise<boolean>;
  /** The canonical receipt snapshot for a checkpoint, only when `ready`. */
  snapshot(): Uint8Array | null;
  status(): ProcessorStatus;
  counters(): ProcessorCounters;
  /** Revoke or tear down: drop a held command and dispose the writer. */
  close(): void;
}

export interface CommandProcessorOptions {
  /** The canonical receipt snapshot of the base checkpoint (`encodeSnapshot`). */
  readonly snapshot?: Uint8Array;
  /** Validated again with `commandLimits`. */
  readonly limits?: CommandLimits;
  /**
   * The receipt window of the session: the receipts that its durable journal keeps. It replaces
   * `limits.receiptWindow`, so a request id expires here exactly when the journal drops it.
   * Validated with `commandLimits`; the snapshot must fit it.
   */
  readonly receiptWindow?: number;
  /** The SHA-256 port. Web Crypto by default. */
  readonly digest?: DigestPort;
}

/**
 * Whether a logical revision of the window equals one of the writer. The two modules brand their
 * revisions apart; both count the same logical revision.
 */
function same(a: number, b: number): boolean {
  return a === b;
}

/** Whether `value` is 32 lowercase hexadecimal digits. */
function isGeneration(value: unknown): value is SessionGeneration {
  if (typeof value !== 'string' || value.length !== GENERATION_LENGTH) return false;
  for (let i = 0; i < value.length; i += 1) {
    const c = value.charCodeAt(i);
    if (!((c >= 0x30 && c <= 0x39) || (c >= 0x61 && c <= 0x66))) return false;
  }
  return true;
}

function copySelection(s: HistorySelection | null): HistorySelection | null {
  if (s === null) return null;
  const cell = (c: { readonly row: number; readonly col: number }) =>
    Object.freeze({ row: c.row, col: c.col });
  const box = (b: HistorySelection['range']) => Object.freeze([b[0], b[1], b[2], b[3]] as const);
  return Object.freeze({
    sheet: s.sheet,
    active: cell(s.active),
    anchor: cell(s.anchor),
    focus: cell(s.focus),
    range: box(s.range),
    ...(s.ranges !== undefined
      ? { ranges: Object.freeze(s.ranges.map(box)), activeRange: s.activeRange }
      : {}),
  });
}

function copyCounts(c: ChangeCounts): ChangeCounts {
  return Object.freeze({
    parts: c.parts,
    cells: c.cells,
    rows: c.rows,
    effects: c.effects,
    wholeWorkbook: c.wholeWorkbook,
  });
}

/**
 * The processor of one session generation over one writer. `null` when the generation, the
 * limits or the snapshot is not valid, the writer is not `ready`, or the receipt window and the
 * writer start at different revisions.
 */
export function commandProcessor(
  writer: WorkbookWriter,
  generation: string,
  options: CommandProcessorOptions = {}
): CommandProcessor | null {
  if (!isGeneration(generation)) return null;
  const limits = commandLimits({
    ...(options.limits ?? {}),
    ...(options.receiptWindow === undefined ? {} : { receiptWindow: options.receiptWindow }),
  });
  if (limits === null) return null;
  // Each command names this generation (`GENERATION_LENGTH` characters): a smaller decode bound
  // would refuse every command as malformed, so the limits are refused here.
  if (limits.maxGenerationLength < GENERATION_LENGTH) return null;
  if (writer.state !== 'ready') return null;
  let window: ReceiptWindow;
  if (options.snapshot === undefined) {
    window = ReceiptWindow.open(generation, limits);
  } else {
    const snap = decodeSnapshot(options.snapshot, limits);
    if (!snap.ok) return null;
    // `decodeSnapshot` checked the chain and the window size with the same limits.
    const restored = ReceiptWindow.restore(generation, snap.snapshot, limits);
    if (!restored.ok) return null;
    window = restored.window;
  }
  if (!same(window.revision, writer.revision)) return null;
  return makeProcessor(writer, window, limits, options.digest ?? webCryptoDigest);
}

interface Held {
  readonly windowTicket: CommandTicket;
  readonly writerTicket: PendingTicket;
  readonly receipt: EditReceipt;
}

function makeProcessor(
  writer: WorkbookWriter,
  window: ReceiptWindow,
  limits: CommandLimits,
  digest: DigestPort
): CommandProcessor {
  let state: ProcessorState = 'ready';
  let held: Held | null = null;
  let lastSequence = 0;
  const refusedCounts = Object.create(null) as Record<ProcessorRefusalCode, number>;
  for (const code of REFUSAL_CODES) refusedCounts[code] = 0;
  const c = {
    prepares: 0,
    prepared: 0,
    duplicates: 0,
    confirmed: 0,
    confirmFaults: 0,
    abandoned: 0,
    replayed: 0,
    replayFaults: 0,
    snapshots: 0,
    closes: 0,
  };

  const refused = (
    code: ProcessorRefusalCode,
    extra: { readonly field?: CommandField; readonly storeCode?: WriterStoreCode } = {}
  ): PrepareOutcome => {
    refusedCounts[code] += 1;
    return Object.freeze({
      kind: 'refused',
      code,
      ...(extra.field !== undefined ? { field: extra.field } : {}),
      ...(extra.storeCode !== undefined ? { storeCode: extra.storeCode } : {}),
      revision: window.revision,
    });
  };

  /** Ends the session state. Idempotent. */
  function close(): void {
    if (state === 'closed') return;
    state = 'closed';
    c.closes += 1;
    held = null;
    // Dispose drops a prepared command of the writer too. The window is dropped with the processor:
    // the state above refuses every later call.
    writer.dispose();
  }

  /** The two revisions agree and the writer can take a command. */
  function aligned(): boolean {
    return writer.state === 'ready' && same(window.revision, writer.revision);
  }

  async function prepare(bytes: Uint8Array): Promise<PrepareOutcome> {
    if (state === 'closed') return refused('closed');
    if (state !== 'ready') return refused('busy');
    state = 'working';
    c.prepares += 1;
    try {
      const decoded = decodeCommand(bytes, limits);
      if (!decoded.ok) return refused(decoded.code, { field: decoded.field ?? 'body' });
      const envelope = decoded.envelope;
      const hashed = await contentDigest(envelope.canonical, digest);
      // A `close` during the digest wins: nothing more runs.
      if ((state as ProcessorState) === 'closed') return refused('closed');
      if (!hashed.ok) return refused('digest-failed', { field: 'body' });
      if (!aligned()) {
        const code = writer.state === 'disposed' ? 'disposed' : 'diverged';
        close();
        return refused(code);
      }
      const pre = window.preflight(envelope, hashed.digest);
      if (!pre.ok) return refused(pre.code);
      if (pre.kind === 'duplicate') {
        c.duplicates += 1;
        return Object.freeze({ kind: 'duplicate', receipt: pre.receipt });
      }
      const ticket = pre.ticket;
      // A receipt must still be confirmable in the 32-bit open and view protocols.
      // Refuse new work before touching the store. A retry above still finds its receipt.
      if (!isRevision(writer.revision + 1)) {
        window.release(ticket);
        return refused('revision-limit');
      }
      const p = writer.prepare(envelope.command);
      if (!p.ok) {
        window.release(ticket);
        if (p.code === 'store-refused')
          return refused('store-refused', p.storeCode ? { storeCode: p.storeCode } : {});
        if (p.code === 'unsupported-operation' || p.code === 'too-many-ops') return refused(p.code);
        if (p.code === 'malformed') return refused('malformed', { field: 'body' });
        // 'disposed', 'busy' or 'stale-revision': the writer does not follow the window.
        const code = p.code === 'disposed' || writer.state === 'disposed' ? 'disposed' : 'diverged';
        close();
        return refused(code);
      }
      const accepted = p.outcome === 'accepted';
      // The receipt revision is the base, or the base + 1 when accepted: so an equal revision also
      // proves the outcome.
      const receipt = window.receiptFor(ticket, accepted);
      if (
        !same(p.baseRevision, envelope.command.baseRevision) ||
        !same(p.revision, receipt.revision)
      ) {
        window.release(ticket);
        held = { windowTicket: ticket, writerTicket: p.ticket, receipt };
        close();
        return refused('diverged');
      }
      // The decoder refused every command whose largest record exceeds the limit, so this only
      // fails if that bound is wrong: fail safe and reopen.
      const record = encodeRecord(receipt, envelope, limits);
      if (!record.ok) {
        close();
        return refused('too-large', { field: 'body' });
      }
      held = { windowTicket: ticket, writerTicket: p.ticket, receipt };
      state = 'pending';
      c.prepared += 1;
      return Object.freeze({
        kind: 'prepared',
        receipt,
        record: record.bytes,
        change: Object.freeze({
          changed: copyCounts(p.changed),
          history: p.history,
          stepRefused: p.stepRefused ?? null,
          selection: copySelection(p.selection),
        }),
      });
    } finally {
      if (state === 'working') state = 'ready';
    }
  }

  function confirm(sequence: number): boolean {
    if (state !== 'pending' || held === null) return false;
    if (!positive(sequence) || sequence <= lastSequence) {
      c.confirmFaults += 1;
      return false;
    }
    const h = held;
    held = null;
    // The window records the receipt first: the record is durable, so a retry must find it even
    // if a subscriber closes the processor below.
    window.commit(h.windowTicket, h.receipt);
    lastSequence = sequence;
    // The writer releases the store change to its subscribers here, after the durable record.
    // A call back into the processor from a subscriber sees `working` and is refused or ignored.
    state = 'working';
    const done = writer.commit(h.writerTicket, { sequence });
    if (!done.ok || !same(done.revision, h.receipt.revision)) {
      c.confirmFaults += 1;
      close();
      return false;
    }
    c.confirmed += 1;
    if ((state as ProcessorState) === 'closed') return true;
    state = 'ready';
    return true;
  }

  function abandon(): void {
    if (state !== 'pending' || held === null) return;
    const h = held;
    held = null;
    c.abandoned += 1;
    window.release(h.windowTicket);
    const after = writer.abandon(h.writerTicket);
    if (after !== 'ready') {
      close();
      return;
    }
    state = 'ready';
  }

  async function replay(bytes: Uint8Array, expected: ReplayExpectation): Promise<boolean> {
    if (state !== 'ready') return false;
    const fault = (): boolean => {
      c.replayFaults += 1;
      close();
      return false;
    };
    if (typeof expected !== 'object' || expected === null) return fault();
    const { sequence, requestId, revision } = expected;
    if (!positive(sequence) || !positive(requestId) || !positive(revision)) return fault();
    if (sequence <= lastSequence) return fault();
    state = 'working';
    try {
      const decoded = await decodeRecord(bytes, digest, limits);
      if ((state as ProcessorState) === 'closed') return false;
      if (!decoded.ok) return fault();
      const { receipt, command } = decoded.record;
      if (receipt.requestId !== requestId || receipt.revision !== revision) return fault();
      // The record must follow the window before the writer applies it.
      if (receipt.requestId !== window.lastRequestId + 1) return fault();
      if (receipt.baseRevision !== window.revision || !aligned()) return fault();
      const applied = writer.replay(command, {
        revision: receipt.revision,
        outcome: receipt.outcome,
        sequence,
      });
      if (!applied.ok || !same(applied.revision, receipt.revision)) return fault();
      const added = window.replay(decoded.record);
      if (!added.ok || !same(window.revision, writer.revision)) return fault();
      lastSequence = sequence;
      c.replayed += 1;
      return true;
    } finally {
      if (state === 'working') state = 'ready';
    }
  }

  function snapshot(): Uint8Array | null {
    if (state !== 'ready' || !aligned()) return null;
    c.snapshots += 1;
    return encodeSnapshot(window.snapshot());
  }

  function status(): ProcessorStatus {
    const h = held;
    return Object.freeze({
      state,
      revision: window.revision,
      lastRequestId: window.lastRequestId,
      lastSequence,
      retainedSince: state === 'closed' ? null : writer.retainedSince(),
      pending:
        h === null
          ? null
          : Object.freeze({
              requestId: h.receipt.requestId,
              baseRevision: h.receipt.baseRevision,
              revision: h.receipt.revision,
              outcome: h.receipt.outcome,
            }),
    });
  }

  const processor: CommandProcessor = {
    get state() {
      return state;
    },
    get revision() {
      return window.revision;
    },
    get lastRequestId() {
      return window.lastRequestId;
    },
    get lastSequence() {
      return lastSequence;
    },
    prepare,
    confirm,
    abandon,
    replay,
    snapshot,
    status,
    counters: () =>
      Object.freeze({
        ...c,
        refused: Object.freeze({ ...refusedCounts }),
        window: window.counters(),
      }),
    close,
  };
  return Object.freeze(processor);
}
