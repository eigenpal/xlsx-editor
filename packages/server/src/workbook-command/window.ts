/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The ordered receipt window of one session generation.
 *
 * Request ids are consecutive: 1, 2, 3 ... Only a journaled command uses an id. A refused command
 * leaves its id free, so the client corrects it and sends it again with the same id. So the window
 * holds the receipts of exactly the ids from `watermark + 1` to `lastRequestId`, with no gap, in a
 * fixed ring of `receiptWindow` slots.
 *
 * `preflight` runs the checks in a fixed order (design 2.2: the receipt before the base revision):
 *
 * 1. the window is closed: `closed`;
 * 2. another generation: `stale-generation`;
 * 3. a command in flight: `busy`;
 * 4. an id with a receipt: the same digest is a `duplicate` with that receipt, another digest is
 *    `request-reused`; an id at or below the watermark is `request-expired`;
 * 5. an id past the next id: `request-gap`;
 * 6. another base revision: `stale-revision`;
 * 7. otherwise a ticket for the next id.
 *
 * The caller applies the command, asks `receiptFor`, journals the record, and then calls `commit`
 * after a durable answer, or `release` after a definite refusal. After an unknown answer it calls
 * `close` and rebuilds the window from the checkpoint snapshot and the journal (`restore`, `replay`).
 *
 * The window holds no workbook data, only numbers and digests. It is one object per session, never
 * a module global.
 */
import { DEFAULT_COMMAND_LIMITS, type CommandLimits } from './limits';
import { reachable, receiptConsistent } from './record';
import type {
  CommandEnvelope,
  CommandKind,
  CommandRecord,
  CommandRefusal,
  CommandRefusalCode,
  ContentDigest,
  EditReceipt,
  LogicalRevision,
  ReceiptSnapshot,
  ReplayFault,
  RequestId,
  SessionGeneration,
} from './types';
import { OPEN_REVISION } from '../workbook/protocol';

/** The permission to finish one command. Only the window that gave it accepts it. */
export interface CommandTicket {
  readonly requestId: RequestId;
  readonly kind: CommandKind;
  readonly baseRevision: LogicalRevision;
  readonly contentDigest: ContentDigest;
}

export type Preflight =
  | { readonly ok: true; readonly kind: 'new'; readonly ticket: CommandTicket }
  | { readonly ok: true; readonly kind: 'duplicate'; readonly receipt: EditReceipt }
  | CommandRefusal;

const WINDOW_CODES = [
  'closed',
  'stale-generation',
  'busy',
  'request-reused',
  'request-expired',
  'request-gap',
  'stale-revision',
] as const satisfies readonly CommandRefusalCode[];
type WindowCode = (typeof WINDOW_CODES)[number];

/** Plain integers per session. No identity, no value. */
export interface CommandCounters {
  readonly preflights: number;
  readonly refused: Readonly<Record<WindowCode, number>>;
  /** A retry that got its stored receipt (`receiptHits`). */
  readonly receiptHits: number;
  readonly receiptConflicts: number;
  readonly receiptExpired: number;
  readonly tickets: number;
  readonly committed: number;
  readonly noOps: number;
  readonly released: number;
  readonly replayed: number;
  /** Receipts that left the window. */
  readonly expired: number;
}

function zeroCodes(): Record<WindowCode, number> {
  const out = Object.create(null) as Record<WindowCode, number>;
  for (const code of WINDOW_CODES) out[code] = 0;
  return out;
}

function fault(code: ReplayFault['fault']): ReplayFault {
  return Object.freeze({ ok: false, fault: code });
}

export class ReceiptWindow {
  readonly #generation: SessionGeneration;
  readonly #limits: CommandLimits;
  readonly #ring: (EditReceipt | undefined)[];
  #revision: LogicalRevision;
  #last = 0;
  #held = 0;
  #ticket: CommandTicket | null = null;
  #pending: EditReceipt | null = null;
  #closed = false;
  readonly #refused = zeroCodes();
  #counts = {
    preflights: 0,
    receiptHits: 0,
    receiptConflicts: 0,
    receiptExpired: 0,
    tickets: 0,
    committed: 0,
    noOps: 0,
    released: 0,
    replayed: 0,
    expired: 0,
  };

  private constructor(generation: SessionGeneration, limits: CommandLimits) {
    this.#generation = generation;
    this.#limits = limits;
    this.#ring = new Array<EditReceipt | undefined>(limits.receiptWindow).fill(undefined);
    this.#revision = OPEN_REVISION as LogicalRevision;
  }

  /** The window of a new open: logical revision 1, no request yet. */
  static open(
    generation: SessionGeneration,
    limits: CommandLimits = DEFAULT_COMMAND_LIMITS
  ): ReceiptWindow {
    return new ReceiptWindow(generation, limits);
  }

  /**
   * The window of a checkpoint snapshot (from `decodeSnapshot`). Replay the journal records after
   * the checkpoint with `replay`. A snapshot with more receipts than the window holds is a fault.
   */
  static restore(
    generation: SessionGeneration,
    snapshot: ReceiptSnapshot,
    limits: CommandLimits = DEFAULT_COMMAND_LIMITS
  ): { readonly ok: true; readonly window: ReceiptWindow } | ReplayFault {
    if (snapshot.receipts.length > limits.receiptWindow) return fault('too-large');
    if (!reachable(snapshot.revision, snapshot.lastRequestId, snapshot.receipts))
      return fault('sequence');
    const window = new ReceiptWindow(generation, limits);
    window.#last = snapshot.lastRequestId - snapshot.receipts.length;
    window.#revision = (
      snapshot.receipts.length > 0 ? snapshot.receipts[0]!.baseRevision : snapshot.revision
    ) as LogicalRevision;
    for (const receipt of snapshot.receipts) {
      const added = window.#append(receipt);
      if (added !== null) return added;
    }
    if (window.#revision !== snapshot.revision) return fault('sequence');
    return { ok: true, window };
  }

  /** The current logical revision. */
  get revision(): LogicalRevision {
    return this.#revision;
  }

  /** The highest request id with a receipt, or 0. */
  get lastRequestId(): number {
    return this.#last;
  }

  /** The highest expired request id: ids at or below it are `request-expired`. */
  get watermark(): number {
    return this.#last - this.#held;
  }

  get closed(): boolean {
    return this.#closed;
  }

  #refuse(code: WindowCode): CommandRefusal {
    this.#refused[code] += 1;
    return Object.freeze({ ok: false, code, revision: this.#revision });
  }

  /** Checks one decoded command and its digest against the window. Changes nothing but counters. */
  preflight(envelope: CommandEnvelope, digest: ContentDigest): Preflight {
    this.#counts.preflights += 1;
    if (this.#closed) return this.#refuse('closed');
    if (envelope.generation !== this.#generation) return this.#refuse('stale-generation');
    if (this.#ticket !== null) return this.#refuse('busy');
    const id = envelope.requestId;
    if (id <= this.#last) {
      if (id <= this.watermark) {
        this.#counts.receiptExpired += 1;
        return this.#refuse('request-expired');
      }
      const receipt = this.#ring[id % this.#ring.length]!;
      if (receipt.contentDigest !== digest) {
        this.#counts.receiptConflicts += 1;
        return this.#refuse('request-reused');
      }
      this.#counts.receiptHits += 1;
      return { ok: true, kind: 'duplicate', receipt };
    }
    if (id !== this.#last + 1) return this.#refuse('request-gap');
    if (envelope.command.baseRevision !== this.#revision) return this.#refuse('stale-revision');
    const ticket: CommandTicket = Object.freeze({
      requestId: id,
      kind: envelope.command.kind,
      baseRevision: envelope.command.baseRevision,
      contentDigest: digest,
    });
    this.#ticket = ticket;
    this.#pending = null;
    this.#counts.tickets += 1;
    return { ok: true, kind: 'new', ticket };
  }

  #own(ticket: CommandTicket): void {
    // `close` drops the ticket, so a closed window owns none.
    if (ticket !== this.#ticket) throw new RangeError('not the ticket in flight');
  }

  /**
   * The receipt of the ticket in flight: `accepted` with the next revision when the command changed
   * the workbook, `no-op` with the same revision otherwise. A no-op is journaled too, so a retry
   * after a later edit still finds its receipt.
   */
  receiptFor(ticket: CommandTicket, changed: boolean): EditReceipt {
    this.#own(ticket);
    const receipt: EditReceipt = Object.freeze({
      requestId: ticket.requestId,
      kind: ticket.kind,
      baseRevision: ticket.baseRevision,
      revision: (changed ? ticket.baseRevision + 1 : ticket.baseRevision) as LogicalRevision,
      outcome: changed ? 'accepted' : 'no-op',
      contentDigest: ticket.contentDigest,
    });
    this.#pending = receipt;
    return receipt;
  }

  /** Records the receipt after the journal made its record durable. */
  commit(ticket: CommandTicket, receipt: EditReceipt): void {
    this.#own(ticket);
    if (receipt !== this.#pending) throw new RangeError('not the receipt of this ticket');
    const added = this.#append(receipt);
    if (added !== null) throw new RangeError('the receipt does not follow the window');
    this.#ticket = null;
    this.#pending = null;
    this.#counts.committed += 1;
  }

  /** Ends the ticket after a definite refusal. The request id stays free. */
  release(ticket: CommandTicket): void {
    this.#own(ticket);
    this.#ticket = null;
    this.#pending = null;
    this.#counts.released += 1;
  }

  /**
   * Closes the window after an unknown journal outcome. Every later call refuses or faults. The
   * session rebuilds a new window from durable state.
   */
  close(): void {
    this.#closed = true;
    this.#ticket = null;
    this.#pending = null;
  }

  /** Appends one durable record from the journal, in order. */
  replay(record: CommandRecord): { readonly ok: true } | ReplayFault {
    if (this.#closed) return fault('closed');
    if (this.#ticket !== null) return fault('sequence');
    const added = this.#append(record.receipt);
    if (added !== null) return added;
    this.#counts.replayed += 1;
    return { ok: true };
  }

  #append(receipt: EditReceipt): ReplayFault | null {
    if (!receiptConsistent(receipt)) return fault('inconsistent');
    if (receipt.requestId !== this.#last + 1 || receipt.baseRevision !== this.#revision)
      return fault('sequence');
    if (receipt.outcome === 'no-op') this.#counts.noOps += 1;
    this.#ring[receipt.requestId % this.#ring.length] = receipt;
    this.#last = receipt.requestId;
    this.#revision = receipt.revision;
    if (this.#held < this.#ring.length) this.#held += 1;
    else this.#counts.expired += 1;
    return null;
  }

  /** The window for a checkpoint: the revision, the last id and the held receipts, oldest first. */
  snapshot(): ReceiptSnapshot {
    const receipts: EditReceipt[] = [];
    for (let id = this.watermark + 1; id <= this.#last; id += 1)
      receipts.push(this.#ring[id % this.#ring.length]!);
    return Object.freeze({
      revision: this.#revision,
      lastRequestId: this.#last,
      receipts: Object.freeze(receipts),
    });
  }

  counters(): CommandCounters {
    return Object.freeze({
      ...this.#counts,
      refused: Object.freeze({ ...this.#refused }),
    });
  }
}
