/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The operation runner of one resident worker (design section 6). A worker runs one operation
 * at a time, so writer sequencing stays deterministic. Waiting starts form a bounded queue with
 * edits first, then jobs, each in arrival order. One operation joins three parts: the executor
 * scope (CPU, elapsed time, cancellation acknowledgement and kill), the transport exchange
 * (metadata, upload and reply pages) and the reply metadata. It ends once, after both the scope
 * and the exchange settled, so a late page can never reach a later operation.
 *
 * A client reply is held in memory (bounded by its reply limit) and returned with the result,
 * only for a completed or refused operation. The owner releases it after the admission decision.
 * A maintenance reply streams to its trusted consumer.
 *
 * The runner keeps no workbook data. It holds the caller's body source, the held reply and the
 * reply consumer only while the operation runs.
 */
import type { TransportClock } from '../transport/clock';
import type { TransportConnection } from '../transport/connection-parts';
import type { IncomingBody } from '../transport/incoming';
import type { OutgoingBody } from '../transport/outgoing';
import type { ExchangeOutcome } from '../transport/types';
import type { CommandKind, OperationEnd } from './codes';
import {
  LOSS_STATUSES,
  type OperationRecord,
  type OperationRefusal,
  type OperationScope,
  type ResidentWorkerPort,
} from './executor-port';
import { COMMAND_CHANNEL, type ReplyMetadata, decodeReply, encodeRequest } from './metadata';
import { holdReply, replayBody } from './replay-body';

export interface OperationRequest {
  readonly command: CommandKind;
  /** The admission job ordinal, or 0 for a maintenance operation. */
  readonly job: number;
  readonly attempt: number;
  readonly revision: number;
  readonly replyMaxBytes: number;
  readonly body?: OutgoingBody;
  readonly cpuRemainingMicros: number;
  readonly elapsedRemainingMs: number;
  /**
   * The admission deadline on the supervisor clock. The job elapsed budget includes its queue
   * time, so the executor gets only the time left at the begin.
   */
  readonly deadlineMs?: number;
  readonly lane: 'edit' | 'job';
  /**
   * Receives a maintenance reply, streamed. It must drain or discard the body. A client reply is
   * never given here: it is returned held in the result.
   */
  readonly onReply: (reply: ReplyMetadata, body: IncomingBody) => void | Promise<void>;
  /**
   * Called immediately before the operation begins, also after a wait in this runner. False ends
   * it `not-started` with no begin refusal. It must not throw (see `executionGate`).
   */
  readonly gate?: () => boolean;
}

export interface OperationResult {
  /** The executor operation ordinal, or 0 when the operation never began. */
  readonly op: number;
  readonly end: OperationEnd;
  readonly record: OperationRecord | null;
  readonly reply: ReplyMetadata | null;
  readonly replyBytes: number;
  readonly beginRefusal: OperationRefusal | null;
  /** Supervisor clock time between the enqueue and the executor begin. */
  readonly waitMs: number;
  /**
   * The held reply of a completed or refused client operation, or null. The owner gives it to
   * the consumer only when admission ends the job as `completed` or `refused`.
   */
  readonly held: HeldReply | null;
}

/** A client reply held in memory, bounded by the request's reply limit. */
export interface HeldReply {
  readonly reply: ReplyMetadata;
  readonly body: IncomingBody;
  readonly bytes: number;
  /** The held pages, for a check before release. Never changed after the hold. */
  readonly pages: readonly Uint8Array[];
}

export interface OperationTicket {
  readonly request: OperationRequest;
  /** Cancels a waiting operation at once, or asks a running one to stop. */
  cancel(): void;
  readonly done: Promise<OperationResult>;
}

interface Ticket extends OperationTicket {
  cancelled: boolean;
  scope: OperationScope | null;
  stopExchange: (() => void) | null;
  readonly queuedAtMs: number;
  resolve(result: OperationResult): void;
}

export interface RunnerDeps {
  readonly measureWorkbookOpen?: boolean;
  readonly handle: ResidentWorkerPort;
  readonly connection: TransportConnection;
  readonly clock: TransportClock;
  readonly nextOp: () => number;
  readonly maxWaiting: number;
  readonly onBegan: (ticket: OperationTicket, op: number, waitMs: number) => void;
}

function notStarted(beginRefusal: OperationRefusal | null, waitMs: number): OperationResult {
  return {
    op: 0,
    end: 'not-started',
    record: null,
    reply: null,
    replyBytes: 0,
    beginRefusal,
    waitMs,
    held: null,
  };
}

/** Joins the executor record, the exchange outcome and the reply into one end. */
export function classify(
  record: OperationRecord,
  exchange: ExchangeOutcome | null,
  reply: ReplyMetadata | null
): OperationEnd {
  // The executor killed the group for a budget, or stopped the worker for its own reason.
  if (record.status === 'budget-exceeded' || record.status === 'interrupted') return 'killed';
  // The group ended by itself. The worker outcome carries the attribution.
  if (record.status === 'memory-limit' || record.status === 'worker-lost') return 'worker-lost';
  if (record.status === 'cancelled' || exchange?.result === 'cancelled') return 'cancelled';
  if (exchange?.result !== 'completed' || reply === null) return 'failed';
  if (reply.status === 'refused' && record.status === 'completed') return 'refused';
  if (reply.status === 'ok' && record.status === 'completed') return 'completed';
  return 'failed';
}

export class OperationRunner {
  readonly #deps: RunnerDeps;
  readonly #waiting: Ticket[] = [];
  #active: Ticket | null = null;
  #failed = false;

  constructor(deps: RunnerDeps) {
    this.#deps = deps;
  }

  /** The request of the running operation, if any. */
  get active(): OperationRequest | null {
    return this.#active?.request ?? null;
  }

  get waiting(): number {
    return this.#waiting.length;
  }

  /** Queues an operation. Returns `undefined` when the queue is full or the worker is gone. */
  enqueue(request: OperationRequest): OperationTicket | undefined {
    if (this.#failed || this.#waiting.length >= this.#deps.maxWaiting) return undefined;
    let resolve!: (result: OperationResult) => void;
    const done = new Promise<OperationResult>((r) => {
      resolve = r;
    });
    const ticket: Ticket = {
      request,
      done,
      cancelled: false,
      scope: null,
      stopExchange: null,
      queuedAtMs: this.#deps.clock.now(),
      resolve,
      cancel: () => this.#cancel(ticket),
    };
    // Edits go before waiting jobs. Order within a lane is arrival order.
    const at =
      request.lane === 'edit' ? this.#waiting.findIndex((t) => t.request.lane === 'job') : -1;
    if (at < 0) this.#waiting.push(ticket);
    else this.#waiting.splice(at, 0, ticket);
    this.#pump();
    return ticket;
  }

  /** The worker is gone: every waiting operation ends as `not-started`. */
  fail(): void {
    this.#failed = true;
    for (const ticket of this.#waiting.splice(0)) {
      ticket.resolve(notStarted(null, this.#deps.clock.now() - ticket.queuedAtMs));
    }
  }

  #cancel(ticket: Ticket): void {
    if (ticket.cancelled) return;
    ticket.cancelled = true;
    const index = this.#waiting.indexOf(ticket);
    if (index >= 0) {
      this.#waiting.splice(index, 1);
      ticket.resolve(notStarted(null, this.#deps.clock.now() - ticket.queuedAtMs));
      return;
    }
    ticket.scope?.cancel();
    ticket.stopExchange?.();
  }

  #pump(): void {
    if (this.#active !== null || this.#failed) return;
    const next = this.#waiting.shift();
    if (next === undefined) return;
    this.#active = next;
    void this.#run(next).then(
      (result) => this.#finish(next, result),
      () => this.#finish(next, notStarted(null, 0))
    );
  }

  #finish(ticket: Ticket, result: OperationResult): void {
    this.#active = null;
    ticket.resolve(result);
    // The owner handles the end first: an edit that its dispatch starts goes before a waiting job.
    void Promise.resolve().then(() => this.#pump());
  }

  /**
   * Keeps a held client reply for the owner, only for a completed or refused operation. The
   * runner never gives it to a consumer: the owner releases it after the admission decision.
   */
  #keep(
    request: OperationRequest,
    end: OperationEnd,
    reply: ReplyMetadata | null,
    held: { readonly body: IncomingBody; readonly pages: readonly Uint8Array[] } | null
  ): HeldReply | null {
    if (request.job === 0 || reply === null || held === null) return null;
    if (end !== 'completed' && end !== 'refused') return null;
    const body = replayBody(held.body.channel, held.body.metadata, held.pages);
    return { reply, body, bytes: body.declaredMaxBytes, pages: held.pages };
  }

  async #run(ticket: Ticket): Promise<OperationResult> {
    const deps = this.#deps;
    const request = ticket.request;
    // The gate may cancel this ticket itself: a cancelled ticket never begins either.
    if (request.gate !== undefined && (!request.gate() || ticket.cancelled))
      return notStarted(null, deps.clock.now() - ticket.queuedAtMs);
    // The clock is read after the gate, which is caller code and can take time. An operation
    // with no time left never begins; admission then charges its elapsed budget.
    const now = deps.clock.now();
    const waitMs = now - ticket.queuedAtMs;
    const left =
      request.deadlineMs === undefined ? Number.POSITIVE_INFINITY : request.deadlineMs - now;
    // The begin message counts whole milliseconds: less than one left (also a fraction) never begins.
    const elapsedRemainingMs = Math.max(0, Math.floor(Math.min(request.elapsedRemainingMs, left)));
    if (elapsedRemainingMs <= 0) return notStarted(null, waitMs);
    const op = deps.nextOp();
    const begun = await deps.handle.begin({
      job: op,
      ...(request.command === 'open' && deps.measureWorkbookOpen
        ? { boundaryDiagnostics: true }
        : {}),
      attempt: request.attempt,
      cpuRemainingMicros: request.cpuRemainingMicros,
      elapsedRemainingMs,
    });
    if (!begun.ok) return { ...notStarted(begun.reason, waitMs), op };
    const scope = begun.value;
    ticket.scope = scope;
    deps.onBegan(ticket, op, waitMs);
    if (ticket.cancelled) scope.cancel();
    const metadata = encodeRequest({
      command: request.command,
      op,
      attempt: request.attempt,
      revision: request.revision,
      replyMaxBytes: request.replyMaxBytes,
    });
    const opened =
      metadata === undefined
        ? undefined
        : deps.connection.request({
            channel: COMMAND_CHANNEL[request.command],
            metadata,
            ...(request.body === undefined ? {} : { body: request.body }),
            ordinal: op,
          });
    if (opened === undefined || !opened.ok) {
      scope.cancel();
      const record = await scope.settled;
      return {
        op,
        end: classify(record, null, null),
        record,
        reply: null,
        replyBytes: 0,
        beginRefusal: null,
        waitMs,
        held: null,
      };
    }
    const exchange = opened.value;
    ticket.stopExchange = () => exchange.cancel();
    if (ticket.cancelled) exchange.cancel();
    let reply: ReplyMetadata | null = null;
    let consumed: Promise<void> = Promise.resolve();
    let held: { readonly body: IncomingBody; readonly pages: readonly Uint8Array[] } | null = null;
    let overflow = false;
    const replied = exchange.reply.then(async (result) => {
      if (!result.ok) return;
      const body = result.value;
      const meta = decodeReply(body.metadata);
      if (meta === undefined) {
        body.discard();
        return;
      }
      reply = meta;
      if (request.job > 0 && request.command !== 'save') {
        // A client reply is held until the executor decided the operation.
        const pages = await holdReply(body, request.replyMaxBytes);
        if (pages === null) overflow = true;
        else held = { body, pages };
        return;
      }
      // Checkpoint and save replies go to unpublished storage one page at a time.
      if (ticket.cancelled) {
        body.discard();
        return;
      }
      consumed = (async () => {
        try {
          await request.onReply(meta, body);
        } catch {
          body.discard();
        }
      })();
    });
    // A killed or lost worker ends its exchange: the link closes with the group.
    const record = await scope.settled;
    if (LOSS_STATUSES.has(record.status)) exchange.cancel();
    const outcome = await exchange.settled;
    await replied;
    // The next operation starts after a maintenance consumer returned.
    if (request.job === 0 || request.command === 'save') await consumed;
    let end = classify(record, outcome, reply);
    const decided = end === 'completed' || end === 'refused';
    // A reply that broke its bound is a failed operation. A cancel that the runner sent wins
    // over a result that arrived in the same turn: the consumer sees one decision only.
    if (decided && request.job > 0 && overflow) end = 'failed';
    else if (decided && ticket.cancelled) end = 'cancelled';
    const kept = this.#keep(request, end, reply, held);
    return {
      op,
      end,
      record,
      reply,
      replyBytes: outcome.replyBytes,
      beginRefusal: null,
      waitMs,
      held: kept,
    };
  }
}
