/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The worker handlers of one writer session (server task 2.3): `open`, `view`, `write` and
 * `confirm`. They run inside the isolated worker, behind the capsule, and they calculate nothing.
 * The command processor, the open stream decoder and the write codecs come in as typed ports, so
 * this module holds the session rules only. `handlers.ts` binds the production modules.
 *
 * State of one worker, in this closure only, never in a module global:
 * - `session`: the processor, which owns the writer, or null. Built only by an `open` whose
 *   stream ended with a verified `end` frame at `context.revision`. A failed open publishes
 *   nothing and closes what it built.
 * - `committed`: the readable workbook of the last committed revision, or null. Views read only
 *   this, so no client observes a prepared command before its confirm.
 * - `held`: the receipt numbers of the one prepared command, or null. Set by a `prepared` write,
 *   cleared by its confirm.
 *
 * Ownership: each open and each teardown starts a new epoch. An open publishes its session only
 * while it still owns the current epoch, so a delayed open never replaces a newer open or revives
 * a closed worker. A view, a write and a confirm bind to the session that is current when they
 * start: if it was replaced or closed during their body read, they refuse and drop nothing.
 *
 * Disposal: an open first drops the earlier session. A fault after a command was prepared (an
 * abort, a reply that cannot be encoded or sent), any refused or failed confirm, and a processor
 * that closed itself drop the session: the processor abandons the held command and disposes the
 * writer. The parent then disposes the worker and recovers the durable state from the journal on
 * the next call. `close` drops the session at worker teardown.
 *
 * Counters are numbers only. They never hold a value, an address, a name or an identifier.
 */
import type { HandlerReply, WorkbookHandlerContext } from '../supervisor/capsule';
import { type IncomingBody, collectBody } from '../transport/incoming';
import {
  type ReadableWorkbook,
  type ViewCounters,
  type WorkbookHandlerLimits,
  serveView,
  validHandlerLimits,
  workbookReply,
} from '../workbook/handlers';
import { validReceiptWindow } from '../workbook-wire/open';
import { type OpenReply, OPEN_SUMMARY_BYTES, encodeOpenSummary } from '../workbook/protocol';
import { readableRevision } from './reader';
import type { WorkbookWriter, WriterOpen } from './writer';

/** The bytes of a supervisor generation: 16, shown to the processor as 32 lowercase hex digits. */
export const GENERATION_BYTES = 16;

/** The prepare outcome fields that the handlers read. The processor gives more. */
export type OutcomeShape =
  | {
      readonly kind: 'prepared';
      readonly receipt: {
        readonly requestId: number;
        readonly baseRevision: number;
        readonly revision: number;
      };
    }
  | { readonly kind: 'duplicate' }
  | { readonly kind: 'refused' };

/** The command processor members that the handlers call (`workbook-command/worker.ts`). */
export interface HandlerProcessor<O extends OutcomeShape> {
  readonly state: 'ready' | 'working' | 'pending' | 'closed';
  /** The committed logical revision. */
  readonly revision: number;
  /** The highest confirmed or replayed journal sequence, 0 at start. */
  readonly lastSequence: number;
  prepare(bytes: Uint8Array): Promise<O>;
  confirm(sequence: number): boolean;
  abandon(): void;
  replay(
    record: Uint8Array,
    expected: { readonly sequence: number; readonly requestId: number; readonly revision: number }
  ): Promise<boolean>;
  close(): void;
}

/** The head of an open stream, as the decoder gives it after the body digest matched. */
export interface OpenHeadShape {
  readonly generation: Uint8Array;
  readonly checkpointRevision: number;
  readonly checkpointEndSequence: number;
  /** The receipts that the durable journal keeps. A head without one is refused. */
  readonly receiptWindow?: number;
}

/** The replay callbacks of the open stream decoder (`workbook-wire/open.ts`). */
export interface OpenSinkShape {
  base(head: OpenHeadShape, pkg: Uint8Array, snapshot: Uint8Array | null): Promise<boolean>;
  command(cmd: {
    readonly sequence: number;
    readonly revision: number;
    readonly requestId: number;
    readonly payload: Uint8Array;
  }): Promise<boolean>;
}

export type OpenResultShape =
  | {
      readonly ok: true;
      readonly commands: number;
      readonly lastSequence: number;
      readonly finalRevision: number;
    }
  | { readonly ok: false; readonly reason: string };

export interface OpenDecoderShape {
  push(bytes: Uint8Array): Promise<OpenResultShape | null>;
  finish(): Promise<OpenResultShape>;
}

export interface OpenLimitsShape {
  readonly maxStreamBytes: number;
  readonly maxBodyBytes: number;
  readonly maxChunkBytes: number;
  readonly maxRecordBytes: number;
  readonly expectedRevision?: number;
}

/** The confirm reply (`workbook-wire/write.ts`). */
export type ConfirmReplyShape =
  | {
      readonly kind: 'confirmed';
      readonly requestId: number;
      readonly sequence: number;
      readonly oldestSequence: number | null;
      readonly summary: OpenReply;
    }
  | {
      readonly kind: 'refused';
      readonly code: 'not-pending' | 'request-mismatch' | 'sequence' | 'revision' | 'disposed';
      readonly revision: number;
    };

/** The modules that the handlers call. Production binds them in `handlers.ts`. */
export interface WriterHandlerPorts<O extends OutcomeShape> {
  openWriter(bytes: Uint8Array, revision: number): WriterOpen;
  /** Takes ownership of `writer`: closing the processor disposes it. Null: refused. */
  processor(
    writer: WorkbookWriter,
    generation: string,
    options: { readonly snapshot?: Uint8Array; readonly receiptWindow: number }
  ): HandlerProcessor<O> | null;
  openDecoder(limits: OpenLimitsShape, sink: OpenSinkShape, signal?: AbortSignal): OpenDecoderShape;
  /** Null: a field breaks the contract or the reply passes its bound. */
  encodeWriteReply(outcome: O): Uint8Array | null;
  decodeConfirmBody(
    bytes: Uint8Array
  ): { readonly requestId: number; readonly sequence: number } | null;
  encodeConfirmReply(reply: ConfirmReplyShape): Uint8Array | null;
  /** The largest raw command. */
  readonly writeInputMaxBytes: number;
  /** The largest write reply. A write needs this much reply room before it prepares. */
  readonly writeReplyMaxBytes: number;
  /** The largest journal record, and so the largest replayed command payload. */
  readonly recordMaxBytes: number;
  readonly confirmBodyBytes: number;
  readonly confirmReplyBytes: number;
}

/**
 * `maxInputBytes` bounds the whole open stream, frame headers included, so it must fit the job
 * channel body. `maxPageBytes` bounds one view page.
 */
export interface WriterHandlerLimits extends WorkbookHandlerLimits {
  /** The largest base frame body of the open stream: the journal chunk. Default 1 MiB. */
  readonly maxChunkBytes?: number;
}

export interface WriterHandlerCounters extends ViewCounters {
  readonly opens: number;
  readonly openRefusals: number;
  readonly replayed: number;
  readonly writes: number;
  readonly prepared: number;
  readonly duplicates: number;
  readonly refused: number;
  readonly writeFaults: number;
  readonly confirms: number;
  readonly confirmRefusals: number;
  /** Sessions dropped after a fault. Teardown and a replacing open do not count. */
  readonly disposals: number;
}

type HandlerContext = WorkbookHandlerContext;

export interface WriterHandlers {
  open(context: HandlerContext): Promise<HandlerReply>;
  view(context: HandlerContext): Promise<HandlerReply>;
  write(context: HandlerContext): Promise<HandlerReply>;
  confirm(context: HandlerContext): Promise<HandlerReply>;
  counters(): WriterHandlerCounters;
  /** Worker teardown: abandons a held command and disposes the writer. */
  close(): void;
}

const INVALID: HandlerReply = Object.freeze({ ok: false, reason: 'invalid' });
const TOO_LARGE: HandlerReply = Object.freeze({ ok: false, reason: 'too-large' });
const ok = (bytes: Uint8Array): HandlerReply => ({ ok: true, bytes });
const DEFAULT_CHUNK_BYTES = 1024 * 1024;
const HEX = '0123456789abcdef';
const isPositive = (v: unknown, min = 1): v is number =>
  typeof v === 'number' && Number.isSafeInteger(v) && v >= min;

/** The generation as the processor takes it, or null when it is not 16 bytes. */
export function generationText(bytes: Uint8Array): string | null {
  if (!(bytes instanceof Uint8Array) || bytes.length !== GENERATION_BYTES) return null;
  let out = '';
  for (const b of bytes) out += (HEX[b >> 4] as string) + (HEX[b & 15] as string);
  return out;
}

function cancelled(): never {
  throw new Error('cancelled');
}

/** One committed revision that views read: never a prepared state. */
interface Committed {
  readonly workbook: ReadableWorkbook;
  readonly stale: boolean;
  readonly summary: OpenReply;
  readonly bytes: Uint8Array;
}

/** The readable workbook and the open summary of the committed revision of `writer`. */
function committedOf(writer: WorkbookWriter, revision: number): Committed | null {
  const view = writer.view();
  if (view === null || view.revision !== revision) return null;
  const workbook = readableRevision(view);
  // The open reply carries real facts and zero evaluations: `encodeOpenSummary` refuses others.
  const summary = workbookReply(workbook, revision);
  const bytes = encodeOpenSummary(summary);
  if (bytes === undefined) return null;
  // `x:calcPr/@fullCalcOnLoad` (`CT_CalcPr`, ECMA-376 Part 1, 18.2.2): every formula is stale.
  return { workbook, stale: summary.workbookStale, summary, bytes };
}

interface Session<O extends OutcomeShape> {
  readonly processor: HandlerProcessor<O>;
  readonly writer: WorkbookWriter;
  /**
   * The end sequence of the checkpoint that the session opened from. The processor counts only
   * the commands after it, so with none its `lastSequence` is 0: a confirm must pass both.
   */
  readonly floor: number;
}

/** Builds the writer handlers of one worker over the given ports. */
export function createWriterHandlers<O extends OutcomeShape>(
  limits: WriterHandlerLimits,
  ports: WriterHandlerPorts<O>
): WriterHandlers {
  const chunk = limits?.maxChunkBytes ?? DEFAULT_CHUNK_BYTES;
  if (
    !validHandlerLimits(limits) ||
    !isPositive(chunk) ||
    ports === null ||
    typeof ports !== 'object' ||
    ![
      ports.writeInputMaxBytes,
      ports.writeReplyMaxBytes,
      ports.recordMaxBytes,
      ports.confirmBodyBytes,
      ports.confirmReplyBytes,
    ].every((n) => isPositive(n))
  )
    throw new TypeError('writer handlers');
  const maxInput = limits.maxInputBytes;
  const maxPage = limits.maxPageBytes;
  let session: Session<O> | null = null;
  /** Counts the opens and the teardowns: the open that started the current epoch owns it. */
  let epoch = 0;
  let committed: Committed | null = null;
  let held: { readonly requestId: number; readonly revision: number } | null = null;
  const c = {
    opens: 0,
    openRefusals: 0,
    replayed: 0,
    writes: 0,
    prepared: 0,
    duplicates: 0,
    refused: 0,
    writeFaults: 0,
    confirms: 0,
    confirmRefusals: 0,
    disposals: 0,
    views: 0,
    viewRefusals: 0,
    emptyPages: 0,
    pagesCut: 0,
    cellsSent: 0,
    pageBytes: 0,
  };

  /** Drops the session: abandons a held command, closes the processor, disposes the writer. */
  function drop(fault: boolean): void {
    const s = session;
    session = null;
    committed = null;
    held = null;
    if (s === null) return;
    if (fault) c.disposals++;
    // `close` abandons a pending command and disposes the writer. It must not throw; if it
    // does, the writer is disposed directly so no state outlives the session.
    try {
      s.processor.close();
    } catch {
      s.writer.dispose();
    }
  }

  async function open(context: HandlerContext): Promise<HandlerReply> {
    c.opens++;
    // Any open, also one refused early, leaves no session: a later call refuses rather than
    // use an older one.
    drop(false);
    const mine = ++epoch;
    const owns = () => epoch === mine;
    if (context.limitBytes < OPEN_SUMMARY_BYTES) return TOO_LARGE;
    // What the stream builds. Published only after a verified end; closed on any other exit.
    let building: Session<O> | null = null;
    let published = false;
    const sink: OpenSinkShape = {
      async base(head, pkg, snapshot) {
        // An obsolete open stops building at once.
        if (building !== null || !owns()) return false;
        if (!isPositive(head.checkpointEndSequence, 0)) return false;
        // The worker keeps the receipt window of the journal, so an expired request id is
        // expired here too, for a changed retry as for an exact one.
        const receiptWindow = head.receiptWindow;
        if (!validReceiptWindow(receiptWindow)) return false;
        const generation = generationText(head.generation);
        if (generation === null) return false;
        const opened = ports.openWriter(pkg, head.checkpointRevision);
        if (!opened.ok) return false;
        const writer = opened.writer;
        // The work counts of the reply are those of this package read.
        if (writer.view()?.work.compressedBytes !== pkg.byteLength) {
          writer.dispose();
          return false;
        }
        let processor: HandlerProcessor<O> | null = null;
        try {
          processor = ports.processor(
            writer,
            generation,
            snapshot === null ? { receiptWindow } : { snapshot, receiptWindow }
          );
        } finally {
          if (processor === null) writer.dispose();
        }
        if (processor === null) return false;
        building = { processor, writer, floor: head.checkpointEndSequence };
        return processor.revision === head.checkpointRevision && processor.state === 'ready';
      },
      async command(cmd) {
        if (building === null || !owns()) return false;
        const replayed = await building.processor.replay(cmd.payload, {
          sequence: cmd.sequence,
          requestId: cmd.requestId,
          revision: cmd.revision,
        });
        if (replayed) c.replayed++;
        return replayed;
      },
    };
    try {
      const result = await readStream(context, sink);
      if (result === 'too-large') {
        c.openRefusals++;
        return TOO_LARGE;
      }
      const s = building as Session<O> | null;
      if (
        !owns() ||
        !result.ok ||
        s === null ||
        result.finalRevision !== context.revision ||
        s.processor.state !== 'ready' ||
        s.processor.revision !== context.revision ||
        (result.commands > 0 && s.processor.lastSequence !== result.lastSequence)
      ) {
        c.openRefusals++;
        return INVALID;
      }
      const view = committedOf(s.writer, context.revision);
      if (view === null) {
        c.openRefusals++;
        return INVALID;
      }
      session = s;
      committed = view;
      published = true;
      return ok(view.bytes);
    } finally {
      // A refused, failed or cancelled open never publishes a partially loaded writer.
      if (!published && building !== null) {
        const b = building as Session<O>;
        try {
          b.processor.close();
        } catch {
          b.writer.dispose();
        }
      }
    }
  }

  /** Feeds the body to the decoder page by page. Never holds more than the decoder holds. */
  async function readStream(
    context: HandlerContext,
    sink: OpenSinkShape
  ): Promise<OpenResultShape | 'too-large'> {
    const decoder = ports.openDecoder(
      {
        maxStreamBytes: maxInput,
        maxBodyBytes: maxInput,
        maxChunkBytes: chunk,
        maxRecordBytes: ports.recordMaxBytes,
        expectedRevision: context.revision,
      },
      sink,
      context.signal
    );
    const body: IncomingBody = context.body;
    const bound = Math.min(maxInput, body.declaredMaxBytes);
    let total = 0;
    let result: OpenResultShape | null = null;
    for (;;) {
      const read = await body.next();
      if (context.signal.aborted) {
        if (read.kind === 'page') read.page.release();
        body.discard();
        cancelled();
      }
      if (read.kind === 'aborted') cancelled();
      if (read.kind === 'end') break;
      const page = read.page;
      // Bytes after a final result (a refusal, or bytes after `end`) end the stream as refused.
      if (result !== null || page.length > bound - total) {
        page.release();
        body.discard();
        return result === null ? 'too-large' : { ok: false, reason: 'malformed' };
      }
      total += page.length;
      try {
        result = await decoder.push(page.bytes);
      } finally {
        page.release();
      }
      if (context.signal.aborted) {
        body.discard();
        cancelled();
      }
      if (result !== null && !result.ok) {
        body.discard();
        return result;
      }
    }
    return result ?? (await decoder.finish());
  }

  function view(context: HandlerContext): Promise<HandlerReply> {
    // The view belongs to the session that is current when it starts, as a write and a confirm
    // do. A teardown or a replacing open during its body read leaves it no workbook, also when
    // the new session has the same revision.
    const s = session;
    return serveView(
      context,
      () =>
        s === null || session !== s || committed === null
          ? null
          : { workbook: committed.workbook, stale: committed.stale },
      maxPage,
      c
    );
  }

  async function write(context: HandlerContext): Promise<HandlerReply> {
    c.writes++;
    // Room for the largest reply first: a prepared command must always reach the parent.
    if (context.limitBytes < ports.writeReplyMaxBytes) return TOO_LARGE;
    // The write belongs to the session that is current now, not to one that replaces it later.
    const s = session;
    const read = await collectBody(context.body, ports.writeInputMaxBytes);
    if (context.signal.aborted) cancelled();
    if (!read.ok) return read.reason === 'body-too-large' ? TOO_LARGE : cancelled();
    if (read.bytes.length === 0) return INVALID;
    if (s === null) return INVALID;
    // A replacing open or teardown during the body read closed this processor: it refuses.
    const outcome = await s.processor.prepare(read.bytes);
    if (session !== s) {
      // A replacing open or teardown ran during the body read or the prepare and closed this
      // processor: nothing of a newer session moves.
      c.writeFaults++;
      return INVALID;
    }
    const shape: OutcomeShape = outcome;
    if (shape.kind === 'prepared') {
      const r = shape.receipt;
      if (
        context.signal.aborted ||
        s.processor.state !== 'pending' ||
        r.baseRevision !== s.processor.revision ||
        !isPositive(r.requestId) ||
        (r.revision !== r.baseRevision && r.revision !== r.baseRevision + 1)
      ) {
        c.writeFaults++;
        drop(true);
        return context.signal.aborted ? cancelled() : INVALID;
      }
      held = { requestId: r.requestId, revision: r.revision };
    }
    if (s.processor.state === 'closed') {
      // The processor closed itself (`disposed`, `diverged`): the session is gone.
      c.refused++;
      drop(true);
      const closedReply = ports.encodeWriteReply(outcome);
      return closedReply === null ? INVALID : ok(closedReply);
    }
    const bytes = ports.encodeWriteReply(outcome);
    if (bytes === null || bytes.length > context.limitBytes) {
      c.writeFaults++;
      if (shape.kind === 'prepared') drop(true);
      return INVALID;
    }
    if (shape.kind === 'prepared') c.prepared++;
    else if (shape.kind === 'duplicate') c.duplicates++;
    else c.refused++;
    return ok(bytes);
  }

  async function confirm(context: HandlerContext): Promise<HandlerReply> {
    c.confirms++;
    // The confirm belongs to the session that is current now. If a replacing open or a teardown
    // runs during its body read, that closed the session: the confirm refuses and drops nothing
    // of a newer session.
    const s = session;
    const current = () => s !== null && session === s;
    const dropOwn = () => {
      if (current()) drop(true);
    };
    if (context.limitBytes < ports.confirmReplyBytes) {
      c.confirmRefusals++;
      dropOwn();
      return TOO_LARGE;
    }
    const read = await collectBody(context.body, ports.confirmBodyBytes);
    if (context.signal.aborted || (!read.ok && read.reason !== 'body-too-large')) {
      dropOwn();
      cancelled();
    }
    const body =
      read.ok && read.bytes.length === ports.confirmBodyBytes
        ? ports.decodeConfirmBody(read.bytes)
        : null;
    if (body === null) {
      c.confirmRefusals++;
      dropOwn();
      return INVALID;
    }
    const h = held;
    const refuse = (code: Extract<ConfirmReplyShape, { kind: 'refused' }>['code']) => {
      const revision = committed?.summary.revision ?? 0;
      c.confirmRefusals++;
      dropOwn();
      const bytes = ports.encodeConfirmReply({ kind: 'refused', code, revision });
      return bytes === null ? INVALID : ok(bytes);
    };
    if (s === null || s.processor.state === 'closed') return refuse('disposed');
    if (h === null || s.processor.state !== 'pending') return refuse('not-pending');
    if (body.requestId !== h.requestId) return refuse('request-mismatch');
    if (context.revision !== h.revision) return refuse('revision');
    // The sequence passes both the last confirmed or replayed one and the checkpoint end.
    if (!isPositive(body.sequence) || body.sequence <= Math.max(s.processor.lastSequence, s.floor))
      return refuse('sequence');
    // The journal answered `durable`: the command becomes the committed revision.
    if (!s.processor.confirm(body.sequence)) return refuse('disposed');
    const next = committedOf(s.writer, h.revision);
    if (next === null || s.processor.revision !== h.revision) return refuse('disposed');
    const bytes = ports.encodeConfirmReply({
      kind: 'confirmed',
      requestId: h.requestId,
      sequence: body.sequence,
      oldestSequence: s.writer.retainedSince(),
      summary: next.summary,
    });
    if (bytes === null || bytes.length > context.limitBytes) {
      c.confirmRefusals++;
      drop(true);
      return INVALID;
    }
    held = null;
    committed = next;
    return ok(bytes);
  }

  return Object.freeze({
    open,
    view,
    write,
    confirm,
    counters: () => Object.freeze({ ...c }),
    close: () => {
      epoch++;
      drop(false);
    },
  });
}
