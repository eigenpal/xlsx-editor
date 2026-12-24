/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Each isolated writer session handles open, view, write, confirm, calculate and save.
 * Only an explicit calculation can evaluate formulas (server tasks 2.3, 2.4 and 3.7).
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
 * - `session.results`: the writer lease token and the result ledger of the session, or null. Set
 *   by the first save or calculation after the accepted open, disposed with the session.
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
 * Save (server task 2.4; design section 5, "Save and recovery"): a save binds to the session that
 * is current when it starts, as a view does. It needs the open generation of that session and a
 * `ready` processor with no held command. The first save or calculation binds the writer
 * lease token of its command to the session. A save with another token gives `lease-lost`.
 * The same initial command also makes the result ledger at the committed view,
 * with baseline revision 1 (`OPEN_REVISION`). The baseline is conservative: an edited revision
 * never counts as an unchanged round trip, so a later save can only ask for a calculation that was
 * not strictly needed. Each confirmed commit gives the new committed view to the ledger. A ledger
 * that refuses a view is disposed, and the next save makes a new one with no results. Results
 * live in the worker only: they are never durable, and a replacing open, a teardown or a fault
 * disposes them with the session. The command says when the host confirmed a result of the
 * revision (`calculated`): a worker that holds none then refuses with `calculation-required`,
 * also on an unchanged revision. A save decision that needs a new calculation
 * gives `calculation-unavailable`, and a plain save never starts one. A save writes nothing to
 * the session: it never prepares, commits or journals, so a retried save gives the same file.
 *
 * Counters are numbers only. They never hold a value, an address, a name or an identifier.
 */
import type { serveCalculation } from './calculation-handler';
import type { WriterCalculation } from '../workbook-calculation/writer';
import type { HandlerReply, SaveHandlerReply, WorkbookHandlerContext } from '../supervisor/capsule';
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
import {
  type OpenReply,
  OPEN_REVISION,
  OPEN_SUMMARY_BYTES,
  encodeOpenSummary,
} from '../workbook/protocol';
import type { SheetId } from '../formula-engine/source';
import type { SessionGeneration } from '../workbook-command/types';
import type { LedgerRefusal } from '../workbook-results/types';
import type { ResultLedger, ResultLedgerInit } from '../workbook-results/ledger';
import type { SaveRequest } from '../workbook-results/save-policy';
import type { UnresolvedCell } from '../workbook-results/save-plan';
import type { SaveCopyLimits, SaveCopyResult, SaveSource } from '../workbook-save/save-copy';
import type {
  CopyFailure,
  CopyOffer,
  CopyPosition,
  SaveCommand,
  SaveHeader,
} from '../workbook-wire/save-types';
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

/** The save modules that the `save` handler calls. Production binds them in `handlers.ts`. */
export interface WriterSavePorts {
  /** The result ledger of one session (`workbook-results/ledger.ts`). */
  createLedger(
    init: ResultLedgerInit
  ): { readonly ok: true; readonly ledger: ResultLedger } | LedgerRefusal;
  /** The save copy of the committed revision (`workbook-save/save-copy.ts`). */
  saveCopy(
    source: SaveSource,
    ledger: ResultLedger,
    request: SaveRequest,
    limits: SaveCopyLimits
  ): SaveCopyResult;
  /** Null: the body breaks the save command layout (`workbook-wire/save.ts`). */
  decodeSaveCommand(bytes: Uint8Array): SaveCommand | null;
  /** Null: a field breaks the save header rules. */
  encodeSaveHeader(header: SaveHeader): Uint8Array | null;
  /** The SHA-256 of `bytes`, as 64 lowercase hex digits. */
  sha256(bytes: Uint8Array): string;
  readonly saveCommandBytes: number;
  /** The fixed header of every `ok` save reply. The reply bound includes it. */
  readonly saveHeaderBytes: number;
  /** The most bytes of one saved file. */
  readonly maxSaveBytes: number;
  /**
   * Trusted in-process hook: takes each ledger that a session makes, before it serves its first
   * save. Production leaves it out; tests use it to publish supplied results.
   */
  readonly ledgerMade?: (ledger: ResultLedger) => void;
}

/** Trusted in-process hooks of the production handlers. */
export type WriterHandlerHooks = Pick<WriterSavePorts, 'ledgerMade'>;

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
  /** The save modules. Without them, each `save` refuses as `invalid` and no ledger is made. */
  readonly save?: WriterSavePorts;
  readonly calculate?: typeof serveCalculation;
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
  readonly saves: number;
  /** Saves that replied with a file. */
  readonly saved: number;
  /** Saves that replied with a refused header. */
  readonly saveRefusals: number;
  /** Saves refused as `invalid` or `too-large`, with no header. */
  readonly saveFaults: number;
  /** Result ledgers made, and ledgers disposed after they refused a committed view. */
  readonly ledgers: number;
  readonly ledgerResets: number;
}

type HandlerContext = WorkbookHandlerContext;

export interface WriterHandlers {
  open(context: HandlerContext): Promise<HandlerReply>;
  view(context: HandlerContext): Promise<HandlerReply>;
  write(context: HandlerContext): Promise<HandlerReply>;
  confirm(context: HandlerContext): Promise<HandlerReply>;
  calculate(context: HandlerContext): Promise<HandlerReply>;
  /** Saves the committed revision: the fixed save header, then the file, or the header only. */
  save(context: HandlerContext): Promise<SaveHandlerReply>;
  counters(): WriterHandlerCounters;
  /** Worker teardown: abandons a held command and disposes the writer. */
  close(): void;
}

const INVALID: HandlerReply = Object.freeze({ ok: false, reason: 'invalid' });
const TOO_LARGE: HandlerReply = Object.freeze({ ok: false, reason: 'too-large' });
const ok = (bytes: Uint8Array): HandlerReply => ({ ok: true, bytes });
const SAVE_INVALID: SaveHandlerReply = Object.freeze({ ok: false, reason: 'invalid' });
const SAVE_TOO_LARGE: SaveHandlerReply = Object.freeze({ ok: false, reason: 'too-large' });
const NO_OFFERS: readonly CopyOffer[] = Object.freeze([]);
const STALE_OFFER: readonly CopyOffer[] = Object.freeze(['stale-save']);
/** Core write refusals of formulas that the save copy cannot hold: the save is unsupported. */
const UNSUPPORTED_WRITES: ReadonlySet<string> = new Set([
  'shared-formula',
  'r1c1-formula',
  'unreadable-formula',
  'formula-syntax',
]);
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
  /** The open generation, as the processor takes it: 32 lowercase hex digits. */
  readonly generation: string;
  /** The results of the session, or null before its first save or calculation. */
  results: SessionResults | null;
}

/** The result state of one session. It is never durable. */
interface SessionResults {
  calculation?: WriterCalculation;
  /** The writer lease token, bound by the first save or calculation. Never changes. */
  readonly token: number;
  /** The result ledger, or null after it refused a committed view. */
  ledger: ResultLedger | null;
}

/**
 * The refused header of each save copy refusal. A code that only a broken pin or a broken store
 * write can give is `save-failed`: never a reason to calculate or to offer a stale save.
 */
export function copyFailure(
  out: Exclude<SaveCopyResult, { ok: true }>,
  unattended: boolean,
  ledgerOpen: boolean
): { readonly failure: CopyFailure; readonly offers: readonly CopyOffer[] } {
  const fail = (failure: CopyFailure, offers: readonly CopyOffer[] = NO_OFFERS) => ({
    failure,
    offers,
  });
  switch (out.stage) {
    case 'decision': {
      const d = out.decision;
      // The explicit run needs the calculation of server task 3, which the worker does not have.
      // Until then a decision to calculate is refused, and only an attended caller can choose a
      // stale save. A plain save never reaches this decision: it gives `calculation-required`.
      if (d.action === 'calculate')
        return fail('calculation-unavailable', unattended ? NO_OFFERS : STALE_OFFER);
      if (d.action === 'calculation-required') return fail('calculation-required', d.offers);
      if (d.action === 'refused')
        return d.reason === 'closed' ? fail('lease-lost') : fail(d.reason, d.offers);
      return fail('save-failed');
    }
    case 'pin':
      switch (out.code) {
        // `savePin` is null for a closed ledger, and for a package with no single sheet list
        // (`x:sheets`, `CT_Sheets`, ECMA-376 Part 1, 18.2.20), which has no snapshot to pin.
        case 'closed':
          return fail(ledgerOpen ? 'unsupported' : 'lease-lost');
        case 'wrong-lease':
          return fail('lease-lost');
        case 'stale-revision':
        case 'wrong-snapshot':
          return fail('stale-revision');
        case 'no-checkpoint':
          return fail('busy');
        default:
          return fail('save-failed');
      }
    case 'write':
      return fail(UNSUPPORTED_WRITES.has(out.code) ? 'unsupported' : 'save-failed');
    case 'size':
      return fail('too-large');
    default:
      return fail('save-failed');
  }
}

/**
 * The listed cells as save positions: each sheet as its 0-based position in the current sheet
 * list (`x:sheets`, ECMA-376 Part 1, 18.2.20), then row, then column, in that order. Null when a
 * cell names a sheet that the current list does not hold, or when two cells repeat.
 */
export function savePositions(
  listed: readonly UnresolvedCell[],
  order: ReadonlyMap<SheetId, number>
): readonly CopyPosition[] | null {
  const out: CopyPosition[] = [];
  for (const cell of listed) {
    const sheet = order.get(cell.sheet);
    if (sheet === undefined) return null;
    out.push({ sheet, row: cell.row, col: cell.col, reason: cell.reason });
  }
  out.sort((a, b) => a.sheet - b.sheet || a.row - b.row || a.col - b.col);
  for (let i = 1; i < out.length; i++) {
    const a = out[i - 1] as CopyPosition;
    const b = out[i] as CopyPosition;
    if (a.sheet === b.sheet && a.row === b.row && a.col === b.col) return null;
  }
  return out;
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
    ].every((n) => isPositive(n)) ||
    (ports.save !== undefined &&
      ![ports.save.saveCommandBytes, ports.save.saveHeaderBytes, ports.save.maxSaveBytes].every(
        (n) => isPositive(n)
      ))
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
    saves: 0,
    saved: 0,
    saveRefusals: 0,
    saveFaults: 0,
    ledgers: 0,
    ledgerResets: 0,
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
    // The results die with the session: they are never durable.
    s.results?.calculation?.dispose();
    const ledger = s.results?.ledger ?? null;
    s.results = null;
    ledger?.dispose();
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
        building = {
          processor,
          writer,
          floor: head.checkpointEndSequence,
          generation,
          results: null,
        };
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
      () => {
        if (s === null || session !== s || committed === null) return null;
        const view = s.writer.view();
        if (!view || view.revision !== committed.summary.revision) return null;
        const published = s.results?.ledger?.published();
        const workbook = published ? readableRevision(view, published) : committed.workbook;
        return { workbook, stale: committed.stale };
      },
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
    observe(s);
    return ok(bytes);
  }

  /** Gives the committed view to the ledger of `s`. A refused view disposes the ledger. */
  function observe(s: Session<O>): void {
    const r = s.results;
    if (r === null || r.ledger === null) return;
    const v = s.writer.view();
    const seen = v === null ? null : r.ledger.observe(v);
    if (seen !== null && seen.ok) return;
    c.ledgerResets++;
    r.calculation?.dispose();
    delete r.calculation;
    r.ledger.dispose();
    r.ledger = null;
  }

  function ledgerFor(s: Session<O>, r: SessionResults, sp: WriterSavePorts) {
    const view = s.writer.view();
    if (!view) return null;
    if (r.ledger === null) {
      const made = sp.createLedger({
        generation: s.generation as SessionGeneration,
        writerToken: r.token,
        view,
        baseline: OPEN_REVISION,
      });
      if (!made.ok) return null;
      r.ledger = made.ledger;
      c.ledgers++;
      sp.ledgerMade?.(made.ledger);
    }
    return r.ledger;
  }
  async function calculate(context: HandlerContext): Promise<HandlerReply> {
    const s = session;
    const sp = ports.save;
    if (!s || !sp || !ports.calculate) return INVALID;
    return ports.calculate(context, () => {
      if (s !== session || !committed || s.processor.state === 'closed') return null;
      return {
        writer: s.writer,
        generation: s.generation,
        token: s.results?.token,
        sequence: s.results?.ledger?.published()?.sequence ?? 0,
        ready:
          s.processor.state === 'ready' &&
          !held &&
          s.processor.revision === committed.summary.revision,
        acquire(token) {
          const state = (s.results ??= { token, ledger: null });
          const ledger = ledgerFor(s, state, sp);
          return ledger ? { ledger, state } : null;
        },
      };
    });
  }

  async function save(context: HandlerContext): Promise<SaveHandlerReply> {
    c.saves++;
    const sp = ports.save;
    const fault = (reply: SaveHandlerReply): SaveHandlerReply => {
      c.saveFaults++;
      return reply;
    };
    if (sp === undefined) return fault(SAVE_INVALID);
    // Room for the fixed header first: a refusal must always reach the parent.
    if (context.limitBytes < sp.saveHeaderBytes) return fault(SAVE_TOO_LARGE);
    // The save belongs to the session that is current now, as a view does.
    const s = session;
    const read = await collectBody(context.body, sp.saveCommandBytes);
    if (context.signal.aborted || (!read.ok && read.reason !== 'body-too-large')) cancelled();
    const cmd =
      read.ok && read.bytes.length === sp.saveCommandBytes
        ? sp.decodeSaveCommand(read.bytes)
        : null;
    if (cmd === null) return fault(SAVE_INVALID);
    const refuse = (
      revision: number,
      failure: CopyFailure,
      offers: readonly CopyOffer[] = NO_OFFERS
    ): SaveHandlerReply => {
      const header = sp.encodeSaveHeader({ ok: false, revision, failure, offers });
      if (header === null || header.length !== sp.saveHeaderBytes) return fault(SAVE_INVALID);
      c.saveRefusals++;
      return { ok: true, body: header };
    };
    // A replacing open or a teardown during the body read closed this session.
    if (s === null || session !== s || s.processor.state === 'closed')
      return refuse(cmd.revision, 'lease-lost');
    const revision = s.processor.revision;
    // Another open generation is another session: its lease is not this one.
    if (cmd.generation !== s.generation) return refuse(revision, 'lease-lost');
    // The first save or calculation after the accepted open binds the token. It never changes in the session.
    if (s.results === null) s.results = { token: cmd.writerToken, ledger: null };
    const r = s.results;
    if (cmd.writerToken !== r.token) return refuse(revision, 'lease-lost');
    // Only the committed revision saves: never while a command is prepared and not confirmed.
    if (s.processor.state !== 'ready' || held !== null) return refuse(revision, 'busy');
    if (
      cmd.revision !== revision ||
      context.revision !== revision ||
      committed?.summary.revision !== revision
    )
      return refuse(revision, 'stale-revision');
    const view = s.writer.view();
    if (view === null || view.revision !== revision) return refuse(revision, 'stale-revision');
    const ledger = ledgerFor(s, r, sp);
    if (!ledger) return refuse(revision, 'save-failed');
    // The file bound: the command bound, the save slot, and the reply bound after the header.
    const fileMax = Math.min(
      cmd.maxOutputBytes,
      sp.maxSaveBytes,
      context.limitBytes - sp.saveHeaderBytes
    );
    if (fileMax < 1) return refuse(revision, 'too-large');
    // One synchronous call: no other handler runs between the checks above and the file.
    const out = sp.saveCopy(
      s.writer,
      ledger,
      { kind: cmd.kind, unattended: cmd.unattended, calculated: cmd.calculated },
      { maxOutputBytes: fileMax }
    );
    if (context.signal.aborted) cancelled();
    if (!out.ok) {
      const { failure, offers } = copyFailure(out, cmd.unattended, ledger.saveFacts().open);
      return refuse(revision, failure, offers);
    }
    if (out.revision !== revision) return refuse(revision, 'stale-revision');
    if (out.bytes.byteLength < 1 || out.bytes.byteLength > fileMax)
      return refuse(revision, 'too-large');
    const order = new Map<SheetId, number>(
      (view.snapshot?.sheets ?? []).map((sheet) => [sheet.id, sheet.ordinal])
    );
    const listed = savePositions(out.unresolved?.listed ?? [], order);
    if (listed === null) return refuse(revision, 'save-failed');
    const header = sp.encodeSaveHeader({
      ok: true,
      revision,
      caches: out.caches,
      incomplete: out.incomplete,
      written: out.written,
      unresolved: out.unresolved === null ? null : out.unresolved.count,
      listed,
      // A refused clear or a refused previous value can concern an already skipped cell.
      uncached: out.uncachedCount,
      bytes: out.bytes.byteLength,
      sha256: sp.sha256(out.bytes),
    });
    if (header === null || header.length !== sp.saveHeaderBytes)
      return refuse(revision, 'save-failed');
    c.saved++;
    // The fixed header, then exactly the file: two chunks, no copy of the file.
    return {
      ok: true,
      body: { maxBytes: header.length + out.bytes.byteLength, chunks: [header, out.bytes] },
    };
  }

  return Object.freeze({
    open,
    view,
    write,
    confirm,
    calculate,
    save,
    counters: () => Object.freeze({ ...c }),
    close: () => {
      epoch++;
      drop(false);
    },
  });
}
