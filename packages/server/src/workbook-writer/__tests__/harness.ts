/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// A pure in-process harness for the writer handlers (server task 2.3). It plays the supervisor
// side with the real modules: the durable journal over an in-memory region, the open stream
// encoder, the write and confirm codecs, and the production `writerHandlers`, which build the
// real command processor and writer. No transport, no worker process, no clock. A "worker" is
// one handlers object; a reboot drops it and opens a new one from the journal replay.
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { MemoryJournalRegion } from '../../journal/__tests__/doubles';
import { createJournal, journalLimits, openJournal } from '../../journal/index';
import type {
  CommitOutcome,
  DurableJournal,
  JournalLimits,
  ReplayItem,
  ReplayPlan,
  ReplayVerifier,
} from '../../journal/index';
import { replayBody } from '../../supervisor/replay-body';
import type { HandlerReply } from '../../supervisor/capsule';
import {
  OPEN_SUMMARY_BYTES,
  type OpenReply,
  type ViewPage,
  type ViewQuery,
  decodeOpenSummary,
  encodeViewQuery,
} from '../../workbook/protocol';
import { decodeViewPage } from '../../workbook/view-page';
import { encodeOpenStream, type OpenStreamLimits } from '../../workbook-wire/open';
import {
  CONFIRM_REPLY_BYTES,
  type ConfirmReply,
  WRITE_RECORD_MAX_BYTES,
  WRITE_REPLY_MAX_BYTES,
  type WireFault,
  type WriteReply,
  confirmAnswers,
  decodeConfirmReply,
  decodeWriteReply,
  encodeConfirmBody,
} from '../../workbook-wire/write';
import { type WriterHandlers, writerHandlers } from '../handlers';

export const SHEET = 'Sheet1';
/** The 16 generation bytes of the journal; the processor sees them as hex. */
export const GEN_BYTES = Uint8Array.from({ length: 16 }, (_, i) => 0xa0 + i);
export const GEN_HEX = 'a0a1a2a3a4a5a6a7a8a9aaabacadaeaf';
/** A small workbook: a number, a string, and a formula with its stored value. */
export const book = (): Uint8Array =>
  buildXlsx({
    calcPr: 'calcId="191029"',
    sheets: [
      {
        name: SHEET,
        rows: row(1, [c('A1', 1), c('B1', 2, { f: 'A1+1' })]) + row(2, [c('A2', 'note')]),
      },
    ],
  });

const enc = new TextEncoder();
const signal = new AbortController().signal;
const META = new Uint8Array(28);
/** The worker limits: the whole open stream fits 64 KiB, as the test region does. */
export const LIMITS = { maxInputBytes: 64 * 1024, maxPageBytes: 4096, maxChunkBytes: 4096 };
const JOURNAL: JournalLimits = journalLimits(4096) as JournalLimits;
const STREAM: OpenStreamLimits = {
  maxStreamBytes: LIMITS.maxInputBytes,
  maxBodyBytes: LIMITS.maxInputBytes,
  maxChunkBytes: LIMITS.maxChunkBytes,
  maxRecordBytes: WRITE_RECORD_MAX_BYTES,
};

/** One client command as the command protocol takes it (`workbook-command/decode.ts`). */
export function command(
  requestId: number,
  baseRevision: number,
  body: Record<string, unknown>,
  generation = GEN_HEX
): Uint8Array {
  return enc.encode(JSON.stringify({ protocol: 1, generation, requestId, baseRevision, ...body }));
}
export const setA1 = (id: number, base: number, value: number, extra = {}) =>
  command(id, base, {
    kind: 'edit',
    ops: [{ op: 'setCellValue', sheet: SHEET, ref: 'A1', value: { type: 'number', value } }],
    ...extra,
  });
export const step = (kind: 'undo' | 'redo', id: number, base: number) =>
  command(id, base, { kind });
export const cellSelection = (row: number, col: number) => ({
  sheet: SHEET,
  active: { row, col },
  anchor: { row, col },
  focus: { row, col },
  range: [row, col, row, col],
});

function hexBytes(hex: string): Uint8Array {
  const out = new Uint8Array(hex.length / 2);
  for (let i = 0; i < out.length; i++) out[i] = Number.parseInt(hex.slice(i * 2, i * 2 + 2), 16);
  return out;
}

const bytesOf = (reply: HandlerReply): Uint8Array => {
  if (!reply.ok) throw new Error(`handler refused: ${reply.reason}`);
  return reply.bytes;
};

export interface WriteStep {
  readonly reply: WriteReply | WireFault;
  readonly journal?: CommitOutcome;
  readonly confirm?: ConfirmReply | WireFault | HandlerReply;
}

/** The supervisor side of one workbook: a journal, and at most one worker. */
export class Supervisor {
  region: MemoryJournalRegion;
  journal!: DurableJournal;
  worker: WriterHandlers | null = null;
  /** The committed revision that the supervisor last confirmed or opened. */
  revision = 0;
  /** What the journal base body holds. The journal does not record it: the supervisor does. */
  bodyKind: 'xlsx' | 'compound' = 'xlsx';
  readonly confirms: ConfirmReply[] = [];
  /** The calls of the replay verifiers of this supervisor. */
  verifications = 0;

  private constructor(region: MemoryJournalRegion) {
    this.region = region;
  }

  static async create(base = book()): Promise<Supervisor> {
    const s = new Supervisor(new MemoryJournalRegion(64 * 1024));
    const pieces: AsyncIterable<Uint8Array> = {
      async *[Symbol.asyncIterator]() {
        for (let at = 0; at < base.length; at += 1000) yield base.subarray(at, at + 1000);
      },
    };
    const made = await createJournal(s.region, JOURNAL, {
      generation: GEN_BYTES,
      writerToken: 1,
      base: { declaredBytes: base.length, bytes: pieces },
    });
    if (!made.ok) throw new Error(`journal: ${made.reason}`);
    s.journal = made.journal;
    return s;
  }

  /** The open stream of the durable journal, as frames. */
  async frames(): Promise<Uint8Array[]> {
    const state = this.journal.state;
    const head = {
      generation: this.journal.generation(),
      checkpointRevision: state.base.revision,
      checkpointEndSequence: state.base.endSequence,
      bodyBytes: state.base.bodyBytes,
      bodyKind: this.bodyKind,
      receiptWindow: JOURNAL.receiptLimit,
    };
    const frames = await encodeAll(head, this.journal.replay());
    if (!frames.ok) throw new Error(`encode: ${frames.reason}`);
    return frames.frames;
  }

  /**
   * A trusted in-process replay verifier. Each plan opens a new worker of the production handlers
   * from its own replay, as an isolated worker would. True only when both open at the candidate
   * revision and give the same stored cells.
   */
  verifier(): ReplayVerifier {
    return async (c) => {
      this.verifications++;
      const source = await this.replayed(c.source, c.revision);
      const candidate = await this.replayed(c.candidate, c.revision);
      return (
        source !== null &&
        candidate !== null &&
        JSON.stringify(source) === JSON.stringify(candidate)
      );
    };
  }

  /** The cells of a new worker opened from `plan`, or null when the open is refused. */
  private async replayed(plan: ReplayPlan, revision: number): Promise<unknown> {
    const head = {
      generation: this.journal.generation(),
      checkpointRevision: plan.base.revision,
      checkpointEndSequence: plan.base.endSequence,
      bodyBytes: plan.base.bodyBytes,
      bodyKind: plan.origin === 'upload' ? ('xlsx' as const) : ('compound' as const),
      receiptWindow: JOURNAL.receiptLimit,
    };
    const frames = await encodeAll(head, plan.replay());
    if (!frames.ok) return null;
    const worker = writerHandlers(LIMITS);
    try {
      const reply = await worker.open({
        revision,
        body: replayBody('job', META, frames.frames),
        signal,
        limitBytes: OPEN_SUMMARY_BYTES,
      });
      if (!reply.ok || decodeOpenSummary(reply.bytes)?.revision !== revision) return null;
      const page = await viewPage(worker, revision, VERIFY_AREA);
      return page?.ok === true ? page.cells : null;
    } finally {
      worker.close();
    }
  }

  /**
   * A new worker opened from the journal replay. The old worker, if any, is torn down first, as
   * a worker restart does. `pages` cuts the stream into transport pages of that size.
   */
  async boot(pages = 997): Promise<{ reply: HandlerReply; summary: OpenReply | undefined }> {
    this.worker?.close();
    this.worker = writerHandlers(LIMITS);
    const whole = concat(await this.frames());
    const split: Uint8Array[] = [];
    for (let at = 0; at < whole.length; at += pages) split.push(whole.subarray(at, at + pages));
    const reply = await this.worker.open({
      revision: this.journal.state.revision,
      body: replayBody('job', META, split),
      signal,
      limitBytes: OPEN_SUMMARY_BYTES,
    });
    const summary = reply.ok ? decodeOpenSummary(reply.bytes) : undefined;
    if (summary) this.revision = summary.revision;
    return { reply, summary };
  }

  /** A process crash: the worker is gone with no teardown call, and the journal reopens. */
  async crash(): Promise<void> {
    this.worker = null;
    this.region = this.region.crashKeepAll();
    const reopened = await openJournal(this.region, JOURNAL);
    if (!reopened.ok) throw new Error(`reopen: ${reopened.reason}`);
    this.journal = reopened.journal;
  }

  /** Send one write and decode the reply. */
  async prepare(cmd: Uint8Array): Promise<WriteReply | WireFault> {
    const worker = this.need();
    const reply = await worker.write({
      revision: this.revision,
      body: replayBody('edit', META, [cmd]),
      signal,
      limitBytes: WRITE_REPLY_MAX_BYTES,
    });
    return decodeWriteReply(bytesOf(reply));
  }

  /** Journal a prepared reply's record; the durable outcome, as the supervisor gets it. */
  async journalCommit(reply: WriteReply): Promise<CommitOutcome> {
    if (reply.kind !== 'prepared') throw new Error('not prepared');
    return this.journal.commit({
      requestId: reply.receipt.requestId,
      contentDigest: hexBytes(reply.receipt.contentDigest),
      revision: reply.receipt.revision,
      writerToken: 1,
      payload: reply.record,
    });
  }

  /** Send the confirm of a held command. */
  async confirm(
    requestId: number,
    sequence: number,
    revision: number
  ): Promise<{ raw: HandlerReply; reply: ConfirmReply | WireFault | null }> {
    const body = encodeConfirmBody({ requestId, sequence }) as Uint8Array;
    const raw = await this.need().confirm({
      revision,
      body: replayBody('job', META, [body]),
      signal,
      limitBytes: CONFIRM_REPLY_BYTES,
    });
    return { raw, reply: raw.ok ? decodeConfirmReply(raw.bytes) : null };
  }

  /**
   * The whole write path: prepare, journal, confirm. A prepared command is confirmed only after
   * a durable journal answer, and the confirm reply must answer it.
   */
  async write(cmd: Uint8Array): Promise<WriteStep> {
    const reply = await this.prepare(cmd);
    if (reply.kind !== 'prepared') return { reply };
    const journal = await this.journalCommit(reply);
    if (journal.kind !== 'durable') {
      // Not durable: the held command must not stay in the worker.
      this.worker?.close();
      this.worker = null;
      return { reply, journal };
    }
    const sent = { requestId: reply.receipt.requestId, sequence: journal.sequence };
    const { raw, reply: confirmed } = await this.confirm(
      sent.requestId,
      sent.sequence,
      reply.receipt.revision
    );
    if (confirmed === null || confirmed.kind === 'fault') return { reply, journal, confirm: raw };
    if (confirmed.kind === 'confirmed') {
      if (!confirmAnswers(confirmed, sent, reply.receipt)) throw new Error('confirm mismatch');
      this.revision = confirmed.summary.revision;
      this.confirms.push(confirmed);
    }
    return { reply, journal, confirm: confirmed };
  }

  /** One view page of a range of sheet 0 at `revision`. */
  async view(
    revision = this.revision,
    area = { r0: 0, c0: 0, r1: 1, c1: 1 }
  ): Promise<ViewPage | undefined> {
    return viewPage(this.need(), revision, area);
  }

  /** The stored cells of the first two rows and columns, as plain tuples. */
  async cells(revision = this.revision): Promise<unknown> {
    const page = await this.view(revision);
    if (page?.ok !== true) return page;
    return page.cells.map((x) => [x.row, x.col, x.value, x.formula, x.stale]);
  }

  private need(): WriterHandlers {
    if (this.worker === null) throw new Error('no worker');
    return this.worker;
  }
}

/** The area that a replay verifier compares. */
const VERIFY_AREA = { r0: 0, c0: 0, r1: 3, c1: 3 };

/** One view page of a range of sheet 0 at `revision`. */
async function viewPage(
  worker: WriterHandlers,
  revision: number,
  area: ViewQuery['area']
): Promise<ViewPage | undefined> {
  const q: ViewQuery = { revision, generation: 0, sheet: 0, area, maxCells: 16, after: null };
  const reply = await worker.view({
    revision,
    body: replayBody('job', META, [encodeViewQuery(q) as Uint8Array]),
    signal,
    limitBytes: 4096,
  });
  return decodeViewPage(bytesOf(reply), q);
}

/** Every frame of the open stream of `items`, or the encoder refusal. */
async function encodeAll(
  head: Parameters<typeof encodeOpenStream>[0],
  items: AsyncIterable<ReplayItem>
): Promise<{ ok: true; frames: Uint8Array[] } | { ok: false; reason: string }> {
  const frames: Uint8Array[] = [];
  const it = encodeOpenStream(head, items, STREAM);
  for (;;) {
    const next = await it.next();
    if (next.done)
      return next.value.ok ? { ok: true, frames } : { ok: false, reason: next.value.reason };
    frames.push(next.value);
  }
}

export function concat(parts: readonly Uint8Array[]): Uint8Array {
  const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0));
  let at = 0;
  for (const p of parts) {
    out.set(p, at);
    at += p.length;
  }
  return out;
}
