/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The worker save of a writer session (server task 2.4; design section 5, "Save and recovery").
// The journal, the writer, the result ledger, the save copy and the save codecs are real; the
// workbooks are small synthetic ones, and every result is supplied by the test through the trusted
// ledger hook: no evaluator runs. Each `ok` reply starts with the fixed save header; a saved header
// is followed by exactly the file, a refused header by nothing. `x:calcPr` (`CT_CalcPr`, ECMA-376
// Part 1, 18.2.2) keeps `calcOnSave` at its default, true.
import { createHash } from 'node:crypto';
import { describe, expect, test } from 'bun:test';
import { readXlsx, sharedStringItems, textOf, workbookIndex } from '@xlsx-editor.dev/core/store';
import type { SaveHandlerReply, WorkbookHandlerContext } from '../../supervisor/capsule';
import { replayBody } from '../../supervisor/replay-body';
import type { ResultLedger } from '../../workbook-results/ledger';
import { quantityBook, totals } from '../../workbook-results/__tests__/results-fixtures';
import type { SuppliedResult } from '../../workbook-results/types';
import { openWorkbookSnapshot } from '../../workbook-source/snapshot';
import {
  SAVE_COMMAND_BYTES,
  SAVE_HEADER_BYTES,
  decodeSaveHeader,
  encodeSaveCommand,
} from '../../workbook-wire/save';
import type { SaveCommand, SaveHeader } from '../../workbook-wire/save-types';
import type { WriterHandlers } from '../handlers';
import { GEN_HEX, Supervisor, command, step } from './harness';
import { openForSave } from './open-for-save';

const META = new Uint8Array(28);
/** Room for the header and any file of these tests. */
const ROOM = SAVE_HEADER_BYTES + 1024 * 1024;

const setInput = (id: number, base: number, value: number) =>
  command(id, base, {
    kind: 'edit',
    ops: [{ op: 'setCellValue', sheet: 'Inputs', ref: 'A3', value: { type: 'number', value } }],
  });

function saveContext(
  cmd: Partial<SaveCommand>,
  revision: number,
  options: { limitBytes?: number; signal?: AbortSignal; body?: Uint8Array } = {}
): WorkbookHandlerContext {
  const full: SaveCommand = {
    revision,
    generation: GEN_HEX,
    writerToken: 7,
    maxOutputBytes: 1024 * 1024,
    kind: 'plain',
    unattended: false,
    calculated: false,
    ...cmd,
  };
  const body = options.body ?? encodeSaveCommand(full);
  if (body === null) throw new Error('command');
  return {
    revision,
    body: replayBody('job', META, [body]),
    signal: options.signal ?? new AbortController().signal,
    limitBytes: options.limitBytes ?? ROOM,
  };
}

interface Read {
  readonly header: SaveHeader;
  /** The bytes after the header: the file of a saved header, empty for a refused one. */
  readonly file: Uint8Array;
}

/** The whole reply body: the header and the bytes after it. Fails on more than `maxBytes`. */
async function readReply(reply: SaveHandlerReply): Promise<Read> {
  if (!reply.ok) throw new Error(`save refused: ${reply.reason}`);
  const body = reply.body;
  const parts: Uint8Array[] = [];
  let max = Number.POSITIVE_INFINITY;
  if (body instanceof Uint8Array) parts.push(body);
  else {
    max = body.maxBytes;
    for await (const chunk of body.chunks) parts.push(chunk);
  }
  const total = parts.reduce((n, p) => n + p.length, 0);
  expect(total).toBeLessThanOrEqual(max);
  const all = new Uint8Array(total);
  let at = 0;
  for (const p of parts) {
    all.set(p, at);
    at += p.length;
  }
  const header = decodeSaveHeader(all.subarray(0, SAVE_HEADER_BYTES));
  if (header === null) throw new Error('header');
  return { header, file: all.subarray(SAVE_HEADER_BYTES) };
}

const sha = (bytes: Uint8Array) => createHash('sha256').update(bytes).digest('hex');

/** A booted session over the quantity workbook, with each new ledger in `ledgers`. */
async function session(calcPr?: string) {
  const s = await Supervisor.create(quantityBook(calcPr));
  const ledgers: ResultLedger[] = [];
  await openForSave(s, { ledgerMade: (ledger) => ledgers.push(ledger) });
  const worker = () => s.worker as WriterHandlers;
  const save = async (cmd: Partial<SaveCommand> = {}, options = {}) =>
    readReply(await worker().save(saveContext(cmd, s.revision, options)));
  return { s, ledgers, worker, save };
}

/** Request, begin, stage and publish supplied results on `ledger`, as a trusted run. */
function publish(ledger: ResultLedger, results: SuppliedResult[]): void {
  expect(ledger.request().ok).toBe(true);
  const begun = ledger.begin();
  if (!begun.ok) throw new Error(begun.code);
  expect(ledger.stage(begun.ticket, results).ok).toBe(true);
  expect(ledger.publish(begun.ticket).ok).toBe(true);
}

/** `results` with B1 of `Totals` unsupported. */
function withUnsupported(results: SuppliedResult[]): SuppliedResult[] {
  const out = [...results];
  out[0] = { ...out[0]!, result: { kind: 'unsupported', reason: 'function-not-calculated' } };
  return out;
}

describe('save of an unchanged session', () => {
  test('a plain save gives the header, then exactly the file, with its digest', async () => {
    const { save, worker, ledgers } = await session();
    const reply = await worker().save(saveContext({}, 1));
    if (!reply.ok || reply.body instanceof Uint8Array) throw new Error('file expected');
    const { header, file } = await readReply(reply);
    expect(header).toMatchObject({
      ok: true,
      revision: 1,
      caches: 'none',
      incomplete: null,
      written: 0,
      unresolved: null,
      listed: [],
      uncached: 0,
    });
    if (!header.ok) throw new Error('saved');
    expect(header.bytes).toBe(file.length);
    expect(reply.body.maxBytes).toBe(SAVE_HEADER_BYTES + file.length);
    expect(header.sha256).toBe(sha(file));
    // The stored caches stay: nothing was evaluated.
    const reopened = openWorkbookSnapshot(file);
    expect(reopened.ok).toBe(true);
    // A retry of the same save gives the same file: a save changes nothing in the session.
    const again = await save();
    expect(again.header).toEqual(header);
    expect(sha(again.file)).toBe(header.sha256);
    expect(ledgers.length).toBe(1);
    expect(worker().counters()).toMatchObject({ saves: 2, saved: 2, ledgers: 1, saveRefusals: 0 });
  });
});

describe('save decisions after an edit', () => {
  async function edited() {
    const t = await session();
    expect((await t.s.write(setInput(1, 1, 4))).confirm).toMatchObject({ kind: 'confirmed' });
    expect(t.s.revision).toBe(2);
    return t;
  }

  test('a plain save with pending formulas is refused with the header only', async () => {
    const { save, worker } = await edited();
    const reply = await worker().save(saveContext({}, 2));
    expect(reply.ok && reply.body instanceof Uint8Array).toBe(true);
    const { header, file } = await readReply(reply);
    expect(file.length).toBe(0);
    expect(header).toEqual({
      ok: false,
      revision: 2,
      failure: 'calculation-required',
      offers: ['calculate-and-save', 'stale-save'],
    });
    expect((await save({ unattended: true })).header).toMatchObject({
      failure: 'calculation-required',
      offers: ['calculate-and-save'],
    });
  });

  test('calculate-and-save is refused as calculation-unavailable and starts no run', async () => {
    const { save, ledgers } = await edited();
    expect((await save({ kind: 'calculate-and-save' })).header).toEqual({
      ok: false,
      revision: 2,
      failure: 'calculation-unavailable',
      offers: ['stale-save'],
    });
    expect((await save({ kind: 'calculate-and-save', unattended: true })).header).toMatchObject({
      failure: 'calculation-unavailable',
      offers: [],
    });
    const ledger = ledgers[0]!;
    expect(ledger.counters()).toMatchObject({ runs: 0, requests: 0 });
    expect(ledger.saveFacts().activity).toBe('idle');
  });

  test('a stale save keeps the caches for an attended caller only', async () => {
    const { save } = await edited();
    const kept = await save({ kind: 'stale-save' });
    expect(kept.header).toMatchObject({
      ok: true,
      caches: 'kept',
      incomplete: true,
      unresolved: null,
      listed: [],
    });
    expect(kept.file.length).toBeGreaterThan(0);
    expect((await save({ kind: 'stale-save', unattended: true })).header).toEqual({
      ok: false,
      revision: 2,
      failure: 'unattended-stale',
      offers: [],
    });
  });

  test('an after-calculation save with no current results is refused', async () => {
    const { save } = await edited();
    expect((await save({ kind: 'after-calculation' })).header).toMatchObject({
      failure: 'calculation-failed',
      offers: ['calculate-and-save', 'stale-save'],
    });
  });

  test('published supplied results save with positions in the current sheet order', async () => {
    const { save, ledgers } = await edited();
    await save();
    publish(ledgers[0]!, withUnsupported(totals(9)));
    const { header, file } = await save();
    expect(header).toMatchObject({
      ok: true,
      revision: 2,
      caches: 'current',
      incomplete: true,
      written: 5,
      unresolved: 1,
      // `Totals` is the second sheet of `x:sheets`: position 1. B1 is row 0, column 1.
      listed: [{ sheet: 1, row: 0, col: 1, reason: 'function-not-calculated' }],
      uncached: 0,
    });
    if (!header.ok) throw new Error('saved');
    expect(header.sha256).toBe(sha(file));
    // Unsupported results are final: an explicit calculation has no missing work, so it saves.
    expect((await save({ kind: 'calculate-and-save' })).header).toMatchObject({
      ok: true,
      caches: 'current',
    });
  });

  test('missing results leave work: calculate-and-save is refused, plain saves them', async () => {
    const { save, ledgers } = await edited();
    await save();
    publish(ledgers[0]!, totals(9).slice(0, 3));
    expect((await save({ kind: 'calculate-and-save' })).header).toMatchObject({
      failure: 'calculation-unavailable',
    });
    expect((await save()).header).toMatchObject({ ok: true, caches: 'current', written: 3 });
  });

  test('each confirmed commit reaches the ledger: a later edit makes the results stale', async () => {
    const { s, save, ledgers } = await edited();
    await save();
    publish(ledgers[0]!, totals(9));
    expect((await save()).header).toMatchObject({ ok: true, caches: 'current', incomplete: false });
    expect((await s.write(setInput(2, 2, 5))).confirm).toMatchObject({ kind: 'confirmed' });
    expect((await save()).header).toMatchObject({
      ok: false,
      revision: 3,
      failure: 'calculation-required',
    });
    expect(ledgers.length).toBe(1);
  });
});

describe('typed text that no cell names', () => {
  test('is not in the file, also after a replay of the journal', async () => {
    const { s, save } = await session();
    const typed = (id: number, base: number, ref: string, value: string) =>
      command(id, base, {
        kind: 'edit',
        ops: [{ op: 'setCellValue', sheet: 'Inputs', ref, value: { type: 'string', value } }],
      });
    const write = async (cmd: Uint8Array) =>
      expect((await s.write(cmd)).confirm).toMatchObject({ kind: 'confirmed' });
    await write(typed(1, 1, 'A5', 'final'));
    await write(typed(2, 2, 'A6', 'synthetic-marker-7f3a'));
    await write(step('undo', 3, 3));
    await write(setInput(4, 4, 4));
    const check = (file: Uint8Array) => {
      const read = readXlsx(file);
      if (!read.ok) throw new Error(read.error.reason);
      const strings = sharedStringItems(read.pkg, workbookIndex(read.pkg)!);
      expect(strings.map((item) => textOf(item))).toEqual(['final']);
    };
    const first = await save({ kind: 'stale-save' });
    expect(first.header).toMatchObject({ ok: true, revision: 5 });
    check(first.file);
    // A new worker applies the same commands to the same base: it writes the same file.
    await openForSave(s, {});
    const again = await save({ kind: 'stale-save' });
    expect(again.header).toEqual(first.header);
    check(again.file);
  });
});

describe('save binding', () => {
  test('the first save binds the writer token for the rest of the session', async () => {
    const { s, save, ledgers } = await session();
    expect((await save({ writerToken: 7 })).header.ok).toBe(true);
    expect((await save({ writerToken: 8 })).header).toEqual({
      ok: false,
      revision: 1,
      failure: 'lease-lost',
      offers: [],
    });
    expect((await save({ writerToken: 6 })).header).toMatchObject({ failure: 'lease-lost' });
    expect((await save({ writerToken: 7 })).header.ok).toBe(true);
    // A new session binds its own token, with a new ledger; the old ledger is disposed.
    await openForSave(s, { ledgerMade: (ledger) => ledgers.push(ledger) });
    expect(ledgers[0]!.saveFacts().open).toBe(false);
    expect((await save({ writerToken: 8 })).header.ok).toBe(true);
    expect(ledgers.length).toBe(2);
  });

  test('a refused first save still binds the token of its session', async () => {
    const { save } = await session();
    expect((await save({ writerToken: 9, revision: 2 })).header).toMatchObject({
      failure: 'stale-revision',
    });
    expect((await save({ writerToken: 7 })).header).toMatchObject({ failure: 'lease-lost' });
    expect((await save({ writerToken: 9 })).header.ok).toBe(true);
  });

  test('another open generation is lease-lost and binds nothing', async () => {
    const { save } = await session();
    const other = 'b'.repeat(32);
    expect((await save({ generation: other, writerToken: 3 })).header).toMatchObject({
      failure: 'lease-lost',
    });
    expect((await save({ writerToken: 4 })).header.ok).toBe(true);
  });

  test('a save of another revision is stale-revision with the committed revision', async () => {
    const t = await session();
    expect((await t.s.write(setInput(1, 1, 4))).confirm).toMatchObject({ kind: 'confirmed' });
    const reply = await t.worker().save(saveContext({ revision: 1 }, 1));
    expect((await readReply(reply)).header).toEqual({
      ok: false,
      revision: 2,
      failure: 'stale-revision',
      offers: [],
    });
  });

  test('a prepared command that is not confirmed makes the save busy', async () => {
    const { s, save, ledgers } = await session();
    const prepared = await s.prepare(setInput(1, 1, 4));
    expect(prepared).toMatchObject({ kind: 'prepared' });
    expect((await save()).header).toMatchObject({ failure: 'busy', revision: 1 });
    // The busy save reads nothing of the session: no ledger is made over a prepared state.
    expect(ledgers.length).toBe(0);
    if (prepared.kind !== 'prepared') throw new Error('prepared');
    const journal = await s.journalCommit(prepared);
    if (journal.kind !== 'durable') throw new Error('durable');
    const confirmed = await s.confirm(prepared.receipt.requestId, journal.sequence, 2);
    expect(confirmed.reply).toMatchObject({ kind: 'confirmed' });
    s.revision = 2;
    expect((await save()).header).toMatchObject({ failure: 'calculation-required' });
  });
});

describe('save session lifetime', () => {
  test('teardown disposes the ledger, and a later save has no session', async () => {
    const { save, worker, ledgers } = await session();
    expect((await save()).header.ok).toBe(true);
    worker().close();
    expect(ledgers[0]!.saveFacts().open).toBe(false);
    expect((await save()).header).toEqual({
      ok: false,
      revision: 1,
      failure: 'lease-lost',
      offers: [],
    });
  });

  test('a save whose body read outlives its session binds nothing in the new one', async () => {
    const { s, worker, save } = await session();
    let release!: () => void;
    const gate = new Promise<void>((r) => {
      release = r;
    });
    const context = saveContext({ writerToken: 5 }, 1);
    const body = context.body;
    const pending = worker().save({
      ...context,
      body: {
        channel: body.channel,
        metadata: body.metadata,
        declaredMaxBytes: body.declaredMaxBytes,
        next: async () => {
          await gate;
          return body.next();
        },
        discard: () => body.discard(),
      },
    });
    // A replacing open in the same worker, during the body read of the save.
    const old = worker();
    const reopened = await old.open({
      revision: 1,
      body: replayBody('job', META, await s.frames()),
      signal: new AbortController().signal,
      limitBytes: 4096,
    });
    expect(reopened.ok).toBe(true);
    release();
    expect((await readReply(await pending)).header).toMatchObject({ failure: 'lease-lost' });
    // The new session is still unbound: its first save binds its own token.
    expect((await save({ writerToken: 6 })).header.ok).toBe(true);
    expect((await save({ writerToken: 5 })).header).toMatchObject({ failure: 'lease-lost' });
  });
});

describe('save limits and faults', () => {
  test('the reply bound includes the fixed header', async () => {
    const { worker, save } = await session();
    const small = await worker().save(saveContext({}, 1, { limitBytes: SAVE_HEADER_BYTES - 1 }));
    expect(small).toEqual({ ok: false, reason: 'too-large' });
    // Room for the header only: the file does not fit, and the refusal still reaches the parent.
    const header = await readReply(
      await worker().save(saveContext({}, 1, { limitBytes: SAVE_HEADER_BYTES }))
    );
    expect(header.header).toMatchObject({ failure: 'too-large' });
    const whole = await save();
    if (!whole.header.ok) throw new Error('saved');
    const size = whole.header.bytes;
    // The file bound is the smaller of the command bound and the reply room after the header.
    expect((await save({ maxOutputBytes: size - 1 })).header).toMatchObject({
      failure: 'too-large',
    });
    expect((await save({}, { limitBytes: SAVE_HEADER_BYTES + size - 1 })).header).toMatchObject({
      failure: 'too-large',
    });
    const exact = await save({ maxOutputBytes: size }, { limitBytes: SAVE_HEADER_BYTES + size });
    expect(exact.header.ok).toBe(true);
    expect(exact.file.length).toBe(size);
  });

  test('a body that breaks the command layout is invalid, with no header', async () => {
    const { worker } = await session();
    const good = encodeSaveCommand({
      revision: 1,
      generation: GEN_HEX,
      writerToken: 7,
      maxOutputBytes: 1024,
      kind: 'plain',
      unattended: false,
      calculated: false,
    }) as Uint8Array;
    const short = good.subarray(0, SAVE_COMMAND_BYTES - 1);
    const long = new Uint8Array(SAVE_COMMAND_BYTES + 1);
    long.set(good);
    const bad = good.slice();
    bad[0] = 0;
    for (const body of [short, long, bad, new Uint8Array(0)])
      expect(await worker().save(saveContext({}, 1, { body }))).toEqual({
        ok: false,
        reason: 'invalid',
      });
    expect(worker().counters()).toMatchObject({ saveFaults: 4, ledgers: 0 });
  });

  test('a cancelled save gives no reply and keeps the session', async () => {
    const { worker, save } = await session();
    const abort = new AbortController();
    abort.abort();
    await expect(worker().save(saveContext({}, 1, { signal: abort.signal }))).rejects.toThrow(
      'cancelled'
    );
    expect((await save()).header.ok).toBe(true);
  });
});
