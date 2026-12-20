/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The production writer handlers driven through the real modules (server task 2.3): the journal
// over an in-memory region, the open stream encoder and decoder, the write and confirm codecs,
// the command processor and the writer. One small synthetic workbook from the fixture builder.
// Each test plays the supervisor order: prepare, journal, confirm; reboot from the replay.
import { describe, expect, test } from 'bun:test';
import { replayBody } from '../../supervisor/replay-body';
import { OPEN_SUMMARY_BYTES } from '../../workbook/protocol';
import { commandProcessor } from '../../workbook-command/worker';
import { OPEN_FRAME_HEADER_BYTES } from '../../workbook-wire/open';
import { type WriteReply, decodeWriteSelection } from '../../workbook-wire/write';
import { openWriter } from '../writer';
import {
  GEN_HEX,
  LIMITS,
  SHEET,
  Supervisor,
  book,
  cellSelection,
  command,
  concat,
  setA1,
  step,
} from './harness';

const num = (value: number) => ({ kind: 'number', value });
/** The stored cells of A1, B1 (`A1+1`, stored 2) and A2: [row, col, value, formula, stale]. */
const cells = (a1: number, stale: boolean) => [
  [0, 0, num(a1), false, false],
  [0, 1, num(2), true, stale],
  [1, 0, { kind: 'string', value: 'note' }, false, false],
];
const NO_BOOK = (revision: number) => ({ ok: false, refusal: 'no-workbook', revision }) as const;

function prepared(r: WriteReply | { kind: 'fault' }): Extract<WriteReply, { kind: 'prepared' }> {
  if (r.kind !== 'prepared') throw new Error(`expected prepared: ${JSON.stringify(r)}`);
  return r;
}

async function started() {
  const s = await Supervisor.create();
  const { reply, summary } = await s.boot();
  expect(reply.ok).toBe(true);
  return { s, summary };
}

describe('open from the journal', () => {
  test('opens the stored workbook with its facts and no evaluation', async () => {
    const { s, summary } = await started();
    expect(summary).toMatchObject({
      revision: 1,
      sheets: 1,
      workbookStale: false,
      staleSheets: 0,
      evaluations: 0,
      formulaCells: null,
    });
    expect(summary?.work.compressedBytes).toBe(book().byteLength);
    expect(await s.cells()).toEqual(cells(1, false));
  });

  test('any split of the stream gives the same summary', async () => {
    const { s, summary } = await started();
    for (const size of [1, 7, 4096, LIMITS.maxInputBytes]) {
      const again = await s.boot(size);
      expect(again.summary).toEqual(summary);
    }
  });

  test('a cut, changed or misdirected stream publishes nothing', async () => {
    const { s } = await started();
    const frames = await s.frames();
    const whole = concat(frames);
    const open = (bytes: Uint8Array, revision = 1) =>
      (s.worker as NonNullable<typeof s.worker>).open({
        revision,
        body: replayBody('job', new Uint8Array(28), [bytes]),
        signal: new AbortController().signal,
        limitBytes: OPEN_SUMMARY_BYTES,
      });
    const cut = whole.subarray(0, whole.length - 1);
    const body = whole.slice();
    // The first base frame body starts after the begin frame and its own header.
    const firstBase = (frames[0] as Uint8Array).length + OPEN_FRAME_HEADER_BYTES;
    body[firstBase] = (body[firstBase] as number) ^ 1;
    const end = whole.slice();
    end[whole.length - 1] = (end[whole.length - 1] as number) ^ 1;
    for (const [bytes, revision] of [
      [cut, 1],
      [body, 1],
      [end, 1],
      [whole, 2],
      [concat([whole, new Uint8Array(1)]), 1],
    ] as const) {
      expect(await open(bytes, revision)).toEqual({ ok: false, reason: 'invalid' });
      expect(await s.view(1)).toEqual(NO_BOOK(1));
    }
    expect((await open(whole)).ok).toBe(true);
    expect(await s.cells()).toEqual(cells(1, false));
  });

  test('a compound checkpoint opens with its receipt snapshot', async () => {
    const { s } = await started();
    await s.write(setA1(1, 1, 5));
    const second = prepared((await s.write(setA1(2, 2, 6))).reply);
    // A real processor replays the journal and gives the receipt snapshot and the image at 3.
    const w = openWriter(book(), 1);
    if (!w.ok) throw new Error(w.refusal);
    const p = commandProcessor(w.writer, GEN_HEX);
    if (p === null) throw new Error('processor');
    for await (const item of s.journal.replay())
      if (item.kind === 'command') expect(await p.replay(item.payload, item)).toBe(true);
    const snapshot = p.snapshot() as Uint8Array;
    const image = w.writer.checkpoint()?.bytes as Uint8Array;
    p.close();
    const prefix = new Uint8Array(8);
    new DataView(prefix.buffer).setUint32(4, snapshot.length);
    const compound = concat([prefix, snapshot, image]);
    const pieces: AsyncIterable<Uint8Array> = {
      async *[Symbol.asyncIterator]() {
        for (let at = 0; at < compound.length; at += 1000) yield compound.subarray(at, at + 1000);
      },
    };
    const cp = await s.journal.checkpoint({
      revision: 3,
      declaredBytes: compound.length,
      bytes: pieces,
    });
    expect(cp.kind).toBe('durable');
    // Test shortcut: `null` gives up the undo history older than the checkpoint, as a supervisor
    // may only do when the worker reports no retained entry.
    expect((await s.journal.promote(null, s.verifier())).kind).toBe('durable');
    s.bodyKind = 'compound';
    await s.crash();
    const { summary } = await s.boot();
    expect(summary).toMatchObject({ revision: 3, evaluations: 0 });
    expect(summary?.work.compressedBytes).toBe(image.byteLength);
    expect(await s.cells()).toEqual(cells(6, true));
    // The receipts come from the snapshot: the commands before the checkpoint are not replayed.
    expect(await s.prepare(setA1(2, 2, 6))).toEqual({ kind: 'duplicate', receipt: second.receipt });
    expect(await s.prepare(step('undo', 3, 3))).toMatchObject({
      kind: 'refused',
      storeCode: 'nothing-to-undo',
    });
    await s.write(setA1(3, 3, 7));
    await s.crash();
    expect((await s.boot()).summary?.revision).toBe(4);
    expect(await s.cells()).toEqual(cells(7, true));
    // The checkpoint body is not a plain package: as `xlsx` it does not open.
    s.bodyKind = 'xlsx';
    expect((await s.boot()).reply).toEqual({ ok: false, reason: 'invalid' });
  });
});

describe('write, journal and confirm', () => {
  test('a command is visible only after its durable confirm, and nothing is calculated', async () => {
    const { s, summary } = await started();
    const r = prepared(await s.prepare(setA1(1, 1, 5)));
    expect(r.receipt).toMatchObject({ requestId: 1, baseRevision: 1, revision: 2 });
    expect(r.change).toMatchObject({ cells: 1, history: 'added', stepRefused: null });
    expect(await s.cells(1)).toEqual(cells(1, false));
    expect(await s.view(2)).toMatchObject({ ok: false, refusal: 'stale-revision', revision: 1 });
    const j = await s.journalCommit(r);
    if (j.kind !== 'durable') throw new Error(j.kind);
    const { reply } = await s.confirm(1, j.sequence, 2);
    expect(reply).toMatchObject({
      kind: 'confirmed',
      requestId: 1,
      sequence: j.sequence,
      oldestSequence: j.sequence,
    });
    // The formula keeps its stored value and is marked stale (`CT_CalcPr`, 18.2.2).
    expect(reply?.kind === 'confirmed' && reply.summary).toMatchObject({
      revision: 2,
      workbookStale: true,
      staleSheets: 1,
      evaluations: 0,
      work: summary?.work,
    });
    expect(await s.cells(2)).toEqual(cells(5, true));
  });

  test('the generation binds every command', async () => {
    const { s } = await started();
    const other = command(1, 1, { kind: 'undo' }, 'f'.repeat(32));
    expect(await s.prepare(other)).toMatchObject({ kind: 'refused', code: 'stale-generation' });
    expect(prepared(await s.prepare(setA1(1, 1, 5))).receipt.requestId).toBe(1);
  });

  test('stale, gapped, reused and malformed commands are refused with the revision', async () => {
    const { s } = await started();
    await s.write(setA1(1, 1, 5));
    const refused = async (cmd: Uint8Array, code: string) =>
      expect(await s.prepare(cmd)).toMatchObject({ kind: 'refused', code, revision: 2 });
    await refused(setA1(2, 1, 6), 'stale-revision');
    await refused(setA1(4, 2, 6), 'request-gap');
    await refused(setA1(1, 1, 6), 'request-reused');
    await refused(new TextEncoder().encode('{"protocol":1}'), 'malformed');
    await refused(step('redo', 2, 2), 'store-refused');
    expect(await s.cells()).toEqual(cells(5, true));
    expect(s.journal.state.revision).toBe(2);
  });

  test('a no-op keeps the revision through the journal and the confirm', async () => {
    const { s } = await started();
    const done = await s.write(setA1(1, 1, 1));
    expect(prepared(done.reply).receipt).toMatchObject({ outcome: 'no-op', revision: 1 });
    expect(done.journal).toMatchObject({ kind: 'durable', revision: 1 });
    expect(done.confirm).toMatchObject({ kind: 'confirmed', summary: { revision: 1 } });
    expect(await s.cells(1)).toEqual(cells(1, false));
    await s.crash();
    expect((await s.boot()).summary?.revision).toBe(1);
    expect(prepared(await s.prepare(setA1(2, 1, 3))).receipt.revision).toBe(2);
  });

  test('undo and redo move through the history, with selections, and survive a reboot', async () => {
    const { s } = await started();
    const sel = cellSelection(0, 0);
    await s.write(setA1(1, 1, 5, { selectionBefore: sel, selectionAfter: sel }));
    const undo = prepared((await s.write(step('undo', 2, 2))).reply);
    expect(undo.change.history).toBe('moved');
    expect(decodeWriteSelection(undo.selection as Uint8Array)).toMatchObject({ sheet: SHEET });
    expect(await s.cells(3)).toEqual(cells(1, true));
    await s.crash();
    expect((await s.boot()).summary?.revision).toBe(3);
    expect(await s.cells(3)).toEqual(cells(1, true));
    const redo = prepared((await s.write(step('redo', 3, 3))).reply);
    expect(redo.receipt.revision).toBe(4);
    expect(await s.cells(4)).toEqual(cells(5, true));
    await s.crash();
    await s.boot();
    expect(await s.prepare(step('redo', 4, 4))).toMatchObject({
      kind: 'refused',
      code: 'store-refused',
      storeCode: 'nothing-to-redo',
      revision: 4,
    });
    await s.write(step('undo', 4, 4));
    expect(await s.cells(5)).toEqual(cells(1, true));
  });
});

describe('reboots and retries', () => {
  test('after a confirm, the replay restores the revision and a retry is a duplicate', async () => {
    const { s } = await started();
    const first = prepared((await s.write(setA1(1, 1, 5))).reply);
    await s.crash();
    expect((await s.boot()).summary?.revision).toBe(2);
    expect(await s.cells()).toEqual(cells(5, true));
    const again = await s.prepare(setA1(1, 1, 5));
    expect(again).toEqual({ kind: 'duplicate', receipt: first.receipt });
    const digest = Uint8Array.from(Buffer.from(first.receipt.contentDigest, 'hex'));
    expect(s.journal.lookup(1, digest)).toEqual({ kind: 'duplicate', revision: 2 });
    expect(prepared(await s.prepare(setA1(2, 2, 6))).receipt.revision).toBe(3);
  });

  test('before the journal record, a reboot forgets the command and the retry prepares again', async () => {
    const { s } = await started();
    prepared(await s.prepare(setA1(1, 1, 5)));
    await s.crash();
    expect((await s.boot()).summary?.revision).toBe(1);
    expect(await s.cells()).toEqual(cells(1, false));
    const retry = await s.write(setA1(1, 1, 5));
    expect(retry.confirm).toMatchObject({ kind: 'confirmed', summary: { revision: 2 } });
  });

  test('after the journal record but before the confirm, the reboot keeps it and the retry is a duplicate', async () => {
    const { s } = await started();
    const r = prepared(await s.prepare(setA1(1, 1, 5)));
    expect((await s.journalCommit(r)).kind).toBe('durable');
    await s.crash();
    expect((await s.boot()).summary?.revision).toBe(2);
    expect(await s.cells()).toEqual(cells(5, true));
    expect(await s.prepare(setA1(1, 1, 5))).toEqual({ kind: 'duplicate', receipt: r.receipt });
  });

  test('a refused confirm drops the session; the reboot recovers the durable state', async () => {
    for (const [requestId, revision, code] of [
      [9, 2, 'request-mismatch'],
      [1, 3, 'revision'],
    ] as const) {
      const { s } = await started();
      const r = prepared(await s.prepare(setA1(1, 1, 5)));
      const j = await s.journalCommit(r);
      if (j.kind !== 'durable') throw new Error(j.kind);
      expect((await s.confirm(requestId, j.sequence, revision)).reply).toEqual({
        kind: 'refused',
        code,
        revision: 1,
      });
      expect(await s.view(1)).toEqual(NO_BOOK(1));
      expect((await s.boot()).summary?.revision).toBe(2);
      expect(await s.cells()).toEqual(cells(5, true));
    }
  });

  test('a confirm with nothing held is refused and drops the session', async () => {
    const { s } = await started();
    expect((await s.confirm(1, 9, 1)).reply).toEqual({
      kind: 'refused',
      code: 'not-pending',
      revision: 1,
    });
    expect(await s.view(1)).toEqual(NO_BOOK(1));
  });
});
