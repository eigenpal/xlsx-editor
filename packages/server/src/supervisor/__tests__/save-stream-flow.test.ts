/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// A save from the worker reply to the host (server task 2.4), in process. The writer handler, the
// journal, the save copy, the save codec, the residency save slot and the delivery are real. The
// workbook is the small synthetic quantity workbook. The reply goes through fixture transport
// pages that split the fixed header and mix it with the file. `active` is the fence: the signal,
// the resident incarnation and the lease. No worker process and no transport connection run.
import { createHash } from 'node:crypto';
import { describe, expect, test } from 'bun:test';
import { harness, key } from '../../residency/__tests__/doubles';
import type { RegionAccess } from '../../residency/storage-ledger';
import { createManualClock } from '../../transport/clock';
import type { BodyRead, IncomingBody, Page } from '../../transport/incoming';
import type { ResultLedger } from '../../workbook-results/ledger';
import { quantityBook, totals } from '../../workbook-results/__tests__/results-fixtures';
import type { SuppliedResult } from '../../workbook-results/types';
import { openWorkbookSnapshot } from '../../workbook-source/snapshot';
import { SAVE_HEADER_BYTES, encodeSaveCommand } from '../../workbook-wire/save';
import type { SaveCommand, SaveHeader, SavedHeader } from '../../workbook-wire/save-types';
import type { WriterHandlers } from '../../workbook-writer/handlers';
import { GEN_HEX, Supervisor, command } from '../../workbook-writer/__tests__/harness';
import { openForSave } from '../../workbook-writer/__tests__/open-for-save';
import type { SaveHandlerReply } from '../capsule';
import { replayBody } from '../replay-body';
import { deliverCopy } from '../save-delivery';
import { receiveSave } from '../save-stream';

/** A transport page size that splits the fixed header and mixes its end with the file. */
const PAGE = 1000;
const SLOT = 32 * 1024;
const TIMEOUT = 5_000;
const META = new Uint8Array(28);
const sha = (b: Uint8Array) => createHash('sha256').update(b).digest('hex');
const tick = () => new Promise<void>((resolve) => setImmediate(resolve));

function concat(parts: readonly Uint8Array[]): Uint8Array {
  const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0));
  let at = 0;
  for (const p of parts) {
    out.set(p, at);
    at += p.length;
  }
  return out;
}

/** The whole reply body of the worker, and the bound that it declared. */
async function replyBytes(reply: SaveHandlerReply) {
  if (!reply.ok) throw new Error(`save fault: ${reply.reason}`);
  const body = reply.body;
  if (body instanceof Uint8Array) return { bytes: body.slice(), declared: body.length };
  const parts: Uint8Array[] = [];
  for await (const chunk of body.chunks) parts.push(chunk.slice());
  return { bytes: concat(parts), declared: body.maxBytes };
}

/** Fixture transport pages over `bytes`. `onRead` runs before each read: a fault control. */
function pagedBody(bytes: Uint8Array, declared: number, onRead?: (n: number) => void) {
  const state = { reads: 0, lent: 0, released: 0, discards: 0 };
  let at = 0;
  const body: IncomingBody = {
    channel: 'job',
    metadata: new Uint8Array(0),
    declaredMaxBytes: declared,
    next: async (): Promise<BodyRead> => {
      state.reads++;
      onRead?.(state.reads);
      await tick();
      if (at >= bytes.length) return { kind: 'end' };
      let data: Uint8Array | null = bytes.slice(at, Math.min(bytes.length, at + PAGE));
      at += data.length;
      state.lent++;
      const page: Page = {
        get bytes() {
          if (data === null) throw new RangeError('released');
          return data;
        },
        length: data.length,
        release() {
          if (data === null) return false;
          data = null;
          state.released++;
          return true;
        },
      };
      return { kind: 'page', page };
    },
    discard: () => {
      state.discards++;
    },
  };
  return { body, state };
}

/** A booted writer session over the quantity workbook, with each new ledger in `ledgers`. */
async function session() {
  const s = await Supervisor.create(quantityBook());
  const ledgers: ResultLedger[] = [];
  const { sheets } = await openForSave(s, { ledgerMade: (ledger) => ledgers.push(ledger) });
  const worker = () => s.worker as WriterHandlers;
  const reply = async (cmd: Partial<SaveCommand> = {}) => {
    const full: SaveCommand = {
      revision: s.revision,
      generation: GEN_HEX,
      writerToken: 7,
      maxOutputBytes: SLOT,
      kind: 'plain',
      unattended: false,
      calculated: false,
      ...cmd,
    };
    const body = encodeSaveCommand(full);
    if (body === null) throw new Error('command');
    return replyBytes(
      await worker().save({
        revision: s.revision,
        body: replayBody('job', META, [body]),
        signal: new AbortController().signal,
        limitBytes: SAVE_HEADER_BYTES + SLOT,
      })
    );
  };
  const edit = async (value: number) => {
    const id = s.revision;
    const edited = await s.write(
      command(id, id, {
        kind: 'edit',
        ops: [{ op: 'setCellValue', sheet: 'Inputs', ref: 'A3', value: { type: 'number', value } }],
      })
    );
    expect(edited.confirm).toMatchObject({ kind: 'confirmed' });
  };
  return { s, sheets, ledgers, reply, edit };
}

/** A resident owner that holds the save slot, and the fence of its save. */
async function slot() {
  const h = harness({ saveSlotBytes: SLOT, totalStorageBytes: 48 * 1024 });
  const owner = key(1);
  const activated = await h.manager.activate(owner);
  if (!activated.ok) throw new Error(activated.reason);
  const acquired = await h.manager.acquireSave(owner.session, SLOT);
  if (!acquired.ok) throw new Error(acquired.reason);
  const lease = acquired.value;
  const abort = new AbortController();
  const fence = { incarnation: 1, seen: 1 };
  /** The fence: the request is live, the incarnation is the same and the lease is held. */
  const active = () =>
    !abort.signal.aborted && fence.incarnation === fence.seen && !lease.access.revoked;
  const saving = () => h.manager.inspect(owner.session)?.saving;
  const loseWorker = () =>
    h.manager.reportWorkerLost(owner.session, {
      launch: h.hooks.launchOf(owner.session),
      reclaimed: true,
      revision: 1,
    });
  return { h, owner, lease, abort, fence, active, saving, loseWorker };
}

/** Takes one reply into the slot through the fixture pages. */
async function take(
  r: { bytes: Uint8Array; declared: number },
  t: Awaited<ReturnType<typeof slot>>,
  revision: number,
  sheets: number,
  options: { access?: RegionAccess; onRead?: (n: number) => void } = {}
) {
  const paged = pagedBody(r.bytes, r.declared, options.onRead);
  const header = await receiveSave(
    paged.body,
    options.access ?? t.lease.access,
    revision,
    t.lease.outputBoundBytes,
    sheets,
    t.h.profile.ioChunkBytes,
    t.active
  );
  // Every lent page is released, and the body is discarded only when it did not end.
  expect(paged.state.released).toBe(paged.state.lent);
  return { header, state: paged.state };
}

/** Delivers the slot under a grant and a manual clock, and gives the bytes or the fixed code. */
async function deliver(
  t: Awaited<ReturnType<typeof slot>>,
  header: SavedHeader,
  grant: { allow: boolean },
  onChunk?: (n: number) => void
) {
  const ends: boolean[] = [];
  const d = deliverCopy({
    lease: t.lease,
    header,
    ioChunkBytes: t.h.profile.ioChunkBytes,
    signal: t.abort.signal,
    clock: createManualClock(),
    timeoutMs: TIMEOUT,
    allowed: () => grant.allow,
    ended: (released) => {
      ends.push(released);
    },
  });
  const parts: Uint8Array[] = [];
  let code: string | null = null;
  try {
    for await (const chunk of d.chunks) {
      parts.push(chunk);
      onChunk?.(parts.length);
    }
  } catch (e) {
    code = (e as Error).message;
  }
  return { bytes: concat(parts), code, ends };
}

/** `results` with B1 of `Totals` unsupported. */
function withUnsupported(results: SuppliedResult[]): SuppliedResult[] {
  const out = [...results];
  out[0] = { ...out[0]!, result: { kind: 'unsupported', reason: 'function-not-calculated' } };
  return out;
}

function publish(ledger: ResultLedger, results: SuppliedResult[]): void {
  expect(ledger.request().ok).toBe(true);
  const begun = ledger.begin();
  if (!begun.ok) throw new Error(begun.code);
  expect(ledger.stage(begun.ticket, results).ok).toBe(true);
  expect(ledger.publish(begun.ticket).ok).toBe(true);
}

const saved = (h: SaveHeader | null): SavedHeader => {
  if (h === null || !h.ok) throw new Error('saved header expected');
  return h;
};

describe('a save from the worker reply to the host', () => {
  test('an unchanged session: the exact file reaches the host, and the slot is zeroed', async () => {
    const w = await session();
    const r = await w.reply();
    const t = await slot();
    const { header } = await take(r, t, 1, w.sheets);
    const h = saved(header);
    expect(h).toMatchObject({ revision: 1, caches: 'none', listed: [] });
    const file = r.bytes.subarray(SAVE_HEADER_BYTES);
    // The reply splits the header across pages, and its last header page holds file bytes.
    expect(SAVE_HEADER_BYTES % PAGE).not.toBe(0);
    expect(t.lease.access.size).toBe(file.length);
    const got = await deliver(t, h, { allow: true });
    expect(got.code).toBeNull();
    expect(got.ends).toEqual([true]);
    expect(sha(got.bytes)).toBe(h.sha256);
    expect(got.bytes).toEqual(file);
    expect(openWorkbookSnapshot(got.bytes).ok).toBe(true);
    expect(t.saving()).toBe(false);
    expect(
      t.h.store.regionIsZero(t.h.store.layout.regions.findIndex((x) => x.kind === 'save'))
    ).toBe(true);
    // The next save receives the slot.
    expect((await t.h.manager.acquireSave(t.owner.session, SLOT)).ok).toBe(true);
  });

  test('published results with an unsupported cell: the position and the file reach the host', async () => {
    const w = await session();
    await w.edit(4);
    await w.reply();
    publish(w.ledgers[0]!, withUnsupported(totals(9)));
    const r = await w.reply();
    const t = await slot();
    const h = saved((await take(r, t, 2, w.sheets)).header);
    expect(h).toMatchObject({
      revision: 2,
      caches: 'current',
      incomplete: true,
      unresolved: 1,
      listed: [{ sheet: 1, row: 0, col: 1, reason: 'function-not-calculated' }],
    });
    const got = await deliver(t, h, { allow: true });
    expect(got.bytes).toEqual(r.bytes.subarray(SAVE_HEADER_BYTES));
    expect(openWorkbookSnapshot(got.bytes).ok).toBe(true);
    // A session summary with fewer sheets than the listed position is a broken reply.
    const narrow = await slot();
    expect((await take(r, narrow, 2, 1)).header).toBeNull();
    expect(narrow.lease.access.size).toBe(0);
  });

  test('an attended stale save keeps the caches and reaches the host', async () => {
    const w = await session();
    await w.edit(4);
    const r = await w.reply({ kind: 'stale-save' });
    const t = await slot();
    const h = saved((await take(r, t, 2, w.sheets)).header);
    expect(h).toMatchObject({ caches: 'kept', incomplete: true, unresolved: null });
    const got = await deliver(t, h, { allow: true });
    expect(got.bytes).toEqual(r.bytes.subarray(SAVE_HEADER_BYTES));
  });

  test('worker refusals: the header only, with its offers, and nothing in the slot', async () => {
    const w = await session();
    await w.edit(4);
    const cases: [Partial<SaveCommand>, number, SaveHeader][] = [
      [
        {},
        2,
        {
          ok: false,
          revision: 2,
          failure: 'calculation-required',
          offers: ['calculate-and-save', 'stale-save'],
        },
      ],
      [
        { kind: 'stale-save', unattended: true },
        2,
        { ok: false, revision: 2, failure: 'unattended-stale', offers: [] },
      ],
      // An older command revision: the worker states its committed revision.
      [{ revision: 1 }, 1, { ok: false, revision: 2, failure: 'stale-revision', offers: [] }],
      // Another writer token after the first save bound this one: lease-lost.
      [{ writerToken: 8 }, 2, { ok: false, revision: 2, failure: 'lease-lost', offers: [] }],
    ];
    for (const [cmd, revision, expected] of cases) {
      const r = await w.reply(cmd);
      expect(r.bytes.length).toBe(SAVE_HEADER_BYTES);
      const t = await slot();
      const { header, state } = await take(r, t, revision, w.sheets);
      expect(header).toEqual(expected);
      expect(state.discards).toBe(0);
      expect(t.lease.access.size).toBe(0);
      expect((await t.lease.release()).ok).toBe(true);
      expect(t.saving()).toBe(false);
    }
  });

  test('a cancellation during the reply: no header, the pages released, the slot freed', async () => {
    const w = await session();
    const r = await w.reply();
    const t = await slot();
    const { header, state } = await take(r, t, 1, w.sheets, {
      onRead: (n) => {
        if (n === 6) t.abort.abort();
      },
    });
    expect(header).toBeNull();
    expect(state.discards).toBe(1);
    expect(state.reads).toBe(6);
    expect((await t.lease.release()).ok).toBe(true);
    expect(t.saving()).toBe(false);
  });

  test('a worker loss during the reply revokes the slot: no header, and no later write', async () => {
    const w = await session();
    const r = await w.reply();
    const t = await slot();
    let lost: Promise<unknown> | null = null;
    const { header, state } = await take(r, t, 1, w.sheets, {
      onRead: (n) => {
        if (n === 6) lost = t.loseWorker();
      },
    });
    expect(header).toBeNull();
    expect(state.discards).toBe(1);
    expect(await lost).toMatchObject({ ok: true });
    expect(t.lease.access.revoked).toBe(true);
    expect((await t.lease.release()).ok).toBe(false);
  });

  test('a new incarnation after the sync fails the fence: no header reaches the caller', async () => {
    const w = await session();
    const r = await w.reply();
    const t = await slot();
    const real = t.lease.access;
    const access: RegionAccess = {
      get kind() {
        return real.kind;
      },
      get capacity() {
        return real.capacity;
      },
      get size() {
        return real.size;
      },
      get revoked() {
        return real.revoked;
      },
      append: (b) => real.append(b),
      read: (o, n) => real.read(o, n),
      sync: async () => {
        const synced = await real.sync();
        t.fence.incarnation++;
        return synced;
      },
    };
    expect((await take(r, t, 1, w.sheets, { access })).header).toBeNull();
    expect((await t.lease.release()).ok).toBe(true);
  });

  test('a later command revision or a smaller output bound is a broken reply', async () => {
    const w = await session();
    const r = await w.reply();
    const t = await slot();
    expect((await take(r, t, 2, w.sheets)).header).toBeNull();
    expect(t.lease.access.size).toBe(0);
    const file = r.bytes.length - SAVE_HEADER_BYTES;
    const small = harness({ saveSlotBytes: SLOT, totalStorageBytes: 48 * 1024 });
    expect((await small.manager.activate(key(2))).ok).toBe(true);
    const lease = await small.manager.acquireSave(key(2).session, file - 1);
    if (!lease.ok) throw new Error(lease.reason);
    const paged = pagedBody(r.bytes, r.declared);
    const header = await receiveSave(
      paged.body,
      lease.value.access,
      1,
      lease.value.outputBoundBytes,
      w.sheets,
      small.profile.ioChunkBytes,
      () => true
    );
    expect(header).toBeNull();
    // The declared body is above the header plus the bound: nothing is read.
    expect(paged.state.reads).toBe(0);
    expect(lease.value.access.size).toBe(0);
  });

  test('delivery grants: a revocation or an abort during delivery withholds the file', async () => {
    const w = await session();
    const r = await w.reply();
    const file = r.bytes.subarray(SAVE_HEADER_BYTES);
    for (const stop of ['revoked', 'aborted'] as const) {
      const t = await slot();
      const h = saved((await take(r, t, 1, w.sheets)).header);
      const grant = { allow: true };
      const got = await deliver(t, h, grant, (n) => {
        if (n !== 1) return;
        if (stop === 'revoked') grant.allow = false;
        else t.abort.abort();
      });
      expect(got.code).toBe(stop);
      expect(got.bytes.length).toBeLessThan(file.length);
      expect(got.ends).toEqual([true]);
      expect(t.saving()).toBe(false);
    }
    // A grant that is gone before the first chunk gives no byte.
    const t = await slot();
    const h = saved((await take(r, t, 1, w.sheets)).header);
    const got = await deliver(t, h, { allow: false });
    expect(got).toMatchObject({ code: 'revoked', ends: [true] });
    expect(got.bytes.length).toBe(0);
  });
});
