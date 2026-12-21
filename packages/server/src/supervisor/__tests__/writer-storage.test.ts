/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The durable storage registry of writable sessions under the real residency manager: create and
// adoption, edits through one reused lease, eviction and restore, recovery after an `unknown`
// outcome, fences per launch, and read-only handoffs. In-process hooks with synthetic bytes; no
// worker, process or transport.
import { createHash } from 'node:crypto';
import { describe, expect, test } from 'bun:test';
import { commandPayload, encodeFrame } from '../../journal/frame';
import type {
  CheckpointContext,
  CheckpointOutcome,
  HandoffContext,
  HandoffOutcome,
  LaunchContext,
  LaunchOutcome,
  ResidencyHooks,
} from '../../residency/hooks';
import { ResidencyManager } from '../../residency/manager';
import { layoutFor } from '../../residency/region-store';
import { type RegionAccess, StorageLedger } from '../../residency/storage-ledger';
import { MemoryRegionStore } from '../../residency/__tests__/doubles';
import { type SupervisorLimits, resolveSupervisorLimits } from '../limits';
import { WriterStorage } from '../writer-storage';
import { TINY } from './fakes';

class FaultStore extends MemoryRegionStore {
  failNextSync = false;
  override async sync(): Promise<void> {
    if (this.failNextSync) {
      this.failNextSync = false;
      throw new Error('injected sync failure');
    }
    return super.sync();
  }
}

function limits(): SupervisorLimits {
  const r = resolveSupervisorLimits({
    ...TINY,
    residency: {
      ...TINY.residency,
      activeStorageBytes: 8192,
      idleStorageBytes: 4096,
      ioChunkBytes: 512,
      totalStorageBytes: 36864,
    },
  });
  if (!r.ok) throw new Error(r.reason);
  return r.value;
}

const KEY = { tenant: 71, workbook: 72, session: 73 };
const GENERATION = new Uint8Array(16).map((_, i) => 0xa0 + i);

function bytesOf(n: number, seed: number): Uint8Array {
  const out = new Uint8Array(n);
  let x = seed;
  for (let i = 0; i < n; i++) out[i] = (x = (x * 1103515245 + 12345) >>> 0) >>> 24;
  return out;
}

const UPLOAD = bytesOf(1500, 3);

function upload(bytes = UPLOAD) {
  return {
    declaredBytes: bytes.byteLength,
    bytes: (async function* () {
      for (let at = 0; at < bytes.byteLength; at += 700) yield bytes.slice(at, at + 700);
    })(),
  };
}

const digest = (text: string) => new Uint8Array(createHash('sha256').update(text).digest());

function cmd(id: number, revision: number, writerToken: number, text = `op-${id}`) {
  return {
    requestId: id,
    contentDigest: digest(text),
    revision,
    writerToken,
    payload: new TextEncoder().encode(text),
  };
}

/** The parent's hooks, reduced to the storage calls. */
class Hooks implements ResidencyHooks {
  ws: WriterStorage;
  launch_ = 0;
  failRestored = false;
  initial = UPLOAD;
  readonly launches: string[] = [];
  readonly handoffs: CheckpointOutcome[] = [];

  constructor(ws: WriterStorage) {
    this.ws = ws;
  }

  async launch(c: LaunchContext): Promise<LaunchOutcome> {
    this.launch_ = c.launch;
    let ok: boolean;
    if (c.mode === 'new') {
      const made = await this.ws.create(c, GENERATION, upload(this.initial));
      ok =
        made !== null && c.adoptInput !== undefined && (await c.adoptInput(made.record)) === null;
    } else {
      ok = (await this.ws.restore(c)) !== null;
    }
    this.launches.push(`${c.mode}:${ok ? 'ok' : 'failed'}`);
    if (this.failRestored && c.mode === 'restore') return { kind: 'failed', reclaimed: true };
    return ok ? { kind: 'launched', isolationVerified: true } : { kind: 'failed', reclaimed: true };
  }

  checkpoint(c: CheckpointContext): Promise<CheckpointOutcome> {
    return this.ws.checkpoint(c);
  }

  async exit() {
    return { kind: 'reclaimed' } as const;
  }

  async handoff(c: HandoffContext): Promise<HandoffOutcome> {
    const out = await this.ws.handoff(c);
    this.handoffs.push(out);
    return out.kind === 'durable' ? { kind: 'handed-off' } : { kind: 'refused' };
  }
}

function setup() {
  const l = limits();
  const store = new FaultStore(layoutFor(l.residency));
  const ledger = new StorageLedger(store, l.residency.ioChunkBytes);
  const ws = new WriterStorage(ledger, l);
  const hooks = new Hooks(ws);
  const manager = new ResidencyManager({ profile: l.residency, ledger, hooks, now: () => 0 });
  const leases: RegionAccess[] = [];
  const open = () => {
    const r = manager.openStorage(KEY.session);
    if (!r.ok) return null;
    leases.push(r.value);
    return r.value;
  };
  const active = () => hooks.ws.active(KEY.session, hooks.launch_, open);
  return { l, store, ledger, ws, hooks, manager, leases, open, active };
}

async function journalOf(h: ReturnType<typeof setup>) {
  const s = await h.active();
  if (s === null) throw new Error('no journal');
  return s;
}

describe('writer storage under residency', () => {
  test('create, edits on one lease, eviction, restore without a scan, and fences', async () => {
    const h = setup();
    expect((await h.manager.activate(KEY)).ok).toBe(true);
    const first = h.hooks.launch_;
    let s = await journalOf(h);
    expect(s.replayInfo()).toMatchObject({
      generation: Buffer.from(GENERATION).toString('hex'),
      revision: 1,
      writerToken: first,
      base: { origin: 'upload', bodyBytes: UPLOAD.byteLength },
    });
    for (let id = 1; id <= 3; id++) {
      s = await journalOf(h);
      expect((await s.journal.commit(cmd(id, id + 1, first))).kind).toBe('durable');
    }
    expect(h.ws.counters().leasesOpened).toBe(1);
    expect(h.leases.length).toBe(1);
    // A whole-journal record seals the journal; the next edit binds the same lease again.
    expect((await s.checkpointOutcome(h.l.residency.idleStorageBytes)).kind).toBe('durable');
    s = await journalOf(h);
    expect(h.ws.counters()).toMatchObject({ leasesOpened: 1, rebinds: 2 });
    expect(h.leases.length).toBe(1);

    expect((await h.manager.evict(KEY.session)).ok).toBe(true);
    expect(await h.ws.active(KEY.session, first, h.open)).toBeNull();
    expect((await h.manager.activate(KEY)).ok).toBe(true);
    const second = h.hooks.launch_;
    expect(h.hooks.launches).toEqual(['new:ok', 'restore:ok']);
    // The stale launch gets nothing; the new one is fenced.
    expect(await h.ws.active(KEY.session, first, h.open)).toBeNull();
    s = await journalOf(h);
    expect(s.replayInfo().writerToken).toBe(second);
    expect(await s.journal.commit(cmd(4, 5, first))).toEqual({
      kind: 'refused',
      reason: 'stale-writer',
    });
    expect(await s.journal.commit(cmd(3, 4, second))).toEqual({ kind: 'duplicate', revision: 4 });
    expect((await s.journal.commit(cmd(4, 5, second))).kind).toBe('durable');
    expect(h.ws.counters()).toMatchObject({ created: 1, restored: 1, fences: 1 });
  });

  test('an unknown outcome closes the journal; recovery scans, fences, and the retry applies once', async () => {
    const h = setup();
    await h.manager.activate(KEY);
    const first = h.hooks.launch_;
    const s = await journalOf(h);
    await s.journal.commit(cmd(1, 2, first));
    h.store.failNextSync = true;
    expect(await s.journal.commit(cmd(2, 3, first))).toEqual({ kind: 'unknown' });
    expect(await h.ws.active(KEY.session, first, h.open)).toBeNull();
    // The parent ends the worker: residency revokes every lease, then recovers.
    await h.manager.reportWorkerLost(KEY.session, { launch: first, reclaimed: true });
    expect((await h.manager.activate(KEY)).ok).toBe(true);
    expect(h.hooks.launches).toEqual(['new:ok', 'recover:ok']);
    const second = h.hooks.launch_;
    const r = await journalOf(h);
    expect(r.replayInfo()).toMatchObject({ revision: 2, writerToken: second });
    expect(r.journal.lookup(2, digest('op-2'))).toEqual({ kind: 'new' });
    expect((await r.journal.commit(cmd(2, 3, second))).kind).toBe('durable');
    expect(await r.journal.commit(cmd(2, 3, second))).toEqual({ kind: 'duplicate', revision: 3 });
    expect(h.ws.counters().recovered).toBe(1);
  });

  test('a restore from idle storage without an entry scans and checks the stored record', async () => {
    const h = setup();
    await h.manager.activate(KEY);
    const s = await journalOf(h);
    await s.journal.commit(cmd(1, 2, h.hooks.launch_));
    await h.manager.evict(KEY.session);
    // A new registry object (no entry): the copied region must match the record.
    h.hooks.ws = new WriterStorage(h.ledger, h.l);
    expect((await h.manager.activate(KEY)).ok).toBe(true);
    const r = await journalOf(h);
    expect(r.replayInfo()).toMatchObject({ revision: 2, writerToken: h.hooks.launch_ });
    expect(r.journal.lookup(1, digest('op-1'))).toEqual({ kind: 'duplicate', revision: 2 });
  });

  test('handoff reads the region that holds the state, active or idle, and writes nothing', async () => {
    for (const evictFirst of [false, true]) {
      const h = setup();
      await h.manager.activate(KEY);
      const s = await journalOf(h);
      await s.journal.commit(cmd(1, 2, h.hooks.launch_));
      const bytes = s.replayInfo().durableBytes;
      const sha = s.durableDigest();
      if (evictFirst) expect((await h.manager.evict(KEY.session)).ok).toBe(true);
      const written = h.ledger.counters().bytesWritten;
      expect((await h.manager.close(KEY.session)).ok).toBe(true);
      expect(h.ledger.counters().bytesWritten).toBe(written);
      expect(h.hooks.handoffs).toEqual([
        {
          kind: 'durable',
          revision: 2,
          replayBoundary: 1,
          extent: { offset: 0, length: bytes },
          sha256: sha as string,
        },
      ]);
      h.ws.forget(KEY.session);
    }
  });

  test('handoff after an abnormal end takes the durable frames that the region holds', async () => {
    const h = setup();
    await h.manager.activate(KEY);
    const launch = h.hooks.launch_;
    const s = await journalOf(h);
    await s.journal.commit(cmd(1, 2, launch));
    const info = s.replayInfo();
    // A frame that reached storage without an answer, then half of another one (a torn write).
    const lease = h.leases[0];
    const frame = encodeFrame(
      'command',
      info.sequence + 1,
      3,
      launch,
      commandPayload(2, digest('op-2'), new TextEncoder().encode('op-2'))
    );
    expect((await lease.append(frame)).ok).toBe(true);
    const durableEnd = info.durableBytes + frame.byteLength;
    expect((await lease.append(frame.subarray(0, 30))).ok).toBe(true);
    await h.manager.reportWorkerLost(KEY.session, { launch, reclaimed: true });
    expect((await h.manager.close(KEY.session)).ok).toBe(true);
    const out = h.hooks.handoffs[0];
    expect(out).toMatchObject({
      kind: 'durable',
      revision: 3,
      extent: { offset: 0, length: durableEnd },
    });
  });

  for (const action of ['recover', 'handoff'] as const) {
    for (const changed of [true, false]) {
      test(`${action} keeps the entire acknowledged extent, last byte changed: ${changed}`, async () => {
        const h = setup();
        expect((await h.manager.activate(KEY)).ok).toBe(true);
        const first = h.hooks.launch_;
        const s = await journalOf(h);
        expect((await s.journal.commit(cmd(1, 2, first))).kind).toBe('durable');
        const end = s.replayInfo().durableBytes;
        const region = h.store.layout.regions.find((r) => r.kind === 'active')!;
        const last = region.start + end - 1;
        const stored = h.store.bytes[last]!;
        if (changed) h.store.bytes[last] = stored ^ 1;
        if (action === 'recover') {
          await h.manager.reportWorkerLost(KEY.session, { launch: first, reclaimed: true });
          const activated = await h.manager.activate(KEY);
          expect(activated.ok).toBe(!changed);
          if (activated.ok) {
            const reopened = await journalOf(h);
            expect(reopened.journal.lookup(1, digest('op-1'))).toEqual({
              kind: 'duplicate',
              revision: 2,
            });
          }
        }
        expect((await h.manager.close(KEY.session)).ok).toBe(!changed);
        if (changed) {
          expect(h.hooks.handoffs).toEqual([{ kind: 'failed' }]);
          // Restoring that byte must suffice. A failed check cannot truncate the command.
          h.store.bytes[last] = stored;
          expect((await h.manager.close(KEY.session)).ok).toBe(true);
        }
        expect(h.hooks.handoffs.at(-1)).toMatchObject({ kind: 'durable', revision: 2 });
      });
    }
  }

  test('a complete replacement frame at the same revision cannot replace a durable receipt', async () => {
    const h = setup();
    await h.manager.activate(KEY);
    const first = h.hooks.launch_;
    const s = await journalOf(h);
    const start = s.replayInfo().durableBytes;
    await s.journal.commit(cmd(1, 2, first));
    const replacement = encodeFrame(
      'command',
      s.replayInfo().sequence,
      2,
      first,
      commandPayload(1, digest('op-9'), new TextEncoder().encode('op-9'))
    );
    expect(start + replacement.length).toBe(s.replayInfo().durableBytes);
    const region = h.store.layout.regions.find((r) => r.kind === 'active')!;
    h.store.bytes.set(replacement, region.start + start);
    await h.manager.reportWorkerLost(KEY.session, { launch: first, reclaimed: true });
    expect((await h.manager.activate(KEY)).ok).toBe(false);
    expect((await h.manager.close(KEY.session)).ok).toBe(false);
  });

  for (const retry of [true, false]) {
    test(`an idle checkpoint survives two failed launches after fencing, retry: ${retry}`, async () => {
      const h = setup();
      await h.manager.activate(KEY);
      const s = await journalOf(h);
      expect((await s.journal.commit(cmd(1, 2, h.hooks.launch_))).kind).toBe('durable');
      expect((await h.manager.evict(KEY.session)).ok).toBe(true);
      h.hooks.failRestored = true;
      for (let i = 0; i < 2; i++) expect((await h.manager.activate(KEY)).ok).toBe(false);
      h.hooks.failRestored = false;
      expect(h.hooks.launches).toEqual(['new:ok', 'restore:ok', 'restore:ok']);
      if (retry) {
        expect((await h.manager.activate(KEY)).ok).toBe(true);
        const recovered = await journalOf(h);
        expect(recovered.journal.lookup(1, digest('op-1'))).toEqual({
          kind: 'duplicate',
          revision: 2,
        });
        expect(recovered.replayInfo().writerToken).toBe(h.hooks.launch_);
      }
      expect((await h.manager.close(KEY.session)).ok).toBe(true);
      expect(h.hooks.handoffs).toMatchObject([{ kind: 'durable', revision: 2 }]);
    });
  }

  test('eviction must leave room to fence the restored writer', async () => {
    const h = setup();
    h.hooks.initial = bytesOf(3655, 1);
    expect((await h.manager.activate(KEY)).ok).toBe(true);
    const s = await journalOf(h);
    expect((await s.journal.commit(cmd(1, 2, h.hooks.launch_, 'abcde'))).kind).toBe('durable');
    expect(s.replayInfo().durableBytes).toBe(3984);
    for (let i = 0; i < 2; i++) {
      expect((await h.manager.evict(KEY.session)).ok).toBe(true);
      expect((await h.manager.activate(KEY)).ok).toBe(true);
    }
    const token = h.hooks.launch_;
    expect((await h.manager.evict(KEY.session)).ok).toBe(false);
    const held = await journalOf(h);
    expect(held.replayInfo()).toMatchObject({ revision: 2, writerToken: token });
    expect(held.journal.lookup(1, digest('abcde'))).toEqual({ kind: 'duplicate', revision: 2 });
    expect((await h.manager.close(KEY.session)).ok).toBe(true);
    expect(h.hooks.handoffs[0]).toMatchObject({ kind: 'durable', revision: 2 });
  });

  test('a corrupt region is refused, never handed off', async () => {
    const h = setup();
    await h.manager.activate(KEY);
    const s = await journalOf(h);
    await s.journal.commit(cmd(1, 2, h.hooks.launch_));
    await s.journal.commit(cmd(2, 3, h.hooks.launch_));
    const region = h.store.layout.regions.find((r) => r.kind === 'active');
    if (region === undefined) throw new Error('region');
    // A flipped byte inside the base body.
    h.store.bytes[region.start + 400] ^= 0xff;
    const r = await h.manager.close(KEY.session);
    expect(r.ok).toBe(false);
    expect(h.hooks.handoffs).toEqual([{ kind: 'failed' }]);
  });
});

describe('writer storage refusals', () => {
  test('wrong modes, a mismatched record, another generation, and the entry bound', async () => {
    const h = setup();
    await h.manager.activate(KEY);
    const launch = h.hooks.launch_;
    const s = await journalOf(h);
    const lease = h.leases[0];
    const base = { action: 1, tenant: 1, workbook: 1, session: KEY.session, launch: launch + 5 };
    const record = (await s.checkpointOutcome(h.l.residency.idleStorageBytes)) as Extract<
      CheckpointOutcome,
      { kind: 'durable' }
    >;
    // Restore needs `restore` or `recover`; create needs `new`.
    expect(
      await h.ws.restore({ ...base, mode: 'new', storage: lease, checkpoint: null } as never)
    ).toBeNull();
    expect(
      await h.ws.create(
        { ...base, mode: 'recover', storage: lease, checkpoint: null } as never,
        GENERATION,
        upload()
      )
    ).toBeNull();
    // A record of another revision is refused before any bind.
    expect(
      await h.ws.restore({
        ...base,
        mode: 'restore',
        storage: lease,
        checkpoint: { ...record, revision: 9 },
      } as never)
    ).toBeNull();
    // A recovery onto a region of another generation does not take its claim.
    const other = h.ledger.reserve('active', 99);
    if (other === null) throw new Error('region');
    const otherLease = h.ledger.access(other);
    if (otherLease === null) throw new Error('lease');
    const ws2 = new WriterStorage(h.ledger, h.l);
    const made = await ws2.create(
      { ...base, session: 500, mode: 'new', storage: otherLease, checkpoint: null } as never,
      new Uint8Array(16).fill(1),
      upload()
    );
    expect(made).not.toBeNull();
    h.ledger.revoke(otherLease);
    const intruder = h.ledger.access(other);
    if (intruder === null) throw new Error('lease');
    expect(
      await h.ws.restore({ ...base, mode: 'recover', storage: intruder, checkpoint: null } as never)
    ).toBeNull();
    // The other journal still holds its claim: its next lease binds.
    const reopen = () => h.ledger.access(other);
    expect(await ws2.active(500, launch + 5, reopen)).not.toBeNull();
    // A handoff of this session never reports a region of another generation.
    expect(
      await h.ws.handoff({ ...base, reason: 'close', storage: intruder, checkpoint: null } as never)
    ).toEqual({ kind: 'failed' });
    // An eviction checkpoint of another launch is refused.
    expect(await h.ws.checkpoint({ ...base, storage: lease, limitBytes: 4096 } as never)).toEqual({
      kind: 'failed',
    });
    // A launch number that does not raise the writer token cannot fence: no edit can follow.
    h.ledger.revoke(lease);
    const own = h.manager.openStorage(KEY.session);
    if (!own.ok) throw new Error(own.reason);
    expect(
      await h.ws.restore({
        ...base,
        launch,
        mode: 'recover',
        storage: own.value,
        checkpoint: null,
      } as never)
    ).toBeNull();
    expect(h.ws.counters().fences).toBe(0);
    expect(h.ws.counters().refused).toBeGreaterThan(3);
  });

  test('entries are bounded by the residency session count and forget drops them', async () => {
    const h = setup();
    const max = h.l.residency.activeSessions + h.l.residency.idleSessions;
    const res = h.ledger.reserve('active', 7);
    if (res === null) throw new Error('region');
    const ws = new WriterStorage(h.ledger, h.l);
    const ctx = (session: number) =>
      ({
        action: 1,
        tenant: 1,
        workbook: 1,
        session,
        launch: 1,
        mode: 'new',
        checkpoint: null,
      }) as const;
    let made = 0;
    for (let session = 1; session <= max + 1; session++) {
      const lease = h.ledger.access(res);
      if (lease === null) throw new Error('lease');
      const out = await ws.create(
        { ...ctx(session), storage: lease } as never,
        GENERATION,
        upload()
      );
      if (out !== null) made++;
      // Reuse the one region: give it back empty for the next session.
      ws.forget(session);
      h.ledger.revoke(lease);
      await h.ledger.rewind(res, 0);
    }
    expect(made).toBe(max + 1);
    // Without forget, the bound refuses the session past it.
    const keep = new WriterStorage(h.ledger, h.l);
    let kept = 0;
    for (let session = 1; session <= max + 1; session++) {
      const lease = h.ledger.access(res);
      if (lease === null) throw new Error('lease');
      if (
        (await keep.create({ ...ctx(session), storage: lease } as never, GENERATION, upload())) !==
        null
      )
        kept++;
      h.ledger.revoke(lease);
      await h.ledger.rewind(res, 0);
    }
    expect(kept).toBe(max);
  });
});
