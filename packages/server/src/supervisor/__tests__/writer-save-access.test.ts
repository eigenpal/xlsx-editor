/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Supervised saves end to end (server task 2.4; design section 5, "Save and recovery"; sections 7
// and 8 for delivery): the save access facade (`attachWorkbookEdits`) over the real supervisor of
// `writer-host.ts`, with the production writer handlers in the fake executor, and the real host
// authority of the test fixture. Only the small synthetic workbook of the writer host: sheet `S`
// with A1 = 1 and B2 = 2, numeric cells (`x:c`, `CT_Cell`, ECMA-376 Part 1, 18.3.1.4). No worker
// process, no OS resource.
//
// Each test ends with the same teardown checks: no grant decision, session, save or slot lease is
// left, and the supervisor closes clean.
import { createHash } from 'node:crypto';
import { describe, expect, test } from 'bun:test';
import type { HostAuthority } from '../../authority/authority';
import { fixture } from '../../authority/__tests__/support';
import type { DocumentOperation } from '../../authority/types';
import type { SavedCopy } from '../../workbook-access/copy-types';
import { CopyDeliveryError } from '../../workbook-access/delivered-copy';
import { attachWorkbookEdits, type WorkbookEdits } from '../../workbook-access/supervised-edits';
import type { ReadSessionHandle } from '../../workbook-access/types';
import { readStoredPage } from '../../workbook-source/read-pages';
import { openWorkbookSnapshot } from '../../workbook-source/snapshot';
import type { SaveRequest } from '../save-types';
import type { WorkbookSupervisor } from '../supervisor';
import {
  AREA_ALL,
  WRITER_LIMITS,
  cellsOf,
  editCommand,
  undoCommand,
  input,
  writerBook,
  writerHost,
} from './writer-host';

const SAVE_OPS: readonly DocumentOperation[] = ['workbook.read', 'workbook.edit', 'output.deliver'];
const sha256 = (bytes: Uint8Array) => createHash('sha256').update(bytes).digest('hex');

function concat(parts: readonly Uint8Array[]): Uint8Array {
  const out = new Uint8Array(parts.reduce((n, p) => n + p.byteLength, 0));
  let at = 0;
  for (const p of parts) {
    out.set(p, at);
    at += p.byteLength;
  }
  return out;
}

/**
 * One writer host with the save facade attached. `gateHook` runs after each real stage check of
 * the gate, with its stage. The supervisor seen by the facade records each save request, and
 * passes every member through to the real supervisor.
 */
function start(options: { maxSaves?: number; idleBytes?: number } = {}) {
  const host = writerHost(
    options.idleBytes === undefined
      ? {}
      : {
          limits: {
            ...WRITER_LIMITS,
            residency: {
              ...WRITER_LIMITS.residency,
              activeStorageBytes: 10240,
              idleStorageBytes: options.idleBytes,
              ioChunkBytes: 1024,
            },
          },
        }
  );
  const f = fixture();
  let gateHook: ((stage: string) => void) | null = null;
  const real = f.authority.gate;
  const gate = Object.freeze({
    admit: (...args: Parameters<typeof real.admit>) => {
      const result = real.admit(...args);
      gateHook?.('admission');
      return result;
    },
    release: real.release.bind(real),
    confirm: (
      decision: Parameters<typeof real.confirm>[0],
      stage: Parameters<typeof real.confirm>[1]
    ) => {
      const result = real.confirm(decision, stage);
      gateHook?.(stage);
      return result;
    },
  });
  const authority = Object.freeze({ ...f.authority, gate }) as HostAuthority;
  const saves: SaveRequest[] = [];
  const supervisor = new Proxy(host.supervisor, {
    get(target, member) {
      if (member === 'save') {
        return (request: SaveRequest) => {
          saves.push(request);
          return target.save(request);
        };
      }
      const value = Reflect.get(target, member, target) as unknown;
      return typeof value === 'function' ? value.bind(target) : value;
    },
  }) as WorkbookSupervisor;
  const access: WorkbookEdits = attachWorkbookEdits(
    authority,
    supervisor,
    options.maxSaves === undefined ? {} : { saveLimits: { maxSavesTotal: options.maxSaves } }
  );
  const tokenA = f.grant(f.a, { operations: [...SAVE_OPS] });
  const tokenB = f.grant(f.b, { operations: [...SAVE_OPS] });

  async function open(
    bytes: Uint8Array = writerBook(),
    tenant = f.a,
    token = tokenA
  ): Promise<ReadSessionHandle> {
    const opened = await host.settle(
      access.open({
        token,
        tenant: tenant.tenant,
        principal: 'user-1',
        document: tenant.document,
        upload: input(bytes),
      })
    );
    if (!opened.ok) throw new Error(`open: ${opened.failure}`);
    return opened.value.handle;
  }
  const saveInput = (revision: number, signal = new AbortController().signal) => ({
    kind: 'plain',
    unattended: false,
    revision,
    maxOutputBytes: 4096,
    signal,
  });
  async function edit(handle: ReadSessionHandle, base: number, value: number, token = tokenA) {
    const written = await host.settle(
      access.write(
        handle,
        token,
        editCommand({
          generation: handle.generation,
          requestId: base,
          baseRevision: base,
          cells: [['B2', value]],
        })
      )
    );
    expect(written).toMatchObject({ ok: true, value: { revision: base + 1 } });
  }
  async function read(handle: ReadSessionHandle, revision: number, token = tokenA) {
    const page = await host.settle(
      access.read(handle, token, {
        revision,
        generation: 0,
        sheet: 0,
        area: AREA_ALL,
        maxCells: 32,
        after: null,
      })
    );
    if (!page.ok) throw new Error(`read: ${page.failure}`);
    return cellsOf(page.value.page);
  }
  /** Pulls the next chunk while the clock moves. */
  const pull = (iterator: AsyncIterator<Uint8Array>) => host.settle(iterator.next());
  /** Reads the copy to its end, or gives the refusal that ended it. */
  async function readAll(copy: SavedCopy): Promise<Uint8Array | CopyDeliveryError> {
    const iterator = copy.chunks[Symbol.asyncIterator]();
    const parts: Uint8Array[] = [];
    try {
      for (;;) {
        const step = await pull(iterator);
        if (step.done) return concat(parts);
        parts.push(step.value);
      }
    } catch (error) {
      if (error instanceof CopyDeliveryError) return error;
      throw error;
    }
  }
  const slots = () => {
    const r = host.supervisor.counters().residency;
    return { granted: r.savesGranted, released: r.savesReleased, queued: r.savesQueued };
  };
  /** Closes everything, then checks that nothing is left. */
  async function stop(handles: readonly ReadSessionHandle[], losses = 0) {
    for (const handle of handles) await host.settle(access.close(handle));
    const counters = access.counters();
    expect(counters.sessionsOpen).toBe(0);
    expect(counters.saves?.savesActive).toBe(0);
    // Every delivered copy ended, and every copy that arrived was released once.
    const saves = counters.saves!;
    expect(saves.copiesCompleted + saves.copiesStopped).toBe(saves.copiesDelivered);
    expect(saves.copiesReleased).toBeGreaterThanOrEqual(saves.copiesDelivered);
    expect(f.authority.counters().activeDecisions).toBe(0);
    const s = slots();
    expect(s.released).toBe(s.granted);
    expect(host.supervisor.counters().residency.workerLosses).toBe(losses);
    const report = await host.settle(host.supervisor.close());
    // Every session closed through the facade: nothing is retained, cancelled or held.
    expect(report).toEqual({
      residents: 0,
      jobsCancelled: 0,
      unverifiedCleanups: 0,
      sessionsRetained: 0,
      retainedStorageBytes: 0,
      heldSlots: 0,
    });
  }
  return {
    host,
    f,
    access,
    tokenA,
    tokenB,
    saves,
    open,
    edit,
    read,
    pull,
    readAll,
    saveInput,
    slots,
    stop,
    hook(fn: ((stage: string) => void) | null) {
      gateHook = fn;
    },
  };
}

describe('a supervised save through the access facade', () => {
  test('allowed: an edited copy is delivered whole, matches its header and reopens', async () => {
    const s = start();
    const handle = await s.open();
    await s.edit(handle, 1, 4);
    const result = await s.host.settle(s.access.save(handle, s.tokenA, s.saveInput(2)));
    if (!result.ok) throw new Error(`save: ${result.failure} at ${result.stage}`);
    const copy = result.value;
    // A workbook with no formula: the committed package as it is, with no cache write.
    expect(copy.status).toMatchObject({ revision: 2, caches: 'none', incomplete: null });
    // The supervisor got the handle generation and the delivered revision, and nothing of the grant.
    expect(s.saves).toHaveLength(1);
    expect(s.saves[0]).toMatchObject({ generation: handle.generation, revision: 2, kind: 'plain' });
    expect(JSON.stringify(Object.values(s.saves[0]!))).not.toContain(s.tokenA);
    const bytes = await s.readAll(copy);
    if (!(bytes instanceof Uint8Array)) throw bytes;
    expect(copy.refusal()).toBeNull();
    expect(bytes.byteLength).toBe(copy.status.bytes);
    expect(sha256(bytes)).toBe(copy.status.sha256);
    expect(s.slots()).toMatchObject({ granted: 1, released: 1 });
    expect(s.f.authority.counters().activeDecisions).toBe(0);
    expect(s.access.counters().saves).toMatchObject({
      saves: 1,
      savesRefused: 0,
      copiesDelivered: 1,
      copiesCompleted: 1,
      copiesReleased: 1,
      bytesDelivered: copy.status.bytes,
      savesActive: 0,
    });
    // The session stays usable after the save.
    expect(await s.read(handle, 2)).toEqual({ A1: 1, B2: 4 });
    // The saved bytes reopen: a direct snapshot, and a new session of the same document.
    const snapshot = openWorkbookSnapshot(bytes);
    if (!snapshot.ok) throw new Error(snapshot.refusal);
    const page = readStoredPage(snapshot.snapshot, null, {
      revision: snapshot.snapshot.revision,
      generation: 0,
      sheet: 0,
      r0: 1,
      r1: 1,
      c0: 1,
      c1: 1,
    });
    expect(page.ok && page.page.cells[0]?.value).toEqual({ kind: 'number', value: 4 });
    await s.host.settle(s.access.close(handle));
    const again = await s.open(bytes);
    expect(await s.read(again, 1)).toEqual({ A1: 1, B2: 4 });
    await s.stop([again]);
  });

  test('a revocation during the delivery stops it, releases the slot and the grant', async () => {
    const s = start();
    const handle = await s.open();
    const result = await s.host.settle(s.access.save(handle, s.tokenA, s.saveInput(1)));
    if (!result.ok) throw new Error(result.failure);
    const copy = result.value;
    const iterator = copy.chunks[Symbol.asyncIterator]();
    const first = await s.pull(iterator);
    expect(first.done).toBe(false);
    expect(s.slots()).toMatchObject({ granted: 1, released: 0 });
    s.f.authority.revokeGrant(s.tokenA);
    await expect(s.pull(iterator)).rejects.toMatchObject({ failure: 'revoked', stage: 'delivery' });
    expect(copy.refusal()).toEqual({ failure: 'revoked', stage: 'delivery' });
    await s.host.advance(50);
    expect(s.slots()).toMatchObject({ granted: 1, released: 1 });
    expect(s.f.authority.counters().activeDecisions).toBe(0);
    expect(s.access.counters().saves).toMatchObject({ copiesStopped: 1, copiesReleased: 1 });
    // A later read under the revoked grant is refused at admission.
    const refused = await s.host.settle(s.access.save(handle, s.tokenA, s.saveInput(1)));
    expect(refused).toMatchObject({ ok: false, failure: 'revoked', stage: 'admission' });
    expect(s.saves).toHaveLength(1);
    await s.stop([handle]);
  });

  test('a revocation inside the slot read of a chunk stops the delivery with its code', async () => {
    const s = start();
    const handle = await s.open();
    const result = await s.host.settle(s.access.save(handle, s.tokenA, s.saveInput(1)));
    if (!result.ok) throw new Error(result.failure);
    const copy = result.value;
    const iterator = copy.chunks[Symbol.asyncIterator]();
    expect((await s.pull(iterator)).done).toBe(false);
    // For the second chunk: the facade checks before the pull (1), the slot read checks before
    // its read (2) and after it (3). Revoke right after check 2, inside the supervisor read.
    let checks = 0;
    s.hook((stage) => {
      if (stage === 'delivery' && ++checks === 2) s.f.authority.revokeGrant(s.tokenA);
    });
    await expect(s.pull(iterator)).rejects.toBeInstanceOf(CopyDeliveryError);
    s.hook(null);
    expect(checks).toBeGreaterThanOrEqual(3);
    expect(copy.refusal()).toEqual({ failure: 'revoked', stage: 'delivery' });
    await s.host.advance(50);
    expect(s.slots()).toMatchObject({ granted: 1, released: 1 });
    expect(s.access.counters().saves).toMatchObject({ bytesDelivered: 1024, copiesStopped: 1 });
    await s.stop([handle]);
  });

  test('a save cancelled while it waits for the slot leaves the queue and the holder intact', async () => {
    const s = start();
    const a = await s.open();
    const b = await s.open(writerBook(), s.f.b, s.tokenB);
    const held = await s.host.settle(s.access.save(a, s.tokenA, s.saveInput(1)));
    if (!held.ok) throw new Error(held.failure);
    // The second session waits for the one save slot, which the undelivered copy of `a` holds.
    const cancel = new AbortController();
    const queued = s.access.save(b, s.tokenB, s.saveInput(1, cancel.signal));
    for (let i = 0; i < 10 && s.slots().queued === 0; i++) await s.host.advance(50);
    expect(s.slots()).toMatchObject({ granted: 1, queued: 1 });
    cancel.abort();
    const cancelled = await s.host.settle(queued);
    expect(cancelled).toMatchObject({ ok: false, failure: 'cancelled' });
    expect(s.access.counters().saves?.savesActive).toBe(1);
    // The holder is untouched: its copy is still whole.
    const bytes = await s.readAll(held.value);
    expect(bytes).toBeInstanceOf(Uint8Array);
    expect(s.slots()).toMatchObject({ granted: 1, released: 1 });
    // The cancelled session can save once the slot is free.
    const later = await s.host.settle(s.access.save(b, s.tokenB, s.saveInput(1)));
    if (!later.ok) throw new Error(later.failure);
    expect(await s.readAll(later.value)).toBeInstanceOf(Uint8Array);
    await s.stop([a, b]);
  });

  test('a synchronous close at publication refuses the save and closes clean', async () => {
    const s = start();
    const handle = await s.open();
    let closing: Promise<unknown> | null = null;
    s.hook((stage) => {
      if (stage !== 'publication' || closing !== null) return;
      // The host closes from inside the stage check, before the copy is published.
      closing = s.access.close(handle);
    });
    const result = await s.host.settle(s.access.save(handle, s.tokenA, s.saveInput(1)));
    s.hook(null);
    expect(result).toMatchObject({ ok: false, failure: 'session-closed', stage: 'publication' });
    expect(closing).not.toBeNull();
    expect(await s.host.settle(closing!)).toEqual({ ok: true, value: undefined });
    // The supervisor started the save, and released its slot without a delivery.
    expect(s.saves).toHaveLength(1);
    await s.host.advance(50);
    expect(s.slots()).toMatchObject({ granted: 1, released: 1 });
    // No copy reached the facade: the supervisor refused at its own publication check.
    expect(s.access.counters().saves).toMatchObject({
      copiesDelivered: 0,
      copiesReleased: 0,
      savesActive: 0,
    });
    // The handle names no later session.
    expect(await s.host.settle(s.access.save(handle, s.tokenA, s.saveInput(1)))).toMatchObject({
      ok: false,
      failure: 'session-closed',
      stage: 'admission',
    });
    await s.stop([]);
  });

  test('access is checked before any work: grant, handle, generation and revision', async () => {
    const s = start();
    const handle = await s.open();
    await s.edit(handle, 1, 5);
    const granted = s.slots().granted;
    // A copy of the handle is not the handle.
    const copied = { session: handle.session, generation: handle.generation };
    expect(await s.host.settle(s.access.save(copied, s.tokenA, s.saveInput(2)))).toMatchObject({
      ok: false,
      failure: 'unknown-session',
    });
    // The revision before the last delivered write.
    expect(await s.host.settle(s.access.save(handle, s.tokenA, s.saveInput(1)))).toMatchObject({
      ok: false,
      failure: 'stale-revision',
      stage: 'admission',
    });
    // A grant without `output.deliver`, and a grant of another tenant.
    const readOnly = s.f.grant(s.f.a, { operations: ['workbook.read', 'workbook.edit'] });
    expect(await s.host.settle(s.access.save(handle, readOnly, s.saveInput(2)))).toMatchObject({
      ok: false,
      failure: 'operation-not-granted',
      stage: 'admission',
    });
    expect(await s.host.settle(s.access.save(handle, s.tokenB, s.saveInput(2)))).toMatchObject({
      ok: false,
      stage: 'admission',
    });
    // A grant revoked before the save.
    const revoked = s.f.grant(s.f.a, { operations: [...SAVE_OPS] });
    s.f.authority.revokeGrant(revoked);
    expect(await s.host.settle(s.access.save(handle, revoked, s.saveInput(2)))).toMatchObject({
      ok: false,
      failure: 'revoked',
      stage: 'admission',
    });
    // None of these reached the supervisor or the slot.
    expect(s.saves).toHaveLength(0);
    expect(s.slots().granted).toBe(granted);
    // After a reopen, the old handle stays closed and the new one carries its own generation.
    await s.host.settle(s.access.close(handle));
    const reopened = await s.open();
    expect(await s.host.settle(s.access.save(handle, s.tokenA, s.saveInput(1)))).toMatchObject({
      ok: false,
      failure: 'session-closed',
    });
    const fresh = await s.host.settle(s.access.save(reopened, s.tokenA, s.saveInput(1)));
    if (!fresh.ok) throw new Error(fresh.failure);
    expect(s.saves.at(-1)).toMatchObject({ generation: reopened.generation, revision: 1 });
    expect(await s.readAll(fresh.value)).toBeInstanceOf(Uint8Array);
    await s.stop([reopened]);
  });

  test('a revocation after the last chunk refuses the end: the host never accepts the file', async () => {
    const s = start();
    const handle = await s.open();
    const result = await s.host.settle(s.access.save(handle, s.tokenA, s.saveInput(1)));
    if (!result.ok) throw new Error(result.failure);
    const copy = result.value;
    const iterator = copy.chunks[Symbol.asyncIterator]();
    let got = 0;
    for (;;) {
      const step = await s.pull(iterator);
      if (step.done) throw new Error('the end must be refused');
      got += step.value.byteLength;
      if (got === copy.status.bytes) break;
    }
    // Every byte arrived; the supervisor held the last chunk until its digest matched and the slot
    // was released.
    expect(s.slots()).toMatchObject({ granted: 1, released: 1 });
    s.f.authority.revokeGrant(s.tokenA);
    await expect(s.pull(iterator)).rejects.toMatchObject({ failure: 'revoked', stage: 'delivery' });
    expect(copy.refusal()).toEqual({ failure: 'revoked', stage: 'delivery' });
    expect(s.access.counters().saves).toMatchObject({
      copiesCompleted: 0,
      copiesStopped: 1,
      copiesReleased: 1,
    });
    expect(s.f.authority.counters().activeDecisions).toBe(0);
    await s.stop([handle]);
  });

  test('a close during the delivery releases the copy before the session closes', async () => {
    const s = start();
    const handle = await s.open();
    const result = await s.host.settle(s.access.save(handle, s.tokenA, s.saveInput(1)));
    if (!result.ok) throw new Error(result.failure);
    const iterator = result.value.chunks[Symbol.asyncIterator]();
    expect((await s.pull(iterator)).done).toBe(false);
    expect(await s.host.settle(s.access.close(handle))).toEqual({ ok: true, value: undefined });
    expect(result.value.refusal()).toEqual({ failure: 'session-closed', stage: 'delivery' });
    await expect(s.pull(iterator)).rejects.toBeInstanceOf(CopyDeliveryError);
    expect(s.slots()).toMatchObject({ granted: 1, released: 1 });
    await s.stop([]);
  });
});

describe('the host cancels the save during a grant check', () => {
  for (const point of ['publication', 'handoff', 'first-chunk', 'last-chunk', 'end'] as const) {
    test(point, async () => {
      const s = start();
      const handle = await s.open();
      const controller = new AbortController();
      let delivered = 0;
      let checks = 0;
      // The facade checks both grants, after the worker's publication check.
      if (point === 'publication' || point === 'handoff') {
        const stage = point === 'publication' ? 'publication' : 'delivery';
        const at = point === 'publication' ? 4 : 2;
        s.hook((name) => {
          if (name === stage && ++checks === at) controller.abort();
        });
      }
      const result = await s.host.settle(
        s.access.save(handle, s.tokenA, s.saveInput(1, controller.signal))
      );
      if (point === 'publication' || point === 'handoff') {
        expect(result).toMatchObject({ ok: false, failure: 'cancelled' });
      } else {
        if (!result.ok) throw new Error(result.failure);
        const copy = result.value;
        // Two checks of both grants at the facade surround each read. For data chunks
        // the supervisor also checks before and after the slot read. On the last
        // chunk it checks after release, and the facade must still check on return.
        s.hook((name) => {
          if (name !== 'delivery') return;
          if (point === 'first-chunk' && ++checks === 8) controller.abort();
          if (point === 'last-chunk' && s.slots().released === 1 && ++checks === 4)
            controller.abort();
          if (point === 'end' && delivered === copy.status.bytes && ++checks === 4)
            controller.abort();
        });
        const iterator = copy.chunks[Symbol.asyncIterator]();
        let failure: unknown;
        try {
          for (;;) {
            const step = await s.pull(iterator);
            if (step.done) break;
            delivered += step.value.byteLength;
          }
        } catch (e) {
          failure = e;
        }
        expect(failure).toBeInstanceOf(CopyDeliveryError);
        expect(copy.refusal()).toMatchObject({ failure: 'cancelled' });
        if (point === 'first-chunk') expect(delivered).toBe(0);
        if (point === 'last-chunk') expect(delivered).toBeLessThan(copy.status.bytes);
        if (point === 'end') expect(delivered).toBe(copy.status.bytes);
        expect(s.access.counters().saves).toMatchObject({
          copiesStopped: 1,
          copiesCompleted: 0,
          bytesDelivered: delivered,
        });
      }
      expect(controller.signal.aborted).toBe(true);
      s.hook(null);
      const again = await s.host.settle(s.access.save(handle, s.tokenA, s.saveInput(1)));
      if (!again.ok) throw new Error(again.failure);
      expect(await s.readAll(again.value)).toBeInstanceOf(Uint8Array);
      await s.stop([handle]);
    });
  }
});

for (const mode of ['recover', 'restore'] as const) {
  test('a cancelled save keeps the edited session during ' + mode, async () => {
    const s = start();
    const handle = await s.open();
    await s.edit(handle, 1, 7);
    if (mode === 'recover') s.host.exec.workers[0]!.crash();
    await s.host.advance(mode === 'restore' ? 62_000 : 200);
    const cancel = new AbortController();
    const saving = s.access.save(handle, s.tokenA, s.saveInput(2, cancel.signal));
    for (let i = 0; i < 80 && s.host.exec.workers.length === 1; i++) await s.host.advance(25);
    expect(s.host.exec.workers).toHaveLength(2);
    cancel.abort();
    expect(await s.host.settle(saving)).toMatchObject({ ok: false, failure: 'cancelled' });
    expect(s.access.counters().sessionsOpen).toBe(1);
    const again = await s.host.settle(s.access.save(handle, s.tokenA, s.saveInput(2)));
    if (!again.ok) throw new Error(again.failure);
    expect(await s.readAll(again.value)).toBeInstanceOf(Uint8Array);
    expect(await s.read(handle, 2)).toEqual({ A1: 1, B2: 7 });
    await s.edit(handle, 1, 7);
    const undo = await s.host.settle(
      s.access.write(
        handle,
        s.tokenA,
        undoCommand({
          generation: handle.generation,
          requestId: 2,
          baseRevision: 2,
        })
      )
    );
    expect(undo).toMatchObject({ ok: true, value: { revision: 3 } });
    expect(await s.read(handle, 3)).toEqual({ A1: 1, B2: 2 });
    await s.stop([handle], mode === 'recover' ? 1 : 0);
  });
}

test('host admission sees the in-flight reservation even if it admits a different session', async () => {
  const s = start({ maxSaves: 1 });
  const a = await s.open();
  const b = await s.open(writerBook(), s.f.b, s.tokenB);
  let two: ReturnType<typeof s.access.save> | undefined;
  s.hook((stage) => {
    if (stage !== 'admission') return;
    s.hook(null);
    two = s.access.save(b, s.tokenB, s.saveInput(1));
  });
  const first = s.access.save(a, s.tokenA, s.saveInput(1));
  expect(two).toBeDefined();
  expect(s.access.counters().saves?.savesActive).toBe(1);
  expect(await s.host.settle(two!)).toMatchObject({ ok: false, failure: 'busy' });
  const one = await s.host.settle(first);
  if (!one.ok) throw new Error(one.failure);
  expect(await s.readAll(one.value)).toBeInstanceOf(Uint8Array);
  expect(s.slots().queued).toBe(0);
  await s.stop([a, b]);
});

test('a queued save names a lost worker and retries after recovery', async () => {
  const s = start();
  const a = await s.open();
  const b = await s.open(writerBook(), s.f.b, s.tokenB);
  const one = await s.host.settle(s.access.save(a, s.tokenA, s.saveInput(1)));
  if (!one.ok) throw new Error(one.failure);
  const waiting = s.access.save(b, s.tokenB, s.saveInput(1));
  await s.host.advance(100);
  expect(s.slots().queued).toBe(1);
  s.host.exec.workers[1]!.crash();
  expect(await s.host.settle(waiting)).toMatchObject({ ok: false, failure: 'lease-lost' });
  expect(await s.readAll(one.value)).toBeInstanceOf(Uint8Array);
  const retry = await s.host.settle(s.access.save(b, s.tokenB, s.saveInput(1)));
  if (!retry.ok) throw new Error(retry.failure);
  expect(await s.readAll(retry.value)).toBeInstanceOf(Uint8Array);
  await s.stop([a, b], 1);
});

test('a failed save waits for the slot to clear after writer loss during sync', async () => {
  const s = start();
  const h = await s.open();
  await s.edit(h, 1, 7);
  const { host } = s;
  const sync = host.store.sync.bind(host.store);
  const zero = host.store.zero.bind(host.store);
  let hit = 0;
  host.store.sync = async () => {
    await sync();
    if (hit++ === 0) host.exec.workers[0]!.crash();
  };
  host.store.zero = async (...args) => {
    if (args[1] > 0)
      await new Promise<void>((resolve) => {
        host.clock.schedule(175, resolve);
      });
    return zero(...args);
  };
  const failed = await host.settle(s.access.save(h, s.tokenA, s.saveInput(2)));
  expect(failed.ok).toBe(false);
  expect(s.slots()).toMatchObject({ granted: 1, released: 1 });
  const retry = await host.settle(s.access.save(h, s.tokenA, s.saveInput(2)));
  if (!retry.ok) throw new Error(retry.failure);
  expect(await s.readAll(retry.value)).toBeInstanceOf(Uint8Array);
  expect(await s.read(h, 2)).toEqual({ A1: 1, B2: 7 });
  await s.stop([h], 1);
});

test('a full journal keeps reads, receipts and saves, and a save still needs its grant', async () => {
  const s = start({ idleBytes: 3805 });
  const h = await s.open();
  await s.edit(h, 1, 31);
  const first = await s.host.settle(s.access.save(h, s.tokenA, s.saveInput(2)));
  if (!first.ok) throw new Error(first.failure);
  const before = await s.readAll(first.value);
  expect(before).toBeInstanceOf(Uint8Array);
  s.host.exec.workers[0]!.crash();
  await s.host.advance(100);
  const refused = await s.host.settle(
    s.access.write(
      h,
      s.tokenA,
      editCommand({
        generation: h.generation,
        requestId: 2,
        baseRevision: 2,
        cells: [['B2', 99]],
      })
    )
  );
  expect(refused).toMatchObject({ ok: false, failure: 'write-capacity' });
  // No copy leaves without the delivery grant of this document, or at another revision.
  const reader = s.f.grant(s.f.a, { operations: ['workbook.read', 'workbook.edit'] });
  for (const [token, revision] of [
    [reader, 2],
    [s.tokenB, 2],
    [s.tokenA, 1],
  ] as const)
    expect((await s.host.settle(s.access.save(h, token, s.saveInput(revision)))).ok).toBe(false);
  expect(s.slots()).toMatchObject({ granted: 1, released: 1 });
  const current = await s.host.settle(s.access.save(h, s.tokenA, s.saveInput(2)));
  if (!current.ok) throw new Error(current.failure);
  expect(await s.readAll(current.value)).toEqual(before);
  // An idle period does not change what the session can save.
  await s.host.advance(62_000);
  const later = await s.host.settle(s.access.save(h, s.tokenA, s.saveInput(2)));
  if (!later.ok) throw new Error(later.failure);
  expect(await s.readAll(later.value)).toEqual(before);
  await s.edit(h, 1, 31);
  expect(await s.read(h, 2)).toEqual({ A1: 1, B2: 31 });
  // A revocation during the delivery stops the copy of a full session too.
  const stopped = await s.host.settle(s.access.save(h, s.tokenA, s.saveInput(2)));
  if (!stopped.ok) throw new Error(stopped.failure);
  s.f.authority.revokeGrant(s.tokenA);
  expect(await s.readAll(stopped.value)).toMatchObject({ failure: 'revoked' });
  await s.host.advance(50);
  await s.stop([h], 1);
});

test('leaving the delivery loop frees the slot before a synchronous retry', async () => {
  const s = start();
  const h = await s.open();
  const one = await s.host.settle(s.access.save(h, s.tokenA, s.saveInput(1)));
  if (!one.ok) throw new Error(one.failure);
  for await (const chunk of one.value.chunks) {
    expect(chunk.byteLength).toBeGreaterThan(0);
    break;
  }
  expect(s.slots()).toMatchObject({ granted: 1, released: 1 });
  const again = await s.host.settle(s.access.save(h, s.tokenA, s.saveInput(1)));
  if (!again.ok) throw new Error(again.failure);
  expect(await s.readAll(again.value)).toBeInstanceOf(Uint8Array);
  await s.stop([h]);
});

for (const at of ['publication', 'handoff', 'read', 'revoked'] as const) {
  test('an immediate retry waits for the refused copy to release after ' + at, async () => {
    const s = start();
    const h = await s.open();
    await s.edit(h, 1, 7);
    const cancel = new AbortController();
    const { host } = s;
    const zero = host.store.zero.bind(host.store);
    host.store.zero = async (...args) => {
      if (args[1] > 0)
        await new Promise<void>((resolve) => {
          host.clock.schedule(175, resolve);
        });
      await zero(...args);
    };
    let checks = 0;
    if (at === 'publication' || at === 'handoff') {
      const point = at === 'publication' ? 'publication' : 'delivery';
      const n = at === 'publication' ? 4 : 2;
      s.hook((name) => {
        if (name === point && ++checks === n) cancel.abort();
      });
    }
    const first = await host.settle(s.access.save(h, s.tokenA, s.saveInput(2, cancel.signal)));
    let token = s.tokenA;
    if (at === 'read' || at === 'revoked') {
      if (!first.ok) throw new Error(first.failure);
      if (at === 'read')
        s.hook((name) => {
          if (name === 'delivery' && ++checks === 8) cancel.abort();
        });
      else {
        s.f.authority.revokeGrant(s.tokenA);
        token = s.f.grant(s.f.a, { operations: [...SAVE_OPS] });
      }
      await expect(s.pull(first.value.chunks[Symbol.asyncIterator]())).rejects.toMatchObject({
        failure: at === 'read' ? 'cancelled' : 'revoked',
      });
    } else expect(first).toMatchObject({ ok: false, failure: 'cancelled' });
    s.hook(null);
    expect(s.slots()).toMatchObject({ granted: 1, released: 1 });
    const retry = await host.settle(s.access.save(h, token, s.saveInput(2)));
    if (!retry.ok) throw new Error(retry.failure);
    expect(await s.readAll(retry.value)).toBeInstanceOf(Uint8Array);
    expect(await s.read(h, 2, token)).toEqual({ A1: 1, B2: 7 });
    await s.stop([h]);
  });
}

for (const action of ['release', 'return', 'read', 'close'] as const) {
  test('delivery waits for a lost writer before the next request after ' + action, async () => {
    const s = start();
    const h = await s.open();
    await s.edit(h, 1, 7);
    const { host } = s;
    const zero = host.store.zero.bind(host.store);
    host.store.zero = async (...args) => {
      if (args[1] > 0)
        await new Promise<void>((resolve) => {
          host.clock.schedule(175, resolve);
        });
      await zero(...args);
    };
    const first = await host.settle(s.access.save(h, s.tokenA, s.saveInput(2)));
    if (!first.ok) throw new Error(first.failure);
    const it = first.value.chunks[Symbol.asyncIterator]();
    expect((await s.pull(it)).done).toBe(false);
    host.exec.workers[0]!.crash();
    await host.advance(5);
    if (action === 'return') await host.settle(it.return!());
    else if (action === 'read')
      await expect(s.pull(it)).rejects.toMatchObject({ failure: 'delivery-failed' });
    else await host.settle(first.value.release());
    if (action !== 'close') {
      const retry = await host.settle(s.access.save(h, s.tokenA, s.saveInput(2)));
      if (!retry.ok) throw new Error(retry.failure);
      expect(await s.readAll(retry.value)).toBeInstanceOf(Uint8Array);
      expect(await s.read(h, 2)).toEqual({ A1: 1, B2: 7 });
    }
    await s.stop([h], 1);
  });
}
