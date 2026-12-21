/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Read-session lifecycle: measured work of open, read and close, handle identity, one owner per
// workbook, bounded concurrency, copies of host input, and release on every exit.

import { describe, expect, test } from 'bun:test';
import { createWorkbookReadAccess } from '../access.ts';
import { resolveAccessLimits } from '../limits.ts';
import { Ordinals } from '../ordinals.ts';
import type { OpenReadInput, ReadSessionHandle } from '../types.ts';
import { chunks, deferred, FakeBackend, failed, ok, setup, tick } from './support.ts';

describe('measured work', () => {
  test('open, read and close make exact backend calls and stage checks', async () => {
    const s = setup();
    const opened = ok(await s.access.open(s.input()));
    expect(Object.isFrozen(opened)).toBe(true);
    expect(Object.isFrozen(opened.handle)).toBe(true);
    expect(opened.summary).toEqual({ bytes: 4 });
    expect(opened.revision).toBe(7);
    expect(opened.handle.generation).toMatch(/^gen_1_g\d+$/);

    const page = ok(await s.access.read(opened.handle, s.token, { row: 3 }));
    expect(page).toEqual({ revision: 7, page: { row: 3, session: 1 } });
    ok(await s.access.close(opened.handle));

    const c = s.access.counters();
    expect(c).toMatchObject({
      opens: 1,
      opensRefused: 0,
      reads: 1,
      readsRefused: 0,
      closes: 1,
      backendOpens: 1,
      backendReads: 1,
      backendCloses: 1,
      pagesDelivered: 1,
      pagesDiscarded: 0,
      uploadChunks: 2,
      uploadBytes: 4,
      sessionsOpen: 0,
      readsInFlight: 0,
    });
    // One check before the iterator factory, then three pulls (two chunks and the end), each
    // checked before and after.
    expect(c.stageChecks).toEqual({
      admission: 2,
      staging: 7,
      execution: 2,
      publication: 2,
      delivery: 2,
    });
    expect(s.backend.log).toEqual(['open:1', 'opened:1', 'read:1', 'replied:1', 'close:1']);
    s.expectSettled();
  });

  test('counters are a frozen copy', async () => {
    const s = setup();
    const before = s.access.counters();
    expect(Object.isFrozen(before)).toBe(true);
    expect(Object.isFrozen(before.refusals)).toBe(true);
    expect(Object.getPrototypeOf(before.refusals)).toBe(null);
    ok(await s.access.open(s.input()));
    expect(before.opens).toBe(0);
    expect(s.access.counters().opens).toBe(1);
  });

  test('refusal counters name the exact failure', async () => {
    const s = setup();
    failed(await s.access.open({ ...s.input(), token: 'nope' }), 'unknown-grant', 'admission');
    failed(await s.access.open(s.input({ principal: 'user-2' })), 'wrong-principal');
    const c = s.access.counters();
    expect(c.refusals['unknown-grant']).toBe(1);
    expect(c.refusals['wrong-principal']).toBe(1);
    expect(c.refusals.revoked).toBe(0);
    expect(c.opensRefused).toBe(2);
  });
});

describe('handles', () => {
  test('a copied or foreign handle is unknown', async () => {
    const s = setup();
    const { handle } = ok(await s.access.open(s.input()));
    const copy: ReadSessionHandle = { session: handle.session, generation: handle.generation };
    failed(await s.access.read(copy, s.token, { row: 1 }), 'unknown-session', 'admission');
    failed(await s.access.close(copy), 'unknown-session');
    failed(await s.access.read(null as never, s.token, { row: 1 }), 'unknown-session');

    const other = createWorkbookReadAccess({ host: s.f.authority, backend: new FakeBackend() });
    failed(await other.read(handle, s.token, { row: 1 }), 'unknown-session');
    failed(await other.close(handle), 'unknown-session');
    expect(s.backend.reads).toHaveLength(0);
    expect(s.backend.closes).toHaveLength(0);
  });

  test('a closed handle stays closed, and close runs the backend close once', async () => {
    const s = setup();
    const { handle } = ok(await s.access.open(s.input()));
    ok(await s.access.close(handle));
    failed(await s.access.close(handle), 'session-closed');
    failed(await s.access.read(handle, s.token, { row: 1 }), 'session-closed');
    expect(s.backend.closes).toHaveLength(1);
    expect(s.backend.reads).toHaveLength(0);
  });

  test('a reopen gets a fresh key and generation; the old handle never reaches it (ABA)', async () => {
    const s = setup();
    const first = ok(await s.access.open(s.input()));
    ok(await s.access.close(first.handle));
    const second = ok(await s.access.open(s.input()));
    expect(second.handle).not.toBe(first.handle);
    expect(second.handle.session).not.toBe(first.handle.session);
    expect(second.handle.generation).not.toBe(first.handle.generation);
    expect(s.backend.opens[1]!.session).toBeGreaterThan(s.backend.opens[0]!.session);

    failed(await s.access.read(first.handle, s.token, { row: 1 }), 'session-closed');
    failed(await s.access.close(first.handle), 'session-closed');
    expect(s.backend.reads).toHaveLength(0);
    ok(await s.access.read(second.handle, s.token, { row: 1 }));
    expect(s.backend.reads.map((key) => key.session)).toEqual([s.backend.opens[1]!.session]);
  });
});

describe('one owner per workbook and bounds', () => {
  test('a second open of an open or opening document is refused before admission', async () => {
    const s = setup();
    s.backend.holdOpen = deferred();
    const pending = s.access.open(s.input());
    await tick();
    const checks = s.f.authority.counters().grantChecks;
    failed(await s.access.open(s.input()), 'document-busy', 'admission');
    expect(s.f.authority.counters().grantChecks).toBe(checks);
    s.backend.holdOpen.resolve();
    const { handle } = ok(await pending);
    failed(await s.access.open(s.input()), 'document-busy');
    ok(await s.access.close(handle));
    ok(await s.access.open(s.input()));
  });

  test('maxSessions bounds open sessions across tenants', async () => {
    const s = setup({ limits: { maxSessions: 1 } });
    ok(await s.access.open(s.input()));
    const tokenB = s.f.grant(s.f.b, {});
    const inputB = s.input({ token: tokenB, tenant: s.f.b.tenant, document: s.f.b.document });
    failed(await s.access.open(inputB), 'limit-exceeded', 'admission');
    expect(s.backend.opens).toHaveLength(1);
  });

  test('maxReadsPerSession and maxReadsTotal bound reads in flight', async () => {
    const s = setup({ limits: { maxReadsPerSession: 1, maxReadsTotal: 2 } });
    const a = ok(await s.access.open(s.input()));
    const tokenB = s.f.grant(s.f.b, {});
    const b = ok(
      await s.access.open(
        s.input({ token: tokenB, tenant: s.f.b.tenant, document: s.f.b.document })
      )
    );
    const hold = deferred();
    s.backend.holdRead = hold;
    const first = s.access.read(a.handle, s.token, { row: 1 });
    failed(await s.access.read(a.handle, s.token, { row: 2 }), 'busy', 'admission');
    const second = s.access.read(b.handle, tokenB, { row: 2 });
    expect(s.access.counters().readsInFlight).toBe(2);
    const tokenB2 = s.f.grant(s.f.b, {});
    failed(await s.access.read(b.handle, tokenB2, { row: 3 }), 'busy');
    hold.resolve();
    ok(await first);
    ok(await second);
    s.backend.holdRead = null;
    ok(await s.access.read(a.handle, s.token, { row: 4 }));
    expect(s.backend.reads).toHaveLength(3);
    s.expectSettled();
  });

  test('limits must be positive safe integers', () => {
    for (const bad of [0, -1, 1.5, Number.NaN, Number.POSITIVE_INFINITY, 2 ** 53, '3']) {
      expect(() => resolveAccessLimits({ maxSessions: bad as number })).toThrow(RangeError);
      expect(() => resolveAccessLimits({ maxUploadChunkBytes: bad as number })).toThrow(RangeError);
    }
    expect(resolveAccessLimits({ maxSessions: 2 }).maxSessions).toBe(2);
  });

  test('session ordinals are never given out twice', () => {
    const ordinals = new Ordinals();
    const seen = new Set<number>();
    for (let n = 0; n < 100; n += 1) seen.add(ordinals.next());
    expect(seen.size).toBe(100);
  });
});

describe('copies of host input', () => {
  test('a change of the input object after open does not reach the session', async () => {
    const s = setup();
    const input = s.input();
    const pending = s.access.open(input);
    (input as { document: string }).document = s.f.b.document;
    (input as { token: string }).token = 'changed';
    ok(await pending);
    failed(await s.access.open(s.input()), 'document-busy');
  });

  test('each host field is read once, so a changing accessor cannot split check and use', async () => {
    const s = setup();
    const base = s.input();
    const reads = new Map<string, number>();
    const count = (key: string): number => {
      const n = reads.get(key) ?? 0;
      reads.set(key, n + 1);
      return n;
    };
    const input = {} as OpenReadInput;
    for (const key of ['token', 'tenant', 'principal', 'upload'] as const) {
      Object.defineProperty(input, key, {
        enumerable: true,
        get: () => (count(key), base[key]),
      });
    }
    // The first read names tenant A's document. Any later read would name tenant B's.
    Object.defineProperty(input, 'document', {
      enumerable: true,
      get: () => (count('document') === 0 ? s.f.a.document : s.f.b.document),
    });
    let factories = 0;
    const upload = chunks([2, 2]);
    const counted: AsyncIterable<Uint8Array> = {
      get [Symbol.asyncIterator]() {
        factories += 1;
        return factories === 1 ? () => upload : () => chunks([9]);
      },
    };
    Object.defineProperty(base, 'upload', { value: { declaredBytes: 4, chunks: counted } });
    ok(await s.access.open(input));
    expect(Object.fromEntries(reads)).toEqual({
      token: 1,
      tenant: 1,
      principal: 1,
      upload: 1,
      document: 1,
    });
    expect(factories).toBe(1);
    expect(s.backend.received.map((chunk) => chunk.byteLength)).toEqual([2, 2]);
    failed(await s.access.open(s.input()), 'document-busy');
  });

  test('the backend gets copies of upload chunks, also of a subclass view', async () => {
    const s = setup();
    const shared = new Uint8Array(4).fill(9);
    const view = Buffer.from(shared.buffer, 0, 2);
    async function* host(): AsyncGenerator<Uint8Array> {
      yield view;
      view.fill(0);
      yield shared.subarray(2);
      shared.fill(0);
    }
    ok(await s.access.open(s.input({ upload: { declaredBytes: 4, chunks: host() } })));
    expect(s.backend.received.map((chunk) => [...chunk])).toEqual([
      [9, 9],
      [9, 9],
    ]);
    for (const chunk of s.backend.received) {
      expect(chunk.constructor).toBe(Uint8Array);
      expect(chunk.buffer).not.toBe(shared.buffer);
    }
  });

  test('the read request is parsed once into the backend form', async () => {
    const s = setup();
    const { handle } = ok(await s.access.open(s.input()));
    const request = { row: 5 };
    const hold = deferred();
    s.backend.holdRead = hold;
    const pending = s.access.read(handle, s.token, request);
    request.row = 999;
    hold.resolve();
    expect(ok(await pending).page.row).toBe(5);
    failed(await s.access.read(handle, s.token, { row: -1 }), 'invalid-request', 'admission');
    failed(await s.access.read(handle, s.token, 'row 1'), 'invalid-request');
    expect(s.backend.reads).toHaveLength(1);
  });

  test('malformed open input is refused before admission', async () => {
    const s = setup();
    const checks = s.f.authority.counters().grantChecks;
    const bad: unknown[] = [
      null,
      {},
      { ...s.input(), upload: null },
      { ...s.input(), upload: { declaredBytes: -1, chunks: chunks([]) } },
      { ...s.input(), upload: { declaredBytes: 1.5, chunks: chunks([]) } },
      { ...s.input(), upload: { declaredBytes: 4, chunks: [new Uint8Array(4)] } },
      { ...s.input(), tenant: 7 },
    ];
    for (const input of bad)
      failed(await s.access.open(input as never), 'invalid-request', 'admission');
    expect(s.f.authority.counters().grantChecks).toBe(checks);
    expect(s.backend.opens).toHaveLength(0);
  });
});

describe('backend faults are typed and release everything', () => {
  test('a throwing open is backend-failed and still closes the backend session', async () => {
    const s = setup();
    s.backend.faults.add('open');
    failed(await s.access.open(s.input()), 'backend-failed', 'execution');
    expect(s.backend.closes).toHaveLength(1);
    expect(s.access.counters().sessionsOpen).toBe(0);
    s.expectSettled();
    s.backend.faults.delete('open');
    ok(await s.access.open(s.input()));
  });

  test('a malformed open reply is backend-failed', async () => {
    for (const reply of [
      { ok: true, epoch: -1, revision: 1, summary: { bytes: 0 } },
      { ok: true, epoch: 1, revision: 1.5, summary: { bytes: 0 } },
      { ok: true, epoch: '1', revision: 1, summary: { bytes: 0 } },
      { ok: false, failure: 'package' },
    ]) {
      const s = setup();
      s.backend.openReply = reply as never;
      failed(await s.access.open(s.input()), 'backend-failed');
      expect(s.backend.closes).toHaveLength(1);
      s.expectSettled();
    }
  });

  test('a throwing read or parse keeps the session usable', async () => {
    const s = setup();
    const { handle } = ok(await s.access.open(s.input()));
    s.backend.faults.add('read');
    failed(await s.access.read(handle, s.token, { row: 1 }), 'backend-failed');
    s.backend.faults.clear();
    s.backend.faults.add('parse');
    failed(await s.access.read(handle, s.token, { row: 1 }), 'invalid-request');
    s.backend.faults.clear();
    ok(await s.access.read(handle, s.token, { row: 1 }));
    s.expectSettled();
  });

  test('a throwing close fails closed: typed failure, lock kept, a later close retries', async () => {
    const s = setup();
    const { handle } = ok(await s.access.open(s.input()));
    s.backend.faults.add('close');
    failed(await s.access.close(handle), 'close-failed', 'execution');
    expect(s.access.counters()).toMatchObject({
      backendCloses: 1,
      backendCloseFailures: 1,
      sessionsOpen: 1,
      sessionsRetained: 1,
    });
    failed(await s.access.open(s.input()), 'document-busy');
    s.backend.faults.clear();
    ok(await s.access.close(handle));
    expect(s.access.counters()).toMatchObject({ closeRetries: 1, sessionsOpen: 0 });
    ok(await s.access.open(s.input()));
  });
});

describe('close and dispose during work', () => {
  test('close during a read aborts it, discards the late page and closes after the read', async () => {
    const s = setup();
    const { handle } = ok(await s.access.open(s.input()));
    s.backend.holdRead = deferred();
    const pending = s.access.read(handle, s.token, { row: 1 });
    await tick();
    const closing = s.access.close(handle);
    failed(await pending, 'session-closed', 'publication');
    ok(await closing);
    expect(s.backend.signals.at(-1)!.aborted).toBe(true);
    expect(s.backend.discarded).toEqual([{ row: 1, session: 1 }]);
    expect(s.backend.log.slice(-2)).toEqual(['replied:1', 'close:1']);
    expect(s.access.counters()).toMatchObject({
      readsAborted: 1,
      pagesDelivered: 0,
      pagesDiscarded: 1,
    });
    s.expectSettled();
  });

  test('a throwing discard changes no outcome', async () => {
    const s = setup();
    const { handle } = ok(await s.access.open(s.input()));
    s.backend.faults.add('discard');
    s.backend.holdRead = deferred();
    const pending = s.access.read(handle, s.token, { row: 1 });
    await tick();
    const closing = s.access.close(handle);
    failed(await pending, 'session-closed');
    ok(await closing);
    s.expectSettled();
  });

  test('dispose during an open refuses it and closes the backend session once', async () => {
    const s = setup();
    s.backend.holdOpen = deferred();
    const pending = s.access.open(s.input());
    await tick();
    await s.access.dispose();
    failed(await pending, 'session-closed');
    expect(s.backend.closes).toHaveLength(1);
    expect(s.backend.signals[0]!.aborted).toBe(true);
    failed(await s.access.open(s.input()), 'session-closed', 'admission');
    expect(s.access.counters().sessionsOpen).toBe(0);
    s.expectSettled();
  });

  test('dispose during an upload stops the pull before the next chunk', async () => {
    const s = setup();
    let pulled = 0;
    const gate = deferred();
    async function* host(): AsyncGenerator<Uint8Array> {
      pulled += 1;
      yield new Uint8Array(2);
      await gate.promise;
      pulled += 1;
      yield new Uint8Array(2);
    }
    const pending = s.access.open(s.input({ upload: { declaredBytes: 4, chunks: host() } }));
    await tick();
    const disposing = s.access.dispose();
    gate.resolve();
    failed(await pending, 'session-closed', 'staging');
    await disposing;
    expect(s.backend.received).toHaveLength(1);
    expect(s.backend.closes).toHaveLength(1);
    s.expectSettled();
    expect(pulled).toBe(2);
  });

  test('dispose closes open sessions and refuses their handles', async () => {
    const s = setup();
    const { handle } = ok(await s.access.open(s.input()));
    await s.access.dispose();
    failed(await s.access.read(handle, s.token, { row: 1 }), 'session-closed');
    failed(await s.access.close(handle), 'session-closed');
    expect(s.backend.closes).toHaveLength(1);
  });
});
