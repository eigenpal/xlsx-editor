/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Stable owner ordinals: a reopen reaches the same backend memory (budgets, charges, request
// floors), a session ordinal is fresh on every open, and the owner tables stay bounded without
// forgetting an owner that the backend still remembers.

import { describe, expect, test } from 'bun:test';
import { value } from '../../authority/__tests__/support.ts';
import type { DocumentId, GrantToken } from '../../authority/identity.ts';
import { Ordinals, OwnerTable, RECLAIM_CHECKS, type OwnerKey } from '../ordinals.ts';
import type { BackendKey } from '../types.ts';
import { deferred, failed, ok, setup, tick, type Setup } from './support.ts';

/** A new document of tenant A, with a grant for it. */
function another(s: Setup): { document: DocumentId; token: GrantToken } {
  const document = value(s.f.authority.registerDocument(s.f.a.tenant));
  return { document, token: s.f.grant({ ...s.f.a, document }, {}) };
}

/** Opens, reads once and closes; gives the backend key of that session. */
async function cycle(s: Setup, owner?: { document: DocumentId; token: GrantToken }) {
  const token = owner?.token ?? s.token;
  const opened = ok(await s.access.open(s.input(owner ?? {})));
  ok(await s.access.read(opened.handle, token, { row: 1 }));
  ok(await s.access.close(opened.handle));
  return { key: s.backend.opens.at(-1)!, handle: opened.handle, token };
}

const ownerOf = (key: BackendKey) => ({ tenant: key.tenant, workbook: key.workbook });

describe('stable owner ordinals across reopens', () => {
  test('300 sequential reopens reach one owner, each with a fresh session', async () => {
    const s = setup();
    const keys: BackendKey[] = [];
    let previous: Awaited<ReturnType<typeof cycle>> | null = null;
    for (let n = 0; n < 300; n += 1) {
      const done = await cycle(s);
      keys.push(done.key);
      // An old handle stays dead after its document was opened again.
      if (previous !== null) {
        failed(await s.access.read(previous.handle, s.token, { row: 1 }), 'session-closed');
        failed(await s.access.close(previous.handle), 'session-closed');
      }
      previous = done;
    }
    expect(new Set(keys.map((key) => `${key.tenant}/${key.workbook}`)).size).toBe(1);
    const sessions = keys.map((key) => key.session);
    expect(new Set(sessions).size).toBe(300);
    expect(sessions.every((session, i) => i === 0 || session > sessions[i - 1]!)).toBe(true);
    expect(s.access.counters()).toMatchObject({
      sessionsOpen: 0,
      ownerTenants: 1,
      ownerDocuments: 1,
      ownersForgotten: 0,
      ownerRefusals: 0,
      backendReads: 300,
    });
    // Nothing was dropped, so the backend was never asked.
    expect(s.backend.ownerChecks).toHaveLength(0);
    s.expectSettled();
  });

  test('a close with a read in flight keeps the owner, and the reopen reaches it', async () => {
    const s = setup();
    const keys: BackendKey[] = [];
    for (let n = 0; n < 50; n += 1) {
      const { handle } = ok(await s.access.open(s.input()));
      keys.push(s.backend.opens.at(-1)!);
      s.backend.holdRead = deferred();
      const reading = s.access.read(handle, s.token, { row: 1 });
      await tick();
      ok(await s.access.close(handle));
      failed(await reading, 'session-closed');
      s.backend.holdRead = null;
    }
    expect(new Set(keys.map((key) => key.workbook)).size).toBe(1);
    expect(s.access.counters()).toMatchObject({ readsAborted: 50, ownerDocuments: 1 });
  });

  test('a failed open keeps the owner for the next open', async () => {
    const s = setup();
    s.backend.faults.add('open');
    failed(await s.access.open(s.input()), 'backend-failed');
    s.backend.faults.clear();
    const { key } = await cycle(s);
    expect(ownerOf(key)).toEqual(ownerOf(s.backend.opens[0]!));
    expect(key.session).not.toBe(s.backend.opens[0]!.session);
  });

  test('a second document of the tenant shares the tenant ordinal, never the workbook', async () => {
    const s = setup();
    const peer = another(s);
    const opened = ok(await s.access.open(s.input(peer)));
    const peerKey = s.backend.opens[0]!;
    const keys: BackendKey[] = [];
    for (let n = 0; n < 40; n += 1) keys.push((await cycle(s)).key);
    expect(new Set(keys.map((key) => key.workbook)).size).toBe(1);
    expect(keys[0]!.tenant).toBe(peerKey.tenant);
    expect(keys[0]!.workbook).not.toBe(peerKey.workbook);
    ok(await s.access.read(opened.handle, peer.token, { row: 1 }));
    expect(s.access.counters()).toMatchObject({ ownerTenants: 1, ownerDocuments: 2 });
  });

  test('tenants never share an ordinal, and a valid second tenant opens beside the first', async () => {
    const s = setup();
    const a = await cycle(s);
    const tokenB = s.f.grant(s.f.b, {});
    const inputB = { token: tokenB, tenant: s.f.b.tenant, document: s.f.b.document };
    for (let n = 0; n < 20; n += 1) {
      const { handle } = ok(await s.access.open(s.input(inputB)));
      ok(await s.access.read(handle, tokenB, { row: 1 }));
      ok(await s.access.close(handle));
    }
    const b = s.backend.opens.at(-1)!;
    expect(b.tenant).not.toBe(a.key.tenant);
    expect([a.key.tenant, a.key.workbook]).not.toContain(b.workbook);
    expect(s.access.counters()).toMatchObject({ ownerTenants: 2, ownerDocuments: 2 });
    // The first tenant still reaches its own owner.
    expect(ownerOf((await cycle(s)).key)).toEqual(ownerOf(a.key));
  });

  test('two opens of one owner at once: the second is refused, the owner is unchanged', async () => {
    const s = setup();
    s.backend.holdOpen = deferred();
    const first = s.access.open(s.input());
    await tick();
    failed(await s.access.open(s.input()), 'document-busy', 'admission');
    s.backend.holdOpen.resolve();
    s.backend.holdOpen = null;
    const { handle } = ok(await first);
    expect(s.backend.opens).toHaveLength(1);
    ok(await s.access.close(handle));
    expect(ownerOf((await cycle(s)).key)).toEqual(ownerOf(s.backend.opens[0]!));
    expect(s.access.counters().ownerDocuments).toBe(1);
  });

  test('dispose keeps the owners, and no backend check runs', async () => {
    const s = setup();
    await cycle(s);
    const { handle } = ok(await s.access.open(s.input(another(s))));
    expect(await s.access.dispose()).toEqual({ retained: 0 });
    failed(await s.access.read(handle, s.token, { row: 1 }), 'session-closed');
    failed(await s.access.open(s.input()), 'session-closed');
    expect(s.access.counters()).toMatchObject({
      sessionsOpen: 0,
      ownerTenants: 1,
      ownerDocuments: 2,
    });
    expect(s.backend.ownerChecks).toHaveLength(0);
  });
});

describe('bounded owner tables', () => {
  test('a full tenant table refuses a new document while the backend remembers', async () => {
    const s = setup({ limits: { maxOwnerDocumentsPerTenant: 3 } });
    const owners = [another(s), another(s), another(s)];
    for (const owner of owners) await cycle(s, owner);
    const fourth = another(s);
    failed(await s.access.open(s.input(fourth)), 'limit-exceeded', 'admission');
    expect(s.access.counters()).toMatchObject({ ownerRefusals: 1, ownerDocuments: 3 });
    // Each owner without a session was asked once, the longest idle first.
    const asked = s.backend.ownerChecks.map((owner) => owner.workbook);
    const workbooks = s.backend.opens.map((key) => key.workbook);
    expect(asked).toEqual(workbooks);
    // The documents it remembers still reach their owners.
    for (const owner of owners) await cycle(s, owner);
    expect(new Set(s.backend.opens.map((key) => key.workbook)).size).toBe(3);
  });

  test('a forgotten owner goes, the longest idle first, and its number is never reused', async () => {
    const s = setup({ limits: { maxOwnerDocumentsPerTenant: 2 } });
    const first = another(s);
    const second = another(s);
    const old = (await cycle(s, first)).key;
    await cycle(s, second);
    s.backend.forgets = () => true;
    await cycle(s, another(s));
    expect(s.access.counters()).toMatchObject({ ownersForgotten: 1, ownerDocuments: 2 });
    expect(s.backend.ownerChecks).toEqual([{ tenant: old.tenant, workbook: old.workbook }]);
    // The forgotten document gets a new workbook ordinal, never an old number.
    s.backend.forgets = null;
    s.backend.ownerChecks.length = 0;
    failed(await s.access.open(s.input(first)), 'limit-exceeded');
    s.backend.forgets = () => true;
    const back = (await cycle(s, first)).key;
    expect(back.tenant).toBe(old.tenant);
    const used = new Set(s.backend.opens.slice(0, -1).map((key) => key.workbook));
    expect(used.has(back.workbook)).toBe(false);
  });

  test('the owner that has been idle longest goes first, also after a reuse', async () => {
    const s = setup({ limits: { maxOwnerDocuments: 2 } });
    const first = (await cycle(s)).key;
    const second = (await cycle(s, another(s))).key;
    // The first document is used again, so the second is now the longest idle.
    await cycle(s);
    s.backend.forgets = () => true;
    await cycle(s, another(s));
    expect(s.backend.ownerChecks).toEqual([ownerOf(second)]);
    expect(ownerOf((await cycle(s)).key)).toEqual(ownerOf(first));
  });

  test('an owner with a session is never asked about and never dropped', async () => {
    const s = setup({ limits: { maxOwnerDocumentsPerTenant: 2 } });
    const live = another(s);
    ok(await s.access.open(s.input(live)));
    const liveKey = s.backend.opens[0]!;
    await cycle(s);
    s.backend.forgets = () => true;
    await cycle(s, another(s));
    expect(s.backend.ownerChecks.some((owner) => owner.workbook === liveKey.workbook)).toBe(false);
    expect(s.access.counters()).toMatchObject({ ownerDocuments: 2, ownersForgotten: 1 });
    // Reopening the default document drops the idle third one. Then both owners are live, and a
    // new document is refused without a question.
    const held = ok(await s.access.open(s.input()));
    const before = s.backend.ownerChecks.length;
    failed(await s.access.open(s.input(another(s))), 'limit-exceeded');
    expect(s.backend.ownerChecks).toHaveLength(before);
    ok(await s.access.close(held.handle));
  });

  test('a throwing or non-true answer keeps the owner', async () => {
    for (const answer of ['throw', 1, 'true', {}] as const) {
      const s = setup({ limits: { maxOwnerDocumentsPerTenant: 1 } });
      await cycle(s);
      s.backend.forgets = () => {
        if (answer === 'throw') throw new Error('synthetic owner check fault');
        return answer as unknown as boolean;
      };
      failed(await s.access.open(s.input(another(s))), 'limit-exceeded');
      expect(s.access.counters()).toMatchObject({ ownerDocuments: 1, ownersForgotten: 0 });
    }
  });

  test('a throwing ownerForgotten getter keeps the owner', async () => {
    const s = setup({ limits: { maxOwnerDocumentsPerTenant: 1 } });
    await cycle(s);
    Object.defineProperty(s.backend, 'ownerForgotten', {
      configurable: true,
      get() {
        throw new Error('synthetic getter fault');
      },
    });
    failed(await s.access.open(s.input(another(s))), 'limit-exceeded');
    expect(s.access.counters().ownerDocuments).toBe(1);
  });

  test('the table limit holds when the tenant limit is above it', async () => {
    const s = setup({ limits: { maxOwnerDocuments: 2, maxOwnerDocumentsPerTenant: 64 } });
    await cycle(s);
    await cycle(s, another(s));
    failed(await s.access.open(s.input(another(s))), 'limit-exceeded');
  });
});

describe('the owner table', () => {
  const limits = { tenants: 4, documents: 100, documentsPerTenant: 100 };

  test('ordinals of tenants and documents are distinct and never reused', () => {
    const asked: OwnerKey[] = [];
    const table = new OwnerTable(limits, new Ordinals(), (owner) => {
      asked.push(owner);
      return true;
    });
    const a = table.acquire('t1', 'd1')!;
    const b = table.acquire('t2', 'd1')!;
    // The same document name under another tenant is another owner.
    expect(b.tenant).not.toBe(a.tenant);
    expect(b.workbook).not.toBe(a.workbook);
    expect(table.acquire('t1', 'd1')).toEqual(a);
    table.release('t1', 'd1');
    table.release('t1', 'd1');
    // Extra releases change nothing.
    table.release('t1', 'd1');
    table.release('t1', 'missing');
    expect(table.documentTotal).toBe(2);
    expect(asked).toHaveLength(0);
  });

  test('an extra release cannot keep an owner from going idle', () => {
    const table = new OwnerTable(
      { tenants: 4, documents: 1, documentsPerTenant: 4 },
      new Ordinals(),
      () => true
    );
    table.acquire('t1', 'd1');
    table.release('t1', 'd1');
    table.release('t1', 'd1');
    table.acquire('t1', 'd1');
    table.release('t1', 'd1');
    // The owner is idle again, so a new document can take its place.
    expect(table.acquire('t1', 'd2')).not.toBeNull();
    expect(table.forgotten).toBe(1);
  });

  test('one open asks the backend at most RECLAIM_CHECKS times', () => {
    let asked = 0;
    const table = new OwnerTable(limits, new Ordinals(), () => {
      asked += 1;
      return false;
    });
    for (let n = 0; n < 100; n += 1) {
      table.acquire('t1', `d${n}`);
      table.release('t1', `d${n}`);
    }
    expect(table.acquire('t1', 'd100')).toBeNull();
    expect(asked).toBe(RECLAIM_CHECKS);
    expect(table.documentTotal).toBe(100);
  });

  test('a tenant goes only after the backend forgot its documents and then the tenant', () => {
    const answers = new Map<string, boolean>();
    const asked: string[] = [];
    const table = new OwnerTable({ ...limits, tenants: 1 }, new Ordinals(), (owner) => {
      const name = owner.workbook === undefined ? `t${owner.tenant}` : `w${owner.workbook}`;
      asked.push(name);
      return answers.get(name) === true;
    });
    const first = table.acquire('t1', 'd1')!;
    // A tenant with a session never goes.
    expect(table.acquire('t2', 'd1')).toBeNull();
    expect(asked).toEqual([]);
    table.release('t1', 'd1');
    expect(table.acquire('t2', 'd1')).toBeNull();
    expect(asked).toEqual([`w${first.workbook}`]);
    answers.set(`w${first.workbook}`, true);
    asked.length = 0;
    // The document goes, the tenant stays while the backend remembers it.
    expect(table.acquire('t2', 'd1')).toBeNull();
    expect(asked).toEqual([`w${first.workbook}`, `t${first.tenant}`]);
    expect(table.documentTotal).toBe(0);
    expect(table.tenantCount).toBe(1);
    answers.set(`t${first.tenant}`, true);
    const second = table.acquire('t2', 'd1')!;
    expect(second.tenant).not.toBe(first.tenant);
    expect(table.tenantCount).toBe(1);
    expect(table.forgotten).toBe(2);
  });

  test('the table holds at most its limits, also under many tenants and documents', () => {
    const table = new OwnerTable(
      { tenants: 8, documents: 16, documentsPerTenant: 4 },
      new Ordinals(),
      () => true
    );
    for (let n = 0; n < 1000; n += 1) {
      const tenant = `t${n % 13}`;
      const document = `d${n % 7}`;
      if (table.acquire(tenant, document) !== null) table.release(tenant, document);
      expect(table.tenantCount).toBeLessThanOrEqual(8);
      expect(table.documentTotal).toBeLessThanOrEqual(16);
    }
  });
});
