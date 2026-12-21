/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The owner check is a host callback: an open inside it cannot take a slot that the outer open
// counted. Reclaim is fair: owners that a backend keeps for good cannot hide owners that it forgot,
// and each order is the longest idle first.

import { describe, expect, test } from 'bun:test';
import { value } from '../../authority/__tests__/support.ts';
import type { DocumentId, GrantToken } from '../../authority/identity.ts';
import {
  Ordinals,
  OwnerTable,
  RECLAIM_CHECKS,
  type OwnerKey,
  type OwnerOrdinals,
} from '../ordinals.ts';
import { failed, ok, setup, type Setup } from './support.ts';

/** A new document of tenant A, with a grant for it. */
function another(s: Setup): { document: DocumentId; token: GrantToken } {
  const document = value(s.f.authority.registerDocument(s.f.a.tenant));
  return { document, token: s.f.grant({ ...s.f.a, document }, {}) };
}

/** Opens and closes one session of the owner. Gives its workbook ordinal. */
async function cycle(s: Setup, owner?: { document: DocumentId; token: GrantToken }) {
  const opened = ok(await s.access.open(s.input(owner ?? {})));
  ok(await s.access.close(opened.handle));
  return s.backend.opens.at(-1)!.workbook;
}

describe('an open inside the owner check', () => {
  const limits = { maxSessions: 1, maxOwnerDocuments: 1, maxOwnerDocumentsPerTenant: 1 };

  for (const target of ['same', 'other', 'idle'] as const) {
    test(`is refused (${target} document), and the outer open keeps its limits`, async () => {
      const s = setup({ limits });
      await cycle(s);
      const second = another(s);
      const third = another(s);
      let nested: Promise<unknown> | null = null;
      s.backend.forgets = () => {
        const input = target === 'same' ? second : target === 'other' ? third : {};
        nested ??= s.access.open(s.input(input));
        return true;
      };
      ok(await s.access.open(s.input(second)));
      failed((await nested!) as never, 'busy', 'admission');
      expect(s.backend.opens).toHaveLength(2);
      expect(s.access.counters()).toMatchObject({
        sessionsOpen: 1,
        ownerDocuments: 1,
        ownersForgotten: 1,
        ownerChecks: 1,
      });
      // The open after the check works as before.
      s.backend.forgets = null;
      expect(await s.access.dispose()).toEqual({ retained: 0 });
    });
  }

  test('a dispose inside it stops the outer open, and the new owner is idle', async () => {
    const s = setup({ limits });
    await cycle(s);
    let disposing: Promise<unknown> | null = null;
    s.backend.forgets = () => {
      disposing ??= s.access.dispose();
      return true;
    };
    failed(await s.access.open(s.input(another(s))), 'session-closed', 'admission');
    expect(await disposing!).toEqual({ retained: 0 });
    expect(s.backend.opens).toHaveLength(1);
    expect(s.access.counters()).toMatchObject({
      sessionsOpen: 0,
      ownerDocuments: 1,
      ownerDocumentsIdle: 1,
    });
    s.expectSettled();
  });

  test('the table refuses an acquire from inside a check, and a release there is safe', () => {
    let nested: unknown = 'not called';
    const table = new OwnerTable(
      { tenants: 4, documents: 2, documentsPerTenant: 2 },
      new Ordinals(),
      () => {
        nested = table.acquire('t1', 'd9');
        table.release('t1', 'd2');
        return true;
      }
    );
    table.acquire('t1', 'd1');
    table.release('t1', 'd1');
    table.acquire('t1', 'd2');
    expect(table.acquire('t1', 'd3')).not.toBeNull();
    expect(nested).toBeNull();
    // d1 went; d2 was released inside the check and is idle now.
    expect(table.documentTotal).toBe(2);
    expect(table.idleTotal).toBe(1);
    expect(table.forgotten).toBe(1);
  });
});

describe('fair reclaim', () => {
  test('64 tenants kept for good cannot starve 192 tenants that the backend forgot', () => {
    const retained = new Set<number>();
    let checks = 0;
    const table = new OwnerTable(
      { tenants: 256, documents: 256, documentsPerTenant: 64 },
      new Ordinals(),
      (owner) => {
        checks += 1;
        return !retained.has(owner.tenant);
      }
    );
    for (let n = 0; n < 256; n += 1) {
      const owner = table.acquire(`t${n}`, 'd')!;
      if (n < 64) retained.add(owner.tenant);
      table.release(`t${n}`, 'd');
    }
    // The first open spends its budget on the kept tenants, which then move to the end.
    expect(table.acquire('new0', 'd')).toBeNull();
    expect(checks).toBe(RECLAIM_CHECKS);
    let accepted = 0;
    for (let n = 1; n <= 192; n += 1) {
      const before = checks;
      if (table.acquire(`new${n}`, 'd') !== null) accepted += 1;
      table.release(`new${n}`, 'd');
      // One document check and one tenant check for each forgotten tenant.
      expect(checks - before).toBe(2);
    }
    expect(accepted).toBe(192);
    expect(table.tenantCount).toBe(256);
  });

  test('documents kept for good move to the end of the global order', () => {
    const kept = new Set<number>();
    const asked: number[] = [];
    const table = new OwnerTable(
      { tenants: 4, documents: 4, documentsPerTenant: 4 },
      new Ordinals(),
      (owner) => {
        asked.push(owner.workbook!);
        return !kept.has(owner.workbook!);
      }
    );
    const ordinals: number[] = [];
    for (let n = 1; n <= 4; n += 1) {
      ordinals.push(table.acquire('t1', `d${n}`)!.workbook);
      table.release('t1', `d${n}`);
    }
    kept.add(ordinals[0]!);
    kept.add(ordinals[1]!);
    table.acquire('t2', 'x1');
    expect(asked).toEqual([ordinals[0], ordinals[1], ordinals[2]]);
    asked.length = 0;
    table.acquire('t2', 'x2');
    // The fourth document is now the longest idle that was not refused last time.
    expect(asked).toEqual([ordinals[3]]);
  });

  test('a tenant scan visits the longest idle document first', () => {
    const asked: OwnerKey[] = [];
    const table = new OwnerTable(
      { tenants: 2, documents: 32, documentsPerTenant: 2 },
      new Ordinals(),
      (owner) => {
        asked.push(owner);
        return true;
      }
    );
    table.acquire('a', '1');
    table.release('a', '1');
    const second = table.acquire('a', '2')!;
    table.release('a', '2');
    table.acquire('a', '1');
    table.release('a', '1');
    table.acquire('a', '3');
    expect(asked).toEqual([second]);
  });

  test('a tenant that the backend keeps moves to the end of the tenant scan', () => {
    const asked: string[] = [];
    const name = (owner: OwnerKey) =>
      owner.workbook === undefined ? `t${owner.tenant}` : `w${owner.workbook}`;
    let kept = 0;
    const table: OwnerTable = new OwnerTable(
      { tenants: 3, documents: 8, documentsPerTenant: 4 },
      new Ordinals(),
      (owner: OwnerKey): boolean => {
        asked.push(name(owner));
        // Every document is forgotten; tenant a is kept for good.
        return owner.workbook !== undefined || owner.tenant !== kept;
      }
    );
    const a: OwnerOrdinals = table.acquire('a', '1')!;
    kept = a.tenant;
    table.release('a', '1');
    const b = table.acquire('b', '1')!;
    table.release('b', '1');
    const c = table.acquire('c', '1')!;
    table.release('c', '1');
    table.acquire('d', '1');
    expect(asked).toEqual([`w${a.workbook}`, `t${a.tenant}`, `w${b.workbook}`, `t${b.tenant}`]);
    table.release('d', '1');
    asked.length = 0;
    table.acquire('e', '1');
    // Tenant a moved behind tenant c: c goes, a is not asked again.
    expect(asked).toEqual([`w${c.workbook}`, `t${c.tenant}`]);
  });
});

describe('backend checks are contained', () => {
  test('the isReleased getter is read once per sweep, and a sweep inside it does nothing', async () => {
    const s = setup();
    const { handle } = ok(await s.access.open(s.input()));
    const check = s.backend.isReleased.bind(s.backend);
    let reads = 0;
    Object.defineProperty(s.backend, 'isReleased', {
      configurable: true,
      get() {
        reads += 1;
        s.access.counters();
        return check;
      },
    });
    const before = s.backend.releaseChecks.length;
    s.access.counters();
    expect(reads).toBe(1);
    expect(s.backend.releaseChecks.length - before).toBe(1);
    ok(await s.access.close(handle));
    s.expectSettled();
  });

  test('a sweep inside the isReleased answer or an owner check does nothing', async () => {
    const s = setup({ limits: { maxOwnerDocumentsPerTenant: 1 } });
    const { handle } = ok(await s.access.open(s.input()));
    let nested = 0;
    s.backend.onReleaseCheck = () => {
      nested += 1;
      if (nested === 1) s.access.counters();
    };
    s.access.counters();
    expect(nested).toBe(1);
    s.backend.onReleaseCheck = null;
    ok(await s.access.close(handle));
    // A released session of another tenant stays until a sweep outside the owner check.
    const tokenB = s.f.grant(s.f.b, {});
    ok(
      await s.access.open(
        s.input({ token: tokenB, tenant: s.f.b.tenant, document: s.f.b.document })
      )
    );
    let inside: number | null = null;
    s.backend.forgets = () => {
      // Released after the sweep at the start of this open: only a nested sweep could see it.
      s.backend.releasedSessions.add(2);
      inside = s.access.counters().sessionsOpen;
      return true;
    };
    ok(await s.access.open(s.input(another(s))));
    expect(inside as number | null).toBe(1);
    expect(s.access.counters().sessionsOpen).toBe(1);
  });
});

describe('dispose and sweeps around owner checks', () => {
  test('a dispose during admission stops the open before any owner check', async () => {
    const s = setup({ limits: { maxOwnerDocumentsPerTenant: 1 } });
    await cycle(s);
    // The grant is issued first: the clock below runs only inside the admission of the open.
    const target = s.input(another(s));
    const clock = s.f.clock;
    let disposing: Promise<unknown> | null = null;
    clock.now = () => {
      disposing ??= s.access.dispose();
      return clock.time;
    };
    failed(await s.access.open(target), 'session-closed', 'admission');
    await disposing;
    expect(s.backend.ownerChecks).toHaveLength(0);
    expect(s.access.counters().ownerChecks).toBe(0);
  });

  test('an abort listener inside a sweep starts no nested sweep', async () => {
    const s = setup();
    ok(await s.access.open(s.input()));
    ok(await s.access.open(s.input(another(s))));
    s.backend.signals[0]!.addEventListener('abort', () => s.access.counters());
    s.backend.releasedSessions.add(1);
    s.backend.releasedSessions.add(2);
    const before = s.backend.releaseChecks.length;
    expect(s.access.counters()).toMatchObject({ sessionsOpen: 0, releasesConfirmed: 2 });
    expect(s.backend.releaseChecks.length - before).toBe(2);
  });
});

describe('owner table edge cases', () => {
  test('a tenant with a session costs no check in the tenant scan', () => {
    let checks = 0;
    const table = new OwnerTable(
      { tenants: 1, documents: 8, documentsPerTenant: 4 },
      new Ordinals(),
      () => {
        checks += 1;
        return true;
      }
    );
    table.acquire('t1', 'live');
    table.acquire('t1', 'idle');
    table.release('t1', 'idle');
    expect(table.acquire('t2', 'd')).toBeNull();
    expect(checks).toBe(0);
    expect(table.documentTotal).toBe(2);
  });

  test('an extra release never makes an owner with a holder idle', () => {
    const table = new OwnerTable(
      { tenants: 4, documents: 4, documentsPerTenant: 4 },
      new Ordinals(),
      () => true
    );
    table.acquire('t1', 'd1');
    table.release('t1', 'd1');
    table.release('t1', 'd1');
    table.acquire('t1', 'd1');
    table.acquire('t1', 'd1');
    table.release('t1', 'd1');
    // One holder remains.
    expect(table.idleTotal).toBe(0);
  });
});
