/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The open side of the execution check, and the cleanup retry of a failed open whose handle the
// host never got.

import { describe, expect, test } from 'bun:test';
import { value } from '../../authority/__tests__/support.ts';
import { deferred, failed, ok, setup, tick, type Setup } from './support.ts';

/** Opens a session on a new document of tenant A. */
async function openAnother(s: Setup) {
  const document = value(s.f.authority.registerDocument(s.f.a.tenant));
  const token = s.f.grant({ ...s.f.a, document }, {});
  return s.access.open(s.input({ token, document }));
}

/** Fails one open and its cleanup handoff, so the failed open keeps the document lock. */
async function retainFailedOpen(s: Setup): Promise<void> {
  s.backend.faults.add('open');
  s.backend.faults.add('close');
  failed(await s.access.open(s.input()), 'backend-failed');
  s.backend.faults.delete('open');
  expect(s.access.counters()).toMatchObject({ sessionsOpen: 1, sessionsRetained: 1 });
}

describe('checkExecution during the open', () => {
  test('each launch step checks the grant at execution', async () => {
    const counts: number[] = [];
    for (const launches of [0, 2]) {
      const s = setup();
      s.backend.launches = launches;
      ok(await s.access.open(s.input()));
      counts.push(s.access.counters().stageChecks.execution);
      expect(s.backend.log.filter((entry) => entry.startsWith('launch:'))).toHaveLength(launches);
    }
    expect(counts[1]! - counts[0]!).toBe(2);
  });

  test('a revocation at launch gives its exact refusal, and the backend session is closed', async () => {
    const s = setup();
    s.backend.launches = 1;
    s.backend.onLaunch = () => s.f.authority.revokeGrant(s.token);
    failed(await s.access.open(s.input()), 'revoked', 'execution');
    expect(s.backend.closes).toHaveLength(1);
    expect(s.access.counters().sessionsOpen).toBe(0);
    s.expectSettled();
  });

  test('a close inside a launch step stops the open', async () => {
    const s = setup();
    s.backend.launches = 1;
    let disposing: Promise<unknown> | null = null;
    s.backend.onLaunch = () => {
      disposing = s.access.dispose();
    };
    failed(await s.access.open(s.input()), 'session-closed');
    expect(await disposing!).toEqual({ retained: 0 });
    expect(s.backend.closes).toHaveLength(1);
  });

  test('the check is false after the open ends, and counts nothing', async () => {
    const s = setup();
    ok(await s.access.open(s.input()));
    const checks = s.access.counters().stageChecks.execution;
    expect(s.backend.lastOpenCheck?.()).toBe(false);
    expect(s.access.counters().stageChecks.execution).toBe(checks);
  });

  test('after an upload stop the check records nothing: the upload refusal wins', async () => {
    const s = setup();
    let answer: boolean | null = null;
    s.backend.open = async (_key, upload, _signal, checkExecution) => {
      try {
        for await (const chunk of upload.chunks) void chunk;
      } catch {
        // The upload stopped.
      }
      answer = checkExecution?.() ?? null;
      return { ok: false, failure: 'cancelled' };
    };
    const checks = s.access.counters().stageChecks.execution;
    const upload = { declaredBytes: 4, chunks: chunks8() };
    failed(await s.access.open(s.input({ upload })), 'upload-too-large', 'staging');
    expect(answer as boolean | null).toBe(false);
    expect(s.access.counters().stageChecks.execution).toBe(checks + 1);
  });

  test('an execution refusal before an upload stop is the one the host gets', async () => {
    const s = setup();
    s.backend.open = async (_key, upload, _signal, checkExecution) => {
      const iterator = upload.chunks[Symbol.asyncIterator]();
      await iterator.next();
      s.f.authority.revokeGrant(s.token);
      checkExecution?.();
      try {
        // The upload now stops at its own staging check.
        await iterator.next();
      } catch {
        // Stopped.
      }
      return { ok: false, failure: 'cancelled' };
    };
    failed(await s.access.open(s.input()), 'revoked', 'execution');
  });

  test('a check kept past the end of the backend open answers false', async () => {
    const s = setup();
    const original = s.backend.open.bind(s.backend);
    let kept: (() => boolean) | null = null;
    let returned = false;
    let answer: boolean | null = null;
    s.backend.open = async (key, upload, signal, checkExecution) => {
      kept = checkExecution ?? null;
      const reply = await original(key, upload, signal);
      returned = true;
      return reply;
    };
    const clock = s.f.clock;
    // The publication checkpoint reads the clock while the session is still opening.
    clock.now = () => {
      if (returned && kept !== null && answer === null) {
        answer = false;
        answer = kept();
      }
      return clock.time;
    };
    const before = s.access.counters().stageChecks.execution;
    ok(await s.access.open(s.input()));
    expect(answer as boolean | null).toBe(false);
    expect(s.access.counters().stageChecks.execution - before).toBe(1);
  });

  test('the first execution refusal wins over a later one', async () => {
    const s = setup();
    const answers: boolean[] = [];
    let disposing: Promise<unknown> | null = null;
    s.backend.open = async (_key, upload, _signal, checkExecution) => {
      for await (const chunk of upload.chunks) void chunk;
      s.f.authority.revokeGrant(s.token);
      answers.push(checkExecution?.() ?? true);
      // A close after the first refusal: a new check would see `session-closed` instead.
      disposing = s.access.dispose();
      answers.push(checkExecution?.() ?? true);
      return { ok: false, failure: 'cancelled' };
    };
    const before = s.access.counters().stageChecks.execution;
    failed(await s.access.open(s.input()), 'revoked', 'execution');
    expect(answers).toEqual([false, false]);
    // The facade check before the backend call, and one check from the backend.
    expect(s.access.counters().stageChecks.execution - before).toBe(2);
    expect(await disposing!).toEqual({ retained: 0 });
  });
});

/** One chunk of 8 bytes, over a declared size of 4. */
async function* chunks8(): AsyncGenerator<Uint8Array> {
  yield new Uint8Array(8);
}

describe('cleanup retry of a failed open', () => {
  test('a wrong principal cannot trigger cleanup for a different owner', async () => {
    const s = setup({ limits: { maxOwnerDocuments: 1 } });
    await retainFailedOpen(s);
    s.backend.faults.clear();
    const document = value(s.f.authority.registerDocument(s.f.a.tenant));
    const token = s.f.grant({ ...s.f.a, document }, {});
    failed(
      await s.access.open(s.input({ document, token, principal: 'user-2' })),
      'wrong-principal'
    );
    expect(s.backend.closes).toHaveLength(1);
    expect(await s.access.dispose()).toEqual({ retained: 0 });
    s.expectSettled();
  });

  test('an unavailable slot cannot hide a second slot that the backend can close', async () => {
    const s = setup({ limits: { maxSessions: 2 } });
    s.backend.faults.add('open');
    s.backend.faults.add('close');
    failed(await s.access.open(s.input()), 'backend-failed');
    failed(await openAnother(s), 'backend-failed');
    s.backend.faults.clear();
    const close = s.backend.close.bind(s.backend);
    s.backend.close = async (key) => {
      await close(key);
      if (key.session === 1) throw new Error('still held');
    };
    failed(await openAnother(s), 'limit-exceeded');
    expect(s.backend.closes.map((key) => key.session)).toEqual([1, 2, 1]);
    ok(await openAnother(s));
    expect(s.backend.closes.map((key) => key.session)).toEqual([1, 2, 1, 2]);
    // The failed caller still owns its exact lock, regardless of rotation.
    s.backend.close = close;
    ok(await s.access.open(s.input()));
    expect(s.backend.closes.map((key) => key.session)).toEqual([1, 2, 1, 2, 1]);
    expect(await s.access.dispose()).toEqual({ retained: 0 });
    s.expectSettled();
  });

  for (const limit of [
    'maxOwnerDocuments',
    'maxOwnerDocumentsPerTenant',
    'maxOwnerTenants',
  ] as const) {
    test(`an unissued owner can release a full ${limit} table before session capacity`, async () => {
      const s = setup({ limits: { [limit]: 1 } });
      s.backend.forgets = () => true;
      await retainFailedOpen(s);
      s.backend.faults.clear();
      const scope = limit === 'maxOwnerTenants' ? s.f.b : s.f.a;
      const document = value(s.f.authority.registerDocument(scope.tenant));
      const token = s.f.grant({ ...scope, document }, {});
      ok(await s.access.open(s.input({ tenant: scope.tenant, document, token })));
      expect(s.backend.closes.map((key) => key.session)).toEqual([1, 1]);
      expect(s.access.counters().sessionsRetained).toBe(0);
      expect(await s.access.dispose()).toEqual({ retained: 0 });
      s.expectSettled();
    });
  }

  test('a revoked launch with a refused cleanup does not block a fresh grant', async () => {
    const s = setup();
    s.backend.launches = 1;
    s.backend.onLaunch = () => s.f.authority.revokeGrant(s.token);
    s.backend.faults.add('close');
    failed(await s.access.open(s.input()), 'revoked', 'execution');
    expect(s.access.counters()).toMatchObject({ sessionsOpen: 1, sessionsRetained: 1 });
    s.backend.faults.delete('close');
    s.backend.onLaunch = null;
    const fresh = s.f.grant(s.f.a, {});
    ok(await s.access.open(s.input({ token: fresh })));
    expect(s.access.counters()).toMatchObject({
      closeRetries: 1,
      backendCloses: 2,
      sessionsOpen: 1,
      sessionsRetained: 0,
    });
    s.expectSettled();
  });

  test('one retry per admitted open; the lock stays while the backend refuses', async () => {
    const s = setup();
    await retainFailedOpen(s);
    for (let attempt = 1; attempt <= 2; attempt += 1) {
      failed(await s.access.open(s.input()), 'document-busy', 'admission');
      expect(s.access.counters()).toMatchObject({ closeRetries: attempt, sessionsRetained: 1 });
      expect(s.backend.closes).toHaveLength(1 + attempt);
    }
    expect(s.backend.opens).toHaveLength(1);
    s.backend.faults.clear();
    ok(await s.access.open(s.input()));
    expect(s.access.counters()).toMatchObject({ closeRetries: 3, sessionsRetained: 0 });
    expect(s.backend.opens).toHaveLength(2);
    s.expectSettled();
  });

  test('an open that admission refuses retries nothing', async () => {
    const s = setup();
    await retainFailedOpen(s);
    s.backend.faults.clear();
    s.f.authority.revokeGrant(s.token);
    failed(await s.access.open(s.input()), 'revoked', 'admission');
    expect(s.access.counters()).toMatchObject({ closeRetries: 0, sessionsRetained: 1 });
    expect(s.backend.closes).toHaveLength(1);
  });

  test('the retry waits for at most one turn, and keeps the lock until the backend answers', async () => {
    const s = setup();
    await retainFailedOpen(s);
    s.backend.faults.clear();
    s.backend.holdClose = deferred();
    failed(await s.access.open(s.input()), 'document-busy');
    expect(s.access.counters()).toMatchObject({ closeRetries: 1, sessionsOpen: 1 });
    s.backend.holdClose.resolve();
    s.backend.holdClose = null;
    await tick();
    expect(s.access.counters().sessionsOpen).toBe(0);
    ok(await s.access.open(s.input()));
  });

  test('a full facade retries the first failed open for a slot', async () => {
    const s = setup({ limits: { maxSessions: 1 } });
    await retainFailedOpen(s);
    s.backend.faults.clear();
    ok(await openAnother(s));
    expect(s.access.counters()).toMatchObject({ closeRetries: 1, sessionsOpen: 1 });
  });

  test('a session whose handle the host got is never retried by an open', async () => {
    const s = setup({ limits: { maxSessions: 1 } });
    const { handle } = ok(await s.access.open(s.input()));
    s.backend.faults.add('close');
    failed(await s.access.close(handle), 'close-failed');
    s.backend.faults.clear();
    failed(await s.access.open(s.input()), 'limit-exceeded', 'admission');
    failed(await openAnother(s), 'limit-exceeded', 'admission');
    expect(s.access.counters()).toMatchObject({ closeRetries: 0, sessionsRetained: 1 });
    expect(s.backend.closes).toHaveLength(1);
    // Its owner retries.
    ok(await s.access.close(handle));
    ok(await s.access.open(s.input()));
  });

  test('a dispose during the retry stops the open', async () => {
    const s = setup();
    await retainFailedOpen(s);
    s.backend.faults.clear();
    s.backend.holdClose = deferred();
    const opening = s.access.open(s.input());
    const disposing = s.access.dispose();
    failed(await opening, 'session-closed', 'admission');
    s.backend.holdClose.resolve();
    expect(await disposing).toEqual({ retained: 0 });
    expect(s.backend.opens).toHaveLength(1);
  });
});
