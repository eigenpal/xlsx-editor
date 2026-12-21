/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Session lifetime against the backend: sessions that the backend released on its own free
// their document lock and slot, and a refused close handoff keeps them until a retry succeeds.

import { describe, expect, test } from 'bun:test';
import { value } from '../../authority/__tests__/support.ts';
import type { BackendKey } from '../types.ts';
import { deferred, failed, ok, setup, tick, type Setup } from './support.ts';

/** Opens a session on a new document of tenant A. */
async function openAnother(s: Setup) {
  const document = value(s.f.authority.registerDocument(s.f.a.tenant));
  const token = s.f.grant({ ...s.f.a, document }, {});
  return { token, opened: ok(await s.access.open(s.input({ token, document }))) };
}

describe('sessions that the backend released', () => {
  test('a released session frees its lock and slot, and its handle is refused', async () => {
    const s = setup();
    const { handle } = ok(await s.access.open(s.input()));
    s.backend.releasedSessions.add(1);
    expect(s.access.counters()).toMatchObject({ sessionsOpen: 0, releasesConfirmed: 1 });
    failed(await s.access.read(handle, s.token, { row: 1 }), 'session-released', 'admission');
    failed(await s.access.close(handle), 'session-released', 'admission');
    // A released session needs no close, and its key is never checked again.
    expect(s.backend.closes).toHaveLength(0);
    const checks = s.backend.releaseChecks.length;
    s.access.counters();
    expect(s.backend.releaseChecks).toHaveLength(checks);
    ok(await s.access.open(s.input()));
    s.expectSettled();
  });

  test('each entry point sweeps: open, read and counters', async () => {
    for (const entry of ['open', 'read', 'counters'] as const) {
      const s = setup({ limits: { maxSessions: 1 } });
      const first = ok(await s.access.open(s.input()));
      s.backend.releasedSessions.add(1);
      if (entry === 'open') {
        ok(await s.access.open(s.input()));
      } else if (entry === 'read') {
        failed(await s.access.read(first.handle, s.token, { row: 1 }), 'session-released');
        expect(s.access.counters().sessionsOpen).toBe(0);
      } else {
        expect(s.access.counters().sessionsOpen).toBe(0);
      }
      expect(s.backend.reads).toHaveLength(0);
    }
  });

  test('released sessions never use up the slots', async () => {
    const s = setup({ limits: { maxSessions: 2 } });
    for (let n = 1; n <= 5; n += 1) {
      await openAnother(s);
      // The backend expires every session soon after open.
      s.backend.releasedSessions.add(n);
    }
    expect(s.access.counters()).toMatchObject({ sessionsOpen: 0, releasesConfirmed: 5 });
    expect(s.backend.opens).toHaveLength(5);
  });

  test('the check gets the exact key of each session, and frees only that session', async () => {
    const s = setup();
    const a = ok(await s.access.open(s.input()));
    const b = await openAnother(s);
    s.backend.releasedSessions.add(2);
    expect(s.access.counters().sessionsOpen).toBe(1);
    for (const key of s.backend.releaseChecks) {
      expect(s.backend.opens.some((opened) => opened === key)).toBe(true);
    }
    ok(await s.access.read(a.handle, s.token, { row: 1 }));
    failed(await s.access.read(b.opened.handle, b.token, { row: 1 }), 'session-released');
  });

  test('a sweep checks each session once and at most maxSessions keys', async () => {
    const s = setup({ limits: { maxSessions: 3 } });
    ok(await s.access.open(s.input()));
    await openAnother(s);
    await openAnother(s);
    const before = s.backend.releaseChecks.length;
    s.access.counters();
    expect(s.backend.releaseChecks.length - before).toBe(3);
  });

  test('no removal while a read is underway', async () => {
    const s = setup();
    const { handle } = ok(await s.access.open(s.input()));
    s.backend.holdRead = deferred();
    const reading = s.access.read(handle, s.token, { row: 1 });
    await tick();
    s.backend.releasedSessions.add(1);
    // A session with work underway is not even checked.
    const checks = s.backend.releaseChecks.length;
    expect(s.access.counters().sessionsOpen).toBe(1);
    expect(s.backend.releaseChecks).toHaveLength(checks);
    s.backend.holdRead.resolve();
    ok(await reading);
    expect(s.access.counters().sessionsOpen).toBe(0);
    s.expectSettled();
  });

  test('no removal while an open or a close is underway', async () => {
    const s = setup();
    s.backend.holdOpen = deferred();
    const opening = s.access.open(s.input());
    await tick();
    s.backend.releasedSessions.add(1);
    expect(s.access.counters().sessionsOpen).toBe(1);
    expect(s.backend.releaseChecks).toHaveLength(0);
    s.backend.holdOpen.resolve();
    const { handle } = ok(await opening);
    // The sweep inside counters freed the session once the open ended.
    expect(s.access.counters().sessionsOpen).toBe(0);
    failed(await s.access.close(handle), 'session-released');

    const t = setup();
    const second = ok(await t.access.open(t.input()));
    t.backend.holdClose = deferred();
    const closing = t.access.close(second.handle);
    await tick();
    t.backend.releasedSessions.add(1);
    expect(t.access.counters()).toMatchObject({ sessionsOpen: 1, releasesConfirmed: 0 });
    t.backend.holdClose.resolve();
    ok(await closing);
    expect(t.access.counters().sessionsOpen).toBe(0);
  });

  test('a throwing check is "not released"', async () => {
    const s = setup();
    ok(await s.access.open(s.input()));
    s.backend.releasedSessions.add(1);
    s.backend.faults.add('release');
    expect(s.access.counters().sessionsOpen).toBe(1);
    s.backend.faults.delete('release');
    expect(s.access.counters().sessionsOpen).toBe(0);
  });

  test('only an answer of exactly true is a release', async () => {
    const s = setup();
    ok(await s.access.open(s.input()));
    for (const answer of [1, 'true', {}, [true]]) {
      s.backend.isReleased = () => answer as unknown as boolean;
      expect(s.access.counters()).toMatchObject({ sessionsOpen: 1, releasesConfirmed: 0 });
    }
    s.backend.isReleased = () => true;
    expect(s.access.counters()).toMatchObject({ sessionsOpen: 0, releasesConfirmed: 1 });
  });

  test('a reentrant check cannot recurse, and a change inside it stops the removal', async () => {
    const s = setup();
    const { handle } = ok(await s.access.open(s.input()));
    let depth = 0;
    let closing: Promise<unknown> | null = null;
    s.backend.onReleaseCheck = () => {
      depth += 1;
      // A nested sweep does nothing; a close inside the check changes the session.
      s.access.counters();
      closing ??= s.access.close(handle);
      depth -= 1;
    };
    s.backend.releasedSessions.add(1);
    const checks = s.backend.releaseChecks.length;
    s.access.counters();
    expect(depth).toBe(0);
    expect(s.backend.releaseChecks.length - checks).toBe(1);
    // The close began inside the check, so the sweep left the session to that close.
    expect(s.access.counters().releasesConfirmed).toBe(0);
    s.backend.onReleaseCheck = null;
    // The close itself saw the release: the same result as after a sweep, and no backend close.
    failed((await closing!) as never, 'session-released', 'admission');
    expect(s.access.counters().sessionsOpen).toBe(0);
    expect(s.backend.closes).toHaveLength(0);
    expect(s.access.counters().releasesConfirmed).toBe(1);
  });
});

describe('refused close handoffs', () => {
  test('a dispose from an abort listener joins the close in flight', async () => {
    const s = setup();
    const open = s.backend.open.bind(s.backend);
    let disposing: Promise<unknown> | null = null;
    s.backend.open = async (key, upload, signal) => {
      signal.addEventListener('abort', () => {
        disposing ??= s.access.dispose();
      });
      return open(key, upload, signal);
    };
    const { handle } = ok(await s.access.open(s.input()));
    ok(await s.access.close(handle));
    expect(disposing).not.toBeNull();
    expect(await disposing!).toEqual({ retained: 0 });
    expect(s.backend.closes).toHaveLength(1);
    expect(s.access.counters()).toMatchObject({
      backendCloses: 1,
      closeRetries: 0,
      sessionsOpen: 0,
    });
  });

  test('a refused handoff keeps the lock, refuses reads, and a later close retries', async () => {
    const s = setup();
    const { handle } = ok(await s.access.open(s.input()));
    s.backend.faults.add('close');
    failed(await s.access.close(handle), 'close-failed', 'execution');
    failed(await s.access.read(handle, s.token, { row: 1 }), 'session-closed');
    failed(await s.access.open(s.input()), 'document-busy');
    failed(await s.access.close(handle), 'close-failed');
    expect(s.access.counters()).toMatchObject({
      closes: 2,
      closeRetries: 1,
      backendCloseFailures: 2,
      sessionsRetained: 1,
    });
    s.backend.faults.delete('close');
    ok(await s.access.close(handle));
    failed(await s.access.close(handle), 'session-closed');
    expect(s.access.counters()).toMatchObject({ sessionsOpen: 0, sessionsRetained: 0 });
    s.expectSettled();
  });

  test('a refused handoff is freed when the backend confirms the release', async () => {
    const s = setup();
    const { handle } = ok(await s.access.open(s.input()));
    s.backend.faults.add('close');
    failed(await s.access.close(handle), 'close-failed');
    s.backend.releasedSessions.add(1);
    expect(s.access.counters()).toMatchObject({ sessionsOpen: 0, releasesConfirmed: 1 });
    ok(await s.access.open(s.input()));
  });

  test('a close that throws after the backend released the session succeeds', async () => {
    const s = setup();
    const { handle } = ok(await s.access.open(s.input()));
    s.backend.faults.add('close');
    // The backend releases the session while it refuses the handoff.
    s.backend.onReleaseCheck = (key: BackendKey) => {
      if (s.backend.closes.length > 0) s.backend.releasedSessions.add(key.session);
    };
    ok(await s.access.close(handle));
    expect(s.access.counters()).toMatchObject({
      sessionsOpen: 0,
      backendCloseFailures: 1,
      releasesConfirmed: 1,
    });
  });

  test('dispose retries each refused handoff and reports what it kept', async () => {
    const s = setup();
    const { handle } = ok(await s.access.open(s.input()));
    await openAnother(s);
    s.backend.faults.add('close');
    failed(await s.access.close(handle), 'close-failed');
    expect(await s.access.dispose()).toEqual({ retained: 2 });
    expect(s.access.counters()).toMatchObject({ sessionsOpen: 2, sessionsRetained: 2 });
    failed(await s.access.open(s.input()), 'session-closed', 'admission');
    s.backend.faults.delete('close');
    expect(await s.access.dispose()).toEqual({ retained: 0 });
    expect(s.access.counters()).toMatchObject({ sessionsOpen: 0, closeRetries: 3 });
    s.expectSettled();
  });
});

describe('cleanup after a failed open', () => {
  test('a refused cleanup keeps the lock until the backend confirms the release', async () => {
    const s = setup();
    s.backend.faults.add('open');
    s.backend.faults.add('close');
    failed(await s.access.open(s.input()), 'backend-failed');
    expect(s.access.counters()).toMatchObject({ sessionsOpen: 1, sessionsRetained: 1 });
    s.backend.faults.delete('open');
    // The admitted open retries the cleanup once. The backend refuses it again: the lock stays.
    failed(await s.access.open(s.input()), 'document-busy');
    expect(s.access.counters()).toMatchObject({ closeRetries: 1, sessionsRetained: 1 });
    s.backend.releasedSessions.add(1);
    ok(await s.access.open(s.input()));
    expect(s.access.counters()).toMatchObject({ closeRetries: 1, releasesConfirmed: 1 });
    s.expectSettled();
  });

  test('a refused cleanup with no release check is freed by dispose', async () => {
    const s = setup();
    s.backend.faults.add('open');
    s.backend.faults.add('close');
    failed(await s.access.open(s.input()), 'backend-failed');
    s.backend.faults.clear();
    expect(await s.access.dispose()).toEqual({ retained: 0 });
    expect(s.access.counters().sessionsOpen).toBe(0);
  });

  test('a cleanup that the backend does not answer never holds the open', async () => {
    const s = setup();
    s.backend.faults.add('open');
    s.backend.holdClose = deferred();
    failed(await s.access.open(s.input()), 'backend-failed');
    // The lock stays until the close answers.
    expect(s.access.counters()).toMatchObject({ sessionsOpen: 1, backendCloses: 1 });
    s.expectSettled();
    s.backend.faults.clear();
    failed(await s.access.open(s.input()), 'document-busy');
    s.backend.holdClose.resolve();
    s.backend.holdClose = null;
    await tick();
    ok(await s.access.open(s.input()));
  });

  test('a session that the backend already released needs no cleanup close', async () => {
    const s = setup();
    s.backend.faults.add('open');
    s.backend.releasedSessions.add(1);
    failed(await s.access.open(s.input()), 'backend-failed');
    expect(s.backend.closes).toHaveLength(0);
    expect(s.access.counters()).toMatchObject({ sessionsOpen: 0, releasesConfirmed: 1 });
    s.backend.faults.clear();
    ok(await s.access.open(s.input()));
  });
});
