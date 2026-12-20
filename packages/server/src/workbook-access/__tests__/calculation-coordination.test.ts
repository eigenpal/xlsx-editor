/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The coordination of the explicit calculation facade (server task 3.7) with the reads, the host
// signal, the writes and the session close: one `maxReadsTotal` bound for reads and calculations,
// no answer after an abort at any stage, and no answer after a write that ended `uncertain`. A
// synthetic backend double; no worker or process starts here.
import { describe, expect, test } from 'bun:test';
import { fixture } from '../../authority/__tests__/support.ts';
import { success } from '../../supervisor/__tests__/calculation-host.ts';
import { createWorkbookSaveAccess } from '../access.ts';
import { ReadSlots } from '../read-slots.ts';
import { FakeEditBackend, GENERATION } from './edit-support.ts';
import type { BackendCalculateResult, BackendSaveResult } from '../types.ts';
import { chunks, deferred, type Deferred } from './support.ts';

const OPS = ['workbook.read', 'workbook.edit', 'workbook.calculate'] as const;

/** The arguments of one backend calculation. */
interface CalculateCall {
  readonly signal: AbortSignal;
  readonly checkExecution: () => boolean;
}

/** A successful backend reply with this result sequence and writer token. */
const answered = (sequence: number, writerToken = 1): BackendCalculateResult => ({
  ok: true,
  epoch: 1,
  reply: success({
    sequence,
    generation: GENERATION,
    revision: 7,
    writerToken,
    scope: 'workbook',
    contentDigest: 'cd'.repeat(32),
  }),
  joined: false,
});

async function accessSession(limits = { maxReadsTotal: 1, maxReadsPerSession: 2 }) {
  const f = fixture();
  const backend = new FakeEditBackend();
  const run = deferred();
  const calls: CalculateCall[] = [];
  const hooks: {
    /** Runs inside the backend call, before its reply: a test aborts or checks here. */
    during: ((call: CalculateCall) => void) | null;
    /** The reply of each call, by its position. */
    reply: (index: number) => BackendCalculateResult;
    /** When set, each call waits for its own hold instead of `run`. */
    holds: Deferred[] | null;
  } = { during: null, reply: () => answered(1), holds: null };
  const methods = {
    save: async (): Promise<BackendSaveResult> => ({ ok: false, failure: 'save-failed' }),
    calculate: async (
      _key: unknown,
      _request: unknown,
      signal: AbortSignal,
      checkExecution: () => boolean
    ): Promise<BackendCalculateResult> => {
      const call = { signal, checkExecution };
      const index = calls.push(call) - 1;
      if (hooks.holds === null) await run.promise;
      else {
        const hold = deferred();
        hooks.holds.push(hold);
        await hold.promise;
      }
      hooks.during?.(call);
      return hooks.reply(index);
    },
  };
  const access = createWorkbookSaveAccess({
    backend: Object.assign(backend, methods),
    host: f.authority,
    limits,
  });
  const token = f.grant(f.a, { operations: [...OPS] });
  const opened = await access.open({
    token,
    tenant: f.a.tenant,
    principal: 'user-1',
    document: f.a.document,
    upload: { declaredBytes: 4, chunks: chunks([2, 2]) },
  });
  if (!opened.ok) throw new Error('open');
  const handle = opened.value.handle;
  return {
    f,
    backend,
    run,
    calls,
    access,
    token,
    handle,
    hooks,
    calculate: (signal?: AbortSignal) =>
      access.calculate!(handle, token, {
        revision: 7,
        job: 'explicit',
        mode: 'manual',
        scope: { kind: 'workbook' },
        signal,
      }),
    read: () => access.read(handle, token, { row: 2 }),
  };
}
type Session = Awaited<ReturnType<typeof accessSession>>;

async function using(s: Session, body: () => Promise<void>): Promise<void> {
  try {
    await body();
  } finally {
    s.run.resolve();
    s.backend.holdRead?.resolve();
    await s.access.dispose();
  }
}

describe('one maxReadsTotal bound for reads and calculations', () => {
  test('a held calculation takes the only slot: a read is busy', async () => {
    const s = await accessSession();
    await using(s, async () => {
      const pending = s.calculate();
      expect(s.access.counters().readsInFlight).toBe(1);
      const read = await s.read();
      expect(read).toMatchObject({ ok: false, failure: 'busy', stage: 'admission' });
      expect(s.backend.reads).toHaveLength(0);
      s.run.resolve();
      expect((await pending).ok).toBe(true);
      // The slot is given back: the next read runs.
      expect(s.access.counters().readsInFlight).toBe(0);
      expect((await s.read()).ok).toBe(true);
    });
  });

  test('a held read takes the only slot: a calculation is busy', async () => {
    const s = await accessSession();
    s.backend.holdRead = deferred();
    await using(s, async () => {
      const pending = s.read();
      s.run.resolve();
      expect(await s.calculate()).toMatchObject({ ok: false, failure: 'busy' });
      expect(s.calls).toHaveLength(0);
      s.backend.holdRead!.resolve();
      expect((await pending).ok).toBe(true);
      expect((await s.calculate()).ok).toBe(true);
      expect(s.access.counters().readsInFlight).toBe(0);
    });
  });

  test('the control: two slots hold a calculation and a read together', async () => {
    const s = await accessSession({ maxReadsTotal: 2, maxReadsPerSession: 2 });
    await using(s, async () => {
      const pending = s.calculate();
      const read = await s.read();
      expect(read.ok).toBe(true);
      s.run.resolve();
      expect((await pending).ok).toBe(true);
    });
  });

  test('a close waits for the calculation, and the slot comes back', async () => {
    const s = await accessSession();
    await using(s, async () => {
      const pending = s.calculate();
      const closing = s.access.close(s.handle);
      expect(s.calls[0]!.signal.aborted).toBe(true);
      s.run.resolve();
      expect(await pending).toMatchObject({ ok: false, failure: 'session-closed' });
      expect((await closing).ok).toBe(true);
      expect(s.access.counters().readsInFlight).toBe(0);
    });
  });
});

describe('a host abort stops the answer at every stage', () => {
  test('an abort during the final grant check gives cancelled, not an answer', async () => {
    const s = await accessSession();
    await using(s, async () => {
      const c = new AbortController();
      const pending = s.calculate(c.signal);
      const now = s.f.clock.now.bind(s.f.clock);
      s.f.clock.now = () => {
        if (s.access.counters().stageChecks.delivery > 2) c.abort();
        return now();
      };
      s.run.resolve();
      expect(await pending).toMatchObject({ ok: false, failure: 'cancelled', stage: 'delivery' });
      expect(c.signal.aborted).toBe(true);
    });
  });

  test('a close during the final grant check gives session-closed, not an answer', async () => {
    const s = await accessSession();
    await using(s, async () => {
      const pending = s.calculate();
      const now = s.f.clock.now.bind(s.f.clock);
      let closing: Promise<unknown> | null = null;
      s.f.clock.now = () => {
        if (closing === null && s.access.counters().stageChecks.delivery > 2)
          closing = s.access.close(s.handle);
        return now();
      };
      s.run.resolve();
      expect(await pending).toMatchObject({ ok: false, failure: 'session-closed' });
      expect(closing).not.toBeNull();
      expect(s.access.counters().readsInFlight).toBe(0);
    });
  });

  test('an abort that an execution check sees stops the run there', async () => {
    const s = await accessSession();
    await using(s, async () => {
      const c = new AbortController();
      const checks: boolean[] = [];
      s.hooks.during = (call) => {
        c.abort();
        checks.push(call.checkExecution());
      };
      const pending = s.calculate(c.signal);
      s.run.resolve();
      expect(await pending).toMatchObject({ ok: false, failure: 'cancelled', stage: 'execution' });
      expect(checks).toEqual([false]);
      expect(s.calls[0]!.signal.aborted).toBe(true);
    });
  });

  test('the control: without an abort, the same run answers', async () => {
    const s = await accessSession();
    await using(s, async () => {
      const checks: boolean[] = [];
      s.hooks.during = (call) => {
        checks.push(call.checkExecution());
      };
      const pending = s.calculate(new AbortController().signal);
      s.run.resolve();
      const result = await pending;
      expect(result.ok).toBe(true);
      expect(checks).toEqual([true]);
    });
  });
});

describe('a write that ends uncertain during the run', () => {
  test('blocks a delayed successful answer', async () => {
    const s = await accessSession();
    await using(s, async () => {
      const pending = s.calculate();
      s.backend.writeReply = () => ({ ok: false, failure: 'uncertain' });
      const write = await s.access.write(s.handle, s.token, new Uint8Array([1]));
      expect(write).toMatchObject({ ok: false, failure: 'uncertain' });
      const publications = s.access.counters().stageChecks.publication;
      s.run.resolve();
      expect(await pending).toMatchObject({
        ok: false,
        failure: 'uncertain',
        stage: 'publication',
      });
      // The refusal comes right after the await: no grant check runs for a doomed answer.
      expect(s.access.counters().stageChecks.publication).toBe(publications);
    });
  });

  test('the control: a write refused without uncertainty keeps the answer', async () => {
    const s = await accessSession();
    await using(s, async () => {
      const pending = s.calculate();
      s.backend.commits = false;
      s.backend.writeReply = () => ({
        ok: true,
        epoch: 1,
        revision: 7,
        answer: { kind: 'refused', request: 1 },
      });
      await s.access.write(s.handle, s.token, new Uint8Array([1]));
      s.run.resolve();
      expect((await pending).ok).toBe(true);
    });
  });
});

describe('a worker diagnostic after the backend await', () => {
  const modeChanged: BackendCalculateResult = {
    ok: false,
    failure: 'calculation-refused',
    calculation: 'mode-changed',
  };

  test('a grant revoked during the run hides the worker code', async () => {
    const s = await accessSession();
    await using(s, async () => {
      s.hooks.reply = () => modeChanged;
      s.hooks.during = () => s.f.authority.revokeGrant(s.token);
      const pending = s.calculate();
      s.run.resolve();
      const result = await pending;
      expect(result).toMatchObject({ ok: false, failure: 'revoked', stage: 'publication' });
      expect('calculation' in result).toBe(false);
    });
  });

  test('a host cancellation during the delivery check hides the worker code', async () => {
    const s = await accessSession();
    await using(s, async () => {
      s.hooks.reply = () => modeChanged;
      const c = new AbortController();
      const pending = s.calculate(c.signal);
      const now = s.f.clock.now.bind(s.f.clock);
      s.f.clock.now = () => {
        if (s.access.counters().stageChecks.delivery > 2) c.abort();
        return now();
      };
      s.run.resolve();
      const result = await pending;
      expect(result).toMatchObject({ ok: false, failure: 'cancelled', stage: 'delivery' });
      expect('calculation' in result).toBe(false);
    });
  });

  test('the control: with a live grant, the worker code passes', async () => {
    const s = await accessSession();
    await using(s, async () => {
      s.hooks.reply = () => modeChanged;
      const pending = s.calculate();
      s.run.resolve();
      expect(await pending).toMatchObject({
        ok: false,
        failure: 'calculation-refused',
        calculation: 'mode-changed',
      });
    });
  });
});

describe('the order of delivered answers of one open', () => {
  for (const [label, previous, next, stale] of [
    ['first calculation', undefined, answered(1), true],
    ['new sequence', answered(1), answered(2), true],
    ['new writer', answered(2), answered(1, 2), true],
    ['same publication', answered(2), answered(2), false],
  ] as const)
    test(`a held page checks the publication at delivery: ${label}`, async () => {
      const s = await accessSession({ maxReadsTotal: 2, maxReadsPerSession: 2 });
      await using(s, async () => {
        s.run.resolve();
        if (previous) {
          s.hooks.reply = () => previous;
          expect((await s.calculate()).ok).toBe(true);
        }
        const gate = deferred();
        s.backend.holdRead = gate;
        const pending = s.read();
        s.hooks.reply = () => next;
        try {
          expect((await s.calculate()).ok).toBe(true);
        } finally {
          gate.resolve();
        }
        expect(await pending).toMatchObject(
          stale ? { ok: false, failure: 'stale-revision', stage: 'publication' } : { ok: true }
        );
        expect(s.backend.discarded).toHaveLength(stale ? 1 : 0);
        expect(s.access.counters().pagesDelivered).toBe(stale ? 0 : 1);
        expect((await s.read()).ok).toBe(true);
      });
    });
  /** Two calculations in flight; the second reply comes first. */
  async function crossed(first: BackendCalculateResult, second: BackendCalculateResult) {
    const s = await accessSession({ maxReadsTotal: 2, maxReadsPerSession: 3 });
    const results: unknown[] = [];
    await using(s, async () => {
      s.hooks.holds = [];
      s.hooks.reply = (index) => (index === 0 ? first : second);
      const a = s.calculate();
      const b = s.calculate();
      expect(s.hooks.holds).toHaveLength(2);
      s.hooks.holds[1]!.resolve();
      results.push(await b);
      s.hooks.holds[0]!.resolve();
      results.push(await a);
    });
    return results;
  }

  test('a delayed sequence 1 after sequence 2 is refused', async () => {
    const [later, earlier] = await crossed(answered(1), answered(2));
    expect(later).toMatchObject({ ok: true, value: { resultSequence: 2, writerToken: 1 } });
    expect(earlier).toMatchObject({ ok: false, failure: 'stale-revision', stage: 'publication' });
  });

  test('a delayed answer of an older writer token is refused', async () => {
    const [later, earlier] = await crossed(answered(5, 1), answered(1, 2));
    expect(later).toMatchObject({ ok: true, value: { writerToken: 2 } });
    expect(earlier).toMatchObject({ ok: false, failure: 'stale-revision' });
  });

  test('the controls: an equal answer passes, as for joined requests, and so does a newer token', async () => {
    const [b1, a1] = await crossed(answered(2), answered(2));
    expect([b1, a1]).toMatchObject([{ ok: true }, { ok: true }]);
    // The second reply has writer token 1 and sequence 9; the first, a newer token 2 and sequence 1.
    const [b2, a2] = await crossed(answered(1, 2), answered(9, 1));
    expect([b2, a2]).toMatchObject([{ ok: true }, { ok: true, value: { resultSequence: 1 } }]);
  });

  test('a refused answer records nothing: a later answer of a lower sequence still passes', async () => {
    const s = await accessSession();
    await using(s, async () => {
      s.hooks.reply = () => answered(4);
      s.hooks.during = () => s.f.authority.revokeGrant(s.token);
      const pending = s.calculate();
      s.run.resolve();
      expect(await pending).toMatchObject({ ok: false, failure: 'revoked' });
    });
    const t = await accessSession();
    await using(t, async () => {
      t.hooks.reply = () => answered(2);
      t.run.resolve();
      expect(await t.calculate()).toMatchObject({ ok: true, value: { resultSequence: 2 } });
    });
  });
});

describe('ReadSlots', () => {
  test('takes up to its bound, and gives each slot back once', () => {
    const slots = new ReadSlots(2);
    expect([slots.take(), slots.take(), slots.take()]).toEqual([true, true, false]);
    expect([slots.used, slots.full]).toEqual([2, true]);
    slots.give();
    expect([slots.used, slots.full]).toEqual([1, false]);
    slots.give();
    slots.give();
    expect(slots.used).toBe(0);
  });
});
