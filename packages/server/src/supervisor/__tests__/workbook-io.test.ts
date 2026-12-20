/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The upload of a workbook input into its region (server task 2.2), against a scripted region
// and a manual clock. Inputs are a few bytes. Each case names the bound that it holds.
import { createHash } from 'node:crypto';
import { describe, expect, test } from 'bun:test';
import type { Extent, LedgerResult, RegionAccess } from '../../residency/storage-ledger';
import type { LaunchContext } from '../../residency/hooks';
import { createManualClock } from '../../transport/clock';
import { resolveSupervisorLimits } from '../limits';
import { SupervisorTelemetry } from '../telemetry';
import {
  ENDED,
  MAX_EMPTY_CHUNKS,
  UploadDeadline,
  describeInput,
  openSource,
  stageInput,
} from '../workbook-io';
import { WorkbookSessions } from '../workbook-sessions';
import { TINY } from './fakes';

const DEADLINE = 1_000;

/** A region that keeps each written chunk by reference, as a lazy writer could. */
class ScriptedRegion implements RegionAccess {
  readonly kind = 'active' as const;
  readonly capacity = 64;
  readonly revoked = false;
  readonly kept: Uint8Array[] = [];
  size = 0;
  appends = 0;
  syncs = 0;
  /** When set, the next append or sync waits for this gate. */
  gate: Promise<void> | null = null;

  async append(bytes: Uint8Array): Promise<LedgerResult<Extent>> {
    this.appends++;
    if (this.gate !== null) await this.gate;
    const offset = this.size;
    this.kept.push(bytes);
    this.size += bytes.length;
    return { ok: true, value: { offset, length: bytes.length } };
  }

  async read(): Promise<LedgerResult<Uint8Array>> {
    return { ok: false, reason: 'invalid-argument' };
  }

  async sync(): Promise<LedgerResult<void>> {
    this.syncs++;
    if (this.gate !== null) await this.gate;
    return { ok: true, value: undefined };
  }
}

/** A source over fixed values that counts its pulls and its release. */
function source(values: readonly unknown[]) {
  const state = { pulls: 0, returned: 0 };
  let at = 0;
  const chunks = {
    [Symbol.asyncIterator]: () => ({
      next: async () => {
        state.pulls++;
        return at < values.length ? { done: false, value: values[at++] } : { done: true };
      },
      return: async () => {
        state.returned++;
        return { done: true, value: undefined };
      },
    }),
  };
  return { state, chunks };
}

function stage(region: RegionAccess, declaredBytes: number, chunks: object, abort?: AbortSignal) {
  const clock = createManualClock(0);
  const input = describeInput({ declaredBytes, chunks });
  if (input === undefined) throw new Error('input');
  const iterator = openSource(input);
  if (iterator === undefined) throw new Error('iterator');
  const deadline = new UploadDeadline(clock, DEADLINE, abort ?? new AbortController().signal);
  const done = stageInput(region, input, iterator, { maxBytes: 64, chunkBytes: 4, deadline });
  return { clock, done: done.finally(() => deadline.dispose()) };
}

const tick = () => new Promise<void>((resolve) => setImmediate(resolve));

describe('stageInput', () => {
  test("stores a private copy: a later change of the caller's buffer changes nothing", async () => {
    const shared = Buffer.from('0123456789abcdef');
    const region = new ScriptedRegion();
    const { done } = stage(
      region,
      16,
      source([shared.subarray(0, 10), shared.subarray(10)]).chunks
    );
    const staged = await done;
    shared.fill(0x7a);
    if (!staged.ok) throw new Error(staged.reason);
    const stored = Buffer.concat(region.kept);
    expect(stored.toString()).toBe('0123456789abcdef');
    expect(staged.record.sha256).toBe(createHash('sha256').update(stored).digest('hex'));
    // No stored chunk shares memory with the caller's buffer.
    expect(region.kept.every((k) => k.buffer !== shared.buffer)).toBe(true);
  });

  test('a deadline during a write stops the upload: no further write or pull', async () => {
    const region = new ScriptedRegion();
    let open!: () => void;
    region.gate = new Promise((resolve) => {
      open = resolve;
    });
    const src = source([new Uint8Array(16)]);
    const { clock, done } = stage(region, 16, src.chunks);
    await tick();
    expect(region.appends).toBe(1);
    clock.advance(DEADLINE);
    expect(await done).toEqual({ ok: false, reason: 'input-incomplete' });
    open();
    await tick();
    expect(region.appends).toBe(1);
    expect(src.state.pulls).toBe(1);
    expect(src.state.returned).toBe(1);
  });

  test('a sync that ends after the deadline fails the upload', async () => {
    const region = new ScriptedRegion();
    const { clock, done } = stage(region, 4, source([new Uint8Array(4)]).chunks);
    let open!: () => void;
    region.gate = new Promise((resolve) => {
      open = resolve;
    });
    // The write waits on the gate too; let it pass, then hold the sync.
    await tick();
    open();
    region.gate = new Promise(() => undefined);
    for (let i = 0; i < 5 && region.syncs === 0; i++) await tick();
    expect(region.syncs).toBe(1);
    clock.advance(DEADLINE);
    expect(await done).toEqual({ ok: false, reason: 'input-incomplete' });
  });

  test('an abort during a pull stops at once and releases the source', async () => {
    const region = new ScriptedRegion();
    let returned = 0;
    const stalled = {
      [Symbol.asyncIterator]: () => ({
        next: () => new Promise(() => undefined),
        return: async () => {
          returned++;
          return { done: true, value: undefined };
        },
      }),
    };
    const abort = new AbortController();
    const { done } = stage(region, 4, stalled, abort.signal);
    await tick();
    abort.abort();
    expect(await done).toEqual({ ok: false, reason: 'closed' });
    await tick();
    expect(returned).toBe(1);
  });

  test('a run of empty chunks is bounded', async () => {
    const empty = new Uint8Array(0);
    let pulls = 0;
    const endless = {
      [Symbol.asyncIterator]: () => ({
        next: async () => (++pulls > 100 ? { done: true } : { done: false, value: empty }),
      }),
    };
    const region = new ScriptedRegion();
    expect(await stage(region, 4, endless).done).toEqual({ ok: false, reason: 'input-incomplete' });
    expect(pulls).toBe(MAX_EMPTY_CHUNKS + 1);
    expect(region.appends).toBe(0);
    const allowed = [...Array<Uint8Array>(MAX_EMPTY_CHUNKS).fill(empty), new Uint8Array(4)];
    expect((await stage(new ScriptedRegion(), 4, source(allowed).chunks).done).ok).toBe(true);
  });

  test('a value that is not a byte array, or a pull that throws, fails the upload', async () => {
    const strings = source(['abcd']);
    expect(await stage(new ScriptedRegion(), 4, strings.chunks).done).toEqual({
      ok: false,
      reason: 'input-incomplete',
    });
    expect(strings.state.returned).toBe(1);
    const throwing = {
      [Symbol.asyncIterator]: () => ({
        next: () => {
          throw new Error('pull');
        },
      }),
    };
    expect(await stage(new ScriptedRegion(), 4, throwing).done).toEqual({
      ok: false,
      reason: 'input-incomplete',
    });
  });
});

describe('UploadDeadline', () => {
  test('a step that loses keeps no reaction, and a late result changes nothing', async () => {
    const clock = createManualClock(0);
    const abort = new AbortController();
    const deadline = new UploadDeadline(clock, DEADLINE, abort.signal);
    // Many finished steps leave nothing behind: each step has its own promise.
    for (let i = 0; i < 1000; i++) expect(await deadline.run(() => i)).toBe(i);
    let finish!: (value: string) => void;
    const step = deadline.run(() => new Promise<string>((resolve) => (finish = resolve)));
    await tick(); // the step started
    clock.advance(DEADLINE);
    expect(await step).toBe(ENDED);
    finish('late');
    expect(deadline.refusal).toBe('input-incomplete');
    // An abort after the deadline does not change the first refusal.
    abort.abort();
    expect(deadline.refusal).toBe('input-incomplete');
    expect(await deadline.run(() => 'after')).toBe(ENDED);
    deadline.dispose();
    const aborted = new AbortController();
    aborted.abort();
    expect(new UploadDeadline(clock, DEADLINE, aborted.signal).refusal).toBe('closed');
  });
});

describe('UploadDeadline absolute time', () => {
  // A clock whose time passes the deadline while its timer callback is still queued.
  function lateClock() {
    const timers = createManualClock(0);
    let now = 0;
    return { clock: { now: () => now, schedule: timers.schedule }, jump: () => (now = 15) };
  }

  test('time past the deadline during a pull, a write or a sync fails the upload', async () => {
    for (const stage of ['pull', 'append', 'sync'] as const) {
      const { clock, jump } = lateClock();
      const deadline = new UploadDeadline(clock, 10, new AbortController().signal);
      const region = new ScriptedRegion();
      const append = region.append.bind(region);
      const sync = region.sync.bind(region);
      region.append = async (bytes) => {
        if (stage === 'append') jump();
        return append(bytes);
      };
      region.sync = async () => {
        if (stage === 'sync') jump();
        return sync();
      };
      const chunks = {
        [Symbol.asyncIterator]: () => {
          let given = false;
          return {
            next: async () => {
              if (stage === 'pull') jump();
              if (given) return { done: true, value: undefined };
              given = true;
              return { done: false, value: new Uint8Array(4) };
            },
          };
        },
      };
      const input = describeInput({ declaredBytes: 4, chunks });
      const iterator = input && openSource(input);
      if (input === undefined || iterator === undefined) throw new Error('input');
      const staged = await stageInput(region, input, iterator, {
        maxBytes: 64,
        chunkBytes: 2,
        deadline,
      });
      expect([stage, staged]).toEqual([stage, { ok: false, reason: 'input-incomplete' }]);
      // No write after the time passed the deadline.
      if (stage === 'pull') expect(region.appends).toBe(0);
      if (stage === 'append') expect(region.appends).toBe(1);
      deadline.dispose();
    }
  });

  test('an abort or a deadline just after run keeps the step from starting', async () => {
    for (const how of ['abort', 'deadline'] as const) {
      const clock = createManualClock(0);
      const abort = new AbortController();
      const deadline = new UploadDeadline(clock, 10, abort.signal);
      let ran = 0;
      const step = deadline.run(() => ++ran);
      if (how === 'abort') abort.abort();
      else clock.advance(11);
      expect(await step).toBe(ENDED);
      expect(ran).toBe(0);
      expect(deadline.refusal).toBe(how === 'abort' ? 'closed' : 'input-incomplete');
      deadline.dispose();
    }
  });
});

describe('describeInput and openSource', () => {
  test('an iterator without a usable next is released, never pulled, and next is read once', async () => {
    for (const kind of ['absent', 'throws', 'once'] as const) {
      let gets = 0;
      let returns = 0;
      const iterator = {
        get next() {
          gets++;
          if (kind === 'absent') return undefined;
          if (kind === 'throws' || gets > 1) throw new Error('next');
          return async () => ({ done: true, value: undefined });
        },
        return: async () => {
          returns++;
          return { done: true, value: undefined };
        },
      };
      const input = describeInput({
        declaredBytes: 4,
        chunks: { [Symbol.asyncIterator]: () => iterator },
      });
      if (input === undefined) throw new Error('input');
      const opened = openSource(input);
      await tick();
      if (kind === 'once') {
        if (opened === undefined) throw new Error('opened');
        await opened.next();
        await opened.next();
        expect([kind, gets, returns]).toEqual([kind, 1, 0]);
      } else {
        expect(opened).toBeUndefined();
        expect([kind, gets, returns]).toEqual([kind, 1, 1]);
      }
    }
  });

  test('a getter that throws or a locked stream gives no input', () => {
    const hostile = {
      get declaredBytes(): number {
        throw new Error('getter');
      },
      chunks: source([]).chunks,
    };
    expect(describeInput(hostile)).toBeUndefined();
    expect(describeInput({ declaredBytes: 4, chunks: [] })).toBeUndefined();
    expect(describeInput({ declaredBytes: 0, chunks: source([]).chunks })).toBeUndefined();
    const stream = new ReadableStream<Uint8Array>();
    stream.getReader();
    const locked = describeInput({ declaredBytes: 4, chunks: stream });
    if (locked === undefined) throw new Error('described');
    expect(openSource(locked)).toBeUndefined();
  });

  test('the descriptor keeps the first source after the caller swaps it', async () => {
    const request = { declaredBytes: 4, chunks: source([Uint8Array.of(1, 2, 3, 4)]).chunks };
    const described = describeInput(request);
    if (described === undefined) throw new Error('described');
    request.chunks = source([Uint8Array.of(9, 9, 9, 9)]).chunks;
    request.declaredBytes = 8;
    const region = new ScriptedRegion();
    const iterator = openSource(described);
    if (iterator === undefined) throw new Error('iterator');
    const deadline = new UploadDeadline(
      createManualClock(0),
      DEADLINE,
      new AbortController().signal
    );
    const staged = await stageInput(region, described, iterator, {
      maxBytes: 64,
      chunkBytes: 4,
      deadline,
    });
    deadline.dispose();
    expect(staged.ok).toBe(true);
    expect([...Buffer.concat(region.kept)]).toEqual([1, 2, 3, 4]);
  });
});

describe('WorkbookSessions.stage', () => {
  test('a deadline that passes during the adoption fails the launch', async () => {
    const resolved = resolveSupervisorLimits(TINY);
    if (!resolved.ok) throw new Error(resolved.reason);
    const clock = createManualClock(0);
    const sessions = new WorkbookSessions(
      { sessionFormat: 'workbook', clock },
      resolved.value,
      new SupervisorTelemetry(undefined),
      () => false
    );
    const chunks = source([Uint8Array.of(1, 2, 3, 4)]).chunks as AsyncIterable<Uint8Array>;
    const parked = sessions.park(
      { tenant: 1, workbook: 2, session: 3, input: { declaredBytes: 4, chunks } },
      3
    );
    if (!parked.ok) throw new Error(parked.reason);
    let adopted = 0;
    const context = {
      session: 3,
      mode: 'new',
      storage: new ScriptedRegion(),
      checkpoint: null,
      adoptInput: async () => {
        adopted++;
        clock.advance(resolved.value.own.maintenanceElapsedMs);
        return null;
      },
    } as unknown as LaunchContext;
    expect(await sessions.stage(context)).toBeNull();
    expect(adopted).toBe(1);
    expect(parked.finish()).toBe('input-incomplete');
  });
});
