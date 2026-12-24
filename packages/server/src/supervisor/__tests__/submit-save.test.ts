/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The private save path of the supervisor (server task 2.4; design section 6): the plan of a save
// intent, the streamed reply through the runner and the capsule, and the public submit that can
// never name a save. Synthetic bytes, a manual clock and the in-process fake executor only. Each
// refusal has a control that passes.
import { describe, expect, test } from 'bun:test';
import { MAX_CONTENT_CHARS } from '../../admission/controller-types';
import type { IncomingBody } from '../../transport/incoming';
import { InFlightBudget } from '../../transport/budget';
import { createManualClock } from '../../transport/clock';
import { SAVE_COMMAND_BYTES, decodeSaveCommand, encodeSaveCommand } from '../../workbook-wire/save';
import type { SaveCommand } from '../../workbook-wire/save-types';
import type { CapsuleHandlers } from '../capsule';
import { commandPlan } from '../command-plan';
import { type SupervisorLimits, resolveSupervisorLimits } from '../limits';
import { REQUEST_METADATA_BYTES } from '../metadata';
import type { OperationResult } from '../runner';
import type { SaveIntent } from '../save-types';
import { SCOPE, type Resident, type ScheduledCommand } from '../supervisor-types';
import { openWorkerLink } from '../wiring';
import { FakeExecutor, type FakeWorker, TINY, harness, recordingSink } from './fakes';

const resolved = resolveSupervisorLimits(TINY);
if (!resolved.ok) throw new Error(resolved.reason);
const LIMITS: SupervisorLimits = resolved.value;
const JOB_MAX = LIMITS.transport.channels.job.maxBodyBytes;

const CMD: SaveCommand = {
  revision: 3,
  generation: '0123456789abcdef0123456789abcdef',
  writerToken: 7,
  maxOutputBytes: 1000,
  kind: 'plain',
  unattended: false,
  calculated: false,
};
const BODY = encodeSaveCommand(CMD)!;
const KEY = { tenant: 1, workbook: 11, session: 101 };
const ignore: SaveIntent['stream'] = (_reply, body) => body.discard();
const intent = (over: Partial<SaveIntent> = {}): SaveIntent => ({
  content: 'save:1',
  replyMaxBytes: 2048,
  stream: ignore,
  ...over,
});
const command = (over: Partial<ScheduledCommand> = {}): ScheduledCommand => ({
  kind: 'save',
  ...KEY,
  request: 5,
  revision: 3,
  body: BODY,
  sink: recordingSink().sink,
  ...over,
});
const resident = { worker: 2, inputTag: 'a'.repeat(64), snapshot: null } as unknown as Resident;
const plan = (c: ScheduledCommand | null, i?: string | SaveIntent, limits = LIMITS) =>
  commandPlan(c, null as never, limits, i);
/** The limits with another job channel body bound. Only the save plan reads it. */
const withJobMax = (maxBodyBytes: number): SupervisorLimits => {
  const job = { ...LIMITS.transport.channels.job, maxBodyBytes };
  const channels = { ...LIMITS.transport.channels, job };
  return { ...LIMITS, transport: { ...LIMITS.transport, channels } };
};

describe('the plan of a save intent', () => {
  test('a read-only calculation with the command as metadata, the save scope and its content', () => {
    const p = plan(command(), intent());
    expect(p.ok).toBe(true);
    if (!p.ok) return;
    expect(p.replyMaxBytes).toBe(2048);
    expect(p.stream).toBe(ignore);
    expect(p.view).toBeNull();
    expect(p.claim(resident)).toEqual({
      queue: 'calculation',
      trust: 'untrusted',
      ...KEY,
      revision: 3,
      request: 5,
      worker: 2,
      metadataBytes: REQUEST_METADATA_BYTES + SAVE_COMMAND_BYTES,
      bodyBytes: 0,
      memoryBytes: SAVE_COMMAND_BYTES + 2 * 2048 + LIMITS.own.echoOverheadBytes,
      scope: SCOPE.save,
      content: 'save:1',
      readOnly: true,
      inputTag: 'a'.repeat(64),
    });
    // Every other kind has its own scope.
    for (const kind of ['echo', 'compute', 'view', 'write'] as const)
      expect(SCOPE[kind]).not.toBe(SCOPE.save);
  });

  test('the body is a copy: a later change by the caller never reaches the worker', () => {
    const source = BODY.slice();
    const p = plan(command({ body: source }), intent());
    if (!p.ok) throw new Error(p.reason);
    source.fill(0);
    expect(p.body).toEqual(BODY);
    expect(decodeSaveCommand(p.body as Uint8Array)).toEqual(CMD);
  });

  test('a public submit, a write content or a save intent cannot name another kind', () => {
    // No intent: only echo, compute or view.
    expect(plan(command())).toEqual({ ok: false, reason: 'invalid-command' });
    expect(plan(command({ kind: 'write' }))).toEqual({ ok: false, reason: 'invalid-command' });
    // A write content names a write only.
    expect(plan(command(), 'w:1')).toEqual({ ok: false, reason: 'invalid-command' });
    // A save intent names a save only.
    for (const kind of ['echo', 'compute', 'view', 'write'] as const)
      expect(plan(command({ kind }), intent())).toEqual({ ok: false, reason: 'invalid-command' });
    expect(plan(null, intent())).toEqual({ ok: false, reason: 'invalid-command' });
    // Controls: a compute with no intent, and a save with its intent.
    expect(plan(command({ kind: 'compute', body: undefined })).ok).toBe(true);
    expect(plan(command(), intent()).ok).toBe(true);
  });

  test('the command must be the exact fixed body, as bytes', () => {
    const bad: unknown[] = [
      undefined,
      BODY.slice(0, SAVE_COMMAND_BYTES - 1),
      new Uint8Array(SAVE_COMMAND_BYTES + 1),
      { maxBytes: SAVE_COMMAND_BYTES, chunks: [BODY] },
      Array.from(BODY),
    ];
    for (const body of bad)
      expect(plan(command({ body: body as Uint8Array }), intent())).toEqual({
        ok: false,
        reason: 'invalid-command',
      });
  });

  test('the content, the stream and the reply bound are checked', () => {
    const bad: unknown[] = [
      intent({ content: '' }),
      intent({ content: 'x'.repeat(MAX_CONTENT_CHARS + 1) }),
      intent({ content: 7 as never }),
      intent({ stream: 'stream' as never }),
      intent({ replyMaxBytes: 0 }),
      intent({ replyMaxBytes: 1.5 }),
      intent({ replyMaxBytes: -1 }),
      intent({ replyMaxBytes: '64' as never }),
      Object.defineProperty({}, 'content', {
        enumerable: true,
        get() {
          throw new Error('host getter');
        },
      }),
    ];
    for (const i of bad)
      expect(plan(command(), i as SaveIntent)).toEqual({ ok: false, reason: 'invalid-command' });
    expect(plan(command(), intent({ content: 'x'.repeat(MAX_CONTENT_CHARS) })).ok).toBe(true);
  });

  test('the job channel bounds the command and the reply; the memory charge stays safe', () => {
    expect(plan(command(), intent({ replyMaxBytes: JOB_MAX })).ok).toBe(true);
    expect(plan(command(), intent({ replyMaxBytes: JOB_MAX + 1 }))).toEqual({
      ok: false,
      reason: 'body-too-large',
    });
    // The edit channel bound does not apply: a save reply can exceed it.
    expect(JOB_MAX).toBeGreaterThan(LIMITS.transport.channels.edit.maxBodyBytes);
    expect(
      plan(command(), intent({ replyMaxBytes: LIMITS.transport.channels.edit.maxBodyBytes + 1 })).ok
    ).toBe(true);
    // A job channel smaller than the command refuses every save.
    expect(
      plan(command(), intent({ replyMaxBytes: 1 }), withJobMax(SAVE_COMMAND_BYTES - 1))
    ).toEqual({ ok: false, reason: 'body-too-large' });
    expect(plan(command(), intent({ replyMaxBytes: 1 }), withJobMax(SAVE_COMMAND_BYTES)).ok).toBe(
      true
    );
    // A charge past the safe integers refuses, never wraps.
    const huge = withJobMax(Number.MAX_SAFE_INTEGER);
    const half = Math.floor(Number.MAX_SAFE_INTEGER / 2);
    expect(plan(command(), intent({ replyMaxBytes: half }), huge)).toEqual({
      ok: false,
      reason: 'body-too-large',
    });
    const fits = Math.floor((Number.MAX_SAFE_INTEGER - LIMITS.own.echoOverheadBytes) / 2) - 64;
    expect(plan(command(), intent({ replyMaxBytes: fits }), huge).ok).toBe(true);
  });
});

/** Reads a body to its end, releasing each page. Returns the bytes and how it ended. */
async function drain(
  body: IncomingBody,
  after?: () => void
): Promise<{ bytes: number[]; end: string }> {
  const bytes: number[] = [];
  for (;;) {
    const read = await body.next();
    if (read.kind !== 'page') return { bytes, end: read.kind };
    bytes.push(...read.page.bytes);
    read.page.release();
    after?.();
  }
}

/** A worker of the fake executor with its runner, as the supervisor opens it. */
async function workerLink(handlers: CapsuleHandlers) {
  const clock = createManualClock(1_000);
  const exec = new FakeExecutor(clock, handlers);
  const started = exec.startResident({ mode: 0 });
  if (!started.ok) throw new Error(started.reason);
  const worker = started.value as FakeWorker;
  await worker.ready;
  let next = 1;
  let lost = 0;
  const link = openWorkerLink(worker, {
    limits: exec.limits,
    budget: new InFlightBudget(),
    clock,
    nextOp: () => next++,
    onLost: () => lost++,
    onBegan: () => undefined,
  });
  if (link === null) throw new Error('link');
  const settle = async (done: Promise<OperationResult>): Promise<OperationResult> => {
    let result: OperationResult | null = null;
    void done.then((r) => (result = r));
    for (let i = 0; i < 100 && result === null; i++) {
      clock.advance(5);
      await exec.flush();
    }
    if (result === null) throw new Error('the operation did not end');
    return result;
  };
  const save = (stream: SaveIntent['stream'], replyMaxBytes = 256) =>
    link.runner.enqueue({
      command: 'save',
      job: 1,
      attempt: 1,
      revision: CMD.revision,
      replyMaxBytes,
      body: BODY,
      cpuRemainingMicros: 1_000_000,
      elapsedRemainingMs: 10_000,
      lane: 'job',
      onReply: stream,
    })!;
  return { exec, worker, link, settle, save, lost: () => lost };
}

const FILE = Uint8Array.from({ length: 100 }, (_, i) => (i * 7 + 3) & 0xff);

describe('a save through the runner and the capsule', () => {
  test('the command arrives decoded; the reply streams to its end before the operation ends', async () => {
    const seen: (SaveCommand | null)[] = [];
    const order: string[] = [];
    const h = await workerLink({
      save: async ({ body, limitBytes }) => {
        const got = await drain(body);
        seen.push(decodeSaveCommand(Uint8Array.from(got.bytes)));
        expect(limitBytes).toBe(256);
        return { ok: true, body: FILE };
      },
    });
    let received: number[] = [];
    const ticket = h.save(async (reply, body) => {
      order.push(`reply:${reply.status}`);
      received = (await drain(body)).bytes;
      order.push('stream-end');
    });
    void ticket.done.then(() => order.push('done'));
    const result = await h.settle(ticket.done);
    await Promise.resolve();
    expect(seen).toEqual([CMD]);
    expect(result.end).toBe('completed');
    // No held reply: the save reply went to its stream only.
    expect(result.held).toBeNull();
    expect(result.replyBytes).toBe(FILE.length);
    expect(Uint8Array.from(received)).toEqual(FILE);
    expect(order).toEqual(['reply:ok', 'stream-end', 'done']);
    expect(h.lost()).toBe(0);
  });

  test('a cancel before the reply stops the save; the stream never runs', async () => {
    let began = 0;
    const h = await workerLink({
      // The first save waits for its cancel; a later one answers at once.
      save: ({ signal }) =>
        began++ > 0
          ? { ok: true, body: FILE }
          : new Promise((resolve) => {
              signal.addEventListener('abort', () => resolve({ ok: false, reason: 'invalid' }));
            }),
    });
    let streams = 0;
    const ticket = h.save(async (_reply, body) => {
      streams++;
      body.discard();
    });
    for (let i = 0; i < 20 && began === 0; i++) await h.exec.flush();
    expect(began).toBe(1);
    ticket.cancel();
    const result = await h.settle(ticket.done);
    expect(result.end).toBe('cancelled');
    expect(result.held).toBeNull();
    expect(streams).toBe(0);
    // Control: the same worker serves the next save to its end.
    let received = 0;
    const next = await h.settle(
      h.save(async (_reply, body) => {
        received = (await drain(body)).bytes.length;
      }).done
    );
    expect(next.end).toBe('completed');
    expect(received).toBe(FILE.length);
    expect(h.lost()).toBe(0);
  });

  test('a cancel during the stream ends it unfinished, and the stream still returns first', async () => {
    const h = await workerLink({ save: async () => ({ ok: true, body: FILE }) });
    const order: string[] = [];
    let got: { bytes: number[]; end: string } = { bytes: [], end: 'none' };
    const ticket = h.save(async (_reply, body) => {
      got = await drain(body, () => {
        if (order.length === 0) {
          order.push('cancel');
          ticket.cancel();
        }
      });
      order.push('stream-end');
    });
    void ticket.done.then(() => order.push('done'));
    const result = await h.settle(ticket.done);
    await Promise.resolve();
    expect(result.end).not.toBe('completed');
    expect(result.held).toBeNull();
    expect(got.end).not.toBe('end');
    expect(got.bytes.length).toBeLessThan(FILE.length);
    expect(order).toEqual(['cancel', 'stream-end', 'done']);
  });

  test('a stream that throws loses its body, and the worker serves the next save', async () => {
    const h = await workerLink({ save: async () => ({ ok: true, body: FILE }) });
    const first = await h.settle(
      h.save(async () => {
        throw new Error('slot failed');
      }).done
    );
    expect(first.held).toBeNull();
    let received: number[] = [];
    const second = await h.settle(
      h.save(async (_reply, body) => {
        received = (await drain(body)).bytes;
      }).done
    );
    expect(second.end).toBe('completed');
    expect(Uint8Array.from(received)).toEqual(FILE);
    expect(h.lost()).toBe(0);
  });

  test('a reply over its bound is refused by the capsule, and nothing streams', async () => {
    const h = await workerLink({ save: async () => ({ ok: true, body: FILE }) });
    const statuses: string[] = [];
    const result = await h.settle(
      h.save(async (reply, body) => {
        statuses.push(reply.status);
        body.discard();
      }, FILE.length - 1).done
    );
    expect(result.end).toBe('refused');
    expect(result.held).toBeNull();
    expect(statuses).toEqual(['refused']);
    // Control: the exact bound passes.
    let received = 0;
    const exact = await h.settle(
      h.save(async (_reply, body) => {
        received = (await drain(body)).bytes.length;
      }, FILE.length).done
    );
    expect(exact.end).toBe('completed');
    expect(received).toBe(FILE.length);
  });
});

describe('the public submit', () => {
  test('a save or a write by its kind is an invalid command before any lease or admission', async () => {
    const h = harness();
    const before = h.supervisor.counters();
    for (const kind of ['save', 'write'] as const) {
      const r = h.supervisor.submit({ ...command({ kind }) } as never);
      expect(r).toEqual({
        ok: false,
        reason: 'invalid-command',
        admission: 'none',
        residency: 'none',
      });
    }
    const after = h.supervisor.counters();
    expect(after.admission).toEqual(before.admission);
    expect(after.supervisor.refusals['invalid-command']).toBe(
      before.supervisor.refusals['invalid-command'] + 2
    );
    expect(h.events.filter((e) => e.kind === 'refused')).toHaveLength(2);
    await h.supervisor.close();
  });

  test('a save without an editable session is an invalid command', async () => {
    const h = harness();
    const signal = new AbortController().signal;
    const r = await h.supervisor.save({
      ...KEY,
      request: 1,
      revision: 1,
      generation: CMD.generation,
      kind: 'plain',
      unattended: false,
      maxOutputBytes: 1000,
      signal,
      checkExecution: () => true,
      checkPublication: () => true,
      checkDelivery: () => true,
    });
    expect(r).toEqual({ ok: false, reason: 'invalid-command' });
    await h.supervisor.close();
  });
});
