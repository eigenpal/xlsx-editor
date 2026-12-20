/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Regressions of the supervised calculation coordinator (server task 3.7). Each test runs the real
// supervisor in process with the synthetic `calculate` handler of `calculation-host.ts`. No engine
// and no real worker run.
import { describe, expect, test } from 'bun:test';
import type { CalculateRequest } from '../calculation-types';
import { type CommandFacts, calculationWorker, manual, success } from './calculation-host';
import { WRITER_KEY, editCommand, writerBook } from './writer-host';
import { calculationWriterHost } from './calculation-writer-host';

const STALE_GENERATION = 'ab'.repeat(16);

type Kind = 'workbook' | 'full' | 'rebuild';
type RunKind = 'dirty' | 'full' | 'rebuild';

/**
 * The handlers of `worker`. With `late`, the handler sees a cancel only when the test calls
 * `late.acknowledge()`, as a worker that is slow to stop does.
 */
function handlers(worker: ReturnType<typeof calculationWorker>, late: LateCancel | null) {
  const own = worker.handlers();
  const calculate = own.calculate;
  if (late === null || calculate === undefined) return own;
  return {
    calculate: (context: Parameters<typeof calculate>[0]) => {
      const delayed = new AbortController();
      context.signal.addEventListener('abort', () => late.pending.push(() => delayed.abort()), {
        once: true,
      });
      return calculate({ ...context, signal: delayed.signal });
    },
  };
}

interface LateCancel {
  readonly pending: (() => void)[];
}

async function session(options: { lateCancel?: boolean } = {}) {
  const worker = calculationWorker();
  const late: LateCancel | null = options.lateCancel ? { pending: [] } : null;
  const host = calculationWriterHost({ extra: () => handlers(worker, late) });
  const opened = await host.open(writerBook());
  if (!opened.ok || !opened.value.writerGeneration) throw new Error(JSON.stringify(opened));
  let generation = opened.value.writerGeneration;
  const request = (extra: Partial<CalculateRequest> = {}): CalculateRequest => ({
    ...WRITER_KEY,
    request: host.nextRequest(),
    generation,
    calculation: manual(1),
    signal: new AbortController().signal,
    checkExecution: () => true,
    ...extra,
  });
  return {
    host,
    worker,
    get generation() {
      return generation;
    },
    set generation(next: string) {
      generation = next;
    },
    request,
    calculate: (extra: Partial<CalculateRequest> = {}) =>
      host.settle(host.supervisor.calculate(request(extra))),
    scoped: (kind: Kind) =>
      host.settle(host.supervisor.calculate(request({ calculation: manual(1, { kind }) }))),
    preempted: () => host.supervisor.counters().admission.cancels.preempted,
    /** Lets the handler see the cancels that reached it. */
    acknowledge: () => {
      for (const abort of late?.pending.splice(0) ?? []) abort();
    },
    close: () => host.settle(host.supervisor.close()),
  };
}

/** A reply that repeats the last publication: the same sequence and no new work. */
function settled(facts: CommandFacts, run: 'dirty' | 'full' = 'dirty') {
  const base = success(facts);
  return {
    ...base,
    run,
    resultSequence: facts.sequence - 1,
    counts: {
      ...base.counts,
      evaluations: 0,
      passes: 0,
      steps: 0,
      invalidated: 0,
      reused: base.counts.current,
    },
  };
}

describe('calculation coordination regressions', () => {
  test('a settled dirty run repeats with the same sequence each time', async () => {
    const s = await session();
    const first = await s.calculate();
    if (!first.ok) throw new Error(JSON.stringify(first));
    expect(first.reply).toMatchObject({ resultSequence: 1, run: 'dirty' });
    s.worker.shape((f) => settled(f));
    for (let i = 0; i < 3; i++) {
      const again = await s.calculate();
      if (!again.ok) throw new Error(JSON.stringify(again));
      expect(again.joined).toBe(false);
      expect(again.writerToken).toBe(first.writerToken);
      expect(again.reply.resultSequence).toBe(1);
      expect(again.reply.counts).toMatchObject({ evaluations: 0, reused: 2, current: 2 });
    }
    // Real work after the repeats publishes the next sequence.
    s.worker.shape(success);
    expect(await s.calculate()).toMatchObject({ ok: true, reply: { resultSequence: 2 } });
    expect(s.worker.started).toBe(5);
    await s.close();
  });

  test('the same sequence with work, other counts or another scope is refused', async () => {
    const s = await session();
    expect(await s.calculate()).toMatchObject({ ok: true, reply: { resultSequence: 1 } });
    const variants: ((f: CommandFacts) => ReturnType<typeof settled>)[] = [
      (f) => ({ ...settled(f), counts: { ...settled(f).counts, evaluations: 1 } }),
      (f) => ({ ...settled(f), counts: { ...settled(f).counts, steps: 1 } }),
      (f) => ({ ...settled(f), counts: { ...settled(f).counts, invalidated: 1 } }),
      (f) => ({ ...settled(f), counts: { ...settled(f).counts, reused: 1 } }),
      (f) => ({ ...settled(f), counts: { ...settled(f).counts, errors: 0 } }),
      (f) => ({ ...settled(f), counts: { ...settled(f).counts, current: 3, reused: 3 } }),
    ];
    for (const variant of variants) {
      s.worker.shape(variant);
      expect(await s.calculate()).toEqual({ ok: false, reason: 'calculation-failed' });
    }
    // A full run never reuses a publication, even when it did no work.
    s.worker.shape((f) => settled(f, 'full'));
    expect(await s.scoped('full')).toEqual({ ok: false, reason: 'calculation-failed' });
    // The control: the same reply shape for a workbook run is accepted.
    s.worker.shape((f) => settled(f));
    expect(await s.calculate()).toMatchObject({ ok: true, reply: { resultSequence: 1 } });
    await s.close();
  });

  test('a lower sequence of the same writer is refused', async () => {
    const s = await session();
    expect(await s.calculate()).toMatchObject({ ok: true, reply: { resultSequence: 1 } });
    expect(await s.calculate()).toMatchObject({ ok: true, reply: { resultSequence: 2 } });
    s.worker.shape((f) => ({ ...success(f), resultSequence: 1 }));
    expect(await s.calculate()).toEqual({ ok: false, reason: 'calculation-failed' });
    s.worker.shape((f) => ({ ...settled(f), resultSequence: 1 }));
    expect(await s.calculate()).toEqual({ ok: false, reason: 'calculation-failed' });
    // The handler took the refused sequence 1 as its own: the next growing sequence is 3.
    s.worker.shape((f) => ({ ...success(f), resultSequence: 3 }));
    expect(await s.calculate()).toMatchObject({ ok: true, reply: { resultSequence: 3 } });
    await s.close();
  });

  test('a new writer after a worker loss may start its sequence again', async () => {
    const s = await session();
    const first = await s.calculate();
    expect(first).toMatchObject({ ok: true, reply: { resultSequence: 1 } });
    expect(await s.calculate()).toMatchObject({ ok: true, reply: { resultSequence: 2 } });
    s.host.exec.workers[0]?.crash();
    await s.host.advance(100);
    const recovered = await s.host.open();
    if (!recovered.ok || !recovered.value.writerGeneration)
      throw new Error(JSON.stringify(recovered));
    s.generation = recovered.value.writerGeneration;
    s.worker.shape((f) => ({ ...success(f), resultSequence: 1 }));
    const next = await s.calculate();
    if (!first.ok || !next.ok) throw new Error(JSON.stringify(next));
    expect(next.writerToken).not.toBe(first.writerToken);
    expect(next.reply.resultSequence).toBe(1);
    await s.close();
  });

  test('a write for a stale generation does not preempt a run', async () => {
    const s = await session();
    const release = s.worker.hold();
    const run = s.host.supervisor.calculate(s.request());
    await s.host.advance(200);
    expect(s.worker.started).toBe(1);
    const stale = editCommand({
      generation: STALE_GENERATION,
      requestId: 1,
      baseRevision: 1,
      cells: [['A1', 3]],
    });
    expect(await s.host.write(stale, STALE_GENERATION)).toMatchObject({
      ok: false,
      reason: 'key-mismatch',
    });
    await s.host.advance(200);
    expect(s.worker.aborted).toBe(0);
    expect(s.preempted()).toBe(0);
    release();
    expect(await s.host.settle(run)).toMatchObject({
      ok: true,
      joined: false,
      reply: { revision: 1, resultSequence: 1 },
    });
    await s.close();
  });

  test('a caller cannot join a run that every caller abandoned', async () => {
    const s = await session({ lateCancel: true });
    const release = s.worker.hold();
    const leader = new AbortController();
    const lead = s.host.supervisor.calculate(s.request({ signal: leader.signal }));
    await s.host.advance(200);
    expect(s.worker.started).toBe(1);
    leader.abort();
    expect(await lead).toMatchObject({ ok: false, reason: 'aborted' });
    // The cancel has no acknowledgement yet: an identical request does not join the old run.
    expect(await s.calculate()).toEqual({ ok: false, reason: 'session-busy' });
    await s.host.advance(50);
    expect(await s.calculate()).toEqual({ ok: false, reason: 'session-busy' });
    expect(s.worker.aborted).toBe(0);
    s.acknowledge();
    await s.host.advance(100);
    expect(s.worker.aborted).toBe(1);
    release();
    const next = await s.calculate();
    expect(next).toMatchObject({ ok: true, joined: false, reply: { resultSequence: 1 } });
    expect(s.worker.started).toBe(2);
    await s.close();
  });

  test('a run kind that does not match its scope is refused', async () => {
    const s = await session();
    const answer = (run: RunKind) => s.worker.shape((f) => ({ ...success(f), run }));
    const cases: [Kind, RunKind][] = [
      ['full', 'dirty'],
      ['full', 'rebuild'],
      ['rebuild', 'dirty'],
      ['rebuild', 'full'],
      ['workbook', 'rebuild'],
    ];
    for (const [kind, run] of cases) {
      answer(run);
      expect(await s.scoped(kind)).toEqual({ ok: false, reason: 'calculation-failed' });
    }
    // The controls: each scope accepts its own run kind.
    answer('full');
    expect(await s.scoped('full')).toMatchObject({ ok: true, reply: { run: 'full' } });
    answer('rebuild');
    expect(await s.scoped('rebuild')).toMatchObject({ ok: true, reply: { run: 'rebuild' } });
    answer('dirty');
    expect(await s.scoped('workbook')).toMatchObject({ ok: true, reply: { run: 'dirty' } });
    await s.close();
  });

  test('an ordinary read during a run gets session-busy and the run completes', async () => {
    const s = await session();
    const release = s.worker.hold();
    const run = s.host.supervisor.calculate(s.request());
    await s.host.advance(200);
    for (let i = 0; i < 2; i++) {
      const read = await s.host.view(1);
      expect(read.sent).toMatchObject({ ok: false, reason: 'session-busy' });
    }
    expect(s.worker.started).toBe(1);
    expect(s.worker.aborted).toBe(0);
    expect(s.preempted()).toBe(0);
    release();
    expect(await s.host.settle(run)).toMatchObject({ ok: true, reply: { resultSequence: 1 } });
    // After the run the read is served.
    const after = await s.host.view(1);
    expect(after.sent).toMatchObject({ ok: true });
    expect(after.page?.ok).toBe(true);
    await s.close();
  });
});
