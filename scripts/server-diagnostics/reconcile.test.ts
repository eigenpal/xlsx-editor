import { describe, expect, test } from 'bun:test';

import type { FindingCode } from './catalog.ts';
import { driveScenario, type Scenario } from './oracle.ts';
import { collect, type Collected, type DiagnosticEvent, type EventInput } from './recorder.ts';
import { reconcile } from './reconcile.ts';
import { SECRET, standardScenario, testRecorder } from './test-support.ts';

const codes = (c: Collected): FindingCode[] => reconcile(c).findings.map((f) => f.code);

/** The standard trace, and a copy with some records removed as if they were lost in transit. */
function standardTrace(): {
  trace: Collected;
  worker: readonly number[];
  handoffs: readonly number[];
} {
  const { recorder, clocks } = testRecorder();
  const { workerSeqs, handoffSeqs } = driveScenario(standardScenario(), recorder, clocks);
  return { trace: collect(recorder), worker: workerSeqs, handoffs: handoffSeqs };
}

const without = (trace: Collected, drop: (e: DiagnosticEvent) => boolean): Collected => ({
  ...trace,
  events: trace.events.filter((e) => !drop(e)),
});

/**
 * Records `inputs` on a fresh recorder and collects them. After each start, the worker confirms
 * that it loaded, so the trace holds worker evidence for every started attempt.
 */
function traceOf(inputs: readonly EventInput[]): Collected {
  const { recorder, clocks } = testRecorder();
  const write = (input: EventInput): void => {
    clocks.advance('supervisor', 1);
    clocks.advance('worker', 1);
    const r = recorder.record(input);
    if (!r.ok) throw new Error(`fixture record refused: ${r.reason}`);
  };
  for (const input of inputs) {
    write(input);
    if (input.kind === 'start')
      write({
        author: 'worker',
        kind: 'phase',
        code: 'loaded',
        job: input.job,
        attempt: input.attempt,
      });
  }
  return collect(recorder);
}

describe('the standard trace', () => {
  test('is complete with no finding', () => {
    const result = reconcile(standardTrace().trace);
    expect(result.findings).toEqual([]);
    expect(result.complete).toBe(true);
  });
});

describe('loss of a record and of a handoff', () => {
  test('a removed receive leaves an unpaired send and a sequence gap', () => {
    const { trace, handoffs } = standardTrace();
    const receive = trace.events.find((e) => handoffs.includes(e.seq) && e.kind === 'receive')!;
    const found = codes(without(trace, (e) => e.seq === receive.seq));
    expect(found).toContain('unpaired-send');
    expect(found).toContain('sequence-gap');
  });

  test('a removed send leaves an unpaired receive and the caused record names a missing cause', () => {
    const { trace, handoffs } = standardTrace();
    const sent = trace.events.find((e) => handoffs.includes(e.seq) && e.kind === 'send')!;
    const found = codes(without(trace, (e) => e.seq === sent.seq));
    expect(found).toContain('unpaired-receive');
    expect(found).toContain('unknown-cause');
  });

  test('a send that a worker never delivers is excused only by an abrupt exit after it', () => {
    const base = {
      author: 'worker' as const,
      kind: 'send' as const,
      handoff: 9,
      worker: 4,
      value: 1,
    };
    const lost = traceOf([
      base,
      { author: 'isolation', kind: 'exit', code: 'worker-lost', worker: 4 },
    ]);
    expect(codes(lost)).not.toContain('unpaired-send');
    const orderly = traceOf([
      base,
      { author: 'isolation', kind: 'exit', code: 'completed', worker: 4 },
    ]);
    expect(codes(orderly)).toContain('unpaired-send');
    // A worker cannot excuse its own missing delivery.
    const claimed = traceOf([
      base,
      { author: 'worker', kind: 'exit', code: 'worker-lost', worker: 4 },
    ]);
    expect(codes(claimed)).toContain('unpaired-send');
    expect(codes(claimed)).toContain('self-reported-cause');
  });

  test('a duplicated handoff is a finding, not two deliveries', () => {
    const t = traceOf([
      { author: 'supervisor', kind: 'send', handoff: 3, value: 1 },
      { author: 'worker', kind: 'receive', handoff: 3, value: 1 },
      { author: 'worker', kind: 'receive', handoff: 3, value: 1 },
    ]);
    expect(codes(t)).toEqual(['duplicate-handoff']);
  });
});

describe('the last confirmed phase survives the loss of every worker record', () => {
  test('with all worker records removed, supervisor phases and exits still stand', () => {
    const { trace, worker } = standardTrace();
    const full = reconcile(trace);
    const lost = reconcile(without(trace, (e) => worker.includes(e.seq)));
    expect(lost.complete).toBe(false);
    expect(lost.jobs.map((j) => [j.job, j.lastPhase, j.lastAttempt, j.provenExit, j.end])).toEqual(
      full.jobs.map((j) => [j.job, j.lastPhase, j.lastAttempt, j.provenExit, j.end])
    );
    // The worker side is unavailable, never zero. The lost records show as sequence gaps.
    const started = lost.jobs.filter((j) => j.provenExit !== null);
    expect(started.every((j) => j.workerEvidence === 'unavailable')).toBe(true);
    expect(lost.totals.workerRecords).toBe(0);
    expect(lost.findings.map((f) => f.code)).toContain('sequence-gap');
  });

  test('when the worker writes records, a started job without one is named', () => {
    const { trace, worker } = standardTrace();
    // Remove the worker records of the first job only: the other jobs keep theirs.
    const firstJob = trace.events.find((e) => e.kind === 'start')!.job;
    const lost = reconcile(without(trace, (e) => worker.includes(e.seq) && e.job === firstJob));
    const named = lost.findings.filter((f) => f.code === 'worker-evidence-unavailable');
    expect(named).toHaveLength(1);
    expect(lost.jobs.find((j) => j.job === firstJob)!.workerEvidence).toBe('unavailable');
  });
});

describe('externally proven causes', () => {
  const memoryCase = (limitAuthor: 'isolation' | 'worker' | null): Collected =>
    traceOf([
      { author: 'admission', kind: 'admit', job: 1, attempt: 1 },
      { author: 'isolation', kind: 'start', job: 1, attempt: 1, worker: 1 },
      { author: 'isolation', kind: 'cpu', job: 1, attempt: 1, value: 40 },
      ...(limitAuthor === null
        ? []
        : [{ author: limitAuthor, kind: 'limit-event', code: 'memory', worker: 1 } as EventInput]),
      { author: 'isolation', kind: 'exit', code: 'memory-limit', worker: 1 },
      { author: 'admission', kind: 'end', code: 'memory-limit', job: 1, attempt: 1, value: 40 },
    ]);

  test('an external memory limit event proves a memory-limit exit and end', () => {
    const r = reconcile(memoryCase('isolation'));
    expect(r.findings).toEqual([]);
    expect(r.jobs[0]!.provenExit).toBe('memory-limit');
  });

  test('without a limit event a lost process proves no cause', () => {
    const r = reconcile(memoryCase(null));
    expect(r.findings.map((f) => f.code)).toEqual(['unproven-limit', 'unproven-limit']);
    expect(r.jobs[0]!.provenExit).toBe('worker-lost');
  });

  test('a limit event that the worker reports is a claim, never proof', () => {
    const r = reconcile(memoryCase('worker'));
    expect(r.findings.map((f) => f.code)).toContain('self-reported-cause');
    expect(r.findings.map((f) => f.code)).toContain('unproven-limit');
    expect(r.jobs[0]!.provenExit).toBe('worker-lost');
  });

  test('CPU that the worker reports is a claim, and the job CPU stays unmeasured', () => {
    const t = traceOf([
      { author: 'isolation', kind: 'start', job: 1, attempt: 1, worker: 1 },
      { author: 'worker', kind: 'cpu', job: 1, attempt: 1, value: 5 },
      { author: 'admission', kind: 'end', code: 'completed', job: 1, attempt: 1, value: 5 },
    ]);
    const r = reconcile(t);
    expect(r.findings.map((f) => f.code)).toEqual(['self-reported-cause', 'cpu-unmeasured']);
    expect(r.jobs[0]!.cpuUsefulMicros).toBeNull();
    expect(r.totals.cpuUsefulMicros).toBeNull();
  });
});

describe('clocks', () => {
  test('a queue wait across two clocks is refused', () => {
    const t = traceOf([
      { author: 'admission', kind: 'queue-enter', job: 1, attempt: 1 },
      { author: 'worker', kind: 'queue-exit', job: 1, attempt: 1 },
    ]);
    expect(codes(t)).toContain('queue-cross-clock');
    const unpaired = traceOf([{ author: 'admission', kind: 'queue-exit', job: 1, attempt: 1 }]);
    expect(codes(unpaired)).toEqual(['queue-unpaired']);
  });

  test('a clock that goes back makes the evidence incomplete', () => {
    const { recorder, clocks } = testRecorder();
    clocks.advance('supervisor', 5);
    recorder.record({ author: 'admission', kind: 'admit', job: 1, attempt: 1 });
    clocks.advance('supervisor', -1);
    recorder.record({ author: 'admission', kind: 'queue-enter', job: 1, attempt: 1 });
    expect(codes(collect(recorder))).toEqual(['clock-regression']);
  });
});

describe('supersession and retry', () => {
  const retryCase = (link: 'end' | 'none' | 'other-job', attempt: number): Collected => {
    const inputs: EventInput[] = [
      { author: 'isolation', kind: 'start', job: 1, attempt: 1, worker: 1 },
      { author: 'isolation', kind: 'cpu', job: 1, attempt: 1, value: 30 },
      { author: 'admission', kind: 'end', code: 'failed', job: 1, attempt: 1, value: 30 },
      { author: 'isolation', kind: 'start', job: 2, attempt: 9, worker: 2 },
      { author: 'isolation', kind: 'cpu', job: 2, attempt: 9, value: 1 },
      { author: 'admission', kind: 'end', code: 'completed', job: 2, attempt: 9, value: 1 },
    ];
    // Each start adds a worker record: the ends of jobs 1 and 2 are records 3 and 7.
    const causes = link === 'end' ? [3] : link === 'other-job' ? [7] : [];
    inputs.push(
      { author: 'admission', kind: 'retry', job: 1, attempt, causes },
      { author: 'isolation', kind: 'start', job: 1, attempt, worker: 3 },
      { author: 'isolation', kind: 'cpu', job: 1, attempt, value: 20 },
      { author: 'admission', kind: 'end', code: 'completed', job: 1, attempt, value: 50 }
    );
    return traceOf(inputs);
  };

  test('a linked retry consumes the same job budget, and the failed attempt stays discarded', () => {
    const r = reconcile(retryCase('end', 2));
    expect(r.findings).toEqual([]);
    const job = r.jobs.find((j) => j.job === 1)!;
    expect([job.attempts, job.cpuUsefulMicros, job.cpuDiscardedMicros]).toEqual([2, 20, 30]);
  });

  test('a retry without a link to the earlier end, or to another job, is unlinked', () => {
    expect(codes(retryCase('none', 2))).toContain('retry-unlinked');
    expect(codes(retryCase('other-job', 2))).toContain('retry-unlinked');
  });

  test('a retry that reuses its attempt is a finding', () => {
    expect(codes(retryCase('end', 1))).toContain('retry-reused-attempt');
  });

  test('a job CPU that resets between attempts is a budget mismatch', () => {
    const t = retryCase('end', 2);
    const reset = {
      ...t,
      events: t.events.map((e) =>
        e.kind === 'end' && e.job === 1 && e.code === 'completed' ? { ...e, value: 20 } : e
      ),
    };
    expect(codes(reset)).toEqual(['budget-mismatch']);
  });

  test('a supersession must name a replacement that starts after it', () => {
    const base: EventInput[] = [
      { author: 'isolation', kind: 'start', job: 1, attempt: 1, worker: 1 },
      { author: 'isolation', kind: 'cpu', job: 1, attempt: 1, value: 8 },
      { author: 'admission', kind: 'end', code: 'cancelled', job: 1, attempt: 1, value: 8 },
    ];
    const replacement: EventInput[] = [
      { author: 'isolation', kind: 'start', job: 2, attempt: 2, worker: 2 },
      { author: 'isolation', kind: 'cpu', job: 2, attempt: 2, value: 4 },
      { author: 'admission', kind: 'end', code: 'completed', job: 2, attempt: 2, value: 4 },
    ];
    const supersede: EventInput = { author: 'admission', kind: 'supersede', job: 1, related: 2 };
    const ordered = reconcile(traceOf([...base, supersede, ...replacement]));
    expect(ordered.findings).toEqual([]);
    expect(ordered.jobs[0]!.supersededBy).toBe(2);
    expect(ordered.totals).toMatchObject({ cpuUsefulMicros: 4, cpuDiscardedMicros: 8 });
    expect(codes(traceOf([...base, ...replacement, supersede]))).toContain('supersede-unlinked');
    expect(codes(traceOf([...base, supersede]))).toContain('supersede-unlinked');
  });

  test('a job that ends twice, or starts and never ends, is a finding', () => {
    const twice = traceOf([
      { author: 'isolation', kind: 'start', job: 1, attempt: 1, worker: 1 },
      { author: 'isolation', kind: 'cpu', job: 1, attempt: 1, value: 1 },
      { author: 'admission', kind: 'end', code: 'completed', job: 1, attempt: 1, value: 1 },
      { author: 'admission', kind: 'end', code: 'failed', job: 1, attempt: 1, value: 1 },
    ]);
    expect(codes(twice)).toContain('job-ended-twice');
    const open = traceOf([{ author: 'isolation', kind: 'start', job: 1, attempt: 1, worker: 1 }]);
    expect(codes(open)).toContain('job-unterminated');
  });

  test('CPU readings never go back inside an attempt', () => {
    const t = traceOf([
      { author: 'isolation', kind: 'start', job: 1, attempt: 1, worker: 1 },
      { author: 'isolation', kind: 'cpu', job: 1, attempt: 1, value: 9 },
      { author: 'isolation', kind: 'cpu', job: 1, attempt: 1, value: 4 },
      { author: 'admission', kind: 'end', code: 'completed', job: 1, attempt: 1, value: 9 },
    ]);
    expect(codes(t)).toContain('cpu-regression');
  });
});

describe('coalesced work', () => {
  test('an exact set keeps its members, and an overflowed set never invents them', () => {
    const t = traceOf([
      {
        author: 'admission',
        kind: 'coalesce',
        code: 'exact',
        job: 1,
        value: 3,
        members: [41, 42, 44],
      },
      { author: 'admission', kind: 'coalesce', code: 'contiguous', job: 2, value: 400 },
      { author: 'admission', kind: 'coalesce', code: 'incomplete', job: 3, value: 30 },
    ]);
    expect(t.events.map((e) => e.members)).toEqual([[1, 2, 3], [], []]);
    expect(codes(t)).toEqual(['attribution-overflow']);
  });
});

describe('bounded findings', () => {
  test('past the cap, findings only count, and the truncation is named', () => {
    const inputs: EventInput[] = Array.from({ length: 80 }, (_, i) => ({
      author: 'worker',
      kind: 'receive',
      handoff: i + 1,
      value: 1,
    }));
    const r = reconcile(traceOf(inputs));
    expect(r.findings).toHaveLength(64);
    expect(r.moreFindings).toBe(17);
    expect(r.complete).toBe(false);
  });
});

describe('scenario with an unproven limit', () => {
  test('a claimed memory limit without a reading is a lost worker', () => {
    const scenario: Scenario = {
      handoffBase: SECRET.handoffBase,
      jobs: [
        {
          id: 5,
          attempts: [
            { id: 6, worker: 7, fate: 'memory-limit', proven: false, cpuMicros: 70, phases: 2 },
          ],
        },
      ],
    };
    const { recorder, clocks } = testRecorder();
    driveScenario(scenario, recorder, clocks);
    const r = reconcile(collect(recorder));
    expect(r.findings).toEqual([]);
    expect([r.jobs[0]!.end, r.jobs[0]!.provenExit]).toEqual(['lost', 'worker-lost']);
  });
});
