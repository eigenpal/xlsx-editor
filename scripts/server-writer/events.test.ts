// The event checks of the writer study, over fixed synthetic event lists only.
import { describe, expect, test } from 'bun:test';
import type { SupervisorEvent } from '../../packages/server/src/supervisor/telemetry';
import { FIXTURE_OPEN_WORK } from '../server-calculation/cases';
import { TELEMETRY_KEYS } from '../server-calculation/telemetry';
import { CASE_IDS, CASE_PLAN } from './cases';
import { expectedTelemetry, summarizeWriterActivations, telemetryMismatches } from './events';

type Raw = Record<string, unknown>;
let at = 1000;
let op = 0;
const ev = (kind: string, fields: Raw): Raw => ({ kind, atMs: at++, ...fields });
const readings = {
  cpuMicros: 0,
  elapsedMs: 5,
  replyBytes: 64,
  peakMemoryBytes: 1 << 20,
  memorySampleCount: 1,
  memoryPeakAtBeginBytes: 1 << 20,
  memoryPeakAtEndBytes: 1 << 20,
  pageFaults: 0,
  majorPageFaults: 0,
};
/** One operation of `command` on worker 1: its begin and its completed end. */
function operation(command: string, job: number, over: Raw = {}): Raw[] {
  const n = ++op;
  return [
    ev('operation-began', { worker: 1, op: n, job, command, attempt: 1, waitMs: 0 }),
    ev('operation-ended', {
      worker: 1,
      op: n,
      job,
      command,
      end: 'completed',
      ...readings,
      ...over,
    }),
  ];
}
const jobEnded = (job: number) => ev('job-ended', { job, cause: 'completed', shutdown: false });
/** A cold open, one committed write and its confirm, one page, and the close. */
function good(): Raw[] {
  at = 1000;
  op = 0;
  return [
    ...operation('open', 0),
    ev('workbook-opened', { worker: 1, mode: 'new', work: { ...FIXTURE_OPEN_WORK } }),
    ev('worker-ready', { worker: 1 }),
    ...operation('write', 1),
    jobEnded(1),
    ...operation('confirm', 0),
    ...operation('view', 2),
    jobEnded(2),
    ev('worker-retired', { worker: 1, cause: 'close' }),
  ];
}
const summary = (events: readonly Raw[]) =>
  summarizeWriterActivations(events as unknown as SupervisorEvent[]);
const confirmAt = (events: Raw[]) => events.findIndex((e) => e.command === 'confirm');

describe('the writer events', () => {
  test('pair a write, its confirm and a page on one warm worker', () => {
    const s = summary(good());
    expect(s.faults).toBe(0);
    expect(s.activations.map((a) => [a.mode, a.views])).toEqual([['new', 1]]);
  });

  test('refuse a confirm that breaks its contract', () => {
    const variants: [string, (events: Raw[]) => Raw[]][] = [
      ['client job', (e) => e.map((x) => (x.command === 'confirm' ? { ...x, job: 3 } : x))],
      ['second attempt', (e) => e.map((x, i) => (i === confirmAt(e) ? { ...x, attempt: 2 } : x))],
      [
        'failed end',
        (e) => e.map((x, i) => (i === confirmAt(e) + 1 ? { ...x, end: 'cancelled' } : x)),
      ],
      [
        'empty reply',
        (e) => e.map((x, i) => (i === confirmAt(e) + 1 ? { ...x, replyBytes: 0 } : x)),
      ],
      ['no end', (e) => e.filter((_, i) => i !== confirmAt(e) + 1)],
      [
        'before any write',
        (e) => {
          const c = confirmAt(e);
          const pair = e.slice(c, c + 2);
          const rest = e.filter((_, i) => i < c || i > c + 1);
          return [...rest.slice(0, 3), ...pair, ...rest.slice(3)];
        },
      ],
      [
        'after a page',
        (e) => {
          const c = confirmAt(e);
          const pair = e.slice(c, c + 2);
          const rest = e.filter((_, i) => i < c || i > c + 1);
          return [...rest.slice(0, -1), ...pair, rest.at(-1)!];
        },
      ],
      [
        'overlapping a page',
        (e) => {
          const c = confirmAt(e);
          // The page begins before the confirm ends.
          const out = [...e];
          const [end] = out.splice(c + 1, 1);
          out.splice(c + 2, 0, end!);
          return out;
        },
      ],
      ['unknown worker', (e) => e.map((x) => (x.command === 'confirm' ? { ...x, worker: 7 } : x))],
      [
        'client job at its begin only',
        (e) => e.map((x, i) => (i === confirmAt(e) ? { ...x, job: 3 } : x)),
      ],
      [
        'no end, as the last operation',
        // The confirm runs last and never ends: the page and its job are gone.
        (e) =>
          e.filter(
            (x, i) =>
              i !== confirmAt(e) + 1 &&
              x.command !== 'view' &&
              !(x.kind === 'job-ended' && x.job === 2)
          ),
      ],
      [
        'after its worker retired',
        (e) => {
          const c = confirmAt(e);
          const pair = e.slice(c, c + 2);
          const rest = e.filter(
            (x, i) =>
              (i < c || i > c + 1) &&
              x.command !== 'view' &&
              !(x.kind === 'job-ended' && x.job === 2)
          );
          return [...rest, ...pair];
        },
      ],
    ];
    for (const [name, change] of variants)
      expect({ name, faulty: summary(change(good())).faults > 0 }).toEqual({ name, faulty: true });
  });

  test('keep the workbook pairing for every other event', () => {
    const e = good();
    // A page that ends before its begin, and a worker that never retires.
    expect(
      summary(e.filter((x) => !(x.command === 'view' && x.kind === 'operation-began'))).faults
    ).toBeGreaterThan(0);
    expect(summary(e.slice(0, -1)).faults).toBeGreaterThan(0);
  });

  test('expect one confirm per commit and one job per page and write', () => {
    for (const id of CASE_IDS) {
      const p = CASE_PLAN[id];
      const t = expectedTelemetry(id);
      const writes = p.commits + p.duplicates + p.refusedAnswers;
      expect(t['began.confirm']).toBe(p.commits);
      expect(t['began.write']).toBe(writes);
      // A save that reached the supervisor runs one job under one save lock.
      const saves = p.saves + p.saveRefusals;
      expect(t['began.save']).toBe(saves);
      expect(t['residency.save-acquired']).toBe(saves);
      expect(t['residency.save-released']).toBe(saves);
      expect(t['jobs.completed']).toBe(writes + p.pages + saves);
      expect(t['opened.recover']).toBe(p.losses);
      // Each reopen is a new session: a new open, and a close of its own.
      expect(t['opened.new']).toBe(1 + p.reopens);
      expect(t['retired.close']).toBe(1 + p.reopens);
      expect(Object.keys(t)).toEqual([...TELEMETRY_KEYS]);
      // A planned loss may retire as either cause; their sum is exact.
      const lost = { ...t, 'retired.lost': p.losses };
      expect(telemetryMismatches(id, lost)).toEqual([]);
      const both = { ...t, 'retired.lost': p.losses, 'retired.connection-closed': 1 };
      expect(telemetryMismatches(id, both)).toEqual(['retired.loss']);
    }
  });
});
