// The event summary of the workbook study (server-workbook-calculation task 2.2). Test-only. The
// events are tiny synthetic objects; nothing starts a supervisor or a worker.
import { describe, expect, test } from 'bun:test';
import type { ResidencyEvent } from '../../packages/server/src/residency/manager-types';
import type { SupervisorEvent } from '../../packages/server/src/supervisor/telemetry';
import { CASE_IDS } from './cases';
import {
  RESIDENCY_STEPS,
  TELEMETRY_KEYS,
  expectedTelemetry,
  summarizeTelemetry,
  telemetryMismatches,
} from './telemetry';
import { goodTelemetry } from './test-fixtures';

const ev = (e: Record<string, unknown>) => e as unknown as SupervisorEvent;
const res = (e: Record<string, unknown>) => e as unknown as ResidencyEvent;
const MARK = 'MARK-secret-text';
const RETIRED = {
  kind: 'worker-retired',
  worker: 7,
  cause: 'close',
  attribution: 'closed',
  limit: 'none',
  cleanup: 'verified',
  pidsEvents: 0,
  peakMemoryBytes: null,
  cpuMicros: null,
};

describe('the event summary', () => {
  test('counts each event under its fixed code and keeps no event field', () => {
    const t = summarizeTelemetry(
      [
        ev({ kind: 'operation-began', command: 'open', worker: 7, op: 3, job: 0 }),
        ev({ kind: 'operation-ended', command: 'open', end: 'completed', replyBytes: 99 }),
        ev({ kind: 'operation-began', command: 'view' }),
        ev({ kind: 'operation-ended', command: 'view', end: 'refused' }),
        ev({ kind: 'job-ended', cause: 'completed', shutdown: false }),
        ev({ kind: 'job-ended', cause: 'cancelled', shutdown: true }),
        ev({ kind: 'worker-ready', worker: 7 }),
        ev(RETIRED),
        ev({ ...RETIRED, cause: 'lost', pidsEvents: null }),
        ev({ kind: 'refused', reason: 'revision-mismatch' }),
        ev({ kind: 'preempted', job: 2 }),
        ev({ kind: 'reclaim-confirmed', workers: 1 }),
        ev({ kind: 'workbook-opened', worker: 7, mode: 'new', work: {} }),
        ev({ kind: 'workbook-opened', worker: 8, mode: 'recover', work: {} }),
      ],
      [
        res({ action: 1, step: 'activate-begin', reason: null, residentWorkers: 0 }),
        res({ action: 1, step: 'launched', reason: null, residentWorkers: 1 }),
        res({ action: 2, step: 'refused', reason: 'capacity', residentWorkers: 2 }),
      ]
    );
    expect(Object.keys(t)).toEqual([...TELEMETRY_KEYS]);
    const nonZero = Object.fromEntries(Object.entries(t).filter(([, v]) => v !== 0));
    expect(nonZero).toEqual({
      'began.open': 1,
      'began.view': 1,
      'ended.open.completed': 1,
      'ended.view.refused': 1,
      'jobs.completed': 1,
      'jobs.cancelled': 1,
      jobsShutdown: 1,
      preempted: 1,
      workersReady: 1,
      'retired.close': 1,
      'retired.lost': 1,
      'exit.closed': 2,
      'limit.none': 2,
      'cleanup.verified': 2,
      reclaims: 1,
      'opened.new': 1,
      'opened.recover': 1,
      'refused.revision-mismatch': 1,
      'residency.activate-begin': 1,
      'residency.launched': 1,
      'residency.refused': 1,
      residencyRefused: 1,
      peakResidentWorkers: 2,
    });
  });

  test('counts a field outside the fixed lists as unknown, never as its text', () => {
    const t = summarizeTelemetry(
      [
        ev({ kind: MARK }),
        ev({ kind: 'operation-began', command: MARK }),
        ev({ kind: 'operation-began', command: '__proto__' }),
        ev({ kind: 'operation-ended', command: 'view', end: MARK }),
        ev({ kind: 'job-ended', cause: MARK, shutdown: false }),
        ev({ kind: 'job-ended', cause: 'completed', shutdown: MARK }),
        ev({ kind: 'worker-retired', cause: MARK }),
        ev({ ...RETIRED, attribution: MARK, limit: MARK, cleanup: MARK, pidsEvents: MARK }),
        ev({ ...RETIRED, attribution: '__proto__', pidsEvents: -1 }),
        ev({ ...RETIRED, pidsEvents: 1.5 }),
        ev({ kind: 'refused', reason: MARK }),
        ev({ kind: 'workbook-opened', mode: MARK }),
      ],
      [
        res({ step: MARK, reason: null, residentWorkers: 1 }),
        res({ step: 'launched', reason: null, residentWorkers: -1 }),
        res({ step: 'launched', reason: null, residentWorkers: MARK }),
      ]
    );
    // The bare retirement lacks its attribution, limit, cleanup and observation: 5 unknown codes.
    // The second one has 4 codes outside the lists, the third 2, and the fourth 1.
    expect(t.unknown).toBe(23);
    expect(t['jobs.completed']).toBe(1);
    expect(t['residency.launched']).toBe(2);
    expect(t.peakResidentWorkers).toBe(1);
    expect(Object.keys(t)).toEqual([...TELEMETRY_KEYS]);
    expect(JSON.stringify(t)).not.toContain('MARK');
  });

  test('lists every residency step once, and no key twice', () => {
    expect(new Set(RESIDENCY_STEPS).size).toBe(RESIDENCY_STEPS.length);
    expect(new Set(TELEMETRY_KEYS).size).toBe(TELEMETRY_KEYS.length);
  });
});

describe('the workload of each case', () => {
  test('matches the modelled summaries and compares the loss causes as a sum', () => {
    for (const id of CASE_IDS) {
      expect(Object.keys(expectedTelemetry(id))).toEqual([...TELEMETRY_KEYS]);
      expect(telemetryMismatches(id, goodTelemetry(id))).toEqual([]);
    }
    const lost = { ...goodTelemetry('recover'), 'retired.connection-closed': 0 };
    expect(telemetryMismatches('recover', lost)).toEqual(['retired.loss']);
    expect(telemetryMismatches('recover', { ...lost, 'retired.lost': 1 })).toEqual([]);
    expect(
      telemetryMismatches('stored-values', { ...goodTelemetry('stored-values'), 'retired.lost': 1 })
    ).toEqual(['retired.loss']);
    const { 'began.open': _, ...missing } = goodTelemetry('stored-values');
    expect(telemetryMismatches('stored-values', missing)).toEqual(['began.open']);
  });

  test('refuses a retirement that did not exit cleanly, whatever its retire cause', () => {
    // Each worker of a case exits `closed` with no limit and verified cleanup, the lost one too.
    expect(CASE_IDS.map((id) => expectedTelemetry(id)['exit.closed'])).toEqual([1, 1, 1, 2, 1]);
    const rows: [Record<string, unknown>, string[]][] = [
      [{ attribution: 'memory-limit' }, ['exit.closed', 'exit.memory-limit']],
      [{ attribution: 'cpu-budget' }, ['exit.closed', 'exit.cpu-budget']],
      [{ attribution: 'worker-lost' }, ['exit.closed', 'exit.worker-lost']],
      [{ attribution: 'failed' }, ['exit.closed', 'exit.failed']],
      [{ attribution: 'none' }, ['exit.closed', 'exit.none']],
      [{ attribution: 'refused' }, ['exit.closed', 'exit.refused']],
      [{ limit: 'memory' }, ['limit.none', 'limit.memory']],
      [{ limit: 'cpu' }, ['limit.none', 'limit.cpu']],
      [{ cleanup: 'group-remains' }, ['cleanup.verified', 'cleanup.group-remains']],
      [{ cleanup: 'pending' }, ['cleanup.verified', 'cleanup.pending']],
      [{ pidsEvents: 3 }, ['pidsEvents']],
      [{ attribution: MARK }, ['exit.closed', 'unknown']],
    ];
    for (const cause of ['close', 'lost', 'connection-closed'])
      for (const [edit, want] of rows) {
        // The recovery case: one worker retires cleanly, the other with the edit.
        const events = [ev(RETIRED), ev({ ...RETIRED, worker: 8, cause, ...edit })];
        const t = { ...goodTelemetry('recover') };
        const got = summarizeTelemetry(events, []);
        for (const k of TELEMETRY_KEYS.filter((k) =>
          /^(exit|limit|cleanup)\.|^pidsEvents$|^unknown$/.test(k)
        ))
          t[k] = got[k]!;
        expect({ cause, edit, mismatches: telemetryMismatches('recover', t).sort() }).toEqual({
          cause,
          edit,
          mismatches: [...want].sort(),
        });
        expect(JSON.stringify(got)).not.toContain('MARK');
      }
    const clean = summarizeTelemetry(
      [ev(RETIRED), ev({ ...RETIRED, worker: 8, cause: 'lost' })],
      []
    );
    const t = { ...goodTelemetry('recover') };
    for (const k of TELEMETRY_KEYS.filter((k) => /^(exit|limit|cleanup)\./.test(k)))
      t[k] = clean[k]!;
    expect(telemetryMismatches('recover', t)).toEqual([]);
  });
});
