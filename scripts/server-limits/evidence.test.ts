// The fail-closed check of live evidence (server-workbook-calculation task 1.4; validation.md,
// "Checks to add before release"). Every input is generated in `fixtures.ts`. Each control
// changes one part of a complete record and expects its own gap code.
import { describe, expect, test } from 'bun:test';
import { mkdirSync, mkdtempSync, rmSync, symlinkSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { CASE_IDS, type GapCode, checkCase } from './cases';
import { LIMITS_PROFILE } from './profile';
import { checkEvidence, readBoundedJson } from './evidence';
import {
  completeSummary,
  interruptedSummary,
  interruptionRecord,
  context,
  passingParts,
  probeReads,
  probeReport,
  loweredPreflight,
  loweredReading,
  validEvidence,
} from './fixtures';

type Rec = Record<string, unknown>;

function caseRow(e: Rec, id: string): Rec {
  return (e.cases as Rec[]).find((c) => c.id === id) as Rec;
}

function codes(e: unknown, ctx = context()): GapCode[] {
  return checkEvidence(e, ctx).gaps.map((g) => g.code);
}

describe('complete evidence', () => {
  test('a complete pinned record is accepted with every case passed', () => {
    const r = checkEvidence(validEvidence(), context());
    expect(r.gaps).toEqual([]);
    expect(r.accepted).toBe(true);
    expect(r.cases.map((c) => c.id)).toEqual([...CASE_IDS]);
    expect(r.cases.every((c) => c.pass)).toBe(true);
    expect(r.probes).toEqual({ read: 3, passed: 3 });
  });

  test('every case has a passing record and its own failing field', () => {
    const parts = passingParts();
    for (const id of CASE_IDS) {
      expect(checkCase(id, parts[id])).toEqual([]);
      expect(checkCase(id, { external: null, supervisor: null }).length).toBeGreaterThan(0);
    }
  });
});

describe('fail closed on missing or unpinned parts', () => {
  test('no object, wrong schema', () => {
    expect(codes(null)).toContain('schema-mismatch');
    expect(codes({ ...validEvidence(), schema: 'server-limits-evidence/0' })).toContain(
      'schema-mismatch'
    );
  });

  test('profile absent or changed', () => {
    const e = validEvidence();
    delete e.profile;
    expect(codes(e)).toContain('profile-unpinned');
    const f = validEvidence();
    f.profile = { id: 'server-limits/design-6/1', sha256: '0'.repeat(64) };
    expect(codes(f)).toContain('profile-mismatch');
  });

  test('pins absent, malformed, of another commit or on a changed tree', () => {
    const e = validEvidence();
    delete e.pins;
    expect(codes(e)).toContain('pins-missing');
    const f = validEvidence();
    (f.pins as Rec).node = 'v22.1.0';
    expect(checkEvidence(f, context()).gaps).toContainEqual({
      code: 'pins-missing',
      field: 'pins.node',
    });
    expect(codes(validEvidence(), context({ expectedCommit: 'f'.repeat(40) }))).toContain(
      'pins-mismatch'
    );
    expect(codes(validEvidence(), context({ expectedCommit: null }))).toContain('pins-mismatch');
    expect(codes(validEvidence(), context({ treeDirty: true }))).toContain('tree-dirty');
  });

  test('preflight absent or different from the profile', () => {
    const e = validEvidence();
    delete e.preflight;
    expect(codes(e)).toContain('preflight-missing');
    for (const [group, name, wrong] of [
      ['worker', 'memoryMax', '2147483648'],
      ['worker', 'memoryMax', '268435456'],
      ['worker', 'swapMax', 'max'],
      ['worker', 'cpuMax', 'max 100000'],
      ['worker', 'pidsMax', '128'],
      ['work', 'memoryMax', '1073741824'],
      ['parent', 'cpuMax', '800000 100000'],
    ] as const) {
      const f = validEvidence();
      ((f.preflight as Rec)[group] as Rec)[name] = wrong;
      expect(checkEvidence(f, context()).gaps).toEqual([
        { code: 'preflight-mismatch', field: `preflight.${group}.${name}` },
      ]);
    }
    const g = validEvidence();
    delete ((g.preflight as Rec).worker as Rec).pidsMax;
    expect(codes(g)).toEqual(['preflight-missing']);
    const h = validEvidence();
    (h.preflight as Rec).controllers = ['cpu', 'memory'];
    (h.preflight as Rec).reaped = 'leftovers';
    expect(codes(h)).toEqual(['preflight-mismatch', 'preflight-mismatch']);
    const i = validEvidence();
    (i.preflight as Rec).worker = 'ok';
    expect(codes(i)).toEqual(['preflight-missing']);
  });

  test('a run with lowered workers keeps its own preflight, matched to what ran', () => {
    const fields = (e: unknown) =>
      checkEvidence(e, context()).gaps.map((g) => `${g.code}:${g.case ?? ''}:${g.field ?? ''}`);
    const run = (e: Rec) => (e.runs as Rec[]).find((r) => r.owner === 'failure-producer') as Rec;
    expect(codes(validEvidence())).toEqual([]);
    const lowered = loweredPreflight();
    for (const memoryMax of ['1048576', '2147483648', '256M', '0256']) {
      const f = validEvidence();
      run(f).preflight = { ...lowered, worker: { ...(lowered.worker as Rec), memoryMax } };
      const got = fields(f);
      expect(got).toContain('preflight-mismatch::runs.failure-producer.preflight.worker.memoryMax');
      // The readings cannot agree with an invalid limit: each is a preflight gap too.
      expect(got.every((x) => x.startsWith('preflight-'))).toBe(true);
    }
    const g = validEvidence();
    run(g).preflight = { ...lowered, work: { ...(lowered.work as Rec), swapMax: 'max' } };
    expect(codes(g)).toEqual(['preflight-mismatch']);
    // The failure producer must give its preflight.
    const m = validEvidence();
    delete run(m).preflight;
    expect(new Set(codes(m))).toEqual(new Set(['preflight-missing']));
    expect(fields(m)).toContain('preflight-missing::runs.failure-producer.preflight');
  });

  test('the failure producer: readings and steps agree with its preflight', () => {
    const fields = (e: unknown) =>
      checkEvidence(e, context()).gaps.map((g) => `${g.code}:${g.case ?? ''}:${g.field ?? ''}`);
    const run = (e: Rec) => (e.runs as Rec[]).find((r) => r.owner === 'failure-producer') as Rec;
    // A valid lower limit in the preflight that the readings contradict.
    const c = validEvidence();
    const worker = (run(c).preflight as Rec).worker as Rec;
    worker.memoryMax = String(64 * 1024 * 1024);
    const got = fields(c);
    expect(got).toContain('preflight-mismatch:memory:external.memoryMaxBytes');
    expect(got).toContain('preflight-mismatch:memory:observedLimits.0.memoryMaxBytes');
    expect(got).toContain('preflight-mismatch:second-session:observedLimits.1.memoryMaxBytes');
    expect(got).toHaveLength(7);
    // The same lower limit, read the same everywhere, is consistent.
    const d = validEvidence();
    ((run(d).preflight as Rec).worker as Rec).memoryMax = String(64 * 1024 * 1024);
    for (const row of d.cases as Rec[]) {
      for (const reading of (row.observedLimits as Rec[] | undefined) ?? []) {
        reading.memoryMaxBytes = 64 * 1024 * 1024;
      }
    }
    const memory = caseRow(d, 'memory').external as Rec;
    memory.memoryMaxBytes = 64 * 1024 * 1024;
    memory.memoryPeakBytes = 64 * 1024 * 1024;
    expect(fields(d)).toEqual([]);
    // Each reading field, one change each.
    for (const [key, value] of [
      ['memoryMaxBytes', null],
      ['swapMaxBytes', 1],
      ['cpuQuotaMicros', 200_000],
      ['cpuPeriodMicros', null],
      ['pidsMax', 65],
      ['memoryMaxBytes', '268435456'],
    ] as const) {
      const e = validEvidence();
      ((caseRow(e, 'cpu').observedLimits as Rec[])[0] as Rec)[key] = value;
      expect(fields(e)).toEqual([`preflight-mismatch:cpu:observedLimits.0.${key}`]);
    }
    // Missing, empty, too many or malformed readings.
    for (const [value, at] of [
      [undefined, 'field-missing:cpu:observedLimits'],
      [[], 'field-invalid:cpu:observedLimits'],
      [[loweredReading(), loweredReading(), loweredReading()], 'field-invalid:cpu:observedLimits'],
      [{}, 'field-invalid:cpu:observedLimits'],
      [[{ ...loweredReading(), extra: 1 }], 'field-invalid:cpu:observedLimits.0'],
      [[null], 'field-invalid:cpu:observedLimits.0'],
    ] as const) {
      const e = validEvidence();
      if (value === undefined) delete caseRow(e, 'cpu').observedLimits;
      else caseRow(e, 'cpu').observedLimits = value as unknown;
      expect([at, fields(e)]).toEqual([at, [at]]);
    }
    // Steps: a failed step is a gap even when the outcome says pass.
    const f = validEvidence();
    (caseRow(f, 'cancel-ack').steps as Rec[])[1].pass = false;
    expect(caseRow(f, 'cancel-ack').outcome).toBe('pass');
    expect(fields(f)).toEqual(['case-failed:cancel-ack:steps.1']);
    for (const [value, at] of [
      [undefined, 'field-missing:memory:steps'],
      [[], 'field-invalid:memory:steps'],
      [[{ name: 'open new' }], 'field-invalid:memory:steps'],
      [[{ name: 'open new', pass: 'true' }], 'field-invalid:memory:steps'],
      [[{ name: 'open new', pass: true, note: 'x' }], 'field-invalid:memory:steps'],
      [[{ name: '<b>', pass: true }], 'field-invalid:memory:steps'],
      [
        Array.from({ length: 33 }, () => ({ name: 'step', pass: true })),
        'field-invalid:memory:steps',
      ],
    ] as const) {
      const e = validEvidence();
      if (value === undefined) delete caseRow(e, 'memory').steps;
      else caseRow(e, 'memory').steps = value as unknown;
      expect([at, fields(e)]).toEqual([at, [at]]);
    }
    // No input value reaches a gap: names and readings are never echoed.
    const h = validEvidence();
    caseRow(h, 'memory').steps = [{ name: 'synthetic note', pass: false }];
    expect(JSON.stringify(checkEvidence(h, context()).gaps)).not.toContain('synthetic');
  });

  test('runs: every owner once, with both reaps clean', () => {
    const e = validEvidence();
    (e.runs as Rec[]).pop();
    expect(codes(e)).toEqual(['run-missing']);
    const f = validEvidence();
    (f.runs as Rec[])[0].reapClean = false;
    (f.runs as Rec[])[1].supervisorReap = 'leftovers';
    expect(codes(f)).toEqual(['reap-unclean', 'reap-unclean']);
    const g = validEvidence();
    (g.runs as Rec[]).push({ ...(g.runs as Rec[])[0] });
    expect(codes(g)).toEqual(['run-unknown']);
    const h = validEvidence();
    delete h.runs;
    // Without runs, no failure row can be matched to a preflight.
    expect(codes(h)).toEqual(['schema-mismatch', ...Array(5).fill('preflight-missing')]);
  });

  test('cases missing, repeated, unknown or skipped', () => {
    const e = validEvidence();
    e.cases = (e.cases as Rec[]).filter((c) => c.id !== 'cleanup');
    expect(codes(e)).toEqual(['case-missing']);
    const f = validEvidence();
    (f.cases as Rec[]).push({ ...caseRow(f, 'cpu') });
    expect(codes(f)).toEqual(['case-repeated']);
    const g = validEvidence();
    (g.cases as Rec[]).push({ id: 'heap-only', outcome: 'pass' });
    expect(codes(g)).toEqual(['case-unknown']);
    const h = validEvidence();
    caseRow(h, 'capacity').outcome = 'skipped';
    expect(codes(h)).toEqual(['case-skipped']);
    const i = validEvidence();
    i.cases = 'all';
    expect(codes(i)).toContain('schema-mismatch');
  });

  test('a recorded pass never replaces the evidence', () => {
    const e = validEvidence();
    caseRow(e, 'memory').external = {};
    const r = checkEvidence(e, context());
    expect(r.accepted).toBe(false);
    expect(r.cases.find((c) => c.id === 'memory')?.pass).toBe(false);
  });
});

describe('case controls', () => {
  test('memory: a heap exception or lost process without oom_kill is unproven', () => {
    const e = validEvidence();
    (caseRow(e, 'memory').external as Rec).oomKillDelta = 0;
    (caseRow(e, 'memory').supervisor as Rec).attribution = 'worker-lost';
    // The interrupted trace of the memory producer repeats both in its outside proof.
    expect(codes(e)).toEqual(['cause-unproven', 'cause-unproven', 'diagnostics-incomplete']);
  });

  test('memory: a peak above the limit, a raised limit or swap use fail', () => {
    const e = validEvidence();
    const ext = caseRow(e, 'memory').external as Rec;
    ext.memoryPeakBytes = (ext.memoryMaxBytes as number) + 1;
    expect(codes(e)).toEqual(['threshold-exceeded']);
    const f = validEvidence();
    (caseRow(f, 'memory').external as Rec).memoryMaxBytes = 2 * 1024 ** 3;
    expect(codes(f)).toContain('field-invalid');
    const g = validEvidence();
    (caseRow(g, 'memory').external as Rec).swapPeakBytes = 4096;
    expect(codes(g)).toEqual(['threshold-exceeded']);
  });

  test('memory: replaying the failed calculation fails recovery', () => {
    const e = validEvidence();
    (caseRow(e, 'memory').supervisor as Rec).failedCalculationReplayed = true;
    expect(codes(e)).toEqual(['case-failed']);
  });

  test('cpu: usage below the budget, the wrong kill or a free reader fail', () => {
    const e = validEvidence();
    (caseRow(e, 'cpu').external as Rec).cpuUsageMicros = 1;
    expect(codes(e)).toEqual(['case-failed', 'diagnostics-incomplete']);
    const f = validEvidence();
    (caseRow(f, 'cpu').supervisor as Rec).kill = 'elapsed-budget';
    expect(codes(f)).toEqual(['cause-unproven', 'diagnostics-incomplete']);
    const g = validEvidence();
    (caseRow(g, 'cpu').supervisor as Rec).readerBlocked = false;
    expect(codes(g)).toEqual(['case-failed', 'diagnostics-incomplete']);
    const h = validEvidence();
    (caseRow(h, 'cpu').supervisor as Rec).bufferedReplyBytes = 17 * 1024 * 1024;
    expect(codes(h)).toEqual(['threshold-exceeded', 'diagnostics-incomplete']);
  });

  test('cancel: a slow acknowledgement or a late kill fail', () => {
    const e = validEvidence();
    (caseRow(e, 'cancel-ack').supervisor as Rec).cancelAckMs = 251;
    expect(codes(e)).toEqual(['threshold-exceeded']);
    const f = validEvidence();
    (caseRow(f, 'cancel-timeout').external as Rec).terminateAfterMs = 501;
    expect(codes(f)).toEqual(['threshold-exceeded']);
    const g = validEvidence();
    (caseRow(g, 'cancel-timeout').external as Rec).terminateAfterMs = 100;
    // A kill before the window ends is not the cancel watchdog.
    expect(codes(g)).toEqual(['case-failed']);
  });

  test('queue: a buffered body, an unbounded depth or lost invalidations fail', () => {
    const e = validEvidence();
    (caseRow(e, 'queue').external as Rec).bodyBytesPulled = 16;
    expect(codes(e)).toEqual(['case-failed']);
    const f = validEvidence();
    (caseRow(f, 'queue').supervisor as Rec).queuedEditsPeak = 9;
    expect(codes(f)).toEqual(['threshold-exceeded']);
    const g = validEvidence();
    (caseRow(g, 'queue').supervisor as Rec).invalidationsRetained = false;
    expect(codes(g)).toEqual(['case-failed']);
    const h = validEvidence();
    (caseRow(h, 'queue').supervisor as Rec).admission = 'memory-soft-limit';
    expect(codes(h)).toEqual(['case-failed']);
  });

  test('second session: too slow or not during a failure', () => {
    const e = validEvidence();
    (caseRow(e, 'second-session').external as Rec).otherEditElapsedMs = 1_001;
    expect(codes(e)).toEqual(['threshold-exceeded']);
    const f = validEvidence();
    (caseRow(f, 'second-session').supervisor as Rec).failure = 'none';
    expect(codes(f)).toEqual(['case-failed', 'diagnostics-incomplete']);
  });

  test('cleanup: leftovers, held slots, growth or too few cycles fail', () => {
    for (const [part, name, value, code] of [
      ['external', 'leftoverGroups', 1, 'case-failed'],
      ['external', 'leftoverFiles', 2, 'case-failed'],
      ['external', 'supervisorMemoryDeltaBytes', 33 * 1024 * 1024, 'threshold-exceeded'],
      ['external', 'cycles', 99, 'field-invalid'],
      ['supervisor', 'heldSlots', 1, 'case-failed'],
      ['supervisor', 'inFlightBytes', 1, 'case-failed'],
    ] as const) {
      const e = validEvidence();
      (caseRow(e, 'cleanup')[part] as Rec)[name] = value;
      expect(checkEvidence(e, context()).gaps).toEqual([
        { code, case: 'cleanup', field: `${part}.${name}` },
      ]);
    }
  });

  test('refusal and capacity controls', () => {
    const e = validEvidence();
    (caseRow(e, 'refusal').supervisor as Rec).launchRequests = 1;
    (caseRow(e, 'refusal').external as Rec).executorRefusal = 'image-mismatch';
    expect(codes(e)).toEqual(['case-failed', 'case-failed']);
    const f = validEvidence();
    (caseRow(f, 'capacity').supervisor as Rec).peakResidents = 3;
    expect(codes(f)).toEqual(['threshold-exceeded']);
    const g = validEvidence();
    (caseRow(g, 'capacity').supervisor as Rec).launchesDuringRefusal = 1;
    expect(codes(g)).toEqual(['case-failed']);
    const h = validEvidence();
    (caseRow(h, 'capacity').external as Rec).storageChargedPeakBytes = 4 * 1024 * 1024 + 1;
    expect(codes(h)).toEqual(['threshold-exceeded']);
    const i = validEvidence();
    (caseRow(i, 'capacity').supervisor as Rec).busyRefusal = 'idle-storage-capacity';
    expect(codes(i)).toEqual(['case-failed']);
  });

  test('a field of the wrong type is a gap, never a coercion', () => {
    const e = validEvidence();
    (caseRow(e, 'cleanup').external as Rec).cycles = '100';
    expect(codes(e)).toEqual(['field-invalid']);
    const f = validEvidence();
    (caseRow(f, 'cpu').supervisor as Rec).readerBlocked = 'true';
    expect(codes(f)).toEqual(['case-failed', 'diagnostics-incomplete']);
  });
});

describe('diagnostics stay separate from containment', () => {
  test('absent, unreadable or incomplete diagnostics are their own gap', () => {
    const e = validEvidence();
    delete caseRow(e, 'cpu').diagnostics;
    expect(codes(e)).toEqual(['diagnostics-missing']);
    const f = validEvidence();
    caseRow(f, 'cpu').diagnostics = { pass: true, complete: true, unsupported: [], lostEvents: 0 };
    expect(codes(f)).toEqual(['diagnostics-missing']);
    // Each field of the summary is a control of its own: one change, one gap.
    for (const patch of [
      { pass: false },
      { complete: false },
      { declassified: false },
      { overflow: 1 },
      { lostEvents: 1 },
      { refusedRecords: 1 },
      { unreadableEvents: 1 },
      { unavailableCounters: 1 },
      { workerRefused: 1 },
      { workerDropped: 1 },
      { workerImagesRefused: 1 },
      { workerElapsedUnavailable: 1 },
      { findings: ['excess-build'] },
      { failedRules: ['isolation.kills-le-launches'] },
      { unavailableRules: ['isolation.kills-le-launches'] },
      { unsupported: ['memory-limit-unchecked'] },
      { unsupported: ['worker-records-absent'] },
      { projections: { isolation: 'partial', supervisor: 'complete' } },
      { projections: { isolation: 'complete', supervisor: 'absent' } },
      { operationsTraced: 0, operationsCounted: 0, elapsedRecords: 0, workerElapsedMeasured: 0 },
      { operationsCounted: 5 },
      { operationsCounted: null },
      { elapsedRecords: 5 },
      { supervisorEvents: 0 },
      { records: 20 },
      { records: 4097 },
      { peakRetainedBytes: 0 },
      { peakRetainedBytes: 1024 * 1024 + 1 },
      { exportBytes: 0 },
      { exportBytes: 64 * 1024 + 1 },
      { memoryPeakMaxBytes: null },
      { memoryPeakMaxBytes: 0 },
      { memoryPeakMaxBytes: 1024 * 1024 * 1024 + 1 },
      { workerElapsedMeasured: 0 },
      { workerElapsedMeasured: 7 },
      { workerRecords: 15 },
    ]) {
      const g = validEvidence();
      caseRow(g, 'capacity').diagnostics = { ...completeSummary(8, 16), ...patch };
      expect([JSON.stringify(patch), codes(g)]).toEqual([
        JSON.stringify(patch),
        [expect.stringMatching(/^diagnostics-/)],
      ]);
    }
  });

  test('an interrupted trace of its case, bound to the killed job, is accepted as interrupted', () => {
    const memory = validEvidence();
    caseRow(memory, 'memory').diagnostics = interruptedSummary();
    caseRow(memory, 'memory').interruption = interruptionRecord('memory-limit', 'memory-limit');
    const m = checkEvidence(memory, context());
    expect(m.gaps).toEqual([]);
    expect(m.cases.find((c) => c.id === 'memory')?.diagnostics).toBe('interrupted');
    expect(m.cases.find((c) => c.id === 'cpu')?.diagnostics).toBe('interrupted');
    expect(m.cases.find((c) => c.id === 'refusal')?.diagnostics).toBe('none');
    for (const end of ['terminated', 'lost']) {
      const t = validEvidence();
      (caseRow(t, 'cancel-timeout').supervisor as Rec).endCause = end;
      caseRow(t, 'cancel-timeout').diagnostics = interruptedSummary(0);
      caseRow(t, 'cancel-timeout').interruption = interruptionRecord(end, 'cancel-timeout');
      const c = checkEvidence(t, context());
      expect(c.gaps).toEqual([]);
      expect(c.cases.find((x) => x.id === 'cancel-timeout')?.diagnostics).toBe('interrupted');
    }
  });

  test('every other interrupted trace is a gap', () => {
    const field = (e: unknown, id: string) =>
      checkEvidence(e, context())
        .gaps.filter((g) => g.case === id)
        .map((g) => `${g.code}:${g.field ?? ''}`);
    const record = () => interruptionRecord('memory-limit', 'memory-limit');
    // No other case has the exception, whatever its record says.
    for (const id of ['cancel-ack', 'queue', 'cleanup', 'capacity']) {
      const e = validEvidence();
      caseRow(e, id).diagnostics = interruptedSummary();
      caseRow(e, id).interruption = record();
      expect(field(e, id)).toEqual(['diagnostics-incomplete:']);
    }
    // A failed summary without its record, and a complete summary with a record.
    const a = validEvidence();
    caseRow(a, 'memory').diagnostics = interruptedSummary();
    delete caseRow(a, 'memory').interruption;
    expect(field(a, 'memory')).toEqual(['diagnostics-incomplete:']);
    const b = validEvidence();
    caseRow(b, 'memory').diagnostics = completeSummary(8, 16);
    caseRow(b, 'memory').interruption = record();
    expect(field(b, 'memory')).toEqual(['diagnostics-incomplete:interruption']);
    const n = validEvidence();
    caseRow(n, 'refusal').interruption = record();
    expect(field(n, 'refusal')).toEqual(['diagnostics-incomplete:']);
    // The summary: one change each.
    for (const patch of [
      { pass: true },
      { complete: true },
      { declassified: false },
      { findings: [] },
      { findings: ['worker-interrupted', 'worker-end-missing'] },
      { findings: ['worker-end-missing'] },
      { findings: ['worker-records-dropped'] },
      { unsupported: ['worker-records-absent'] },
      { unsupported: ['memory-peak-unavailable'] },
      { workerInterrupted: 0 },
      { workerInterrupted: 2 },
      { workerElapsedUnavailable: 0 },
      { workerElapsedUnavailable: 2 },
      { workerRecords: 0, workerElapsedMeasured: 0 },
      { workerRecords: 10 },
      { workerElapsedMeasured: 6 },
      { lostEvents: 1 },
      { workerDropped: 1 },
      { refusedRecords: 1 },
      { overflow: 1 },
      { unavailableCounters: 1 },
      { failedRules: ['isolation.kills-le-launches'] },
      { unavailableRules: ['isolation.kills-le-launches'] },
      { projections: { isolation: 'complete', supervisor: 'partial' } },
      { operationsCounted: 5 },
      { operationsCounted: null },
      { elapsedRecords: 5 },
      { memoryPeakMaxBytes: null },
      { exportBytes: 0 },
      { supervisorEvents: 0 },
    ]) {
      const e = validEvidence();
      caseRow(e, 'memory').diagnostics = { ...interruptedSummary(), ...patch };
      caseRow(e, 'memory').interruption = record();
      const got = field(e, 'memory');
      expect([JSON.stringify(patch), got.length, got[0]?.split(':')[0]]).toEqual([
        JSON.stringify(patch),
        1,
        'diagnostics-incomplete',
      ]);
    }
    // The record: one change each, and malformed records.
    for (const [patch, at] of [
      [{ findings: 2 }, 'interruption'],
      [{ findings: 0 }, 'interruption'],
      [{ moreFindings: 1 }, 'interruption'],
      [{ workerInterrupted: 2 }, 'interruption'],
      [{ jobs: 0, end: null, provenExit: null }, 'interruption.jobs'],
      [{ jobs: 2, end: null, provenExit: null }, 'interruption.jobs'],
      [{ moreJobs: 1 }, 'interruption.jobs'],
      [{ end: null }, 'interruption.end'],
      [{ end: 'lost' }, 'interruption.end'],
      [{ end: 'completed' }, 'interruption.end'],
      [{ provenExit: 'worker-lost' }, 'interruption.provenExit'],
      [{ provenExit: 'cancel-timeout' }, 'interruption.provenExit'],
      [{ provenExit: null }, 'interruption.provenExit'],
      [{ schema: 'server-limits-interruption/0' }, 'interruption'],
      [{ state: 'complete' }, 'interruption'],
      [{ extra: 1 }, 'interruption'],
      [{ jobs: '1' }, 'interruption'],
      [{ jobs: -1 }, 'interruption'],
      [{ end: 'Memory Limit' }, 'interruption'],
    ] as const) {
      const e = validEvidence();
      caseRow(e, 'memory').diagnostics = interruptedSummary();
      caseRow(e, 'memory').interruption = { ...record(), ...patch };
      expect([JSON.stringify(patch), field(e, 'memory')]).toEqual([
        JSON.stringify(patch),
        [`diagnostics-incomplete:${at}`],
      ]);
    }
    // Each key is required: a record without one is unreadable.
    for (const key of Object.keys(record())) {
      const e = validEvidence();
      const partial: Rec = { ...record() };
      delete partial[key];
      caseRow(e, 'memory').interruption = partial;
      expect([key, field(e, 'memory')]).toEqual([key, ['diagnostics-incomplete:interruption']]);
    }
    for (const bad of [[], 'interrupted', 1, { ...record(), schema: undefined }]) {
      const e = validEvidence();
      caseRow(e, 'memory').diagnostics = interruptedSummary();
      caseRow(e, 'memory').interruption = bad;
      expect(field(e, 'memory')).toEqual(['diagnostics-incomplete:interruption']);
    }
    // The job end must be the case's own end cause, and the case still needs its outside proof.
    const c = validEvidence();
    caseRow(c, 'cancel-timeout').diagnostics = interruptedSummary(0);
    caseRow(c, 'cancel-timeout').interruption = interruptionRecord('lost', 'cancel-timeout');
    expect(field(c, 'cancel-timeout')).toEqual(['diagnostics-incomplete:interruption.end']);
    const d = validEvidence();
    caseRow(d, 'memory').diagnostics = interruptedSummary();
    caseRow(d, 'memory').interruption = record();
    (caseRow(d, 'memory').external as Rec).oomKillDelta = 0;
    expect(field(d, 'memory')).toEqual([
      'cause-unproven:external.oomKillDelta',
      'diagnostics-incomplete:proof.external.oomKillDelta',
    ]);
    expect(checkEvidence(d, context()).cases.find((x) => x.id === 'memory')?.pass).toBe(false);
    const g = validEvidence();
    caseRow(g, 'cancel-timeout').diagnostics = interruptedSummary(0);
    caseRow(g, 'cancel-timeout').interruption = interruptionRecord('terminated', 'cancel-timeout');
    (caseRow(g, 'cancel-timeout').external as Rec).groupGone = false;
    expect(field(g, 'cancel-timeout')).toEqual([
      'case-failed:external.groupGone',
      'diagnostics-incomplete:proof.external.groupGone',
    ]);
    const h = validEvidence();
    caseRow(h, 'memory').diagnostics = interruptedSummary();
    caseRow(h, 'memory').interruption = record();
    (caseRow(h, 'memory').supervisor as Rec).reservationsReleased = false;
    expect(field(h, 'memory')).toEqual([
      'case-failed:supervisor.reservationsReleased',
      'diagnostics-incomplete:proof.supervisor.reservationsReleased',
    ]);
  });

  for (const id of ['cpu', 'second-session']) {
    test(`${id} cannot report success without the interrupted job of its producer`, () => {
      const row = validEvidence();
      const entry = caseRow(row, id);
      // Complete, with exactly the operations of its producer measured.
      entry.diagnostics = completeSummary(2, 4);
      delete entry.interruption;
      expect(codes(row)).toEqual(['diagnostics-incomplete']);
    });
  }

  test('CPU and second-session interruptions need the exact outside proof of their kill', () => {
    const field = (e: unknown, id: string) =>
      checkEvidence(e, context())
        .gaps.filter((g) => g.case === id)
        .map((g) => `${g.code}:${g.field ?? ''}`);
    const interrupted = (id: string, end: string, exit: string, change?: (row: Rec) => void) => {
      const e = validEvidence();
      const row = caseRow(e, id);
      // The cpu and second-session producers measure exactly two operations around the killed
      // one; the cancel-timeout producer runs only the killed one.
      row.diagnostics = interruptedSummary(id === 'cancel-timeout' ? 0 : 2);
      row.interruption = interruptionRecord(end, exit);
      change?.(row);
      return e;
    };
    const ext = (row: Rec) => row.external as Rec;
    const sup = (row: Rec) => row.supervisor as Rec;
    // Accepted, and marked interrupted.
    for (const [id, end, exit] of [
      ['cpu', 'cpu-limit', 'cpu-budget'],
      ['second-session', 'memory-limit', 'memory-limit'],
    ] as const) {
      const checked = checkEvidence(interrupted(id, end, exit), context());
      expect(checked.gaps).toEqual([]);
      expect(checked.cases.find((c) => c.id === id)?.diagnostics).toBe('interrupted');
    }
    // CPU: the job, the exit and each proof field.
    const cpu: [(row: Rec) => void, string][] = [
      [(r) => (sup(r).endCause = 'lost'), 'interruption.end'],
      [(r) => ((r.interruption as Rec).end = 'memory-limit'), 'interruption.end'],
      [(r) => ((r.interruption as Rec).provenExit = 'worker-lost'), 'interruption.provenExit'],
      [(r) => ((r.interruption as Rec).provenExit = 'elapsed-budget'), 'interruption.provenExit'],
      [(r) => (sup(r).kill = 'elapsed-budget'), 'proof.supervisor.kill'],
      [
        (r) => (ext(r).cpuUsageMicros = LIMITS_PROFILE.time.jobCpuMicros - 1),
        'proof.external.cpuUsageMicros',
      ],
      [(r) => delete ext(r).cpuUsageMicros, 'proof.external.cpuUsageMicros'],
      [
        (r) => (sup(r).cpuBudgetMicros = LIMITS_PROFILE.time.jobCpuMicros + 1),
        'proof.supervisor.cpuBudgetMicros',
      ],
      [(r) => (sup(r).readerBlocked = false), 'proof.supervisor.readerBlocked'],
      [(r) => (sup(r).nextJobCause = 'lost'), 'proof.supervisor.nextJobCause'],
    ];
    for (const [change, at] of cpu) {
      const got = field(interrupted('cpu', 'cpu-limit', 'cpu-budget', change), 'cpu');
      expect([at, got.includes(`diagnostics-incomplete:${at}`)]).toEqual([at, true]);
    }
    // Second session: only a memory limit of the first workbook, with each proof field.
    const second: [(row: Rec) => void, string][] = [
      [(r) => (sup(r).failure = 'cpu-limit'), 'proof.supervisor.failure'],
      [(r) => (sup(r).failure = 'cancel-timeout'), 'proof.supervisor.failure'],
      [(r) => (sup(r).endCause = 'lost'), 'interruption.end'],
      [(r) => ((r.interruption as Rec).end = 'cpu-limit'), 'interruption.end'],
      [(r) => ((r.interruption as Rec).provenExit = 'worker-lost'), 'interruption.provenExit'],
      [(r) => (sup(r).attribution = 'worker-lost'), 'proof.supervisor.attribution'],
      [(r) => (ext(r).oomKillDelta = 0), 'proof.external.oomKillDelta'],
      [(r) => delete ext(r).oomKillDelta, 'proof.external.oomKillDelta'],
      [(r) => (ext(r).groupGone = false), 'proof.external.groupGone'],
      [(r) => (sup(r).reservationsReleased = false), 'proof.supervisor.reservationsReleased'],
      [(r) => (sup(r).otherEditCause = 'lost'), 'proof.supervisor.otherEditCause'],
    ];
    for (const [change, at] of second) {
      const id = 'second-session';
      const got = field(interrupted(id, 'memory-limit', 'memory-limit', change), id);
      expect([at, got.includes(`diagnostics-incomplete:${at}`)]).toEqual([at, true]);
    }
    // The two cases never accept absent worker records, and need their record.
    for (const id of ['cpu', 'second-session']) {
      const e = validEvidence();
      delete caseRow(e, id).interruption;
      caseRow(e, id).diagnostics = {
        ...completeSummary(),
        unsupported: ['worker-records-absent'],
        workerRecords: 0,
        workerElapsedMeasured: 0,
        records: 40,
      };
      expect(field(e, id)).toEqual(['diagnostics-incomplete:']);
      const f = validEvidence();
      delete caseRow(f, id).interruption;
      caseRow(f, id).diagnostics = interruptedSummary();
      expect(field(f, id)).toEqual(['diagnostics-incomplete:']);
    }
    // Cancel-timeout keeps its own exit: a `closed` exit is not a timeout kill.
    const t = interrupted('cancel-timeout', 'terminated', 'closed');
    expect(field(t, 'cancel-timeout')).toEqual(['diagnostics-incomplete:interruption.provenExit']);
    const k = interrupted('cancel-timeout', 'terminated', 'cancel-timeout', (r) => {
      sup(r).kill = 'closed';
    });
    expect(field(k, 'cancel-timeout')).toContain('diagnostics-incomplete:proof.supervisor.kill');
  });

  test('a second session failed by a memory limit needs its outside proof in the case check', () => {
    const codes2 = (change: (s: Rec, x: Rec) => void) => {
      const e = validEvidence();
      const row = caseRow(e, 'second-session');
      change(row.supervisor as Rec, row.external as Rec);
      return checkEvidence(e, context())
        .gaps.filter((g) => g.case === 'second-session')
        .map((g) => `${g.code}:${g.field ?? ''}`);
    };
    expect(codes2(() => {})).toEqual([]);
    expect(codes2((_, x) => (x.oomKillDelta = 0))).toEqual([
      'cause-unproven:external.oomKillDelta',
      'diagnostics-incomplete:proof.external.oomKillDelta',
    ]);
    expect(codes2((_, x) => delete x.groupGone)).toEqual([
      'field-missing:external.groupGone',
      'diagnostics-incomplete:proof.external.groupGone',
    ]);
    expect(codes2((s) => (s.attribution = 'worker-lost'))).toEqual([
      'cause-unproven:supervisor.attribution',
      'diagnostics-incomplete:proof.supervisor.attribution',
    ]);
    expect(codes2((s) => (s.endCause = 'lost'))).toEqual([
      'cause-unproven:supervisor.endCause',
      'diagnostics-incomplete:interruption.end',
    ]);
    expect(codes2((s) => (s.reservationsReleased = false))).toEqual([
      'case-failed:supervisor.reservationsReleased',
      'diagnostics-incomplete:proof.supervisor.reservationsReleased',
    ]);
    for (const other of ['cpu-limit', 'worker-lost', 'cancel-timeout']) {
      expect(codes2((s) => (s.failure = other))).toEqual([
        'case-failed:supervisor.failure',
        'diagnostics-incomplete:proof.supervisor.failure',
      ]);
    }
  });

  test('every traced operation of a fixed case is a worker operation, with its records', () => {
    const field = (e: unknown, id: string) =>
      checkEvidence(e, context())
        .gaps.filter((g) => g.case === id)
        .map((g) => `${g.code}:${g.field ?? ''}`);
    // Complete, as the capacity producer runs: eight traced operations, eight measured, sixteen
    // worker records, no work units.
    for (const [patch, ok] of [
      [{}, true],
      [{ operationsTraced: 9, operationsCounted: 9, elapsedRecords: 9 }, false],
      [{ workerElapsedMeasured: 7, workerRecords: 14 }, false],
      [{ workerRecords: 17 }, false],
      [{ workerRecords: 15 }, false],
      [{ workerWorkUnits: 5 }, false],
      [{ workerWorkUnits: 5, workerRecords: 17 }, true],
      // The record floor counts the elapsed records too: 16 + 23 + 9 + 8 = 56.
      [{ records: 55 }, false],
      [{ records: 56 }, true],
    ] as const) {
      const e = validEvidence();
      caseRow(e, 'capacity').diagnostics = { ...completeSummary(8, 16), ...patch };
      expect([JSON.stringify(patch), field(e, 'capacity').length === 0]).toEqual([
        JSON.stringify(patch),
        ok,
      ]);
    }
    // Interrupted, as the cpu producer runs: three traced, two measured and one interrupted,
    // five worker records.
    const interrupted = (patch: Rec) => {
      const e = validEvidence();
      const row = caseRow(e, 'cpu');
      row.diagnostics = { ...interruptedSummary(2), ...patch };
      row.interruption = interruptionRecord('cpu-limit', 'cpu-budget');
      return field(e, 'cpu');
    };
    expect(interrupted({})).toEqual([]);
    expect(interrupted({ records: 40 })).toEqual([]);
    for (const patch of [
      // Three traced operations, none measured, one worker record.
      { workerElapsedMeasured: 0, workerRecords: 1 },
      { workerElapsedMeasured: 1, workerRecords: 3 },
      { workerRecords: 6 },
      { workerRecords: 4 },
      { operationsTraced: 2, operationsCounted: 2, elapsedRecords: 2 },
      // More measured operations, every other count consistent: the cpu producer runs two.
      ...[3, 5].map((m) => ({
        workerElapsedMeasured: m,
        workerRecords: 2 * m + 1,
        operationsTraced: m + 1,
        operationsCounted: m + 1,
        elapsedRecords: m + 1,
      })),
      // 5 + 23 + 9 + 3 = 40 records at least.
      { records: 39 },
    ]) {
      expect([JSON.stringify(patch), interrupted(patch)]).toEqual([
        JSON.stringify(patch),
        ['diagnostics-incomplete:summary'],
      ]);
    }
  });

  test('a case without a supervisor run has no summary', () => {
    const e = validEvidence();
    caseRow(e, 'refusal').diagnostics = completeSummary();
    expect(codes(e)).toEqual(['diagnostics-incomplete']);
  });
});

describe('task 1.3 probe reports', () => {
  test('each payload exactly once, rechecked from its rows', () => {
    expect(codes(validEvidence(), context({ probeReports: probeReads().slice(0, 2) }))).toEqual([
      'probe-report-missing',
    ]);
    const reads = probeReads();
    reads[2] = { ok: true, value: probeReport('echo') };
    expect(codes(validEvidence(), context({ probeReports: reads }))).toEqual([
      'probe-failed',
      'probe-report-missing',
    ]);
  });

  test('a stored pass verdict over failed or reordered rows fails', () => {
    const reads = probeReads();
    const report = probeReport('test');
    (report.cases as Rec[])[0].pass = false;
    reads[0] = { ok: true, value: report };
    expect(codes(validEvidence(), context({ probeReports: reads }))).toEqual(['probe-failed']);
    const swapped = probeReport('test');
    const rows = swapped.cases as Rec[];
    [rows[0], rows[1]] = [rows[1], rows[0]];
    reads[0] = { ok: true, value: swapped };
    expect(checkEvidence(validEvidence(), context({ probeReports: reads })).gaps).toEqual([
      { code: 'probe-failed', field: 'test.cases-mismatch' },
    ]);
  });

  test('a dirty reap, a nonzero exit or an unreadable report fail', () => {
    const reads = probeReads();
    reads[1] = { ok: true, value: { ...probeReport('echo'), reap: { clean: false } } };
    const dirty = checkEvidence(validEvidence(), context({ probeReports: reads })).gaps;
    expect(new Set(dirty.map((g) => g.code))).toEqual(new Set(['probe-failed']));
    expect(dirty.map((g) => g.field)).toContain('echo.reap.clean');
    expect(dirty.map((g) => g.field)).toContain('echo.reap.cgroupGone');
    reads[1] = { ok: true, value: { ...probeReport('echo'), supervisorExit: 1 } };
    expect(codes(validEvidence(), context({ probeReports: reads }))).toEqual(['probe-failed']);
    reads[1] = { ok: false, reason: 'too-large' };
    expect(codes(validEvidence(), context({ probeReports: reads }))).toEqual([
      'probe-report-unreadable',
      'probe-report-missing',
    ]);
  });

  test('each probe is pinned to the shared commit, profile, image and runtime', () => {
    const reads = probeReads();
    // Each probe runs its own payload bundle: that pin may differ.
    const own = probeReport('test');
    (own.pins as Rec).payloadBundleSha256 = 'f'.repeat(64);
    reads[0] = { ok: true, value: own };
    expect(codes(validEvidence(), context({ probeReports: reads }))).toEqual([]);
    for (const name of ['commit', 'seccompSha256', 'imageId', 'node']) {
      const r = probeReads();
      const report = probeReport('test');
      (report.pins as Rec)[name] = 'other';
      r[0] = { ok: true, value: report };
      expect(checkEvidence(validEvidence(), context({ probeReports: r })).gaps).toEqual([
        { code: 'probe-failed', field: `test.pins.${name}` },
        { code: 'pins-mismatch', field: 'test.pins' },
      ]);
    }
    const r = probeReads();
    r[2] = { ok: true, value: { ...probeReport('synthetic'), pins: undefined } };
    expect(codes(validEvidence(), context({ probeReports: r }))).toEqual([
      'probe-failed',
      'pins-mismatch',
    ]);
  });

  test('echo and synthetic end with a complete diagnostic summary', () => {
    for (const [payload, name, value] of [
      ['synthetic', 'workerWorkUnits', 99_999],
      ['echo', 'workerWorkUnits', 1],
      ['synthetic', 'declassified', false],
      ['echo', 'lostEvents', 1],
      ['synthetic', 'unsupported', ['worker-records-absent']],
      ['echo', 'unavailableRules', ['memory-limit']],
      ['synthetic', 'workerElapsedMeasured', 3],
    ] as const) {
      const reads = probeReads();
      const report = probeReport(payload);
      const rows = report.cases as Rec[];
      (rows[rows.length - 1].diagnostics as Rec)[name] = value;
      reads[payload === 'echo' ? 1 : 2] = { ok: true, value: report };
      expect(checkEvidence(validEvidence(), context({ probeReports: reads })).gaps).toEqual([
        { code: 'probe-failed', field: `${payload}.diagnostics-incomplete` },
      ]);
    }
  });
});

describe('no disclosure', () => {
  test('values of the input never reach the result', () => {
    const secret = 'synthetic-secret-7f3a';
    const e = validEvidence();
    (e.pins as Rec).commit = secret;
    (caseRow(e, 'memory').supervisor as Rec).attribution = secret;
    (e.cases as Rec[]).push({ id: secret });
    const reads = probeReads();
    reads[0] = { ok: true, value: { ...probeReport('test'), payload: secret } };
    const text = JSON.stringify(checkEvidence(e, context({ probeReports: reads })));
    expect(text.includes(secret)).toBe(false);
  });
});

describe('bounded reader', () => {
  const dir = mkdtempSync(join(tmpdir(), 'server-limits-'));
  test('regular, bounded, parsed', () => {
    const p = join(dir, 'ok.json');
    writeFileSync(p, '{"a":1}');
    expect(readBoundedJson(p, 64)).toEqual({ ok: true, value: { a: 1 } });
    expect(readBoundedJson(join(dir, 'none.json'), 64)).toEqual({ ok: false, reason: 'missing' });
    const big = join(dir, 'big.json');
    writeFileSync(big, `"${'x'.repeat(100)}"`);
    expect(readBoundedJson(big, 64)).toEqual({ ok: false, reason: 'too-large' });
    const bad = join(dir, 'bad.json');
    writeFileSync(bad, '{');
    expect(readBoundedJson(bad, 64)).toEqual({ ok: false, reason: 'malformed' });
  });
  test('a link or a directory is refused', () => {
    const target = join(dir, 'target.json');
    writeFileSync(target, '{}');
    const link = join(dir, 'link.json');
    symlinkSync(target, link);
    expect(readBoundedJson(link, 64)).toEqual({ ok: false, reason: 'not-regular' });
    const sub = join(dir, 'sub');
    mkdirSync(sub);
    expect(readBoundedJson(sub, 64)).toEqual({ ok: false, reason: 'not-regular' });
    rmSync(dir, { recursive: true, force: true });
  });
});
