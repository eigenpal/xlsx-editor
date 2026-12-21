// The verdicts of the workbook study evidence (server-workbook-calculation task 2.2). Test-only.
// Every record is synthetic and tiny (`test-fixtures.ts`). Each malformed or misleading row must
// give exactly its gap, and no gap may carry text from the file.
import { describe, expect, test } from 'bun:test';
import { CASE_IDS, type WorkbookCaseId, expectedCounts } from './cases';
import {
  type Gap,
  type WorkbookCaseRecord,
  checkCase,
  checkWorkbookEvidence,
  evaluateWorkbookEvidence,
  resultRows,
} from './evidence';
import type { OutsideSample } from './observations';
import { PROFILE_ID, profileSha256 } from './profile';
import { studyRecords } from './study-run';
import {
  GOOD_LIMITS,
  PINS,
  goodActivations,
  goodEvidence,
  goodRecord,
  goodSamples,
  goodTelemetry,
} from './test-fixtures';

const codes = (gaps: readonly Gap[]) => gaps.map((g) => g.code);
const tag = (gaps: readonly Gap[]) => gaps.map((g) => (g.field ? `${g.code}:${g.field}` : g.code));
type Row = [string, Partial<WorkbookCaseRecord>];

/** The record of `id` with sample `i` changed. */
const sampleEdit = (id: WorkbookCaseId, i: number, over: Partial<OutsideSample>) => ({
  samples: goodSamples(id).map((s, j) => (j === i ? { ...s, ...over } : s)),
});
const exerciseEdit = (id: WorkbookCaseId, over: object) => ({
  exercise: { ...goodRecord(id).exercise!, ...over },
});
const countsEdit = (id: WorkbookCaseId, over: Record<string, unknown>) =>
  exerciseEdit(id, { counts: { ...expectedCounts(id), ...over } });
const telemetryEdit = (id: WorkbookCaseId, over: Record<string, number>) => ({
  telemetry: { ...goodTelemetry(id), ...over },
});

describe('a passing study', () => {
  test('accepts the modelled production records of all five cases', () => {
    for (const id of CASE_IDS) expect(checkCase(goodRecord(id))).toEqual([]);
    expect(checkWorkbookEvidence(goodEvidence(), PINS)).toEqual({ accepted: true, gaps: [] });
    const header = { profile: { id: PROFILE_ID, sha256: profileSha256() }, pins: { ...PINS } };
    const out = studyRecords(
      header,
      CASE_IDS,
      CASE_IDS.map((id) => goodRecord(id))
    );
    expect(out.accepted).toBe(true);
    expect(checkWorkbookEvidence(JSON.parse(JSON.stringify(out.evidence)), PINS).accepted).toBe(
      true
    );
  });

  test('accepts either retire cause of the planned loss, and only the exact counts', () => {
    const lost = telemetryEdit('recover', { 'retired.connection-closed': 0, 'retired.lost': 1 });
    expect(checkCase(goodRecord('recover', lost))).toEqual([]);
    // Seven staging checks for two chunks and three more execution checks on recovery.
    expect(CASE_IDS.map((id) => expectedCounts(id).staging)).toEqual([7, 7, 7, 7, 7]);
    expect(CASE_IDS.map((id) => expectedCounts(id).execution)).toEqual([4, 8, 2, 9, 2]);
    for (const id of CASE_IDS)
      for (const staging of [6, 8])
        expect(tag(checkCase(goodRecord(id, countsEdit(id, { staging }))))).toEqual([
          'counts-mismatch:staging',
        ]);
    for (const execution of [3, 4, 5, 6, 7, 8, 10])
      expect(tag(checkCase(goodRecord('recover', countsEdit('recover', { execution }))))).toEqual([
        'counts-mismatch:execution',
      ]);
    // A new worker starts its CPU and peak counters again only at the planned step.
    // Its CPU still holds the CPU of its own open (60 ms).
    const fresh = sampleEdit('recover', 1, { cpuUsageMicros: 60_000, memoryPeakBytes: 46 << 20 });
    expect(checkCase(goodRecord('recover', fresh))).toEqual([]);
  });
});

describe('the CPU time of a worker group', () => {
  test('stays within the wall time times pidsMax, plus one period', () => {
    // Readings at 200 ms and 400 ms: 12.9 s of CPU after 200 ms is the most that one group can use.
    const id: WorkbookCaseId = 'read-pages';
    const edge = goodSamples(id).map((x) => ({ ...x, cpuUsageMicros: 12_900_000 }));
    expect(checkCase(goodRecord(id, { samples: edge }))).toEqual([]);
    expect(checkCase(goodRecord(id, sampleEdit(id, 1, { cpuUsageMicros: 13_020_000 })))).toEqual(
      []
    );
    // The new worker after the loss starts its count again; its own bound still holds.
    const fresh = goodSamples('recover').map((x, i) =>
      i === 0 ? x : { ...x, cpuUsageMicros: 12_900_000 }
    );
    expect(checkCase(goodRecord('recover', { samples: fresh }))).toEqual([]);
    const tooFresh = fresh.map((x, i) => (i === 1 ? { ...x, cpuUsageMicros: 12_900_001 } : x));
    expect(tag(checkCase(goodRecord('recover', { samples: tooFresh })))).toEqual([
      'cpu-exceeded:1:recover',
      'sample-inconsistent:2:before-close',
    ]);
  });

  test('a third worker cannot serve the last page of a two-worker recovery', () => {
    const bad = sampleEdit('recover', 2, { groupNumber: 3 });
    expect(tag(checkCase(goodRecord('recover', bad)))).toEqual([
      'sample-inconsistent:2:before-close',
    ]);
  });

  test('a replacement worker cannot use the time before the last reading', () => {
    const samples = goodSamples('recover').map((sample, i) =>
      i === 1 ? { ...sample, tMicros: 200_001, cpuUsageMicros: 100_064 } : sample
    );
    // The recovery open fits exactly between readings one microsecond apart.
    const activations = goodActivations('recover').map((a, i) =>
      i === 1 ? { ...a, open: { ...a.open, elapsedMs: 0.001 } } : a
    );
    expect(checkCase(goodRecord('recover', { samples, activations }))).toEqual([]);
    const late = samples.map((sample, i) =>
      i === 1 ? { ...sample, cpuUsageMicros: 100_065 } : sample
    );
    expect(tag(checkCase(goodRecord('recover', { samples: late, activations })))).toEqual([
      'cpu-exceeded:1:recover',
    ]);
  });

  test('refuses an impossible reading in every case', () => {
    for (const id of CASE_IDS) {
      const last = goodSamples(id).length - 1;
      const got = codes(
        checkCase(goodRecord(id, sampleEdit(id, last, { cpuUsageMicros: 600_000_000_000 })))
      );
      expect({ id, got }).toEqual({ id, got: ['cpu-exceeded'] });
    }
  });
});

describe('one case record', () => {
  test('gives exactly its gap for each wrong value', () => {
    const id: WorkbookCaseId = 'read-pages';
    const c = expectedCounts(id);
    const steps = goodRecord(id).exercise!.steps;
    const rows: [string, Row[1]][] = [
      ['preflight-failed', { preflight: null }],
      ['preflight-failed', { preflight: { controllers: ['cpu', 'memory'], reaped: 'clean' } }],
      [
        'preflight-failed',
        { preflight: { controllers: ['cpu', 'memory', 'pids', 'io'], reaped: 'clean' } },
      ],
      [
        'preflight-failed',
        { preflight: { controllers: ['cpu', 'cpu', 'memory'], reaped: 'clean' } },
      ],
      [
        'preflight-failed',
        { preflight: { controllers: ['cpu', 'memory', 'pids'], reaped: 'leftovers' } },
      ],
      ['case-fault:deadline', { fault: 'deadline' }],
      ['case-fault:cleanup-late', { fault: 'cleanup-late' }],
      ['case-fault:unknown', { fault: 'stale-cache' }],
      ['exercise-missing', { exercise: null }],
      ['steps-mismatch', exerciseEdit(id, { steps: steps.slice(1) })],
      ['steps-mismatch', exerciseEdit(id, { steps: [...steps].reverse() })],
      ['steps-mismatch', exerciseEdit(id, { steps: [...steps, { step: 'extra', outcome: 'ok' }] })],
      [
        'steps-mismatch',
        exerciseEdit(id, { steps: steps.map((s) => ({ ...s, outcome: 'skipped' })) }),
      ],
      ['steps-mismatch', exerciseEdit(id, { case: 'recover' })],
      [
        'outcome-failed:page-cut',
        exerciseEdit(id, {
          steps: steps.map((s) => (s.step === 'page-cut' ? { ...s, outcome: 'failed' } : s)),
        }),
      ],
      ['exercise-failed', exerciseEdit(id, { pass: false })],
      ['counts-mismatch:pages', countsEdit(id, { pages: c.pages + 1 })],
      ['counts-mismatch:cells', countsEdit(id, { cells: c.cells - 1 })],
      ['counts-mismatch:staging', countsEdit(id, { staging: c.staging + 1 })],
      ['counts-mismatch:staging', countsEdit(id, { staging: c.staging - 1 })],
      ['counts-mismatch:execution', countsEdit(id, { execution: c.execution + 1 })],
      ['counts-mismatch:evaluations', countsEdit(id, { evaluations: 1 })],
      ['counts-mismatch:readsRefused', countsEdit(id, { readsRefused: 1.5 })],
      ['counts-invalid', countsEdit(id, { extra: 0 })],
      ['events-dropped', { eventsDropped: 1 }],
      ['sample-steps', { samples: goodSamples(id).slice(1) }],
      [
        'sample-steps',
        { samples: goodSamples(id).map((s, i, all) => ({ ...s, step: all[1 - i]!.step })) },
      ],
      ['sample-invalid:1:before-close', sampleEdit(id, 1, { tMicros: 200_000 })],
      ['sample-invalid:1:before-close', sampleEdit(id, 1, { tMicros: 120_000_001 })],
      ['sample-unread:0:load', sampleEdit(id, 0, { workerGroups: null })],
      ['sample-unread:0:load', sampleEdit(id, 0, { groupNumber: null })],
      ['sample-inconsistent:0:load', sampleEdit(id, 0, { groupNumber: 0 })],
      ['sample-inconsistent:1:before-close', sampleEdit(id, 1, { groupNumber: 2 })],
      ['sample-unread:0:load', sampleEdit(id, 0, { limits: null })],
      ['sample-unread:1:before-close', sampleEdit(id, 1, { pidsCurrent: null })],
      ['sample-unread:1:before-close', sampleEdit(id, 1, { workOomKills: null })],
      ['sample-inconsistent:0:load', sampleEdit(id, 0, { workerGroups: 2 })],
      ['sample-inconsistent:0:load', sampleEdit(id, 0, { memoryCurrentBytes: 0 })],
      ['sample-inconsistent:0:load', sampleEdit(id, 0, { memoryCurrentBytes: 49 << 20 })],
      ['sample-inconsistent:1:before-close', sampleEdit(id, 1, { cpuUsageMicros: 0 })],
      ['sample-inconsistent:0:load', sampleEdit(id, 0, { pidsCurrent: 0 })],
      ['sample-inconsistent:0:load', sampleEdit(id, 0, { pidsCurrent: GOOD_LIMITS.pidsMax + 1 })],
      ['sample-inconsistent:1:before-close', sampleEdit(id, 1, { cpuUsageMicros: 1 })],
      [
        'sample-inconsistent:1:before-close',
        sampleEdit(id, 1, { memoryPeakBytes: 47 << 20, memoryCurrentBytes: 1 }),
      ],
      ['limits-mismatch:0:load', sampleEdit(id, 0, { limits: { ...GOOD_LIMITS, pidsMax: null } })],
      [
        'limits-mismatch:0:load',
        sampleEdit(id, 0, { limits: { ...GOOD_LIMITS, swapMaxBytes: 1 } }),
      ],
      [
        'memory-exceeded:1:before-close',
        sampleEdit(id, 1, { memoryPeakBytes: GOOD_LIMITS.memoryMaxBytes + 1 }),
      ],
      ['cpu-exceeded:1:before-close', sampleEdit(id, 1, { cpuUsageMicros: 25_700_001 })],
      ['cpu-exceeded:1:before-close', sampleEdit(id, 1, { cpuUsageMicros: 13_020_001 })],
      [
        'cpu-exceeded:0:load',
        { samples: goodSamples(id).map((x) => ({ ...x, cpuUsageMicros: 12_900_001 })) },
      ],
      ['oom-kill:0:load', sampleEdit(id, 0, { oomKill: 1 })],
      ['oom-kill:1:before-close', sampleEdit(id, 1, { workOomKills: 1 })],
      ['telemetry-mismatch:began.view', telemetryEdit(id, { 'began.view': 4 })],
      [
        'telemetry-mismatch:refused.revision-mismatch',
        telemetryEdit(id, { 'refused.revision-mismatch': 1 }),
      ],
      ['telemetry-mismatch:began.checkpoint', telemetryEdit(id, { 'began.checkpoint': 1 })],
      [
        'telemetry-mismatch:residency.evict-begin',
        telemetryEdit(id, { 'residency.evict-begin': 1 }),
      ],
      ['telemetry-mismatch:unknown', telemetryEdit(id, { unknown: 1 })],
      ['telemetry-mismatch:retired.loss', telemetryEdit(id, { 'retired.lost': 1 })],
      ['supervisor-unclean', { supervisorClose: null }],
      [
        'supervisor-unclean',
        { supervisorClose: { ...goodRecord(id).supervisorClose!, residents: 1 } },
      ],
      [
        'supervisor-unclean',
        { supervisorClose: { ...goodRecord(id).supervisorClose!, heldSlots: 1 } },
      ],
      ['cleanup-failed', { reap: 'leftovers' }],
      ['cleanup-failed', { workerGroupsLeft: 1 }],
      ['cleanup-failed', { workerGroupsLeft: null }],
      ['cleanup-failed', { storeRemoved: false }],
    ];
    // A reading at the case start also leaves no time for the open before it.
    expect(
      tag(checkCase(goodRecord(id, sampleEdit(id, 0, { tMicros: 0, cpuUsageMicros: 100_000 }))))
    ).toEqual(['sample-invalid:0:load', 'open-inconsistent:0:elapsedMs']);
    for (const [want, edit] of rows) {
      const got = tag(checkCase(goodRecord(id, edit)));
      expect({ want, edit: Object.keys(edit), got }).toEqual({
        want,
        edit: Object.keys(edit),
        got: [want],
      });
    }
  });

  test('refuses contradictory fields together', () => {
    const id: WorkbookCaseId = 'recover';
    // A pass with a failed step, and a launch count that the event summary does not show.
    const steps = goodRecord(id).exercise!.steps.map((s, i) =>
      i === 3 ? { ...s, outcome: 'failed' } : s
    );
    expect(tag(checkCase(goodRecord(id, exerciseEdit(id, { steps }))))).toEqual([
      'outcome-failed:worker-lost',
    ]);
    expect(tag(checkCase(goodRecord(id, { launches: 1 })))).toEqual([
      'launches-mismatch',
      'telemetry-mismatch:launches',
    ]);
    expect(tag(checkCase(goodRecord(id, telemetryEdit(id, { workersReady: 1 }))))).toEqual([
      'telemetry-mismatch:workersReady',
      'telemetry-mismatch:launches',
    ]);
    // A missing count is both an invalid set and a wrong value.
    const { pages: _, ...noPages } = expectedCounts(id);
    expect(tag(checkCase(goodRecord(id, exerciseEdit(id, { counts: noPages }))))).toEqual([
      'counts-invalid',
      'counts-mismatch:pages',
    ]);
    // A fault with a full result still fails, and a new worker outside the plan is no reset.
    expect(codes(checkCase(goodRecord(id, { fault: 'close' })))).toEqual(['case-fault']);
    expect(tag(checkCase(goodRecord(id, sampleEdit(id, 2, { cpuUsageMicros: 1 }))))).toEqual([
      'sample-inconsistent:2:before-close',
    ]);
  });
});

/** The evidence with case `i` replaced by `raw`, as parsed JSON. */
function withCase(i: number, raw: unknown) {
  const good = JSON.parse(JSON.stringify(goodEvidence()));
  good.cases[i] = raw;
  return good;
}
const plain = (id: WorkbookCaseId) => JSON.parse(JSON.stringify(goodRecord(id)));
const MARK = 'MARK-secret-text';

describe('a malformed record', () => {
  test('is refused at its fixed path and never checked further', () => {
    const rows: [string, (r: Record<string, any>) => void][] = [
      ['record', (r) => (r.note = MARK)],
      ['record', (r) => delete r.telemetry],
      ['record', (r) => (r[MARK] = 1)],
      ['samples', (r) => (r.samples = MARK)],
      ['samples', (r) => (r.samples = Array.from({ length: 33 }, () => r.samples[0]))],
      ['samples.0', (r) => (r.samples[0][MARK] = 1)],
      ['samples.0', (r) => (r.samples[0].step = 7)],
      ['samples.1', (r) => (r.samples[1].tMicros = '1')],
      ['samples.1', (r) => (r.samples[1].tMicros = -1)],
      ['samples.0', (r) => (r.samples[0].limits.extra = 1)],
      ['samples.0', (r) => (r.samples[0].limits.pidsMax = -1)],
      ['samples.0', (r) => delete r.samples[0].memoryPeakBytes],
      ['samples.0', (r) => (r.samples[0].cpuUsageMicros = 1.5)],
      ['samples.0', (r) => (r.samples[0].step = 'x'.repeat(65))],
      ['preflight', (r) => (r.preflight.controllers = 'cpu')],
      ['preflight', (r) => (r.preflight.extra = true)],
      ['exercise', (r) => (r.exercise.steps = 'open')],
      [
        'exercise',
        (r) => (r.exercise.steps = Array.from({ length: 17 }, () => r.exercise.steps[0])),
      ],
      ['exercise', (r) => (r.exercise.steps[0].outcome = 1)],
      ['exercise', (r) => (r.exercise.counts = [])],
      ['exercise', (r) => (r.exercise.counts.pages = '1')],
      ['exercise', (r) => (r.exercise.pass = 'true')],
      ['exercise', (r) => (r.exercise.secret = MARK)],
      ['fault', (r) => (r.fault = 7)],
      ['eventsDropped', (r) => (r.eventsDropped = -1)],
      ['telemetry', (r) => delete r.telemetry['began.view']],
      ['telemetry', (r) => (r.telemetry[MARK] = 0)],
      ['telemetry', (r) => (r.telemetry.unknown = -1)],
      ['supervisorClose', (r) => (r.supervisorClose.extra = 0)],
      ['supervisorClose', (r) => (r.supervisorClose.residents = '0')],
      ['launches', (r) => (r.launches = '1')],
      ['reap', (r) => (r.reap = 5)],
      ['workerGroupsLeft', (r) => (r.workerGroupsLeft = 0.5)],
      ['storeRemoved', (r) => (r.storeRemoved = 'true')],
    ];
    for (const [field, edit] of rows) {
      const r = plain('stored-values');
      edit(r);
      const gaps = evaluateWorkbookEvidence(withCase(0, r), PINS).gaps;
      expect({ field, gaps: tag(gaps) }).toEqual({ field, gaps: [`record-invalid:${field}`] });
      expect(JSON.stringify(gaps)).not.toContain('MARK');
    }
  });

  test('counts a prototype key as an invalid count set', () => {
    const r = plain('stored-values');
    const raw = JSON.stringify(withCase(0, r)).replace(
      '"evaluations":0',
      '"__proto__":0,"evaluations":0'
    );
    expect(tag(evaluateWorkbookEvidence(JSON.parse(raw), PINS).gaps)).toEqual(['counts-invalid']);
  });

  test('names only fixed codes for unplanned steps and faults', () => {
    const r = plain('recover');
    r.samples[1].step = MARK.toLowerCase();
    r.fault = MARK.toLowerCase();
    r.exercise.steps[2].step = MARK.toLowerCase();
    r.samples[1].oomKill = 1;
    const gaps = evaluateWorkbookEvidence(withCase(3, r), PINS).gaps;
    expect(tag(gaps)).toEqual([
      'case-fault:unknown',
      'steps-mismatch',
      'sample-steps',
      'oom-kill:1',
    ]);
    expect(JSON.stringify(gaps).toLowerCase()).not.toContain('mark');
  });
});

describe('the evidence file', () => {
  test('refuses other pins, a missing, repeated or reordered case and an extra field', () => {
    const good = goodEvidence();
    const got = (v: unknown, pins: unknown = PINS) => tag(evaluateWorkbookEvidence(v, pins).gaps);
    expect(got({ ...good, schema: 'server-calculation-evidence/1' })).toEqual(['schema-mismatch']);
    expect(got({ ...good, note: MARK })).toEqual(['schema-mismatch:top']);
    expect(got({ ...good, profile: { id: PROFILE_ID, sha256: '0'.repeat(64) } })).toEqual([
      'profile-mismatch',
    ]);
    expect(got(good, { ...PINS, node: 'v24.2.0' })).toEqual(['pins-mismatch']);
    expect(got({ ...good, pins: { commit: PINS.commit } }, { commit: PINS.commit })).toEqual([
      'pins-mismatch',
    ]);
    expect(got({ ...good, cases: good.cases.slice(0, 4) })).toEqual(['case-missing']);
    expect(got({ ...good, cases: [...good.cases].reverse() })).toEqual(['case-order']);
    expect(got({ ...good, cases: [good.cases[0], good.cases[0], ...good.cases.slice(2)] })).toEqual(
      ['case-unknown', 'case-order', 'case-missing']
    );
    expect(got({ ...good, cases: [...good.cases, good.cases[0]] })).toEqual([
      'schema-mismatch:cases',
    ]);
    expect(got(null)).toContain('schema-mismatch');
  });

  test('refuses saved verdicts that differ from the records, or none', () => {
    const good = goodEvidence();
    const late = goodEvidence(
      CASE_IDS.map((id) => goodRecord(id, id === 'recover' ? { storeRemoved: false } : {}))
    );
    expect(tag(checkWorkbookEvidence({ ...late, verdicts: good.verdicts }, PINS).gaps)).toEqual([
      'cleanup-failed',
      'verdict-mismatch:verdicts',
    ]);
    const { verdicts: _, ...unsaved } = good;
    expect(checkWorkbookEvidence(unsaved, PINS)).toEqual({
      accepted: false,
      gaps: [{ code: 'verdict-mismatch', field: 'verdicts' }],
    });
  });

  test('fails every result row on a gap without a case', () => {
    expect(resultRows(['stored-values', 'recover'], [{ case: 'recover' }])).toEqual([
      { case: 'stored-values', pass: true },
      { case: 'recover', pass: false },
    ]);
    expect(resultRows(['stored-values', 'recover'], [{}])).toEqual([
      { case: 'stored-values', pass: false },
      { case: 'recover', pass: false },
    ]);
    // A subset is diagnostic: its own rows show, and the missing cases refuse acceptance.
    const header = { profile: { id: PROFILE_ID, sha256: profileSha256() }, pins: { ...PINS } };
    const subset = studyRecords(header, ['stored-values'], [goodRecord('stored-values')]);
    expect(subset.accepted).toBe(false);
    expect(subset.rows).toEqual([{ case: 'stored-values', pass: true }]);
    expect(subset.evidence.verdicts.gaps.every((g) => g.code === 'case-missing')).toBe(true);
  });
});
