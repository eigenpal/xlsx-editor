// The quantity evidence check over fixed synthetic records only: no run, worker or file.
import { describe, expect, test } from 'bun:test';
import { PROFILE_ID, WORKBOOK_PROFILE, profileSha256 } from '../server-calculation/profile';
import { PINS } from '../server-calculation/test-fixtures';
import { CASE_IDS, EVIDENCE_SCHEMA, type QuantityCaseId } from './cases';
import { CASE_VARIANTS, RECORD_KEYS, checkQuantityEvidence } from './evidence';
import { EXPECTED_METRICS, EXPECTED_SEQUENCES } from './fixture';
import { QUANTITY_PLANS, type QuantityRun, type QuantityVariant, copyQuantityRun } from './metrics';

/** A passing run of a variant, as `runQuantity` returns it. */
function goodRun(variant: QuantityVariant): QuantityRun {
  const run = copyQuantityRun({
    variant,
    steps: QUANTITY_PLANS[variant].map((step) => ({ step, outcome: 'ok' })),
    metrics: {
      ...EXPECTED_METRICS[variant],
      viewOperations: 9,
      savedBytes: 3433,
      savedCurrent: 1,
      resultSequences: [...EXPECTED_SEQUENCES[variant]],
    },
  });
  if (run?.pass !== true) throw new Error('fixture');
  return JSON.parse(JSON.stringify(run)) as QuantityRun;
}

function goodRecord(id: QuantityCaseId) {
  const variant = CASE_VARIANTS[id];
  return {
    id,
    preflight: { controllers: ['cpu', 'memory', 'pids'], reaped: 'clean' },
    run: goodRun(variant),
    supervisorClose: {
      residents: 0,
      jobsCancelled: 0,
      unverifiedCleanups: 0,
      sessionsRetained: 0,
      retainedStorageBytes: 0,
      heldSlots: 0,
    },
    reap: 'clean',
    groupsLeft: 0,
    disposed: true,
    elapsedUs: 1_500_000,
    launches: EXPECTED_METRICS[variant].launches,
    fault: null as string | null,
  };
}

type Rec = ReturnType<typeof goodRecord>;

function good() {
  return {
    schema: EVIDENCE_SCHEMA,
    profile: { id: PROFILE_ID, sha256: profileSha256() },
    pins: { ...PINS },
    cases: CASE_IDS.map(goodRecord),
  };
}

/** The evidence with one record changed. */
function withRecord(id: QuantityCaseId, change: (r: Rec) => unknown) {
  const e = good();
  return { ...e, cases: e.cases.map((r) => (r.id === id ? change(r) : r)) };
}

/** The check against the pins of the run. Its gaps compare with plain records. */
const check = (evidence: unknown): { accepted: boolean; gaps: unknown[] } =>
  checkQuantityEvidence(evidence, { ...PINS });

describe('checkQuantityEvidence', () => {
  test('accepts the complete evidence of both cases', () => {
    expect(check(good())).toEqual({ accepted: true, gaps: [] });
    expect(Object.keys(good().cases[0]!)).toEqual([...RECORD_KEYS]);
  });

  test('requires the exact number of view operations and output bytes', () => {
    for (const id of CASE_IDS)
      for (const changes of [
        { viewOperations: 0 },
        { viewOperations: 8 },
        { viewOperations: 10 },
        { savedBytes: 0 },
        { savedBytes: 3434 },
        { savedBytes: 65537 },
      ])
        expect(
          check(
            withRecord(id, (record) => ({
              ...record,
              run: { ...record.run, metrics: { ...record.run.metrics, ...changes } },
            }))
          ).accepted
        ).toBe(false);
  });

  test('refuses missing and partial evidence', () => {
    const missing = [
      { code: 'case-missing', case: 'quantity-manual' },
      { code: 'case-missing', case: 'quantity-recover' },
    ];
    for (const value of [null, undefined, 7, 'text', [], {}])
      expect(check(value).accepted).toBe(false);
    expect(check({}).gaps).toContainEqual({ code: 'schema-mismatch' });
    expect(check({ ...good(), cases: [] })).toEqual({ accepted: false, gaps: missing });
    expect(check({ ...good(), cases: undefined }).gaps).toContainEqual({
      code: 'schema-mismatch',
      field: 'cases',
    });
    // One case of a complete study is never enough.
    const e = good();
    for (const [i, id] of CASE_IDS.entries())
      expect(check({ ...e, cases: e.cases.filter((_, j) => j !== i) })).toEqual({
        accepted: false,
        gaps: [{ code: 'case-missing', case: id }],
      });
    for (const key of ['schema', 'profile', 'pins', 'cases']) {
      const { [key as 'schema']: _gone, ...rest } = good();
      expect(check(rest).accepted).toBe(false);
    }
  });

  test('refuses extra fields, unknown and repeated cases, and another order', () => {
    expect(check({ ...good(), verdicts: {} }).gaps).toEqual([
      { code: 'schema-mismatch', field: 'top' },
    ]);
    const e = good();
    expect(check({ ...e, cases: [...e.cases].reverse() }).gaps).toEqual([{ code: 'case-order' }]);
    expect(check({ ...e, cases: [e.cases[0], e.cases[0]] }).gaps).toEqual([
      { code: 'case-unknown' },
      { code: 'case-missing', case: 'quantity-recover' },
    ]);
    expect(check({ ...e, cases: [...e.cases, e.cases[1]] }).gaps).toContainEqual({
      code: 'schema-mismatch',
      field: 'cases',
    });
    const other = { ...e.cases[0], id: 'quantity-other' };
    expect(check({ ...e, cases: [other, e.cases[1]] }).gaps).toEqual([
      { code: 'case-unknown' },
      { code: 'case-missing', case: 'quantity-manual' },
    ]);
    expect(check(withRecord('quantity-manual', (r) => ({ ...r, extra: 1 }))).gaps).toEqual([
      { code: 'record-invalid', case: 'quantity-manual', field: 'keys' },
    ]);
    for (const key of RECORD_KEYS.filter((k) => k !== 'id')) {
      const gaps = check(
        withRecord('quantity-recover', (r) => {
          const { [key]: _gone, ...rest } = r;
          return rest;
        })
      ).gaps;
      expect(gaps).toEqual([{ code: 'record-invalid', case: 'quantity-recover', field: 'keys' }]);
    }
  });

  test('refuses another schema, profile or pins', () => {
    expect(check({ ...good(), schema: 'server-quantity-evidence/0' }).gaps).toEqual([
      { code: 'schema-mismatch' },
    ]);
    for (const profile of [
      { id: PROFILE_ID, sha256: '0'.repeat(64) },
      { id: 'other', sha256: profileSha256() },
      { id: PROFILE_ID, sha256: profileSha256(), extra: 1 },
      null,
    ])
      expect(check({ ...good(), profile }).gaps).toEqual([{ code: 'profile-mismatch' }]);
    for (const name of Object.keys(PINS)) {
      const changed = { ...PINS, [name]: undefined };
      expect(check({ ...good(), pins: changed }).gaps).toEqual([{ code: 'pins-mismatch' }]);
      expect(checkQuantityEvidence(good(), changed).gaps).toEqual([{ code: 'pins-mismatch' }]);
    }
    const other = { ...PINS, commit: 'f'.repeat(40) };
    expect(checkQuantityEvidence(good(), other).gaps).toEqual([{ code: 'pins-mismatch' }]);
    expect(checkQuantityEvidence(good(), null).gaps).toEqual([{ code: 'pins-mismatch' }]);
    expect(check({ ...good(), pins: { ...PINS, extra: 'x' } }).gaps).toEqual([
      { code: 'pins-mismatch' },
    ]);
  });

  test('recomputes the run: a changed, unknown or failed run is refused', () => {
    const g = (change: (r: Rec) => unknown) => check(withRecord('quantity-manual', change)).gaps;
    expect(g((r) => ({ ...r, run: null }))).toEqual([
      { code: 'run-missing', case: 'quantity-manual' },
    ]);
    const array: unknown = [goodRun('normal')];
    for (const bad of ['run', 7, true, array])
      expect(g((r) => ({ ...r, run: bad }))).toEqual([
        { code: 'record-invalid', case: 'quantity-manual', field: 'run' },
      ]);
    // A saved verdict that the copy does not recompute, an extra field, an unknown code.
    const run = goodRun('normal');
    const steps = run.steps.map((s, i) => (i === 4 ? { ...s, outcome: 'count-mismatch' } : s));
    for (const bad of [
      { ...run, steps },
      { ...run, extra: 1 },
      { ...run, metrics: { ...run.metrics, extra: 1 } },
      { ...run, steps: [...run.steps.slice(0, 2), { step: 'other', outcome: 'ok' }] },
      { ...run, metrics: { ...run.metrics, resultSequences: [1, 2, 2, 3, 4, 5] } },
      { ...run, steps: run.steps.map((s) => ({ ...s, note: 'x' })) },
    ])
      expect(g((r) => ({ ...r, run: bad }))).toEqual([
        { code: 'run-invalid', case: 'quantity-manual' },
      ]);
    // A failed run, honestly recomputed, names its failed step and counts.
    const failed = copyQuantityRun({ ...run, steps: steps.slice(0, 5) });
    expect(g((r) => ({ ...r, run: failed }))).toEqual([
      { code: 'steps-mismatch', case: 'quantity-manual' },
      {
        code: 'outcome-failed',
        case: 'quantity-manual',
        field: 'calculate-initial:count-mismatch',
      },
      { code: 'run-failed', case: 'quantity-manual' },
    ]);
    const counted = copyQuantityRun({ ...run, metrics: { ...run.metrics, editEvaluations: 3 } });
    expect(g((r) => ({ ...r, run: counted }))).toEqual([
      { code: 'counts-mismatch', case: 'quantity-manual', field: 'editEvaluations' },
      { code: 'run-failed', case: 'quantity-manual' },
    ]);
    const sequences = copyQuantityRun({
      ...run,
      metrics: { ...run.metrics, resultSequences: [1, 2, 3] },
    });
    expect(g((r) => ({ ...r, run: sequences }))).toEqual([
      { code: 'counts-mismatch', case: 'quantity-manual', field: 'resultSequences' },
      { code: 'run-failed', case: 'quantity-manual' },
    ]);
    // Each case runs its own variant.
    expect(g((r) => ({ ...r, run: goodRun('recover'), launches: 2 }))).toEqual([
      { code: 'variant-mismatch', case: 'quantity-manual' },
    ]);
  });

  test('requires the planned launches from the executor and from the run', () => {
    for (const id of CASE_IDS) {
      const want = EXPECTED_METRICS[CASE_VARIANTS[id]].launches;
      for (const launches of [0, want - 1, want + 1])
        expect(check(withRecord(id, (r) => ({ ...r, launches }))).gaps).toEqual([
          { code: 'launches-mismatch', case: id },
        ]);
    }
    // The run counted another launch: its fixed counts and the executor count both disagree.
    const run = goodRun('recover');
    const other = copyQuantityRun({ ...run, metrics: { ...run.metrics, launches: 2 } });
    expect(check(withRecord('quantity-recover', (r) => ({ ...r, run: other }))).gaps).toEqual([
      { code: 'counts-mismatch', case: 'quantity-recover', field: 'launches' },
      { code: 'run-failed', case: 'quantity-recover' },
      { code: 'launches-mismatch', case: 'quantity-recover' },
    ]);
  });

  test('requires the preflight, a clean close and cleanup within the deadline', () => {
    const id = 'quantity-recover' as const;
    const g = (change: (r: Rec) => unknown) => check(withRecord(id, change)).gaps;
    for (const preflight of [
      null,
      { controllers: ['cpu', 'memory'], reaped: 'clean' },
      { controllers: ['cpu', 'memory', 'pids', 'io'], reaped: 'clean' },
      { controllers: ['cpu', 'memory', 'pids'], reaped: 'stale' },
    ])
      expect(g((r) => ({ ...r, preflight }))).toEqual([{ code: 'preflight-failed', case: id }]);
    for (const preflight of [
      { controllers: 'cpu', reaped: 'clean' },
      { controllers: ['cpu', 'memory', 'pids'], reaped: 'clean', extra: 1 },
      { controllers: [1, 2, 3], reaped: 'clean' },
    ])
      expect(g((r) => ({ ...r, preflight }))).toEqual([
        { code: 'record-invalid', case: id, field: 'preflight' },
      ]);
    const close = goodRecord(id).supervisorClose;
    for (const key of Object.keys(close))
      expect(g((r) => ({ ...r, supervisorClose: { ...close, [key]: 1 } }))).toEqual([
        { code: 'supervisor-unclean', case: id },
      ]);
    expect(g((r) => ({ ...r, supervisorClose: null }))).toEqual([
      { code: 'supervisor-unclean', case: id },
    ]);
    for (const supervisorClose of [{ ...close, extra: 0 }, { ...close, heldSlots: -1 }, 'none'])
      expect(g((r) => ({ ...r, supervisorClose }))).toEqual([
        { code: 'record-invalid', case: id, field: 'supervisorClose' },
      ]);
    for (const change of [
      { reap: 'kept' },
      { groupsLeft: 1 },
      { groupsLeft: null },
      { disposed: false },
    ])
      expect(g((r) => ({ ...r, ...change }))).toEqual([{ code: 'cleanup-failed', case: id }]);
    for (const elapsedUs of [0, WORKBOOK_PROFILE.caseDeadlineMs * 1000 + 1])
      expect(g((r) => ({ ...r, elapsedUs }))).toEqual([{ code: 'elapsed-invalid', case: id }]);
    for (const elapsedUs of [-1, 1.5, '1'])
      expect(g((r) => ({ ...r, elapsedUs }))).toEqual([
        { code: 'record-invalid', case: id, field: 'elapsedUs' },
      ]);
    expect(g((r) => ({ ...r, fault: 'deadline' }))).toEqual([
      { code: 'case-fault', case: id, field: 'deadline' },
    ]);
  });

  test('a gap never carries text from the file, and a hostile value is refused', () => {
    const marker = 'MARKER-FROM-FILE';
    const hostile = withRecord('quantity-manual', (r) => ({
      ...r,
      fault: marker,
      reap: marker,
      preflight: { controllers: [marker], reaped: marker },
    }));
    const gaps = check(hostile).gaps;
    expect(gaps).toContainEqual({ code: 'case-fault', case: 'quantity-manual', field: 'unknown' });
    expect(JSON.stringify(gaps)).not.toContain(marker);
    const throwing = Object.defineProperty({}, 'schema', {
      enumerable: true,
      get() {
        throw new Error(marker);
      },
    });
    const result = check(throwing);
    expect(result.accepted).toBe(false);
    expect(JSON.stringify(result)).not.toContain(marker);
    const proto = JSON.parse(`{"schema":"${EVIDENCE_SCHEMA}","__proto__":{"cases":[]}}`);
    expect(check(proto).accepted).toBe(false);
  });
});
