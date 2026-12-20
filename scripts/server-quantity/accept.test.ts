// The gate checks both sides of one quantity run, using fixed synthetic records only.
import { createHash } from 'node:crypto';
import { describe, expect, test } from 'bun:test';
import { PROFILE_ID, profileSha256 } from '../server-calculation/profile';
import { PINS } from '../server-calculation/test-fixtures';
import { acceptQuantity } from './accept';
import { CASE_IDS, EVIDENCE_SCHEMA } from './cases';
import { CASE_VARIANTS } from './evidence';
import { EXPECTED_METRICS, EXPECTED_SEQUENCES } from './fixture';
import { QUANTITY_PLANS, copyQuantityRun } from './metrics';

const checkout = { commit: PINS.commit, dirty: false };
const encoded = (data: unknown) => Buffer.from(JSON.stringify(data));

/** The evidence of a passing study: both cases, each with a passing run of its variant. */
function goodEvidence() {
  return {
    schema: EVIDENCE_SCHEMA,
    profile: { id: PROFILE_ID, sha256: profileSha256() },
    pins: { ...PINS },
    cases: CASE_IDS.map((id) => {
      const variant = CASE_VARIANTS[id];
      const want = EXPECTED_METRICS[variant];
      return {
        id,
        preflight: { controllers: ['cpu', 'memory', 'pids'], reaped: 'clean' },
        run: copyQuantityRun({
          variant,
          steps: QUANTITY_PLANS[variant].map((step) => ({ step, outcome: 'ok' })),
          metrics: {
            ...want,
            viewOperations: 9,
            savedBytes: 3433,
            savedCurrent: 1,
            resultSequences: [...EXPECTED_SEQUENCES[variant]],
          },
        }),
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
        elapsedUs: 2_000_000,
        launches: want.launches,
        fault: null,
      };
    }),
  };
}

function report(bytes = encoded(goodEvidence())) {
  const n = CASE_IDS.length;
  const clean = {
    removedContainers: 0,
    cgroupGone: true,
    unitsLeft: false,
    containersLeft: false,
    imageLeft: false,
    transientLeft: 0,
    clean: true,
  };
  return {
    namespace: 'fresh',
    kind: 'quantity',
    guards: {
      load: true,
      cpuPressure: true,
      memory: true,
      node24: true,
      delegated: true,
      socket: true,
      idle: true,
    },
    profile: { id: PROFILE_ID, sha256: profileSha256() },
    pins: { ...PINS },
    envelope: { parent: 'verified', work: 'verified' },
    supervisorExit: 0,
    results: 'read',
    evidence: 'read',
    evidenceSha256: createHash('sha256').update(bytes).digest('hex'),
    storeRemoved: true,
    unexpectedOutputs: 0,
    cases: CASE_IDS.map((id) => ({ case: id, pass: true })),
    check: { ok: true, reason: null, passed: n, total: n, expected: n },
    passed: n,
    total: n,
    reap: { ...clean, siblings: { u: { ...clean } } },
  };
}

describe('controlled quantity study acceptance', () => {
  test('accepts the complete pair', () => {
    expect(acceptQuantity(encoded(goodEvidence()), report(), checkout)).toEqual({
      accepted: true,
      gaps: [],
    });
  });

  test('binds a report to the exact evidence bytes even with the same pins', () => {
    const original = encoded(goodEvidence());
    const other = Buffer.concat([original, Buffer.from('\n')]);
    expect(acceptQuantity(other, report(original), checkout)).toEqual({
      accepted: false,
      gaps: [{ code: 'evidence-mismatch' }],
    });
    expect(acceptQuantity(other, report(other), checkout).accepted).toBe(true);
    // A report without the sealed digest never stands for any bytes.
    const { evidenceSha256: _sealed, ...unsealed } = report(original);
    expect(acceptQuantity(original, unsealed, checkout).gaps).toEqual([
      { code: 'evidence-mismatch' },
    ]);
    for (const bad of [Buffer.from(''), Buffer.from('{'), Buffer.from([255])])
      expect(acceptQuantity(bad, report(bad), checkout).gaps).toEqual([
        { code: 'evidence-malformed' },
      ]);
    expect(acceptQuantity(new Uint8Array((1 << 20) + 1), report(), checkout).gaps).toEqual([
      { code: 'evidence-size' },
    ]);
    expect(acceptQuantity('bytes' as never, report(), checkout).gaps).toEqual([
      { code: 'evidence-size' },
    ]);
  });

  test('refuses a report of another study kind', () => {
    for (const kind of ['writer', 'workbook', undefined]) {
      const r = acceptQuantity(encoded(goodEvidence()), { ...report(), kind }, checkout);
      expect(r.accepted).toBe(false);
      expect(r.gaps).toContainEqual({ code: 'report-failed', field: 'report.kind' });
    }
  });

  test('refuses missing, partial and mismatched evidence that the report sealed', () => {
    const valid = goodEvidence();
    const partial = encoded({ ...valid, cases: valid.cases.slice(0, 1) });
    expect(acceptQuantity(partial, report(partial), checkout)).toEqual({
      accepted: false,
      gaps: [{ code: 'case-missing', case: 'quantity-recover' }],
    });
    const empty = encoded({});
    expect(acceptQuantity(empty, report(empty), checkout).accepted).toBe(false);
    const failed = encoded({
      ...valid,
      cases: valid.cases.map((c, i) => (i === 1 ? { ...c, launches: 2 } : c)),
    });
    expect(acceptQuantity(failed, report(failed), checkout).gaps).toEqual([
      { code: 'launches-mismatch', case: 'quantity-recover' },
    ]);
    // The evidence pins and the report pins must be the pins of the same run.
    const pins = { ...PINS, imageId: `sha256:${'e'.repeat(64)}` };
    const moved = encoded({ ...valid, pins });
    const r = acceptQuantity(moved, report(moved), checkout);
    expect(r.accepted).toBe(false);
    expect(r.gaps).toContainEqual({ code: 'pins-mismatch' });
    expect(r.gaps).toContainEqual({ code: 'pins-mismatch', field: 'report.pins' });
  });

  test('requires every pin, the checkout commit and a clean tree', () => {
    const valid = goodEvidence();
    for (const name of Object.keys(PINS)) {
      const pins = { ...PINS, [name]: undefined };
      expect(
        acceptQuantity(encoded({ ...valid, pins }), report(encoded({ ...valid, pins })), checkout)
          .accepted
      ).toBe(false);
      expect(acceptQuantity(encoded(valid), { ...report(), pins }, checkout).accepted).toBe(false);
    }
    expect(acceptQuantity(encoded(valid), report(), { commit: null, dirty: false }).gaps).toEqual([
      { code: 'commit-mismatch' },
    ]);
    expect(acceptQuantity(encoded(valid), report(), { ...checkout, dirty: true }).gaps).toEqual([
      { code: 'tree-dirty' },
    ]);
  });

  test('requires each launcher field and each evidence field', () => {
    const valid = goodEvidence();
    for (const field of Object.keys(report()))
      expect(
        acceptQuantity(encoded(valid), { ...report(), [field]: undefined }, checkout).accepted
      ).toBe(false);
    for (const field of Object.keys(valid)) {
      const changed = encoded({ ...valid, [field]: undefined });
      expect(acceptQuantity(changed, report(changed), checkout).accepted).toBe(false);
    }
    for (const id of CASE_IDS) {
      const bad = report();
      bad.cases.find((c) => c.case === id)!.pass = false;
      expect(acceptQuantity(encoded(valid), bad, checkout).accepted).toBe(false);
    }
    // A subset run is never a complete report of this kind.
    const subset = { ...report(), cases: report().cases.slice(0, 1) };
    expect(acceptQuantity(encoded(valid), subset, checkout).gaps).toContainEqual({
      code: 'report-failed',
      field: 'report.cases',
    });
    expect(acceptQuantity(encoded(valid), null, checkout).accepted).toBe(false);
  });
});
