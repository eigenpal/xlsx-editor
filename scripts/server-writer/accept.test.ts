// The gate checks both sides of one writer run, using fixed test records only.
import { createHash } from 'node:crypto';
import { describe, expect, test } from 'bun:test';
import { PROFILE_ID, profileSha256 } from '../server-calculation/profile';
import { acceptWriter } from './accept';
import { CASE_IDS } from './cases';
import { PINS, goodEvidence } from './test-fixtures';

const checkout = { commit: PINS.commit, dirty: false };
const encoded = (data: unknown) => Buffer.from(JSON.stringify(data));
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
    kind: 'writer',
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

describe('controlled writer study acceptance', () => {
  test('accepts the complete pair', () => {
    expect(acceptWriter(encoded(goodEvidence()), report(), checkout)).toEqual({
      accepted: true,
      gaps: [],
    });
  });

  test('binds a report to the exact evidence bytes even with the same pins', () => {
    const original = encoded(goodEvidence());
    const other = Buffer.concat([original, Buffer.from('\n')]);
    expect(acceptWriter(other, report(original), checkout)).toEqual({
      accepted: false,
      gaps: [{ code: 'evidence-mismatch' }],
    });
    expect(acceptWriter(other, report(other), checkout).accepted).toBe(true);
    // A report without the sealed digest never stands for any bytes.
    const { evidenceSha256: _sealed, ...unsealed } = report(original);
    expect(acceptWriter(original, unsealed, checkout).gaps).toEqual([
      { code: 'evidence-mismatch' },
    ]);
    for (const bad of [Buffer.from(''), Buffer.from('{'), Buffer.from([255])])
      expect(acceptWriter(bad, report(bad), checkout).gaps).toEqual([
        { code: 'evidence-malformed' },
      ]);
    expect(acceptWriter(new Uint8Array((1 << 20) + 1), report(), checkout).gaps).toEqual([
      { code: 'evidence-size' },
    ]);
  });

  test('refuses a report of another study kind', () => {
    const r = acceptWriter(encoded(goodEvidence()), { ...report(), kind: 'workbook' }, checkout);
    expect(r.accepted).toBe(false);
    expect(r.gaps).toContainEqual({ code: 'report-failed', field: 'report.kind' });
  });

  test('requires every pin, the checkout commit and a clean tree', () => {
    const valid = goodEvidence();
    for (const name of Object.keys(PINS)) {
      const pins = { ...PINS, [name]: undefined };
      expect(
        acceptWriter(encoded({ ...valid, pins }), report(encoded({ ...valid, pins })), checkout)
          .accepted
      ).toBe(false);
      expect(acceptWriter(encoded(valid), { ...report(), pins }, checkout).accepted).toBe(false);
    }
    expect(acceptWriter(encoded(valid), report(), { commit: null, dirty: false }).gaps).toEqual([
      { code: 'commit-mismatch' },
    ]);
    expect(acceptWriter(encoded(valid), report(), { ...checkout, dirty: true }).gaps).toEqual([
      { code: 'tree-dirty' },
    ]);
  });

  test('requires each launcher field and each evidence field', () => {
    const valid = goodEvidence();
    for (const field of Object.keys(report()))
      expect(
        acceptWriter(encoded(valid), { ...report(), [field]: undefined }, checkout).accepted
      ).toBe(false);
    for (const field of Object.keys(valid)) {
      const changed = encoded({ ...valid, [field]: undefined });
      expect(acceptWriter(changed, report(changed), checkout).accepted).toBe(false);
    }
    for (const id of CASE_IDS) {
      const bad = report();
      bad.cases.find((c) => c.case === id)!.pass = false;
      expect(acceptWriter(encoded(valid), bad, checkout).accepted).toBe(false);
    }
    expect(acceptWriter(encoded(valid), null, checkout).accepted).toBe(false);
  });
});
