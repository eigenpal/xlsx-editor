// The gate checks both sides of one run, using fixed test records only.
import { createHash } from 'node:crypto';
import { describe, expect, test } from 'bun:test';
import { acceptWorkbook } from './accept';
import { parseArgs } from './run';
import { CASE_IDS } from './cases';
import { goodEvidence, PINS } from './test-fixtures';
import { PROFILE_ID, profileSha256 } from './profile';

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
    kind: 'workbook',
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
describe('controlled workbook study acceptance', () => {
  test('requires both input files for acceptance and none for pure tests', () => {
    const args = ['--mode', 'accept', '--evidence', 'e', '--report', 'r'];
    expect(parseArgs(args)).toEqual({ mode: 'accept', evidence: 'e', report: 'r' });
    expect(parseArgs([])).toEqual({ mode: 'pure' });
    expect(parseArgs(['--mode', 'pure'])).toEqual({ mode: 'pure' });
    for (const v of [
      args.slice(0, 4),
      [...args, '--mode', 'accept'],
      [...args.slice(0, 5), 'e'],
      [...args.slice(0, 4), '--evidence', 'f'],
      ['--mode', 'bad'],
      ['--mode', 'pure', '--report', 'r'],
      [...args.slice(0, 5), '--mode'],
    ])
      expect(parseArgs(v)).toBeNull();
  });
  test('binds a report to the exact observation bytes even with the same pins', () => {
    const original = encoded(goodEvidence());
    const other = Buffer.concat([original, Buffer.from('\n')]);
    expect(acceptWorkbook(other, report(original), checkout)).toEqual({
      accepted: false,
      gaps: [{ code: 'evidence-mismatch' }],
    });
    expect(acceptWorkbook(other, report(other), checkout).accepted).toBe(true);
    for (const bad of [Buffer.from(''), Buffer.from('{'), Buffer.from([255])])
      expect(acceptWorkbook(bad, report(bad), checkout).gaps).toEqual([
        { code: 'evidence-malformed' },
      ]);
  });
  test('the complete pair agrees on every pin and every expected case', () => {
    const valid = goodEvidence();
    expect(acceptWorkbook(encoded(valid), report(), checkout)).toEqual({
      accepted: true,
      gaps: [],
    });
    for (const name of Object.keys(PINS)) {
      const pins = { ...PINS, [name]: undefined };
      expect(
        acceptWorkbook(encoded({ ...valid, pins }), report(encoded({ ...valid, pins })), checkout)
          .accepted
      ).toBe(false);
      expect(acceptWorkbook(encoded(valid), { ...report(), pins }, checkout).accepted).toBe(false);
    }
    for (const revision of [
      { commit: null, dirty: false },
      { ...checkout, dirty: true },
      { ...checkout, commit: 'd'.repeat(40) },
    ])
      expect(acceptWorkbook(encoded(valid), report(), revision).accepted).toBe(false);
  });
  test('each launcher field and observation is required, even when both verdicts say pass', () => {
    const valid = goodEvidence();
    for (const field of Object.keys(report()))
      expect(
        acceptWorkbook(encoded(valid), { ...report(), [field]: undefined }, checkout).accepted
      ).toBe(false);
    for (const field of Object.keys(valid))
      expect(
        acceptWorkbook(
          encoded({ ...valid, [field]: undefined }),
          report(encoded({ ...valid, [field]: undefined })),
          checkout
        ).accepted
      ).toBe(false);
    for (const id of CASE_IDS) {
      const rows = valid.cases.map((c) => (c.case === id ? { ...c, samples: [] } : c));
      expect(
        acceptWorkbook(
          encoded({ ...valid, cases: rows }),
          report(encoded({ ...valid, cases: rows })),
          checkout
        ).accepted
      ).toBe(false);
      const bad = report();
      bad.cases.find((c) => c.case === id)!.pass = false;
      expect(acceptWorkbook(encoded(valid), bad, checkout).accepted).toBe(false);
    }
    expect(acceptWorkbook(encoded(valid), null, checkout).accepted).toBe(false);
    expect(acceptWorkbook(encoded(null), report(encoded(null)), checkout).accepted).toBe(false);
  });
});
