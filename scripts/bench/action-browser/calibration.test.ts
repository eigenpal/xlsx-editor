// The verdicts of the browser cache calibration on synthetic readings: each check at its exact
// boundary, each injected fault as a negative control, the arithmetic of the charge method, and the
// reader of a frozen allowance against edited files. No browser starts here; `run.ts` repeats these
// checks on real sessions.

import { describe, expect, test } from 'bun:test';
import {
  ALLOWANCE_KIND,
  ALLOWANCE_RULE,
  allowanceFor,
  calibratedKeyLength,
  CHARGE_METHOD,
  chargeCheck,
  deriveAllowance,
  faultDetected,
  fillChargeOf,
  generationsOf,
  keyBytes,
  levelCheck,
  mapBytes,
  mapCapacity,
  overall,
  ownerCharge,
  payloadBytes,
  readAllowance,
  releaseChecks,
  reopenChecks,
  sharedChecks,
  slopeOf,
  STAGES,
  type AllowanceWorkload,
  type Check,
  type Growth,
} from './calibration.ts';

const LIMIT = 20_000;
const A = ALLOWANCE_RULE.floorBytes;
const BROWSER = '1.2.3.4';
const WORKLOAD: AllowanceWorkload = {
  textLength: 32,
  entries: 4_000,
  limit: LIMIT,
  keyLength: calibratedKeyLength('face-0', 32),
};

const growth = (value: (stage: (typeof STAGES)[number]) => number): Growth =>
  Object.fromEntries(STAGES.map((s) => [s, value(s)])) as Growth;

describe('the charge method', () => {
  test('puts a payload of 64 bytes or less on the heap with a header', () => {
    expect(payloadBytes(8)).toBe(72);
    expect(payloadBytes(9)).toBe(72);
    expect(payloadBytes(32)).toBe(256);
  });

  test('rounds a key string up to 4 bytes', () => {
    expect(keyBytes(23)).toBe(36);
    expect(keyBytes(24)).toBe(36);
    expect(keyBytes(25)).toBe(40);
  });

  test('doubles a map capacity from 4', () => {
    expect(mapCapacity(0)).toBe(4);
    expect(mapCapacity(4)).toBe(4);
    expect(mapCapacity(5)).toBe(8);
    expect(mapCapacity(10_000)).toBe(16_384);
  });

  test('follows the two generations of the advance cache', () => {
    expect(generationsOf(10_000, LIMIT)).toEqual({ young: 10_000, old: 0 });
    expect(generationsOf(10_001, LIMIT)).toEqual({ young: 1, old: 10_000 });
    expect(generationsOf(28_000, LIMIT)).toEqual({ young: 8_000, old: 10_000 });
    expect(generationsOf(38_000, LIMIT)).toEqual({ young: 8_000, old: 10_000 });
  });

  test('adds the entries, the young map and the old map', () => {
    const entry = CHARGE_METHOD.entryObjectBytes + keyBytes(40) + payloadBytes(32);
    expect(ownerCharge(4_000, LIMIT, 32, 40)).toBe(4_000 * entry + mapBytes(4_000) + mapBytes(0));
    // After two generations, the old map keeps the capacity of a full generation.
    expect(ownerCharge(28_000, LIMIT, 32, 40)).toBe(
      18_000 * entry + mapBytes(8_000) + mapBytes(10_000)
    );
    expect(ownerCharge(38_000, LIMIT, 32, 40)).toBe(ownerCharge(28_000, LIMIT, 32, 40));
  });
});

describe('the noise allowance', () => {
  const quiet = [0, 100, 200].map((d) => growth(() => 1_000_000 + d));
  const derive = (enabled: readonly Growth[], bypassed: readonly Growth[] = quiet) =>
    deriveAllowance({ enabled, bypassed, workload: WORKLOAD, browserVersion: BROWSER });

  test('needs the fewest sessions of each setting, and no more than the most', () => {
    expect(derive(quiet.slice(0, 2)).status).toBe('incomplete');
    const many = Array.from({ length: ALLOWANCE_RULE.maxSessions + 1 }, () => quiet[0]!);
    expect(derive(many).status).toBe('incomplete');
  });

  test('refuses a growth that is not finite', () => {
    expect(derive([...quiet.slice(0, 2), growth(() => Number.NaN)])).toMatchObject({
      status: 'incomplete',
      reason: 'a growth is not finite',
    });
  });

  test('takes the floor for quiet sessions and a multiple of the noise for loud ones', () => {
    const floor = derive(quiet);
    expect(floor.status === 'frozen' && floor.allowance.allowanceBytes).toBe(A);
    const multiple = derive([0, 20_000, 40_000].map((d) => growth(() => d)));
    expect(multiple.status).toBe('frozen');
    if (multiple.status !== 'frozen') return;
    expect(multiple.allowance.allowanceBytes).toBe(80_000);
    expect(multiple.allowance.fillChargeBytes).toBe(fillChargeOf(WORKLOAD));
    expect(Object.isFrozen(multiple.allowance)).toBe(true);
  });

  test('is incomplete when the noise hides the expected difference', () => {
    expect(derive([0, 200_000, 400_000].map((d) => growth(() => d)))).toMatchObject({
      status: 'incomplete',
      maxNoiseBytes: 400_000,
    });
  });
});

describe('a frozen allowance file', () => {
  const frozen = () => {
    const result = deriveAllowance({
      enabled: [0, 100, 296].map((d) => growth(() => d)),
      bypassed: [0, 0, 0].map(() => growth(() => 0)),
      workload: WORKLOAD,
      browserVersion: BROWSER,
    });
    if (result.status !== 'frozen') throw new Error('the test allowance did not freeze');
    // The file as `--write-allowance` writes it, and as a reader parses it.
    return JSON.parse(JSON.stringify(result.allowance)) as Record<string, unknown>;
  };
  const read = (file: unknown, workload = WORKLOAD, browserVersion = BROWSER) =>
    readAllowance(file, { browserVersion, workload });

  test('reads back the allowance that the noise phase wrote', () => {
    const a = read(frozen());
    expect(a).toMatchObject({ kind: ALLOWANCE_KIND, allowanceBytes: A, maxNoiseBytes: 296 });
    expect(Object.isFrozen(a)).toBe(true);
  });

  // The defect of an earlier reader: only the allowance changed, from 16,384 to 65,536 bytes, and
  // a 32 KiB growth that no charge explains passed.
  test('refuses an allowance that the rule does not give for its noise', () => {
    const fill = fillChargeOf(WORKLOAD);
    const unexplained = fill + 32 * 1024;
    expect(
      chargeCheck('fill.charge', unexplained, fill, read(frozen()).allowanceBytes).outcome
    ).toBe('fail');
    expect(() => read({ ...frozen(), allowanceBytes: 4 * A })).toThrow('not what the rule gives');
    expect(() => read({ ...frozen(), allowanceBytes: A - 1 })).toThrow('not what the rule gives');
  });

  test('refuses noise that the caps of the rule do not allow', () => {
    const noise = 1_000_000;
    expect(() =>
      read({ ...frozen(), maxNoiseBytes: noise, allowanceBytes: allowanceFor(noise) })
    ).toThrow('above the caps');
  });

  test('refuses a file for another workload, browser, method or rule', () => {
    const file = frozen();
    expect(() => read(file, { ...WORKLOAD, entries: 6_000 })).toThrow('another workload');
    expect(() => read(file, { ...WORKLOAD, textLength: 64 })).toThrow('another workload');
    expect(() => read(file, { ...WORKLOAD, keyLength: 44 })).toThrow('another workload');
    expect(() => read(file, WORKLOAD, '9.9.9.9')).toThrow('another browser version');
    expect(() => read({ ...file, method: { id: CHARGE_METHOD.id, version: 99 } })).toThrow(
      'another charge method'
    );
    expect(() => read({ ...file, rule: { ...ALLOWANCE_RULE, factor: 8 } })).toThrow('another rule');
    expect(() => read({ ...file, rule: { ...ALLOWANCE_RULE, floorBytes: 65_536 } })).toThrow(
      'another rule'
    );
  });

  test('refuses a fill charge that the workload does not give', () => {
    expect(() => read({ ...frozen(), fillChargeBytes: 0 })).toThrow('fill charge');
    expect(() => read({ ...frozen(), fillChargeBytes: 1 })).toThrow('fill charge');
  });

  test('refuses session counts that are not whole or not in the rule', () => {
    for (const sessions of [
      { enabled: 3.1, bypassed: 3 },
      { enabled: 3, bypassed: 300 },
      { enabled: 2, bypassed: 3 },
      { enabled: 3, bypassed: -3 },
    ])
      expect(() => read({ ...frozen(), sessions })).toThrow('session count');
  });

  test('refuses an extra or a missing field at any depth', () => {
    expect(() => read({ ...frozen(), extra: 1 })).toThrow('unknown field');
    expect(() =>
      read({ ...frozen(), sessions: { enabled: 3, bypassed: 3, surprise: 'unknown' } })
    ).toThrow('unknown field');
    expect(() => read({ ...frozen(), workload: { ...WORKLOAD, seed: 1 } })).toThrow(
      'unknown field'
    );
    const { maxNoiseBytes: _, ...missing } = frozen();
    expect(() => read(missing)).toThrow('has no maxNoiseBytes');
    expect(() => read([])).toThrow('not an object');
    expect(() => read({ ...frozen(), kind: 'other' })).toThrow('not an allowance');
    expect(() => read({ ...frozen(), maxNoiseBytes: 296.5 })).toThrow('whole number');
  });
});

describe('the checks', () => {
  test('pass growth equal to the charge plus the allowance and fail one byte more', () => {
    expect(chargeCheck('fill.charge', 1_000_000 + A, 1_000_000, A).outcome).toBe('pass');
    expect(chargeCheck('fill.charge', 1_000_001 + A, 1_000_000, A)).toMatchObject({
      outcome: 'fail',
      reason: 'uncharged-growth',
    });
  });

  test('mark a missing sample and an overcharged method as incomplete', () => {
    expect(chargeCheck('fill.charge', Number.NaN, 1, A)).toMatchObject({
      outcome: 'incomplete',
      reason: 'missing-sample',
    });
    expect(chargeCheck('fill.charge', 100_000, 1_000_000, A)).toMatchObject({
      outcome: 'incomplete',
      reason: 'overcharged',
    });
  });

  test('find growth that does not level off', () => {
    expect(levelCheck('evict.level', A, 0, A).outcome).toBe('pass');
    expect(levelCheck('evict.level', A + 1, 0, A).reason).toBe('still-growing');
  });

  test('find a release that keeps its charge, memory or listener', () => {
    const clean = releaseChecks({
      id: 'dispose',
      pairedGrowth: 300,
      chargeBytes: 0,
      allowanceBytes: A,
      listenerChange: 0,
      probeListenerChange: 0,
    });
    expect(clean.every((c) => c.outcome === 'pass')).toBe(true);
    const kept = releaseChecks({
      id: 'dispose',
      pairedGrowth: 900_000,
      chargeBytes: 10,
      allowanceBytes: A,
      listenerChange: 0,
      probeListenerChange: 1,
    });
    expect(kept.map((c) => c.reason)).toEqual([
      'charge-after-release',
      'retained-after-release',
      'listener-retained',
    ]);
  });

  test('find reopen cycles that keep growing', () => {
    const base = { every: 10, chargeBytes: 0, allowanceBytes: A, cycles: 100, expectedSamples: 11 };
    const flat = Array.from({ length: 11 }, (_, i) => 5_000_000 + (i === 0 ? -900_000 : i * 10));
    expect(
      reopenChecks({ ...base, totals: flat, listenerChange: 0 }).map((c) => c.outcome)
    ).toEqual(['pass', 'pass', 'pass', 'pass']);
    const leak = Array.from({ length: 11 }, (_, i) => 5_000_000 + i * 70_000);
    const leaking = reopenChecks({ ...base, totals: leak, listenerChange: 90 });
    expect(leaking.filter((c) => c.outcome === 'fail').map((c) => c.id)).toEqual([
      'reopen.memory',
      'reopen.trend',
      'reopen.listeners',
    ]);
    expect(reopenChecks({ ...base, totals: leak.slice(1), listenerChange: 0 })[0]).toMatchObject({
      outcome: 'incomplete',
      reason: 'missing-sample',
    });
    expect(slopeOf([1, 3, 5])).toBe(2);
  });

  test('keep a shared entry until its last reader releases it', () => {
    const ok = sharedChecks({
      aliveAfterFirst: true,
      chargeAfterFirst: 1,
      aliveAfterLast: false,
      chargeAfterLast: 0,
    });
    expect(ok.every((c) => c.outcome === 'pass')).toBe(true);
    const early = sharedChecks({
      aliveAfterFirst: false,
      chargeAfterFirst: 0,
      aliveAfterLast: false,
      chargeAfterLast: 0,
    });
    expect(early[0]!.reason).toBe('released-too-early');
    const kept = sharedChecks({
      aliveAfterFirst: true,
      chargeAfterFirst: 1,
      aliveAfterLast: true,
      chargeAfterLast: 0,
    });
    expect(kept[1]!.reason).toBe('retained-after-release');
    expect(
      sharedChecks({
        aliveAfterFirst: null,
        chargeAfterFirst: 0,
        aliveAfterLast: null,
        chargeAfterLast: 0,
      })[0]!.outcome
    ).toBe('incomplete');
  });
});

describe('the injected faults', () => {
  const charge = 1_757_472;

  test('an uncharged buffer larger than the allowance fails the fill check', () => {
    const buffer = 2 * A + 64 * 1024;
    const checks = [chargeCheck('fill.charge', charge + buffer, charge, A)];
    expect(faultDetected('uncharged-buffer', checks)).toBe(true);
    // The control: the same session without the buffer detects nothing.
    expect(faultDetected('uncharged-buffer', [chargeCheck('fill.charge', charge, charge, A)])).toBe(
      false
    );
  });

  test('a pinned listener must fail the memory and the listener checks', () => {
    const pinned = releaseChecks({
      id: 'dispose',
      pairedGrowth: 875_764,
      chargeBytes: 0,
      allowanceBytes: A,
      listenerChange: 1,
      probeListenerChange: 1,
    });
    expect(faultDetected('pinned-listener', pinned)).toBe(true);
    // Memory alone, with the listener count unchanged, is not this fault.
    const memoryOnly = releaseChecks({
      id: 'dispose',
      pairedGrowth: 875_764,
      chargeBytes: 0,
      allowanceBytes: A,
      listenerChange: 0,
      probeListenerChange: 0,
    });
    expect(faultDetected('pinned-listener', memoryOnly)).toBe(false);
  });

  test('a listener pinned in each reopen cycle fails the reopen checks', () => {
    const totals = Array.from({ length: 11 }, (_, i) => 5_000_000 + i * 70_000);
    const checks = reopenChecks({
      totals,
      every: 10,
      chargeBytes: 0,
      allowanceBytes: A,
      listenerChange: 100,
      cycles: 100,
      expectedSamples: 11,
    });
    expect(faultDetected('reopen-listener', checks)).toBe(true);
  });

  test('the overall outcome fails on any failure and stays incomplete on any gap', () => {
    const pass: Check = { id: 'a', outcome: 'pass', reason: 'x', actual: 0, limit: 0 };
    expect(overall([])).toBe('incomplete');
    expect(overall([pass])).toBe('calibrated');
    expect(overall([pass, { ...pass, outcome: 'incomplete' }])).toBe('incomplete');
    expect(
      overall([
        { ...pass, outcome: 'incomplete' },
        { ...pass, outcome: 'fail' },
      ])
    ).toBe('failed');
  });
});
