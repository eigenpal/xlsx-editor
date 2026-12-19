/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The small admission parts, each with a negative control: rate, rotation, memory, pins,
// quarantine and the isolation check.
import { describe, expect, test } from 'bun:test';
import { isolationFault } from '../isolation-gate';
import { ADMISSION_PROFILE } from '../limits';
import { WorkerMemory } from '../memory-budget';
import { PinLedger } from '../pin-ledger';
import { WeightedRotation } from '../rotation';
import { TokenBucket } from '../token-bucket';
import { WorkbookLedger } from '../workbook-ledger';
import { MIB, PROVEN } from './admission-fixtures';

describe('TokenBucket', () => {
  test('allows the burst, then one token for each full interval', () => {
    const bucket = new TokenBucket(2, 100, 0);
    expect([bucket.take(0), bucket.take(0), bucket.take(0)]).toEqual([true, true, false]);
    expect(bucket.take(99)).toBe(false);
    expect(bucket.take(100)).toBe(true);
    expect(bucket.take(150)).toBe(false);
    // The remainder of the interval carries over, so the next token comes at 200, not 250.
    expect(bucket.take(200)).toBe(true);
  });

  test('a clock that goes back earns nothing', () => {
    const bucket = new TokenBucket(1, 100, 1_000);
    expect(bucket.take(1_000)).toBe(true);
    expect(bucket.take(500)).toBe(false);
    expect(bucket.full(1_100)).toBe(true);
  });
});

describe('WeightedRotation', () => {
  test('picks tenants in proportion to weight and interleaves them', () => {
    const rotation = new WeightedRotation();
    const entries = [
      { tenant: 1, weight: 2 },
      { tenant: 2, weight: 1 },
    ];
    const picks = Array.from({ length: 6 }, () => rotation.pick(entries));
    expect(picks).toEqual([1, 2, 1, 1, 2, 1]);
  });

  test('equal weights alternate, and nothing is picked from an empty set', () => {
    const rotation = new WeightedRotation();
    const entries = [
      { tenant: 5, weight: 1 },
      { tenant: 9, weight: 1 },
    ];
    expect([rotation.pick(entries), rotation.pick(entries), rotation.pick(entries)]).toEqual([
      5, 9, 5,
    ]);
    expect(rotation.pick([])).toBeUndefined();
    rotation.forget(5);
    rotation.forget(9);
    expect(rotation.size).toBe(0);
  });
});

describe('WorkerMemory', () => {
  const limits = ADMISSION_PROFILE;
  // Soft 768 MiB, calibration 32 MiB, edit reserve 16 MiB.
  const calcRoom = 768 * MIB - 32 * MIB - 16 * MIB;

  test('a calculation leaves the edit reserve, and an edit can use it', () => {
    const memory = new WorkerMemory(limits, undefined);
    expect(memory.reserveJob(1, calcRoom, 'calculation', false, 0)).toEqual({ ok: true });
    expect(memory.fits(1, 'calculation', false, 0)).toEqual({
      ok: false,
      reason: 'memory-soft-limit',
    });
    expect(memory.reserveJob(2, 16 * MIB, 'edit', false, 0)).toEqual({ ok: true });
    expect(memory.fits(1, 'edit', false, 0)).toMatchObject({ reason: 'memory-soft-limit' });
    expect(memory.releaseJob(1)).toBe(calcRoom);
    expect(memory.reservedBytes).toBe(16 * MIB);
  });

  test('the larger of reserved, measured and heap usage counts', () => {
    const memory = new WorkerMemory(limits, undefined);
    memory.observe({ measuredBytes: 700 * MIB, heapBytes: 10 * MIB }, 0);
    expect(memory.fits(20 * MIB, 'calculation', false, 0)).toEqual({ ok: true });
    expect(memory.fits(20 * MIB + 1, 'calculation', false, 0)).toMatchObject({ ok: false });
    expect(memory.fits(36 * MIB, 'edit', false, 0)).toEqual({ ok: true });
    // A heap sample can raise the estimate. It never lowers it below the reservations.
    memory.observe({ measuredBytes: 10 * MIB, heapBytes: 730 * MIB }, 1);
    expect(memory.fits(10 * MIB, 'edit', false, 1)).toMatchObject({ reason: 'memory-soft-limit' });
  });

  test('reservations of work that has not allocated yet add to the sample', () => {
    const memory = new WorkerMemory(limits, undefined);
    memory.observe({ measuredBytes: 600 * MIB, heapBytes: 0 }, 0);
    expect(memory.reserveJob(1, 120 * MIB, 'calculation', false, 0)).toEqual({ ok: true });
    // 600 sampled + 120 reserved + 120 requested + 32 calibration > 768.
    expect(memory.fits(120 * MIB, 'edit', false, 0)).toMatchObject({ reason: 'memory-soft-limit' });
    expect(memory.fits(16 * MIB, 'edit', false, 0)).toEqual({ ok: true });
  });

  test('the soft limit scales down to the proven hard limit', () => {
    const memory = new WorkerMemory(limits, 64 * MIB);
    expect(memory.softLimitBytes).toBe(48 * MIB);
    expect(memory.fits(1, 'edit', false, 0)).toEqual({ ok: true });
    expect(memory.fits(128 * MIB, 'edit', false, 0)).toMatchObject({ reason: 'memory-soft-limit' });
    // A proven limit above the profile never raises the configured soft limit.
    expect(new WorkerMemory(limits, 4096 * MIB).softLimitBytes).toBe(768 * MIB);
  });

  test('resident sessions on one worker are bounded', () => {
    const memory = new WorkerMemory(limits, undefined);
    expect(memory.setResident(1, 1, false, 0)).toEqual({ ok: true });
    expect(memory.setResident(2, 1, false, 0)).toEqual({ ok: true });
    expect(memory.setResident(3, 1, false, 0)).toEqual({ ok: false, reason: 'session-lanes' });
    expect(memory.setResident(1, 0, false, 0)).toEqual({ ok: true });
    expect(memory.setResident(3, 1, false, 0)).toEqual({ ok: true });
  });

  test('untrusted work needs a fresh sample', () => {
    const memory = new WorkerMemory(limits, undefined);
    expect(memory.fits(1, 'calculation', true, 0)).toEqual({
      ok: false,
      reason: 'memory-unmeasured',
    });
    memory.observe({ measuredBytes: 1, heapBytes: 1 }, 0);
    expect(memory.fits(1, 'calculation', true, 5_000).ok).toBe(true);
    expect(memory.fits(1, 'calculation', true, 5_001)).toMatchObject({
      reason: 'memory-unmeasured',
    });
  });

  test('checked arithmetic refuses an overflowing request, and malformed samples are ignored', () => {
    const memory = new WorkerMemory(limits, undefined);
    expect(memory.fits(Number.MAX_SAFE_INTEGER, 'edit', false, 0)).toEqual({
      ok: false,
      reason: 'arithmetic',
    });
    expect(memory.observe({ measuredBytes: -1, heapBytes: 0 }, 0)).toBe(false);
    expect(memory.view(0).measuredBytes).toBeUndefined();
  });

  test('a resident reservation grows only when it fits and always shrinks', () => {
    const memory = new WorkerMemory(limits, undefined);
    expect(memory.setResident(1, 600 * MIB, false, 0)).toEqual({ ok: true });
    expect(memory.setResident(1, 800 * MIB, false, 0)).toMatchObject({ ok: false });
    expect(memory.setResident(1, 100 * MIB, false, 0)).toEqual({ ok: true });
    expect(memory.reservedBytes).toBe(100 * MIB);
    expect(memory.releaseAll()).toBe(100 * MIB);
  });
});

describe('PinLedger', () => {
  const key = (generation: number) => ({ session: 1, revision: 1, generation });

  test('holders of one layer share it, and the slowest reader layer goes first', () => {
    let next = 1;
    const pins = new PinLedger(2, 8, () => next++);
    const a = pins.pin(key(1), 'reader', 0);
    const shared = pins.pin(key(1), 'reader', 1);
    const b = pins.pin(key(2), 'reader', 2);
    expect(shared).toMatchObject({ ok: true, shared: true });
    expect(pins.layers).toBe(2);
    expect(pins.holds).toBe(3);
    if (!a.ok || !b.ok || !shared.ok) throw new Error('pins');
    pins.touch(a.pin, 10);
    const third = pins.pin(key(3), 'publication', 11);
    expect(third).toMatchObject({ ok: true, shared: false, dropped: [b.pin] });
    expect(pins.layers).toBe(2);
    expect(pins.unpin(b.pin)).toBe(false);
  });

  test('holds are bounded across layers, also on one shared layer', () => {
    let next = 1;
    const pins = new PinLedger(2, 3, () => next++);
    for (let i = 0; i < 3; i += 1) expect(pins.pin(key(1), 'reader', i).ok).toBe(true);
    expect(pins.pin(key(1), 'reader', 4)).toEqual({ ok: false, reason: 'pins' });
    expect(pins.holds).toBe(3);
  });

  test('a layer held for publication or a save is never dropped', () => {
    let next = 1;
    const pins = new PinLedger(2, 8, () => next++);
    pins.pin(key(1), 'publication', 0);
    pins.pin(key(2), 'save', 0);
    expect(pins.pin(key(3), 'reader', 1)).toEqual({ ok: false, reason: 'pins' });
    expect(pins.releaseAll()).toBe(2);
    expect(pins.layers).toBe(0);
  });
});

describe('WorkbookLedger', () => {
  const small = { ...ADMISSION_PROFILE, inputEntries: 2, sessionsPerWorkbook: 1, requestLinks: 2 };

  test('a full input table drops the lowest idle revision and raises a floor only for charges', () => {
    const ledger = new WorkbookLedger(1, 1, small, 0);
    const first = ledger.input('calculation', 1, true);
    if (typeof first !== 'object') throw new Error('input');
    first.cpuMicros = 10;
    ledger.input('calculation', 2, true);
    // Revision 2 carries nothing, so it goes first and raises no floor.
    expect(ledger.checkInput('calculation', 3)).toBe(true);
    const third = ledger.input('calculation', 3, true);
    if (typeof third !== 'object') throw new Error('input');
    expect(ledger.input('calculation', 2, false)).toBeUndefined();
    expect(typeof ledger.input('calculation', 1, false)).toBe('object');
    // Now both entries carry a charge, so the lowest revision goes and raises the floor.
    third.failures = 1;
    expect(ledger.checkInput('calculation', 1)).toBe(true);
    expect(typeof ledger.input('calculation', 4, true)).toBe('object');
    expect(ledger.input('calculation', 1, false)).toBe('request-expired');
    expect(ledger.checkInput('calculation', 1)).toBe('request-expired');
  });

  test('live entries are never dropped; a full table of live entries refuses', () => {
    const ledger = new WorkbookLedger(1, 1, small, 0);
    for (const revision of [1, 2]) {
      const entry = ledger.input('edit', revision, true);
      if (typeof entry !== 'object') throw new Error('input');
      entry.live = 1;
    }
    expect(ledger.input('edit', 3, true)).toBe('ledger-full');
  });

  test('request links drop the lowest ended identifier and refuse it afterwards', () => {
    const ledger = new WorkbookLedger(1, 1, small, 0);
    const record = ledger.session(5, true, 0);
    if (typeof record !== 'object') throw new Error('session');
    const link = (live: boolean) => ({
      queue: 'edit' as const,
      revision: 1,
      bodyBytes: 1,
      scope: 1,
      job: 1,
      live,
      cause: undefined,
    });
    expect(ledger.addLink(record, 10, link(false))).toBe(true);
    expect(ledger.addLink(record, 11, link(true))).toBe(true);
    expect(ledger.addLink(record, 12, link(true))).toBe(true);
    expect(ledger.link(record, 10)).toBe('request-expired');
    expect(ledger.link(record, 9)).toBe('request-expired');
    expect(ledger.addLink(record, 13, link(true))).toBe(false);
  });

  test('an older session generation is refused after a newer one replaced it', () => {
    const ledger = new WorkbookLedger(1, 1, small, 0);
    const old = ledger.session(5, true, 0);
    if (typeof old !== 'object') throw new Error('session');
    ledger.addLink(old, 1, {
      queue: 'edit',
      revision: 1,
      bodyBytes: 1,
      scope: 1,
      job: 1,
      live: false,
      cause: 'completed',
    });
    expect(typeof ledger.session(6, true, 0)).toBe('object');
    expect(ledger.evictedSessions).toEqual([5]);
    expect(ledger.session(5, true, 0)).toBe('request-expired');
  });

  test('a ledger with charges never goes; one with identities goes after the retention time', () => {
    const ledger = new WorkbookLedger(1, 1, ADMISSION_PROFILE, 0);
    expect(ledger.evictable(0)).toBe(true);
    const record = ledger.session(1, true, 0);
    if (typeof record !== 'object') throw new Error('session');
    ledger.addLink(record, 1, {
      queue: 'edit',
      revision: 1,
      bodyBytes: 1,
      scope: 1,
      job: 1,
      live: false,
      cause: 'completed',
    });
    expect(ledger.evictable(599_999)).toBe(false);
    expect(ledger.evictable(600_000)).toBe(true);
    const entry = ledger.input('calculation', 1, true);
    if (typeof entry !== 'object') throw new Error('input');
    entry.failures = 1;
    expect(ledger.evictable(10_000_000)).toBe(false);
    entry.failures = 0;
    ledger.live = 1;
    expect(ledger.evictable(10_000_000)).toBe(false);
  });

  test('checks change nothing', () => {
    const ledger = new WorkbookLedger(1, 1, small, 0);
    for (const revision of [1, 2]) {
      const entry = ledger.input('edit', revision, true);
      if (typeof entry === 'object') entry.cpuMicros = 1;
    }
    expect(ledger.checkInput('edit', 3)).toBe(true);
    expect(ledger.checkInput('edit', 1)).toBe(true);
    expect(ledger.sizes.inputs).toBe(2);
    expect(typeof ledger.input('edit', 1, false)).toBe('object');
  });
});

describe('isolationFault', () => {
  test('accepts the proven validation profile', () => {
    expect(isolationFault(PROVEN, ADMISSION_PROFILE)).toBeUndefined();
  });

  test('names the first fault of each weakened profile', () => {
    const cases = [
      [{ kind: 'absent' } as const, 'absent'],
      [{ ...PROVEN, memoryMaxBytes: 2048 * MIB }, 'memory'],
      [{ ...PROVEN, memoryMaxBytes: 0 }, 'memory'],
      [{ ...PROVEN, swapMaxBytes: 1 }, 'swap'],
      [{ ...PROVEN, cpuQuotaMicros: 200_000 }, 'cpu'],
      [{ ...PROVEN, pidsMax: 65 }, 'pids'],
      [{ ...PROVEN, separateGroups: false }, 'groups'],
      [{ ...PROVEN, networkDenied: false }, 'network'],
      [{ ...PROVEN, childCreationDenied: false }, 'children'],
    ] as const;
    for (const [evidence, fault] of cases) {
      expect(isolationFault(evidence, ADMISSION_PROFILE)).toBe(fault);
    }
  });
});
