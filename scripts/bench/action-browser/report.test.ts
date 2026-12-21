// The report validator of the browser cache calibration. A report is untrusted data, so each
// unknown field, free text, number that is not finite or unbounded list is refused, and a run
// outside the caps is refused before any list is built from its numbers. A calibrated report must
// be complete, and each of its checks must be what its own records give: the fixture derives its
// checks with the runner's functions, and each test changes one value and requires a refusal.

import { describe, expect, test } from 'bun:test';
import { ALLOWANCE_RULE, CAPS, FAULTS } from './calibration.ts';
import { syntheticReport } from './report-fixture.ts';
import { MAX_RECORDS, REPORT_VERSION, requiredChecks, validateReport } from './report.ts';

type Fixture = ReturnType<typeof syntheticReport>;
/** The fixture with every field writable, so a test can change one value. */
type Writable<T> = T extends readonly (infer U)[]
  ? Writable<U>[]
  : T extends object
    ? { -readonly [K in keyof T]: Writable<T[K]> }
    : T;
type Mutable = Writable<Fixture> & Record<string, unknown>;

const refuses = (mutate: (r: Mutable) => void, message: string, base = syntheticReport) => {
  const r = base() as unknown as Mutable;
  mutate(r);
  expect(() => validateReport(r)).toThrow(message);
};
const find = <T extends { case: string }>(list: T[], id: string, more: Partial<T> = {}): T =>
  list.find(
    (x) =>
      x.case === id &&
      Object.entries(more).every(([k, v]) => (x as Record<string, unknown>)[k] === v)
  )!;

describe('validateReport accepts', () => {
  test('a complete synthetic report, at the smallest and largest caps', () => {
    expect(validateReport(syntheticReport()).outcome).toBe('calibrated');
    const big = syntheticReport({ pairs: CAPS.testPairs.max, cycles: CAPS.cycles.max });
    expect(validateReport(big).outcome).toBe('calibrated');
    expect(big.memory.length).toBeLessThanOrEqual(MAX_RECORDS);
  });

  test('a failed report as a record of the failure', () => {
    const failed = syntheticReport() as unknown as Mutable;
    const check = failed.checks.find((c) => c.id === 'pair1.fill.charge')!;
    Object.assign(check, { outcome: 'fail', reason: 'uncharged-growth' });
    failed.outcome = 'failed';
    expect(validateReport(failed).outcome).toBe('failed');
  });
});

describe('validateReport refuses the shape', () => {
  test('an unknown field, a missing field and free text', () => {
    refuses((r) => (r.note = 'x'), 'unknown field');
    refuses((r) => delete (r as Partial<Mutable>).outcome, 'has no outcome');
    refuses((r) => (r.checks[0]!.id = '../../etc'), 'identifier');
    refuses((r) => (r.run.browserVersion = 'a browser on a laptop'), 'version');
  });

  test('a number that is not finite, a count that is not whole, and another version', () => {
    refuses((r) => (r.memory[0]!.growthBytes = Number.NaN), 'finite');
    refuses((r) => (r.memory[0]!.entries = 1.5), 'whole number');
    refuses((r) => ((r as Record<string, unknown>).version = 1), 'allowed value');
    refuses((r) => ((r as Record<string, unknown>).version = String(REPORT_VERSION)), 'version');
    refuses((r) => (r.allowance.bytes = -1), 'whole number');
  });

  test('a list longer than its bound', () => {
    refuses(
      (r) => (r.checks = Array.from({ length: MAX_RECORDS + 1 }, () => r.checks[0]!)),
      `more than ${MAX_RECORDS}`
    );
  });
});

describe('validateReport refuses a run outside its caps before any loop', () => {
  test('more pairs or cycles than the caps, without building their lists', () => {
    refuses((r) => (r.run.testPairs = CAPS.testPairs.max + 1), 'run.testPairs is outside');
    refuses((r) => (r.run.testPairs = Number.MAX_SAFE_INTEGER), 'run.testPairs is outside');
    refuses((r) => (r.run.testPairs = 1), 'run.testPairs is outside');
    refuses((r) => (r.run.cycles = 310), 'run.cycles is outside');
    refuses((r) => (r.run.cycles = Number.MAX_SAFE_INTEGER), 'run.cycles is outside');
    refuses((r) => (r.run.cycles = 101), 'multiple of 10');
    refuses((r) => (r.run.entries = 0), 'run.entries is outside');
    refuses((r) => (r.run.limit = Number.MAX_SAFE_INTEGER), 'run.limit is outside');
    expect(() => requiredChecks(CAPS.testPairs.max + 1)).toThrow('run.testPairs is outside');
    expect(() => requiredChecks(Number.MAX_SAFE_INTEGER)).toThrow('run.testPairs is outside');
  });

  test('another workload, fixture or charge method', () => {
    refuses((r) => (r.run.viewport = [0, 0]), 'run.viewport');
    refuses((r) => (r.run.seed = 8), 'run.seed');
    refuses((r) => (r.run.warmTexts = 1), 'run.warmTexts');
    refuses((r) => (r.run.fixtureDigest = '12345678'), 'run.fixtureDigest');
    refuses((r) => (r.run.entries = 500), 'run.fixtureDigest');
    refuses((r) => (r.run.keyLength = 1), 'run.keyLength is outside');
    refuses((r) => (r.method.version = 0), 'method.version');
    refuses((r) => (r.method.version = 99), 'method.version');
    refuses((r) => ((r.method as { id: string }).id = 'personal.path'), 'not an allowed value');
  });

  test('an allowance that the rule, its caps, its digest or its sessions do not give', () => {
    refuses((r) => (r.allowance.bytes = 65_536), 'not what the rule gives');
    refuses((r) => {
      r.allowance.bytes = 1_048_576;
      r.allowance.maxNoiseBytes = 524_288;
    }, 'fill charge');
    refuses((r) => (r.allowance.digest = 'ab'.repeat(32)), 'allowance.digest');
    refuses((r) => (r.allowance.enabledSessions = 2), 'session count');
    refuses((r) => (r.run.noiseSessions = 4), 'differ from the noise phase');
    refuses((r) => {
      r.allowance.source = 'none';
    }, 'values with no source');
    expect(ALLOWANCE_RULE.maxAllowanceBytes).toBe(1_048_576);
  });
});

describe('validateReport refuses an unknown check, reason, case or fault', () => {
  test('an unbound check id, an unknown reason and a repeated id', () => {
    refuses((r) => r.checks.push({ ...r.checks[0]!, id: 'personal.path' }), 'unknown id');
    refuses((r) => r.checks.push({ ...r.checks[0]!, id: 'pair3.fill.charge' }), 'unknown id');
    refuses((r) => (r.checks[0]!.reason = 'personal.path'), 'reason that its id never gives');
    refuses((r) => (r.checks[1]!.reason = 'detected'), 'reason that its id never gives');
    refuses((r) => r.checks.push(r.checks[0]!), 'repeated id');
  });

  test('an unknown memory or read case, a repeated sample or reader', () => {
    refuses((r) => r.memory.push({ ...r.memory[0]!, case: 'personal.path' }), 'not a case');
    refuses((r) => r.memory.push({ ...r.memory[0]!, case: 'pair3.enabled' }), 'not a case');
    refuses((r) => r.memory.push(r.memory[0]!), 'repeated sample');
    refuses((r) => r.memory.push({ ...r.memory[0]!, sample: 1 }), 'not a sample of its case');
    refuses((r) => r.cache.push(r.cache[0]!), 'repeated case');
    refuses((r) => r.cache.push({ ...r.cache[0]!, case: 'reopen' }), 'not a case');
  });

  test('a fault with an unknown reason, a repeated reason or no witness', () => {
    refuses((r) => (r.faults[0]!.id = 'other-fault'), 'unknown fault');
    refuses((r) => (r.faults[0]!.reasons = ['personal.path']), 'unknown reason');
    refuses((r) => (r.faults[0]!.reasons = ['uncharged-growth', 'uncharged-growth']), 'repeats');
    refuses((r) => (r.faults[0]!.reasons = []), 'not what its samples give');
    refuses((r) => (r.faults = []), 'no detected fault');
    refuses((r) => (r.faults[0]!.detected = false), 'disagrees with its fault');
  });
});

describe('validateReport refuses readings that do not add up', () => {
  test('read counts, whatever the outcome', () => {
    refuses((r) => (r.cache[0]!.reads = 0), 'reads are not hits');
    refuses((r) => (r.cache[0]!.producerCalls = 1), 'producer calls');
    refuses((r) => (r.cache[1]!.hits = 1), 'reads are not hits');
    refuses((r) => (r.cache[0]!.mismatches = r.cache[0]!.hits + 1), 'more mismatches');
    refuses(
      (r) => Object.assign(r.cache[1]!, { producerCalls: 1, reads: 1, bypassed: 1 }),
      'another number of reads'
    );
    refuses((r) => r.cache.pop(), 'read record');
  });

  test('a growth that its reading does not give, and an uncertainty that is not the allowance', () => {
    refuses((r) => (r.memory[1]!.growthBytes += 1), 'growth that its reading does not give');
    refuses((r) => (r.memory[1]!.usedHeapBytes += 1), 'growth that its reading does not give');
    refuses((r) => (r.memory[0]!.uncertaintyBytes = null), 'another uncertainty');
    refuses((r) => (r.memory[1]!.peakProcessBytes += 1), 'process peak');
  });

  test('a reading with no heap, node, document or process', () => {
    refuses((r) => r.memory.forEach((m) => (m.peakProcessBytes = 0)), 'no heap, node');
    refuses((r) => r.memory.forEach((m) => (m.nodes = 0)), 'no heap, node');
    refuses((r) => r.memory.forEach((m) => (m.documents = 0)), 'no heap, node');
    refuses((r) => (r.memory[5]!.nodes = 0), 'no heap, node');
  });

  test('a charge that is not the charge of the live owner', () => {
    refuses(
      (r) => (find(r.memory, 'pair1.enabled', { stage: 'dispose' }).chargedBytes = 500_000),
      'another charge than its owner'
    );
    refuses(
      (r) => (find(r.memory, 'pair2.enabled', { stage: 'fill' }).entries += 1),
      'another charge than its owner'
    );
    refuses(
      (r) => (find(r.memory, 'pair1.bypassed', { stage: 'fill' }).chargedBytes = 5),
      'bypassed but has a charge'
    );
  });

  test('a paired growth that its pair does not give', () => {
    refuses(
      (r) => (find(r.memory, 'pair1.enabled', { stage: 'fill' }).pairedGrowthBytes = 1e7),
      'paired growth that its pair does not give'
    );
    refuses(
      (r) => (find(r.memory, 'reopen', { sample: 3 }).pairedGrowthBytes = 1),
      'paired growth with no pair'
    );
  });
});

describe('validateReport refuses a calibrated report that is incomplete', () => {
  test('a missing check, an extra check and a check that its records do not give', () => {
    refuses(
      (r) => (r.checks = r.checks.filter((c) => c.id !== 'pair2.fill.charge')),
      'no check pair2.fill.charge'
    );
    refuses((r) => {
      r.checks.push({ id: 'shared.entry', outcome: 'pass', reason: 'x', actual: 0, limit: 0 });
    }, 'unknown id');
    refuses(
      (r) => (r.checks.find((c) => c.id === 'reopen.memory')!.actual = 1e7),
      'check reopen.memory is not what its records give'
    );
    refuses(
      (r) => (r.checks.find((c) => c.id === 'pair1.same-work')!.limit = 1),
      'check pair1.same-work is not what its records give'
    );
    refuses(
      (r) => (r.checks.find((c) => c.id === 'measurer.sans.hit')!.actual = 7),
      'other numbers than its pass'
    );
  });

  test('missing reopen, shared or stage samples, and a shared entry state that disagrees', () => {
    refuses((r) => (r.memory = r.memory.filter((m) => m.stage !== 'reopen')), 'no reopen sample');
    refuses(
      (r) => (r.memory = r.memory.filter((m) => !m.stage.startsWith('shared'))),
      'no shared-first sample'
    );
    refuses((r) => (r.memory = r.memory.filter((m) => m.stage !== 'evict')), 'no evict sample');
    refuses((r) => (r.memory = []), 'no baseline sample');
    refuses(
      (r) => (find(r.memory, 'pair1.enabled', { stage: 'shared-last' }).entryAlive = true),
      'check pair1.shared.last-release is not what its records give'
    );
    refuses(
      (r) => (find(r.memory, 'pair1.enabled', { stage: 'fill' }).entryAlive = true),
      'entry state outside a shared release'
    );
  });

  test('a fault whose samples do not show it', () => {
    // The pinned listener's extra listener is gone: its samples no longer fail the listener check.
    refuses((r) => {
      const d = find(r.memory, 'fault.pinned-listener', { stage: 'dispose' });
      d.listeners = 18;
      d.windowListeners = 2;
    }, 'fault pinned-listener is not what its samples give');
    refuses((r) => {
      for (const m of r.memory.filter((x) => x.case === 'fault.reopen-listener')) {
        m.usedHeapBytes -= m.growthBytes;
        m.growthBytes = 0;
        m.listeners = 18;
      }
    }, 'fault reopen-listener is not what its samples give');
  });

  test('an outcome that its checks do not give', () => {
    refuses(
      (r) => Object.assign(r.checks[0]!, { outcome: 'fail', reason: 'insensitive' }),
      'outcome is not the outcome'
    );
    refuses((r) => (r.checks = []), 'outcome is not the outcome');
  });
});

test('the fixture covers each fault', () => {
  expect(
    syntheticReport()
      .faults.map((f) => f.id)
      .sort()
  ).toEqual(Object.keys(FAULTS).sort());
});
