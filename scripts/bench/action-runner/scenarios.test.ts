// The input identity of a run (`scenarios.ts`, `../action-cases/scenario.ts`). A changed value,
// target or setup step changes the run digest, even when every outcome, count and workbook byte
// stays the same. The cases dispatch only the steps of the digested scenario.

import { beforeAll, describe, expect, test } from 'bun:test';

import { commandScenario } from '../action-commands/cases.ts';
import { COMMAND_FIXTURES } from '../action-commands/index.ts';
import { actionScenario } from '../action-cases/cases.ts';
import type { ActionHarness } from '../action-cases/harness.ts';
import {
  defineScenario,
  scenarioDigest,
  ScenarioPlayer,
  type Scenario,
  type ScenarioStep,
} from '../action-cases/scenario.ts';
import type { ActionReport } from '../action/schema.ts';
import { buildInventory, workingTree } from '../action-inventory/index.ts';
import { catalog, input } from './catalog.ts';
import { currentEvidence } from './current.ts';
import { exerciseReaders, readerScenario, type ReadCase } from './listeners.ts';
import { collect } from './record.ts';
import { recordDifferences } from './reviewed.ts';
import { fixtureScenarios, runInput, runInputDigest } from './scenarios.ts';
import { assess } from './work.ts';

/** `scenario` with each step passed through `edit`. */
const edited = (scenario: Scenario, edit: (step: ScenarioStep) => ScenarioStep): Scenario =>
  defineScenario(
    scenario.id,
    scenario.spec,
    scenario.steps.map((step) => edit(structuredClone(step) as ScenarioStep))
  );

/** The changed inputs of the review: other written values and the next target row. */
function reviewerScenario(seed: number): Scenario {
  return edited(readerScenario(seed), (step) => {
    if (step.op !== 'enter-value') return step;
    const [value, at] = step.args;
    const next = value === '7161' ? '7140' : value === '7162' ? '7169' : value;
    return { ...step, args: [next, { ...at, row: (seed + 1) % 16 }] };
  });
}

const grid = () => {
  const bytesDigest = input('grid.500').digest;
  return { bytesDigest, scenarios: fixtureScenarios('grid.500', 7) };
};

describe('run input digest', () => {
  test('is stable and depends on the fixture and the seed only', () => {
    const a = runInput('grid.500', 7);
    expect(runInput('grid.500', 7).digest).toBe(a.digest);
    expect(a.digest).toMatch(/^[0-9a-f]{64}$/);
    expect(a.digest).not.toBe(input('grid.500').digest);
    expect(runInput('grid.500', 8).digest).not.toBe(a.digest);
    expect(Object.keys(a.scenarios).filter((k) => a.scenarios[k as 'readers'])).toEqual([
      'actions',
      'readers',
    ]);
    // Other grid fixtures run no readers, so the seed does not change their inputs.
    expect(fixtureScenarios('grid.2000', 7).readers).toBeUndefined();
    expect(runInput('grid.2000', 8).digest).toBe(runInput('grid.2000', 7).digest);
  });

  test('each of the reviewed changes alone changes the digest', () => {
    const { bytesDigest, scenarios } = grid();
    const head = runInputDigest('grid.500', bytesDigest, scenarios);
    const changes: [string, (step: ScenarioStep) => ScenarioStep][] = [
      [
        'first value',
        (s) =>
          s.op === 'enter-value' && s.args[0] === '7161' ? { ...s, args: ['7140', s.args[1]] } : s,
      ],
      [
        'second value',
        (s) =>
          s.op === 'enter-value' && s.args[0] === '7162' ? { ...s, args: ['7169', s.args[1]] } : s,
      ],
      [
        'target row',
        (s) => (s.op === 'enter-value' ? { ...s, args: [s.args[0], { row: 8 % 16, col: 1 }] } : s),
      ],
      ['setup step', (s) => (s.op === 'set-mode' ? { ...s, args: ['view'] } : s)],
    ];
    const seen = new Set([head]);
    for (const [, change] of changes) {
      const readers = edited(scenarios.readers!, change);
      seen.add(runInputDigest('grid.500', bytesDigest, { ...scenarios, readers }));
    }
    seen.add(
      runInputDigest('grid.500', bytesDigest, { ...scenarios, readers: reviewerScenario(7) })
    );
    expect(seen.size).toBe(changes.length + 2);
  });

  test('binds the bytes, the fixture ID and the command fixture selection', () => {
    const { bytesDigest, scenarios } = grid();
    const head = runInputDigest('grid.500', bytesDigest, scenarios);
    expect(runInputDigest('grid.500', 'f'.repeat(64), scenarios)).not.toBe(head);
    expect(runInputDigest('grid.2000', bytesDigest, scenarios)).not.toBe(head);
    const commands = [...COMMAND_FIXTURES.keys()].map((id) => runInput(id, 7).digest);
    expect(new Set(commands).size).toBe(COMMAND_FIXTURES.size);
    // The same bytes with another spec flag is another input: the checks depend on the spec.
    const spec = COMMAND_FIXTURES.get('commands.formulas.500')!;
    expect(scenarioDigest([commandScenario({ ...spec, calcChain: false })])).not.toBe(
      scenarioDigest([commandScenario(spec)])
    );
    expect(scenarioDigest([actionScenario({ rows: 500, otherSheets: 9 })])).not.toBe(
      scenarioDigest([actionScenario({ rows: 500 })])
    );
  });
});

describe('scenario definition', () => {
  test('is frozen data with unique labels', () => {
    const scenario = readerScenario(7);
    expect(Object.isFrozen(scenario.steps[3]!.args)).toBe(true);
    expect(() => {
      (scenario.steps[3]!.args as unknown as string[])[0] = '1';
    }).toThrow();
    const step: ScenarioStep = { label: 'a', op: 'undo', args: [] };
    expect(() => defineScenario('x', {}, [step, step])).toThrow('malformed or repeated');
    const bad = (args: unknown) =>
      defineScenario('x', {}, [{ label: 'a', op: 'paste', args: [args] } as ScenarioStep]);
    expect(() => bad({ text: () => 'x' })).toThrow('not plain data');
    expect(() => bad({ text: Number.NaN })).toThrow('finite');
    expect(() => bad(new Map())).toThrow('not plain data');
  });
});

describe('scenario player', () => {
  /** A harness whose editor records each call with its arguments. */
  const stub = () => {
    const calls: unknown[][] = [];
    const record =
      (name: string, result: unknown = { ok: true }) =>
      (...args: unknown[]) => {
        calls.push([name, ...args]);
        return result;
      };
    const h = {
      editor: {
        enterValue: record('enterValue'),
        select: record('select', true),
        undo: record('undo'),
        setMode: record('setMode', true),
        snapshot: record('snapshot', {}),
        on: (...args: unknown[]) => {
          calls.push(['on', args[0]]);
          return () => calls.push(['off']);
        },
      },
      commit: record('commit', undefined),
      open: async (bytes: Uint8Array) => (calls.push(['open', bytes.length]), {}),
    };
    return { calls, h: h as unknown as ActionHarness };
  };
  const scenario = defineScenario('test', { seed: 1 }, [
    { label: 'open', op: 'open', args: [] },
    { label: 'type', op: 'commit', args: [{ row: 2, col: 1 }, 'x'] },
    { label: 'write', op: 'enter-value', args: ['5', { row: 1, col: 3 }] },
    {
      label: 'range',
      op: 'select',
      args: [
        { row: 0, col: 0 },
        { row: 1, col: 1 },
      ],
    },
    { label: 'listen', op: 'subscribe', args: ['change'] },
    { label: 'read', op: 'read-snapshots', args: [3] },
    { label: 'stop', op: 'unsubscribe', args: [] },
  ]);

  test('dispatches exactly the arguments of each step, in order', async () => {
    const { calls, h } = stub();
    const play = new ScenarioPlayer(scenario, h, new Uint8Array(4));
    await play.open('open');
    play.play('type', 'commit');
    expect(play.play('write', 'enter-value').args).toEqual(['5', { row: 1, col: 3 }]);
    play.play('range', 'select');
    play.subscribe('listen', () => {});
    expect(play.readSnapshots('read', () => true)).toBe(true);
    play.endSubscription('stop');
    play.finish();
    expect(calls).toEqual([
      ['open', 4],
      ['commit', { row: 2, col: 1 }, 'x'],
      ['enterValue', '5', { row: 1, col: 3 }],
      ['select', { row: 0, col: 0 }, { row: 1, col: 1 }],
      ['on', 'change'],
      ['snapshot'],
      ['snapshot'],
      ['snapshot'],
      ['off'],
    ]);
  });

  test('refuses a skipped, reordered or renamed step and a step that never ran', async () => {
    const { h } = stub();
    const play = new ScenarioPlayer(scenario, h, new Uint8Array(4));
    expect(() => play.play('type', 'commit')).toThrow('no step "type"');
    await play.open('open');
    expect(() => play.play('write', 'enter-value')).toThrow('no step "write"');
    expect(() => play.play('type', 'enter-value')).toThrow('(enter-value)');
    play.play('type', 'commit');
    expect(() => play.finish()).toThrow('left a step');
    expect(play.peek('read', 'read-snapshots')).toEqual([3]);
    expect(() => play.peek('read', 'select')).toThrow();
  });
});

describe('the reader run consumes its scenario', () => {
  const run = async (scenario: Scenario) => {
    const results = new Map<ReadCase, boolean>();
    await exerciseReaders(
      input('grid.500').bytes,
      7,
      () => {},
      (id, result) => results.set(id, result.ok),
      undefined,
      scenario
    );
    return results;
  };

  test('the reviewed inputs pass every outcome, so only the digest tells them apart', async () => {
    const results = await run(reviewerScenario(7));
    expect([...results.values()]).toEqual(Array(6).fill(true));
  }, 60_000);

  test('a scenario without a setup step or with an extra step fails the run', async () => {
    const dropped = defineScenario(
      'readers',
      { seed: 7 },
      readerScenario(7).steps.filter((s) => s.label !== 'unsubscribe') as ScenarioStep[]
    );
    await expect(run(dropped)).rejects.toThrow('no step "unsubscribe"');
    const extra = defineScenario('readers', { seed: 7 }, [
      ...(readerScenario(7).steps as ScenarioStep[]),
      { label: 'later', op: 'undo', args: [] },
    ]);
    await expect(run(extra)).rejects.toThrow('left a step');
  }, 60_000);
});

describe('collected reports', () => {
  const rows = catalog('grid.500').filter((row) => row.listener || row.id === 'grid.open');
  let head: ActionReport;
  beforeAll(async () => {
    head = await collect({
      fixture: 'grid.500',
      seed: 7,
      samples: 1,
      warmup: 0,
      revision: 'worktree',
      instrumentation: 'counters',
      cases: rows,
    });
  }, 120_000);

  test('carry the run digest, and the reviewed inputs compare as changed inputs', () => {
    expect(head.run.fixture.digest).toBe(runInput('grid.500', 7).digest);
    const { bytesDigest, scenarios } = grid();
    const base = structuredClone(head) as { -readonly [K in keyof ActionReport]: ActionReport[K] };
    base.run = {
      ...head.run,
      fixture: {
        id: 'grid.500',
        digest: runInputDigest('grid.500', bytesDigest, {
          ...scenarios,
          readers: reviewerScenario(7),
        }),
      },
    };
    const result = assess(head, rows, base);
    const statuses = new Set(
      result.review.comparison!.entries.map((e) => `${e.status} ${e.reason ?? ''}`.trim())
    );
    expect([...statuses]).toEqual(['unavailable changed-input']);
    expect(result.failed).toBe(false);
    const inventory = buildInventory(workingTree(process.cwd()));
    const before = currentEvidence(inventory, base).records;
    const after = currentEvidence(inventory, head).records;
    expect(recordDifferences(before, after)).toContain('Changed input grid.active.result');
  });
});
