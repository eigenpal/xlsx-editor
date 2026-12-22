// The bar watch checks: both hosts run, each of the four bar routes gets verified records in its
// active and disposed states, and drift, a missing observation, a fault that changes nothing,
// and a bad probe output each fail.

import { beforeAll, describe, expect, test } from 'bun:test';
import { join } from 'node:path';
import { parseEvidence, type Inventory } from '../../action-inventory/index.ts';
import { diskInventory } from '../table-ops/disk-inventory.ts';
import { FAULTS, barWatchChecks, readProbe, type ProbeRun } from './cases.ts';
import { bindRuns, runChecks } from './index.ts';
import { BAR_WATCH_SUBJECTS, subjectDrift, type Host } from './subjects.ts';

const ROOT = join(import.meta.dir, '../../../..');
let inventory: Inventory;
const head = () => inventory;
beforeAll(() => {
  inventory = diskInventory(ROOT);
}, 60_000);

/** A probe run of `host` that observes what each check expects, with each fault detected. */
function passing(host: Host) {
  const checks = barWatchChecks().filter((k) => k.host === host);
  const changed = () => Object.fromEntries(checks.map((k) => [k.check, 'changed']));
  return {
    observed: Object.fromEntries(checks.map((k) => [k.check, k.expected])) as Record<
      string,
      unknown
    >,
    controls: { early: changed(), keepFrame: changed(), keepWatch: changed() } as Record<
      (typeof FAULTS)[number],
      Record<string, unknown>
    >,
    errors: [] as string[],
  };
}
const bind = (runs: Partial<Record<Host, ProbeRun>> = {}, inv = head()) =>
  bindRuns(
    inv,
    barWatchChecks(),
    { react: passing('react'), vue: passing('vue'), ...runs },
    'input'
  );

describe('runChecks', () => {
  test('without a browser, checks the subject list only', async () => {
    expect(await runChecks(head(), false)).toEqual({ records: [], errors: [] });
  });

  test('verifies the watch of each bar in each host', async () => {
    const { records, errors } = await runChecks(head(), true);
    expect(errors).toEqual([]);
    expect(records).toHaveLength(24);
    expect(parseEvidence({ schema: 1, records }).ok).toBe(true);
    const fingerprints = new Map(head().routes.map((r) => [r.id, r.fingerprint] as const));
    for (const s of BAR_WATCH_SUBJECTS) {
      const mine = records.filter((r) => r.subject.id === s.id);
      for (const state of s.states)
        expect(mine.filter((r) => r.adapter === s.host && r.state === state)).toHaveLength(3);
      expect(mine.every((r) => r.actual === r.expected)).toBe(true);
      expect(mine.every((r) => r.fingerprint === fingerprints.get(s.id))).toBe(true);
    }
  }, 240_000);
});

describe('bindRuns', () => {
  const id = 'bar-watch.vue.menu.disposed.before-frame';

  test('a missing or other observation fails, and its record shows it', () => {
    const lost = passing('vue');
    delete lost.observed[id];
    const bound = bind({ vue: lost });
    expect(bound.errors).toEqual(['bar-watch: unverified ' + id]);
    expect(bound.records.find((r) => r.check === id)?.actual).toBe('missing');
    const other = passing('vue');
    other.observed[id] = { mounted: true, watched: 6 };
    expect(bind({ vue: other }).errors).toEqual(['bar-watch: unverified ' + id]);
  });

  test('a fault that changes nothing, or has no observation, fails', () => {
    const run = passing('vue');
    run.controls.keepFrame[id] = run.observed[id];
    delete run.controls.early[id];
    expect(bind({ vue: run }).errors).toEqual([
      'bar-watch: undetected early ' + id,
      'bar-watch: undetected keepFrame ' + id,
    ]);
  });

  test('each subject names every fault', () => {
    for (const s of BAR_WATCH_SUBJECTS) {
      const named = barWatchChecks().flatMap((k) => (k.subject === s.id ? k.faults : []));
      expect([...new Set(named)].sort()).toEqual([...FAULTS].sort());
    }
  });

  test('a subject that drifted gets no record', () => {
    const gone = BAR_WATCH_SUBJECTS[2]!.id;
    const drifted = { ...head(), routes: head().routes.filter((r) => r.id !== gone) };
    expect(subjectDrift(drifted).errors).toEqual(['bar-watch: missing subject vue-toolbar']);
    const bound = bind({}, drifted);
    expect(bound.records.some((r) => r.subject.id === gone)).toBe(false);
    expect(bound.errors).toEqual(['bar-watch: missing subject vue-toolbar']);
  });
});

describe('readProbe', () => {
  const { observed, controls } = passing('vue');
  const line = (v: object) => JSON.stringify({ schema: 1, host: 'vue', ...v }) + '\n';

  test('reads the fixed checks of a probe line', () => {
    expect(readProbe('vue', line({ observed, controls }))).toEqual({
      observed,
      controls,
      errors: [],
    });
  });

  test('refuses other output with a constant code', () => {
    const errorsOf = (text: string) => readProbe('vue', text).errors;
    expect(errorsOf('no json')).toEqual(['bar-watch: vue probe output is not JSON']);
    expect(errorsOf(line({ error: 'probe-failed' }))).toEqual(['bar-watch: vue probe failed']);
    expect(errorsOf(line({ host: 'react', observed, controls }))).toEqual([
      'bar-watch: vue probe output has another shape',
    ]);
    const extra = readProbe('vue', line({ observed: { ...observed, injected: 1 }, controls }));
    expect(extra.errors).toEqual(['bar-watch: vue probe output has an unknown check']);
    expect(Object.keys(extra.observed)).not.toContain('injected');
  });
});
