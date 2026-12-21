// The save key cleanup checks: both hosts run, each of the four bar routes gets verified records
// in its active and disposed states, and drift, a missing observation, a fault run with no
// observation, and a bad probe output each fail.

import { describe, expect, test } from 'bun:test';
import { readdirSync, readFileSync, statSync } from 'node:fs';
import { join, relative } from 'node:path';
import {
  analyzedPath,
  buildInventory,
  memoryTree,
  parseEvidence,
  PATHSPECS,
  type Inventory,
} from '../../action-inventory/index.ts';
import { readProbe, saveKeyBook, saveKeyChecks } from './cases.ts';
import { bindRows, detected, outcomeCode, runChecks } from './index.ts';
import { SAVE_KEY_SUBJECTS, subjectDrift } from './subjects.ts';

const ROOT = join(import.meta.dir, '../../../..');

/** The inventory of the files on disk: the paths that the working tree lists, read directly. */
function diskInventory(): Inventory {
  const files: Record<string, string> = {};
  const walk = (dir: string) => {
    for (const name of readdirSync(dir)) {
      if (name === 'node_modules') continue;
      const path = join(dir, name);
      if (statSync(path).isDirectory()) walk(path);
      else if (analyzedPath(relative(ROOT, path)))
        files[relative(ROOT, path)] = readFileSync(path, 'utf8');
    }
  };
  for (const spec of PATHSPECS) {
    const path = join(ROOT, spec);
    if (statSync(path).isDirectory()) walk(path);
    else files[spec] = readFileSync(path, 'utf8');
  }
  return buildInventory(memoryTree('working', files));
}

let inventory: Inventory | undefined;
const head = () => (inventory ??= diskInventory());

describe('runChecks', () => {
  test('without a browser, checks the subject list only', async () => {
    expect(await runChecks(head(), false)).toEqual({ records: [], errors: [] });
  });

  test('verifies the cleanup of each bar in each host', async () => {
    const { records, errors } = await runChecks(head(), true);
    expect(errors).toEqual([]);
    expect(records).toHaveLength(16);
    expect(parseEvidence({ schema: 1, records }).ok).toBe(true);
    const fingerprints = new Map(head().routes.map((r) => [r.id, r.fingerprint] as const));
    for (const s of SAVE_KEY_SUBJECTS) {
      const mine = records.filter((r) => r.subject.id === s.id);
      expect(mine.map((r) => `${r.adapter}/${r.state}`).sort()).toEqual([
        `${s.host}/active`,
        `${s.host}/active`,
        `${s.host}/disposed`,
        `${s.host}/disposed`,
      ]);
      expect(mine.every((r) => r.actual === r.expected)).toBe(true);
      expect(mine.every((r) => r.fingerprint === fingerprints.get(s.id))).toBe(true);
    }
  }, 240_000);
});

describe('bindRows', () => {
  const rows = (actual: (check: string, expected: unknown) => unknown) =>
    saveKeyChecks().map((check) => ({
      check,
      actual: actual(check.check, check.expected),
      input: saveKeyBook(),
    }));

  test('a missing or other observation fails, and its record shows it', () => {
    const id = 'save-keys.vue.menu.disposed.unmounted';
    const bound = bindRows(
      head(),
      rows((k, e) => (k === id ? undefined : e)),
      ['react', 'vue']
    );
    expect(bound.errors).toEqual(['save-keys: unverified ' + id]);
    expect(bound.records.find((r) => r.check === id)?.actual).toBe('missing');
    const leak = { removed: 0, taken: true, starts: 2, delivered: 2, status: 'ready' };
    const other = 'save-keys.react.toolbar.disposed.no-save-handler';
    expect(
      bindRows(
        head(),
        rows((k, e) => (k === other ? leak : e)),
        ['react', 'vue']
      ).errors
    ).toContain('save-keys: unverified ' + other);
  });

  test('a state with one check only fails', () => {
    const one = rows((_, e) => e).filter(
      (r) => r.check.check !== 'save-keys.react.menu.active.outside'
    );
    expect(bindRows(head(), one, ['react', 'vue']).errors).toEqual([
      'save-keys: no other outcome for react-menu active',
    ]);
  });

  test('a subject that drifted gets no record', () => {
    const gone = SAVE_KEY_SUBJECTS[2]!.id;
    const drifted: Inventory = { ...head(), routes: head().routes.filter((r) => r.id !== gone) };
    expect(subjectDrift(drifted).errors).toEqual(['save-keys: missing subject vue-toolbar']);
    const bound = bindRows(
      drifted,
      rows((_, e) => e),
      ['react', 'vue']
    );
    expect(bound.records.some((r) => r.subject.id === gone)).toBe(false);
    expect(bound.errors).toEqual(['save-keys: missing subject vue-toolbar']);
  });

  test('a fault run with no observation detects nothing', () => {
    expect(detected(undefined, { taken: false })).toBe(false);
    expect(detected({ taken: false }, { taken: false })).toBe(false);
    expect(detected({ taken: true }, { taken: false })).toBe(true);
    expect(outcomeCode(undefined)).toBe('missing');
  });
});

describe('readProbe', () => {
  const observed = Object.fromEntries(
    saveKeyChecks()
      .filter((k) => k.host === 'vue')
      .map((k) => [k.check, k.expected])
  );
  const line = (v: unknown) => JSON.stringify(v) + '\n';

  test('reads the fixed checks of a probe line', () => {
    const run = readProbe('vue', line({ schema: 1, host: 'vue', observed, control: {} }));
    expect(run.errors).toEqual([]);
    expect(run.observed).toEqual(observed);
  });

  test('refuses other output with a constant code', () => {
    expect(readProbe('vue', 'no json').errors).toEqual(['save-keys: vue probe output is not JSON']);
    expect(readProbe('vue', line({ schema: 1, error: 'probe-failed' })).errors).toEqual([
      'save-keys: vue probe failed',
    ]);
    expect(
      readProbe('vue', line({ schema: 1, host: 'react', observed, control: {} })).errors
    ).toEqual(['save-keys: vue probe output has another shape']);
    const extra = readProbe(
      'vue',
      line({ schema: 1, host: 'vue', observed: { ...observed, injected: 1 }, control: {} })
    );
    expect(extra.errors).toEqual(['save-keys: vue probe output has an unknown check']);
    expect(Object.keys(extra.observed)).not.toContain('injected');
  });
});
