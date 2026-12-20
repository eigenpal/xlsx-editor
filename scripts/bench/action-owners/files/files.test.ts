// The `files` checks run against the working tree: every core subject of the file session step
// gets a verified record at each required state, the React and Vue checks run in their child
// process, and drift, a wrong or missing observation, and a bad probe output each fail.

import { describe, expect, test } from 'bun:test';
import { join } from 'node:path';
import {
  buildInventory,
  parseEvidence,
  workingTree,
  type Inventory,
} from '../../action-inventory/index.ts';
import { readProbe, adapterChecks } from './adapter-checks.ts';
import { coreChecks, CORE_CONTROLS, runScenario } from './core-cases.ts';
import { bindRows, outcomeCode, runChecks, type FileRow } from './index.ts';
import { FILE_SUBJECTS, SAVE_SOURCE, SESSION_CLOSE, subjectDrift } from './subjects.ts';

const ROOT = join(import.meta.dir, '../../../..');
let inventory: Inventory | undefined;
const head = () => (inventory ??= buildInventory(workingTree(ROOT)));

/** No error or record field names a path, a file, or text outside the fixed codes. */
function safeText(text: string) {
  return !/[\\]|\.xlsx|\.ts\b|\/home|\/tmp/.test(text);
}

describe('runChecks', () => {
  test('verifies every core subject at every required state', async () => {
    const { records, errors } = await runChecks(head(), false);
    expect(errors).toEqual([]);
    expect(records.every((r) => r.adapter === 'core')).toBe(true);
    expect(records.every((r) => r.actual === r.expected && r.check.startsWith('files.'))).toBe(
      true
    );
    for (const s of FILE_SUBJECTS.filter((x) => x.adapters.includes('core')))
      for (const state of s.states)
        expect(records.some((r) => r.subject.id === s.id && r.state === state)).toBe(true);
    expect(parseEvidence({ schema: 1, records }).ok).toBe(true);
    // The same inputs give the same digests and outcomes on a second run.
    const again = await runChecks(head(), false);
    expect(again.records).toEqual(records);
  }, 60_000);

  test('runs the React and Vue checks in their child process', async () => {
    const { records, errors } = await runChecks(head(), true);
    expect(errors).toEqual([]);
    const closes = records.filter((r) => r.subject.id === SESSION_CLOSE);
    expect(closes.map((r) => `${r.adapter}/${r.state}`).sort()).toEqual([
      'react/active',
      'react/disposed',
      'vue/active',
      'vue/disposed',
    ]);
  }, 240_000);
});

describe('fault controls', () => {
  test('each harness fault changes each outcome that it names', async () => {
    const expected = new Map(coreChecks().map((c) => [c.check, outcomeCode(c.expected)]));
    for (const control of CORE_CONTROLS) {
      const faulted = await runScenario(control.scenario, control.faults);
      for (const id of control.detects) {
        expect(faulted[id]).toBeDefined();
        expect(outcomeCode(faulted[id])).not.toBe(expected.get(id));
      }
    }
  }, 60_000);

  test('an unknown scenario observes nothing', async () => {
    expect(await runScenario('none')).toEqual({});
  });
});

describe('bindRows', () => {
  const rows = (actual: (check: string, expected: unknown) => unknown): FileRow[] =>
    coreChecks().map((check) => ({
      check,
      adapter: 'core',
      actual: actual(check.check, check.expected),
      inputs: ['fixed'],
    }));

  test('a wrong or missing observation fails, and its record shows it', () => {
    const wrong = bindRows(
      head(),
      rows((id, e) => (id === 'files.save-source.active' ? { live: 2 } : e)),
      false
    );
    expect(wrong.errors).toContain('files: unverified core files.save-source.active');
    expect(wrong.errors).toContain('files: missing save-source core/active');
    const failed = wrong.records.find((r) => r.check === 'files.save-source.active');
    expect(failed && failed.actual !== failed.expected).toBe(true);
    const missing = bindRows(
      head(),
      rows((id, e) => (id === 'files.template.reset' ? undefined : e)),
      false
    );
    expect(missing.records.find((r) => r.check === 'files.template.reset')?.actual).toBe('missing');
    expect(missing.errors).toContain('files: unverified core files.template.reset');
  });

  test('a read site with one outcome only fails', () => {
    const only = rows((_, e) => e).filter((r) => r.check.check !== 'files.template.macro');
    const bound = bindRows(head(), only, false);
    expect(bound.errors).toEqual([]);
    const single = only.filter((r) => !r.check.check.startsWith('files.inventory.file.macro'));
    expect(bindRows(head(), single, false).errors).toContain(
      'files: no other outcome for inspect-file'
    );
  });

  test('a subject that drifted gets no record', () => {
    const h = head();
    const drifted: Inventory = {
      ...h,
      consumers: h.consumers
        .filter((c) => c.id !== SAVE_SOURCE)
        .map((c) => (c.id.includes('inventoryOf') ? { ...c, states: ['active', 'inactive'] } : c)),
    };
    expect(subjectDrift(drifted).errors).toEqual([
      'files: changed adapters or states inventory-of',
      'files: missing subject save-source',
    ]);
    const bound = bindRows(
      drifted,
      rows((_, e) => e),
      false
    );
    expect(bound.records.some((r) => r.subject.id === SAVE_SOURCE)).toBe(false);
    expect(bound.records.some((r) => r.subject.id.includes('inventoryOf'))).toBe(false);
    expect(bound.errors).toContain('files: missing subject save-source');
  });

  test('no error names a path, and each record binds the head fingerprint', () => {
    const h = head();
    const bound = bindRows(
      h,
      rows(() => undefined),
      true
    );
    expect(bound.errors.length).toBeGreaterThan(0);
    expect(bound.errors.every(safeText)).toBe(true);
    const byId = new Map([...h.routes, ...h.consumers].map((s) => [s.id, s.fingerprint] as const));
    expect(bound.records.every((r) => byId.get(r.subject.id) === r.fingerprint)).toBe(true);
  });
});

describe('readProbe', () => {
  const observed = Object.fromEntries(adapterChecks('vue').map((c) => [c.check, c.expected]));
  const line = (v: unknown) => JSON.stringify(v) + '\n';

  test('reads the fixed checks of a probe line', () => {
    const run = readProbe('vue', line({ schema: 1, adapter: 'vue', observed, control: {} }));
    expect(run.errors).toEqual([]);
    expect(run.observed).toEqual(observed);
  });

  test('refuses other output with a constant code', () => {
    expect(readProbe('vue', 'not json').errors).toEqual(['files: vue probe output is not JSON']);
    expect(readProbe('vue', line({ schema: 1, error: 'probe-failed' })).errors).toEqual([
      'files: vue probe failed',
    ]);
    expect(
      readProbe('vue', line({ schema: 1, adapter: 'react', observed, control: {} })).errors
    ).toEqual(['files: vue probe output has another shape']);
    const extra = readProbe(
      'vue',
      line({ schema: 1, adapter: 'vue', observed: { ...observed, injected: 1 }, control: {} })
    );
    expect(extra.errors).toEqual(['files: vue probe output has an unknown check']);
    expect(Object.keys(extra.observed)).not.toContain('injected');
  });
});
