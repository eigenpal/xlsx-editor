// The toolbar focus checks: the core checks and both hosts run, each subject gets verified records
// in each of its states, and drift, a missing observation, a fault that changes nothing, a source
// that a fault no longer matches, and a bad probe output each fail.

import { beforeAll, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import {
  compareCoverage,
  subjectsOf,
  verify,
  type Inventory,
} from '../../action-inventory/index.ts';
import { bindRows, type SubmenuRow } from '../submenu/index.ts';
import { readProbe } from '../submenu/run.ts';
import { HOSTS } from '../submenu/subjects.ts';
import { diskInventory } from '../table-ops/disk-inventory.ts';
import { allChecks, coreChecks, hostChecks } from './cases.ts';
import { FAULTS, patchedFiles, patchSource } from './faults.ts';
import { FOCUS_ROWS, focusProbe, runChecks } from './index.ts';
import { FOCUS_SUBJECTS, focusDrift, subjectOf } from './subjects.ts';

const ROOT = join(import.meta.dir, '../../../..');
let head: Inventory;
beforeAll(() => {
  head = diskInventory(ROOT);
}, 60_000);

/** Rows that observe what each check expects, with each fault detected. */
const passing = (): SubmenuRow[] =>
  allChecks().map((check) => ({
    check,
    actual: check.expected,
    faults: Object.fromEntries(check.faults.map((f) => [f, 'changed'])),
  }));
const bind = (rows: SubmenuRow[], inv = head) => bindRows(inv, rows, 'input', FOCUS_ROWS);

describe('runChecks', () => {
  test('without a browser, runs the core checks only', async () => {
    const { records, errors } = await runChecks(head, false);
    expect(errors).toEqual([]);
    expect(records.map((r) => r.check)).toEqual(coreChecks().map((k) => k.check));
    for (const s of FOCUS_SUBJECTS.filter((k) => k.runtime === 'core'))
      expect(verify(subjectsOf(head).get(s.id)!, records)).toMatchObject({
        state: 'verified',
        missing: [],
      });
  });

  test('verifies each subject in each of its states and adapters', async () => {
    const { records, errors } = await runChecks(head, true);
    expect(errors).toEqual([]);
    expect(records).toHaveLength(allChecks().length);
    expect(records.every((r) => r.actual === r.expected)).toBe(true);
    const subjects = subjectsOf(head);
    for (const s of FOCUS_SUBJECTS) {
      const mine = records.filter((r) => r.subject.id === s.id && r.adapter === s.runtime);
      expect([...new Set(mine.map((r) => r.state))].sort()).toEqual([...s.states].sort());
      expect(new Set(mine.map((r) => r.expected)).size).toBeGreaterThan(1);
      expect(mine.every((r) => r.fingerprint === subjects.get(s.id)?.fingerprint)).toBe(true);
    }
  }, 960_000);
});

describe('the checks', () => {
  test('each has its own name, a required state and a fault', () => {
    const checks = allChecks();
    expect(new Set(checks.map((k) => k.check)).size).toBe(checks.length);
    for (const k of checks) {
      expect([k.check, subjectOf(k.runtime, k.subject)?.states.includes(k.state)]).toEqual([
        k.check,
        true,
      ]);
      expect([k.check, k.faults.length > 0]).toEqual([k.check, true]);
    }
  });

  test('each host runs every fault', () => {
    for (const host of HOSTS) {
      const used = new Set(hostChecks(host).flatMap((k) => k.faults));
      expect([...used].sort()).toEqual([...FAULTS].sort());
    }
  });
});

describe('bindRows', () => {
  const id = 'toolbar-focus.vue.swatch.editable.applies';

  test('a missing or another observation fails, and its record shows it', () => {
    const at = (actual: unknown) =>
      passing().map((r) => (r.check.check === id ? { ...r, actual } : r));
    const bound = bind(at(undefined));
    expect(bound.errors).toEqual(['toolbar-focus: unverified ' + id]);
    expect(bound.records.find((r) => r.check === id)?.actual).toBe('missing');
    // The panel stays open: the defect that the change of the toolbar repaired.
    const open = { at: 'more grid', edits: 1, value: '0070C0', next: null };
    expect(bind(at(open)).errors).toEqual(['toolbar-focus: unverified ' + id]);
  });

  test('a fault that changes nothing, or has no observation, fails', () => {
    const rows = passing().map((r) =>
      r.check.check === id ? { ...r, faults: { keepPanel: r.check.expected } } : r
    );
    expect(bind(rows).errors).toEqual([
      'toolbar-focus: undetected noPress ' + id,
      'toolbar-focus: undetected keepPanel ' + id,
    ]);
  });

  test('a subject that drifted gets no record', () => {
    const press = subjectOf('react', 'swatch')!.id;
    const gone = { ...head, routes: head.routes.filter((r) => r.id !== press) };
    expect(focusDrift(gone).errors).toEqual(['toolbar-focus: missing subject react.swatch']);
    const bound = bind(passing(), gone);
    expect(bound.records.some((r) => r.subject.id === press)).toBe(false);
    expect(bound.errors).toEqual(['toolbar-focus: missing subject react.swatch']);
    // A listener that both adapters share must keep both.
    const shared = subjectOf('react', 'outside')!.id;
    const one = head.routes.map((r) =>
      r.id === shared ? { ...r, adapters: ['react' as const] } : r
    );
    expect(focusDrift({ ...head, routes: one }).errors).toEqual(
      HOSTS.map((h) => `toolbar-focus: changed kind, adapters or states ${h}.outside`)
    );
  });
});

test('a change to the cleanup of an open menu needs its checks', () => {
  for (const host of HOSTS) {
    const { id } = subjectOf(host, 'menubar')!;
    // The base holds another text of the cleanup, as before a change to it.
    const routes = head.routes.map((r) =>
      r.id === id ? { ...r, fingerprint: '0'.repeat(64) } : r
    );
    const found = (rows: SubmenuRow[]) =>
      compareCoverage({
        head,
        base: { ...head, routes },
        evidence: bind(rows).records,
        now: '2026-01-01',
      }).findings.filter((f) => f.subject === id);
    const own = (r: SubmenuRow) => r.check.runtime === host && r.check.subject === 'menubar';
    const unverified = { code: 'changed-unverified', severity: 'fail', subject: id } as const;
    expect(found(passing())).toEqual([]);
    expect(found(passing().filter((r) => !own(r)))).toEqual([unverified]);
    // The checks of the open menu alone do not cover the cleanup.
    const open = passing().filter((r) => !own(r) || r.check.state === 'active');
    expect(found(open)).toEqual([unverified]);
    // A listener that stays after the close fails its check.
    const check = `toolbar-focus.${host}.menubar.disposed.stops`;
    const views = ['closed grid', 'closed menu-trigger', 'closed grid'];
    const leak = { live: { press: 1, focus: 1, key: 2 }, views, edits: 2 };
    const leaked = passing().map((r) => (r.check.check === check ? { ...r, actual: leak } : r));
    expect(found(leaked)).toEqual([
      { code: 'failed-outcome', severity: 'fail', subject: id, detail: check },
    ]);
  }
});

test('a change to a core subject needs its own checks', () => {
  for (const key of ['focusLeave', 'editText']) {
    const { id } = subjectOf('core', key)!;
    // The base holds another text of the source, as before a change to it.
    const old = <T extends { id: string }>(all: readonly T[]) =>
      all.map((r) => (r.id === id ? { ...r, fingerprint: '0'.repeat(64) } : r));
    const base = { ...head, routes: old(head.routes), consumers: old(head.consumers) };
    const found = (rows: SubmenuRow[]) =>
      compareCoverage({ head, base, evidence: bind(rows).records, now: '2026-01-01' })
        .findings.filter((f) => f.subject === id)
        .map((f) => [f.code, f.detail]);
    const own = (r: SubmenuRow) => r.check.runtime === 'core' && r.check.subject === key;
    expect(found(passing())).toEqual([]);
    expect(found(passing().filter((r) => !own(r)))).toEqual([['changed-unverified', undefined]]);
    for (const { check } of passing().filter(own)) {
      const wrong = passing().map((r) =>
        r.check.check === check.check ? { ...r, actual: 'changed' } : r
      );
      expect(found(wrong)).toEqual([['failed-outcome', check.check]]);
    }
  }
});

test('a source that a fault does not match fails', () => {
  for (const host of HOSTS)
    for (const file of patchedFiles(host)) {
      const text = readFileSync(join(ROOT, file), 'utf8');
      expect(patchSource(host, file, text)).not.toBe(text);
      expect(() => patchSource(host, file, '')).toThrow();
      expect(() => patchSource(host, file, text + text)).toThrow();
    }
});

test('a probe names only the checks and the faults of this group', () => {
  const checks = hostChecks('react');
  const observed = Object.fromEntries(checks.map((k) => [k.check, k.expected]));
  const read = (v: object) =>
    readProbe(
      'react',
      'source',
      JSON.stringify({ schema: 1, host: 'react', run: 'source', observed, faults: {}, ...v }),
      focusProbe(hostChecks)
    );
  expect(read({})).toEqual({ observed, faults: {}, errors: [] });
  expect(read({ error: 'x' }).errors).toEqual(['toolbar-focus: react source probe failed']);
  const unknown = ['toolbar-focus: react source probe output has an unknown check'];
  expect(read({ observed: { ...observed, injected: 1 } }).errors).toEqual(unknown);
  const first = checks[0]!.check;
  expect(read({ faults: { [first]: { injected: 1 } } }).errors).toEqual(unknown);
});
