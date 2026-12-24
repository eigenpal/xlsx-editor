// The cell text checks: the core checks run on every call, both hosts run their page checks with
// `browser`, each of the five subjects gets verified records in each required adapter and state,
// and drift, a missing observation, one outcome only, an undetected fault and a bad probe output
// each fail.

import { beforeAll, describe, expect, test } from 'bun:test';
import { join } from 'node:path';
import {
  compareCoverage,
  parseEvidence,
  subjectsOf,
  verify,
  type Inventory,
  type OutcomeEvidence,
} from '../../action-inventory/index.ts';
import { diskInventory } from '../table-ops/disk-inventory.ts';
import {
  coreChecks,
  FAULT_BODIES,
  type TextCheck,
  FAULTS,
  HOSTS,
  pageChecks,
  readProbe,
  textBook,
  textChecks,
} from './cases.ts';
import { runCoreBody, runCoreChecks } from './core-checks.ts';
import { bindRows, detected, outcomeCode, runChecks, undetected, type TextRow } from './index.ts';
import { TEXT_SUBJECTS, subjectDrift } from './subjects.ts';

const ROOT = join(import.meta.dir, '../../../..');

let inventory: Inventory | undefined;
const head = () => (inventory ??= diskInventory(ROOT));

const subject = (key: string) => TEXT_SUBJECTS.find((s) => s.key === key)!;

/** Each check of `checks` observed its expected value. */
const passing = (checks = textChecks()): TextRow[] =>
  checks.map((check) => ({ check, actual: check.expected, input: textBook() }));
const ALL: readonly ('core' | 'react' | 'vue')[] = ['core', 'react', 'vue'];

describe('runChecks', () => {
  let full: { records: OutcomeEvidence[]; errors: string[] };
  beforeAll(async () => {
    full = await runChecks(head(), true);
  }, 300_000);

  test('without a browser, runs the core checks only', async () => {
    const { records, errors } = await runChecks(head(), false);
    expect(errors).toEqual([]);
    expect(records).toHaveLength(coreChecks().length);
    expect(records.every((r) => r.adapter === 'core' && r.actual === r.expected)).toBe(true);
    const subjects = subjectsOf(head());
    for (const key of ['value', 'item', 'content']) {
      const s = subject(key);
      const mine = records.filter((r) => r.subject.id === s.id);
      expect(verify(subjects.get(s.id)!, mine).state).toBe('verified');
    }
  }, 120_000);

  test('verifies every subject in each required adapter and state', () => {
    expect(full.errors).toEqual([]);
    expect(full.records).toHaveLength(textChecks().length);
    expect(parseEvidence({ schema: 1, records: full.records }).ok).toBe(true);
    const subjects = subjectsOf(head());
    for (const s of TEXT_SUBJECTS) {
      const current = subjects.get(s.id)!;
      const mine = full.records.filter((r) => r.subject.id === s.id);
      expect(mine.every((r) => r.fingerprint === current.fingerprint)).toBe(true);
      expect(verify(current, mine).state).toBe('verified');
      for (const a of s.adapters)
        for (const state of s.states) {
          const pair = mine.filter((r) => r.adapter === a && r.state === state);
          expect(new Set(pair.map((r) => r.expected)).size).toBeGreaterThanOrEqual(2);
        }
    }
  });

  test('the records turn the five changed subjects verified in the coverage comparison', () => {
    const report = compareCoverage({ head: head(), evidence: full.records, now: '2026-12-20' });
    const status = new Map(report.subjects.map((s) => [s.id, s.status]));
    for (const s of TEXT_SUBJECTS) expect(status.get(s.id)).toBe('verified');
    expect(report.findings.filter((f) => f.code === 'obsolete-evidence')).toEqual([]);
  });

  test('records hold no workbook value and no path, and every input digest differs', () => {
    const text = JSON.stringify(full.records);
    for (const word of ['zero', '"one"', 'other', ROOT, 'home']) expect(text).not.toContain(word);
    expect(new Set(full.records.map((r) => r.inputDigest)).size).toBe(full.records.length);
    expect(new Set(full.records.map((r) => r.check)).size).toBe(full.records.length);
  });
});

describe('the core checks', () => {
  test('observe the stored and the processed index, and refuse an index with no item', () => {
    const { observed } = runCoreChecks();
    for (const k of coreChecks()) expect(observed[k.check]).toEqual(k.expected);
  });

  test('each fault changes the observation of each of its core checks', () => {
    const { faults } = runCoreChecks();
    expect(undetected(coreChecks(), faults, FAULT_BODIES)).toEqual([]);
    // The table without the item, and the cell of the next row, each read another value.
    expect(runCoreBody('value.active.processed-formula', 'absent')).toMatchObject({
      value: { kind: 'empty' },
      problem: 'shared-string-out-of-range',
    });
    expect(runCoreBody('item.active.stored', 'elsewhere')).toEqual({
      item: 'one',
      builds: 1,
      visits: 3,
    });
  });

  test('a second sheet index changes the work even when the formula text stays the same', () => {
    const sample = 'content.active.bound';
    const expected = { text: '=LET(net,B1,net+2)', same: true, builds: 1, cells: 3 };
    expect(runCoreBody(sample, null)).toEqual(expected);
    expect(runCoreBody(sample, 'walk')).toEqual({ ...expected, builds: 2, cells: 6 });
    expect(runCoreBody(sample, 'elsewhere')?.text).toBe('=IF(REGEXTEST("_xlfn.F","F"),7,0)');
  });

  test('an unknown body observes nothing', () => {
    expect(runCoreBody('value.active.unknown', null)).toBeUndefined();
    expect(runCoreBody('other.active.stored', null)).toBeUndefined();
  });
});

describe('bindRows', () => {
  test('the input identifies edit arguments independently of the expected result', () => {
    const row = passing().find((r) => r.check.body === 'dispose.disposed.after')!;
    const digest = (check: TextCheck) =>
      bindRows(head(), [{ ...row, check }], ALL).records[0]!.inputDigest;
    const original = digest(row.check);
    expect(digest({ ...row.check, expected: {} })).toBe(original);
    for (const args of [
      { ...row.check.args, draft: '=MIN(' },
      { ...row.check.args, retry: 'zz' },
    ])
      expect(digest({ ...row.check, args })).not.toBe(original);
  });
  test('every check passing verifies every subject', () => {
    const { records, errors } = bindRows(head(), passing(), ALL);
    expect(errors).toEqual([]);
    expect(records).toHaveLength(textChecks().length);
  });

  test('a subject that the inventory lacks or changed gets an error and no record', () => {
    const base = head();
    const dialog = subject('dialog-react');
    const lacking = { ...base, consumers: base.consumers.filter((c) => c.id !== dialog.id) };
    const out = bindRows(lacking, passing(), ALL);
    expect(out.errors).toContain('cell-text: missing subject dialog-react');
    expect(out.records.some((r) => r.subject.id === dialog.id)).toBe(false);
    const dispose = subject('dispose');
    const changed = {
      ...base,
      routes: base.routes.map((r) =>
        r.id === dispose.id ? { ...r, states: ['active' as const] } : r
      ),
    };
    expect(subjectDrift(changed).errors).toEqual(['cell-text: changed adapters or states dispose']);
    const bound = bindRows(changed, passing(), ALL);
    expect(bound.records.some((r) => r.subject.id === dispose.id)).toBe(false);
  });

  test('a missing observation fails its check and its subject', () => {
    const rows = passing().map((row) =>
      row.check.check === 'cell-text.vue.dispose.disposed.after'
        ? { ...row, actual: undefined }
        : row
    );
    const { records, errors } = bindRows(head(), rows, ALL);
    expect(errors).toContain('cell-text: unverified cell-text.vue.dispose.disposed.after');
    const record = records.find((r) => r.check === 'cell-text.vue.dispose.disposed.after')!;
    expect(record.actual).toBe('missing');
    const s = subject('dispose');
    const current = subjectsOf(head()).get(s.id)!;
    const mine = records.filter((r) => r.subject.id === s.id);
    expect(verify(current, mine).state).not.toBe('verified');
  });

  test('one outcome per state is not enough', () => {
    // Two checks with different outcomes are enough: the value keeps two positive checks.
    const rows = passing().filter((row) => row.check.body !== 'value.active.out-of-range');
    expect(bindRows(head(), rows, ALL).errors).toEqual([]);
    const only = passing().filter(
      (row) => row.check.subject !== 'item' || row.check.body === 'item.active.stored'
    );
    expect(bindRows(head(), only, ALL).errors).toContain(
      'cell-text: no other outcome for item core/active'
    );
  });

  test('adapter requirements apply only to the runtimes that ran', () => {
    const { errors } = bindRows(head(), passing(coreChecks()), ['core']);
    expect(errors).toEqual([]);
    expect(bindRows(head(), passing(coreChecks()), ALL).errors).toContain(
      'cell-text: missing dispose react/active'
    );
  });

  test('a duplicate check is refused', () => {
    const rows = passing();
    const { errors } = bindRows(head(), [...rows, rows[0]!], ALL);
    expect(errors).toContain('cell-text: duplicate record ' + rows[0]!.check.check);
  });
});

describe('the checks', () => {
  test('every subject has a positive and a control check in each required pair', () => {
    for (const s of TEXT_SUBJECTS)
      for (const a of s.adapters)
        for (const state of s.states) {
          const mine = textChecks().filter(
            (k) => k.subject === s.key && k.runtime === a && k.state === state
          );
          expect(new Set(mine.map((k) => k.role))).toEqual(new Set(['positive', 'control']));
          expect(new Set(mine.map((k) => outcomeCode(k.expected))).size).toBe(mine.length);
        }
  });

  test('a fault run with no observation detects nothing', () => {
    const check = coreChecks()[0]!;
    expect(detected(undefined, check.expected, check.controls.elsewhere)).toBe(false);
    expect(detected(null, check.expected, check.controls.elsewhere)).toBe(false);
    expect(detected(check.expected, check.expected, check.controls.elsewhere)).toBe(false);
    const none = { absent: {}, elsewhere: {}, walk: {}, inactive: {}, keep: {} };
    expect(undetected([check], none, FAULT_BODIES)).toEqual([
      'cell-text: undetected elsewhere fault ' + check.check,
      'cell-text: undetected walk fault ' + check.check,
    ]);
  });

  test('faults require the complete control response, independent of property order', () => {
    for (const check of textChecks())
      for (const fault of FAULTS) {
        if (!FAULT_BODIES[fault].includes(check.body)) continue;
        const control = check.controls[fault];
        expect(detected(control, check.expected, control)).toBe(true);
        for (const actual of [
          {},
          'wrong',
          Object.fromEntries(Object.entries(check.expected).reverse()),
          { ...control, extra: true },
        ])
          expect(detected(actual, check.expected, control)).toBe(false);
      }
  });

  test('every fault names checks that exist, in the core or in each host', () => {
    const bodies = new Set(textChecks().map((k) => k.body));
    for (const fault of FAULTS) {
      expect(FAULT_BODIES[fault].length).toBeGreaterThan(0);
      for (const body of FAULT_BODIES[fault]) expect(bodies.has(body)).toBe(true);
    }
    for (const host of HOSTS)
      for (const body of FAULT_BODIES.keep)
        expect(pageChecks(host).some((k) => k.body === body)).toBe(true);
  });
});

describe('readProbe', () => {
  const line = (observed: Record<string, unknown>, extra: Record<string, unknown> = {}) =>
    JSON.stringify({
      schema: 1,
      host: 'react',
      observed,
      faults: { absent: {}, elsewhere: {}, walk: {}, inactive: {}, keep: {} },
      ...extra,
    });

  test('reads only the fixed checks of its host', () => {
    const check = pageChecks('react')[0]!;
    const run = readProbe('react', 'noise\n' + line({ [check.check]: check.expected }));
    expect(run.errors).toEqual([]);
    expect(run.observed[check.check]).toEqual(check.expected);
  });

  test('rejects another shape, a failure, another host, and an unknown check', () => {
    expect(readProbe('react', 'not json').errors).toEqual([
      'cell-text: react probe output is not JSON',
    ]);
    expect(readProbe('react', JSON.stringify({ schema: 2 })).errors).toEqual([
      'cell-text: react probe output has another shape',
    ]);
    expect(readProbe('react', JSON.stringify({ schema: 1, error: 'probe-failed' })).errors).toEqual(
      ['cell-text: react probe failed']
    );
    expect(readProbe('vue', line({})).errors).toEqual([
      'cell-text: vue probe output has another shape',
    ]);
    expect(readProbe('react', line({}, { faults: { absent: {} } })).errors).toEqual([
      'cell-text: react probe output has another shape',
    ]);
    const vueCheck = pageChecks('vue')[0]!.check;
    const run = readProbe('react', line({ [vueCheck]: {} }));
    expect(run.errors).toEqual(['cell-text: react probe output has an unknown check']);
    expect(run.observed[vueCheck]).toBeUndefined();
  });
});
