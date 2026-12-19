import { beforeAll, expect, test } from 'bun:test';
import { join } from 'node:path';
import {
  buildInventory,
  compareCoverage,
  workingTree,
  type Inventory,
} from '../action-inventory/index.ts';
import { storeChecks } from '../action-store-evidence/store-checks.ts';
import type { ActionReport } from '../action/schema.ts';
import { catalog } from './catalog.ts';
import { currentEvidence } from './current.ts';
import { needsBrowser } from './coverage.ts';
import { options, profile } from './options.ts';
import { adapterRecordDifferences, recordDifferences } from './reviewed.ts';
import { collect } from './record.ts';

let head: Inventory;
let report: ActionReport;
const now = '2026-01-01';
const fixture = 'grid.500';

beforeAll(async () => {
  head = buildInventory(workingTree(join(import.meta.dir, '../../..')));
  report = await collect({
    fixture,
    cases: catalog(fixture),
    instrumentation: 'counters',
    samples: 1,
    warmup: 0,
    seed: 7,
    revision: 'worktree',
  });
}, 30_000);

test('a direct editor call cannot verify a key binding, toolbar or menu', () => {
  const { records, errors } = currentEvidence(head, report);
  expect(errors).toEqual([]);
  const result = compareCoverage({
    head,
    base: head,
    baseEvidence: records,
    evidence: records,
    now,
  });
  expect(result.verdict).toBe('pass');
  const verified = result.subjects.filter((s) => s.status === 'verified');
  expect(verified.filter((s) => s.kind === 'route').map((s) => s.id)).toEqual(
    ['enterValue', 'load', 'redo', 'select', 'snapshot', 'undo'].map(
      (s) => 'editor-api:XlsxEditorInstance#' + s
    )
  );
  expect(verified.filter((s) => s.kind === 'consumer').length).toBeGreaterThan(0);
  expect(records.every((r) => r.adapter === 'core')).toBe(true);
});

test('changing the generated input or losing a read assertion invalidates the comparison', () => {
  const { records } = currentEvidence(head, report);
  const changed = currentEvidence(head, { ...report, run: { ...report.run, seed: 8 } });
  const compare = (evidence: typeof records) =>
    compareCoverage({
      head,
      base: head,
      baseEvidence: records,
      evidence,
      now,
    }).findings.map((f) => f.code);
  expect(compare(changed.records)).toContain('changed-input');
  expect(compare(records.slice(1))).toContain('lost-check');
});

test('wrong cells fail their own store checks and literal values stay out of the report', () => {
  const store = storeChecks();
  const bad = store.map((s, i) => (i === 0 ? { ...s, actual: 'injected workbook text' } : s));
  const { records, errors } = currentEvidence(head, report, bad);
  expect(errors.length).toBeGreaterThan(0);
  expect(JSON.stringify({ records, errors })).not.toContain('injected workbook text');
  const comparison = compareCoverage({
    head,
    base: head,
    baseEvidence: [],
    evidence: records,
    now,
  });
  expect(comparison.findings.map((f) => f.code)).toContain('failed-outcome');
  expect(comparison.verdict).toBe('fail');
});

test('only the two controlled profiles can start browser processes', () => {
  expect(profile(['--profile', '--controlled', '--self-test', '--json'])).toEqual([
    'response',
    '--self-test',
    '--json',
  ]);
  expect(profile(['--builds', '--profile'])).toEqual(['builds']);
  expect(profile(['--work'])).toBeUndefined();
  for (const flags of [
    [],
    ['--controlled'],
    ['--self-test'],
    ['--unknown'],
    ['--builds', '--work'],
    ['--builds', '--json', '--json'],
  ])
    expect(() => profile(['--profile', ...flags])).toThrow();
});

test('the staged gate dispatches browser outcomes only when a binding needs them', () => {
  const staged = options(['--reads', '--staged']);
  const browser = options(['--coverage', '--browser', '--list']);
  const route = head.routes.find((r) => r.id === 'toolbar:font.bold')!;
  const before = { ...head, routes: head.routes.filter((r) => r !== route) };
  expect(needsBrowser(head, head, staged)).toBe(false);
  expect(needsBrowser(head, before, staged)).toBe(true);
  expect(needsBrowser(before, head, staged)).toBe(true);
  expect(
    needsBrowser(
      head,
      { ...before, routes: [...before.routes, { ...route, fingerprint: '0'.repeat(64) }] },
      staged
    )
  ).toBe(true);
  expect(needsBrowser(head, head, browser)).toBe(true);
});

test('a change to a page reader needs a browser and a server reader runs locally', () => {
  const staged = options(['--reads', '--staged']);
  for (const adapter of ['core', 'server', 'browser', 'react', 'vue'] as const) {
    const consumer = { ...head.consumers[0]!, adapters: [adapter] };
    const base = { ...head, consumers: [consumer] };
    const current = { ...head, consumers: [] };
    const page = !['core', 'server'].includes(adapter);
    expect(needsBrowser(base, current, staged)).toBe(page);
    expect(needsBrowser(current, base, staged)).toBe(page);
  }
});

test('a fast run checks the prior adapter records even when it cannot dispatch the cases', () => {
  const core = currentEvidence(head, report).records[0]!;
  const adapter = { ...core, adapter: 'react' as const };
  expect(adapterRecordDifferences([core, adapter], [adapter])).toEqual([]);
  expect(adapterRecordDifferences([adapter], [core])).toEqual(['Missing check ' + adapter.check]);
  expect(
    adapterRecordDifferences([adapter], [{ ...adapter, inputDigest: 'a'.repeat(64) }])
  ).toEqual(['Changed input ' + adapter.check]);
});

test('a stale, duplicated, changed or missing record cannot become the next baseline', () => {
  const [record] = currentEvidence(head, report).records;
  const ok = record!;
  expect(recordDifferences([ok], [ok])).toEqual([]);
  for (const records of [
    [],
    [ok, ok],
    [{ ...ok, expected: 'refused' }],
    [{ ...ok, actual: 'wrong' }],
    [{ ...ok, fingerprint: '0'.repeat(64) }],
    [{ ...ok, inputDigest: 'a'.repeat(64) }],
  ]) {
    expect(recordDifferences(records, [ok]).length).toBeGreaterThan(0);
    expect(recordDifferences([ok], records).length).toBeGreaterThan(0);
  }
});
