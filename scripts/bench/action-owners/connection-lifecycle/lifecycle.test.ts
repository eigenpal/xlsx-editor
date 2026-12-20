import { beforeAll, expect, test } from 'bun:test';
import { parseEvidence, subjectsOf, type Inventory } from '../../action-inventory/index.ts';
import { ROOT } from '../supervisor/harness.ts';
import { diskInventory } from '../table-ops/disk-inventory.ts';
import { SITES, observe } from './common.ts';
import { collect, drift, runChecks, type Checked } from './index.ts';

let head: Inventory;
let result: Checked;
beforeAll(async () => {
  head = diskInventory(ROOT);
  result = await runChecks(head);
}, 60000);

test('the inventory requires 26 combinations across eight subjects', () => {
  expect(head.complete).toBe(true);
  expect(drift(head, head)).toEqual([]);
  expect(result.errors.filter((e) => !e.startsWith('outcome.'))).toEqual([]);
  expect(parseEvidence({ schema: 1, records: result.records }).ok).toBe(true);
  const subjects = subjectsOf(head);
  const required = Object.values(SITES).flatMap((s) =>
    s.adapters.flatMap((a) => s.states.map((t) => [s.id, a, t].join('|')))
  );
  const cases = result.records.filter((r) => r.check.includes('.release.'));
  expect(required).toHaveLength(26);
  expect(cases.map((r) => [r.subject.id, r.adapter, r.state].join('|')).sort()).toEqual(
    required.sort()
  );
  expect(cases.filter((r) => r.actual !== r.expected)).toEqual([]);
  for (const r of result.records)
    expect(r.fingerprint).toBe(subjects.get(r.subject.id)!.fingerprint);
  expect(new Set(result.records.map((r) => r.check)).size).toBe(result.records.length);
  expect(new Set(result.records.map((r) => r.inputDigest)).size).toBe(result.records.length);
  expect(result.records).toHaveLength(44);
});

test('missing subjects, incomplete source and wrong fingerprints cannot supply evidence', () => {
  expect(drift({ ...head, complete: false }, head)).toContain('incomplete');
  expect(
    drift({ ...head, consumers: head.consumers.filter((s) => s.id !== SITES.listener.id) }, head)
  ).toContain('drift.listener');
  const changed: Inventory = {
    ...head,
    routes: head.routes.map((s) =>
      s.id === SITES.editor.id ? { ...s, fingerprint: '0'.repeat(64) } : s
    ),
  };
  expect(drift(changed, head)).toContain('drift.editor');
});

test('an omitted state, duplicate or missed control fails the recorder', () => {
  const o = observe('bridge', 'core', 'active', { reads: 1 }, { reads: 1 });
  const broken = collect(
    head,
    [
      {
        observations: [o, o],
        controls: [{ site: 'bridge', adapter: 'core', fault: 'late', detected: false }],
      },
    ],
    false
  );
  expect(broken.errors).toContain('case.bridge');
  expect(broken.errors).toContain('control.bridge.core.late');
  expect(broken.errors).toContain('missing-control.bridge.core.ignore-close');
  expect(broken.errors).toContain('missing.connection-lifecycle.core.bridge.queued.disposed');
  expect(broken.errors).toContain('missing.connection-lifecycle.core.bridge.release.disposed');
});

test('all additional disposal races must be quiet', () => {
  expect(result.errors).toEqual([]);
});
