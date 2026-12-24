import { beforeAll, test, expect } from 'bun:test';
import { resolve } from 'node:path';
import type { Inventory } from '../../action-inventory/index.ts';
import { parseEvidence } from '../../action-inventory/index.ts';
import { diskInventory } from '../table-ops/disk-inventory.ts';
import { collect, bind, runChecks } from './index.ts';
import { siteId, sites, states } from './sites.ts';
import type { Probe } from './case.ts';

const ROOT = resolve(import.meta.dir, '../../../..');
let inventory: Inventory;
let probes: Probe[];
beforeAll(async () => {
  inventory = diskInventory(ROOT);
  probes = await collect();
}, 30_000);

test('every positive observation and each independent control matches its own fixed target', () => {
  expect(probes.length).toBe(36);
  for (const p of probes) {
    expect(p.actual).toStrictEqual(p.expected);
    expect(p.controls.length).toBe(2);
    for (const obs of p.controls) {
      expect(obs.actual).toStrictEqual(obs.expected);
      expect(obs.actual).not.toEqual(p.expected);
    }
  }
});

test('the inventory supplies all 15 callers and 18 required states with distinct outcomes', async () => {
  expect(inventory.complete).toBe(true);
  const a = bind(inventory, probes);
  expect(a.errors).toEqual([]);
  const b = await runChecks(inventory);
  expect(b).toEqual(a);
  expect(parseEvidence({ schema: 1, records: a.records })).toEqual({
    ok: true,
    records: a.records,
  });
  expect(new Set(a.records.map((r) => r.check)).size).toBe(36);
  expect(sites.length).toBe(15);
  expect(new Set(sites.map(siteId)).size).toBe(15);
  for (const site of sites)
    for (const state of states(site)) {
      const id = siteId(site);
      const rows = a.records.filter((r) => r.subject.id === id && r.state === state);
      expect(rows.length).toBe(2);
      expect(new Set(rows.map((r) => r.expected)).size).toBe(2);
      expect(new Set(rows.map((r) => r.inputDigest)).size).toBe(2);
      for (const row of rows) {
        expect(row.fingerprint).toBe(inventory.consumers.find((s) => s.id === id)!.fingerprint);
        expect(row.adapter).toBe('core');
        expect(row.actual).toBe(row.expected);
      }
    }
  expect(JSON.stringify(a.records)).not.toMatch(/12\.25|B1\*2|Carlito|"Items"/);
});

test('missing, duplicate, malformed and misbound probes yield no usable records', () => {
  const [first, ...rest] = probes;
  const stale = { ...first.controls[0], actual: first.expected };
  for (const mutated of [
    rest,
    [...probes, first],
    [{ ...first, actual: { wrong: true } }, ...rest],
    [{ ...first, controls: [] }, ...rest],
    [{ ...first, controls: [stale, first.controls[1]] }, ...rest],
    [{ ...first, books: [] }, ...rest],
    [{ ...first, variant: 'absent' }, ...rest],
  ]) {
    const result = bind(inventory, mutated);
    expect(result.errors.length).toBeGreaterThan(0);
    expect(result.records).toEqual([]);
  }
});

test('an omitted or changed consumer, extra owner state or incomplete inventory blocks the evidence', () => {
  const id = siteId('listen');
  const listen = inventory.consumers.find((c) => c.id === id)!;
  const without = inventory.consumers.filter((c) => c.id !== id);
  const variants: Inventory[] = [
    { ...inventory, complete: false },
    { ...inventory, consumers: without },
    { ...inventory, consumers: [...without, listen, listen] },
    { ...inventory, consumers: [...without, { ...listen, states: ['active'] }] },
    { ...inventory, consumers: [...without, { ...listen, adapters: ['vue'] }] },
    { ...inventory, consumers: [...without, { ...listen, kind: 'read' }] },
    { ...inventory, consumers: [...without, { ...listen, fingerprint: 'bad' }] },
  ];
  for (const tree of variants) {
    const result = bind(tree, probes);
    expect(result.errors.length).toBeGreaterThan(0);
    expect(result.records).toEqual([]);
  }
});

test('the open of an edit and the key after a refused entry each need their own checks', () => {
  const { records } = bind(inventory, probes);
  for (const [site, id, variants] of [
    [
      'begin',
      'consumer:packages/core/src/editor/cell-editing.ts#CellEditing.begin:store.sheetIndex:1',
      ['first', 'alternate'],
    ],
    [
      'held',
      'consumer:packages/core/src/editor/held-entry.ts#heldEntry:store.sheetIndex:1',
      ['kept', 'released'],
    ],
  ] as const) {
    const own = records.filter((r) => r.subject.id === id);
    expect(own.map((r) => r.check)).toEqual(
      variants.map((variant) => `connection-reads.${site}.active.${variant}`)
    );
    // The checks of one caller do not stand for the other caller.
    const without = bind(
      inventory,
      probes.filter((p) => p.site !== site)
    );
    expect(without.records).toEqual([]);
    expect(without.errors).toEqual([
      ...variants.map((v) => `connection-reads.${site}.active.${v}.missing-or-duplicate`),
      `connection-reads.${site}.active.no-contrast`,
    ]);
    // Neither do checks bound to a reader that moved.
    const moved = inventory.consumers.map((c) => (c.id === id ? { ...c, id: id + '-moved' } : c));
    const drifted = bind({ ...inventory, consumers: moved }, probes);
    expect(drifted.records).toEqual([]);
    expect(drifted.errors).toEqual([`connection-reads.${site}.drift`, 'connection-reads.unbound']);
  }
});
