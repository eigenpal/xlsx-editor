import { beforeAll, expect, test } from 'bun:test';
import { resolve } from 'node:path';
import type { Inventory } from '../../action-inventory/index.ts';
import { diskInventory } from '../table-ops/disk-inventory.ts';
import { bind, collect, type Probe } from './index.ts';
import { siteOf, sites } from './sites.ts';

const ROOT = resolve(import.meta.dir, '../../../..');
let inventory: Inventory;
let probes: Probe[];
beforeAll(async () => {
  inventory = diskInventory(ROOT);
  probes = await collect();
}, 30_000);

test('each case and each control gives its fixed answer', () => {
  expect(probes.length).toBe(2 * sites.length);
  for (const p of probes) {
    const at = [p.site, p.variant];
    expect([...at, p.actual]).toStrictEqual([...at, p.expected]);
    expect([...at, p.control.actual]).toStrictEqual([...at, p.control.expected]);
    expect(p.control.actual).not.toEqual(p.actual);
  }
});

test('the inventory holds each reader, and each reader has two distinct answers', () => {
  const { records, errors } = bind(inventory, probes);
  expect(errors).toEqual([]);
  for (const site of sites) {
    const rows = records.filter((r) => r.subject.id === siteOf(site).id);
    expect(rows.length).toBe(2);
    expect(new Set(rows.map((r) => r.expected)).size).toBe(2);
    expect(new Set(rows.map((r) => r.inputDigest)).size).toBe(2);
  }
});

test('a missing, repeated, or wrong probe, or a changed reader, gives no records', () => {
  const [first, ...rest] = probes as [Probe, ...Probe[]];
  for (const changed of [
    rest,
    [...probes, first],
    [{ ...first, actual: first.control.actual }, ...rest],
    [{ ...first, control: { expected: first.expected, actual: first.actual } }, ...rest],
    [{ ...first, control: { ...first.control, actual: first.actual } }, ...rest],
  ]) {
    const r = bind(inventory, changed);
    expect(r.errors.length).toBeGreaterThan(0);
    expect(r.records).toEqual([]);
  }
  const { id } = siteOf('shownRuns');
  const consumers = inventory.consumers.filter((c) => c.id !== id);
  for (const head of [
    { ...inventory, consumers },
    { ...inventory, complete: false },
  ])
    expect(bind(head, probes).records).toEqual([]);
});
