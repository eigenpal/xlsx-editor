import { beforeAll, expect, test } from 'bun:test';
import { resolve } from 'node:path';
import type { Inventory } from '../../action-inventory';
import { diskInventory } from '../table-ops/disk-inventory';
import { inspect, runChecks, runProbe } from './index';

let head: Inventory;
beforeAll(() => {
  head = diskInventory(resolve(import.meta.dir, '../../../..'));
}, 30_000);

test('the non-browser pass cannot claim any dialog outcomes', () => {
  expect(runChecks(head, false)).toEqual({ records: [], errors: [] });
});

for (const host of ['react', 'vue'] as const) {
  test(
    host + ' distinguishes pending array followers and literals before and after close',
    () => {
      const data = runProbe(host);
      if (!Array.isArray(data)) throw Error('missing dialog trial');
      const result = inspect(head, host, data);
      expect(result.errors).toEqual([]);
      expect(result.records).toHaveLength(32);
      expect(new Set(result.records.map((r) => r.subject.id)).size).toBe(4);
      expect(new Set(result.records.map((r) => r.inputDigest)).size).toBe(32);
      for (const state of ['active', 'inactive']) {
        const records = result.records.filter((r) => r.state === state);
        expect(records).toHaveLength(16);
        expect(records.every((r) => r.adapter === host && r.actual === r.expected)).toBe(true);
      }

      const reject = (candidate: unknown, inventory = head) => {
        const bad = inspect(inventory, host, candidate);
        expect(bad.errors.length).toBeGreaterThan(0);
        expect(bad.records).toEqual([]);
      };
      reject(undefined);
      reject(data.slice(1));
      reject([...data].reverse());
      reject(data, { ...head, consumers: [] });
      for (const fault of ['sample', 'reading', 'late', 'repeat'] as const) {
        const copy = structuredClone(data);
        const entry = copy[0];
        if (fault === 'sample') entry.opened.after.sample = false;
        if (fault === 'reading') entry.opened.hits.array = 0;
        if (fault === 'late') entry.closed.idle.preview = 1;
        if (fault === 'repeat') entry.repeated = entry.opened.hits;
        reject(copy);
      }
    },
    65_000
  );
}
