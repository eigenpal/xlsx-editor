// The table evidence (change `workbook-table-editing`, tasks 1.1 and 1.2, work check
// `table.preview`): every table consumer site has verified checks with different results, the
// checks are exactly the table consumers of the inventory, and the work counters refuse the
// documented fault of the preview, a scan of every record for a header cell. The workbooks are
// the small catalog fixture `table-preview` and changed copies of it.

import { afterEach, beforeAll, describe, expect, test } from 'bun:test';
import { join } from 'node:path';
import { buildInventory } from '../action-inventory/inventory.ts';
import { workingTree } from '../action-inventory/source-tree.ts';
import type { ConsumerSite } from '../action-inventory/types.ts';
import {
  tablePreview,
  tablePreviewTestFaults,
} from '../../../packages/core/src/cascade/table-preview.ts';
import { sheetTables } from '../../../packages/core/src/store/workbook/table-index.ts';
import type { StoreCase } from './check-case.ts';
import { STORE_CASES, storeChecks, verifyStoreChecks, type StoreCheck } from './store-checks.ts';
import { previewFacts, TABLE_CASES, TABLE_CONSUMERS } from './table-checks.ts';

const ROOT = join(import.meta.dir, '../../..');
const IDS = Object.keys(TABLE_CONSUMERS);
const SITES = new Set(IDS.map((id) => id.slice('consumer:'.length).split(':')[0]!));

let records: StoreCheck[];
let consumers: readonly ConsumerSite[];

beforeAll(() => {
  records = storeChecks(TABLE_CASES);
  consumers = buildInventory(workingTree(ROOT)).consumers;
});

afterEach(() => tablePreviewTestFaults({ scanHeaders: false }));

const caseOf = (check: string) => TABLE_CASES.find((k) => k.check === check)!;
const rerun = (check: string, run: StoreCase['run']) =>
  storeChecks([{ ...caseOf(check), run }])[0]!;

describe('table evidence', () => {
  test('every table site has verified checks, its calls and two different results', () => {
    expect(verifyStoreChecks(records, IDS)).toEqual([]);
    for (const id of IDS) {
      const mine = records.filter((r) => r.id === id);
      expect(new Set(mine.map((r) => r.expected)).size).toBeGreaterThanOrEqual(2);
      // Different results, not only different counters.
      const results = new Set(mine.map((r) => r.expected.split(';')[0]));
      expect(results.size).toBeGreaterThanOrEqual(2);
    }
  });

  test('the covered IDs are exactly the store consumers at the table sites', () => {
    const current = consumers
      .filter((c) => c.owner === 'store' && SITES.has(c.site))
      .map((c) => c.id)
      .sort();
    expect([...IDS].sort()).toEqual(current);
    for (const c of consumers.filter((x) => IDS.includes(x.id))) {
      expect(c.adapters).toEqual(['core']);
      expect(c.states).toEqual(['active']);
    }
  });

  test('the store checks run the table checks, and each run starts with cold caches', () => {
    for (const k of TABLE_CASES) expect(STORE_CASES).toContain(k);
    expect(storeChecks(TABLE_CASES)).toEqual(records);
    const all = storeChecks();
    expect(all.filter((r) => r.check.startsWith('table.'))).toEqual(records);
    expect(verifyStoreChecks(all)).toEqual([]);
  });
});

describe('the table checks refuse', () => {
  const check = 'table.preview.items.cold-warm';

  test('the documented fault: a scan of every record for each header cell', () => {
    const fault = rerun(check, (pkgs, call) => {
      tablePreviewTestFaults({ scanHeaders: true });
      return caseOf(check).run(pkgs, call);
    });
    expect(fault.actual).not.toBe(fault.expected);
    // The result is the same: only the work shows the scan. A header cell of `A1:D1` and
    // `F1:G1` costs its place in the record order (1 + 2 + 3 + 4 and 5 + 6), not one lookup.
    const pinned = (code: string) => code.split(';').filter((p) => !p.startsWith('result='));
    expect(fault.actual.split(';')[0]).toBe(fault.expected.split(';')[0]);
    expect(pinned(fault.actual)).toContain('table.cellLookups=90');
    expect(pinned(fault.expected)).toContain('table.cellLookups=60');
    expect(verifyStoreChecks([fault], [fault.id])).toContain(
      `${fault.id} ${check}: outcome is not verified`
    );
  });

  test('a preview of another sheet', () => {
    const r = rerun(check, ([pkg], call) => {
      const preview = call('tablePreview', tablePreview);
      return [preview(pkg!, 'Log', [0, 0, 5, 6]), true];
    });
    expect(r.actual).not.toBe(r.expected);
  });

  test('the expected result without the warm call', () => {
    const k = 'table.index.sheet-tables.cold-warm';
    const r = rerun(k, ([pkg], call) => {
      call('sheetTables', sheetTables)(pkg!, '/xl/worksheets/sheet1.xml');
      return caseOf(k).expected.result;
    });
    // The work shows one build of `Items`, no reuse, and no build of `Log`.
    expect(r.actual.split(';')[0]).toBe(r.expected.split(';')[0]);
    expect(r.actual).not.toBe(r.expected);
    expect(r.actual).toContain('table.partChecks=0');
    expect(r.actual).toContain('table.sheetBuilds=1');
  });
});

describe('the input digest covers the executed calls', () => {
  test('another viewport with the same result changes the digest only', () => {
    const k = 'table.preview.changed-caption';
    const before = records.find((r) => r.check === k)!;
    // Column E is in no table, so the preview is the same.
    const after = rerun(k, ([pkg], call) =>
      previewFacts(call('tablePreview', tablePreview)(pkg!, 'Items', [0, 0, 0, 4]))
    );
    expect(after.actual).toBe(after.expected);
    expect(after.expected).toBe(before.expected);
    expect(after.inputDigest).not.toBe(before.inputDigest);
  });
});
