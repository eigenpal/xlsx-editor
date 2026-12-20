// The block list of the derived masters and clear cells (`store/row-item-list.ts`, change
// `workbook-action-performance`, task 2.2). A patch equals a model list after seeded deltas,
// shares every block that no changed row touches, keeps no item of a changed row from before the
// edit, and counts what it copies. An edit of a row with formula masters copies the blocks of that
// row only: the work does not grow with the masters of other rows. A cell belongs to exactly one
// row element (`CT_Row`, ECMA-376 Part 1, 18.3.1.73).

import { describe, expect, test } from 'bun:test';
import { buildXlsx } from '../../../../../scripts/fixtures/builder.ts';
import { MAX_COLS } from '../cell-ref.ts';
import { readXlsx, xmlPartOf } from '../package/package.ts';
import { serializeXmlPart } from '../package-write/serialize.ts';
import type { Element } from '../package/tree.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import { arrayRangeCount, arrayFormulaIn } from '../store/cells.ts';
import { clearRangeBlocker } from '../store/clear-range.ts';
import { RowItemList, rowItemBlocksForTest } from '../store/row-item-list.ts';
import { workbookIndex } from '../workbook/workbook-index.ts';
import { workProbeTestRecorder } from '../work-probe.ts';
import type { RowDelta } from '../workbook/row-delta.ts';

/** A seeded generator (mulberry32): the same seed gives the same sequence on every machine. */
function random(seed: number): () => number {
  let a = seed >>> 0;
  return () => {
    a = (a + 0x6d2b79f5) >>> 0;
    let t = a;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

interface Item {
  readonly key: number;
  /** The revision that made the item: an item of a changed row must come from the new one. */
  readonly made: number;
  readonly odd: boolean;
}
const keyOf = (i: Item) => i.key;
const weigh = (i: Item) => (i.odd ? 1 : 0);

/** A delta that changes `rows` (1-based, ascending); the elements are never read here. */
const deltaOf = (rows: readonly number[], removed: ReadonlySet<number>): RowDelta => ({
  previous: undefined as never,
  previousSheetData: undefined as never,
  sheetData: undefined as never,
  changes: rows.map((row) => ({
    row,
    before: undefined,
    after: removed.has(row) ? undefined : ({ children: [] } as unknown as Element),
  })),
});

describe('the block list', () => {
  test('a patch equals a model list, shares untouched blocks and keeps no old item of a changed row', () => {
    for (const seed of [1, 2, 3, 4, 5, 6, 7, 8]) {
      const next = random(seed);
      let model: Item[] = [];
      for (let row = 0; row < 400; row += 1) {
        const n = next() < 0.5 ? 0 : Math.floor(next() * 4);
        const cols = new Set<number>();
        while (cols.size < n) cols.add(Math.floor(next() * 50));
        for (const col of [...cols].sort((a, b) => a - b))
          model.push({ key: row * MAX_COLS + col, made: 0, odd: next() < 0.3 });
      }
      let list = RowItemList.of(model, weigh);
      for (let step = 1; step <= 40; step += 1) {
        const rows = new Set<number>();
        const k = 1 + Math.floor(next() * 4);
        while (rows.size < k) rows.add(1 + Math.floor(next() * 420));
        const changed = [...rows].sort((a, b) => a - b);
        const removed = new Set(changed.filter(() => next() < 0.2));
        const fresh = new Map<number, Item[]>();
        for (const row of changed) {
          const n = removed.has(row) ? 0 : Math.floor(next() * 5);
          const cols = new Set<number>();
          while (cols.size < n) cols.add(Math.floor(next() * 50));
          fresh.set(
            row,
            [...cols]
              .sort((a, b) => a - b)
              .map((col) => ({ key: (row - 1) * MAX_COLS + col, made: step, odd: next() < 0.3 }))
          );
        }
        const before = rowItemBlocksForTest(list);
        const out = list.patch(
          keyOf,
          deltaOf(changed, removed),
          (row) => fresh.get(row + 1)!,
          weigh
        );
        if (!out) throw new Error('the patch refused');
        const inChanged = (key: number) => rows.has(Math.floor(key / MAX_COLS) + 1);
        model = [...model.filter((i) => !inChanged(i.key)), ...[...fresh.values()].flat()].sort(
          (a, b) => a.key - b.key
        );
        expect({ seed, step, items: [...out] }).toEqual({ seed, step, items: model });
        expect(out.length).toBe(model.length);
        expect(out.weight).toBe(model.filter((i) => i.odd).length);
        // No item of a changed row is from an earlier revision.
        for (const i of out) if (inChanged(i.key)) expect(i.made).toBe(step);
        // A block that holds no key of a changed row is the same array as before.
        const old = new Set(before);
        for (const block of rowItemBlocksForTest(out)) {
          expect(block.length).toBeGreaterThan(0);
          expect(block.length).toBeLessThanOrEqual(64);
          if (!block.some((i) => inChanged(i.key)) && old.has(block)) continue;
          if (old.has(block)) throw new Error('a shared block holds a changed row');
        }
        list = out;
      }
    }
  });

  test('a changed row with no item before or after keeps the same list, and a refusal refuses', () => {
    const list = RowItemList.of([{ key: 3, made: 0, odd: false }], weigh);
    const probe = workProbeTestRecorder();
    probe.reset();
    expect(list.patch(keyOf, deltaOf([5], new Set()), () => [], weigh)).toBe(list);
    expect(probe.snapshot().rowItemListCopies).toBe(0);
    expect(list.patch(keyOf, deltaOf([5], new Set()), () => undefined, weigh)).toBeUndefined();
    // An empty list gains its first items.
    const empty = RowItemList.of<Item>([], weigh);
    const one = empty.patch(
      keyOf,
      deltaOf([2], new Set()),
      () => [{ key: MAX_COLS, made: 1, odd: true }],
      weigh
    );
    expect([...one!]).toEqual([{ key: MAX_COLS, made: 1, odd: true }]);
    expect(one!.weight).toBe(1);
  });

  test('a changed row that no block holds is found by search, and copies nothing', () => {
    const probe = workProbeTestRecorder();
    for (const n of [32, 64, 129, 257, 1024]) {
      // Items in the even rows 2, 4, ... (0-based), two for each row.
      const items: Item[] = [];
      for (let i = 0; i < n; i += 1)
        for (const col of [0, 1])
          items.push({ key: 2 * (i + 1) * MAX_COLS + col, made: 0, odd: false });
      const list = RowItemList.of(items, weigh);
      const blocks = rowItemBlocksForTest(list).length;
      // Row 1 is before every item; an even row near the middle (an odd 0-based row) is between
      // two items of one block, or between two blocks; the last row is past every item.
      for (const row of [1, n + (n % 2 === 0 ? 2 : 1), 2 * n + 4]) {
        let keys = 0;
        let pushed = 0;
        const counted = (i: Item) => ((keys += 1), i.key);
        const push = Array.prototype.push;
        probe.reset();
        Array.prototype.push = function (this: unknown[], ...xs: unknown[]) {
          if (xs.some((x) => Array.isArray(x))) pushed += 1;
          return push.apply(this, xs);
        };
        let out;
        try {
          out = list.patch(counted, deltaOf([row], new Set()), () => [], weigh);
        } finally {
          Array.prototype.push = push;
        }
        expect({ n, row, same: out === list }).toEqual({ n, row, same: true });
        // No block reference was pushed into a new list, and the work probe counts no copy.
        expect({ n, row, pushed }).toEqual({ n, row, pushed: 0 });
        const w = probe.snapshot();
        expect(w.rowItemListCopies + w.rowItemReferencesCopied + w.rowItemsCopied).toBe(0);
        // A search of the blocks, then of the items of one block: never a scan of the blocks.
        expect(keys).toBeLessThanOrEqual(Math.ceil(Math.log2(blocks + 1)) + 8);
      }
      // The control: a row that holds items copies the list of references, and the detector
      // sees the copy.
      let pushed = 0;
      const push = Array.prototype.push;
      Array.prototype.push = function (this: unknown[], ...xs: unknown[]) {
        if (xs.some((x) => Array.isArray(x))) pushed += 1;
        return push.apply(this, xs);
      };
      try {
        list.patch(keyOf, deltaOf([3], new Set()), () => [], weigh);
      } finally {
        Array.prototype.push = push;
      }
      expect(pushed).toBe(blocks);
    }
  });

  test('a patch passes each changed row a bounded number of times, however many rows change', () => {
    // The most reads of the start of one changed row in a patch. Each changed row is pushed
    // once into the list of the patch; a getter on it counts the reads.
    const mostReads = (cols: number, n: number): number => {
      const keys = (row: number) => Array.from({ length: cols }, (_, i) => row * MAX_COLS + i);
      const list = RowItemList.of(Array.from({ length: n }, (_, row) => keys(row)).flat());
      const counts: number[] = [];
      const push = Array.prototype.push;
      Array.prototype.push = function (this: unknown[], ...xs: unknown[]) {
        for (const x of xs)
          if (x && typeof x === 'object' && 'lo' in x && 'hi' in x && 'added' in x) {
            const at = counts.length;
            const lo = (x as { lo: number }).lo;
            counts.push(0);
            Object.defineProperty(x, 'lo', { get: () => ((counts[at]! += 1), lo) });
          }
        return push.apply(this, xs);
      };
      let out: RowItemList<number> | undefined;
      try {
        out = list.patch(
          (k) => k,
          deltaOf(
            Array.from({ length: n }, (_, row) => row + 1),
            new Set()
          ),
          (row) => keys(row)
        );
      } finally {
        Array.prototype.push = push;
      }
      expect([...out!]).toEqual(Array.from({ length: n }, (_, row) => keys(row)).flat());
      expect(counts).toHaveLength(n);
      return Math.max(...counts);
    };
    // Every row changes. The reads of one row stay within its own block and the search, so the
    // most does not grow with the rows that follow it.
    for (const [cols, sizes] of [
      [1, [32, 256, 1024]],
      [32, [8, 64, 256]],
    ] as const) {
      const most = sizes.map((n) => mostReads(cols, n));
      expect({ cols, most: most.every((m) => m <= 2 * 64 + 8) }).toEqual({ cols, most: true });
      expect({ cols, flat: most[2]! <= most[0]! + 4 }).toEqual({ cols, flat: true });
    }
  });

  test('a shipped build keeps no count and no reader of the blocks', async () => {
    const build = async (shipping: boolean) => {
      const r = await Bun.build({
        entrypoints: [`${import.meta.dir}/../store/row-item-list.ts`],
        target: 'browser',
        format: 'esm',
        minify: { syntax: true, whitespace: false, identifiers: false },
        define: shipping ? { __XLSX_SHIPPING__: 'true' } : {},
      });
      if (!r.success) throw new Error('the build failed');
      return (await Promise.all(r.outputs.map((o) => o.text()))).join('\n');
    };
    const [shipped, development] = [await build(true), await build(false)];
    for (const pattern of [
      /\bwritten\s*(\+=|\+\+)|\+\+\s*written\b/,
      /\bblocksOf\s*=/,
      /countWork\(/,
    ]) {
      const name = String(pattern);
      expect({ name, shipped: pattern.test(shipped) }).toEqual({ name, shipped: false });
      expect({ name, development: pattern.test(development) }).toEqual({ name, development: true });
    }
    expect(/blocksForTest\s*\(\)\s*\{/.test(shipped)).toBe(false);
  }, 60_000);
});

describe('an edit of a row with formula masters', () => {
  /** `n` rows, each with an array master in A, a shared master in B over B:C, and a value in D. */
  const book = (n: number) => {
    let rows = '';
    for (let j = 1; j <= n; j += 1)
      rows +=
        `<row r="${j}"><c r="A${j}"><f t="array" ref="A${j}">E${j}+2</f><v>9</v></c>` +
        `<c r="B${j}"><f t="shared" si="${j}" ref="B${j}:C${j}">A${j}+1</f><v>10</v></c>` +
        `<c r="C${j}"><f t="shared" si="${j}"/><v>11</v></c><c r="D${j}"><v>5</v></c></row>`;
    const read = readXlsx(buildXlsx({ sheets: [{ name: 'S', rows }] }));
    if (!read.ok) throw new Error('the workbook did not read');
    return read.pkg;
  };

  test('copies the blocks of the edited row, not every master, and keeps each answer', () => {
    const probe = workProbeTestRecorder();
    const copied: number[] = [];
    for (const n of [64, 256, 1024]) {
      const store = new WorkbookDocumentStore(book(n));
      const part = () =>
        xmlPartOf(store.package, workbookIndex(store.package)!.sheets[0]!.partName)!;
      // Read the facts once, so the edit derives them.
      expect(clearRangeBlocker(part(), 'S', [0, 3, 0, 3])).toBeUndefined();
      expect(arrayRangeCount(part())).toEqual({ all: n, unreadable: 0 });
      probe.reset();
      expect(
        store.transact([
          { op: 'setCellValue', sheet: 'S', ref: 'D1', value: { type: 'number', value: 7 } },
        ]).ok
      ).toBe(true);
      expect(clearRangeBlocker(part(), 'S', [0, 3, 0, 3])).toBeUndefined();
      expect(arrayRangeCount(part())).toEqual({ all: n, unreadable: 0 });
      expect(arrayFormulaIn(part(), 0, 0, 0, 0)).toBe('A1');
      const w = probe.snapshot();
      expect(w.arrayRangesBuilds + w.masterCellsBuilds + w.blockedCellsBuilds).toBe(0);
      copied.push(w.rowItemsCopied);
      // The new list of references is the one copy that grows with the masters: one for each
      // block of 32, in the list of array masters (one for each row) and the list of master
      // cells (two for each row).
      expect(w.rowItemReferencesCopied).toBe(Math.ceil(n / 32) + Math.ceil((2 * n) / 32));
    }
    // The items copied do not grow with the rows: only the blocks of row 1.
    expect(new Set(copied).size).toBe(1);
    // One block of 32 in each of the two lists that row 1 is in, with its items (task 2.4).
    expect(copied[0]!).toBe(64);
  });

  test('an edit of a row above every master copies no list, and an edit of a master row does', () => {
    const probe = workProbeTestRecorder();
    for (const n of [32, 64, 129, 257]) {
      // Row 1 holds a value only; rows 2 to n + 1 hold the masters.
      let rows = '<row r="1"><c r="D1"><v>5</v></c></row>';
      for (let j = 2; j <= n + 1; j += 1)
        rows +=
          `<row r="${j}"><c r="A${j}"><f t="array" ref="A${j}">E${j}+2</f><v>9</v></c>` +
          `<c r="B${j}"><f t="shared" si="${j}" ref="B${j}:C${j}">A${j}+1</f><v>10</v></c>` +
          `<c r="C${j}"><f t="shared" si="${j}"/><v>11</v></c><c r="D${j}"><v>5</v></c></row>`;
      for (const ref of ['D1', 'D2']) {
        const read = readXlsx(buildXlsx({ sheets: [{ name: 'S', rows }] }));
        if (!read.ok) throw new Error('the workbook did not read');
        const store = new WorkbookDocumentStore(read.pkg);
        const part = () =>
          xmlPartOf(store.package, workbookIndex(store.package)!.sheets[0]!.partName)!;
        expect(clearRangeBlocker(part(), 'S', [0, 3, 0, 3])).toBeUndefined();
        expect(arrayRangeCount(part())).toEqual({ all: n, unreadable: 0 });
        // Each push of a block of masters into a new list: the copies themselves, seen
        // directly, apart from the work probe.
        let pushed = 0;
        const push = Array.prototype.push;
        probe.reset();
        Array.prototype.push = function (this: unknown[], ...xs: unknown[]) {
          for (const x of xs)
            if (Array.isArray(x) && x.length > 0 && typeof x[0] === 'object' && x[0] !== null) {
              const v = x[0] as object;
              if (('range' in v && 'unreadable' in v) || ('rowEl' in v && 'el' in v)) pushed += 1;
            }
          return push.apply(this, xs);
        };
        try {
          expect(
            store.transact([
              { op: 'setCellValue', sheet: 'S', ref, value: { type: 'number', value: 7 } },
            ]).ok
          ).toBe(true);
        } finally {
          Array.prototype.push = push;
        }
        expect(clearRangeBlocker(part(), 'S', [0, 3, 0, 3])).toBeUndefined();
        expect(arrayRangeCount(part())).toEqual({ all: n, unreadable: 0 });
        const w = probe.snapshot();
        const copies = w.rowItemListCopies + w.rowItemReferencesCopied + w.rowItemsCopied;
        if (ref === 'D1') {
          expect({ n, ref, pushed, copies }).toEqual({ n, ref, pushed: 0, copies: 0 });
        } else {
          // The control: the master row is copied, and both the detector and the probe see it.
          expect(pushed).toBeGreaterThan(0);
          expect(w.rowItemListCopies).toBe(2);
          expect(w.rowItemReferencesCopied).toBeGreaterThanOrEqual(pushed);
        }
      }
    }
  });

  test('the masters of the edited row hold its new row element', () => {
    const store = new WorkbookDocumentStore(book(40));
    const part = () => xmlPartOf(store.package, workbookIndex(store.package)!.sheets[0]!.partName)!;
    expect(clearRangeBlocker(part(), 'S', [0, 1, 0, 1])).toBeUndefined();
    store.transact([
      { op: 'setCellValue', sheet: 'S', ref: 'D1', value: { type: 'number', value: 7 } },
    ]);
    // Clearing B1 unshares its master: the clear reads the master entry and its row element,
    // which must be the row of the current revision, so the result equals a cold read.
    const warm = store.transact([{ op: 'clearValues', sheet: 'S', ref: 'B1' }]);
    expect(warm.ok).toBe(true);
    // The same edits with no warm read: every fact is built in full at the clear.
    const cold = new WorkbookDocumentStore(book(40));
    cold.transact([
      { op: 'setCellValue', sheet: 'S', ref: 'D1', value: { type: 'number', value: 7 } },
    ]);
    expect(cold.transact([{ op: 'clearValues', sheet: 'S', ref: 'B1' }]).ok).toBe(true);
    const xml = (s: WorkbookDocumentStore) =>
      serializeXmlPart(xmlPartOf(s.package, workbookIndex(s.package)!.sheets[0]!.partName)!);
    expect(xml(store)).toBe(xml(cold));
  });
});
