// The pairs of old and new children that the history charge compares, and the work of the
// undo, redo and undo of many row copies (change `workbook-action-performance`, task 4.3). A
// short list of members is scanned in a copy, not in a set (`history-pairs.ts`): the pairs and
// the counted reads equal those of the map rule, on both sides of the short limit. The charge
// reads each item of a tree list once for each slot that it counts, the keys of every child are
// always mapped, and a name queue is found with map reads only. An immediate undo or redo reuses
// the charge of the commit (`history-reuse.test.ts`), and each other moved entry reads the undo
// walk only (`inverseCharge` with `undoOnly`), with the undo charge of the full charge. The 3000
// shared masters case keeps its charges, exactly.
//
// The content, by ECMA-376 Part 1: `x:row` (`CT_Row`, 18.3.1.73), `x:c` (`CT_Cell`, 18.3.1.4),
// its formula `x:f` (`CT_CellFormula`, 18.3.1.40) and its value `x:v` (18.3.1.96).

import { describe, expect, test } from 'bun:test';
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { readXlsx, xmlPartOf } from '../package/package.ts';
import type { Element, Node } from '../package/tree.ts';
import { serializeXmlPart } from '../package-write/serialize.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import { historyTestRecorder, inverseCharge } from '../store/history-charge.ts';
import { applyOps, type HistoryOp, type WorkbookOp } from '../store/ops.ts';
import {
  copyOf,
  freshOf,
  innerCopies,
  keysOf,
  queueOf,
  SHORT,
  takePairSlots,
} from '../store/history-pairs.ts';
import { workProbeTestRecorder } from '../work-probe.ts';
import { observeReads, type ChargeReads } from './history-reads-helpers.ts';

const probe = workProbeTestRecorder();
const history = historyTestRecorder();

/**
 * The pairs by the map rule, with the reads that it counts: each new child by the keys of what
 * it keeps (its child list, its first child and that child's list), then for two or more
 * unpaired old or new children of one name, by the keys of every child, then of every grandchild
 * of a row. A key that two new children hold names no copy.
 */
function mapRule(had: ReadonlySet<Node>, curs: readonly Node[], pending: readonly Element[]) {
  let slots = 0;
  const nameOf = (el: Element) => `${el.ns} ${el.local}`;
  const keysOf = (el: Element): object[] => {
    const first = el.children[0];
    if (!first) return [];
    slots += 1;
    return first.type === 'element' && first.children.length > 0
      ? [el.children, first, first.children]
      : [el.children, first];
  };
  const innerKeysOf = (el: Element): object[] => {
    slots += el.children.length;
    return el.children.flatMap<object>((k) =>
      k.type === 'element' && k.children.length > 0 ? [k, k.children] : [k]
    );
  };
  const deepKeysOf = (el: Element): object[] => {
    slots += el.children.length;
    const keys: object[] = [];
    for (const k of el.children) {
      if (k.type !== 'element') continue;
      slots += k.children.length;
      for (const g of k.children)
        keys.push(...(g.type === 'element' && g.children.length > 0 ? [g, g.children] : [g]));
    }
    return keys;
  };
  const hold = (map: Map<object, Element | null>, keys: object[], x: Element) => {
    for (const k of keys) {
      const other = map.get(k);
      if (other === undefined) map.set(k, x);
      else if (other !== x) map.set(k, null);
    }
  };
  const found = (map: Map<object, Element | null>, keys: object[], el: Element) => {
    for (const k of keys) {
      const x = map.get(k);
      if (x && nameOf(x) === nameOf(el)) return x;
    }
    return undefined;
  };
  slots += curs.length;
  const held = new Map<object, Element | null>();
  const named = new Map<string, Element[]>();
  for (const x of curs) {
    if (x.type !== 'element' || had.has(x)) continue;
    named.set(nameOf(x), [...(named.get(nameOf(x)) ?? []), x]);
    hold(held, keysOf(x), x);
  }
  const pairs = pending.map((el) => found(held, keysOf(el), el));
  const claimed = new Set(pairs);
  const olds = new Map<string, number>();
  pending.forEach((el, i) => {
    if (!pairs[i]) olds.set(nameOf(el), (olds.get(nameOf(el)) ?? 0) + 1);
  });
  const news = new Map<string, number>();
  for (const name of olds.keys())
    news.set(name, (named.get(name) ?? []).filter((x) => !claimed.has(x)).length);
  const keyMap = (keys: (el: Element) => object[]) => {
    const map = new Map<object, Element | null>();
    for (const items of named.values()) for (const x of items) hold(map, keys(x), x);
    return map;
  };
  let inner: Map<object, Element | null> | undefined;
  let deep: Map<object, Element | null> | undefined;
  pending.forEach((el, i) => {
    if (pairs[i] || el.children.length === 0) return;
    if (olds.get(nameOf(el))! < 2 && news.get(nameOf(el))! < 2) return;
    if (el.children.length > 1) {
      inner ??= keyMap(innerKeysOf);
      pairs[i] = found(inner, innerKeysOf(el), el);
      if (pairs[i]) return;
    }
    if (el.kind !== 'row') return;
    deep ??= keyMap(deepKeysOf);
    pairs[i] = found(deep, deepKeysOf(el), el);
  });
  return { pairs, slots };
}

describe('the pairs of old and new children', () => {
  test('short and long lists pair as the map rule does, with the same counted reads', () => {
    let seed = 5;
    const next = (n: number) => {
      seed = (Math.imul(seed, 1103515245) + 12345) >>> 0;
      return Math.floor((seed / 2 ** 32) * n);
    };
    let id = 0;
    const text = (): Node => ({ type: 'text', id: `t${(id += 1)}`, value: 'v' });
    const el = (local: string, children: readonly Node[], ns = 'x'): Element => ({
      type: 'element',
      id: `e${(id += 1)}`,
      kind: local === 'row' ? 'row' : 'generic',
      ns,
      local,
      nsDecls: [],
      attrs: [],
      children,
    });
    const names: [string, string][] = [
      ['x', 'c'],
      ['x', 'row'],
      ['y', 'c'],
      ['x', 'v'],
    ];
    let sizes = 0;
    for (let run = 0; run < 400; run += 1) {
      // Content that old and new children can share: a copy keeps some of it.
      const leaves = Array.from({ length: 6 }, () => el('v', [text()]));
      const lists = Array.from({ length: 4 }, () => [leaves[next(6)]!, el('f', [text()])]);
      const child = (): Node[] => {
        switch (next(5)) {
          case 0:
            return [];
          case 1:
            return lists[next(4)]!;
          case 2:
            return [leaves[next(6)]!];
          case 3:
            return [el('c', lists[next(4)]!), el('c', [leaves[next(6)]!])];
          default:
            return [text(), leaves[next(6)]!];
        }
      };
      const make = () => {
        const [ns, local] = names[next(names.length)]!;
        return el(local, child(), ns);
      };
      const pending = Array.from({ length: 1 + next(13) }, make);
      const kept = Array.from({ length: next(4) }, make);
      const curs: Node[] = [...kept, ...Array.from({ length: next(14) }, make)];
      if (next(3) === 0) curs.push(text());
      // Each old child that the new list holds too is no copy of a new one.
      const had = new Set<Node>(kept);
      const modulePairs = pending.map((p) => p as Element | undefined);
      takePairSlots();
      const news = curs.filter((x): x is Element => x.type === 'element' && !had.has(x));
      const fresh = freshOf(news, curs.length);
      for (let i = 0; i < pending.length; i += 1) modulePairs[i] = copyOf(fresh, pending[i]!);
      innerCopies(fresh, pending, modulePairs);
      const slots = takePairSlots();
      const expected = mapRule(had, curs, pending);
      expect({ run, pairs: modulePairs, slots }).toEqual({ run, ...expected });
      if (curs.length > SHORT || pending.length > SHORT) sizes += 1;
    }
    // Both sides of the short limit are read.
    expect(sizes).toBeGreaterThan(50);
    expect(sizes).toBeLessThan(350);
  });
});

describe('the charge of a row with no new cell', () => {
  test('the removed cells read no keys, and a read outside a charge is not counted', () => {
    // A clear removes the two formula cells of row 2 (`x:c`, CT_Cell, 18.3.1.4). The restored
    // row has no new cell, so nothing pairs and no key is read: the work probe counts the pass
    // over the new list, and not the keys of the removed cells, which the charge before the
    // short lists read (25 slots).
    const rows =
      row(1, [c('A1', 1)]) +
      row(2, [c('A2', 2), c('B2', 4, { f: 'A2*2' }), c('C2', 3, { f: 'A2+1' })]);
    const read = readXlsx(buildXlsx({ sheets: [{ name: 'S', rows }] }));
    if (!read.ok) throw new Error('read');
    const cleared = applyOps(read.pkg, [{ op: 'clearValues', sheet: 'S', ref: 'B2:C2' }]);
    if (!cleared.ok) throw new Error('clear');
    const charge = () => {
      probe.reset();
      const { undo } = inverseCharge(cleared.inverse, cleared.pkg, {});
      const work = probe.snapshot();
      return [undo, work.historyChargeNodes, work.historyChargeSlots];
    };
    expect(charge()).toEqual([3_150, 12, 19]);
    // A read of the pairs outside a charge, such as one by a test, is not counted in the next.
    const restored = cleared.inverse.find((o) => o.op === 'restoreRow' && o.node);
    if (restored?.op !== 'restoreRow' || !restored.node) throw new Error('row');
    expect(keysOf(restored.node).length).toBeGreaterThan(0);
    expect(charge()).toEqual([3_150, 12, 19]);
  });
});

describe('the reads of the charge', () => {
  /** The column letters of the 1-based column `index`. */
  const col = (index: number): string => {
    let s = '';
    for (let i = index; i > 0; i = Math.floor((i - 1) / 26))
      s = String.fromCharCode(65 + ((i - 1) % 26)) + s;
    return s;
  };

  test('each item of a tree list is read once for each counted slot', () => {
    // Each list of the tree is behind a proxy that counts the items that a read takes; the
    // charge reads its counted slots only (`history-reads-helpers.ts`).
    const seen = observeReads();
    expect(seen.length).toBeGreaterThan(50);
    for (const { name, reads, slots, charge, nodes, original } of seen) {
      expect({ name, nodes, slots, charge }).toEqual({ name, ...original });
      expect({ name, reads }).toEqual({ name, reads: slots });
    }
  });

  test('a shipped build reads the tree items that the work probe counts', async () => {
    // The package build defines `__XLSX_SHIPPING__` and minifies, so each probe is dead code.
    // Both bundles run the same cases: the charges and the tree reads are equal, and the probe
    // of the development bundle counts each read. A count that reads the tree for the probe
    // only, or a read that only recreates counted work, makes the reads differ.
    const dir = mkdtempSync(join(tmpdir(), 'history-reads-'));
    try {
      const run = async (shipping: boolean): Promise<ChargeReads[]> => {
        const built = await Bun.build({
          entrypoints: [join(import.meta.dir, 'history-reads-helpers.ts')],
          target: 'bun',
          format: 'esm',
          minify: true,
          outdir: join(dir, shipping ? 'shipped' : 'development'),
          ...(shipping ? { define: { __XLSX_SHIPPING__: 'true' } } : {}),
        });
        if (!built.success) throw new Error('the build failed');
        const text = await built.outputs[0]!.text();
        expect({ shipping, probe: text.includes('__XLSX_SHIPPING__') }).toEqual({
          shipping,
          probe: !shipping,
        });
        const mod = (await import(
          built.outputs[0]!.path
        )) as typeof import('./history-reads-helpers.ts');
        return mod.observeReads();
      };
      const [development, shipped] = [await run(false), await run(true)];
      expect(shipped.length).toBe(development.length);
      for (let i = 0; i < development.length; i += 1) {
        const dev = development[i]!;
        const ship = shipped[i]!;
        expect({ name: ship.name, charge: ship.charge }).toEqual({
          name: ship.name,
          charge: ship.original.charge,
        });
        expect({ name: dev.name, charge: dev.charge, nodes: dev.nodes, slots: dev.slots }).toEqual({
          name: dev.name,
          ...dev.original,
        });
        expect({ name: ship.name, reads: ship.reads, charge: ship.charge }).toEqual({
          name: dev.name,
          reads: dev.reads,
          charge: dev.charge,
        });
        expect({ name: dev.name, reads: dev.reads }).toEqual({ name: dev.name, reads: dev.slots });
        expect({ name: ship.name, slots: ship.slots }).toEqual({ name: ship.name, slots: 0 });
      }
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  }, 60_000);

  test('a wide row maps the keys of every child, and scans no long list', () => {
    // A delete of the top row of three renumbers two rows of `width` cells; each restored row
    // pairs with its copy by the keys of its children. The charges and slots are those of the
    // charge before the short lists, which mapped every key.
    for (const [width, undo, slots] of [
      [128, 86_525, 3_921],
      [512, 338_045, 15_441],
    ] as const) {
      const rows = [1, 2, 3]
        .map((r) =>
          r === 1
            ? row(1, [c('A1', 1)])
            : row(
                r,
                Array.from({ length: width }, (_, j) =>
                  j === width - 1 ? c(`${col(j + 1)}${r}`, 9 + r) : `<c r="${col(j + 1)}${r}"/>`
                )
              )
        )
        .join('');
      const read = readXlsx(buildXlsx({ sheets: [{ name: 'S', rows }] }));
      if (!read.ok) throw new Error('read');
      const done = applyOps(read.pkg, [{ op: 'deleteRows', sheet: 'S', start: 1, count: 1 }]);
      if (!done.ok) throw new Error('delete');
      // Each scan of a list longer than the short limit, by its length.
      let scanned = 0;
      const includes = Array.prototype.includes;
      let charge: number;
      probe.reset();
      try {
        Array.prototype.includes = function (this: unknown[], ...args: [unknown, number?]) {
          if (this.length > SHORT) scanned += this.length;
          return includes.apply(this, args);
        };
        charge = inverseCharge(done.inverse, done.pkg).undo;
      } finally {
        Array.prototype.includes = includes;
      }
      const work = probe.snapshot();
      expect({ width, charge, slots: work.historyChargeSlots, scanned }).toEqual({
        width,
        charge: undo,
        slots,
        scanned: 0,
      });
    }
  });

  test('one local name in many namespaces finds each queue with map reads only', () => {
    // Unknown content keeps any namespace. Each namespace is read a fixed number of times for
    // each element, however many namespaces share the local name.
    const n = 256;
    let reads = 0;
    const els = Array.from(
      { length: n },
      (_, i): Element =>
        new Proxy(
          {
            type: 'element',
            id: `n${i}`,
            kind: 'generic',
            ns: `urn:n${i}`,
            local: 'e',
            nsDecls: [],
            attrs: [],
            children: [],
          } satisfies Element,
          {
            get(target, key, receiver) {
              if (key === 'ns') reads += 1;
              return Reflect.get(target, key, receiver);
            },
          }
        )
    );
    const fresh = freshOf(els, n);
    const built = reads;
    reads = 0;
    for (const x of els) expect(queueOf(fresh, x)?.items[0]).toBe(x);
    expect(built).toBeLessThanOrEqual(4 * n);
    expect(reads).toBeLessThanOrEqual(3 * n);
  });
});

describe('the undo, redo and undo of many row copies', () => {
  test('the 3000 shared masters keep their charges and their work on each move', () => {
    const n = 3000;
    const rows: string[] = [];
    for (let r = 1; r <= n; r += 1)
      rows.push(
        row(r, [
          c(`A${r}`, r),
          `<c r="B${r}"><f t="shared" ref="B${r}:C${r}" si="${r}">A${r}*2</f><v>1</v></c>`,
          `<c r="C${r}"><f t="shared" si="${r}"/><v>1</v></c>`,
        ])
      );
    const read = readXlsx(buildXlsx({ sheets: [{ name: 'S', rows: rows.join('') }] }));
    if (!read.ok) throw new Error('the workbook did not read');
    const store = new WorkbookDocumentStore(read.pkg);
    const sheet = () => serializeXmlPart(xmlPartOf(store.package, '/xl/worksheets/sheet1.xml')!);
    const before = sheet();
    const move = (step: () => { ok: boolean }) => {
      probe.reset();
      expect(step().ok).toBe(true);
      const work = probe.snapshot();
      return [history.of(store).bytes, work.historyChargeNodes, work.historyChargeSlots];
    };
    // A new entry is charged in both directions. Its inverse restores each row once, so it holds
    // what the entry holds after a redo, and the charge reads it once. Each immediate move reuses
    // that charge and reads nothing.
    expect(
      move(() => store.transact([{ op: 'clearValues', sheet: 'S', ref: `B1:B${n}` }]))
    ).toEqual([8_807_780, 36_000, 177_000]);
    const cleared = sheet();
    expect(move(() => store.undo())).toEqual([2_794_773, 0, 0]);
    expect(sheet()).toBe(before);
    expect(move(() => store.redo())).toEqual([8_807_780, 0, 0]);
    expect(sheet()).toBe(cleared);
    expect(move(() => store.undo())).toEqual([2_794_773, 0, 0]);
    expect(sheet()).toBe(before);
    // After another edit and its undo, a moved entry reads the undo walk only: for each row, 4
    // nodes and 26 slots after an undo, and 8 nodes and 33 slots after a redo.
    expect(store.redo().ok).toBe(true);
    expect(
      store.transact([
        { op: 'setCellValue', sheet: 'S', ref: 'Z9999', value: { type: 'number', value: 1 } },
      ]).ok && store.undo().ok
    ).toBe(true);
    const other = history.of(store).bytes - 8_807_780;
    expect(move(() => store.undo())).toEqual([2_794_773 + other, 12_000, 78_000]);
    expect(sheet()).toBe(before);
    expect(move(() => store.redo())).toEqual([8_807_780 + other, 24_000, 99_000]);
    expect(sheet()).toBe(cleared);
  });
});

describe('the charge of a moved entry', () => {
  test('the undo walk alone gives the undo charge of the full charge, with less work', () => {
    let seed = 9;
    const next = (n: number) => {
      seed = (Math.imul(seed, 1103515245) + 12345) >>> 0;
      return Math.floor((seed / 2 ** 32) * n);
    };
    const opOf = (): WorkbookOp => {
      const top = 1 + next(6);
      switch (next(6)) {
        case 0:
          return { op: 'insertRows', sheet: 'S', start: top, count: 1 };
        case 1:
          return { op: 'deleteRows', sheet: 'S', start: top, count: 1 };
        case 2:
          return { op: 'clearValues', sheet: 'S', ref: `A${top}:C${top + next(3)}` };
        case 3:
          return { op: 'renameSheet', sheet: 'S', name: `S${1 + next(3)}` };
        default:
          return {
            op: 'setCellValue',
            sheet: 'S',
            ref: `B${top}`,
            value: next(2)
              ? { type: 'string', value: `t${next(9)}` }
              : { type: 'number', value: 7 },
          };
      }
    };
    const rows = Array.from({ length: 8 }, (_, i) =>
      row(i + 1, [
        c(`A${i + 1}`, i + 1),
        `<c r="B${i + 1}"><f t="shared" ref="B${i + 1}:C${i + 1}" si="${i}">A${i + 1}*2</f><v>1</v></c>`,
        `<c r="C${i + 1}"><f t="shared" si="${i}"/><v>1</v></c>`,
      ])
    ).join('');
    let moves = 0;
    for (let run = 0; run < 30; run += 1) {
      const read = readXlsx(buildXlsx({ sheets: [{ name: 'S', rows }] }));
      if (!read.ok) throw new Error('the workbook did not read');
      // The ops end at a rename: each op names the sheet S.
      const ops: WorkbookOp[] = [];
      while (ops.length < 3 && ops.at(-1)?.op !== 'renameSheet') ops.push(opOf());
      const done = applyOps(read.pkg, ops);
      if (!done.ok || done.pkg === read.pkg) continue;
      let pkg = done.pkg;
      let inverse: readonly HistoryOp[] = done.inverse;
      for (let step = 0; step < 3; step += 1) {
        const moved = applyOps(pkg, inverse, true);
        if (!moved.ok) throw new Error(moved.rejection.detail);
        probe.reset();
        const full = inverseCharge(moved.inverse, moved.pkg, { label: 'x' });
        const fullWork = probe.snapshot();
        probe.reset();
        const { undo } = inverseCharge(moved.inverse, moved.pkg, { label: 'x' }, true);
        const work = probe.snapshot();
        expect({ run, step, undo }).toEqual({ run, step, undo: full.undo });
        expect(work.historyChargeSlots).toBeLessThanOrEqual(fullWork.historyChargeSlots);
        expect(work.historyChargeNodes).toBeLessThanOrEqual(fullWork.historyChargeNodes);
        pkg = moved.pkg;
        inverse = moved.inverse;
        moves += 1;
      }
    }
    expect(moves).toBeGreaterThan(30);
  });
});
