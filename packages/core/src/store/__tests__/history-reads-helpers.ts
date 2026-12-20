// The tree reads of the history charge (`history-pairs.test.ts`). Each list of the package after
// an edit and of its inverse is behind a proxy that counts the items that a read takes. The test
// runs these cases in place, where the work probe counts the slots, and in bundles built with
// and without `__XLSX_SHIPPING__`, where the probes are dead code: the charge reads the same
// items in both, and the probe counts each item that it reads. No `bun:test` import, so that
// the module bundles alone.
//
// The content, by ECMA-376 Part 1: `x:row` (`CT_Row`, 18.3.1.73) and `x:c` (`CT_Cell`,
// 18.3.1.4), with a formula `x:f` (`CT_CellFormula`, 18.3.1.40) and a value `x:v` (18.3.1.96).

import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { readXlsx, type PackagePart, type XlsxPackage } from '../package/package.ts';
import type { Element, Node } from '../package/tree.ts';
import { inverseCharge } from '../store/history-charge.ts';
import { applyOps, type HistoryOp, type WorkbookOp } from '../store/ops.ts';
import { workProbeTestRecorder } from '../work-probe.ts';

const probe = workProbeTestRecorder();

/** What one charge read: tree items, counted nodes and slots, and its charges. */
export interface ChargeReads {
  readonly name: string;
  readonly reads: number;
  readonly nodes: number;
  readonly slots: number;
  readonly charge: unknown;
  readonly original: { readonly nodes: number; readonly slots: number; readonly charge: unknown };
}

/** The column letters of the 1-based column `index`. */
const col = (index: number): string => {
  let s = '';
  for (let i = index; i > 0; i = Math.floor((i - 1) / 26))
    s = String.fromCharCode(65 + ((i - 1) % 26)) + s;
  return s;
};

const number = (ref: string, value: number): WorkbookOp => ({
  op: 'setCellValue',
  sheet: 'S',
  ref,
  value: { type: 'number', value },
});

/** A case: the rows of sheet S and the ops of one edit. */
interface ReadCase {
  readonly name: string;
  readonly rows: string;
  readonly ops: readonly WorkbookOp[];
}

/** A row 1 of `width` numbers. */
const wide = (width: number): string =>
  row(
    1,
    Array.from({ length: width }, (_, j) => c(`${col(j + 1)}1`, j + 1))
  );

/** The cases: cells of a row by width, a row whose new revision has no new cell, wide rows. */
export function readCases(): ReadCase[] {
  const cases: ReadCase[] = [];
  for (const width of [1, 2, 3, 5, 8, 9, 16, 32, 512])
    for (const refs of [['A1'], ['B1'], ['A1', 'B1']]) {
      if (refs.length > width || (refs[0] === 'B1' && width < 2)) continue;
      cases.push({
        name: `${refs.join('+')} of ${width}`,
        rows: wide(width),
        ops: refs.map((ref, i) => number(ref, 99 + i)),
      });
    }
  cases.push({
    name: 'all of 8',
    rows: wide(8),
    ops: Array.from({ length: 8 }, (_, j) => number(`${col(j + 1)}1`, 99 + j)),
  });
  cases.push({
    name: 'row with no new cell',
    rows:
      row(1, [c('A1', 1)]) +
      row(2, [c('A2', 2), c('B2', 4, { f: 'A2*2' }), c('C2', 3, { f: 'A2+1' })]),
    ops: [{ op: 'clearValues', sheet: 'S', ref: 'B2:C2' }],
  });
  for (const width of [12, 128])
    cases.push({
      name: `row delete above two rows of ${width}`,
      rows: [1, 2, 3]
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
        .join(''),
      ops: [{ op: 'deleteRows', sheet: 'S', start: 1, count: 1 }],
    });
  return cases;
}

/**
 * The reads of the full charge and of the undo walk only (`undoOnly`) for each case, on the
 * second charge of the proxied package: the first one makes its sheet index.
 */
export function observeReads(): ChargeReads[] {
  const out: ChargeReads[] = [];
  for (const { name, rows, ops } of readCases()) {
    const read = readXlsx(buildXlsx({ sheets: [{ name: 'S', rows }] }));
    if (!read.ok) throw new Error(`${name}: the workbook did not read`);
    const done = applyOps(read.pkg, ops);
    if (!done.ok) throw new Error(`${name}: ${done.rejection.detail}`);
    const view = counted(done.pkg, done.inverse);
    for (const undoOnly of [false, true]) {
      const charge = (input: { pkg: XlsxPackage; inverse: readonly HistoryOp[] }) =>
        undoOnly
          ? inverseCharge(input.inverse, input.pkg, {}, true)
          : inverseCharge(input.inverse, input.pkg);
      charge(done);
      probe.reset();
      const original = charge(done);
      const counts = probe.snapshot();
      charge(view);
      view.zero();
      probe.reset();
      const result = charge(view);
      const work = probe.snapshot();
      out.push({
        name: undoOnly ? `${name}, undo only` : name,
        reads: view.reads(),
        nodes: work.historyChargeNodes,
        slots: work.historyChargeSlots,
        charge: result,
        original: {
          charge: original,
          nodes: counts.historyChargeNodes,
          slots: counts.historyChargeSlots,
        },
      });
    }
  }
  return out;
}

/** `pkg` and `inverse` with each list of their XML trees behind a proxy that counts reads. */
function counted(pkg: XlsxPackage, inverse: readonly HistoryOp[]) {
  let reads = 0;
  const lists = new WeakMap<object, object>();
  const nodes = new WeakMap<object, Node>();
  // Distinct row or cell elements can share a child list. Use its original identity
  // before wrapping its members, or the observer itself changes the retained bytes.
  const list = <T>(items: readonly T[], wrap?: (item: T) => T): readonly T[] => {
    const known = lists.get(items);
    if (known) return known as readonly T[];
    const proxy = new Proxy(wrap ? items.map(wrap) : items, {
      get(target, key, receiver) {
        if (typeof key === 'string' && /^\d+$/.test(key) && Number(key) < target.length) reads += 1;
        return Reflect.get(target, key, receiver);
      },
    });
    lists.set(items, proxy);
    return proxy;
  };
  const node = (x: Node): Node => {
    if (x.type !== 'element') return x;
    const known = nodes.get(x);
    if (known) return known;
    const copy: Element = { ...x, attrs: list(x.attrs), children: list(x.children, node) };
    nodes.set(x, copy);
    return copy;
  };
  const element = (x: Element): Element => node(x) as Element;
  const part = (p: PackagePart): PackagePart =>
    p.kind === 'xml' ? { ...p, xml: { ...p.xml, root: element(p.xml.root) } } : p;
  const parts = new Map([...pkg.parts].map(([name, p]) => [name, part(p)]));
  const ops = inverse.map((op): HistoryOp => {
    if (op.op === 'restoreRow') return op.node ? { ...op, node: element(op.node) } : op;
    if (op.op === 'restoreParts')
      return { ...op, parts: op.parts.map((r) => (r.part ? { ...r, part: part(r.part) } : r)) };
    return op;
  });
  return {
    pkg: { ...pkg, parts },
    inverse: ops,
    reads: () => reads,
    zero: () => {
      reads = 0;
    },
  };
}
