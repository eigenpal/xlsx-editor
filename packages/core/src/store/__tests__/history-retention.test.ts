// The history bound of the store (change `workbook-action-performance`, task 4.3). The history
// keeps at most 200 entries and `historyByteLimit` charged bytes of both stacks together. The
// charge of an entry is the weight of what its inverse ops hold and the package after it does not
// share (`history-charge.ts`). These checks cover the charge of shared and replaced content, the
// drop of the oldest entries, the refusal before mutation of an entry that cannot fit, the moves
// of undo and redo, which charge the moved entry again, and 200 large entries. The charge after
// each move, across entries and seeded sequences, is in `history-moves.test.ts`.
//
// The content, by ECMA-376 Part 1: `x:row` (`CT_Row`, 18.3.1.73) and `x:c` (`CT_Cell`,
// 18.3.1.4) in `x:sheetData` (`CT_SheetData`, 18.3.1.80), shared string items `x:si` (`CT_Rst`,
// 18.4.8) and `x:mergeCell` (`CT_MergeCell`, 18.3.1.54).

import { afterEach, describe, expect, test } from 'bun:test';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { readXlsx, xmlPartOf, type XlsxPackage } from '../package/package.ts';
import {
  HISTORY_BYTES_CONNECTED,
  HISTORY_BYTES_STANDALONE,
  WorkbookDocumentStore,
} from '../store/document-store.ts';
import type { WorkbookOp } from '../store/ops.ts';
import { applyOps } from '../store/ops.ts';
import { CHARGE_FACTOR, inverseCharge } from '../store/history-charge.ts';
import { sheetIndex } from '../workbook/sheet-index.ts';
import type { Element, Node } from '../package/tree.ts';
import { workProbeTestRecorder } from '../work-probe.ts';
import {
  block,
  boundOf,
  chargeOf,
  COLS,
  history,
  movesOf,
  sheetText,
  value,
  workbook,
} from './history-charge-helpers.ts';

const probe = workProbeTestRecorder();
afterEach(() => {
  history.limit(undefined);
  history.grow(0);
});

describe('the charge of a history entry', () => {
  test('charges what the entry replaced, not the content that it shares', () => {
    const pkg = workbook(50);
    const one = chargeOf(pkg, [value('A3', 1)]).charge;
    const ten = chargeOf(pkg, block(3, 1, 1)).charge;
    // One replaced cell of ten: far less than the whole row.
    expect(one).toBeLessThan(ten / 3);
    // Overlapping entries on the same row: each is charged for the cell that it replaced, so
    // three single-cell entries together cost about three cells, never three rows.
    let at = pkg;
    let sum = 0;
    for (const ref of ['A3', 'B3', 'C3']) {
      const r = chargeOf(at, [value(ref, 7)]);
      sum += r.charge;
      at = r.after;
    }
    expect(sum).toBeLessThan(ten / 2 + 3 * one);
    expect(sum).toBeGreaterThanOrEqual(3 * one * 0.9);
  });

  test('does not grow with the rows or the shared strings that an edit does not touch', () => {
    const small = chargeOf(workbook(20, 10), [value('A3', 'a new text')]).charge;
    const large = chargeOf(workbook(2000, 5000), [value('A3', 'a new text')]).charge;
    // An append to the shared string table is not restored by an undo, so it is not charged.
    expect(large).toBe(small);
    probe.reset();
    chargeOf(workbook(2000), [value('A3', 9)]);
    const nodes = probe.snapshot().historyChargeNodes;
    probe.reset();
    chargeOf(workbook(20), [value('A3', 9)]);
    expect(probe.snapshot().historyChargeNodes).toBe(nodes);
  });

  test('an op that holds the current row is charged for the op only', () => {
    const pkg = workbook(5);
    const current = sheetIndex(xmlPartOf(pkg, '/xl/worksheets/sheet1.xml')!).rows.get(2)!;
    const held = inverseCharge([{ op: 'restoreRow', sheet: 'S', row: 3, node: current }], pkg).undo;
    expect(held).toBeLessThan(200);
    // A copy shares every child and attribute: it is charged for one element and its list.
    const copy = { ...current, children: [...current.children] };
    const copied = inverseCharge([{ op: 'restoreRow', sheet: 'S', row: 3, node: copy }], pkg).undo;
    expect(copied - held).toBe(Math.ceil((112 + 32 + 8 * 10) * CHARGE_FACTOR));
    expect(
      inverseCharge([{ op: 'restoreRow', sheet: 'S', row: 4, node: current }], pkg).undo
    ).toBeGreaterThan(held * 5);
  });

  test('a format edit is charged for the attributes that it replaced, not the kept ones', () => {
    // The same cell, once with a cell type attribute (`t`, ST_CellType) and once without one. A
    // format edit replaces the style attribute only, so the kept `t` adds one list slot.
    const one = (cell: string) => {
      const read = readXlsx(
        buildXlsx({ sheets: [{ name: 'S', rows: row(1, [cell]) }], strings: ['s0'] })
      );
      if (!read.ok) throw new Error('the workbook did not read');
      return chargeOf(read.pkg, [
        { op: 'applyFormat', sheet: 'S', ref: 'A1', patch: { bold: true } },
      ]).charge;
    };
    const plain = one(c('A1', 5));
    const typed = one(c('A1', 0, { t: 's' }));
    expect(typed - plain).toBeGreaterThanOrEqual(0);
    expect(typed - plain).toBeLessThanOrEqual(Math.ceil(8 * CHARGE_FACTOR));
  });

  test('content that several ops hold is charged once, with work in what the entry holds', () => {
    // Writes that alternate between two sheets on row 1: each op holds its own copy of the row,
    // and the copies share most cells with each other, not with the row after the edit.
    const letter = (i: number) =>
      (i >= 26 ? COLS[Math.floor(i / 26) - 1] : '') + 'ABCDEFGHIJKLMNOPQRSTUVWXYZ'[i % 26];
    const measure = (n: number) => {
      const read = readXlsx(
        buildXlsx({
          sheets: ['S', 'T'].map((name) => ({
            name,
            rows: row(
              1,
              Array.from({ length: n }, (_, i) => c(`${letter(i)}1`, 20 + i))
            ),
          })),
        })
      );
      if (!read.ok) throw new Error('the workbook did not read');
      const ops: WorkbookOp[] = [];
      for (let i = 0; i < n; i += 1)
        for (const sheet of ['S', 'T'])
          ops.push({
            op: 'setCellValue',
            sheet,
            ref: `${letter(i)}1`,
            value: { type: 'number', value: i },
          });
      const r = applyOps(read.pkg, ops);
      if (!r.ok) throw new Error('refused');
      probe.reset();
      const charge = inverseCharge(r.inverse, r.pkg);
      const work = probe.snapshot();
      // An independent bound: every element that the inverse ops reach and the package after the
      // edit does not reach, once, with each of its lists and attributes charged whole.
      const seen = new Set<object>();
      const mark = (n: Node) => {
        if (seen.has(n)) return;
        seen.add(n);
        if (n.type === 'element') for (const k of n.children) mark(k);
      };
      for (const part of r.pkg.parts.values()) if (part.kind === 'xml') mark(part.xml.root);
      const text = (t: string) => 32 + 2 * t.length;
      const lists = (k: number) => 32 + 8 * k;
      let bound = lists(r.inverse.length);
      let refs = 0;
      const add = (n: Node | null) => {
        if (!n || seen.has(n)) return;
        seen.add(n);
        bound += text(n.id);
        if (n.type === 'text') {
          bound += 48 + text(n.value);
          return;
        }
        bound += 112 + lists(n.attrs.length) + lists(n.children.length) + lists(n.nsDecls.length);
        refs += n.attrs.length + n.children.length;
        for (const a of n.attrs) bound += 64 + text(a.value);
        for (const k of n.children) add(k);
      };
      for (const op of r.inverse) {
        bound += 64;
        if (op.op === 'restoreRow') add(op.node);
        else bound += 2 * JSON.stringify(op).length;
      }
      return { charge, work, bound: Math.ceil(bound * CHARGE_FACTOR), refs, pkg: read.pkg, ops };
    };
    const [small, large] = [measure(16), measure(64)];
    for (const m of [small, large]) {
      expect(m.charge.undo).toBeLessThanOrEqual(m.bound);
      // The walk reads each slot that the entry holds a small number of times.
      expect(m.work.historyChargeSlots).toBeLessThanOrEqual(6 * m.refs);
      // The undo and redo charges hold: the paste commits within its redo charge, and moves.
      const store = new WorkbookDocumentStore(m.pkg, {
        historyByteLimit: Math.max(m.charge.undo, m.charge.redo),
      });
      expect(store.transact(m.ops).ok).toBe(true);
      expect(store.undo().ok).toBe(true);
      expect(history.of(store).bytes).toBe(m.charge.redo);
      expect(store.redo().ok).toBe(true);
    }
    // The work grows with what the entries hold, never faster.
    const held = large.refs / small.refs;
    expect(large.work.historyChargeSlots / small.work.historyChargeSlots).toBeLessThanOrEqual(
      held * 1.2
    );
    expect(large.work.historyChargeNodes / small.work.historyChargeNodes).toBeLessThanOrEqual(
      held * 1.2
    );
  });

  test('the work of a charge counts each attribute and child that it reads', () => {
    // A write to row 1 and a merge in one entry: the charge copies the sheet data and reads the
    // row number of each row. Rows whose number follows six other attributes take more reads,
    // and the work probe counts each read: a proxy counts what the charge reads.
    const measure = (before: boolean) => {
      const extra =
        'hidden="0" customHeight="0" outlineLevel="0" collapsed="0" ph="0" thickBot="0"';
      const rows = Array.from({ length: 40 }, (_, i) => {
        const n = i + 1;
        if (n === 1) return row(1, [c('A1', 1)]);
        const attrs = before ? `${extra} r="${n}"` : `r="${n}" ${extra}`;
        return `<row ${attrs}>${c(`A${n}`, n)}</row>`;
      }).join('');
      const read = readXlsx(buildXlsx({ sheets: [{ name: 'S', rows }] }));
      if (!read.ok) throw new Error('the workbook did not read');
      const name = '/xl/worksheets/sheet1.xml';
      const part = read.pkg.parts.get(name);
      if (part?.kind !== 'xml') throw new Error('no sheet part');
      let reads = 0;
      const counted = <T extends object>(items: T): T =>
        new Proxy(items, {
          get(target, key, receiver) {
            if (typeof key === 'string' && /^\d+$/.test(key)) reads += 1;
            return Reflect.get(target, key, receiver) as unknown;
          },
        });
      const root: Element = {
        ...part.xml.root,
        children: part.xml.root.children.map((k) =>
          k.type !== 'element' || k.local !== 'sheetData'
            ? k
            : {
                ...k,
                children: k.children.map((r, i) =>
                  i === 0 || r.type !== 'element' ? r : { ...r, attrs: counted(r.attrs) }
                ),
              }
        ),
      };
      const pkg: XlsxPackage = {
        ...read.pkg,
        parts: new Map(read.pkg.parts).set(name, { ...part, xml: { ...part.xml, root } }),
      };
      const r = applyOps(pkg, [value('A1', 51), { op: 'mergeCells', sheet: 'S', ref: 'D1:E1' }]);
      if (!r.ok) throw new Error('refused');
      reads = 0;
      probe.reset();
      inverseCharge(r.inverse, r.pkg);
      return { reads, slots: probe.snapshot().historyChargeSlots };
    };
    const [after, before] = [measure(false), measure(true)];
    expect(before.reads).toBeGreaterThan(after.reads);
    expect(before.slots - after.slots).toBeGreaterThanOrEqual(before.reads - after.reads);
  });

  test('a row or column delete is charged for the cells that it numbers again, not their text', () => {
    // 32 cells of 1,000 characters of inline text after a first cell, down column A or across
    // row 1. A delete of the first row or column numbers each later cell again: the copies keep
    // the text, so the entry holds the old cells and rows, not the text below them.
    const text = 'x'.repeat(1000);
    const cell = (ref: string) => `<c r="${ref}" t="inlineStr"><is><t>${text}</t></is></c>`;
    const letter = (i: number) =>
      (i >= 26 ? 'ABCDEFGHIJKLMNOPQRSTUVWXYZ'[Math.floor(i / 26) - 1] : '') +
      'ABCDEFGHIJKLMNOPQRSTUVWXYZ'[i % 26];
    const down = Array.from({ length: 33 }, (_, i) =>
      row(i + 1, [i === 0 ? c('A1', 20) : cell(`A${i + 1}`)])
    ).join('');
    const across = row(
      1,
      Array.from({ length: 33 }, (_, i) => (i === 0 ? c('A1', 20) : cell(`${letter(i)}1`)))
    );
    for (const [rows, op] of [
      [down, 'deleteRows'],
      [across, 'deleteColumns'],
    ] as const) {
      const read = readXlsx(buildXlsx({ sheets: [{ name: 'S', rows }] }));
      if (!read.ok) throw new Error('the workbook did not read');
      const ops: WorkbookOp[] = [{ op, sheet: 'S', start: 1, count: 1 }];
      const r = applyOps(read.pkg, ops);
      if (!r.ok) throw new Error('refused');
      const { charge, redo, again } = chargeOf(read.pkg, ops);
      // The bound of each direction, from the entry that each move leaves.
      const undone = applyOps(r.pkg, r.inverse, true);
      if (!undone.ok) throw new Error('the undo was refused');
      const redone = applyOps(undone.pkg, undone.inverse, true);
      if (!redone.ok) throw new Error('the redo was refused');
      const bounds = [
        boundOf(r.inverse, r.pkg),
        boundOf(undone.inverse, undone.pkg),
        boundOf(redone.inverse, redone.pkg),
      ];
      expect({ op, within: [charge, redo, again].map((b, i) => b <= bounds[i]!) }).toEqual({
        op,
        within: [true, true, true],
      });
      expect(Math.max(charge, redo, again)).toBeLessThan(32 * 2 * text.length);
      movesOf(read.pkg, ops);
    }
  });

  test('a row delete pairs each renumbered row with its copy by an interior cell', () => {
    // Ten rows: row 1 holds a number; rows 2 to 10 hold an empty cell or a formula in A and C,
    // and inline text in B. A delete of row 1 numbers each later row again, so no first or last
    // cell names its copy: the kept text of B does. The text is not charged, so the charge and
    // the work do not grow with it, and the entry fits the independent bound. A clear of one
    // interior cell is the control: that text is charged once.
    const measure = (width: number, cell: (ref: string) => string, more: WorkbookOp[] = []) => {
      const rows = Array.from({ length: 10 }, (_, i) =>
        i === 0
          ? row(1, [c('A1', 1)])
          : row(i + 1, [
              cell(`A${i + 1}`),
              `<c r="B${i + 1}" t="inlineStr"><is><t>${'x'.repeat(width)}</t></is></c>`,
              cell(`C${i + 1}`),
            ])
      ).join('');
      const read = readXlsx(buildXlsx({ sheets: [{ name: 'S', rows }] }));
      if (!read.ok) throw new Error('the workbook did not read');
      const ops: WorkbookOp[] = [{ op: 'deleteRows', sheet: 'S', start: 1, count: 1 }, ...more];
      const r = applyOps(read.pkg, ops);
      if (!r.ok) throw new Error('refused');
      probe.reset();
      const charge = inverseCharge(r.inverse, r.pkg);
      const work = probe.snapshot();
      expect(charge.undo).toBeLessThanOrEqual(boundOf(r.inverse, r.pkg));
      movesOf(read.pkg, ops);
      return { charge, slots: work.historyChargeSlots, nodes: work.historyChargeNodes };
    };
    for (const cell of [
      (ref: string) => `<c r="${ref}"/>`,
      (ref: string) => c(ref, 0, { f: `B${ref.slice(1)}` }),
    ]) {
      expect(measure(1000, cell)).toEqual(measure(10, cell));
      // A control that does remove text: a clear of an interior cell after the delete. The
      // entry holds that text once, so 990 more characters charge 2 bytes each, times the factor.
      const clear: WorkbookOp[] = [{ op: 'clearValues', sheet: 'S', ref: 'B5' }];
      const grown = (width: number) =>
        measure(width, cell, clear).charge.undo - measure(width, cell).charge.undo;
      expect(Math.abs(grown(1000) - grown(10) - 2 * 990 * CHARGE_FACTOR)).toBeLessThanOrEqual(1);
    }
  });

  test('a row delete pairs each renumbered row with its copy by a stored formula result', () => {
    // Ten rows: row 1 holds a number; rows 2 to 10 hold a formula with a stored text result
    // (`t="str"`, `x:f` and `x:v` in `x:c`, CT_Cell, 18.3.1.4; `x:v`, 18.3.1.96) in A, or in A
    // and C. A delete of row 1 writes each formula again, so no cell and no child list of a cell
    // names its copy: the kept result does. The result is not charged, so the charge does not
    // grow with it, fits the independent bound after each move, and fits a limit only 2,048 bytes
    // above that bound. A clear of one result is the control: that result is charged once.
    const result = (ref: string, width: number) =>
      `<c r="${ref}" t="str"><f>IF(B${ref.slice(1)}="",REPT("x",1000),B${ref.slice(1)})</f>` +
      `<v>${'x'.repeat(width)}</v></c>`;
    const measure = (width: number, columns: string[], more: WorkbookOp[] = []) => {
      const rows = Array.from({ length: 10 }, (_, i) =>
        i === 0
          ? row(1, [c('A1', 1)])
          : row(
              i + 1,
              columns.map((k) => result(`${k}${i + 1}`, width))
            )
      ).join('');
      const read = readXlsx(buildXlsx({ sheets: [{ name: 'S', rows }] }));
      if (!read.ok) throw new Error('the workbook did not read');
      const ops: WorkbookOp[] = [{ op: 'deleteRows', sheet: 'S', start: 1, count: 1 }, ...more];
      const r = applyOps(read.pkg, ops);
      if (!r.ok) throw new Error('refused');
      const undone = applyOps(r.pkg, r.inverse, true);
      if (!undone.ok) throw new Error('the undo was refused');
      const redone = applyOps(undone.pkg, undone.inverse, true);
      if (!redone.ok) throw new Error('the redo was refused');
      const bounds = [
        boundOf(r.inverse, r.pkg),
        boundOf(undone.inverse, undone.pkg),
        boundOf(redone.inverse, redone.pkg),
      ];
      const charge = inverseCharge(r.inverse, r.pkg);
      expect({
        width,
        columns,
        within: [charge.undo, charge.redo, charge.again].map((b, i) => b <= bounds[i]!),
      }).toEqual({ width, columns, within: [true, true, true] });
      movesOf(read.pkg, ops);
      // A limit 2,048 bytes above the largest bound admits the entry, and its moves keep it.
      const store = new WorkbookDocumentStore(read.pkg, {
        historyByteLimit: Math.max(...bounds) + 2048,
      });
      expect(store.transact(ops).ok).toBe(true);
      for (const move of ['undo', 'redo', 'undo', 'redo'] as const)
        expect(store[move]().ok).toBe(true);
      expect(history.of(store).entries).toBe(1);
      return charge;
    };
    for (const columns of [['A'], ['A', 'C']]) {
      expect(measure(1000, columns)).toEqual(measure(10, columns));
      // A control that does remove a result: a clear of A5 after the delete. The entry holds that
      // result once, so 990 more characters charge 2 bytes each, times the factor.
      const clear: WorkbookOp[] = [{ op: 'clearValues', sheet: 'S', ref: 'A5' }];
      const grown = (width: number) =>
        measure(width, columns, clear).undo - measure(width, columns).undo;
      expect(Math.abs(grown(1000) - grown(10) - 2 * 990 * CHARGE_FACTOR)).toBeLessThanOrEqual(1);
    }
  });

  test('the work of a row delete counts each grandchild that the pairing reads', () => {
    // Rows of a stored formula result in A and C, after a number in A or with no number. With
    // the number, the first cell of each renumbered row names its copy. Without it, a delete of
    // row 1 writes every cell again, and only the children of the cells name the copies: the
    // charge reads the child list of each cell. A proxy counts the reads of the child lists of
    // the cells of the old rows, and the work probe counts at least as many more.
    const measure = (number: boolean) => {
      const result = (ref: string) =>
        `<c r="${ref}" t="str"><f>IF(B${ref.slice(1)}="","x",B${ref.slice(1)})</f>` +
        `<v>${ref}</v></c>`;
      const rows = Array.from({ length: 10 }, (_, i) => {
        const r = i + 1;
        return row(r, [...(number ? [c(`A${r}`, r)] : []), result(`C${r}`), result(`D${r}`)]);
      }).join('');
      const read = readXlsx(buildXlsx({ sheets: [{ name: 'S', rows }] }));
      if (!read.ok) throw new Error('the workbook did not read');
      const name = '/xl/worksheets/sheet1.xml';
      const part = read.pkg.parts.get(name);
      if (part?.kind !== 'xml') throw new Error('no sheet part');
      let reads = 0;
      const counted = <T extends object>(items: T): T =>
        new Proxy(items, {
          get(target, key, receiver) {
            if (typeof key === 'string' && /^\d+$/.test(key)) reads += 1;
            return Reflect.get(target, key, receiver) as unknown;
          },
        });
      const cells = (r: Node): Node =>
        r.type !== 'element'
          ? r
          : {
              ...r,
              children: r.children.map((k) =>
                k.type !== 'element' ? k : { ...k, children: counted(k.children) }
              ),
            };
      const root: Element = {
        ...part.xml.root,
        children: part.xml.root.children.map((k) =>
          k.type !== 'element' || k.local !== 'sheetData'
            ? k
            : { ...k, children: k.children.map(cells) }
        ),
      };
      const pkg: XlsxPackage = {
        ...read.pkg,
        parts: new Map(read.pkg.parts).set(name, { ...part, xml: { ...part.xml, root } }),
      };
      const r = applyOps(pkg, [{ op: 'deleteRows', sheet: 'S', start: 1, count: 1 }]);
      if (!r.ok) throw new Error('refused');
      reads = 0;
      probe.reset();
      inverseCharge(r.inverse, r.pkg);
      return { reads, slots: probe.snapshot().historyChargeSlots };
    };
    const [first, deep] = [measure(true), measure(false)];
    expect(deep.reads).toBeGreaterThan(first.reads);
    expect(deep.slots - first.slots).toBeGreaterThanOrEqual(deep.reads - first.reads);
  });

  test('the work of a row delete counts each child that the pairing reads', () => {
    // Rows of a cell in A, four text cells and a cell in E. With a number in A, the first cell
    // of each renumbered row names its copy; with empty cells in A and E, the interior cells
    // do, and the charge reads every cell of each row. A proxy counts the reads of the cell
    // lists of the old rows, and the work probe counts at least as many more.
    const measure = (empty: boolean) => {
      const text = (ref: string) => `<c r="${ref}" t="inlineStr"><is><t>${ref}</t></is></c>`;
      const rows = Array.from({ length: 10 }, (_, i) => {
        const r = i + 1;
        const edge = (ref: string) => (empty ? `<c r="${ref}"/>` : c(ref, r));
        return row(r, [
          edge(`A${r}`),
          ...['B', 'C', 'D'].map((k) => text(`${k}${r}`)),
          edge(`E${r}`),
        ]);
      }).join('');
      const read = readXlsx(buildXlsx({ sheets: [{ name: 'S', rows }] }));
      if (!read.ok) throw new Error('the workbook did not read');
      const name = '/xl/worksheets/sheet1.xml';
      const part = read.pkg.parts.get(name);
      if (part?.kind !== 'xml') throw new Error('no sheet part');
      let reads = 0;
      const counted = <T extends object>(items: T): T =>
        new Proxy(items, {
          get(target, key, receiver) {
            if (typeof key === 'string' && /^\d+$/.test(key)) reads += 1;
            return Reflect.get(target, key, receiver) as unknown;
          },
        });
      const root: Element = {
        ...part.xml.root,
        children: part.xml.root.children.map((k) =>
          k.type !== 'element' || k.local !== 'sheetData'
            ? k
            : {
                ...k,
                children: k.children.map((r) =>
                  r.type !== 'element' ? r : { ...r, children: counted(r.children) }
                ),
              }
        ),
      };
      const pkg: XlsxPackage = {
        ...read.pkg,
        parts: new Map(read.pkg.parts).set(name, { ...part, xml: { ...part.xml, root } }),
      };
      const r = applyOps(pkg, [{ op: 'deleteRows', sheet: 'S', start: 1, count: 1 }]);
      if (!r.ok) throw new Error('refused');
      reads = 0;
      probe.reset();
      inverseCharge(r.inverse, r.pkg);
      return { reads, slots: probe.snapshot().historyChargeSlots };
    };
    const [first, inner] = [measure(false), measure(true)];
    expect(inner.reads).toBeGreaterThan(first.reads);
    expect(inner.slots - first.slots).toBeGreaterThanOrEqual(inner.reads - first.reads);
  });

  test('a row insert pairs each old row with its own copy, never with a claimed one', () => {
    // Rows of a number, 200 characters of inline text and a number. An insert at row 3 numbers
    // rows 3 to 6 again, and a write replaces the text of the copy of row 4. Each old row pairs
    // with the copy that keeps its content first; a row that no copy keeps pairs with a copy
    // that no other row claimed. The charge is pinned: a pair with a claimed copy charges more.
    const text = 'y'.repeat(200);
    const rows = [1, 2, 3, 4, 5, 6]
      .map((r) =>
        row(r, [
          c(`A${r}`, r),
          `<c r="B${r}" t="inlineStr"><is><t>${text}${r}</t></is></c>`,
          c(`C${r}`, r * 2),
        ])
      )
      .join('');
    const read = readXlsx(
      buildXlsx({
        sheets: ['S', 'T'].map((name) => ({ name, dimension: 'A1:C2', rows })),
      })
    );
    if (!read.ok) throw new Error('the workbook did not read');
    const ops: WorkbookOp[] = [
      { op: 'insertRows', sheet: 'S', start: 3, count: 1 },
      value('B5', 723),
    ];
    const r = applyOps(read.pkg, ops);
    if (!r.ok) throw new Error('refused');
    const { charge, redo, again } = chargeOf(read.pkg, ops);
    expect(charge).toBeLessThanOrEqual(boundOf(r.inverse, r.pkg));
    expect([charge, redo, again]).toEqual([8645, 7775, 8645]);
  });

  test('a rename makes the sheet names again only for a later row restore', () => {
    // Renames of four sheets in a workbook of 4 or 100 other parts: no row restore follows, so
    // the charge copies no part list, and its work does not grow with the parts. A row write
    // before the renames copies the list once, and the work probe counts each part.
    const measure = (others: number, write: boolean) => {
      const read = readXlsx(
        buildXlsx({
          extraParts: Array.from({ length: others }, (_, i) => [
            `xl/other${i}.bin`,
            'application/octet-stream',
            new Uint8Array([1]),
          ]),
          sheets: Array.from({ length: 4 }, (_, i) => ({
            name: `S${i}`,
            rows: row(1, [c('A1', i)]),
          })),
        })
      );
      if (!read.ok) throw new Error('the workbook did not read');
      const renames = Array.from({ length: 4 }, (_, i): WorkbookOp => ({
        op: 'renameSheet',
        sheet: `S${i}`,
        name: `R${i}`,
      }));
      const ops: WorkbookOp[] = write
        ? [
            { op: 'setCellValue', sheet: 'S0', ref: 'A1', value: { type: 'number', value: 9 } },
            ...renames,
          ]
        : renames;
      const r = applyOps(read.pkg, ops);
      if (!r.ok) throw new Error('refused');
      probe.reset();
      inverseCharge(r.inverse, r.pkg);
      return { slots: probe.snapshot().historyChargeSlots, parts: r.pkg.parts.size };
    };
    expect(measure(100, false).slots).toBe(measure(4, false).slots);
    const [few, many] = [measure(4, true), measure(100, true)];
    expect(many.slots - few.slots).toBeGreaterThanOrEqual(many.parts - few.parts);
  });

  test('a merge keeps the cells: the earlier part is charged for its merge list only', () => {
    const pkg = workbook(400);
    const merge = chargeOf(pkg, [{ op: 'mergeCells', sheet: 'S', ref: 'L1:M2' }]).charge;
    expect(merge).toBeLessThan(chargeOf(pkg, [value('A3', 1)]).charge * 4);
  });

  test('a structural edit is charged for each row that it numbers again', () => {
    const insert = (rows: number) =>
      chargeOf(workbook(rows), [{ op: 'insertRows', sheet: 'S', start: 2, count: 1 }]).charge;
    const [a, b] = [insert(100), insert(400)];
    // Each later row and its cells get new elements, so the earlier ones are unique to history.
    expect(b / a).toBeGreaterThan(3.5);
    expect(b / a).toBeLessThan(4.5);
  });

  test('applies the factor of the measured calibration', () => {
    expect(CHARGE_FACTOR).toBe(1.25);
    expect(HISTORY_BYTES_STANDALONE).toBe(256 * 2 ** 20);
    expect(HISTORY_BYTES_CONNECTED).toBe(64 * 2 ** 20);
  });
});

describe('the history limits of a store', () => {
  test('the byte limit is a finite number above 0, and only an omitted one takes the default', () => {
    for (const bad of [
      0,
      -1,
      Number.NaN,
      Number.POSITIVE_INFINITY,
      '1' as unknown as number,
      null as unknown as number,
    ])
      expect(() => new WorkbookDocumentStore(workbook(2), { historyByteLimit: bad })).toThrow(
        RangeError
      );
    expect(() => new WorkbookDocumentStore(workbook(2), { historyByteLimit: 1 })).not.toThrow();
    expect(
      () => new WorkbookDocumentStore(workbook(2), { historyByteLimit: undefined })
    ).not.toThrow();
  });

  test('drops the oldest entries past the byte limit, and each kept entry undoes exactly', () => {
    const pkg = workbook(60);
    const each = chargeOf(pkg, block(1, 5, 1)).charge;
    const store = new WorkbookDocumentStore(pkg, { historyByteLimit: Math.floor(each * 4.5) });
    const states = [sheetText(store.package)];
    probe.reset();
    for (let i = 0; i < 10; i += 1) {
      expect(store.transact(block(1 + 5 * i, 5, i + 1)).ok).toBe(true);
      states.push(sheetText(store.package));
      const h = history.of(store);
      expect(h.bytes).toBeLessThanOrEqual(Math.floor(each * 4.5));
    }
    const h = history.of(store);
    expect(h.entries).toBe(4);
    expect(h.evicted).toBe(6);
    expect(probe.snapshot().historyEvictions).toBe(6);
    // The four newest entries undo, each to the state before it, and then nothing is left.
    for (let k = 9; k >= 6; k -= 1) {
      expect(store.undo().ok).toBe(true);
      expect(sheetText(store.package)).toBe(states[k]!);
    }
    expect(store.undo()).toMatchObject({ ok: false, rejection: { code: 'nothing-to-undo' } });
    // And redo walks forward again to the newest state.
    for (let k = 7; k <= 10; k += 1) {
      expect(store.redo().ok).toBe(true);
      expect(sheetText(store.package)).toBe(states[k]!);
    }
  });

  test('an entry whose charge passes the limit is refused before anything changes', () => {
    const pkg = workbook(30);
    const big = chargeOf(pkg, block(1, 10, 1)).charge;
    const store = new WorkbookDocumentStore(pkg, { historyByteLimit: big - 1 });
    expect(store.transact([value('A1', 5)]).ok).toBe(true);
    const before = { pkg: store.package, revision: store.revision, h: history.of(store) };
    let published = 0;
    store.subscribe(() => (published += 1));
    const refused = store.transact(block(1, 10, 1));
    expect(refused).toMatchObject({ ok: false, rejection: { code: 'history-limit' } });
    expect(store.package).toBe(before.pkg);
    expect(store.revision).toBe(before.revision);
    expect(history.of(store)).toEqual(before.h);
    expect(published).toBe(0);
    expect(store.canUndo).toBe(true);
    // A transaction prepared at an older revision is refused for its revision first.
    expect(store.transact(block(1, 10, 1), { baseRevision: before.revision - 1 })).toMatchObject({
      ok: false,
      rejection: { code: 'stale-revision' },
    });
    // A transaction outside the history keeps no entry, so it applies and clears the history.
    expect(store.transact(block(1, 10, 1), { recordsHistory: false }).ok).toBe(true);
    expect(store.canUndo).toBe(false);
    expect(history.of(store)).toMatchObject({ bytes: 0, entries: 0 });
  });

  test('an entry whose redo entry would pass the limit is refused before anything changes', () => {
    // A paste into empty rows: its undo entry holds no row, its redo entry holds the pasted rows.
    // The history could keep the undo entry, but an undo would then have no room for the redo
    // entry, and the step would block every older one. So the paste is refused.
    const pkg = workbook(5);
    const paste = block(20, 10, 1);
    const { charge: small, redo } = chargeOf(pkg, paste);
    expect(redo).toBeGreaterThan(small * 4);
    const store = new WorkbookDocumentStore(pkg, { historyByteLimit: small * 4 });
    expect(store.transact([value('A1', 5)]).ok).toBe(true);
    const state = { pkg: store.package, revision: store.revision, h: history.of(store) };
    const refused = store.transact(paste);
    expect(refused).toMatchObject({ ok: false, rejection: { code: 'history-limit' } });
    expect(store.package).toBe(state.pkg);
    expect(store.revision).toBe(state.revision);
    expect(history.of(store)).toEqual(state.h);
    // The earlier step still undoes and redoes.
    expect(store.undo().ok).toBe(true);
    expect(store.redo().ok).toBe(true);
    // With room for the redo entry, the paste commits, undoes and redoes.
    const roomy = new WorkbookDocumentStore(pkg, { historyByteLimit: redo });
    expect(roomy.transact(paste).ok).toBe(true);
    expect(roomy.undo().ok).toBe(true);
    expect(roomy.redo().ok).toBe(true);
  });

  test('the redo charge of an entry is the charge that it has after each move', () => {
    const pkg = workbook(30);
    const cases: WorkbookOp[][] = [
      [value('A3', 1)],
      block(3, 4, 2),
      block(40, 3, 3),
      [{ op: 'clearValues', sheet: 'S', ref: 'A5:J9' }],
      [{ op: 'applyFormat', sheet: 'S', ref: 'B2:C4', patch: { bold: true } }],
      [{ op: 'insertRows', sheet: 'S', start: 4, count: 2 }],
      [{ op: 'mergeCells', sheet: 'S', ref: 'L1:M2' }],
      // Two writes to one row in one transaction: the row is held twice.
      [value('A6', 8), value('B6', 9), value('A6', 10)],
    ];
    for (const ops of cases) {
      const { charge, again } = chargeOf(pkg, ops);
      // With no part restored both whole and by rows, a redo puts back what the entry held.
      expect({ ops, again }).toEqual({ ops, again: charge });
      movesOf(pkg, ops);
    }
  });

  test('the label and the selections of an entry are charged', () => {
    const ranges = Array.from({ length: 64 }, (_, i) => [i, 0, i, 10] as const);
    const selection = {
      sheet: 'S',
      range: ranges[0]!,
      active: { row: 0, col: 0 },
      anchor: { row: 0, col: 0 },
      focus: { row: 0, col: 5 },
      ranges,
      activeRange: 0,
    };
    const bytesOf = (options: Parameters<WorkbookDocumentStore['transact']>[1]) => {
      const store = new WorkbookDocumentStore(workbook(3));
      expect(store.transact([value('A1', 7)], options).ok).toBe(true);
      return history.of(store).bytes;
    };
    const bare = bytesOf({});
    const label = 'label.'.repeat(800);
    // A label is a string of two bytes for each code unit, and a selection is charged by its text.
    expect(bytesOf({ label }) - bare).toBeGreaterThanOrEqual(2 * label.length);
    expect(
      bytesOf({ selectionBefore: selection, selectionAfter: selection }) - bare
    ).toBeGreaterThanOrEqual(2 * 2 * JSON.stringify(selection).length);
    const store = new WorkbookDocumentStore(workbook(3), { historyByteLimit: 2000 });
    expect(
      store.transact([value('A1', 7)], {
        label,
        selectionBefore: selection,
        selectionAfter: selection,
      })
    ).toMatchObject({ ok: false, rejection: { code: 'history-limit' } });
    expect(store.canUndo).toBe(false);
  });

  test('a moved entry that grows drops the oldest undo entries, never the next redo', () => {
    const pkg = workbook(5);
    // The charge of the redo entry of a paste into empty rows, measured on a free store.
    const free = new WorkbookDocumentStore(pkg);
    expect(free.transact(block(20, 10, 1)).ok).toBe(true);
    const undoCharge = history.of(free).bytes;
    expect(free.undo().ok).toBe(true);
    const redoCharge = history.of(free).bytes;
    expect(redoCharge).toBeGreaterThan(undoCharge * 4);
    // Small entries first, then the paste: the undo grows the history past the limit.
    const store = new WorkbookDocumentStore(pkg, {
      historyByteLimit: redoCharge + Math.ceil(undoCharge * 1.5),
    });
    for (let i = 0; i < 3; i += 1) expect(store.transact([value(`A${i + 1}`, i)]).ok).toBe(true);
    const states = [sheetText(store.package)];
    expect(store.transact(block(20, 10, 1)).ok).toBe(true);
    const pasted = sheetText(store.package);
    expect(store.undo().ok).toBe(true);
    expect(sheetText(store.package)).toBe(states[0]!);
    const h = history.of(store);
    expect(h.bytes).toBeLessThanOrEqual(redoCharge + Math.ceil(undoCharge * 1.5));
    expect(h.evicted).toBeGreaterThan(0);
    // The next redo stays, and redoes the paste.
    expect(store.canRedo).toBe(true);
    expect(store.redo().ok).toBe(true);
    expect(sheetText(store.package)).toBe(pasted);
  });

  test('an undo that grows past the limit with no undo entry left drops the farthest redo', () => {
    // Three edits of filled cells, then undo of all: their entries move to the redo stack. The
    // last undo moves a paste into empty rows, whose redo entry holds the pasted rows.
    const pkg = workbook(5);
    const paste = block(20, 10, 1);
    const edits = [[value('A1', 11)], [value('A2', 12)], [value('A3', 13)]];
    const run = (limit?: number) => {
      const store = new WorkbookDocumentStore(pkg, limit ? { historyByteLimit: limit } : {});
      const states = [sheetText(store.package)];
      const totals: number[] = [];
      for (const ops of [paste, ...edits]) {
        expect(store.transact(ops).ok).toBe(true);
        states.push(sheetText(store.package));
        totals.push(history.of(store).bytes);
      }
      for (let k = 0; k < 4; k += 1) {
        expect(store.undo().ok).toBe(true);
        totals.push(history.of(store).bytes);
      }
      return { store, states, totals };
    };
    const free = run();
    const last = free.totals.at(-1)!;
    // Each total before the last undo fits a limit one byte below the last total.
    expect(Math.max(...free.totals.slice(0, -1))).toBeLessThan(last);
    const { store, states } = run(last - 1);
    expect(sheetText(store.package)).toBe(states[0]!);
    expect(history.of(store)).toMatchObject({ entries: 3, evicted: 1 });
    // The next redo is the paste, then the first two edits; the farthest redo, the third
    // edit, was dropped.
    for (let k = 1; k <= 3; k += 1) {
      expect(store.redo().ok).toBe(true);
      expect(sheetText(store.package)).toBe(states[k]!);
    }
    expect(store.canRedo).toBe(false);
  });

  test('both stacks are charged together through undo, redo and a new edit', () => {
    // A paste into empty rows grows on undo. A new edit after the undo drops the redo entry and
    // its charge, so the history holds the charge of the new edit only.
    const pkg = workbook(5);
    const edit = [value('A1', 3)];
    const fresh = new WorkbookDocumentStore(pkg);
    expect(fresh.transact(edit).ok).toBe(true);
    const only = history.of(fresh).bytes;
    const store = new WorkbookDocumentStore(pkg);
    expect(store.transact(block(20, 10, 1)).ok).toBe(true);
    const undoCharge = history.of(store).bytes;
    expect(store.undo().ok).toBe(true);
    const redoCharge = history.of(store).bytes;
    expect(redoCharge).toBeGreaterThan(undoCharge * 4);
    expect(store.redo().ok).toBe(true);
    expect(history.of(store).bytes).toBe(undoCharge);
    expect(store.undo().ok).toBe(true);
    expect(history.of(store).bytes).toBe(redoCharge);
    expect(store.transact(edit).ok).toBe(true);
    expect(history.of(store)).toMatchObject({ bytes: only, entries: 1 });
  });

  test('200 large entries stay within the limit, and every kept entry undoes exactly', () => {
    const pkg = workbook(400);
    const each = chargeOf(pkg, block(1, 10, 1)).charge;
    const limit = each * 60;
    const store = new WorkbookDocumentStore(pkg, { historyByteLimit: limit });
    const states: string[] = [];
    for (let i = 0; i < 200; i += 1) {
      states.push(sheetText(store.package));
      expect(store.transact(block(1 + ((i * 37) % 390), 10, i + 1)).ok).toBe(true);
      expect(history.of(store).bytes).toBeLessThanOrEqual(limit);
    }
    const h = history.of(store);
    expect(h.entries).toBeGreaterThan(40);
    expect(h.entries).toBeLessThanOrEqual(60);
    expect(h.evicted).toBe(200 - h.entries);
    // Only the text of the kept states is needed from here.
    const kept = states.slice(200 - h.entries);
    states.length = 0;
    for (let k = kept.length - 1; k >= 0; k -= 1) {
      expect(store.undo().ok).toBe(true);
      expect(sheetText(store.package)).toBe(kept[k]!);
    }
    expect(store.undo()).toMatchObject({ ok: false, rejection: { code: 'nothing-to-undo' } });
  }, 30_000);

  test('the entry limit stays 200 under the byte limit', () => {
    const store = new WorkbookDocumentStore(workbook(3));
    for (let i = 0; i < 205; i += 1) expect(store.transact([value('A1', i)]).ok).toBe(true);
    expect(history.of(store)).toMatchObject({ entries: 200, evicted: 5 });
  });
});
