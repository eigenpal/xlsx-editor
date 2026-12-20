/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
import { describe, expect, test } from 'bun:test';
import { formatCellRef, type WorkbookOp } from '@xlsx-editor.dev/core/store';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { capture, open } from '../../workbook-source/__tests__/fixtures';
import { openWriter } from '../../workbook-writer/writer';
import type { WriterCellEdit, WriterChange } from '../../workbook-writer/types';
import { GraphBudget } from '../budget';
import { RevisionGraph, type GraphRevision } from '../revision';
import type { Released } from '../committed-ops';

const num = (ref: string, value: number, sheet = 'Inputs'): WriterCellEdit => ({
  op: 'setCellValue',
  sheet,
  ref,
  value: { type: 'number', value },
});
const formula = (ref: string, text: string, sheet = 'Totals'): WriterCellEdit => ({
  op: 'setCellValue',
  sheet,
  ref,
  value: { type: 'formula', text },
});
const cross = () =>
  buildXlsx({
    calcPr: 'calcMode="manual"',
    sheets: [
      { name: 'Inputs', rows: row(1, [c('A1', 2)]) + row(2, [c('A2', 3)]) },
      {
        name: 'Totals',
        rows: row(1, [
          c('B1', 5, { f: 'SUM(Inputs!A1:A3)' }),
          c('C1', 10, { f: 'B1*2' }),
          c('D1', 49, { f: '7*7' }),
        ]),
      },
    ],
  });
function finish<T>(job: Generator<void, T>) {
  let it = job.next();
  while (!it.done) it = job.next();
  return it.value;
}
function names(frame: GraphRevision, ids = frame.invalidated) {
  return [...ids]
    .map((id) => {
      const ref = frame.index.formula(id).ref;
      return ref.sheet + '!' + formatCellRef(ref);
    })
    .sort();
}

function writer(bytes = cross(), initial = new GraphBudget()) {
  const start = openWriter(bytes, 17);
  if (!start.ok) throw Error(start.refusal);
  const w = start.writer;
  const graph = new RevisionGraph();
  const events: WriterChange[] = [];
  w.subscribe((change) => events.push(change));
  let seq = 0;
  const ready = finish(graph.synchronize(w.view()!, [], initial));
  graph.acknowledge(ready, ready.dirty);
  function edit(...ops: WriterCellEdit[]) {
    commit(ops);
  }
  function commit(input: WriterCellEdit[] | 'undo' | 'redo') {
    const baseRevision = w.revision;
    const prepare = w.prepare(
      typeof input === 'string'
        ? { kind: input, baseRevision }
        : { kind: 'edit', baseRevision, ops: input, selectionBefore: null, selectionAfter: null }
    );
    if (!prepare.ok) throw Error(JSON.stringify(prepare));
    const done = w.commit(prepare.ticket, { sequence: ++seq });
    if (!done.ok) throw Error(done.fault);
  }
  function update(budget = new GraphBudget()) {
    return finish(graph.synchronize(w.view()!, events.splice(0), budget));
  }
  return { graph, ready, w, edit, commit, events, update };
}

function direct(bytes = cross(), budget = new GraphBudget()) {
  const { store, snapshot } = open(bytes);
  const graph = new RevisionGraph();
  const events: Released[] = [];
  const view = (s = capture(store)) => ({
    revision: store.revision + 1,
    storeRevision: store.revision,
    snapshot: s,
  });
  const ready = finish(graph.synchronize(view(snapshot), [], new GraphBudget()));
  graph.acknowledge(ready, ready.dirty);
  store.subscribe((change) =>
    events.push({
      fromRevision: change.fromRevision + 1,
      toRevision: change.toRevision + 1,
      change,
    })
  );
  return (...ops: WorkbookOp[]) => {
    const done = store.transact(ops);
    if (!done.ok) throw Error(JSON.stringify(done));
    return finish(graph.synchronize(view(), events.splice(0), budget));
  };
}

describe('committed reader updates', () => {
  test('the first write to an empty range member reaches exact readers, then a new edge replaces the old', () => {
    const p = writer();
    const old = p.ready.index;
    p.edit(num('A3', 4, 'inputs'));
    const first = p.update();
    expect(first.index).toBe(old);
    expect(names(first)).toEqual(['Totals!B1', 'Totals!C1']);
    const d1 = first.index.at({ sheet: 'Totals', row: 0, col: 3 })!;
    const b1 = first.index.at({ sheet: 'Totals', row: 0, col: 1 })!;
    const c1 = first.index.at({ sheet: 'Totals', row: 0, col: 2 })!;
    const readers = new Set<number>();
    first.index.readers({ sheet: 'Inputs', row: 2, col: 0 }, new GraphBudget(), (id) =>
      readers.add(id)
    );
    // graph.invalidate checks identities even when a faulty report
    // preserves every work count. A3 reaches B1 directly, then C1.
    const accepted = (ids: ReadonlySet<number>, edges: ReadonlySet<number>) =>
      ids.size === 2 && ids.has(b1) && ids.has(c1) && edges.size === 1 && edges.has(b1);
    expect(accepted(first.invalidated, readers)).toBe(true);
    expect(accepted(new Set([b1, d1]), readers)).toBe(false);
    expect(accepted(first.invalidated, new Set([d1]))).toBe(false);
    expect(p.graph.acknowledge(p.ready, p.ready.invalidated)).toBe(false);
    p.graph.acknowledge(first, first.dirty);
    p.edit(formula('B1', 'Inputs!A2'));
    const next = p.update();
    expect(next.route).toBe('patch');
    expect(names(next)).toEqual(['Totals!B1', 'Totals!C1']);
    p.graph.acknowledge(next, next.dirty);
    p.edit(num('A1', 11));
    expect(names(p.update())).toEqual([]);
    p.edit(num('A2', 77));
    expect(names(p.update())).toEqual(['Totals!B1', 'Totals!C1']);
  });
  test('no-op and several committed revisions use one final set of bindings', () => {
    const p = writer();
    p.edit(num('A1', 2));
    expect(p.events).toHaveLength(0);
    expect(p.update()).toBe(p.ready);
    p.edit(formula('B1', 'Inputs!A1*2'));
    p.edit(formula('B1', 'Inputs!A2*3'));
    p.edit(num('A2', 4));
    const b = new GraphBudget();
    const next = p.update(b);
    expect(next.revision).toBe(20);
    expect(b.formulas).toBe(1);
    expect(names(next)).toEqual(['Totals!B1', 'Totals!C1']);
    p.edit(num('A1', 8));
    const pending = p.update();
    expect(names(pending)).toEqual([]);
    expect(names(pending, pending.dirty)).toEqual(['Totals!B1', 'Totals!C1']);
  });
  test('restoring the row invalidates every formula, including a different calculation', () => {
    const p = writer();
    p.edit(num('B1', 18, 'Totals'));
    const a = p.update();
    expect(a.index.size).toBe(2);
    expect(names(a)).toEqual(['Totals!C1']);
    expect(a.removed).toEqual([{ sheet: 'Totals', row: 0, col: 1 }]);
    p.commit('undo');
    const back = p.update();
    expect(names(back)).toEqual(['Totals!B1', 'Totals!C1', 'Totals!D1']);
    p.commit('redo');
    expect(names(p.update())).toEqual(['Totals!C1', 'Totals!D1']);
  });
  test('a removed master rebinds its shared children even outside the edit', () => {
    const rows =
      row(1, [c('A1', 1), '<c r="B1"><f t="shared" ref="B1:B2" si="7">A1*2</f><v>2</v></c>']) +
      row(2, [
        c('A2', 2),
        '<c r="B2"><f t="shared" si="07"/><v>4</v></c>',
        c('C2', 5, { f: 'B2+1' }),
      ]);
    const p = writer(buildXlsx({ sheets: [{ name: 'Inputs', rows }] }));
    p.edit(num('B1', 8));
    const current = p.update();
    expect(current.route).toBe('patch');
    expect(names(current)).toEqual(['Inputs!B2', 'Inputs!C2']);
    expect(current.inputs.source.cell('Inputs', 1, 1)).toMatchObject({
      kind: 'formula',
      text: 'A2*2',
      type: 'normal',
      stored: null,
    });
    p.commit('undo');
    const old = p.update();
    expect(names(old)).toEqual(['Inputs!B1', 'Inputs!B2', 'Inputs!C2']);
    expect(old.inputs.source.cell('Inputs', 1, 1)).toMatchObject({
      kind: 'formula',
      text: 'A2*2',
      type: 'shared',
      stored: null,
    });
    p.edit(num('A2', 12));
    expect(names(p.update())).toEqual(['Inputs!B2', 'Inputs!C2']);
  });
  test('clearing a large range visits sparse members, including a formula that disappears', () => {
    const step = direct();
    const first = step({ op: 'clearValues', sheet: 'Inputs', ref: 'A1:XFD1048576' });
    expect(first.route).toBe('patch');
    expect(names(first)).toEqual(['Totals!B1', 'Totals!C1']);
    const next = step({ op: 'clearValues', sheet: 'Totals', ref: 'B1:B1048576' });
    expect(names(next)).toEqual(['Totals!C1']);
    expect(next.index.size).toBe(2);
  });
  test('structure, an unrecognized table or filter change and a revision gap all rebuild', () => {
    const move = direct();
    const structural = move({ op: 'renameSheet', sheet: 'Inputs', name: 'Orders' });
    expect(structural.route).toBe('rebuild');
    expect(structural.index.size).toBe(3);
    for (const name of ['resizeTable', 'filterRows', 'missing']) {
      const p = writer();
      p.edit(num('A1', 11));
      if (name === 'missing') p.events.length = 0;
      else {
        const prev = p.events[0]!;
        p.events[0] = {
          ...prev,
          change: { ...prev.change, ops: [{ op: name, sheet: 'Inputs' } as unknown as WorkbookOp] },
        };
      }
      const frame = p.update();
      expect(frame.route).toBe('rebuild');
      expect(names(frame)).toEqual(['Totals!B1', 'Totals!C1', 'Totals!D1']);
    }
  });
  test('format and visibility readers invalidate their dependents but not independent arithmetic', () => {
    const rows = row(1, [
      c('A1', 5),
      c('B1', 3, { f: 'SUBTOTAL(109,A1:A3)' }),
      c('C1', 1, { f: 'CELL("format",A1)' }),
      c('D1', 3, { f: 'B1+1' }),
      c('E1', 10, { f: 'A1*2' }),
    ]);
    const step = direct(buildXlsx({ sheets: [{ name: 'Inputs', rows }] }));
    for (const op of [
      { op: 'setRowHeight', sheet: 'Inputs', first: 1, last: 1, height: 0 },
      { op: 'applyFormat', sheet: 'Inputs', ref: 'A1', patch: { bold: true } },
    ] as const) {
      const result = step(op);
      expect(result.route).toBe('patch');
      expect(names(result)).toEqual(
        op.op === 'setRowHeight' ? ['Inputs!B1', 'Inputs!D1'] : ['Inputs!C1']
      );
    }
  });
  test('a failed patch leaves no current index and a retry reads the final committed source', () => {
    const p = writer();
    p.edit(formula('B1', 'Inputs!A1+1'));
    expect(() => p.update(new GraphBudget({ codeUnits: 1 }))).toThrow('codeUnits');
    expect(p.graph.current).toBeUndefined();
    const after = p.update();
    expect(after.route).toBe('cold');
    expect(after.inputs.source.cell('Totals', 0, 1)).toMatchObject({
      kind: 'formula',
      text: 'Inputs!A1+1',
      stored: null,
    });
  });
  test('warm independent inputs share positions without sorting or rebinding unrelated cells', () => {
    const rows = Array.from({ length: 2000 }, (_, i) =>
      row(i + 1, [c('A' + (i + 1), i), c('B' + (i + 1), i * 2, { f: 'A' + (i + 1) + '*2' })])
    ).join('');
    const p = writer(buildXlsx({ sheets: [{ name: 'Inputs', rows }] }));
    for (let i = 0; i < 32; ++i) {
      const n = 1 + ((i * 101) % 2000);
      p.edit(num('A' + n, 9000 + i));
      const budget = new GraphBudget({ visits: 250 });
      const result = p.update(budget);
      expect(names(result)).toEqual(['Inputs!B' + n]);
      expect(result.index).toBe(p.ready.index);
      expect(result.snapshot.work().keysSorted).toBe(0);
      expect(budget.formulas).toBe(0);
      expect(result.inputs.source.cell('Inputs', n - 1, 0)).toEqual({
        kind: 'number',
        value: 9000 + i,
      });
    }
  });
});

describe('the owner and cost of a released update', () => {
  const base = (text = 'A1*2', extraSheets?: string) =>
    buildXlsx({
      sheets: [{ name: 'Inputs', rows: row(1, [c('A1', 2), c('B1', 4, { f: text }), c('C1', 4)]) }],
      ...(extraSheets ? { extraSheets } : {}),
    });
  test('neither a view nor a release can cross writers with equal revision numbers', () => {
    for (const foreignView of [true, false]) {
      const first = writer(base());
      const second = writer(base('A1*3'));
      first.edit(formula('B1', 'A1*5', 'Inputs'));
      second.edit(num('C1', 15));
      const next = finish(
        first.graph.synchronize(
          (foreignView ? second : first).w.view()!,
          second.events,
          new GraphBudget()
        )
      );
      expect(next.route).toBe('rebuild');
      expect(next.inputs.source.cell('Inputs', 0, 1)).toMatchObject({
        kind: 'formula',
        text: foreignView ? 'A1*3' : 'A1*5',
      });
      expect(names(next)).toEqual(['Inputs!B1']);
    }
  });
  test('every owner of a changed worksheet part loses its old proof', () => {
    const p = writer(base('A1*2', '<sheet name="Alias" sheetId="2" r:id="rId1"/>'));
    p.edit(formula('B1', 'A1*3', 'Inputs'));
    const next = p.update();
    expect(next.route).toBe('rebuild');
    expect(names(next)).toEqual(['Alias!B1', 'Inputs!B1']);
    expect(next.inputs.source.cell('Alias', 0, 1)).toMatchObject({ text: 'A1*3' });
  });
  test('a previously missing shared string changes a cell outside the edit', () => {
    const p = writer(
      buildXlsx({
        strings: ['old'],
        sheets: [
          {
            name: 'Inputs',
            rows: row(1, [
              c('A1', 1),
              '<c r="B1" t="s"><v>1</v></c>',
              c('C1', 3, { f: 'LEN(B1)' }),
            ]),
          },
        ],
      })
    );
    p.edit({
      op: 'setCellValue',
      sheet: 'Inputs',
      ref: 'A1',
      value: { type: 'string', value: 'new' },
    });
    const result = p.update();
    expect(result.route).toBe('rebuild');
    expect(names(result)).toEqual(['Inputs!C1']);
    expect(result.inputs.source.cell('Inputs', 0, 1)).toMatchObject({
      kind: 'string',
      text: 'new',
    });
  });
  test('binding a shared child charges both the translation and the translated text', () => {
    const rows =
      row(1, [c('A1', 1), '<c r="B1"><f t="shared" ref="B1:B2" si="7">A1*2</f><v>2</v></c>']) +
      row(2, [c('A2', 2), '<c r="B2"><f t="shared" si="7"/><v>4</v></c>']);
    const p = writer(buildXlsx({ sheets: [{ name: 'Inputs', rows }] }));
    p.edit(num('B1', 7));
    p.update();
    p.commit('undo');
    const budget = new GraphBudget();
    const result = p.update(budget);
    expect(budget.codeUnits).toBe(12);
    expect(result.index.retained.codeUnits).toBe(12);
    p.commit('redo');
    p.update();
    p.commit('undo');
    expect(() => p.update(new GraphBudget({ codeUnits: 8 }))).toThrow('codeUnits');
    expect(p.graph.current).toBeUndefined();
    // Translation already completed on this snapshot. Only the binding
    // needs a retry. The expired attempt cannot supply results.
    const retry = new GraphBudget();
    const again = p.update(retry);
    expect(again.snapshot.work().translations).toBe(1);
    expect(retry.codeUnits).toBe(8);
    expect(again.inputs.source.cell('Inputs', 1, 1)).toMatchObject({ text: 'A2*2' });
  });
  for (const growFirst of [true, false]) {
    test('retained limits apply to the entire formula swap, grow first ' + growFirst, () => {
      const rows = row(1, [c('A1', 2), c('B1', 3, { f: '1+2' }), c('C1', 2, { f: 'SUM(A1:A2)' })]);
      const budget = () => new GraphBudget({ formulas: 2, codeUnits: 13, references: 1 });
      const p = writer(buildXlsx({ sheets: [{ name: 'Totals', rows }] }), budget());
      const old = p.ready.index.at({ sheet: 'Totals', row: 0, col: 1 });
      const grow = formula('B1', 'SUM(A1:A2)'),
        shrink = formula('C1', '1+2');
      p.edit(...(growFirst ? [grow, shrink] : [shrink, grow]));
      const next = p.update(budget());
      expect(next.index.at({ sheet: 'Totals', row: 0, col: 1 })).toBe(old);
      expect(next.index.retained).toMatchObject({ codeUnits: 13, references: 1 });
      expect(names(next)).toEqual(['Totals!B1', 'Totals!C1']);
      expect(p.ready.inputs.source.cell('Totals', 0, 1)).toMatchObject({ text: '1+2' });
      expect(next.inputs.source.cell('Totals', 0, 1)).toMatchObject({ text: 'SUM(A1:A2)' });
    });
  }
});
describe('work on changed positions', () => {
  for (const [op, target, relocated] of [
    ['insertRows', 'D5', 'A5'],
    ['deleteRows', 'D3', 'A3'],
    ['insertColumns', 'E4', 'A4'],
    ['deleteColumns', 'C4', 'A4'],
  ] as const)
    test(op + ' updates the old and new points and an earlier reference', () => {
      const rows =
        row(1, [c('A1', 8, { f: 'D4+1' })]) + row(4, [c('A4', 7), c('D4', 7, { f: 'A4*1' })]);
      const step = direct(buildXlsx({ sheets: [{ name: 'Inputs', rows }] }));
      const next = step({ op, sheet: 'Inputs', start: 2, count: 1 });
      expect(next.route).toBe('patch');
      expect(names(next)).toEqual(['Inputs!A1', 'Inputs!' + target]);
      expect(next.inputs.source.cell('Inputs', 0, 0)).toMatchObject({ text: target + '+1' });
      const ref = next.index.formula(
        [...next.dirty].find((id) => next.index.formula(id).ref.row > 0)!
      ).ref;
      expect(next.inputs.source.cell('Inputs', ref.row, ref.col)).toMatchObject({
        text: relocated + '*1',
      });
      expect(next.snapshot.work().keysSorted).toBe(0);
    });
  test('unrelated array owners and names stay in place while a point appears, changes and leaves', () => {
    const many = Array.from({ length: 300 }, (_, i) => row(i + 2, [c('A' + (i + 2), i)])).join('');
    const p = writer(
      buildXlsx({
        sheets: [
          { name: 'Inputs', rows: row(1, [c('A1', 1), c('B1', 2, { f: 'A1*2' })]) + many },
          {
            name: 'Other',
            rows: row(1, ['<c r="B1"><f t="array" ref="B1:B1">2+2</f><v>4</v></c>']) + many,
          },
        ],
        definedNames: '<definedName name="Amount">Inputs!$A$1</definedName>',
      })
    );
    const lookup = p.ready.inputs.source.name('AMOUNT', null);
    expect(lookup).toBeDefined();
    for (const step of [num('C1', 1), formula('B1', 'C1*4', 'Inputs'), 'undo', 'undo'] as const) {
      if (step === 'undo') p.commit(step);
      else p.edit(step);
      const frame = p.update(new GraphBudget({ visits: 520 }));
      expect(frame.route).toBe('patch');
      expect(frame.snapshot.work().keysSorted).toBe(0);
      expect(frame.inputs.source.name('AMOUNT', null)).toBe(lookup);
    }
  });
  test('a number format changes arithmetic proof when full precision is disabled', () => {
    const rows = row(1, [c('A1', 2.22), c('B1', 4.44, { f: 'A1*2' }), c('C1', 4, { f: '2+2' })]);
    for (const full of [0, 1]) {
      const step = direct(
        buildXlsx({ calcPr: 'fullPrecision="' + full + '"', sheets: [{ name: 'Inputs', rows }] })
      );
      const frame = step({
        op: 'applyFormat',
        sheet: 'Inputs',
        ref: 'A1',
        patch: { numberFormat: { id: 1 } },
      });
      expect(names(frame)).toEqual(full ? [] : ['Inputs!B1']);
    }
  });
  test('visibility checks yield before a large unrelated set finishes', () => {
    const rows = Array.from({ length: 500 }, (_, i) =>
      row(i + 1, [
        c('A' + (i + 1), 2),
        c('B' + (i + 1), 2, { f: 'SUBTOTAL(109,A' + (i + 1) + ')' }),
      ])
    ).join('');
    const { store, snapshot } = open(buildXlsx({ sheets: [{ name: 'Inputs', rows }] }));
    const graph = new RevisionGraph();
    const view = (s = capture(store)) => ({
      revision: store.revision + 1,
      storeRevision: store.revision,
      snapshot: s,
    });
    const frame = finish(graph.synchronize(view(snapshot), [], new GraphBudget()));
    graph.acknowledge(frame, frame.dirty);
    const events: Released[] = [];
    store.subscribe((change) =>
      events.push({
        fromRevision: change.fromRevision + 1,
        toRevision: change.toRevision + 1,
        change,
      })
    );
    const ops = Array.from({ length: 150 }, (_, i) => ({
      op: 'setRowHeight' as const,
      sheet: 'Inputs',
      first: i + 600,
      last: i + 600,
      height: 15,
    }));
    expect(store.transact(ops).ok).toBe(true);
    const stop = new AbortController();
    const budget = new GraphBudget({}, stop.signal);
    const job = graph.synchronize(view(), events, budget);
    expect(job.next().done).toBe(false);
    expect(budget.visits).toBeLessThan(2200);
    stop.abort();
    expect(() => job.next()).toThrow('cancelled');
    expect(graph.current).toBeUndefined();
  });
  test('new format records can resolve a style in another worksheet', () => {
    const step = direct(
      buildXlsx({
        sheets: [
          { name: 'Inputs', rows: row(1, [c('A1', 1)]) },
          {
            name: 'Report',
            rows: row(3, [
              c('A3', 3.75, { s: 1 }),
              c('B3', 'G', { t: 'str', f: 'CELL("format",A3)' }),
              c('C3', 1, { f: 'LEN(B3)' }),
              c('D3', 7, { f: '7' }),
            ]),
          },
        ],
      })
    );
    const frame = step({
      op: 'applyFormat',
      sheet: 'Inputs',
      ref: 'A1',
      patch: { numberFormat: { id: 2 } },
    });
    expect(names(frame)).toEqual(['Report!B3', 'Report!C3']);
  });
  test('formatting multiple absent cells does not re-sort unrelated addresses', () => {
    const rows = Array.from({ length: 320 }, (_, i) =>
      row(i + 1, [c('A' + (i + 1), i), c('D' + (i + 1), 2 * i, { f: 'A' + (i + 1) + '*2' })])
    ).join('');
    for (const ref of ['B2:B3', 'B2:C2']) {
      const step = direct(buildXlsx({ sheets: [{ name: 'Inputs', rows }] }));
      const frame = step({ op: 'applyFormat', sheet: 'Inputs', ref, patch: { bold: true } });
      expect(frame.route).toBe('patch');
      expect(frame.snapshot.work().keysSorted).toBe(0);
      expect(names(frame)).toEqual([]);
    }
  });
  test('a range format does not compare every reader with every changed cell', () => {
    const rows = Array.from({ length: 512 }, (_, i) =>
      row(i + 1, [
        c('A' + (i + 1), i),
        c('B' + (i + 1), 'G', { t: 'str', f: 'CELL("format",A' + (i + 1) + ')' }),
        c('D' + (i + 1), i),
      ])
    ).join('');
    const budget = new GraphBudget({ visits: 35000 });
    const step = direct(buildXlsx({ sheets: [{ name: 'Inputs', rows }] }), budget);
    const frame = step({
      op: 'applyFormat',
      sheet: 'Inputs',
      ref: 'D1:D512',
      patch: { bold: true },
    });
    expect(frame.route).toBe('patch');
    expect(names(frame)).toEqual([]);
  });
  test('non-overlapping format and visibility changes keep unrelated results', () => {
    const rows = row(1, [
      c('A1', 5),
      c('B1', 3, { f: 'SUBTOTAL(109,A1:A3)' }),
      c('C1', 1, { f: 'CELL("format",A1)' }),
    ]);
    const step = direct(buildXlsx({ sheets: [{ name: 'Inputs', rows }] }));
    expect(
      names(step({ op: 'setRowHeight', sheet: 'Inputs', first: 10, last: 10, height: 18 }))
    ).toEqual([]);
    expect(
      names(step({ op: 'setColumnWidth', sheet: 'Inputs', first: 3, last: 3, width: 16 }))
    ).toEqual([]);
    expect(
      names(step({ op: 'setColumnWidth', sheet: 'Inputs', first: 1, last: 1, width: 16 }))
    ).toEqual(['Inputs!C1']);
  });
});

describe('retained formulas without an explicit cell reference', () => {
  const sheet = 'Inputs';
  const implicit = '<c><f>A1*2</f><v>4</v></c>';
  const bytes = () =>
    buildXlsx({
      sheets: [{ name: sheet, rows: row(1, [c('A1', 2), implicit, c('C1', 6, { f: 'B1+2' })]) }],
    });
  const keepsFormula = (frame: GraphRevision) => {
    expect(frame.inputs.source.cell(sheet, 0, 1)).toMatchObject({
      kind: 'formula',
      text: 'A1*2',
      stored: null,
    });
    expect(frame.snapshot.work().keysSorted).toBe(0);
  };
  test('a point deletion, batch or clear pins the old address without trusting its cache', () => {
    for (const ops of [
      [{ op: 'setCellValue', sheet, ref: 'A1', value: { type: 'empty' } }] as const,
      [num('A1', 7), num('D1', 4)],
    ]) {
      const p = writer(bytes());
      p.edit(...ops);
      keepsFormula(p.update());
      p.commit('undo');
      keepsFormula(p.update());
    }
    keepsFormula(direct(bytes())({ op: 'clearValues', sheet, ref: 'A1' }));
  });
  test('a style-only clear can pin the next cell too', () => {
    const rows = row(1, [c('A1', undefined, { s: 1 }), implicit]);
    const step = direct(
      buildXlsx({
        sheets: [{ name: sheet, rows }],
        styles: {
          cellXfs: [
            '<xf numFmtId="2" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>',
          ],
        },
      })
    );
    keepsFormula(step({ op: 'clearFormats', sheet, ref: 'A1' }));
  });
  test('replacing one formula cannot make an unavailable sheet readable', () => {
    const rows =
      row(1, [c('A1', 2), c('B1', 4, { f: 'A1*2' })]) +
      row(4, ['<c r="D4"><f t="array">3*4</f><v>12</v></c>']);
    const p = writer(buildXlsx({ sheets: [{ name: sheet, rows }] }));
    p.edit(formula('B1', 'A1*3', sheet));
    const frame = p.update();
    expect(frame.route).toBe('rebuild');
    expect(frame.index.formula(frame.index.at({ sheet, row: 0, col: 1 })!).available).toBe(false);
  });
});
