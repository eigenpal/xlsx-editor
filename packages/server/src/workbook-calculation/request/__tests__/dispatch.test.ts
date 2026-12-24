/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
import { describe, expect, test } from 'bun:test';
import { formatCellRef, parseCellRef } from '@xlsx-editor.dev/core/store';
import { buildXlsx, c, row, NS_X } from '../../../../../../scripts/fixtures/builder.ts';
import { capture, open } from '../../../workbook-source/__tests__/fixtures';
import { GraphBudget } from '../../budget';
import { ConnectedCalculation } from '../../connected';
import { WRITER_FUNCTIONS } from '../../writer-functions';
import type { Released } from '../../committed-ops';
import { prepareCalculation } from '../dispatch';
import { validateCalculationRequest } from '../validate';
import type { CalculationScope, CalcMode } from '../types';
const f = (ref: string, text: string) => c(ref, 999, { f: text });
const workbook = { kind: 'workbook' } as const;
const first = { kind: 'cell', sheet: 0, row: 0, col: 1 } as const;
const sheet = { kind: 'sheet', sheet: 0, allFormulas: false } as const;
const full = { kind: 'full' } as const;
const defaults = row(1, [c('A1', 2), f('B1', 'A1*5'), f('C1', 'B1+1'), f('D1', '2+2')]);
function finish<T>(job: Generator<void, T>) {
  let op = job.next();
  while (!op.done) op = job.next();
  return op.value;
}
function make(
  mode: CalcMode = 'manual',
  props = '',
  rows = defaults,
  engine = new ConnectedCalculation()
) {
  const { store, snapshot: initial } = open(
    buildXlsx({
      calcPr: 'calcMode="' + mode + '" ' + props,
      sheets: [
        { name: 'Inputs', rows },
        { name: 'Report', rows: row(1, [f('A1', 'Inputs!B1+21'), f('B1', 'Inputs!D1*2')]) },
      ],
    })
  );
  let snapshot = initial;
  const changes: Released[] = [];
  store.subscribe((change) =>
    changes.push({
      fromRevision: change.fromRevision + 1,
      toRevision: change.toRevision + 1,
      change,
    })
  );
  function run(
    scope: CalculationScope,
    options: {
      job?: 'automatic' | 'explicit' | 'save';
      mode?: CalcMode;
      automatic?: boolean;
      revision?: number;
      budget?: GraphBudget;
    } = {}
  ) {
    const revision = store.revision + 1;
    const r = validateCalculationRequest({
      scope,
      job: options.job ?? 'explicit',
      revision: options.revision ?? revision,
      mode: options.mode ?? mode,
    });
    if (!r.ok) throw new Error(r.code);
    const budget = options.budget ?? new GraphBudget();
    const attempt = finish(
      prepareCalculation(
        engine,
        { storeRevision: store.revision, revision, snapshot },
        changes,
        r.request,
        budget,
        { automatic: !!options.automatic }
      )
    );
    if (!attempt.ok) return attempt.code;
    changes.length = 0;
    const { plan, candidate } = attempt;
    const after = candidate.frame;
    const named = (id: number) => {
      const ref = after.index.formula(id).ref;
      return ref.sheet + '!' + formatCellRef(ref);
    };
    const list = (items: Iterable<number>) => Array.from(items, named).sort();
    expect(finish(engine.commit(candidate, budget, () => true))).toBe(true);
    return {
      plan,
      candidate,
      ran: list(candidate.results.keys()),
      held: list(candidate.excluded),
      dirty: list(after.dirty),
    };
  }
  return {
    engine,
    run,
    read: (name: string, address: string) =>
      engine.outcome({ sheet: name, ...parseCellRef(address)! }),
    edit: (value: number | string) => {
      const done = store.transact([
        {
          op: 'setCellValue',
          sheet: 'Inputs',
          ref: typeof value === 'string' ? 'C1' : 'A1',
          value:
            typeof value === 'string'
              ? { type: 'formula', text: value }
              : { type: 'number', value },
        },
      ]);
      expect(done.ok).toBe(true);
      snapshot = capture(store);
    },
  };
}
describe('calculation at a pinned writer revision', () => {
  test('INFO reads both automatic calculation modes from x:calcPr (CT_CalcPr, 18.2.2)', () => {
    for (const mode of ['auto', 'autoNoTable'] as const) {
      const s = make(
        mode,
        '',
        row(1, [c('A1', 2), f('B1', 'INFO("recalc")')]),
        new ConnectedCalculation(WRITER_FUNCTIONS)
      );
      expect(s.run(workbook, { mode: 'manual' })).toBe('mode-changed');
      s.run(workbook);
      expect(s.read('Inputs', 'B1')).toEqual({ kind: 'string', text: 'Automatic' });
    }
  });
  test('validate the requested x:sheet before widening a forced calculation', () => {
    for (const forceFullCalc of ['0', '1', 'invalid']) {
      const { store, snapshot } = open(
        buildXlsx({
          calcPr: 'calcMode="manual" forceFullCalc="' + forceFullCalc + '"',
          sheets: [{ name: 'Inputs', rows: defaults }],
          extraParts: [
            [
              '/xl/chartsheets/sheet1.xml',
              'application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml',
              new TextEncoder().encode(
                '<chartsheet xmlns="' +
                  NS_X +
                  '"><sheetViews><sheetView workbookViewId="0"/></sheetViews></chartsheet>'
              ),
              'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartsheet',
            ],
          ],
          extraSheets: '<sheet name="Chart" sheetId="9" r:id="rIdX1"/>',
        })
      );
      expect(snapshot.sheets[1]?.worksheet).toBe(false);
      const x = validateCalculationRequest({
        scope: { ...sheet, sheet: 1 },
        mode: 'manual',
        job: 'explicit',
        revision: 1,
      });
      if (!x.ok) throw Error(x.code);
      const engine = new ConnectedCalculation();
      expect(
        finish(
          prepareCalculation(
            engine,
            { storeRevision: store.revision, revision: 1, snapshot },
            [],
            x.request,
            new GraphBudget()
          )
        )
      ).toEqual({ ok: false, code: 'unknown-sheet', field: 'sheet' });
      expect(engine.current).toBeUndefined();
    }
  });
  test('a budget of one formula covers one dirty target on a sheet with clean refusals', () => {
    const s = make(
      'manual',
      '',
      row(1, [c('A1', 2), f('B1', 'A1*5'), f('C1', 'FOO()'), f('D1', '2+2')])
    );
    s.run(workbook);
    expect(s.run(sheet)).toMatchObject({ ran: [] });
    s.edit(4);
    expect(s.run(sheet, { budget: new GraphBudget({ formulas: 1 }) })).toMatchObject({
      ran: ['Inputs!B1'],
    });
  });
  const table = '<c r="B2"><f t="dataTable" ref="B2:B4" r1="A1"/><v>85</v></c>';
  const automatic = { job: 'automatic', automatic: true } as const;
  test('a new branch can discover an omitted table or another omitted reader', () => {
    for (const target of ['B2', 'B3', 'B4']) {
      const rows =
        row(1, [
          c('A1', 2),
          f('B1', 'A1*5'),
          f('C1', 'IF(A1=2,22,' + target + ')'),
          f('D1', 'IF(A1=2,3,C1+1)'),
        ]) +
        row(2, [c('A2', 1), table]) +
        row(4, [c('A4', 5), c('B4', 99)]);
      const s = make('autoNoTable', '', rows);
      s.run(workbook);
      expect(s.read('Inputs', 'C1')).toEqual({ kind: 'number', value: 22 });
      s.edit(4);
      const held = ['Inputs!B2', 'Inputs!C1', 'Inputs!D1', 'Report!B1'];
      expect(s.run(workbook, automatic)).toMatchObject({
        held,
        dirty: held,
        ran: ['Inputs!B1', 'Report!A1'],
      });
      expect(s.read('Report', 'B1')).toBeUndefined();
      expect(s.read('Report', 'A1')).toEqual({ kind: 'number', value: 41 });
      expect(s.run(workbook)).toMatchObject({ ran: held, dirty: [] });
    }
  });
  function branching(selector: string, reader = 'C1+1', extra = 0) {
    return make(
      'autoNoTable',
      '',
      row(1, [c('A1', 2), f('B1', 'A1*5'), f('C1', selector), f('D1', reader)]) +
        row(2, [c('A2', 1), table]) +
        Array.from({ length: extra }, (_, i) => row(10 + i, [f('Z' + (10 + i), 'A1+1')])).join('')
    );
  }
  test('an interrupted table scan cannot install its old reader set after a replacement', () => {
    const s = branching('B2+1', 'C1+1', 540);
    s.run(workbook);
    const frame = s.engine.current!;
    const paused = frame.index.tableReaders.read(frame, new GraphBudget());
    expect(paused.next().done).toBe(false);
    s.edit('A1*2');
    expect(s.run(workbook, automatic)).toMatchObject({ dirty: ['Inputs!B2'] });
    expect(() => finish(paused)).toThrow('invalid-source');
    expect(s.run(workbook, automatic)).toMatchObject({ dirty: ['Inputs!B2'] });
    expect(s.read('Report', 'B1')).toEqual({ kind: 'number', value: 10 });
  });
  test('a conditional can leave the table branch on a new or a previously calculated sheet', () => {
    for (const start of [true, false]) {
      const s = branching(start ? 'IF(A1=2,22,B3)' : 'IF(A1=2,B3,22)');
      if (!start) {
        s.run(workbook);
        s.edit(4);
      }
      expect(s.run(workbook, automatic)).toMatchObject({ dirty: ['Inputs!B2'] });
      expect(s.read('Report', 'B1')).toEqual({ kind: 'number', value: 46 });
    }
  });
  test('new conditional reads replace retained edges and unchanged blocked readers do no work', () => {
    for (const escape of [true, false]) {
      const s = branching('IF(A1=2,22,B2)', escape ? 'IF(A1=2,C1+1,3)' : 'C1+1');
      s.run(workbook);
      s.edit(4);
      const dirty = escape
        ? ['Inputs!B2', 'Inputs!C1']
        : ['Inputs!B2', 'Inputs!C1', 'Inputs!D1', 'Report!B1'];
      expect(s.run(workbook, automatic)).toMatchObject({ dirty });
      expect(s.read('Report', 'B1')).toEqual(escape ? { kind: 'number', value: 6 } : undefined);
      expect(s.run(workbook, automatic)).toMatchObject({ dirty, candidate: { evaluations: 0 } });
    }
  });
  test('warm data table exclusion does not revisit unrelated formulas', () => {
    function visits(unrelated: number) {
      const rows =
        defaults +
        row(2, [c('A2', 1), table]) +
        Array.from({ length: unrelated }, (_, i) => row(10 + i, [f('Z' + (10 + i), '1')])).join('');
      const s = make('autoNoTable', '', rows);
      s.run(workbook, automatic);
      s.edit(4);
      const budget = new GraphBudget();
      s.run(workbook, { ...automatic, budget });
      const idle = new GraphBudget();
      expect(s.run(workbook, { ...automatic, budget: idle })).toMatchObject({ ran: [] });
      return { edit: budget.visits, idle: idle.visits };
    }
    const empty = visits(0);
    expect(visits(80)).toEqual(empty);
    expect(visits(800)).toEqual(empty);
  });
  test('manual mode never evaluates on read or refused work', () => {
    const s = make();
    s.edit(4);
    expect(s.run(workbook, { job: 'automatic', automatic: true })).toBe('manual-mode');
    expect(s.run(workbook, { mode: 'auto' })).toBe('mode-changed');
    expect(s.run(workbook, { revision: 1 })).toBe('revision-changed');
    expect(s.run(first, { job: 'save' })).toBe('scope-not-allowed');
    expect(s.run({ ...first, sheet: 2 })).toBe('unknown-sheet');
    expect(s.engine.current).toBeUndefined();
    expect(s.read('Inputs', 'B1')).toBeUndefined();
    expect(s.run({ kind: 'cell', sheet: 1, row: 0, col: 0 })).toMatchObject({
      ran: ['Inputs!B1', 'Report!A1'],
      dirty: ['Inputs!C1', 'Inputs!D1', 'Report!B1'],
    });
    expect(s.read('Report', 'A1')).toEqual({ kind: 'number', value: 41 });
    expect(s.read('Inputs', 'C1')).toBeUndefined();
  });
  test('dirty and forced targets differ without expanding to unrelated cells', () => {
    const s = make();
    expect(s.run(workbook)).toMatchObject({ dirty: [] });
    expect(s.run(workbook)).toMatchObject({ ran: [] });
    expect(s.run(sheet)).toMatchObject({ ran: [] });
    expect(s.run(first)).toMatchObject({ ran: ['Inputs!B1'] });
    expect(s.run({ ...sheet, allFormulas: true })).toMatchObject({
      ran: ['Inputs!B1', 'Inputs!C1', 'Inputs!D1'],
    });
    const areas = [
      { r0: 0, c0: 2, r1: 0, c1: 3 },
      { r0: 0, c0: 3, r1: 1048575, c1: 16383 },
    ];
    expect(
      s.run({ kind: 'area', sheet: 0, areas }, { budget: new GraphBudget({ visits: 250 }) })
    ).toMatchObject({ ran: ['Inputs!C1', 'Inputs!D1'] });
    s.edit(7);
    expect(s.run(sheet)).toMatchObject({ ran: ['Inputs!B1', 'Inputs!C1'], dirty: ['Report!A1'] });
    expect(s.read('Report', 'A1')).toBeUndefined();
    expect(s.run(workbook)).toMatchObject({ ran: ['Report!A1'] });
    expect(s.read('Report', 'A1')).toEqual({ kind: 'number', value: 56 });
  });
  test('a full run keeps the index and a rebuild replaces it', () => {
    const s = make('auto', 'forceFullCalc="0"');
    s.run(workbook);
    const old = s.engine.current?.index;
    const all = ['Inputs!B1', 'Inputs!C1', 'Inputs!D1', 'Report!A1', 'Report!B1'];
    expect(s.run(full)).toMatchObject({ ran: all });
    expect(s.engine.current?.index).toBe(old);
    expect(s.run({ kind: 'rebuild' })).toMatchObject({ ran: all });
    expect(s.engine.current?.index).not.toBe(old);
    for (const value of ['1', 'true', 'invalid']) {
      const t = make('manual', 'forceFullCalc="' + value + '"');
      t.run(workbook);
      expect(t.run(first)).toMatchObject({ ran: all, plan: { forced: true } });
    }
  });
  test('automatic scheduling needs separate host approval and follows the committed edit', () => {
    const s = make('auto');
    s.run(workbook);
    s.edit(4);
    expect(s.run(workbook, { job: 'automatic' })).toBe('automatic-not-approved');
    expect(s.run(workbook, { job: 'automatic', automatic: true })).toMatchObject({
      ran: ['Inputs!B1', 'Inputs!C1', 'Report!A1'],
      dirty: [],
    });
    expect(s.read('Report', 'A1')).toEqual({ kind: 'number', value: 41 });
  });
  test('autoNoTable excludes implicit table outputs and their transitive readers', () => {
    const rows =
      defaults +
      row(2, [
        c('A2', 1),
        '<c r="B2"><f t="dataTable" ref="B2:B4" r1="A1"/><v>85</v></c>',
        f('C2', 'B2+1'),
        f('D2', 'C2+1'),
      ]) +
      row(3, [c('A3', 3), f('C3', 'B3+1'), f('D3', 'C3+1')]) +
      row(4, [c('A4', 5), c('B4', 99), f('C4', 'SUM(B4:B100)'), f('D4', 'C4+1')]);
    const s = make('autoNoTable', '', rows);
    const held = ['B2', 'C2', 'C3', 'C4', 'D2', 'D3', 'D4'].map((a) => 'Inputs!' + a);
    const auto = { job: 'automatic', automatic: true } as const;
    expect(s.run(workbook, auto)).toMatchObject({
      held,
      dirty: held,
      ran: ['Inputs!B1', 'Inputs!C1', 'Inputs!D1', 'Report!A1', 'Report!B1'],
    });
    expect(s.run(workbook, auto)).toMatchObject({ held, dirty: held, ran: [] });
    expect(s.read('Inputs', 'C4')).toBeUndefined();
    expect(s.run(workbook)).toMatchObject({ held: [], dirty: [], ran: held });
    expect(s.read('Inputs', 'B2')?.kind).toBe('unsupported');
    expect(s.run(full, auto)).toMatchObject({ held, dirty: held });
    expect(s.read('Inputs', 'B2')).toBeUndefined();
  });
});
