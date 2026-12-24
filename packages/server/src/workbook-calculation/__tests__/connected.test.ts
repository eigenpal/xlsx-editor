/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
import { describe, expect, test } from 'bun:test';
import { formatCellRef, parseCellRef, type WorkbookOp } from '@xlsx-editor.dev/core/store';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { capture, open } from '../../workbook-source/__tests__/fixtures';
import { FUNCTIONS } from '../../formula-engine/functions';
import { CapReached, MAX_FORMULA_CELLS, MAX_RUN_STEPS } from '../../formula-engine/engine-limits';
import { GraphBudget } from '../budget';
import { ConnectedCalculation } from '../connected';
import type { Released } from '../committed-ops';
import type { RunScope } from '../execute';
import type { GraphRevision } from '../revision';

function finish<T>(job: Generator<void, T>) {
  let item = job.next();
  while (!item.done) item = job.next();
  return item.value;
}
const n = (value: number) => ({ kind: 'number' as const, value });
const at = (address: string, sheet = 'Inputs') => ({ sheet, ...parseCellRef(address)! });
const edit = (ref: string, value: number, sheet = 'Inputs'): WorkbookOp => ({
  op: 'setCellValue',
  sheet,
  ref,
  value: { type: 'number', value },
});
const f = (ref: string, text: string, cached = 999) => c(ref, cached, { f: text });
function names(frame: GraphRevision, ids: Iterable<number>) {
  return Array.from(ids, (id) => {
    const ref = frame.index.formula(id).ref;
    return ref.sheet + '!' + formatCellRef(ref);
  });
}
function book(
  rows: string,
  more?: string,
  initial = new GraphBudget(),
  engine = new ConnectedCalculation()
) {
  const sheets = [{ name: 'Inputs', rows }];
  if (more) sheets.push({ name: 'Totals', rows: more });
  const { store, snapshot } = open(buildXlsx({ sheets, calcPr: 'calcMode="manual"' }));
  const events: Released[] = [];
  store.subscribe((change) =>
    events.push({
      fromRevision: change.fromRevision + 1,
      toRevision: change.toRevision + 1,
      change,
    })
  );
  const sync = (s = capture(store), rebuild = false) =>
    finish(
      engine.synchronize(
        { revision: store.revision + 1, storeRevision: store.revision, snapshot: s },
        events.splice(0),
        s === snapshot ? initial : new GraphBudget(),
        rebuild
      )
    );
  let frame = sync(snapshot);
  const setup = (scope: RunScope = {}, budget = new GraphBudget()) =>
    finish(engine.prepare(frame, scope, budget));
  function run(scope: RunScope = {}) {
    const proposal = setup(scope);
    const entries = [...proposal.entries()];
    expect(finish(engine.commit(proposal, new GraphBudget(), () => true))).toBe(true);
    for (const [id, value] of entries)
      expect(engine.outcome(frame.index.formula(id).ref)).toEqual(value);
    return names(frame, proposal.results.keys());
  }
  return {
    engine,
    setup,
    run,
    get frame() {
      return frame;
    },
    read: (addr: string, sheet?: string) => engine.outcome(at(addr, sheet)),
    set(...ops: WorkbookOp[]) {
      const result = store.transact(ops);
      if (!result.ok) throw Error(JSON.stringify(result));
      frame = sync();
      return names(frame, frame.invalidated).sort();
    },
    rebuild() {
      frame = sync(capture(store), true);
    },
    targets(...refs: string[]) {
      return { targets: new Set(refs.map((address) => frame.index.at(at(address))!)) };
    },
  };
}
describe('connected evaluation', () => {
  test('a range of unresolved formulas grows as one scheduling dependency', () => {
    for (const expression of [
      'SUM(INDIRECT("B1:Z1"))',
      'SUM(OFFSET(B1,0,0,1,25))',
      'SUM(IF(TRUE,B1:Z1,0))',
      'MATCH(25,B1:Z1,0)',
    ]) {
      const row1 = row(1, [
        f('A1', expression),
        ...Array.from({ length: 25 }, (_, i) =>
          f(formatCellRef({ row: 0, col: i + 1 }), String(i + 1))
        ),
      ]);
      for (const scoped of [false, true]) {
        const s = book(row1);
        s.run(scoped ? s.targets('A1') : {});
        expect(s.read('A1')).toEqual(n(expression.startsWith('MATCH') ? 25 : 325));
      }
    }
  });
  test('a settled refusal before a later cycle stays the reason for an incomplete lookup', () => {
    const s = book(
      row(1, [f('A1', 'FOO()'), c('B1', 11), f('C1', 'VLOOKUP(1,A1:B3,2,FALSE)')]) +
        row(3, [f('A3', 'C1+1')])
    );
    s.run();
    expect(s.read('C1')).toMatchObject({ kind: 'unsupported', reason: 'input-not-calculated' });
  });
  test('a lookup stops before a key that reads its result, but observes earlier gaps', () => {
    for (const [text, expected] of [
      ['MATCH(1,A1:A3,0)', 2],
      ['VLOOKUP(1,A1:B3,2,FALSE)', 11],
    ] as const) {
      const s = book(
        row(1, [c('B1', 21), f('C1', text)]) +
          row(2, [c('A2', 1), c('B2', 11)]) +
          row(3, [f('A3', 'C1+1')])
      );
      s.run();
      expect(s.read('C1')).toEqual(n(expected));
      expect(s.read('A3')).toEqual(n(expected + 1));
      s.set(edit('A1', 1));
      s.run();
      expect(s.read('C1')).toEqual(n(expected === 2 ? 1 : 21));
    }
  });
  test('strictly growing traces do not count as oscillation', () => {
    const refs = Array.from({ length: 25 }, (_, i) => formatCellRef({ row: 0, col: i + 1 }));
    const s = book(
      row(1, [
        f('A1', 'SUM(' + refs.map((r) => 'INDIRECT("' + r + '")').join(',') + ')'),
        ...refs.map((r) => f(r, '1')),
      ])
    );
    s.run();
    expect(s.read('A1')).toEqual(n(25));
  });
  test('a graph owns its function handlers across calls, even if the caller changes the map', () => {
    const entry = { ...FUNCTIONS.get('ABS')! };
    const source = new Map([['TESTFN', entry]]);
    const rows = row(1, [c('A1', -3), f('B1', 'TESTFN(A1)'), f('C1', 'B1*2')]);
    const s = book(rows, undefined, new GraphBudget(), new ConnectedCalculation(source));
    s.run();
    expect(s.read('C1')).toEqual(n(6));
    source.clear();
    s.run(s.targets('C1'));
    expect(s.read('C1')).toEqual(n(6));
    s.set(edit('A1', -4));
    s.run();
    expect(s.read('C1')).toEqual(n(8));
    const other = book(rows);
    other.run();
    expect(other.read('B1')?.kind).toBe('unsupported');
  });
  test('a publish cannot transfer uncharged results even without selective reads', () => {
    const s = book(row(1, [c('A1', 1), f('B1', 'A1*2'), f('C1', 'B1*2')]));
    const p = s.setup({ full: true });
    let published = false;
    expect(() =>
      finish(s.engine.commit(p, new GraphBudget({ visits: 0 }), () => (published = true)))
    ).toThrow('visits');
    expect(published).toBe(false);
    expect(s.read('B1')).toBeUndefined();
  });
  test('discovery can follow different selectors for more than 16 passes', () => {
    const ref = (col: number) => formatCellRef({ row: 0, col });
    const size = 29;
    const chain = Array.from({ length: size }, (_, i) =>
      f(ref(i), i === size - 1 ? 'INDIRECT("' + ref(size) + '")' : 'INDIRECT(' + ref(i + 1) + ')')
    );
    const addresses = Array.from({ length: size }, (_, i) =>
      f(ref(size + i), i === size - 1 ? '3' : '"' + ref(size + i + 1) + '"')
    );
    const s = book(row(1, [...chain, ...addresses, f(ref(size * 2), '1+2')]));
    s.run();
    expect(s.read('A1')).toEqual(n(3));
    expect(s.read(ref(size * 2))).toEqual(n(3));
  });
  test('a later selector cannot replace the reads of an excluded formula', () => {
    const s = book(
      row(1, [
        f('A1', 'IF(NOW()>10,C1,7)'),
        f('C1', 'IF(NOW()>10,E1,F1)'),
        f('D1', 'C1+1'),
        c('E1', 30),
        c('F1', 40),
        f('G1', '2+2'),
      ])
    );
    s.run({ now: 20 });
    expect(s.read('D1')).toEqual(n(31));
    s.run({ ...s.targets('A1'), now: 5 });
    expect(s.read('A1')).toEqual(n(7));
    expect(s.set(edit('E1', 99))).toEqual(['Inputs!C1', 'Inputs!D1']);
    s.run(s.targets('G1'));
    expect(s.read('D1')).toBeUndefined();
  });

  test('a scoped constant chain resolves without one retry per edge', () => {
    const s = book(
      Array.from({ length: 80 }, (_, i) =>
        row(i + 1, [i === 79 ? c('A80', 26) : f('A' + (i + 1), 'INDIRECT("A' + (i + 2) + '")')])
      ).join('')
    );
    const proposal = s.setup(s.targets('A1'));
    expect(proposal.results.get(s.frame.index.at(at('A1'))!)).toEqual(n(26));
    expect(proposal.passes).toBe(1);
    expect(proposal.results.size).toBe(79);
  });
  test('a lookup in its own table can choose another row', () => {
    const s = book(
      row(1, [c('A1', 1), c('C1', 7)]) + row(2, [c('A2', 2), f('C2', 'VLOOKUP(1,A1:C2,3,FALSE)')])
    );
    s.run();
    expect(s.read('C2')).toEqual(n(7));
    s.set(edit('C1', 9));
    s.run();
    expect(s.read('C2')).toEqual(n(9));
  });
  test('dynamic whole row and column references account for first writes', () => {
    const s = book(
      row(1, [c('A1', 3), c('B1', 4)]) +
        row(2, [f('C2', 'SUM(INDIRECT("R[-1]",FALSE))'), f('D2', 'SUM(INDIRECT("C1",FALSE))')])
    );
    s.run();
    expect(s.read('C2')).toEqual(n(7));
    expect(s.read('D2')).toEqual(n(3));
    expect(s.set(edit('A11', 8))).toEqual(['Inputs!D2']);
    s.run();
    expect(s.read('D2')).toEqual(n(11));
  });
  test('unavailable eager arguments do not become recoverable errors', () => {
    const s = book(
      row(1, [
        c('A1', 1),
        f('B1', 'IFERROR(OFFSET(A1,#N/A,FOO()),7)'),
        f('C1', 'IFERROR(INDIRECT(#N/A,FOO()),7)'),
      ])
    );
    s.run();
    for (const ref of ['B1', 'C1']) expect(s.read(ref)).toMatchObject({ kind: 'unsupported' });
  });
  test('a suspended result iterator cannot mix revisions', () => {
    const s = book(row(1, [c('A1', 1), f('B1', 'A1*2'), f('C1', 'B1*2')]));
    s.run();
    const results = s.setup().entries()[Symbol.iterator]();
    expect(results.next().done).toBe(false);
    s.set(edit('A1', 2));
    s.run();
    expect(() => results.next()).toThrow('invalid-source');
  });
  test('two dynamic formulas exchange their reads at the capacity limit', () => {
    const fn = 'INDIRECT("X1")+INDIRECT("Y1")+INDIRECT("Z1")';
    const s = book(
      row(1, [
        c('A1', 0),
        f('B1', 'IF(A1,' + fn + ',0)'),
        f('C1', 'IF(A1,0,' + fn + ')'),
        c('X1', 1),
        c('Y1', 2),
        c('Z1', 3),
      ]),
      undefined,
      new GraphBudget({ references: 5 })
    );
    s.run();
    expect(s.read('C1')).toEqual(n(6));
    s.set(edit('A1', 1));
    s.run();
    expect(s.read('B1')).toEqual(n(6));
    expect(s.frame.index.retained.references).toBe(5);
  });

  test('an imported result has no proof. After a successful run the unchanged branch does', () => {
    const s = book(
      row(1, [c('A1', 2), f('B1', 'A1*5'), f('C1', 'SUM(B1,B2)')]) +
        row(2, [c('A2', 3), f('B2', 'A2*7')])
    );
    expect(s.read('B1')).toBeUndefined();
    expect(s.run(s.targets('C1'))).toEqual(['Inputs!B1', 'Inputs!B2', 'Inputs!C1']);
    expect(s.read('C1')).toEqual(n(31));
    s.set(edit('A1', 4));
    expect(s.read('B2')).toEqual(n(21));
    expect(s.read('B1')).toBeUndefined();
    expect(s.read('C1')).toBeUndefined();
    expect(s.run()).toEqual(['Inputs!B1', 'Inputs!C1']);
    expect(s.read('C1')).toEqual(n(41));
    expect(s.run()).toEqual([]);
    s.rebuild();
    expect(s.read('B2')).toBeUndefined();
    expect(s.run().length).toBe(3);
    expect(s.read('C1')).toEqual(n(41));
  });
  test('replacing and removing expressions invalidates earlier proofs', () => {
    const s = book(row(1, [c('A1', 5), f('B1', 'A1'), f('C1', 'B1')]));
    s.run();
    s.set(edit('B1', 6));
    expect(s.run()).toEqual(['Inputs!C1']);
    expect(s.read('C1')).toEqual(n(6));
    s.set({
      op: 'setCellValue',
      sheet: 'Inputs',
      ref: 'B1',
      value: { type: 'formula', text: 'A1*3' },
    });
    expect(s.run()).toEqual(['Inputs!B1', 'Inputs!C1']);
    expect(s.read('C1')).toEqual(n(15));
  });
  test('a skipped IF branch can release a cycle and a later selection can recreate it', () => {
    const s = book(
      row(1, [c('A1', 1), f('B1', 'IF(A1=1,7,C1)'), f('C1', 'B1+1'), f('D1', 'C1+2')])
    );
    s.run();
    expect(s.read('D1')).toEqual(n(10));
    s.set(edit('A1', 0));
    s.run();
    expect(s.read('B1')).toMatchObject({ kind: 'unsupported', reason: 'circular-reference' });
    expect(s.read('C1')).toMatchObject({ reason: 'circular-reference' });
    expect(s.read('D1')).toMatchObject({ reason: 'input-not-calculated' });
    s.set(edit('A1', 1));
    s.run();
    expect(s.read('D1')).toEqual(n(10));
  });
  test('target discovery includes precedents and replaces an old read with a blank address', () => {
    const s = book(
      row(1, [
        f('A1', 'IF(E1=1,"C1","D1")'),
        f('B1', 'INDIRECT(A1)'),
        f('C1', 'F1+1'),
        c('E1', 1),
        c('F1', 7),
      ])
    );
    s.run(s.targets('B1'));
    expect(s.read('B1')).toEqual(n(8));
    s.set(edit('E1', 0));
    s.run();
    expect(s.read('B1')).toEqual(n(0));
    expect(s.set(edit('C1', 4))).not.toContain('Inputs!B1');
    expect(s.set(edit('D1', 25))).toContain('Inputs!B1');
    s.run();
    expect(s.read('B1')).toEqual(n(25));
  });
  test('reference operators keep local text and offset ranges sparse', () => {
    const s = book(
      row(1, [
        c('A1', 3),
        f('B1', 'INDIRECT("RC[-1]",FALSE)'),
        f('C1', 'SUM(A1:OFFSET(A1,4,0))'),
        f('D1', 'SUM(OFFSET(A1,1,0,4,1))'),
      ]) + row(4, [c('A4', 5)])
    );
    s.run();
    expect(s.read('B1')).toEqual(n(3));
    expect(s.read('C1')).toEqual(n(8));
    expect(s.read('D1')).toEqual(n(5));
    s.set(edit('A5', 8));
    s.run();
    expect(s.read('D1')).toEqual(n(13));
  });
  test('scope refresh of the shared clock marks excluded readers stale', () => {
    const s = book(row(1, [f('A1', 'NOW()'), f('B1', 'NOW()'), f('C1', 'A1+1')]));
    s.run({ now: 43456.7 });
    expect(s.read('A1')).toEqual(s.read('B1'));
    expect(s.read('C1')).toEqual(n(43457.7));
    s.run({ ...s.targets('A1'), now: 43556 });
    expect(s.read('A1')).toEqual(n(43556));
    expect(s.read('C1')).toBeUndefined();
    s.run({ now: 43560 });
    expect(s.read('C1')).toEqual(n(43561));
  });
  test('refused, cancelled and superseded proposals publish no proof', () => {
    const s = book(row(1, [c('A1', 3), f('B1', 'A1*2'), f('C1', 'IF(A1>1,B1,0)')]));
    const one = s.setup();
    s.engine.cancel(one);
    expect(finish(s.engine.commit(one, new GraphBudget(), () => true))).toBe(false);
    const two = s.setup();
    s.set(edit('A1', 4));
    expect(finish(s.engine.commit(two, new GraphBudget(), () => true))).toBe(false);
    expect(s.read('B1')).toBeUndefined();
    s.run();
    expect(s.read('C1')).toEqual(n(8));
    s.set(edit('A1', 5));
    const three = s.setup();
    expect(finish(s.engine.commit(three, new GraphBudget(), () => false))).toBe(false);
    expect(s.read('C1')).toBeUndefined();
  });
});

describe('connected evaluation across engine passes', () => {
  function many(text: string) {
    const rows: string[] = [];
    for (let i = 1; i <= MAX_FORMULA_CELLS + 1; i++) rows.push(row(i, [f('A' + i, text)]));
    return book(rows.join(''));
  }
  function stopped(job: () => unknown) {
    try {
      job();
    } catch (error) {
      if (error instanceof CapReached) return error.cap;
      throw error;
    }
    throw Error('expected a budget refusal');
  }
  test('the next distinct formula starts a new pass without extending a request limit', () => {
    const form = many('1+2+3+4+5+6+7+8');
    expect(stopped(() => form.setup({ limits: { maxRunSteps: MAX_RUN_STEPS } }))).toBe('run-steps');
    expect(form.read('A1')).toBeUndefined();
    const result = form.setup();
    expect(result.steps).toBe(MAX_RUN_STEPS + 16);
    expect(result.results.size).toBe(MAX_FORMULA_CELLS + 1);
    expect(result.results.get(form.frame.index.at(at('A12501'))!)).toEqual(n(36));
    expect(() => form.setup({}, new GraphBudget({ formulas: MAX_FORMULA_CELLS }))).toThrow(
      'formulas'
    );
    expect(form.read('A1')).toBeUndefined();
  }, 30000);
  test('a long first pass cannot borrow the next pass budget', () => {
    const form = many('1+2+3+4+5+6+7+8+9');
    expect(stopped(() => form.setup())).toBe('run-steps');
    expect(form.read('A1')).toBeUndefined();
  }, 30000);
  test('large writer jobs divide the work before evaluation and keep explicit request limits', () => {
    const form = many('1+2+3+4+5+6+7+8+9');
    const scope = { balancePasses: true };
    const limits = { maxRunSteps: MAX_RUN_STEPS };
    expect(stopped(() => form.setup({ ...scope, limits }))).toBe('run-steps');
    expect(form.read('A1')).toBeUndefined();
    const result = form.setup(scope);
    expect(result.steps).toBe((MAX_FORMULA_CELLS + 1) * 18);
    expect(result.results.size).toBe(MAX_FORMULA_CELLS + 1);
    expect(result.results.get(form.frame.index.at(at('A12501'))!)).toEqual(n(45));
  }, 30000);
  test('a heavy formula cannot spend the budget of the next writer pass', () => {
    const form = many('1' + '+1'.repeat(66));
    expect(stopped(() => form.setup({ balancePasses: true }))).toBe('run-steps');
    expect(form.read('A1')).toBeUndefined();
  }, 30000);
  test('text results share one request limit across passes', () => {
    const form = many('"a"');
    expect(stopped(() => form.setup({ limits: { maxTextCodeUnits: MAX_FORMULA_CELLS } }))).toBe(
      'text-code-units'
    );
    expect(form.read('A1')).toBeUndefined();
    const result = form.setup({ limits: { maxTextCodeUnits: MAX_FORMULA_CELLS + 1 } });
    expect(result.textUnits).toBe(MAX_FORMULA_CELLS + 1);
  }, 30000);
});
