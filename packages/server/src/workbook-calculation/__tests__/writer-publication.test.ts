/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// A stored x:v (ST_Xstring, ECMA-376 Part 1, 18.3.1.96) follows the last
// calculated result of x:f (CT_CellFormula, 18.3.1.40) on x:c (CT_Cell, 18.3.1.4).
import { expect, test } from 'bun:test';
import { GraphBudget } from '../budget';
import { WriterCalculation } from '../writer';
import { validateCalculationRequest } from '../request/validate';
import { edit, SESSION, writerOf } from '../../workbook-results/__tests__/results-fixtures';
import { createResultLedger } from '../../workbook-results/ledger';
import { c, expected, f, manual, row, session } from './writer-functions';
import { proofMismatch } from '../../workbook-source/proven-source';

const number = (value: number) => ({ type: 'number' as const, value });
function make(size = 1024) {
  const data: string[] = [],
    form: string[] = [];
  for (let i = 1; i <= size; i++) {
    const r = i === size ? 1_048_576 : i;
    data.push(row(r, [c('A' + r, i)]));
    form.push(row(i, [f('A' + i, '1/Inputs!A' + r)]));
  }
  return session(
    manual([
      { name: 'Inputs', rows: data.join('') },
      { name: 'Result', rows: form.join('') },
    ])
  );
}

test('a single value edit publishes only the changed result, including an error and recovery', () => {
  const book = make();
  const first = book.run().result;
  const cold = book.ledger.counters();
  const pin = book.ledger.savePin()!;
  book.edit('A1048576', number(0));
  expect(book.ledger.verifySave(pin)).toBe('stale-revision');
  expect(book.ledger.cell('Result', 1023, 0).state).toBe('stale');
  const change = book.run(undefined, new GraphBudget({ visits: 512 }));
  expect(change.counts).toMatchObject({ evaluations: 1, reused: 1023, errors: 1, current: 1024 });
  expect(book.ledger.counters()).toMatchObject({ staged: cold.staged + 1, scanned: cold.scanned });
  const changed = change.result;
  expect(changed.counts.scanned).toBe(0);
  expect(proofMismatch(changed.snapshot, first.proof)).toBe('proof-snapshot');
  expect(proofMismatch(first.snapshot, changed.proof)).toBe('proof-snapshot');
  expect(first.proof.get('Result', 1023, 0)).toEqual(expected(1 / 1024));
  expect(changed.proof.get('Result', 1023, 0)?.kind).toBe('error');
  expect(changed.outcome('Result', 1024, -16384)).toBeUndefined();
  const savedPin = book.ledger.savePin()!;
  const copy = book.save();
  expect(copy.incomplete).toBe(false);
  const reopened = session(copy.bytes);
  expect(reopened.stored('A1024')).toMatchObject({ stored: { kind: 'error' } });
  expect([...reopened.run({ kind: 'rebuild' }).result.outcomes()]).toEqual([...changed.outcomes()]);
  reopened.dispose();
  book.edit('A1048576', number(2));
  expect(book.ledger.verifySave(savedPin)).toBe('stale-revision');
  const restored = book.run(undefined, new GraphBudget({ visits: 512 }));
  expect(restored.counts).toMatchObject({ evaluations: 1, reused: 1023, errors: 0 });
  expect(book.read('A1024')).toEqual(expected(0.5));
  expect(changed.proof.get('Result', 1023, 0)?.kind).toBe('error');
  expect([...changed.outcomes()].at(-1)?.outcome).toMatchObject({ value: { kind: 'error' } });
  expect(book.run().counts.evaluations).toBe(0);
  const values = [...restored.result.outcomes()];
  expect(values).toEqual([...book.run({ kind: 'rebuild' }).result.outcomes()]);
  book.dispose();
}, 30_000);

test('unrelated literal changes reuse all results, with a new snapshot and a new save pin', () => {
  const book = make();
  const initial = book.run().result;
  const counters = book.ledger.counters();
  book.edit('B1', number(23));
  const after = book.run(undefined, new GraphBudget({ visits: 512 }));
  expect(after.counts).toMatchObject({ evaluations: 0, reused: 1024 });
  expect(book.ledger.counters()).toMatchObject({
    scanned: counters.scanned,
    staged: counters.staged,
  });
  expect(after.result.proof.generation).toBe(initial.sequence + 1);
  expect(after.result.proof.snapshot).toBe(book.live());
  expect([...after.result.outcomes()]).toEqual([...initial.outcomes()]);
  book.dispose();
});

test('a stopped transfer cannot publish a partial change or lose the last proven value', () => {
  const book = make();
  const old = book.run().result;
  book.edit('A1', number(2));
  expect(() => book.run(undefined, new GraphBudget({ visits: 2 }))).toThrow('work-limit');
  expect(book.ledger.published()).toBe(old);
  expect(book.ledger.cell('Result', 0, 0)).toMatchObject({ previous: expected(1) });
  expect(book.run().result.complete).toBe(true);
  expect(book.read()).toEqual(expected(0.5));
  expect(old.proof.get('Result', 0, 0)).toEqual(expected(1));
  book.dispose();
});

test('formula additions, replacements, deletion and partial requests require a fresh coverage check', () => {
  const book = make();
  book.run();
  book.edit('A1048576', number(2));
  book.run();
  for (const value of [
    { type: 'formula' as const, text: '9' },
    { type: 'formula' as const, text: '8' },
    number(4),
  ]) {
    book.edit('A1', value);
    const actual = book.run().result;
    expect(actual.counts.scanned).toBeGreaterThanOrEqual(1024);
    expect([...actual.outcomes()]).toEqual([...book.run({ kind: 'rebuild' }).result.outcomes()]);
  }
  book.edit('A1', number(15));
  const partial = book.run({ kind: 'cell', sheet: 1, row: 1, col: 0 }).result;
  expect(partial.complete).toBe(false);
  expect(partial.outcome('Result', 0, 0)).toBeUndefined();
  expect(book.ledger.cell('Result', 0, 0)).toMatchObject({ previous: expected(0.25) });
  expect([...book.run().result.outcomes()]).toEqual([
    ...book.run({ kind: 'rebuild' }).result.outcomes(),
  ]);
  book.dispose();
});

test('editing different result pages never needs a periodic coverage scan', () => {
  const book = make(513);
  const before = book.run().result;
  for (let i = 1; i <= 260; i++) {
    const address = ((i * 71) % 512) + 1;
    book.edit('A' + address, number(-i));
    const changed = book.run(undefined, new GraphBudget({ visits: 300 }));
    expect(changed.counts.evaluations).toBe(1);
    expect(changed.result.counts.scanned).toBe(0);
    expect(changed.result.proof.get('Result', address - 1, 0)).toEqual(expected(-1 / i));
    expect(before.proof.get('Result', address - 1, 0)).toEqual(expected(1 / address));
  }
  const snapshot = [...book.ledger.published()!.outcomes()];
  expect(book.ledger.counters()).toMatchObject({ scanned: 513, staged: 773 });
  expect([...book.run({ kind: 'rebuild' }).result.outcomes()]).toEqual(snapshot);
  book.dispose();
}, 15000);

test('changed and unchanged readers in different pages agree with a rebuild', () => {
  const rows: string[] = [];
  for (let i = 1; i <= 520; i++)
    rows.push(
      row(i, [f('A' + i, i % 63 === 0 || i % 64 === 0 ? 'Inputs!A1+' + i : 'Inputs!B1+' + i)])
    );
  const book = session(
    manual([
      { name: 'Inputs', rows: row(1, [c('A1', 1), c('B1', 2)]) },
      { name: 'Result', rows: rows.join('') },
    ])
  );
  const baseline = book.run().result;
  book.edit('A1', number(9));
  const first = book.run();
  expect(first.counts).toMatchObject({ evaluations: 16, reused: 504 });
  expect(first.result.counts.scanned).toBe(0);
  expect([...first.result.outcomes()]).toEqual([
    ...book.run({ kind: 'rebuild' }).result.outcomes(),
  ]);
  book.edit('B1', number(-3));
  const second = book.run();
  expect(second.counts.evaluations).toBe(504);
  expect(second.result.counts.scanned).toBe(520);
  expect([...second.result.outcomes()]).toEqual([
    ...book.run({ kind: 'rebuild' }).result.outcomes(),
  ]);
  expect(baseline.proof.get('Result', 63, 0)).toEqual(expected(65));
  expect(first.result.proof.get('Result', 63, 0)).toEqual(expected(73));
  expect(first.result.proof.get('Result', 64, 0)).toEqual(expected(67));
  expect(second.result.proof.get('Result', 64, 0)).toEqual(expected(62));
  book.dispose();
});

function textBook() {
  const formulas = Array.from({ length: 512 }, (_, i) =>
    row(i + 1, [f('A' + (i + 1), i < 2 ? 'Inputs!A' + (i + 1) : '7')])
  ).join('');
  const writer = writerOf(
    manual([
      {
        name: 'Inputs',
        rows: row(1, [c('A1', 'aa', { t: 'str' })]) + row(2, [c('A2', 'bb', { t: 'str' })]),
      },
      { name: 'Result', rows: formulas },
    ])
  );
  const created = createResultLedger({
    view: writer.view()!,
    writerToken: 1,
    generation: SESSION,
    limits: { maxTextUnits: 4 },
  });
  if (!created.ok) throw Error(created.code);
  const ledger = created.ledger;
  const calc = new WriterCalculation(writer, ledger);
  const job = (budget = new GraphBudget()) => {
    const check = validateCalculationRequest({
      revision: writer.revision,
      job: 'explicit',
      mode: 'manual',
      scope: { kind: 'workbook' },
    });
    if (!check.ok) throw Error(check.code);
    return calc.run(check.request, budget, Date.UTC(2025, 0, 1));
  };
  const complete = (run = job()) => {
    let item = run.next();
    while (!item.done) item = run.next();
    return item.value;
  };
  const set = (address: string, value: string) => edit(writer, address, { type: 'string', value });
  return { writer, ledger, job, complete, set, close: () => calc.dispose() };
}
test('text replacements charge the retained total and reject before publication on excess', () => {
  const book = textBook();
  expect(book.complete()).toMatchObject({ ok: true, counts: { current: 512 } });
  book.set('A1', 'a');
  expect(book.complete()).toMatchObject({ ok: true, result: { counts: { scanned: 0 } } });
  book.set('A2', 'bbb');
  expect(book.complete()).toMatchObject({ ok: true, result: { counts: { scanned: 0 } } });
  const last = book.ledger.published()!;
  expect(last.proof.get('Result', 1, 0)).toEqual(expected('bbb'));
  book.set('A1', 'cc');
  expect(book.complete()).toEqual({ ok: false, code: 'work-limit' });
  expect(book.ledger.published()).toBe(last);
  expect(book.ledger.cell('Result', 0, 0)).toMatchObject({ previous: expected('a') });
  book.set('A2', 'cc');
  expect(book.complete()).toMatchObject({ ok: true, counts: { current: 512 } });
  expect(book.ledger.cell('Result', 0, 0)).toMatchObject({
    state: 'current',
    value: expected('cc'),
  });
  expect(last.proof.get('Result', 0, 0)).toEqual(expected('a'));
  book.close();
});

for (const stop of ['cancel', 'edit', 'lease', 'return']) {
  test('a prepared replacement is private after ' + stop, () => {
    const book = textBook();
    expect(book.complete().ok).toBe(true);
    const original = book.ledger.published();
    book.set('A1', 'q');
    const controller = new AbortController();
    const staged = book.job(new GraphBudget({}, controller.signal));
    expect(staged.next().done).toBe(false);
    expect(book.ledger.counters().staged).toBe(513);
    if (stop === 'return') staged.return({ ok: false, code: 'cancelled' });
    else {
      if (stop === 'edit') book.set('A2', 'w');
      if (stop === 'lease') expect(book.ledger.lease(2, true).ok).toBe(true);
      if (stop === 'cancel') controller.abort();
      expect(book.complete(staged).ok).toBe(false);
    }
    expect(book.ledger.published()).toBe(original);
    expect(original!.proof.get('Result', 0, 0)).toEqual(expected('aa'));
    expect(book.ledger.cell('Result', 0, 0)).toMatchObject({ previous: expected('aa') });
    expect(book.ledger.proof(book.writer.view()!.snapshot!)).toBeNull();
    expect(book.complete()).toMatchObject({ ok: true, counts: { current: 512 } });
    expect(book.ledger.published()!.proof.get('Result', 0, 0)).toEqual(expected('q'));
    expect(book.ledger.published()!.proof.get('Result', 1, 0)).toEqual(
      expected(stop === 'edit' ? 'w' : 'bb')
    );
    book.close();
  });
}
