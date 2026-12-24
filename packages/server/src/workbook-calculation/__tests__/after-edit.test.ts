/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
import { expect, test } from 'bun:test';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import {
  ledgerOf,
  quantityBook,
  writerOf,
} from '../../workbook-results/__tests__/results-fixtures';
import type { WriterInput } from '../../workbook-writer/types';
import { readableRevision } from '../../workbook-writer/reader';
import { saveWorkbookCopy } from '../../workbook-save/save-copy';
import type { CalculationTurns } from '../after-edit';
import { GraphBudget } from '../budget';
import { validateCalculationRequest } from '../request/validate';
import { WriterCalculation, type WriterCalculationResult } from '../writer';

const now = Date.UTC(2026, 2, 2);
const approved = { automatic: true };
function open(bytes = quantityBook(), newBudget = () => new GraphBudget()) {
  const writer = writerOf(bytes);
  const ledger = ledgerOf(writer);
  const engine = new WriterCalculation(writer, ledger);
  const waiting = new Set<() => void>();
  const starts: number[] = [];
  const ends: { revision: number; result: WriterCalculationResult }[] = [];
  const turns: CalculationTurns = {
    post(advance) {
      waiting.add(advance);
      return () => waiting.delete(advance);
    },
    begin(revision) {
      starts.push(revision);
      return { budget: newBudget(), utcMillis: now };
    },
    end(revision, result) {
      ends.push({ revision, result });
    },
  };
  function step() {
    expect(waiting.size).toBe(1);
    const run = waiting.values().next().value!;
    waiting.delete(run);
    run();
  }
  function flush() {
    for (let n = 0; waiting.size && n < 5000; n++) step();
    expect(waiting.size).toBe(0);
  }
  let sequence = 0;
  function input(value: number, ref = 'A1'): WriterInput {
    return {
      kind: 'edit',
      baseRevision: writer.revision,
      ops: [{ op: 'setCellValue', sheet: 'Inputs', ref, value: { type: 'number', value } }],
      selectionBefore: null,
      selectionAfter: null,
    };
  }
  function commit(command: WriterInput) {
    const p = writer.prepare(command);
    if (!p.ok) throw Error(p.code);
    const committed = writer.commit(p.ticket, { sequence: ++sequence });
    if (!committed.ok) throw Error(committed.fault);
  }
  const set = (value: number, ref?: string) => commit(input(value, ref));
  function direct(
    job: 'automatic' | 'explicit' = 'explicit',
    scope: unknown = { kind: 'workbook' }
  ) {
    const v = validateCalculationRequest({
      job,
      revision: writer.revision,
      mode: 'auto',
      scope,
    });
    if (!v.ok) throw Error(v.code);
    return engine.run(v.request, new GraphBudget(), now);
  }
  return {
    writer,
    ledger,
    engine,
    turns,
    waiting,
    starts,
    ends,
    step,
    flush,
    input,
    commit,
    set,
    direct,
  };
}

function finish(work: Generator<void, WriterCalculationResult>) {
  let result = work.next();
  while (!result.done) result = work.next();
  return result.value;
}

test('no implicit work by default and no command can grant approval', () => {
  const s = open();
  expect(s.engine.scheduleAfterEdits(s.turns)).toBe(false);
  s.set(10);
  expect(s.waiting.size).toBe(0);
  expect(finish(s.direct('automatic'))).toEqual({ ok: false, code: 'automatic-not-approved' });
  expect(s.engine.scheduleAfterEdits(s.turns, approved)).toBe(true);
  expect(s.engine.scheduleAfterEdits(s.turns, approved)).toBe(false);
  expect(finish(s.direct('automatic'))).toEqual({ ok: false, code: 'automatic-not-approved' });
  expect(s.waiting.size).toBe(0);
  expect(s.ledger.counters().runs).toBe(0);
});

test('a refusal, a prepared edit, recovery and a no-op never schedule calculation', () => {
  const s = open();
  s.engine.scheduleAfterEdits(s.turns, approved);
  expect(s.writer.prepare({ ...s.input(10), baseRevision: 0 }).ok).toBe(false);
  expect(
    s.writer.replay(s.input(7), { revision: 2, sequence: 1, outcome: 'accepted' })
  ).toMatchObject({
    ok: true,
    revision: 2,
  });
  const noop = s.writer.prepare(s.input(7));
  if (!noop.ok) throw Error(noop.code);
  expect(s.writer.commit(noop.ticket, { sequence: 2 })).toMatchObject({ ok: true, revision: 2 });
  const p = s.writer.prepare(s.input(8));
  if (!p.ok) throw Error(p.code);
  expect(s.waiting.size).toBe(0);
  expect(s.writer.commit(p.ticket, { sequence: 3 }).ok).toBe(true);
  expect(s.starts).toEqual([]);
  s.flush();
  expect(s.starts).toEqual([3]);
  expect(s.ledger.cell('Totals', 0, 1)).toMatchObject({ state: 'current', value: { value: 11 } });
});

for (const mode of ['manual', 'manual ', 'bad']) {
  test('a mode without automatic work leaves the result stale: ' + mode, () => {
    const s = open(quantityBook('calcMode="' + mode + '"'));
    s.engine.scheduleAfterEdits(s.turns, approved);
    s.set(20);
    expect(s.waiting.size).toBe(0);
    expect(s.ledger.status()).toMatchObject({ pending: true, current: false });
  });
}

test('one posted turn reads all inputs, including edit, undo and redo across sheets', () => {
  const s = open();
  s.engine.scheduleAfterEdits(s.turns, approved);
  expect(s.waiting.size).toBe(0);
  s.set(8);
  s.set(9, 'A2');
  expect(s.starts).toEqual([]);
  expect(s.waiting.size).toBe(1);
  s.flush();
  expect(s.starts).toEqual([3]);
  expect(s.ledger.cell('Totals', 0, 2)).toMatchObject({ state: 'current', value: { value: 34 } });
  s.commit({ kind: 'undo', baseRevision: 3 });
  s.flush();
  expect(s.ledger.cell('Totals', 0, 2)).toMatchObject({ state: 'current', value: { value: 22 } });
  s.commit({ kind: 'redo', baseRevision: 4 });
  s.flush();
  expect(s.starts).toEqual([3, 4, 5]);
  expect(s.ledger.cell('Totals', 0, 2)).toMatchObject({ state: 'current', value: { value: 34 } });
  expect(s.ends[2]!.result).toMatchObject({ ok: true, counts: { evaluations: 2 } });
});

test('a second input during warm work keeps the pending readers of both amounts', () => {
  const bytes = buildXlsx({
    sheets: [
      {
        name: 'Inputs',
        rows:
          row(1, [c('A1', 2), '<c r="B1"><f>A1*3</f></c>']) +
          row(2, [c('A2', 5), '<c r="B2"><f>A2*4</f></c>']) +
          row(3, ['<c r="B3"><f>B1+B2</f></c>', '<c r="C3"><f>1+2</f></c>']),
      },
    ],
  });
  const s = open(bytes);
  s.engine.scheduleAfterEdits(s.turns, approved);
  s.set(3);
  s.flush();
  expect(s.ledger.cell('Inputs', 2, 1)).toMatchObject({ state: 'current', value: { value: 29 } });
  s.set(4);
  s.step();
  s.set(7, 'A2');
  expect(s.ledger.cell('Inputs', 2, 1)).toEqual({
    state: 'queued',
    previous: { kind: 'number', value: 29 },
  });
  s.flush();
  expect(s.ends[1]?.result).toEqual({ ok: false, code: 'revision-mismatch' });
  expect(s.ends[2]?.result).toMatchObject({ ok: true, counts: { evaluations: 3, reused: 1 } });
  expect(s.ledger.cell('Inputs', 2, 1)).toMatchObject({ state: 'current', value: { value: 40 } });
});

test('a superseded attempt cannot publish and one replacement covers a thousand changes', () => {
  const s = open();
  s.engine.scheduleAfterEdits(s.turns, approved);
  s.set(7);
  s.step();
  expect(s.starts).toEqual([2]);
  expect(s.ends).toHaveLength(0);
  for (let i = 1; i <= 1000; i++) s.set(i + 20, 'A2');
  expect(s.waiting.size).toBe(1);
  expect(s.ledger.published()).toBeNull();
  s.flush();
  expect(s.ends).toMatchObject([
    { revision: 2, result: { ok: false, code: 'revision-mismatch' } },
    { revision: 1002, result: { ok: true } },
  ]);
  expect(s.starts).toEqual([2, 1002]);
  expect(s.ledger.counters().published).toBe(1);
  expect(s.ledger.cell('Totals', 0, 2)).toMatchObject({ state: 'current', value: { value: 2054 } });
});

test('a request for one cell leaves the other calculations queued', () => {
  const s = open();
  s.engine.scheduleAfterEdits(s.turns, approved);
  s.set(7);
  expect(finish(s.direct('explicit', { kind: 'cell', sheet: 1, row: 0, col: 2 }))).toMatchObject({
    ok: true,
    counts: { current: 2, missing: 4 },
  });
  s.flush();
  expect(s.ends[0]?.result).toMatchObject({
    ok: true,
    counts: { current: 6, missing: 0, evaluations: 4, reused: 2 },
  });
});

test('the saved values come from both edits and opening the copy runs nothing', () => {
  const s = open();
  s.engine.scheduleAfterEdits(s.turns, approved);
  s.set(7);
  s.flush();
  s.set(10);
  s.set(11, 'A2');
  s.flush();
  const saved = saveWorkbookCopy(s.writer, s.ledger, { kind: 'plain', unattended: false });
  if (!saved.ok) throw Error('save refused');
  expect(saved).toMatchObject({ caches: 'current', incomplete: false });
  const reopened = open(saved.bytes);
  reopened.engine.scheduleAfterEdits(reopened.turns, approved);
  const page = readableRevision(reopened.writer.view()!, undefined).cells(
    1,
    { r0: 0, c0: 1, r1: 0, c1: 2 },
    { row: 0, col: 1 },
    2,
    4096
  );
  if (typeof page === 'string') throw Error(page);
  expect(page.cells).toMatchObject(
    [21, 42].map((value) => ({
      origin: 'stored',
      value: { kind: 'number', value },
    }))
  );
  expect(reopened.waiting.size).toBe(0);
  expect(reopened.ledger.counters().runs).toBe(0);
});

test('manual work already covering the pending revision retires the turn', () => {
  const s = open();
  s.engine.scheduleAfterEdits(s.turns, approved);
  s.set(7);
  expect(finish(s.direct()).ok).toBe(true);
  s.flush();
  expect(s.starts).toEqual([]);
  expect(s.ledger.counters().published).toBe(1);
});

test('an edit interrupts a running explicit request and wakes the worker after it releases the graph', () => {
  const s = open();
  s.engine.scheduleAfterEdits(s.turns, approved);
  const job = s.direct();
  expect(job.next().done).toBe(false);
  s.set(12);
  expect(s.waiting.size).toBe(0);
  expect(finish(job)).toEqual({ ok: false, code: 'revision-mismatch' });
  s.flush();
  expect(s.starts).toEqual([2]);
  expect(s.ledger.cell('Totals', 0, 1)).toMatchObject({ state: 'current', value: { value: 15 } });
});

test('a refusal has no automatic retry, and the next edit has a fresh budget', () => {
  let first = true;
  const s = open(quantityBook('calcMode="auto"'), () => {
    const limited = first;
    first = false;
    return new GraphBudget(limited ? { visits: 2 } : {});
  });
  s.engine.scheduleAfterEdits(s.turns, approved);
  s.set(10);
  s.flush();
  expect(s.ends).toEqual([{ revision: 2, result: { ok: false, code: 'work-limit' } }]);
  expect(s.ledger.status().pending).toBe(true);
  s.set(11);
  s.flush();
  expect(s.starts).toEqual([2, 3]);
  expect(s.ledger.cell('Totals', 0, 1)).toMatchObject({ state: 'current', value: { value: 14 } });
});

test('a full queue reports the refused revision before the first turn', () => {
  const s = open();
  s.engine.scheduleAfterEdits(s.turns, approved);
  const post = s.turns.post;
  let attempts = 0;
  s.turns.post = () => {
    attempts++;
    return null;
  };
  s.set(8);
  expect(attempts).toBe(1);
  expect(s.waiting.size).toBe(0);
  expect(s.starts).toEqual([]);
  expect(s.ends).toEqual([{ revision: 2, result: { ok: false, code: 'unavailable' } }]);
  expect(s.ledger.status()).toMatchObject({ pending: true, current: false });
  expect(s.ledger.published()).toBeNull();
  s.turns.post = post;
  s.set(9, 'A2');
  s.flush();
  expect(s.starts).toEqual([3]);
  expect(s.ends).toHaveLength(2);
  expect(s.ends[1]).toMatchObject({ revision: 3, result: { ok: true } });
  expect(s.ledger.cell('Totals', 0, 2)).toMatchObject({ state: 'current', value: { value: 34 } });
});

test('a refused replacement reports its own revision after the old attempt stops', () => {
  const s = open();
  s.engine.scheduleAfterEdits(s.turns, approved);
  s.set(8);
  s.step();
  s.set(9, 'A2');
  s.turns.post = () => null;
  s.flush();
  expect(s.starts).toEqual([2]);
  expect(s.ends).toEqual([
    { revision: 2, result: { ok: false, code: 'revision-mismatch' } },
    { revision: 3, result: { ok: false, code: 'unavailable' } },
  ]);
  expect(s.ledger.published()).toBeNull();
  expect(s.ledger.status()).toMatchObject({ pending: true, current: false });
  expect(finish(s.direct()).ok).toBe(true);
  expect(s.ledger.cell('Totals', 0, 2)).toMatchObject({ state: 'current', value: { value: 34 } });
  expect(s.waiting.size).toBe(0);
  expect(s.ends).toHaveLength(2);
});

test('a full queue ends a paused job without retrying or blocking later changes', () => {
  const s = open();
  s.engine.scheduleAfterEdits(s.turns, approved);
  s.set(8);
  const post = s.turns.post;
  s.turns.post = () => null;
  s.step();
  expect(s.ends).toEqual([{ revision: 2, result: { ok: false, code: 'unavailable' } }]);
  expect(s.waiting.size).toBe(0);
  expect(s.ledger.status().pending).toBe(true);
  expect(s.ledger.published()).toBeNull();
  s.turns.post = post;
  s.set(12);
  s.flush();
  expect(s.ledger.cell('Totals', 0, 1)).toMatchObject({ state: 'current', value: { value: 15 } });
});

test('an aborted calculation cannot publish an older quantity', () => {
  const controller = new AbortController();
  const s = open(quantityBook(), () => new GraphBudget({}, controller.signal));
  s.engine.scheduleAfterEdits(s.turns, approved);
  s.set(7);
  s.step();
  controller.abort();
  s.flush();
  expect(s.ends).toEqual([{ revision: 2, result: { ok: false, code: 'cancelled' } }]);
  expect(s.ledger.published()).toBeNull();
  expect(s.ledger.status().pending).toBe(true);
});

test('closing a paused job withdraws its turn and leaves no current result', () => {
  const s = open();
  s.engine.scheduleAfterEdits(s.turns, approved);
  s.set(12);
  s.step();
  const late = s.waiting.values().next().value!;
  s.engine.dispose();
  late();
  expect(s.ends).toEqual([{ revision: 2, result: { ok: false, code: 'cancelled' } }]);
  expect(s.ledger.published()).toBeNull();
  expect(s.waiting.size).toBe(0);
  expect(s.engine.scheduleAfterEdits(s.turns, approved)).toBe(false);
});

test('autoNoTable updates quantities without using a data table or its cached dependents', () => {
  const rows =
    row(1, [c('A1', 1), '<c r="B1"><f>A1*5</f></c>']) +
    row(2, [
      c('A2', 1),
      '<c r="B2"><f t="dataTable" ref="B2:B4" r1="A1"/><v>85</v></c>',
      '<c r="C2"><f>B2+1</f><v>86</v></c>',
    ]);
  const s = open(
    buildXlsx({ calcPr: 'calcMode="autoNoTable"', sheets: [{ name: 'Inputs', rows }] })
  );
  s.engine.scheduleAfterEdits(s.turns, approved);
  s.set(4);
  s.flush();
  expect(s.ends[0]!.result).toMatchObject({
    ok: true,
    diagnostic: 'excluded-by-mode',
    counts: { current: 1, held: 2, evaluations: 1 },
  });
  expect(s.ledger.cell('Inputs', 0, 1)).toMatchObject({ state: 'current', value: { value: 20 } });
  expect(s.ledger.proof(s.writer.view()!.snapshot!)?.get('Inputs', 1, 2)).toBeUndefined();
  expect(s.waiting.size).toBe(0);
});
