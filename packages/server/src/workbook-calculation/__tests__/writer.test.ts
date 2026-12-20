/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Pin x:calcPr and x:workbookPr together with the cells of the request
// (CT_CalcPr, 18.2.2; CT_WorkbookPr, 18.2.28). The session is disposable,
// just as the worker is. These tests use no timers or external data.
import { expect, test } from 'bun:test';
import { readZip, writeZip } from '@eigenpal/ooxml-core';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import {
  edit,
  ledgerOf,
  quantityBook,
  totals,
  writerOf,
} from '../../workbook-results/__tests__/results-fixtures';
import { readableRevision } from '../../workbook-writer/reader';
import { GraphBudget } from '../budget';
import { WriterCalculation } from '../writer';
import { validateCalculationRequest } from '../request/validate';

const utc = Date.UTC(2025, 0, 1, 6);
function finish<T>(job: Generator<void, T>) {
  let x = job.next();
  while (!x.done) x = job.next();
  return x.value;
}
function book(bytes = quantityBook('calcMode="manual"'), maxResults?: number) {
  const writer = writerOf(bytes);
  const ledger = ledgerOf(writer, maxResults ? { maxResults } : {});
  const engine = new WriterCalculation(writer, ledger);
  const set = (v: number) => edit(writer, 'A1', { type: 'number', value: v });
  function job(scope: unknown = { kind: 'workbook' }, budget = new GraphBudget(), millis = utc) {
    const checked = validateCalculationRequest({
      scope,
      revision: writer.revision,
      job: 'explicit',
      mode: 'manual',
    });
    if (!checked.ok) throw Error(checked.code);
    return engine.run(checked.request, budget, millis);
  }
  return {
    writer,
    ledger,
    engine,
    set,
    job,
    run: (...args: Parameters<typeof job>) => finish(job(...args)),
  };
}
const full = { kind: 'full' };
test('cancellation before a warm read returns a refusal and keeps the previous proof', () => {
  const b = book();
  expect(b.run().ok).toBe(true);
  const proof = b.ledger.published();
  expect(b.run(undefined, new GraphBudget({}, AbortSignal.abort()))).toEqual({
    ok: false,
    code: 'cancelled',
  });
  expect(b.ledger.published()).toBe(proof);
  expect(b.run()).toMatchObject({ ok: true, counts: { evaluations: 0 } });
});

const choice = (inside: string, fallback = '') =>
  '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:axis="urn:xlsx-editor.dev:fixtures:axis">' +
  '<mc:Choice Requires="axis">' +
  inside +
  '</mc:Choice><mc:Fallback>' +
  fallback +
  '</mc:Fallback></mc:AlternateContent>';

test('a date base in a choice cannot settle the date base of its empty fallback', () => {
  const zip = readZip(workbook('', ['TODAY()']));
  if (!zip.ok) throw Error('zip');
  const files = new Map(zip.entries);
  const key = '/xl/workbook.xml';
  const xml = new TextDecoder().decode(files.get(key));
  expect(xml).toContain('<workbookPr/>');
  files.set(
    key,
    new TextEncoder().encode(xml.replace('<workbookPr/>', choice('<workbookPr date1904="1"/>')))
  );
  const b = book(writeZip(files));
  expect(b.run()).toEqual({ ok: false, code: 'settings-conflict' });
  expect(b.ledger.published()).toBeNull();
});
test('a formula outside the cell index makes the result incomplete', () => {
  const rows =
    row(1, [c('A1', 21)]) +
    choice(row(2, [c('A2', 125, { f: '5*25' })]), row(2, [c('A2', 89, { f: '90-1' })]));
  const b = book(buildXlsx({ calcPr: 'calcMode="manual"', sheets: [{ name: 'Inputs', rows }] }));
  expect(b.run()).toMatchObject({
    ok: true,
    diagnostic: 'incomplete-snapshot',
    result: { complete: false },
    counts: { current: 0, missing: 0, unsupported: 0 },
  });
});
test('an edit supersedes staged results and the next request includes both invalidations', () => {
  const b = book();
  expect(b.run()).toMatchObject({ ok: true, result: { sequence: 1 } });
  b.set(4);
  const pending = b.job();
  expect(pending.next().done).toBe(false);
  expect(b.run()).toEqual({ ok: false, code: 'unavailable' });
  expect(b.ledger.published()?.sequence).toBe(1);
  b.set(7);
  expect(finish(pending)).toEqual({ ok: false, code: 'revision-mismatch' });
  expect(b.ledger.published()?.sequence).toBe(1);
  expect(b.run()).toMatchObject({
    ok: true,
    result: { sequence: 2 },
    counts: { evaluations: 2, reused: 4 },
  });
  expect(b.ledger.cell('Totals', 0, 2)).toMatchObject({
    state: 'current',
    value: { kind: 'number', value: 20 },
  });
});
test('closing a suspended generator or cancelling before publication leaves the previous proof', () => {
  for (const stop of ['cancel', 'return', 'dispose']) {
    const b = book();
    expect(b.run().ok).toBe(true);
    const previous = b.ledger.published();
    b.set(4);
    const c = new AbortController();
    const pending = b.job(undefined, new GraphBudget({}, c.signal));
    expect(pending.next().done).toBe(false);
    if (stop === 'return') pending.return({ ok: false, code: 'cancelled' });
    else if (stop === 'cancel') {
      c.abort();
      expect(finish(pending)).toEqual({ ok: false, code: 'cancelled' });
    } else {
      b.engine.dispose();
      expect(finish(pending)).toEqual({ ok: false, code: 'revision-mismatch' });
    }
    expect(b.ledger.published()).toBe(previous);
    expect(b.ledger.proof(b.writer.view()!.snapshot!)).toBeNull();
    if (stop !== 'dispose') expect(b.run()).toMatchObject({ ok: true, counts: { evaluations: 2 } });
  }
});
test('a failed attempt cannot publish a subset or leave the session busy', () => {
  const b = book();
  expect(b.run(undefined, new GraphBudget({ visits: 2 }))).toEqual({
    ok: false,
    code: 'work-limit',
  });
  expect(b.ledger.published()).toBeNull();
  expect(b.run()).toMatchObject({ ok: true, result: { complete: true } });
  const small = book(undefined, 2);
  expect(small.run()).toEqual({ ok: false, code: 'work-limit' });
  expect(small.ledger.published()).toBeNull();
  expect(small.run({ kind: 'cell', sheet: 1, row: 0, col: 2 })).toMatchObject({
    ok: true,
    counts: { current: 2, missing: 4 },
  });
});
test('an explicit scope preserves omitted work for a later workbook request', () => {
  const b = book();
  expect(b.run({ kind: 'cell', sheet: 1, row: 0, col: 2 })).toMatchObject({
    ok: true,
    diagnostic: 'excluded-by-mode',
    counts: { current: 2, missing: 4 },
  });
  expect(b.ledger.cell('Totals', 0, 2)).toMatchObject({
    state: 'current',
    value: { kind: 'number', value: 10 },
  });
  expect(b.run()).toMatchObject({
    ok: true,
    diagnostic: null,
    counts: { current: 6, errors: 1, evaluations: 4, reused: 2 },
  });
  expect(b.run(full)).toMatchObject({
    ok: true,
    counts: { current: 6, errors: 1, evaluations: 6, reused: 0 },
  });
});
function workbook(props: string, formulas: string[], date1904 = false) {
  return buildXlsx({
    calcPr: 'calcMode="manual" ' + props,
    date1904,
    sheets: [
      {
        name: 'Inputs',
        rows: row(
          1,
          formulas.map((f, i) => c(String.fromCharCode(i + 65) + '1', 0, { f }))
        ),
      },
    ],
  });
}
test('every volatile read uses one UTC instant and the selected workbook epoch', () => {
  for (const [date1904, serial] of [
    [false, 45658],
    [true, 44196],
  ] as const) {
    const b = book(workbook('', ['NOW()', 'TODAY()', 'A1-B1'], date1904));
    for (const delta of [0, 1]) {
      expect(b.run(undefined, undefined, utc + delta * 86_400_000)).toMatchObject({
        ok: true,
        counts: { evaluations: 3 },
      });
      for (const [col, value] of [serial + delta + 0.25, serial + delta, 0.25].entries()) {
        expect(b.ledger.cell('Inputs', 0, col)).toMatchObject({
          state: 'current',
          value: { kind: 'number', value },
        });
      }
    }
  }
});
test('unsupported precision is refused before a run and iteration never publishes a guess', () => {
  for (const [attr, code] of [
    ['fullPrecision="0"', 'precision-unverified'],
    ['iterate="invalid"', 'settings-conflict'],
  ] as const) {
    const b = book(workbook(attr, ['1+2']));
    expect(b.run()).toEqual({ ok: false, code });
    expect(b.ledger.published()).toBeNull();
  }
  for (const iterate of [false, true]) {
    const b = book(workbook('iterate="' + Number(iterate) + '"', ['B1', 'A1', '1+2']));
    expect(b.run()).toMatchObject({
      ok: true,
      diagnostic: iterate ? 'iteration-unverified' : 'circular-reference',
      counts: { participants: 2, current: 1, unsupported: 2 },
    });
    expect(b.ledger.cell('Inputs', 0, 0).state).toBe('unsupported');
  }
});
test('an unfinished coverage check cannot publish or reuse an earlier proof', () => {
  const rows = [row(1, [c('A1', 8), c('B1', 16, { f: 'A1*2' })])];
  for (let i = 2; i <= 513; i++) rows.push(row(i, [c('A' + i, i)]));
  const b = book(
    buildXlsx({ calcPr: 'calcMode="manual"', sheets: [{ name: 'Inputs', rows: rows.join('') }] })
  );
  expect(b.run().ok).toBe(true);
  const old = b.ledger.published();
  b.set(9);
  const budget = new GraphBudget({ visits: 500 });
  expect(b.run(undefined, budget)).toEqual({ ok: false, code: 'work-limit' });
  expect(b.ledger.published()).toBe(old);
  const retry = b.run();
  if (!retry.ok) throw Error(retry.code);
  expect(retry.counts.visits).toBeGreaterThan(512);
  expect(b.ledger.cell('Inputs', 0, 1)).toMatchObject({
    state: 'current',
    value: { kind: 'number', value: 18 },
  });
});
test('a prepared proof cannot outlive its run or omit a later batch', () => {
  const b = book();
  b.ledger.request();
  const pin = b.ledger.begin();
  if (!pin.ok) throw Error(pin.code);
  const entries = totals();
  expect(b.ledger.stage(pin.ticket, entries.slice(0, 1)).ok).toBe(true);
  const first = finish(b.ledger.prepare(pin.ticket, 100));
  if (!first.ok) throw Error(first.code);
  expect(b.ledger.stage(pin.ticket, entries.slice(1)).ok).toBe(true);
  expect(first.commit()).toEqual({ ok: false, code: 'busy' });
  expect(b.ledger.published()).toBeNull();
  const next = finish(b.ledger.prepare(pin.ticket, 100));
  if (!next.ok) throw Error(next.code);
  expect(next.commit()).toMatchObject({ ok: true, generation: { sequence: 1, complete: true } });
  expect(next.commit()).toEqual({ ok: false, code: 'run-ended' });
});
test('a clock change can expire another cell without a committed edit', () => {
  const b = book(workbook('', ['TODAY()', 'A1+1']));
  expect(b.run()).toMatchObject({ ok: true, counts: { current: 2 } });
  const refresh = b.run({ kind: 'cell', sheet: 0, row: 0, col: 0 }, undefined, utc + 86_400_000);
  expect(refresh).toMatchObject({
    ok: true,
    run: 'dirty',
    counts: { current: 1, held: 1, missing: 1 },
  });
  const page = readableRevision(b.writer.view()!, b.ledger.published()).cells(
    0,
    { r0: 0, c0: 0, r1: 0, c1: 1 },
    { row: 0, col: 0 },
    2,
    4096
  );
  if (typeof page === 'string') throw Error(page);
  expect(page.cells).toMatchObject([
    { origin: 'proven', stale: false, value: { kind: 'number', value: 45659 } },
    { origin: 'stored', stale: true },
  ]);
});
