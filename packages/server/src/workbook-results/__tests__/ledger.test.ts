/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The result ledger of server task 2.4 (design section 2, steps 3 to 5, and section 7): imported
// caches are never proven, nothing calculates on its own, a generation is immutable and pinned to
// one snapshot, lease and logical revision, and publication is atomic. Every result is supplied:
// no evaluator runs. The cached `x:v` of a formula cell (ECMA-376 Part 1, 18.3.1.96) is the
// imported cache.
import { describe, expect, test } from 'bun:test';
import { buildXlsx, row } from '../../../../../scripts/fixtures/builder.ts';
import { provenCellSource } from '../../workbook-source/proven-source';
import { readStoredPage } from '../../workbook-source/read-pages';
import type { SessionGeneration } from '../../workbook-command/types';
import { createResultLedger } from '../ledger';
import type { LedgerRefusalCode, SuppliedResult } from '../types';
import { calculate, edit, ledgerOf, totals, undo, writerOf } from './results-fixtures';

const B1 = ['Totals', 0, 1] as const;
const four = { type: 'number', value: 4 } as const;

/** A ledger after one accepted edit (revision 2), and its writer. */
function edited() {
  const w = writerOf();
  const ledger = ledgerOf(w);
  edit(w, 'A3', four);
  expect(ledger.observe(w.view()!)).toEqual({ ok: true, advanced: true });
  return { w, ledger };
}

function begun(ledger: ReturnType<typeof ledgerOf>) {
  expect(ledger.request().ok).toBe(true);
  const b = ledger.begin();
  if (!b.ok) throw new Error(b.code);
  return b.ticket;
}

describe('stored values at open', () => {
  test('an imported cache is never proven, and nothing calculates on its own', () => {
    const w = writerOf();
    const ledger = ledgerOf(w);
    const snapshot = w.view()!.snapshot!;
    expect(ledger.cell(...B1)).toEqual({ state: 'stored' });
    expect(ledger.proof(snapshot)).toBeNull();
    // The proven source withholds the imported cache 999 of B1.
    const source = provenCellSource(snapshot, ledger.proof(snapshot));
    expect(source.ok && source.source.cell(...B1)).toMatchObject({ kind: 'formula', stored: null });
    // Edits start nothing: no request, no run.
    edit(w, 'A3', four);
    ledger.observe(w.view()!);
    edit(w, 'A1', { type: 'number', value: 7 });
    ledger.observe(w.view()!);
    expect(ledger.begin()).toEqual({ ok: false, code: 'not-requested' });
    expect(ledger.counters()).toMatchObject({ runs: 0, published: 0 });
    expect(ledger.status()).toMatchObject({ revision: 3, activity: 'idle', pending: true });
    expect(ledger.cell(...B1)).toEqual({ state: 'stale', previous: null });
  });

  test('a supplied result equal to the imported cache is still a new result', () => {
    const w = writerOf();
    const ledger = ledgerOf(w);
    const g = calculate(ledger, totals(999));
    expect(ledger.cell(...B1)).toEqual({
      state: 'current',
      value: { kind: 'number', value: 999 },
      sequence: g.sequence,
    });
  });
});

describe('an explicit run and its publication', () => {
  test('a complete run reads its proof in sheet and cell order, including the last row', () => {
    const bytes = buildXlsx({
      sheets: [
        {
          name: 'Sales',
          rows:
            row(1, ['<c r="A1"><f>1</f></c>']) +
            row(1048576, ['<c r="A1048576"><f>2</f></c>', '<c r="XFD1048576"><f>3</f></c>']),
        },
        { name: 'Inputs', rows: '' },
        { name: 'Costs', rows: row(1, ['<c r="A1"><f>4</f></c>']) },
      ],
    });
    const cells: [string, number, number, number][] = [
      ['Sales', 0, 0, 1],
      ['Sales', 1048575, 0, 2],
      ['Sales', 1048575, 16383, 3],
      ['Costs', 0, 0, 4],
    ];
    const results: SuppliedResult[] = cells.map(([sheet, row, col, value]) => ({
      sheet,
      row,
      col,
      formula: String(value),
      result: { kind: 'number', value },
    }));
    const writer = writerOf(bytes);
    const ledger = ledgerOf(writer);
    const complete = calculate(ledger, results.reverse());
    expect(complete.complete).toBe(true);
    expect(complete.counts).toEqual({ current: 4, unsupported: 0, missing: 0, scanned: 4 });
    expect(complete.outcome('Sales', 0, 1)).toBeUndefined();
    expect(complete.outcome('Sales', 1048576, 0)).toBeUndefined();
    edit(writer, 'A1', four);
    ledger.observe(writer.view()!);
    const partial = calculate(ledger, [
      results[0]!,
      { ...results[1]!, result: { kind: 'unsupported', reason: 'input-not-calculated' } },
      results[3]!,
    ]);
    expect([...partial.outcomes()].map((c) => [c.sheet, c.row, c.col, c.outcome.kind])).toEqual([
      ['Sales', 0, 0, 'current'],
      ['Sales', 1048575, 16383, 'unsupported'],
      ['Costs', 0, 0, 'current'],
    ]);
    for (const [sheet, r, col] of cells) {
      const read = complete.outcome(sheet, r, col);
      expect(read?.kind === 'current' && read.value).toBe(complete.proof.get(sheet, r, col)!);
    }
    expect(
      [...complete.outcomes()].map(({ sheet, row, col, outcome }) => [
        sheet,
        row,
        col,
        outcome.kind === 'current' && outcome.value.kind === 'number' && outcome.value.value,
      ])
    ).toEqual(cells);
  });

  test('the generation is pinned, typed, complete and immutable', () => {
    const { w, ledger } = edited();
    const snapshot = w.view()!.snapshot!;
    expect(ledger.request()).toEqual({ ok: true, state: 'queued' });
    const b = ledger.begin();
    if (!b.ok) throw new Error(b.code);
    expect(b.ticket.identity as unknown).toEqual({
      generation: 'session-1',
      writerToken: 1,
      revision: 2,
      runId: 1,
    });
    expect(b.ticket.snapshot).toBe(snapshot);
    expect(ledger.cell(...B1)).toEqual({ state: 'calculating', previous: null });
    expect(ledger.check(b.ticket)).toBe('live');
    expect(ledger.stage(b.ticket, totals(9))).toEqual({ ok: true, staged: 6 });
    const done = ledger.publish(b.ticket);
    if (!done.ok) throw new Error(done.code);
    const g = done.generation;
    expect(g).toMatchObject({ sequence: 1, complete: true, scanLimited: false });
    expect(g.counts).toEqual({ current: 6, unsupported: 0, missing: 0, scanned: 6 });
    expect(g.proof.generation).toBe(1);
    expect(g.proof.snapshot).toBe(snapshot);
    expect([...g.outcomes()].map((o) => o.outcome)).toEqual([
      { kind: 'current', value: { kind: 'number', value: 9 } },
      { kind: 'current', value: { kind: 'number', value: 18 } },
      { kind: 'current', value: { kind: 'number', value: 49 } },
      { kind: 'current', value: { kind: 'string', text: 'ab' } },
      { kind: 'current', value: { kind: 'boolean', value: true } },
      { kind: 'current', value: { kind: 'error', code: '#DIV/0!' } },
    ]);
    // Immutable: the generation, its lists and its outcomes are frozen.
    expect(Object.isFrozen(g) && Object.isFrozen(g.sheets) && Object.isFrozen(g.counts)).toBe(true);
    for (const o of g.outcomes()) expect(Object.isFrozen(o.outcome)).toBe(true);
    expect(() => {
      (g as { complete: boolean }).complete = false;
    }).toThrow();
    expect(ledger.status()).toMatchObject({ current: true, pending: false, activity: 'idle' });
    expect(ledger.counters()).toMatchObject({ runs: 1, published: 1, staged: 6 });
  });

  test('the read path and later runs take the current values as proven', () => {
    const { w, ledger } = edited();
    calculate(ledger, totals(9));
    const snapshot = w.view()!.snapshot!;
    const proof = ledger.proof(snapshot)!;
    const page = readStoredPage(snapshot, proof, {
      revision: snapshot.revision,
      generation: proof.generation,
      sheet: 1,
      r0: 0,
      c0: 1,
      r1: 0,
      c1: 1,
    });
    expect(page.ok && page.page.cells[0]).toMatchObject({
      origin: 'proven',
      stale: false,
      value: { kind: 'number', value: 9 },
    });
    const source = provenCellSource(snapshot, proof);
    expect(source.ok && source.source.cell(...B1)).toMatchObject({
      stored: { kind: 'number', value: 9 },
    });
  });

  test('a proven current revision is not calculated again', () => {
    const { ledger } = edited();
    calculate(ledger);
    expect(ledger.request()).toEqual({ ok: true, state: 'current' });
    expect(ledger.begin()).toEqual({ ok: false, code: 'not-requested' });
    expect(ledger.counters().runs).toBe(1);
  });

  test('an unsupported result is a diagnostic, never proven, and leaves the sheet incomplete', () => {
    const { w, ledger } = edited();
    const results = totals();
    results[1] = {
      ...results[1]!,
      result: { kind: 'unsupported', reason: 'input-not-calculated', subject: 'B1' },
    };
    const g = calculate(ledger, results.slice(0, 5));
    expect(g.complete).toBe(false);
    expect(g.counts).toEqual({ current: 4, unsupported: 1, missing: 1, scanned: 6 });
    expect(g.sheets.map((s) => [s.id, s.complete])).toEqual([
      ['Inputs', true],
      ['Totals', false],
      ['Notes', true],
    ]);
    expect(ledger.cell('Totals', 0, 2)).toEqual({
      state: 'unsupported',
      result: { kind: 'unsupported', reason: 'input-not-calculated', subject: 'B1' },
      sequence: 1,
      previous: null,
    });
    // G1 has no result: not current.
    expect(ledger.cell('Totals', 0, 6)).toEqual({ state: 'stale', previous: null });
    expect(g.proof.get('Totals', 0, 2)).toBeUndefined();
    expect(g.proof.size).toBe(4);
    expect(ledger.proof(w.view()!.snapshot!)).toBe(g.proof);
  });
});

describe('rejected results', () => {
  const cases: [string, (r: SuppliedResult[]) => SuppliedResult[], LedgerRefusalCode][] = [
    ['another formula text', (r) => [{ ...r[0]!, formula: 'SUM(Inputs!A1:A2)' }], 'wrong-formula'],
    ['a value cell', (r) => [{ ...r[0]!, sheet: 'Inputs', col: 0 }], 'not-formula'],
    ['an empty cell', (r) => [{ ...r[0]!, col: 9 }], 'not-formula'],
    ['an unknown sheet', (r) => [{ ...r[0]!, sheet: 'Missing' }], 'not-formula'],
    ['a prototype key as a sheet', (r) => [{ ...r[0]!, sheet: '__proto__' }], 'not-formula'],
    ['a column past the grid', (r) => [{ ...r[0]!, col: 16_384 }], 'not-formula'],
    ['two results for one cell', (r) => [r[0]!, r[0]!], 'duplicate-result'],
    [
      'an infinite number',
      (r) => [{ ...r[0]!, result: { kind: 'number', value: Infinity } }],
      'bad-result',
    ],
    [
      'an unknown error value',
      (r) => [{ ...r[0]!, result: { kind: 'error', code: '#BAD!' as '#N/A' } }],
      'bad-result',
    ],
    [
      'an unknown unsupported reason',
      (r) => [{ ...r[0]!, result: { kind: 'unsupported', reason: 'guess' as 'no-clock' } }],
      'bad-result',
    ],
    [
      'a long unsupported subject',
      (r) => [
        {
          ...r[0]!,
          result: { kind: 'unsupported', reason: 'unknown-input', subject: 'x'.repeat(65) },
        },
      ],
      'bad-result',
    ],
  ];
  for (const [name, change, code] of cases)
    test(`${name}: the whole run is rejected and nothing is published`, () => {
      const { w, ledger } = edited();
      const first = calculate(ledger, totals(5));
      // A later revision with a run that stages one good result, then a bad one.
      edit(w, 'A1', { type: 'number', value: 10 });
      ledger.observe(w.view()!);
      const t = begun(ledger);
      expect(ledger.stage(t, totals().slice(2, 3)).ok).toBe(true);
      expect(ledger.stage(t, change(totals()))).toEqual({ ok: false, code });
      expect(ledger.publish(t)).toEqual({ ok: false, code: 'run-ended' });
      // The previous generation stays published, and stale.
      expect(ledger.published()).toBe(first);
      expect(ledger.status()).toMatchObject({ current: false, last: { end: 'rejected' } });
      expect(ledger.cell(...B1)).toEqual({
        state: 'failed',
        previous: { kind: 'number', value: 5 },
      });
      // Not retried on its own.
      expect(ledger.begin()).toEqual({ ok: false, code: 'not-requested' });
    });

  test('a result count or text above the limit rejects the run', () => {
    const w = writerOf();
    const ledger = ledgerOf(w, { maxResults: 2 });
    const t = begun(ledger);
    expect(ledger.stage(t, totals())).toEqual({ ok: false, code: 'too-many-results' });
    const made = createResultLedger({
      generation: 'session-1' as SessionGeneration,
      writerToken: 1,
      view: w.view()!,
      limits: { maxTextUnits: 1 },
    });
    if (!made.ok) throw new Error(made.code);
    const t2 = begun(made.ledger);
    expect(made.ledger.stage(t2, totals().slice(3, 4))).toEqual({
      ok: false,
      code: 'too-many-results',
    });
  });

  test('a getter that answers twice cannot change a checked result', () => {
    const { ledger } = edited();
    const t = begun(ledger);
    let reads = 0;
    const result = {
      kind: 'number',
      get value() {
        reads += 1;
        return reads === 1 ? 5 : Number.NaN;
      },
    } as unknown as SuppliedResult['result'];
    expect(ledger.stage(t, [{ ...totals()[0]!, result }]).ok).toBe(true);
    const done = ledger.publish(t);
    expect(done.ok && done.generation.outcome(...B1)).toEqual({
      kind: 'current',
      value: { kind: 'number', value: 5 },
    });
    expect(reads).toBe(1);
  });

  test('host limits above the defaults, and bad tokens, are refused', () => {
    const view = writerOf().view()!;
    const generation = 'session-1' as SessionGeneration;
    for (const init of [
      { generation, writerToken: 1, view, limits: { maxResults: 1e9 } },
      { generation, writerToken: 0, view },
      { generation, writerToken: 1, view, baseline: 2 },
    ])
      expect(createResultLedger(init)).toEqual({ ok: false, code: 'bad-argument' });
  });
});

describe('wrong generations and identities', () => {
  test('a run of an older revision cannot publish; the request moves to the new revision', () => {
    const { w, ledger } = edited();
    const old = begun(ledger);
    expect(ledger.stage(old, totals(5)).ok).toBe(true);
    edit(w, 'A1', { type: 'number', value: 10 });
    ledger.observe(w.view()!);
    expect(ledger.check(old)).toBe('stale-revision');
    expect(ledger.cell(...B1)).toEqual({ state: 'queued', previous: null });
    expect(ledger.begin()).toEqual({ ok: false, code: 'busy' });
    expect(ledger.publish(old)).toEqual({ ok: false, code: 'stale-revision' });
    expect(ledger.published()).toBeNull();
    expect(ledger.status().last).toMatchObject({ runId: 1, revision: 2, end: 'superseded' });
    // One run and one waiting request: the next run covers the later edit.
    const next = ledger.begin();
    if (!next.ok) throw new Error(next.code);
    expect(next.ticket.identity).toMatchObject({ revision: 3, runId: 2 });
    expect(ledger.stage(next.ticket, totals(17)).ok).toBe(true);
    expect(ledger.publish(next.ticket).ok).toBe(true);
    expect(ledger.cell(...B1)).toMatchObject({ state: 'current', value: { value: 17 } });
  });

  test('a published run cannot publish again, and a late result after an undo is refused', () => {
    const { w, ledger } = edited();
    const t = begun(ledger);
    ledger.stage(t, totals(9));
    const first = ledger.publish(t);
    expect(first.ok).toBe(true);
    expect(ledger.publish(t)).toEqual({ ok: false, code: 'run-ended' });
    expect(ledger.stage(t, totals(9))).toEqual({ ok: false, code: 'run-ended' });
    undo(w);
    ledger.observe(w.view()!);
    // The undo is a new revision: the generation of revision 2 is stale, never current.
    expect(ledger.status()).toMatchObject({ revision: 3, current: false, pending: true });
    expect(ledger.cell(...B1)).toEqual({ state: 'stale', previous: { kind: 'number', value: 9 } });
    expect(ledger.proof(w.view()!.snapshot!)).toBeNull();
  });

  test('a renewed lease fences the running run', () => {
    const { ledger } = edited();
    const t = begun(ledger);
    ledger.stage(t, totals());
    expect(ledger.lease(5, true)).toEqual({ ok: true });
    expect(ledger.publish(t)).toEqual({ ok: false, code: 'wrong-lease' });
    expect(ledger.status().last).toMatchObject({ end: 'lease-lost' });
    const next = ledger.begin();
    expect(next.ok && next.ticket.identity.writerToken).toBe(5);
    expect(ledger.lease(5, true)).toEqual({ ok: false, code: 'bad-argument' });
  });

  test('a lease held by another worker closes the ledger', () => {
    const { w, ledger } = edited();
    const g = calculate(ledger);
    expect(ledger.lease(2, false)).toEqual({ ok: true });
    expect(ledger.status().state).toBe('closed');
    expect(ledger.proof(g.snapshot)).toBeNull();
    expect(ledger.request()).toEqual({ ok: false, code: 'closed' });
    expect(ledger.observe(w.view()!)).toEqual({ ok: false, code: 'closed' });
    expect(ledger.saveFacts().current).toBeNull();
  });

  test('a ticket of another session generation is not a run of this ledger', () => {
    const { w, ledger } = edited();
    const other = ledgerOf(w, { generation: 'session-2' as SessionGeneration });
    const foreign = begun(other);
    begun(ledger);
    expect(ledger.stage(foreign, totals())).toEqual({ ok: false, code: 'unknown-run' });
    expect(ledger.publish(foreign)).toEqual({ ok: false, code: 'unknown-run' });
    expect(ledger.check(foreign)).toBe('unknown-run');
  });

  test('views must move forward, and a no-op keeps its view', () => {
    const w = writerOf();
    const ledger = ledgerOf(w);
    const first = w.view()!;
    edit(w, 'A3', four);
    ledger.observe(w.view()!);
    expect(ledger.observe(first)).toEqual({ ok: false, code: 'revision-order' });
    expect(ledger.observe(w.view()!)).toEqual({ ok: true, advanced: false });
    // The same revision of another open: another snapshot.
    const twin = writerOf();
    edit(twin, 'A3', four);
    expect(ledger.observe(twin.view()!)).toEqual({ ok: false, code: 'revision-order' });
  });
});

describe('cancellation', () => {
  test('a cancelled run keeps the work pending and does not restart', () => {
    const { ledger } = edited();
    const t = begun(ledger);
    expect(ledger.end(t, 'cancelled')).toEqual({ ok: true });
    expect(ledger.check(t)).toBe('run-ended');
    expect(ledger.cell(...B1)).toEqual({ state: 'cancelled', previous: null });
    expect(ledger.status()).toMatchObject({ pending: true, activity: 'idle' });
    expect(ledger.begin()).toEqual({ ok: false, code: 'not-requested' });
    expect(ledger.end(t, 'cancelled')).toEqual({ ok: false, code: 'run-ended' });
  });

  test('a timeout or a lost worker is a failure, never retried on its own', () => {
    for (const end of ['timeout', 'worker-lost'] as const) {
      const { ledger } = edited();
      const t = begun(ledger);
      ledger.end(t, end);
      expect(ledger.cell(...B1)).toEqual({ state: 'failed', previous: null });
      expect(ledger.saveFacts().lastEnd).toBe(end);
      expect(ledger.begin()).toEqual({ ok: false, code: 'not-requested' });
    }
  });

  test('a withdrawn run leaves each state, and never hides an unfinished generation', () => {
    const { ledger } = edited();
    const before = ledger.status();
    expect(ledger.end(begun(ledger), 'withdrawn')).toEqual({ ok: true });
    expect(ledger.status()).toEqual(before);
    expect(ledger.cell(...B1)).toEqual({ state: 'stale', previous: null });
    expect(ledger.begin()).toEqual({ ok: false, code: 'not-requested' });
    // A real cancellation stays the last recorded end.
    ledger.end(begun(ledger), 'cancelled');
    ledger.end(begun(ledger), 'withdrawn');
    expect(ledger.cell(...B1)).toEqual({ state: 'cancelled', previous: null });
    // Only B1 has a result. A save after the refused retry must not take it as complete.
    calculate(ledger, totals(9).slice(0, 1));
    expect(ledger.saveFacts().lastEnd).toBeNull();
    ledger.end(begun(ledger), 'withdrawn');
    expect(ledger.saveFacts()).toMatchObject({ current: { complete: false }, lastEnd: 'rejected' });
    expect(ledger.cell(...B1)).toMatchObject({ state: 'current' });
    expect(ledger.counters()).toMatchObject({ runs: 5, published: 1, cancelled: 1, rejected: 3 });
  });

  test('one running run', () => {
    const { ledger } = edited();
    begun(ledger);
    expect(ledger.begin()).toEqual({ ok: false, code: 'busy' });
  });
});
