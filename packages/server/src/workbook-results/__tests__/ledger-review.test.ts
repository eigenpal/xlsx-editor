/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Regression tests for the result ledger and the save policy (server task 2.4; design sections 2,
// 5 and 7): pending work in a sheet that is not a modeled worksheet, an explicit run for missing
// results, the request that an ended run owns, a closed ledger, publication while staging, and
// retained results for a save. Each case has a control. Small synthetic workbooks only.
import { describe, expect, test } from 'bun:test';
import { buildXlsx, row } from '../../../../../scripts/fixtures/builder.ts';
import type { CalculatedValue } from '../../formula/formula-values';
import type { SheetId } from '../../formula-engine/source';
import { buildGeneration } from '../generation';
import { createResultLedger } from '../ledger';
import { decideSave } from '../save-policy';
import type { SavePin } from '../save-plan';
import type { CellOutcome, ResultIdentity, RetainedResult, RunId, SuppliedResult } from '../types';
import { SESSION, calculate, edit, ledgerOf, totals, writerOf } from './results-fixtures';

const num = (value: number) => ({ type: 'number', value }) as const;
const plain = { kind: 'plain', unattended: false } as const;
const unattended = { kind: 'plain', unattended: true } as const;
const stale = { kind: 'stale-save', unattended: false } as const;
const explicit = { kind: 'calculate-and-save', unattended: false } as const;
const after = { kind: 'after-calculation', unattended: false } as const;

/** One edit of `Inputs!A3` that the ledger observed. */
function edited(bytes?: Uint8Array) {
  const w = writerOf(bytes);
  const l = ledgerOf(w);
  edit(w, 'A3', num(4));
  expect(l.observe(w.view()!).ok).toBe(true);
  return { w, l };
}

const STRICT_SHEET = new TextEncoder().encode(
  '<worksheet xmlns="http://purl.oclc.org/ooxml/spreadsheetml/main"><sheetData><row r="1">' +
    '<c r="A1"><f>Inputs!A3+1</f><v>1</v></c></row></sheetData></worksheet>'
);

/** Inputs only in the modeled worksheet; the only formula is in a worksheet the model cannot read. */
function opaqueBook(calcPr?: string, type = 'worksheet') {
  return buildXlsx({
    ...(calcPr ? { calcPr } : {}),
    sheets: [{ name: 'Inputs', rows: row(1, ['<c r="A1"><v>2</v></c>']) }],
    extraParts: [
      [
        '/xl/worksheets/other.xml',
        `application/vnd.openxmlformats-officedocument.spreadsheetml.${type}+xml`,
        STRICT_SHEET,
        'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet',
      ],
    ],
    extraSheets: '<sheet name="Other" sheetId="2" r:id="rIdX1"/>',
  });
}

describe('pending work in a sheet that is not a modeled worksheet', () => {
  test('an opaque worksheet with the only formula keeps an edit pending', () => {
    const { l } = edited(opaqueBook());
    expect(l.saveFacts()).toMatchObject({ open: true, pending: true });
    expect(decideSave(l.saveFacts(), unattended)).toMatchObject({
      action: 'calculation-required',
    });
    expect(decideSave(l.saveFacts(), stale)).toEqual({
      action: 'save',
      caches: 'kept',
      reason: 'explicit-stale',
    });
    // Completion agrees: an empty run of the same revision is incomplete.
    expect(calculate(l, []).complete).toBe(false);
  });

  test('with calcOnSave="0" the save keeps the caches with incomplete flags', () => {
    const { l } = edited(opaqueBook('calcOnSave="0"'));
    expect(decideSave(l.saveFacts(), unattended)).toEqual({
      action: 'save',
      caches: 'kept',
      reason: 'calc-on-save-off',
    });
  });

  test('control: a chartsheet part holds no cell, so the edit has no formula work', () => {
    const { l } = edited(opaqueBook(undefined, 'chartsheet'));
    expect(l.saveFacts().pending).toBe(false);
    expect(decideSave(l.saveFacts(), unattended)).toEqual({
      action: 'save',
      caches: 'none',
      reason: 'no-formulas',
    });
  });
});

describe('an explicit run for missing results', () => {
  test('a partial publication leaves the missing work to an explicit request', () => {
    const { l } = edited();
    const g = calculate(l, totals(9).slice(0, 1));
    expect(g.counts).toMatchObject({ current: 1, unsupported: 0, missing: 5 });
    expect(decideSave(l.saveFacts(), explicit)).toEqual({ action: 'calculate', activity: 'idle' });
    // A plain, stale or after-calculation save writes what is current, as incomplete.
    for (const request of [plain, stale, after])
      expect(decideSave(l.saveFacts(), request)).toMatchObject({
        action: 'save',
        caches: 'current',
        incomplete: true,
      });
    expect(l.request()).toEqual({ ok: true, state: 'queued' });
    const run = l.begin();
    expect(run).toMatchObject({ ok: true, ticket: { identity: { revision: 2, runId: 2 } } });
    if (!run.ok) return;
    expect(l.cell('Totals', 0, 2)).toEqual({ state: 'calculating', previous: null });
    expect(l.stage(run.ticket, totals(9))).toEqual({ ok: true, staged: 6 });
    expect(l.publish(run.ticket)).toMatchObject({ ok: true, generation: { complete: true } });
    expect(l.request()).toEqual({ ok: true, state: 'current' });
    expect(l.begin()).toEqual({ ok: false, code: 'not-requested' });
  });

  test('control: unsupported results are final, also for an explicit request', () => {
    const { l } = edited();
    const results: SuppliedResult[] = totals(9);
    results[1] = {
      ...results[1]!,
      result: { kind: 'unsupported', reason: 'input-not-calculated' },
    };
    const g = calculate(l, results);
    expect(g.counts).toMatchObject({ unsupported: 1, missing: 0 });
    expect(l.request()).toEqual({ ok: true, state: 'current' });
    expect(l.begin()).toEqual({ ok: false, code: 'not-requested' });
    expect(decideSave(l.saveFacts(), explicit)).toMatchObject({
      action: 'save',
      caches: 'current',
      incomplete: true,
    });
  });
});

describe('an ended run clears only the request that it took', () => {
  for (const end of ['cancelled', 'timeout', 'worker-lost'] as const) {
    test(`a request for a newer revision survives a ${end} older run`, () => {
      const { w, l } = edited();
      l.request();
      const first = l.begin();
      if (!first.ok) throw new Error(first.code);
      edit(w, 'A3', num(7));
      l.observe(w.view()!);
      expect(l.request()).toEqual({ ok: true, state: 'queued' });
      expect(l.end(first.ticket, end)).toEqual({ ok: true });
      expect(l.status().activity).toBe('queued');
      expect(l.begin()).toMatchObject({ ok: true, ticket: { identity: { revision: 3 } } });
    });
  }

  test('control: with no newer request, the end clears the moved request', () => {
    const { w, l } = edited();
    l.request();
    const first = l.begin();
    if (!first.ok) throw new Error(first.code);
    edit(w, 'A3', num(7));
    l.observe(w.view()!);
    expect(l.status().activity).toBe('queued');
    expect(l.end(first.ticket, 'cancelled')).toEqual({ ok: true });
    expect(l.status().activity).toBe('idle');
    expect(l.begin()).toEqual({ ok: false, code: 'not-requested' });
  });

  test('control: a repeated request while its run calculates is the same request', () => {
    const { l } = edited();
    l.request();
    const run = l.begin();
    if (!run.ok) throw new Error(run.code);
    expect(l.request()).toEqual({ ok: true, state: 'calculating' });
    l.stage(run.ticket, totals(9));
    expect(l.publish(run.ticket).ok).toBe(true);
    expect(l.status().activity).toBe('idle');
    expect(l.begin()).toEqual({ ok: false, code: 'not-requested' });
  });
});

test('control: a repeated request before a cancelled run is the request that it took', () => {
  const { l } = edited();
  l.request();
  const run = l.begin();
  if (!run.ok) throw new Error(run.code);
  expect(l.request()).toEqual({ ok: true, state: 'calculating' });
  expect(l.end(run.ticket, 'cancelled')).toEqual({ ok: true });
  expect(l.status().activity).toBe('idle');
  expect(l.begin()).toEqual({ ok: false, code: 'not-requested' });
});

describe('a closed ledger', () => {
  for (const phase of ['queued', 'published'] as const) {
    test(`offers nothing after the lease moves away (${phase})`, () => {
      const { w, l } = edited();
      if (phase === 'queued') l.request();
      else calculate(l, totals(9));
      const pin = l.savePin()!;
      expect(l.lease(2, false)).toEqual({ ok: true });
      expect(l.status()).toMatchObject({ state: 'closed', activity: 'idle' });
      expect(l.saveFacts()).toMatchObject({ open: false, activity: 'idle', current: null });
      expect(decideSave(l.saveFacts(), plain)).toEqual({
        action: 'refused',
        reason: 'closed',
        lastEnd: null,
        offers: [],
      });
      expect(l.cell('Totals', 0, 1)).toEqual({ state: 'stale', previous: null });
      expect(l.retained(pin)).toEqual({ ok: false, code: 'closed' });
      expect(l.proof(w.view()!.snapshot!)).toBeNull();
    });
  }
});

describe('publication while staging', () => {
  test('publish, end and stage from inside the iterable are refused; the result is whole', () => {
    const { l } = edited();
    l.request();
    const run = l.begin();
    if (!run.ok) throw new Error(run.code);
    const [b1, c1] = totals(9);
    const inner: unknown[] = [];
    function* delivered() {
      yield b1!;
      inner.push(l.publish(run.ok ? run.ticket : (null as never)));
      inner.push(l.end(run.ok ? run.ticket : (null as never), 'cancelled'));
      inner.push(l.stage(run.ok ? run.ticket : (null as never), []));
      yield c1!;
    }
    expect(l.stage(run.ticket, delivered())).toEqual({ ok: true, staged: 2 });
    expect(inner).toEqual([
      { ok: false, code: 'busy' },
      { ok: false, code: 'busy' },
      { ok: false, code: 'busy' },
    ]);
    expect(l.published()).toBeNull();
    const done = l.publish(run.ticket);
    if (!done.ok) throw new Error(done.code);
    expect(done.generation.outcome('Totals', 0, 2)).toEqual({
      kind: 'current',
      value: { kind: 'number', value: 18 },
    });
    expect(done.generation.proof.size).toBe(2);
  });

  test('a lease lost from inside the iterable ends the stage without publication', () => {
    const { l } = edited();
    l.request();
    const run = l.begin();
    if (!run.ok) throw new Error(run.code);
    const [b1, c1] = totals(9);
    function* delivered() {
      yield b1!;
      l.lease(2, false);
      yield c1!;
    }
    expect(l.stage(run.ticket, delivered())).toEqual({ ok: false, code: 'closed' });
    expect(l.published()).toBeNull();
    // A bad item after the loss is not checked against the ended run: the stage stops first.
    const next = edited();
    next.l.request();
    const again = next.l.begin();
    if (!again.ok) throw new Error(again.code);
    function* broken() {
      yield b1!;
      next.l.lease(2, false);
      yield { ...c1!, result: { kind: 'number', value: Number.NaN } } as SuppliedResult;
    }
    expect(next.l.stage(again.ticket, broken())).toEqual({ ok: false, code: 'closed' });
  });

  test('a generation keeps its outcomes when the staged maps change later', () => {
    const { w } = edited();
    const snapshot = w.view()!.snapshot!;
    const staged = new Map<SheetId, Map<number, CellOutcome>>();
    const identity = {
      generation: SESSION,
      writerToken: 1,
      revision: 2,
      runId: 1 as RunId,
    } as unknown as ResultIdentity;
    const built = buildGeneration(identity, 1, snapshot, staged, 100);
    if (!built.ok) throw new Error(built.code);
    staged.set('Totals', new Map([[0, { kind: 'current', value: { kind: 'number', value: 1 } }]]));
    expect(built.generation.outcome('Totals', 0, 0)).toBeUndefined();
    expect([...built.generation.outcomes()]).toEqual([]);
  });
});

const value = (n: number): CalculatedValue => ({ kind: 'number', value: n });
const retainedOf = (l: ReturnType<typeof ledgerOf>, pin: SavePin | null) => {
  const out = l.retained(pin!);
  if (!(Symbol.iterator in out)) throw new Error(out.code);
  return [...(out as Iterable<RetainedResult>)];
};

describe('retained results for a save', () => {
  test('the last proven values survive an edit, a stale save and an unsupported run', () => {
    const { w, l } = edited();
    calculate(l, totals(9));
    // Current now: nothing is retained for the save of the current revision.
    expect(retainedOf(l, l.savePin())).toEqual([]);
    edit(w, 'A3', num(5));
    l.observe(w.view()!);
    const after = retainedOf(l, l.savePin());
    expect(after.map((r) => [r.col, r.formula])).toEqual([
      [1, 'SUM(Inputs!A1:A3)'],
      [2, 'B1*2'],
      [3, '7*7'],
      [4, '"a"&"b"'],
      [5, '1=1'],
      [6, '1/0'],
    ]);
    expect(after[0]).toEqual({
      sheet: 'Totals',
      row: 0,
      col: 1,
      formula: 'SUM(Inputs!A1:A3)',
      value: value(9),
    });
    expect(Object.isFrozen(after[0])).toBe(true);
    expect(l.cell('Totals', 0, 1)).toEqual({ state: 'stale', previous: value(9) });
    // An unsupported or missing result in the next generation keeps the older value.
    const more = totals(10).slice(0, 5);
    more[0] = { ...more[0]!, result: { kind: 'unsupported', reason: 'function-not-calculated' } };
    calculate(l, more);
    expect(retainedOf(l, l.savePin()).map((r) => [r.col, r.value])).toEqual([
      [1, value(9)],
      [6, { kind: 'error', code: '#DIV/0!' }],
    ]);
    expect(l.cell('Totals', 0, 1)).toMatchObject({ state: 'unsupported', previous: value(9) });
  });

  test('a changed formula gives no previous value; the save lane checks the formula text', () => {
    const book = buildXlsx({
      sheets: [
        {
          name: 'Inputs',
          rows: row(1, ['<c r="A1"><v>2</v></c>', '<c r="B1"><f>A1*3</f><v>6</v></c>']),
        },
      ],
    });
    const { w, l } = edited(book);
    calculate(l, [{ sheet: 'Inputs', row: 0, col: 1, formula: 'A1*3', result: value(6) }]);
    edit(w, 'B1', { type: 'formula', text: 'A1*4' });
    l.observe(w.view()!);
    expect(l.cell('Inputs', 0, 1)).toEqual({ state: 'stale', previous: null });
    // The ledger gives the entry with the formula of its proof: it differs from the pinned cell.
    expect(retainedOf(l, l.savePin())).toEqual([
      { sheet: 'Inputs', row: 0, col: 1, formula: 'A1*3', value: value(6) },
    ]);
    // A publication on the new formula replaces it; the old formula is not kept beside it.
    calculate(l, [{ sheet: 'Inputs', row: 0, col: 1, formula: 'A1*4', result: value(8) }]);
    edit(w, 'A1', num(3));
    l.observe(w.view()!);
    expect(retainedOf(l, l.savePin())).toEqual([
      { sheet: 'Inputs', row: 0, col: 1, formula: 'A1*4', value: value(8) },
    ]);
    expect(l.cell('Inputs', 0, 1)).toEqual({ state: 'stale', previous: value(8) });
  });

  test('a pin of another revision, lease or snapshot is refused', () => {
    const { w, l } = edited();
    calculate(l, totals(9));
    const old = l.savePin()!;
    edit(w, 'A3', num(5));
    l.observe(w.view()!);
    expect(l.retained(old)).toEqual({ ok: false, code: 'stale-revision' });
    const now = l.savePin()!;
    expect(l.lease(2, true)).toEqual({ ok: true });
    expect(l.retained(now)).toEqual({ ok: false, code: 'wrong-lease' });
    expect(retainedOf(l, l.savePin()).length).toBe(6);
  });

  test('the map is bounded by maxResults; new values always stay, the least recent go', () => {
    const { w } = edited();
    const l = ledgerOf(w, { maxResults: 3 });
    const at = (col: number) => totals(9)[col - 1]!;
    // Sequence 1 proves B1, C1, D1 (three: the bound).
    calculate(l, [at(1), at(2), at(3)]);
    // Sequence 2 proves E1 and F1: two new values, so one older value fits, the most recent first.
    edit(w, 'A3', num(5));
    l.observe(w.view()!);
    calculate(l, [at(4), at(5)]);
    edit(w, 'A3', num(6));
    l.observe(w.view()!);
    const kept = retainedOf(l, l.savePin());
    expect(kept.length).toBe(3);
    expect(kept.map((r) => r.col).filter((c) => c >= 4)).toEqual([4, 5]);
    // Sequence 3 proves three new values: every older value goes, never a new one.
    calculate(l, [at(1), at(6), at(3)]);
    edit(w, 'A3', num(7));
    l.observe(w.view()!);
    expect(retainedOf(l, l.savePin()).map((r) => r.col)).toEqual([1, 3, 6]);
  });

  test('a newer proof of a cell replaces its older value', () => {
    const { w, l } = edited();
    calculate(l, totals(9));
    edit(w, 'A3', num(5));
    l.observe(w.view()!);
    calculate(l, totals(10));
    edit(w, 'A3', num(6));
    l.observe(w.view()!);
    const kept = retainedOf(l, l.savePin());
    expect(kept.length).toBe(6);
    expect(kept.slice(0, 2).map((r) => r.value)).toEqual([value(10), value(20)]);
  });

  test('when full, the most recent older values stay', () => {
    const { w } = edited();
    const l = ledgerOf(w, { maxResults: 3 });
    const at = (col: number) => totals(9)[col - 1]!;
    const step = (results: SuppliedResult[], input: number) => {
      calculate(l, results);
      edit(w, 'A3', num(input));
      l.observe(w.view()!);
    };
    step([at(1)], 5); // Sequence 1: B1.
    step([at(2)], 6); // Sequence 2: C1.
    step([at(3), at(4)], 7); // Sequence 3: D1 and E1, and room for one older value.
    expect(retainedOf(l, l.savePin()).map((r) => r.col)).toEqual([2, 3, 4]);
  });

  test('retained string text is charged against maxTextUnits', () => {
    const book = buildXlsx({
      sheets: [
        {
          name: 'Inputs',
          rows: row(1, [
            '<c r="A1"><v>2</v></c>',
            '<c r="B1" t="str"><f>"a"&amp;A1</f><v>a2</v></c>',
            '<c r="C1" t="str"><f>"b"&amp;A1</f><v>b2</v></c>',
          ]),
        },
      ],
    });
    const text = (col: number, formula: string, t: string): SuppliedResult => ({
      sheet: 'Inputs',
      row: 0,
      col,
      formula,
      result: { kind: 'string', text: t },
    });
    const kept = (maxTextUnits: number) => {
      const w = writerOf(book);
      const made = createResultLedger({
        generation: SESSION,
        writerToken: 1,
        view: w.view()!,
        limits: { maxTextUnits },
      });
      if (!made.ok) throw new Error(made.code);
      const l = made.ledger;
      edit(w, 'A3', num(1));
      l.observe(w.view()!);
      calculate(l, [text(1, '"a"&A1', 'abc')]);
      edit(w, 'A3', num(2));
      l.observe(w.view()!);
      calculate(l, [text(2, '"b"&A1', 'xy')]);
      edit(w, 'A3', num(3));
      l.observe(w.view()!);
      return retainedOf(l, l.savePin()).map((r) => r.col);
    };
    // 3 + 2 units do not fit 4: the older value goes, the new value stays.
    expect(kept(4)).toEqual([2]);
    // Control: 5 units fit both.
    expect(kept(5)).toEqual([1, 2]);
  });
});
