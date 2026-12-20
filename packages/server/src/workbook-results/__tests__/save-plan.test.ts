/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The plan of a save copy (server task 2.4; design section 5; spec scenarios "Partial calculation
// on save" and "Verified save"). Typed caches of `x:c` (`CT_Cell`, ECMA-376 Part 1, 18.3.1.4) are
// `n`, `str`, `b` and `e` of `ST_CellType` (18.18.11). A sheet flag of `x:sheetCalcPr`
// (`CT_SheetCalcPr`, 18.3.1.79) clears only on a complete sheet; `x:calcPr` (`CT_CalcPr`, 18.2.2)
// records completion only for a complete workbook. Unresolved cells keep their prior caches.
import { describe, expect, test } from 'bun:test';
import { buildXlsx, row } from '../../../../../scripts/fixtures/builder.ts';
import { decideSave } from '../save-policy';
import { MAX_LISTED_UNRESOLVED, cacheWritePlan } from '../save-plan';
import type { RetainedResult, SuppliedResult } from '../types';
import { calculate, edit, ledgerOf, totals, writerOf } from './results-fixtures';

const plain = { kind: 'plain', unattended: false } as const;
const stale = { kind: 'stale-save', unattended: false } as const;

function editedLedger(bytes?: Uint8Array) {
  const w = writerOf(bytes);
  const ledger = ledgerOf(w);
  edit(w, 'A3', { type: 'number', value: 4 });
  ledger.observe(w.view()!);
  return { w, ledger };
}

describe('cacheWritePlan', () => {
  test('a complete generation writes typed caches and records completion', () => {
    const { ledger } = editedLedger();
    const g = calculate(ledger, totals(9));
    const decision = decideSave(ledger.saveFacts(), plain);
    const made = cacheWritePlan(decision, ledger.savePin()!);
    if (!made.ok || !made.plan) throw new Error('no plan');
    const plan = made.plan;
    expect(plan.results).toBe(g.identity);
    expect(plan.pin).toMatchObject({ generation: 'session-1', writerToken: 1, revision: 2 });
    expect(plan.writes.map((w) => [w.ordinal, w.row, w.col, w.cache])).toEqual([
      [1, 0, 1, { type: 'n', value: 9 }],
      [1, 0, 2, { type: 'n', value: 18 }],
      [1, 0, 3, { type: 'n', value: 49 }],
      [1, 0, 4, { type: 'str', text: 'ab' }],
      [1, 0, 5, { type: 'b', value: true }],
      [1, 0, 6, { type: 'e', code: '#DIV/0!' }],
    ]);
    expect(plan.unresolved).toEqual({ count: 0, listed: [] });
    expect(plan.sheets.map((s) => s.fullCalcOnLoad)).toEqual(['clear', 'clear', 'clear']);
    expect(plan.workbook).toEqual({ fullCalcOnLoad: 'clear', calcCompleted: true });
    expect(plan.calcChain).toBe('unchanged');
    expect(Object.isFrozen(plan) && Object.isFrozen(plan.writes[0])).toBe(true);
  });

  test('a partial generation clears only the complete sheet and records incomplete work', () => {
    // A second formula sheet: `More!A1 = 1+1`.
    const bytes = buildXlsx({
      sheets: [
        { name: 'Inputs', rows: row(1, ['<c r="A1"><v>2</v></c>']) },
        {
          name: 'Totals',
          rows: row(1, [
            '<c r="B1"><f>Inputs!A1*2</f><v>4</v></c>',
            '<c r="C1"><f>FOO(B1)</f><v>7</v></c>',
          ]),
        },
        { name: 'More', rows: row(1, ['<c r="A1"><f>1+1</f><v>2</v></c>']) },
      ],
    });
    const { ledger } = editedLedger(bytes);
    const results: SuppliedResult[] = [
      {
        sheet: 'Totals',
        row: 0,
        col: 1,
        formula: 'Inputs!A1*2',
        result: { kind: 'number', value: 4 },
      },
      {
        sheet: 'Totals',
        row: 0,
        col: 2,
        formula: 'FOO(B1)',
        result: { kind: 'unsupported', reason: 'function-not-calculated', subject: 'FOO' },
      },
      { sheet: 'More', row: 0, col: 0, formula: '1+1', result: { kind: 'number', value: 2 } },
    ];
    calculate(ledger, results);
    const decision = decideSave(ledger.saveFacts(), plain);
    expect(decision).toMatchObject({ action: 'save', caches: 'current', incomplete: true });
    const made = cacheWritePlan(decision, ledger.savePin()!);
    if (!made.ok || !made.plan) throw new Error('no plan');
    const plan = made.plan;
    // The unresolved C1 keeps its prior cache 7: it is not written.
    expect(plan.writes.map((w) => [w.sheet, w.col])).toEqual([
      ['Totals', 1],
      ['More', 0],
    ]);
    expect(plan.unresolved).toEqual({
      count: 1,
      listed: [
        { sheet: 'Totals', row: 0, col: 2, reason: 'function-not-calculated', subject: 'FOO' },
      ],
    });
    expect(plan.sheets.map((s) => [s.id, s.fullCalcOnLoad])).toEqual([
      ['Inputs', 'clear'],
      ['Totals', 'set'],
      ['More', 'clear'],
    ]);
    expect(plan.workbook).toEqual({ fullCalcOnLoad: 'set', calcCompleted: false });
  });

  test('a stale save keeps every cache, sets the flag of each formula sheet only', () => {
    const { ledger } = editedLedger();
    const decision = decideSave(ledger.saveFacts(), stale);
    const made = cacheWritePlan(decision, ledger.savePin()!);
    if (!made.ok || !made.plan) throw new Error('no plan');
    expect(made.plan).toMatchObject({
      results: null,
      writes: [],
      previous: 0,
      unresolved: { count: null, listed: [] },
      workbook: { fullCalcOnLoad: 'set', calcCompleted: false },
    });
    // Only Totals holds formulas: Inputs and Notes keep their flags (review P2-2).
    expect(made.plan.sheets.map((s) => [s.id, s.fullCalcOnLoad])).toEqual([
      ['Inputs', 'keep'],
      ['Totals', 'set'],
      ['Notes', 'keep'],
    ]);
  });

  test('a stale save writes the last verified value of an unchanged formula as previous', () => {
    const { w, ledger } = editedLedger();
    calculate(ledger, totals(9));
    edit(w, 'A3', { type: 'number', value: 5 });
    ledger.observe(w.view()!);
    const pin = ledger.savePin()!;
    const retained = ledger.retained(pin);
    if ('ok' in retained) throw new Error(retained.code);
    const made = cacheWritePlan(decideSave(ledger.saveFacts(), stale), pin, retained);
    if (!made.ok || !made.plan) throw new Error('no plan');
    expect(made.plan.previous).toBe(6);
    expect(made.plan.writes.every((x) => x.previous === true)).toBe(true);
    expect(made.plan.writes.map((x) => [x.ordinal, x.col, x.cache])).toEqual([
      [1, 1, { type: 'n', value: 9 }],
      [1, 2, { type: 'n', value: 18 }],
      [1, 3, { type: 'n', value: 49 }],
      [1, 4, { type: 'str', text: 'ab' }],
      [1, 5, { type: 'b', value: true }],
      [1, 6, { type: 'e', code: '#DIV/0!' }],
    ]);
    expect(made.plan.sheets[1]!.fullCalcOnLoad).toBe('set');
    expect(made.plan.workbook).toEqual({ fullCalcOnLoad: 'set', calcCompleted: false });
  });

  test('a previous value needs the same formula text and a formula cell of the pin', () => {
    const { ledger } = editedLedger();
    const pin = ledger.savePin()!;
    const value = { kind: 'number', value: 1 } as const;
    const given = [
      // The same text: written.
      { sheet: 'Totals', row: 0, col: 1, formula: 'SUM(Inputs!A1:A3)', value },
      // Another text: a replaced formula has no previous value.
      { sheet: 'Totals', row: 0, col: 2, formula: 'B1*3', value },
      // Not a formula cell, an unknown sheet, and a second entry of a written cell.
      { sheet: 'Inputs', row: 0, col: 0, formula: '2', value },
      { sheet: 'Gone', row: 0, col: 1, formula: 'SUM(Inputs!A1:A3)', value },
      {
        sheet: 'Totals',
        row: 0,
        col: 1,
        formula: 'SUM(Inputs!A1:A3)',
        value: { ...value, value: 2 },
      },
    ] as unknown as RetainedResult[];
    const made = cacheWritePlan(decideSave(ledger.saveFacts(), stale), pin, given);
    if (!made.ok || !made.plan) throw new Error('no plan');
    expect(made.plan.writes.map((x) => [x.sheet, x.col, x.cache, x.previous])).toEqual([
      ['Totals', 1, { type: 'n', value: 1 }, true],
    ]);
  });

  test('a current plan writes previous values only on unresolved cells of incomplete sheets', () => {
    const { w, ledger } = editedLedger();
    calculate(ledger, totals(9));
    edit(w, 'A3', { type: 'number', value: 5 });
    ledger.observe(w.view()!);
    // The second run: B1 unsupported, C1 current, the others missing.
    const [b1, c1] = totals(10);
    calculate(ledger, [
      { ...b1!, result: { kind: 'unsupported', reason: 'function-not-calculated' } },
      c1!,
    ]);
    const pin = ledger.savePin()!;
    const retained = ledger.retained(pin);
    if ('ok' in retained) throw new Error(retained.code);
    const made = cacheWritePlan(decideSave(ledger.saveFacts(), plain), pin, retained);
    if (!made.ok || !made.plan) throw new Error('no plan');
    expect(made.plan.writes.map((x) => [x.col, x.cache, x.previous ?? false])).toEqual([
      [2, { type: 'n', value: 20 }, false],
      [1, { type: 'n', value: 9 }, true],
      [3, { type: 'n', value: 49 }, true],
      [4, { type: 'str', text: 'ab' }, true],
      [5, { type: 'b', value: true }, true],
      [6, { type: 'e', code: '#DIV/0!' }, true],
    ]);
    expect(made.plan.previous).toBe(5);
    expect(made.plan.sheets[1]!.fullCalcOnLoad).toBe('set');
    expect(made.plan.workbook).toEqual({ fullCalcOnLoad: 'set', calcCompleted: false });
  });

  test('a complete generation takes no previous value', () => {
    const { ledger } = editedLedger();
    calculate(ledger, totals(9));
    const pin = ledger.savePin()!;
    const given = [
      {
        sheet: 'Totals',
        row: 0,
        col: 1,
        formula: 'SUM(Inputs!A1:A3)',
        value: { kind: 'number', value: 1 },
      },
    ] as unknown as RetainedResult[];
    const made = cacheWritePlan(decideSave(ledger.saveFacts(), plain), pin, given);
    if (!made.ok || !made.plan) throw new Error('no plan');
    expect(made.plan.previous).toBe(0);
    expect(made.plan.writes.find((x) => x.col === 1)!.cache).toEqual({ type: 'n', value: 9 });
  });

  test('an unchanged round trip has no save copy; a refusal has no plan', () => {
    const w = writerOf();
    const ledger = ledgerOf(w);
    expect(cacheWritePlan(decideSave(ledger.saveFacts(), plain), ledger.savePin()!)).toEqual({
      ok: true,
      plan: null,
    });
    const { ledger: pending } = editedLedger();
    expect(cacheWritePlan(decideSave(pending.saveFacts(), plain), pending.savePin()!)).toEqual({
      ok: false,
      code: 'not-a-save',
    });
  });

  test('a generation of another revision does not fit the pin', () => {
    const { w, ledger } = editedLedger();
    calculate(ledger);
    const decision = decideSave(ledger.saveFacts(), plain);
    edit(w, 'A1', { type: 'number', value: 1 });
    ledger.observe(w.view()!);
    expect(cacheWritePlan(decision, ledger.savePin()!)).toEqual({
      ok: false,
      code: 'wrong-generation',
    });
  });

  test('the unresolved list is bounded', () => {
    const body = Array.from({ length: MAX_LISTED_UNRESOLVED + 4 }, (_, i) =>
      row(i + 1, [`<c r="A${i + 1}"><f>FOO(${i + 1})</f></c>`])
    ).join('');
    const bytes = buildXlsx({
      sheets: [
        { name: 'Inputs', rows: row(1, ['<c r="A1"><v>2</v></c>']) },
        { name: 'Calc', rows: body },
      ],
    });
    const { ledger } = editedLedger(bytes);
    const results: SuppliedResult[] = Array.from({ length: MAX_LISTED_UNRESOLVED + 4 }, (_, i) => ({
      sheet: 'Calc',
      row: i,
      col: 0,
      formula: `FOO(${i + 1})`,
      result: { kind: 'unsupported', reason: 'function-not-calculated', subject: 'FOO' },
    }));
    calculate(ledger, results);
    const made = cacheWritePlan(decideSave(ledger.saveFacts(), plain), ledger.savePin()!);
    if (!made.ok || !made.plan) throw new Error('no plan');
    expect(made.plan.unresolved.count).toBe(MAX_LISTED_UNRESOLVED + 4);
    expect(made.plan.unresolved.listed).toHaveLength(MAX_LISTED_UNRESOLVED);
  });
});

describe('verifySave', () => {
  test('a save publishes only while its pin is the committed state', () => {
    const { w, ledger } = editedLedger();
    const pin = ledger.savePin()!;
    expect(ledger.verifySave(pin)).toBe('ok');
    expect(ledger.verifySave({ ...pin, generation: 'session-2' as typeof pin.generation })).toBe(
      'wrong-generation'
    );
    expect(ledger.verifySave({ ...pin, snapshot: { ...pin.snapshot } })).toBe('wrong-snapshot');
    edit(w, 'A1', { type: 'number', value: 1 });
    ledger.observe(w.view()!);
    expect(ledger.verifySave(pin)).toBe('stale-revision');
    const next = ledger.savePin()!;
    ledger.lease(3, true);
    expect(ledger.verifySave(next)).toBe('wrong-lease');
    ledger.lease(4, false);
    expect(ledger.verifySave(next)).toBe('closed');
    expect(ledger.savePin()).toBeNull();
  });
});
