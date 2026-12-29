/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The save policy of server task 2.4 (design section 5; validation case 8; spec scenarios "A
// pending save before qualification", "Calculation required on save" and "Unsupported function on
// save"). `calcOnSave` of `x:calcPr` (`CT_CalcPr`, ECMA-376 Part 1, 18.2.2) defaults to true, in
// manual mode too (`ST_CalcMode`, 18.18.4), and a plain save never starts automatic work.
import { describe, expect, test } from 'bun:test';
import type { LogicalRevision } from '../../workbook-command/types';
import { calcSettings } from '../calc-settings';
import {
  AUTOMATIC_CALCULATION,
  decideSave,
  type SaveFacts,
  type SaveRequest,
} from '../save-policy';
import type { ResultGeneration } from '../types';
import {
  calculate,
  edit,
  ledgerOf,
  quantityBook,
  totals,
  valuesBook,
  writerOf,
} from './results-fixtures';

const plain: SaveRequest = { kind: 'plain', unattended: false };
const unattended = (kind: SaveRequest['kind']): SaveRequest => ({ kind, unattended: true });
const attended = (kind: SaveRequest['kind']): SaveRequest => ({ kind, unattended: false });

/** Pending facts in a workbook with default settings. */
const pending = (more: Partial<SaveFacts> = {}): SaveFacts => ({
  open: true,
  revision: 2 as LogicalRevision,
  unchanged: false,
  current: null,
  pending: true,
  lost: false,
  activity: 'idle',
  lastEnd: null,
  settings: { calcOnSave: true, calcMode: 'auto', conflicting: false },
  ...more,
});

describe('decideSave', () => {
  test('automatic calculation is blocked until server task 6.4', () => {
    expect(AUTOMATIC_CALCULATION).toBe('blocked');
  });

  test('a plain save with pending work needs a run that only the caller can start', () => {
    for (const calcMode of ['auto', 'manual', 'autoNoTable', null] as const) {
      const facts = pending({ settings: { calcOnSave: true, calcMode, conflicting: false } });
      expect(decideSave(facts, plain)).toEqual({
        action: 'calculation-required',
        automatic: 'blocked',
        activity: 'idle',
        offers: ['calculate-and-save', 'stale-save'],
      });
      // An unattended caller is never offered a stale save.
      expect(decideSave(facts, unattended('plain'))).toMatchObject({
        action: 'calculation-required',
        offers: ['calculate-and-save'],
      });
    }
  });

  test('a run in flight is reported, and still starts nothing', () => {
    expect(decideSave(pending({ activity: 'calculating' }), plain)).toMatchObject({
      action: 'calculation-required',
      activity: 'calculating',
    });
  });

  test('calcOnSave="0" saves without a run, with the prior caches', () => {
    const facts = pending({
      settings: { calcOnSave: false, calcMode: 'manual', conflicting: false },
    });
    for (const request of [plain, unattended('plain')])
      expect(decideSave(facts, request)).toEqual({
        action: 'save',
        caches: 'kept',
        reason: 'calc-on-save-off',
      });
    // An explicit calculation still calculates.
    expect(decideSave(facts, attended('calculate-and-save'))).toEqual({
      action: 'calculate',
      activity: 'idle',
    });
  });

  test('a stale save is explicit and attended only', () => {
    expect(decideSave(pending(), attended('stale-save'))).toEqual({
      action: 'save',
      caches: 'kept',
      reason: 'explicit-stale',
    });
    expect(decideSave(pending(), unattended('stale-save'))).toEqual({
      action: 'refused',
      reason: 'unattended-stale',
      lastEnd: null,
      offers: [],
    });
  });

  test('a calculation that ends with no current generation refuses the save', () => {
    for (const lastEnd of ['timeout', 'worker-lost', 'cancelled', 'rejected'] as const) {
      expect(decideSave(pending({ lastEnd }), attended('after-calculation'))).toEqual({
        action: 'refused',
        reason: 'calculation-failed',
        lastEnd,
        offers: ['calculate-and-save', 'stale-save'],
      });
      expect(decideSave(pending({ lastEnd }), unattended('after-calculation'))).toMatchObject({
        offers: ['calculate-and-save'],
      });
    }
  });

  test('no calculation is possible without a snapshot', () => {
    expect(decideSave(pending({ settings: null }), plain)).toMatchObject({
      action: 'refused',
      reason: 'calculation-unavailable',
      offers: ['stale-save'],
    });
  });

  test('an unchanged round trip and an edit with no formula need no run', () => {
    expect(decideSave(pending({ unchanged: true, pending: false }), plain)).toEqual({
      action: 'save',
      caches: 'none',
      reason: 'unchanged',
    });
    expect(decideSave(pending({ pending: false }), plain)).toEqual({
      action: 'save',
      caches: 'none',
      reason: 'no-formulas',
    });
  });

  test('a lost confirmed result needs a run, also when unchanged or with calcOnSave="0"', () => {
    for (const unchanged of [false, true])
      for (const calcOnSave of [false, true]) {
        const facts = pending({
          unchanged,
          pending: !unchanged,
          lost: true,
          settings: { calcOnSave, calcMode: 'manual', conflicting: false },
        });
        expect(decideSave(facts, plain)).toEqual({
          action: 'calculation-required',
          automatic: 'blocked',
          activity: 'idle',
          offers: ['calculate-and-save', 'stale-save'],
        });
        expect(decideSave(facts, unattended('plain'))).toMatchObject({
          action: 'calculation-required',
          offers: ['calculate-and-save'],
        });
        expect(decideSave(facts, attended('stale-save'))).toEqual({
          action: 'save',
          caches: 'kept',
          reason: 'explicit-stale',
        });
        expect(decideSave(facts, unattended('stale-save'))).toMatchObject({ action: 'refused' });
      }
  });

  test('a current generation saves its caches, also on a stale or unattended request', () => {
    const complete = { complete: true } as ResultGeneration;
    const partial = { complete: false } as ResultGeneration;
    for (const request of [plain, attended('stale-save'), unattended('stale-save')])
      expect(decideSave(pending({ current: complete, pending: false }), request)).toEqual({
        action: 'save',
        caches: 'current',
        generation: complete,
        incomplete: false,
      });
    expect(decideSave(pending({ current: partial, pending: false }), plain)).toMatchObject({
      caches: 'current',
      incomplete: true,
    });
  });
});

describe('the facts of a ledger', () => {
  test('a confirmed result is lost only with formulas and no current generation', () => {
    const ledger = ledgerOf(writerOf());
    expect(ledger.saveFacts()).toMatchObject({ unchanged: true, pending: false, lost: false });
    expect(ledger.saveFacts(true)).toMatchObject({ unchanged: true, pending: false, lost: true });
    calculate(ledger, totals(9));
    expect(ledger.saveFacts(true)).toMatchObject({ pending: false, lost: false });
    const values = ledgerOf(writerOf(valuesBook()));
    expect(values.saveFacts(true)).toMatchObject({ pending: false, lost: false });
  });

  test('a pending save in manual mode: no run, and the explicit choices', () => {
    const w = writerOf(quantityBook('calcId="191029" calcMode="manual"'));
    const ledger = ledgerOf(w);
    expect(decideSave(ledger.saveFacts(), plain)).toEqual({
      action: 'save',
      caches: 'none',
      reason: 'unchanged',
    });
    edit(w, 'A3', { type: 'number', value: 4 });
    ledger.observe(w.view()!);
    const before = w.checkpoint()!.bytes;
    expect(decideSave(ledger.saveFacts(), plain)).toMatchObject({
      action: 'calculation-required',
    });
    expect(ledger.counters()).toMatchObject({ runs: 0, requests: 0 });
    expect(w.checkpoint()!.bytes).toEqual(before);
    // Explicit calculation, then the save of the current revision.
    expect(decideSave(ledger.saveFacts(), attended('calculate-and-save'))).toMatchObject({
      action: 'calculate',
    });
    const g = calculate(ledger, totals(9));
    expect(decideSave(ledger.saveFacts(), attended('after-calculation'))).toEqual({
      action: 'save',
      caches: 'current',
      generation: g,
      incomplete: false,
    });
  });

  test('a timeout after an explicit request refuses the save and offers a stale save', () => {
    const w = writerOf();
    const ledger = ledgerOf(w);
    edit(w, 'A3', { type: 'number', value: 4 });
    ledger.observe(w.view()!);
    ledger.request();
    const b = ledger.begin();
    if (!b.ok) throw new Error(b.code);
    ledger.end(b.ticket, 'timeout');
    expect(decideSave(ledger.saveFacts(), attended('after-calculation'))).toMatchObject({
      action: 'refused',
      reason: 'calculation-failed',
      lastEnd: 'timeout',
    });
  });

  test('an edit in a workbook with no formula has no pending work', () => {
    const w = writerOf(valuesBook());
    const ledger = ledgerOf(w);
    edit(w, 'A1', { type: 'number', value: 3 });
    ledger.observe(w.view()!);
    expect(ledger.saveFacts().pending).toBe(false);
    expect(decideSave(ledger.saveFacts(), plain)).toMatchObject({ reason: 'no-formulas' });
  });
});

describe('calcSettings', () => {
  const settings = (calcPr: string) =>
    calcSettings(writerOf(quantityBook(calcPr)).view()!.snapshot!);

  test('calcOnSave defaults to true, also in manual mode', () => {
    expect(settings('calcId="191029"')).toEqual({
      calcOnSave: true,
      calcMode: 'auto',
      conflicting: false,
    });
    expect(settings('calcId="1" calcMode="manual"')).toEqual({
      calcOnSave: true,
      calcMode: 'manual',
      conflicting: false,
    });
  });

  test('an xsd:boolean false turns it off; whitespace collapses', () => {
    for (const v of ['0', 'false', ' false '])
      expect(settings(`calcOnSave="${v}"`)).toMatchObject({
        calcOnSave: false,
        conflicting: false,
      });
  });

  test('a value outside its type reads as the safe default', () => {
    expect(settings('calcOnSave="no"')).toEqual({
      calcOnSave: true,
      calcMode: 'auto',
      conflicting: true,
    });
    // `ST_CalcMode` is case sensitive.
    expect(settings('calcMode="Manual"')).toEqual({
      calcOnSave: true,
      calcMode: null,
      conflicting: true,
    });
  });

  test('a snapshot that workbook-source did not make has no settings', () => {
    const copy = { ...writerOf().view()!.snapshot! };
    expect(calcSettings(copy)).toBeUndefined();
  });
});
