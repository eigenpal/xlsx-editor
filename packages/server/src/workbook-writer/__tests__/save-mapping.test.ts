/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The fixed mapping of save copy refusals to refused save headers, and of the listed cells to save
// positions in the current sheet order (`x:sheets`, `CT_Sheets`, ECMA-376 Part 1, 18.2.20), for
// each case that the real worker save cannot reach with a small workbook (server task 2.4).
import { describe, expect, test } from 'bun:test';
import type { SheetId } from '../../formula-engine/source';
import type { SaveCopyResult } from '../../workbook-save/save-copy';
import { copyFailure, savePositions } from '../handler-core';

type Refusal = Exclude<SaveCopyResult, { ok: true }>;
const pin = (code: Extract<Refusal, { stage: 'pin' }>['code']): Refusal => ({
  ok: false,
  stage: 'pin',
  code,
});
const both = ['calculate-and-save', 'stale-save'] as const;

describe('copyFailure', () => {
  test('a decision to calculate is calculation-unavailable; only attended callers get offers', () => {
    const calc: Refusal = {
      ok: false,
      stage: 'decision',
      decision: { action: 'calculate', activity: 'idle' },
    };
    expect(copyFailure(calc, false, true)).toEqual({
      failure: 'calculation-unavailable',
      offers: ['stale-save'],
    });
    expect(copyFailure(calc, true, true)).toEqual({
      failure: 'calculation-unavailable',
      offers: [],
    });
  });

  test('policy refusals keep their offers; a closed ledger is lease-lost', () => {
    const decision = (d: Extract<Refusal, { stage: 'decision' }>['decision']): Refusal => ({
      ok: false,
      stage: 'decision',
      decision: d,
    });
    expect(
      copyFailure(
        decision({
          action: 'calculation-required',
          automatic: 'blocked',
          activity: 'idle',
          offers: both,
        }),
        false,
        true
      )
    ).toEqual({ failure: 'calculation-required', offers: both });
    for (const reason of [
      'unattended-stale',
      'calculation-failed',
      'calculation-unavailable',
    ] as const)
      expect(
        copyFailure(decision({ action: 'refused', reason, lastEnd: null, offers: [] }), false, true)
      ).toEqual({ failure: reason, offers: [] });
    expect(
      copyFailure(
        decision({ action: 'refused', reason: 'closed', lastEnd: null, offers: [] }),
        false,
        true
      )
    ).toEqual({ failure: 'lease-lost', offers: [] });
  });

  test('pin codes', () => {
    const f = (code: Parameters<typeof pin>[0], open = true) =>
      copyFailure(pin(code), false, open).failure;
    // An open ledger with no pin has no snapshot: the save is unsupported, never lease-lost.
    expect(f('closed', true)).toBe('unsupported');
    expect(f('closed', false)).toBe('lease-lost');
    expect(f('wrong-lease')).toBe('lease-lost');
    expect(f('stale-revision')).toBe('stale-revision');
    expect(f('wrong-snapshot')).toBe('stale-revision');
    expect(f('no-checkpoint')).toBe('busy');
    expect(f('pin-mismatch')).toBe('save-failed');
    expect(f('wrong-generation')).toBe('save-failed');
  });

  test('read, write and size stages', () => {
    const f = (out: Refusal) => copyFailure(out, false, true);
    expect(f({ ok: false, stage: 'read', code: 'unreadable-checkpoint' })).toEqual({
      failure: 'save-failed',
      offers: [],
    });
    expect(f({ ok: false, stage: 'write', code: 'shared-formula' }).failure).toBe('unsupported');
    expect(f({ ok: false, stage: 'write', code: 'bad-value' }).failure).toBe('save-failed');
    expect(f({ ok: false, stage: 'size', code: 'too-large' }).failure).toBe('too-large');
    expect(f({ ok: false, stage: 'size', code: 'bad-limit' }).failure).toBe('too-large');
  });
});

describe('savePositions', () => {
  const order = new Map<SheetId, number>([
    ['Inputs' as SheetId, 0],
    ['Totals' as SheetId, 1],
  ]);
  const cell = (sheet: string, row: number, col: number) => ({
    sheet: sheet as SheetId,
    row,
    col,
    reason: 'function-not-calculated' as const,
    subject: 'NAME',
  });

  test('positions follow the current sheet order, then row, then column, with no subject', () => {
    expect(
      savePositions([cell('Totals', 0, 1), cell('Inputs', 4, 0), cell('Totals', 0, 0)], order)
    ).toEqual([
      { sheet: 0, row: 4, col: 0, reason: 'function-not-calculated' },
      { sheet: 1, row: 0, col: 0, reason: 'function-not-calculated' },
      { sheet: 1, row: 0, col: 1, reason: 'function-not-calculated' },
    ]);
  });

  test('a sheet outside the current list, or a repeated cell, gives null', () => {
    expect(savePositions([cell('Gone', 0, 0)], order)).toBeNull();
    expect(savePositions([cell('Totals', 0, 1), cell('Totals', 0, 1)], order)).toBeNull();
    expect(savePositions([], order)).toEqual([]);
  });
});
