/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
import { describe, expect, test } from 'bun:test';
import { resolveCalculationPlan } from '../plan';
import type { CalcMode, CalculationRequest, SessionCalcSettings } from '../types';
import { validateCalculationRequest } from '../validate';

const request = (fields: Record<string, unknown>): CalculationRequest => {
  const r = validateCalculationRequest({ revision: 4, job: 'explicit', mode: 'manual', ...fields });
  if (!r.ok) throw new Error(r.code);
  return r.request;
};
const settings = (over: Partial<SessionCalcSettings> = {}): SessionCalcSettings => ({
  calcMode: 'manual',
  forceFullCalc: false,
  sheets: 2,
  ...over,
});
const plan = (
  fields: Record<string, unknown>,
  over: Partial<SessionCalcSettings> = {},
  automatic = false
): unknown => {
  const r = resolveCalculationPlan(request(fields), settings(over), { automatic });
  return r.ok
    ? (({ scope, evaluate, edges, dataTables, forced }) => ({
        scope: scope.kind,
        evaluate,
        edges,
        dataTables,
        forced,
      }))(r.plan)
    : `${r.code}:${r.field}`;
};

describe('the plan of a calculation request', () => {
  test('distinguishes dirty, scoped, full and rebuild work', () => {
    const want = (scope: string, evaluate: string, edges = 'reuse') => ({
      scope,
      evaluate,
      edges,
      dataTables: 'include',
      forced: false,
    });
    expect(plan({ scope: { kind: 'workbook' } })).toEqual(want('workbook', 'dirty'));
    expect(plan({ scope: { kind: 'full' } })).toEqual(want('workbook', 'all'));
    expect(plan({ scope: { kind: 'rebuild' } })).toEqual(want('workbook', 'all', 'discard'));
    expect(plan({ scope: { kind: 'sheet', sheet: 1, allFormulas: false } })).toEqual(
      want('sheet', 'dirty')
    );
    expect(plan({ scope: { kind: 'sheet', sheet: 1, allFormulas: true } })).toEqual(
      want('sheet', 'all')
    );
    expect(plan({ scope: { kind: 'cell', sheet: 0, row: 1, col: 3 } })).toEqual(
      want('cell', 'all')
    );
    const areas = [{ r0: 0, c0: 0, r1: 3, c1: 3 }];
    expect(plan({ scope: { kind: 'area', sheet: 0, areas } })).toEqual(want('area', 'all'));
  });

  test('keeps the targets and the pinned revision of a scoped request', () => {
    const r = resolveCalculationPlan(
      request({ scope: { kind: 'cell', sheet: 1, row: 5, col: 6 } }),
      settings()
    );
    expect(r.ok && r.plan.scope).toStrictEqual({ kind: 'cell', sheet: 1, row: 5, col: 6 });
    expect(r.ok && [r.plan.revision as number, r.plan.job]).toEqual([4, 'explicit']);
    expect(r.ok && Object.isFrozen(r.plan)).toBe(true);
  });

  test('widens to a full calculation when forceFullCalc is true or unreadable', () => {
    for (const forceFullCalc of [true, null]) {
      for (const scope of [
        { kind: 'workbook' },
        { kind: 'sheet', sheet: 0, allFormulas: false },
        { kind: 'cell', sheet: 0, row: 0, col: 0 },
      ])
        expect(plan({ scope }, { forceFullCalc })).toEqual({
          scope: 'workbook',
          evaluate: 'all',
          edges: 'reuse',
          dataTables: 'include',
          forced: true,
        });
      // A rebuild still discards its edges.
      expect(plan({ scope: { kind: 'rebuild' } }, { forceFullCalc })).toMatchObject({
        edges: 'discard',
        forced: false,
      });
    }
  });

  test('excludes data tables only from automatic work in autoNoTable', () => {
    const modes: readonly CalcMode[] = ['auto', 'autoNoTable', 'manual'];
    for (const mode of modes) {
      const explicit = plan({ mode, scope: { kind: 'workbook' } }, { calcMode: mode });
      expect(explicit).toMatchObject({ dataTables: 'include' });
    }
    expect(
      plan(
        { mode: 'autoNoTable', job: 'automatic', scope: { kind: 'workbook' } },
        { calcMode: 'autoNoTable' },
        true
      )
    ).toMatchObject({ dataTables: 'exclude' });
    expect(
      plan(
        { mode: 'auto', job: 'automatic', scope: { kind: 'workbook' } },
        { calcMode: 'auto' },
        true
      )
    ).toMatchObject({ dataTables: 'include' });
  });

  const refusals: readonly (readonly [
    string,
    Record<string, unknown>,
    Partial<SessionCalcSettings>,
    boolean,
    string,
  ])[] = [
    [
      'an unreadable session mode',
      { scope: { kind: 'full' } },
      { calcMode: null },
      false,
      'mode-unknown:mode',
    ],
    [
      'a request from an older view',
      { mode: 'auto', scope: { kind: 'full' } },
      {},
      false,
      'mode-changed:mode',
    ],
    [
      'automatic work in manual mode, even approved',
      { job: 'automatic', scope: { kind: 'full' } },
      {},
      true,
      'manual-mode:job',
    ],
    [
      'automatic work before its approval',
      { job: 'automatic', mode: 'auto', scope: { kind: 'full' } },
      { calcMode: 'auto' },
      false,
      'automatic-not-approved:job',
    ],
    [
      'a save calculation of one sheet',
      { job: 'save', scope: { kind: 'sheet', sheet: 0, allFormulas: true } },
      {},
      false,
      'scope-not-allowed:scope',
    ],
    [
      'a save calculation of one cell',
      { job: 'save', scope: { kind: 'cell', sheet: 0, row: 0, col: 0 } },
      {},
      false,
      'scope-not-allowed:scope',
    ],
    [
      'a sheet past the last',
      { scope: { kind: 'sheet', sheet: 2, allFormulas: false } },
      {},
      false,
      'unknown-sheet:sheet',
    ],
    [
      'an area on a sheet past the last',
      { scope: { kind: 'area', sheet: 5, areas: [{ r0: 0, c0: 0, r1: 1, c1: 1 }] } },
      {},
      false,
      'unknown-sheet:sheet',
    ],
    [
      'a cell when the sheet count is not a count',
      { scope: { kind: 'cell', sheet: 0, row: 0, col: 0 } },
      { sheets: Number.NaN },
      false,
      'unknown-sheet:sheet',
    ],
  ];
  for (const [name, fields, over, automatic, code] of refusals)
    test(`refuses ${name}`, () => expect(plan(fields, over, automatic)).toBe(code));

  test('accepts each save calculation of the whole workbook', () => {
    for (const kind of ['workbook', 'full', 'rebuild'])
      expect(typeof plan({ job: 'save', scope: { kind } })).toBe('object');
  });

  test('takes the approval only as the value true', () => {
    const r = resolveCalculationPlan(
      request({ job: 'automatic', mode: 'auto', scope: { kind: 'workbook' } }),
      settings({ calcMode: 'auto' }),
      { automatic: 1 as unknown as boolean }
    );
    expect(r.ok ? 'accepted' : r.code).toBe('automatic-not-approved');
    // The default gives no approval.
    const d = resolveCalculationPlan(
      request({ job: 'automatic', mode: 'auto', scope: { kind: 'workbook' } }),
      settings({ calcMode: 'auto' })
    );
    expect(d.ok ? 'accepted' : d.code).toBe('automatic-not-approved');
  });
});
