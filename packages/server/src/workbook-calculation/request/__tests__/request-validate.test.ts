/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
import { describe, expect, test } from 'bun:test';
import { DEFAULT_CALCULATION_REQUEST_LIMITS, calculationRequestLimits } from '../types';
import {
  modeOfCalculationMode,
  scopeOfCalculationType,
  validateCalculationRequest,
} from '../validate';

const base = { revision: 3, job: 'explicit', mode: 'manual' } as const;
const ok = (input: unknown) => {
  const r = validateCalculationRequest(input);
  if (!r.ok) throw new Error(`refused ${r.code} ${r.field}`);
  return r.request;
};
const refused = (input: unknown, limits = DEFAULT_CALCULATION_REQUEST_LIMITS) => {
  const r = validateCalculationRequest(input, limits);
  return r.ok ? 'accepted' : `${r.code}:${r.field}`;
};

describe('the typed calculation request', () => {
  test('accepts each scope kind in its canonical frozen form', () => {
    for (const kind of ['workbook', 'full', 'rebuild'] as const)
      expect(ok({ ...base, scope: { kind } }).scope).toStrictEqual({ kind });
    expect(
      ok({ ...base, scope: { kind: 'sheet', sheet: 2, allFormulas: true } }).scope
    ).toStrictEqual({ kind: 'sheet', sheet: 2, allFormulas: true });
    expect(ok({ ...base, scope: { kind: 'cell', sheet: 0, row: 1, col: 3 } }).scope).toStrictEqual({
      kind: 'cell',
      sheet: 0,
      row: 1,
      col: 3,
    });
    const r = ok({ ...base, job: 'automatic', mode: 'autoNoTable', scope: { kind: 'full' } });
    expect([r.revision as number, r.job, r.mode]).toEqual([3, 'automatic', 'autoNoTable']);
    expect(Object.isFrozen(r) && Object.isFrozen(r.scope)).toBe(true);
  });

  test('keeps nothing of the input object', () => {
    const input = { ...base, extra: { x: 1 }, scope: { kind: 'workbook', other: 2 } };
    const r = ok(input);
    expect(Object.keys(r)).toEqual(['revision', 'job', 'mode', 'scope']);
    expect(Object.keys(r.scope)).toEqual(['kind']);
    expect(r.scope).not.toBe(input.scope);
  });

  test('sorts areas, drops exact duplicates and spells a single cell as a cell', () => {
    const a = { r0: 4, c0: 0, r1: 5, c1: 1 };
    const b = { r0: 0, c0: 2, r1: 9, c1: 2 };
    const r = ok({ ...base, scope: { kind: 'area', sheet: 1, areas: [a, b, { ...a }] } });
    expect(r.scope).toStrictEqual({ kind: 'area', sheet: 1, areas: [b, a] });
    const one = ok({
      ...base,
      scope: { kind: 'area', sheet: 1, areas: [{ r0: 7, c0: 8, r1: 7, c1: 8 }] },
    });
    expect(one.scope).toStrictEqual({ kind: 'cell', sheet: 1, row: 7, col: 8 });
    // Two copies of one cell are one cell too.
    const twice = ok({
      ...base,
      scope: {
        kind: 'area',
        sheet: 1,
        areas: [
          { r0: 7, c0: 8, r1: 7, c1: 8 },
          { r0: 7, c0: 8, r1: 7, c1: 8 },
        ],
      },
    });
    expect(twice.scope.kind).toBe('cell');
    // Overlapping areas stay as given: only an exact duplicate is one area.
    const overlap = ok({ ...base, scope: { kind: 'area', sheet: 1, areas: [a, { ...a, r1: 6 }] } });
    expect(overlap.scope.kind === 'area' && overlap.scope.areas.length).toBe(2);
    // The whole grid is a valid area: it never bounds work.
    const grid = { r0: 0, c0: 0, r1: 1_048_575, c1: 16_383 };
    expect(ok({ ...base, scope: { kind: 'area', sheet: 0, areas: [grid] } }).scope.kind).toBe(
      'area'
    );
  });

  const controls: readonly (readonly [string, unknown, string])[] = [
    ['not an object', 5, 'malformed:request'],
    ['null', null, 'malformed:request'],
    ['revision 0', { ...base, revision: 0, scope: { kind: 'full' } }, 'malformed:revision'],
    [
      'fractional revision',
      { ...base, revision: 1.5, scope: { kind: 'full' } },
      'malformed:revision',
    ],
    [
      'unsafe revision',
      { ...base, revision: 2 ** 53, scope: { kind: 'full' } },
      'malformed:revision',
    ],
    ['revision as text', { ...base, revision: '3', scope: { kind: 'full' } }, 'malformed:revision'],
    ['unknown job', { ...base, job: 'refresh', scope: { kind: 'full' } }, 'malformed:job'],
    [
      'automation mode name',
      { ...base, mode: 'Manual', scope: { kind: 'full' } },
      'malformed:mode',
    ],
    ['padded mode', { ...base, mode: 'auto ', scope: { kind: 'full' } }, 'malformed:mode'],
    ['missing scope', { ...base }, 'malformed:scope'],
    ['unknown scope', { ...base, scope: { kind: 'range' } }, 'malformed:scope'],
    ['sheet without flag', { ...base, scope: { kind: 'sheet', sheet: 0 } }, 'malformed:scope'],
    [
      'sheet beyond the limit',
      { ...base, scope: { kind: 'sheet', sheet: 65_535, allFormulas: false } },
      'malformed:sheet',
    ],
    [
      'negative sheet',
      { ...base, scope: { kind: 'cell', sheet: -1, row: 0, col: 0 } },
      'malformed:sheet',
    ],
    [
      'row beyond the grid',
      { ...base, scope: { kind: 'cell', sheet: 0, row: 1_048_576, col: 0 } },
      'malformed:cell',
    ],
    [
      'column beyond the grid',
      { ...base, scope: { kind: 'cell', sheet: 0, row: 0, col: 16_384 } },
      'malformed:cell',
    ],
    ['no areas', { ...base, scope: { kind: 'area', sheet: 0, areas: [] } }, 'malformed:areas'],
    [
      'areas not a list',
      { ...base, scope: { kind: 'area', sheet: 0, areas: { length: 1 } } },
      'malformed:areas',
    ],
    [
      'reversed area',
      { ...base, scope: { kind: 'area', sheet: 0, areas: [{ r0: 2, c0: 0, r1: 1, c1: 0 }] } },
      'malformed:areas',
    ],
    [
      'area without a field',
      { ...base, scope: { kind: 'area', sheet: 0, areas: [{ r0: 0, c0: 0, r1: 1 }] } },
      'malformed:areas',
    ],
  ];
  for (const [name, input, code] of controls)
    test(`refuses ${name}`, () => expect(refused(input)).toBe(code));

  test('counts the areas before it reads one', () => {
    let reads = 0;
    const area = { r0: 0, c0: 0, r1: 1, c1: 1 };
    const list = new Proxy(new Array(65).fill(area), {
      get(target, key, receiver) {
        if (typeof key === 'string' && /^\d+$/.test(key)) reads += 1;
        return Reflect.get(target, key, receiver);
      },
    });
    expect(refused({ ...base, scope: { kind: 'area', sheet: 0, areas: list } })).toBe(
      'too-many-areas:areas'
    );
    expect(reads).toBe(0);
    const lower = calculationRequestLimits({ maxTargetAreas: 2 })!;
    const three = [area, { ...area, r1: 2 }, { ...area, r1: 3 }];
    expect(refused({ ...base, scope: { kind: 'area', sheet: 0, areas: three } }, lower)).toBe(
      'too-many-areas:areas'
    );
  });

  test('turns a throwing accessor into a refusal', () => {
    const input = {
      ...base,
      get scope(): unknown {
        throw new Error('trap');
      },
    };
    expect(refused(input)).toBe('malformed:request');
    const area = {
      get r0(): number {
        throw new Error('trap');
      },
    };
    expect(refused({ ...base, scope: { kind: 'area', sheet: 0, areas: [area] } })).toBe(
      'malformed:request'
    );
  });

  test('only lowers its limits', () => {
    expect(calculationRequestLimits()).toStrictEqual(DEFAULT_CALCULATION_REQUEST_LIMITS);
    expect(calculationRequestLimits({ maxTargetAreas: 1 })).toStrictEqual({ maxTargetAreas: 1 });
    for (const bad of [
      { maxTargetAreas: 65 },
      { maxTargetAreas: 0 },
      { maxTargetAreas: 1.5 },
      { other: 1 },
      null,
      [],
    ])
      expect(calculationRequestLimits(bad)).toBeNull();
  });

  test('maps the automation values, and only those', () => {
    expect(scopeOfCalculationType('Recalculate')).toStrictEqual({ kind: 'workbook' });
    expect(scopeOfCalculationType('Full')).toStrictEqual({ kind: 'full' });
    expect(scopeOfCalculationType('FullRebuild')).toStrictEqual({ kind: 'rebuild' });
    expect(scopeOfCalculationType('full')).toBeNull();
    expect(modeOfCalculationMode('Automatic')).toBe('auto');
    expect(modeOfCalculationMode('AutomaticExceptTables')).toBe('autoNoTable');
    expect(modeOfCalculationMode('Manual')).toBe('manual');
    expect(modeOfCalculationMode('manual')).toBeNull();
  });
});
