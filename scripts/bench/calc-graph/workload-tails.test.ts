// The tail controls of the formula engine bench workloads (design D6 of the change
// `workbook-formulas`, task 7.1): a workload for an exact count of units, its admission against a
// profile of caps before construction, and its fixed texts. The engine passes run at
// development sizes only (`DEV_BOUNDS`); the checks at the caps use closed forms and arithmetic,
// and make no source. The tests set no time and no CPU or memory limit.
import { describe, expect, test } from 'bun:test';
import { MAX_COLS, MAX_ROWS } from '@xlsx-editor.dev/core/store';
import {
  ENGINE_CAPS,
  type EngineCap,
  type EngineLimits,
} from '../../../packages/server/src/formula-engine/engine-limits.ts';
import { columnName, SHEET } from './source.ts';
import {
  admitCalcUnits,
  assertDevBounds,
  assertDevUnits,
  CALC_WORKLOAD_KINDS,
  calcCounts,
  calcCountsAt,
  calcExpected,
  calcExtentAt,
  calcMinUnits,
  calcMutations,
  calcResultsAt,
  calcTotalsAt,
  calcUnitsAtCap,
  calcWorkload,
  calcWorkloadAt,
  digitSum,
  GRAPH_VALUE_REFERENCES,
  oracleAccepts,
  passCalcWorkload,
  unitsPerSize,
  type CalcWorkload,
  type CalcWorkloadKind,
} from './workloads.ts';

const FIELDS = [...ENGINE_CAPS.keys()];
const capOf = (field: keyof EngineLimits): EngineCap => ENGINE_CAPS.get(field)!.cap;
const fieldOf = (kind: CalcWorkloadKind) => calcWorkload(kind, 1).field;

/** A workload of `units`, checked against `DEV_BOUNDS` before construction and after. */
function dev(kind: CalcWorkloadKind, units: number, limits?: Partial<EngineLimits>) {
  assertDevUnits(kind, units);
  const w = calcWorkloadAt(kind, units, limits);
  assertDevBounds(w);
  return w;
}

/**
 * Whether the pass charges exactly `count` units of `field`: done and checked with that limit,
 * and, for a count of 2 or more, stopped at its cap one unit below (a limit below 1 lowers
 * nothing, so a count of 0 or 1 passes at 1).
 */
function exactCount(w: CalcWorkload, field: keyof EngineLimits, count: number, base = {}) {
  const at = passCalcWorkload(w, { ...base, [field]: Math.max(count, 1) });
  if (at.status !== 'done') return false;
  if (count < 2) return true;
  const below = passCalcWorkload(w, { ...base, [field]: count - 1 });
  return below.status === 'limit' && below.cap === capOf(field);
}

describe('every count of units from the minimum (design D6, "Caps")', () => {
  test.each(CALC_WORKLOAD_KINDS)(
    '%s: each count through one whole step and the next tail charges its own cap exactly',
    (kind) => {
      const min = calcMinUnits(kind);
      const last = min + unitsPerSize(kind) + 8;
      const wrong: unknown[] = [];
      let checked = 0;
      for (let units = min; units <= last; units += 1) {
        const w = dev(kind, units);
        expect(w.expected).toBe(units);
        const counts = calcCounts(w);
        expect(counts).toEqual(calcCountsAt(kind, units));
        for (const field of FIELDS) {
          checked += 1;
          if (!exactCount(w, field, counts[capOf(field)]))
            wrong.push([units, capOf(field), counts[capOf(field)], w.plan]);
        }
      }
      expect(wrong).toEqual([]);
      expect(checked).toBe(FIELDS.length * (last - min + 1));
    }
  );

  test('the minimum of each kind, and a refusal one unit below it', () => {
    expect(CALC_WORKLOAD_KINDS.map((k) => [k, calcMinUnits(k)])).toEqual([
      ['formula-cells', 1],
      ['build-code-units', 1],
      ['graph-references', 4],
      ['step-nodes', 3],
      ['step-range-cells', 7],
      ['step-graph-entries', 448],
      ['step-text-units', 9],
      ['text-code-units', 1],
    ]);
    for (const kind of CALC_WORKLOAD_KINDS) {
      const min = calcMinUnits(kind);
      if (min > 1)
        expect(admitCalcUnits(kind, min - 1)).toEqual({ ok: false, reason: 'below-minimum' });
    }
  });

  test('the tails at the edges of a whole step', () => {
    const plans = (
      [
        ['build-code-units', 1002],
        ['build-code-units', 1003],
        ['graph-references', 44],
        ['graph-references', 47],
        ['graph-references', 48],
        ['step-nodes', 130],
        ['step-nodes', 131],
        ['step-nodes', 132],
        ['step-range-cells', 37],
        ['step-graph-entries', 449],
        ['step-graph-entries', 450],
        ['step-text-units', 2008],
        ['step-text-units', 2015],
        ['step-text-units', 2016],
        ['step-text-units', 2017],
        ['text-code-units', 1999],
      ] as const
    ).map(([kind, units]) => {
      const a = admitCalcUnits(kind, units);
      return [kind, units, a.ok ? a.plan.full : null, a.ok ? a.plan.tail : null];
    });
    expect(plans).toEqual([
      // One last formula of the remaining code units: `1`, then `11`.
      ['build-code-units', 1002, 1, [1]],
      ['build-code-units', 1003, 1, [2]],
      // Two rows: the first with 36 value references, the second with only the formula above.
      ['graph-references', 44, 0, [36, 0]],
      ['graph-references', 47, 0, [39, 0]],
      ['graph-references', 48, 1, [0]],
      // A remainder of 1 or 2: two formulas of 125 or 126 nodes and 1 node for the last whole one.
      ['step-nodes', 130, 0, [125, 1]],
      ['step-nodes', 131, 0, [126, 1]],
      ['step-nodes', 132, 1, [1]],
      ['step-range-cells', 37, 1, [15]],
      // The dirty formula C1, then one dirty value cell of column B.
      ['step-graph-entries', 449, 1, [0, 1]],
      ['step-graph-entries', 450, 1, [1, 0]],
      // A remainder below 7, or 8: the last whole comparison takes it.
      ['step-text-units', 2008, 0, [999, 1]],
      ['step-text-units', 2015, 0, [1004]],
      ['step-text-units', 2016, 1, [1]],
      ['step-text-units', 2017, 1, [0, 1]],
      ['text-code-units', 1999, 1, [999]],
    ]);
  });

  test('a count of whole steps has no tail and the source of `calcWorkload`', () => {
    for (const kind of CALC_WORKLOAD_KINDS)
      for (const size of [1, 2, 3]) {
        const whole = calcWorkload(kind, size);
        const units = calcExpected(kind, size);
        const w = calcWorkloadAt(kind, units);
        expect([kind, whole.plan.tail, whole.expected]).toEqual([kind, [], units]);
        expect(w.plan).toEqual(whole.plan);
        const texts = (x: CalcWorkload) =>
          [...x.source.formulas()].map(({ row, col }) => [
            row,
            col,
            x.source.cell(SHEET, row, col),
          ]);
        expect(texts(w)).toEqual(texts(whole));
      }
  });
});

describe('the closed forms against the generated source', () => {
  /** An independent count of the source: the existing cells of a scan past the extent. */
  function scan(w: CalcWorkload) {
    const extent = calcExtentAt(w.kind, w.expected);
    let formulas = 0;
    let codeUnits = 0;
    let valueCells = 0;
    let numbers = 0;
    let lastRow = -1;
    let lastCol = -1;
    const area = { top: 0, left: 0, bottom: extent.lastRow + 2, right: extent.lastCol + 2 };
    for (const { row, col, input } of w.source.cells(SHEET, area)) {
      lastRow = Math.max(lastRow, row);
      lastCol = Math.max(lastCol, col);
      if (input.kind === 'formula') {
        formulas += 1;
        codeUnits += input.text.length;
      } else {
        valueCells += 1;
        if (input.kind === 'string') codeUnits += input.text.length;
        else numbers += 1;
      }
    }
    let dirty = 0;
    for (const _ of w.dirty()) dirty += 1;
    return {
      totals: { formulas, codeUnits, valueCells, dirty, bytes: codeUnits + 8 * (numbers + dirty) },
      all: [...w.source.formulas()].length,
      lastRow,
      lastCol,
    };
  }

  test.each(CALC_WORKLOAD_KINDS)('%s: totals, results and extent of each tail', (kind) => {
    const min = calcMinUnits(kind);
    for (const units of [
      min,
      min + 1,
      min + 2,
      calcExpected(kind, 2) - 1,
      calcExpected(kind, 2) + 1,
    ]) {
      const w = dev(kind, units);
      const got = scan(w);
      const extent = calcExtentAt(kind, units);
      expect([units, got.totals]).toEqual([units, calcTotalsAt(kind, units)]);
      expect([units, w.totals]).toEqual([units, calcTotalsAt(kind, units)]);
      expect([units, got.all, calcResultsAt(kind, units)]).toEqual([
        units,
        got.totals.formulas,
        extent.formulas,
      ]);
      // The used cells stay within the extent; `graph-references` reads empty value columns.
      expect(got.lastRow).toBe(extent.lastRow);
      expect(got.lastCol).toBeLessThanOrEqual(extent.lastCol);
      expect(calcCounts(w)['build-code-units']).toBe(
        got.totals.codeUnits - (w.phase === 'run' ? textValueUnits(w) : 0)
      );
    }
  });

  /** The code units of the text values of a run. */
  function textValueUnits(w: CalcWorkload) {
    let units = 0;
    for (const { input } of w.source.cells(SHEET, { top: 0, left: 0, bottom: 3, right: 0 }))
      if (input.kind === 'string') units += input.text.length;
    return units;
  }

  test('the sum of the digits of the row numbers, on both sides of each power of 10', () => {
    let sum = 0;
    for (let n = 1; n <= 100_001; n += 1) {
      sum += String(n).length;
      if (n < 120 || n % 10_000 < 3 || n % 10_000 > 9_997)
        expect([n, digitSum(n)]).toEqual([n, sum]);
    }
    expect(digitSum(0)).toBe(0);
  });
});

/** The independent sum of the code units of `graph-references` row by row, with no text. */
function graphCodeUnits(full: number, tail: readonly number[]) {
  const names = Array.from({ length: GRAPH_VALUE_REFERENCES }, (_, i) => columnName(i + 1).length);
  let units = 0;
  const row = (r: number, v: number) => {
    const parts = v + (r > 0 ? 1 : 0);
    let length = r > 0 ? 1 + String(r).length : 0;
    for (let i = 0; i < v; i += 1) length += names[i]! + String(r + 1).length;
    return length + parts - 1;
  };
  for (let r = 0; r < full; r += 1) units += row(r, GRAPH_VALUE_REFERENCES);
  tail.forEach((v, i) => (units += row(full + i, v)));
  return units;
}

describe('the units at the caps, in closed form (no source, no run)', () => {
  test('each workload charges the last unit of its `MAX_*` value; no unit is missing', () => {
    const rows = CALC_WORKLOAD_KINDS.map((kind) => {
      const units = calcUnitsAtCap(kind);
      const a = admitCalcUnits(kind, units);
      if (!a.ok) throw new Error(kind);
      const c = a.counts;
      return [
        kind,
        units,
        ENGINE_CAPS.get(fieldOf(kind))!.max - units,
        a.plan.full,
        a.plan.tail,
        c['formula-cells'],
        c['build-code-units'],
        c['graph-references'],
        c['run-steps'],
        c['text-code-units'],
      ];
    });
    // Kind, units, missing units, whole items, tail, and the units of the five caps.
    expect(rows).toEqual([
      ['formula-cells', 12500, 0, 12500, [], 12500, 12500, 37500, 0, 0],
      ['build-code-units', 250000, 0, 249, [751], 250, 250000, 750, 0, 0],
      ['graph-references', 40000, 0, 888, [37], 889, 190240, 40000, 0, 0],
      ['step-nodes', 200000, 0, 1550, [48], 1551, 196898, 4653, 200000, 0],
      ['step-range-cells', 200000, 0, 12499, [10], 1, 14, 5, 200000, 0],
      ['step-graph-entries', 200000, 0, 1560, [], 64, 896, 383, 200000, 0],
      ['step-text-units', 200000, 0, 99, [650], 100, 900, 500, 200000, 0],
      ['text-code-units', 8000000, 0, 8000, [], 8000, 32000, 32000, 32000, 8000000],
    ]);
  });

  test('the graph code units at the cap, summed row by row without the closed form', () => {
    const a = admitCalcUnits('graph-references', calcUnitsAtCap('graph-references'));
    if (!a.ok) throw new Error('refused');
    expect(graphCodeUnits(a.plan.full, a.plan.tail)).toBe(a.counts['build-code-units']);
    for (const units of [4, 43, 44, 47, 48, 88, 89, 448, 449, 4_503, 15_002, 30_005, 39_999])
      expect([units, calcCountsAt('graph-references', units)['build-code-units']]).toEqual([
        units,
        (() => {
          const b = admitCalcUnits('graph-references', units);
          return b.ok ? graphCodeUnits(b.plan.full, b.plan.tail) : -1;
        })(),
      ]);
  });

  /** Lower target profiles: each field lowered alone, and all together. */
  const PROFILES: readonly Partial<EngineLimits>[] = [
    {},
    { maxFormulaCells: 12_499, maxBuildCodeUnits: 249_999, maxGraphReferences: 39_999 },
    { maxRunSteps: 199_999, maxTextCodeUnits: 7_999_999 },
    {
      maxFormulaCells: 5_000,
      maxBuildCodeUnits: 123_457,
      maxGraphReferences: 16_003,
      maxRunSteps: 100_001,
      maxTextCodeUnits: 999_999,
    },
    {
      maxFormulaCells: 1_237,
      maxBuildCodeUnits: 23_457,
      maxGraphReferences: 4_567,
      maxRunSteps: 76_543,
      maxTextCodeUnits: 54_321,
    },
  ];

  test.each(PROFILES.map((p, i) => [i, p] as const))(
    'profile %d: at the cap of each kind, every other cap and the sheet admit it, or it is refused',
    (_, profile) => {
      for (const kind of CALC_WORKLOAD_KINDS) {
        const field = fieldOf(kind);
        const limit = Math.min(profile[field] ?? Infinity, ENGINE_CAPS.get(field)!.max);
        const a = admitCalcUnits(kind, limit, profile);
        if (!a.ok) {
          // A refusal names another cap whose count passes its limit in the same profile.
          expect(a.reason).toBe('cap');
          const counts = calcCountsAt(kind, limit);
          const other = FIELDS.find((f) => capOf(f) === a.cap)!;
          expect(other).not.toBe(field);
          expect(counts[a.cap!]).toBeGreaterThan(profile[other] ?? ENGINE_CAPS.get(other)!.max);
          expect(() => calcUnitsAtCap(kind, profile)).toThrow(`refused ${kind} at ${limit}: cap`);
          continue;
        }
        expect(calcUnitsAtCap(kind, profile)).toBe(limit);
        expect(a.counts[capOf(field)]).toBe(limit);
        for (const f of FIELDS)
          expect([kind, f, a.counts[capOf(f)] <= (profile[f] ?? ENGINE_CAPS.get(f)!.max)]).toEqual([
            kind,
            f,
            true,
          ]);
        expect(a.extent.lastRow).toBeLessThan(MAX_ROWS);
        expect(a.extent.lastCol).toBeLessThan(MAX_COLS);
      }
    }
  );

  test('the refusals of the most lowered profile are arithmetic and name the cap', () => {
    const profile = PROFILES[4]!;
    expect(
      CALC_WORKLOAD_KINDS.map((kind) => {
        const a = admitCalcUnits(kind, profile[fieldOf(kind)]!, profile);
        return [kind, a.ok ? 'admitted' : a.cap];
      })
    ).toEqual([
      ['formula-cells', 'admitted'],
      ['build-code-units', 'admitted'],
      // 102 rows of graph references: 17,785 code units.
      ['graph-references', 'admitted'],
      // 594 formulas of 127 nodes: more than 23,457 code units.
      ['step-nodes', 'build-code-units'],
      ['step-range-cells', 'admitted'],
      ['step-graph-entries', 'admitted'],
      ['step-text-units', 'admitted'],
      ['text-code-units', 'admitted'],
    ]);
  });
});

describe('admission before construction', () => {
  test('a refusal comes from the closed forms, with a fixed code, and makes no workload', () => {
    // 1,551 formulas would pass a profile of 1,000 formula cells: no source is made.
    expect(admitCalcUnits('step-nodes', 200_000, { maxFormulaCells: 1_000 })).toEqual({
      ok: false,
      reason: 'cap',
      cap: 'formula-cells',
    });
    expect(() => calcWorkloadAt('step-nodes', 200_000, { maxFormulaCells: 1_000 })).toThrow(
      'refused step-nodes at 200000: cap formula-cells'
    );
    // 37,500 graph references for 12,500 formula cells.
    expect(admitCalcUnits('formula-cells', 12_500, { maxGraphReferences: 37_499 })).toEqual({
      ok: false,
      reason: 'cap',
      cap: 'graph-references',
    });
    // The own cap first: more units than its limit.
    expect(admitCalcUnits('text-code-units', 1_001, { maxTextCodeUnits: 1_000 })).toEqual({
      ok: false,
      reason: 'cap',
      cap: 'text-code-units',
    });
    expect(admitCalcUnits('step-range-cells', 200_001)).toEqual({
      ok: false,
      reason: 'cap',
      cap: 'run-steps',
    });
  });

  test('invalid counts and kinds', () => {
    for (const units of [0, -1, 1.5, Number.NaN, Infinity, Number.MAX_SAFE_INTEGER + 1])
      expect(admitCalcUnits('formula-cells', units)).toEqual({
        ok: false,
        reason: 'units-invalid',
      });
    for (const kind of ['__proto__', 'constructor', 'toString', 'other'])
      expect(admitCalcUnits(kind as CalcWorkloadKind, 10)).toEqual({
        ok: false,
        reason: 'kind-unknown',
      });
    expect(() => calcUnitsAtCap('__proto__' as CalcWorkloadKind)).toThrow('no workload');
  });

  test('the development bounds refuse a count before construction', () => {
    expect(() => assertDevUnits('formula-cells', 1_001)).toThrow('1001 formulas');
    expect(() => assertDevUnits('build-code-units', 8_001)).toThrow('8001 code units');
    expect(() => assertDevUnits('step-range-cells', 200_000)).toThrow('bytes');
  });
});

describe('a lower target profile: its last unit and its first refusal in the engine', () => {
  /** One profile that admits every kind at a development size. */
  const SMALL: EngineLimits = {
    maxFormulaCells: 700,
    maxBuildCodeUnits: 7_999,
    maxGraphReferences: 2_101,
    maxRunSteps: 7_999,
    maxTextCodeUnits: 7_001,
  };

  test.each(CALC_WORKLOAD_KINDS)(
    '%s: done and checked with every cap of the profile; one unit less stops at its cap',
    (kind) => {
      const units = calcUnitsAtCap(kind, SMALL);
      expect(units).toBe(SMALL[fieldOf(kind)]);
      const w = dev(kind, units, SMALL);
      expect(w.expected).toBe(units);
      expect(passCalcWorkload(w, SMALL)).toEqual({ status: 'done', checked: true });
      expect(passCalcWorkload(w, { ...SMALL, [w.field]: units - 1 })).toEqual({
        status: 'limit',
        cap: w.cap,
      });
      // Every other cap of the profile holds the exact count of the pass, as the oracle states.
      const counts = calcCounts(w);
      for (const field of FIELDS)
        expect([field, exactCount(w, field, counts[capOf(field)], SMALL)]).toEqual([field, true]);
    }
  );
});

describe('fixed construction: a timed pass builds no input', () => {
  test.each(CALC_WORKLOAD_KINDS)(
    '%s: each read of a formula cell gives the one cell made with the source',
    (kind) => {
      const w = dev(kind, calcExpected(kind, 2) + 1);
      const reads = [...w.source.formulas()].map(({ row, col }) => {
        const first = w.source.cell(SHEET, row, col);
        const again = w.source.cell(SHEET, row, col);
        const scanned = [
          ...w.source.cells(SHEET, { top: row, left: col, bottom: row, right: col }),
        ];
        return first === again && scanned[0]!.input === first && Object.isFrozen(first);
      });
      expect(reads.length).toBeGreaterThan(0);
      expect(reads.every(Boolean)).toBe(true);
    }
  );

  test('a plan is frozen, with its tail', () => {
    const w = calcWorkloadAt('step-text-units', 2_008);
    expect([Object.isFrozen(w.plan), Object.isFrozen(w.plan.tail), w.plan.tail]).toEqual([
      true,
      true,
      [999, 1],
    ]);
  });

  test('the whole rows of one text share one cell', () => {
    const w = calcWorkloadAt('step-nodes', 3 * 129);
    expect(w.source.cell(SHEET, 0, 0)).toBe(w.source.cell(SHEET, 2, 0));
  });
});

describe('mutation controls of a workload with a tail', () => {
  test.each(CALC_WORKLOAD_KINDS)('%s: accepted, and each mutation rejected', (kind) => {
    const units = calcExpected(kind, kind === 'formula-cells' ? 4 : 2) + 1;
    const w = dev(kind, units);
    expect(oracleAccepts(w)).toBe(true);
    for (const { mutation, workload } of calcMutations(w)) {
      assertDevBounds(workload);
      expect([mutation, workload.expected, oracleAccepts(workload)]).toEqual([
        mutation,
        units,
        false,
      ]);
    }
  });
});
