/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The engine quota of a snapshot source (server task 2.2): the master formula that a shared
// child (`CT_CellFormula`, ECMA-376 Part 1, 18.3.1.40) gets is charged to the build before it is
// moved, also when it cannot move, and once for each snapshot. A proof entry is read once.
import { describe, expect, test } from 'bun:test';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { buildFormulaGraph } from '../../formula-engine/graph';
import { runFormulas } from '../../formula-engine/run';
import { proofLayer, provenCellSource } from '../proven-source';
import type { WorkbookSnapshot } from '../snapshot';
import { open, quantityBook } from './fixtures';

/** A shared group: a master formula `head+"x…"` of 2,000 `x` and `n` children. */
function group(head: string, n: number) {
  const text = `${head}+"${'x'.repeat(2000)}"`;
  const master = `<f t="shared" si="0" ref="A1:A${n + 1}">${text}</f><v>0</v>`;
  const rows =
    row(1, [`<c r="A1">${master}</c>`, c('B1', 1)]) +
    Array.from({ length: n }, (_, j) =>
      row(j + 2, [`<c r="A${j + 2}"><f t="shared" si="0"/><v>0</v></c>`])
    ).join('');
  return { text, snapshot: open(buildXlsx({ sheets: [{ name: 'S', rows }] })).snapshot };
}
const source = (s: WorkbookSnapshot) => {
  const made = provenCellSource(s, null);
  if (!made.ok) throw new Error(made.refusal);
  return made.source;
};
const units = (r: ReturnType<typeof buildFormulaGraph>) =>
  r.status === 'done' ? r.work['build-code-units'] : undefined;

describe('the build charges the moves of shared children', () => {
  test('children that move off the grid: each master text is charged, and nothing past it', () => {
    const { text, snapshot } = group('B1048576', 8);
    const total = text.length * 9;
    const short = buildFormulaGraph(source(snapshot), { maxBuildCodeUnits: total - 1 });
    expect(short).toMatchObject({ status: 'limit', cap: 'build-code-units' });
    expect(snapshot.work().translatedUnits).toBeLessThanOrEqual(total - 1);
    const fresh = group('B1048576', 8).snapshot;
    expect(units(buildFormulaGraph(source(fresh), { maxBuildCodeUnits: total }))).toBe(total);
    expect(fresh.work()).toMatchObject({ translations: 8, translatedUnits: 8 * text.length });
  });

  test('ordinary children: the master text before the move, then the moved text', () => {
    const { text, snapshot } = group('B1', 8);
    const built = units(buildFormulaGraph(source(snapshot)));
    let moved = 0;
    for (let r = 1; r <= 8; r += 1) {
      const cell = source(snapshot).cell('S', r, 0);
      if (cell.kind !== 'formula') throw new Error('formula');
      moved += cell.text.length;
    }
    expect(built).toBe(text.length + 8 * text.length + moved);
    // The moves are kept for the snapshot: a later build charges the moved texts only.
    expect(units(buildFormulaGraph(source(snapshot)))).toBe(text.length + moved);
    expect(snapshot.work().translations).toBe(8);
  });

  test('the moves never pass the budget of the build', () => {
    for (const head of ['B1', 'B1048576'])
      for (const limit of [1, 2004, 2005, 4010, 6000, 12_000, 40_000]) {
        const { snapshot } = group(head, 32);
        buildFormulaGraph(source(snapshot), { maxBuildCodeUnits: limit });
        expect(snapshot.work().translatedUnits).toBeLessThanOrEqual(limit);
      }
  });

  test('a full run stays inside the default budget for a large group', () => {
    const { snapshot } = group('B1', 128);
    const r = runFormulas(source(snapshot), source(snapshot).formulas());
    expect(r).toMatchObject({ status: 'limit', cap: 'build-code-units' });
    expect(snapshot.work().translatedUnits).toBeLessThanOrEqual(250_000);
  });
});

describe('a proof entry is read once', () => {
  const s = open(quantityBook()).snapshot;
  const base = { sheet: 'Calc', row: 0, col: 1 };
  const layer = (entry: unknown) => proofLayer(s, 1, [entry as never]);

  test('a value getter that changes keeps the value that was checked', () => {
    let calls = 0;
    const r = layer({
      ...base,
      value: {
        kind: 'number',
        get value() {
          calls += 1;
          return calls === 1 ? 100 : Number.NaN;
        },
      },
    });
    expect(r.ok && r.layer.get('Calc', 0, 1)).toEqual({ kind: 'number', value: 100 });
    expect(calls).toBe(1);
  });

  test('a text getter that grows keeps the checked text', () => {
    let calls = 0;
    const r = layer({
      ...base,
      value: {
        kind: 'string',
        get text() {
          calls += 1;
          return calls === 1 ? 'good' : 'x'.repeat(65_537);
        },
      },
    });
    expect(r.ok && r.layer.get('Calc', 0, 1)).toEqual({ kind: 'string', text: 'good' });
  });

  test('a cell getter that changes stores the proof at the checked cell', () => {
    let calls = 0;
    const r = layer({
      sheet: 'Calc',
      row: 0,
      get col() {
        calls += 1;
        return calls === 1 ? 1 : 2;
      },
      value: { kind: 'number', value: 100 },
    });
    expect(r.ok && r.layer.get('Calc', 0, 1)).toEqual({ kind: 'number', value: 100 });
    expect(r.ok && r.layer.get('Calc', 0, 2)).toBeUndefined();
    expect(calls).toBe(1);
  });

  test('plain values keep their checks (control)', () => {
    expect(layer({ ...base, value: { kind: 'number', value: 100 } }).ok).toBe(true);
    expect(layer({ ...base, value: { kind: 'number', value: Number.NaN } })).toEqual({
      ok: false,
      refusal: 'bad-value',
    });
  });
});
