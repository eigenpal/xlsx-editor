/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
import { describe, expect, test } from 'bun:test';
import { formatCellRef, parseCellRef, sheetNameKey } from '@xlsx-editor.dev/core/store';
import { buildXlsx, row } from '../../../../../scripts/fixtures/builder.ts';
import {
  memorySource,
  type MemoryName,
  type MemorySheet,
} from '../../formula-engine/__tests__/memory-source';
import type { CellRef } from '../../formula-engine/source';
import { readStoredPage } from '../../workbook-source/read-pages';
import { gridBook, open } from '../../workbook-source/__tests__/fixtures';
import { connectedInputs, type FormulaInputs } from '../bindings';
import { GraphBudget, GraphStopped } from '../budget';
import { buildDependencies, type DependencyIndex } from '../dependency-index';

function ref(text: string): CellRef {
  const pos = text.lastIndexOf('!');
  const { row, col } = parseCellRef(text.slice(pos + 1))!;
  return { sheet: text.slice(0, pos), row, col };
}
function load(inputs: FormulaInputs, sheets: string[], budget = new GraphBudget()) {
  const run = buildDependencies(inputs, sheets, budget);
  for (;;) {
    const step = run.next();
    if (step.done) return step.value;
  }
}
function query(
  index: DependencyIndex,
  apply: (b: GraphBudget, visit: (id: number) => void) => void
) {
  const found = new Set<string>();
  apply(new GraphBudget(), (id) => {
    const point = index.formula(id).ref;
    found.add(point.sheet + '!' + formatCellRef(point));
  });
  return [...found].sort();
}
function fixture(data: MemorySheet[], names: MemoryName[] = []) {
  const source = memorySource(data, names);
  const index = load(
    { source },
    data.map((s) => s.name)
  );
  return {
    source,
    index,
    readers: (at: string) => query(index, (b, f) => index.readers(ref(at), b, f)),
    before: (at: string) => query(index, (b, f) => index.prerequisites(index.at(ref(at))!, b, f)),
    names: (scope: string | null, key: string) =>
      query(index, (b, f) => index.nameUsers(scope, sheetNameKey(key), b, f)),
  };
}

describe('connected formula inputs', () => {
  test('identical formulas on different sheets share syntax but bind local cells and names separately', () => {
    const { index, readers, names } = fixture(
      [
        { name: 'Jan', cells: { A1: 5, B1: { f: 'A1*Rate' }, C1: { f: 'A1*Rate+1' } } },
        { name: 'Feb', cells: { A1: 7, B1: { f: 'A1*Rate' }, C1: { f: 'A1*Rate+2' } } },
      ],
      [
        { scope: 'Jan', name: 'Rate', text: 'Jan!$D$1' },
        { scope: 'Feb', name: 'Rate', text: 'Feb!$E$1' },
      ]
    );
    const bound = (at: string) => index.formula(index.at(ref(at))!);
    expect(bound('Jan!B1').tree).not.toBeNull();
    expect(bound('Jan!B1').tree).toBe(bound('Feb!B1').tree);
    expect(bound('Jan!B1').inputs[0]!.areas).toBe(bound('Feb!B1').inputs[0]!.areas);
    expect(bound('Jan!B1').inputs[1]!.areas).not.toEqual(bound('Feb!B1').inputs[1]!.areas);
    expect(bound('Jan!C1').tree).not.toBe(bound('Feb!C1').tree);
    expect(readers('Jan!A1')).toEqual(['Jan!B1', 'Jan!C1']);
    expect(readers('Feb!A1')).toEqual(['Feb!B1', 'Feb!C1']);
    expect(names('Jan', 'Rate')).toEqual(['Jan!B1', 'Jan!C1']);
    expect(names('Feb', 'Rate')).toEqual(['Feb!B1', 'Feb!C1']);
    expect(readers('Jan!D1')).toEqual(['Jan!B1', 'Jan!C1']);
    expect(readers('Feb!E1')).toEqual(['Feb!B1', 'Feb!C1']);
    expect(index.retained.templates.codeUnits).toBe(32);
  });

  test('a repeated reference keeps its spelling, prefix and original coordinates in one build only', () => {
    const f = "SUM($A1:B$4)+'Pay Day'!$C$3";
    const data: MemorySheet[] = [
      { name: 'Ledger', cells: { D1: { f }, F6: { f } } },
      { name: 'Pay Day', cells: { C3: 10 } },
    ];
    const { index, readers } = fixture(data);
    const first = index.formula(index.at(ref('Ledger!D1'))!);
    const second = index.formula(index.at(ref('Ledger!F6'))!);
    expect(first.tree).not.toBeNull();
    expect(first.tree).toBe(second.tree);
    expect(second.inputs[0]!.areas).toEqual([{ top: 0, left: 0, bottom: 3, right: 1 }]);
    expect(second.inputs[1]!.areas).toBe(first.inputs[1]!.areas);
    expect(second.inputs[1]!.areas[0]!.prefix).toBe("'Pay Day'!");
    expect(readers('Ledger!B4')).toEqual(['Ledger!D1', 'Ledger!F6']);
    expect(readers('Pay Day!C3')).toEqual(['Ledger!D1', 'Ledger!F6']);
    expect(readers('Ledger!D9')).toEqual([]);
    const other = fixture(data).index;
    const separate = other.formula(other.at(ref('Ledger!D1'))!);
    expect(separate.tree).not.toBe(first.tree);
    expect(separate.inputs[1]!.areas).not.toBe(first.inputs[1]!.areas);
  });

  test('empty cross-sheet and full column references, unions and repeated inputs', () => {
    const { index, readers, before, source } = fixture([
      { name: 'Price List', cells: { A1: 2, A4: { f: '7*3' }, C2: { f: '1' } } },
      {
        name: 'Totals',
        cells: {
          B1: { f: "SUM('Price List'!A:A)" },
          C1: { f: 'B1+B1' },
          D1: { f: "SUM(('Price List'!A2:A6,'Price List'!C1:C2))" },
          E1: { f: "SUM('Price List'!1048576:1048576)" },
        },
      },
    ]);
    expect(index.size).toBe(6);
    expect(readers('Price List!A3')).toEqual(['Totals!B1', 'Totals!D1']);
    expect(readers('Price List!A1048576')).toEqual(['Totals!B1', 'Totals!E1']);
    expect(readers('Price List!XFD1048576')).toEqual(['Totals!E1']);
    expect(readers('Totals!B1')).toEqual(['Totals!C1']);
    expect(readers('Price List!B1')).toEqual([]);
    expect(before('Totals!B1')).toEqual(['Price List!A4']);
    expect(before('Totals!D1')).toEqual(['Price List!A4', 'Price List!C2']);
    expect(source.calls).toMatchObject({ formulas: 1, cells: 0, positions: 0, cell: 6 });
  });

  test('name lookups include missing local names and respect local shadowing', () => {
    const { names, readers } = fixture(
      [
        { name: 'Prices', cells: { D1: { f: '1' } } },
        {
          name: 'Main',
          cells: { A1: { f: 'Rate' }, A2: { f: 'MISSING' }, A3: { f: 'Other!Rate' } },
        },
        { name: 'Other', cells: { A1: { f: 'RATE' } } },
      ],
      [
        { name: 'rate', text: 'Prices!$D$1' },
        { scope: 'Other', name: 'rate', text: 'Prices!$E$2' },
      ]
    );
    expect(names(null, 'RaTe')).toEqual(['Main!A1']);
    expect(names('Main', 'rate')).toEqual(['Main!A1']);
    expect(names('Other', 'Rate')).toEqual(['Main!A3', 'Other!A1']);
    expect(names('Main', 'missing')).toEqual(['Main!A2']);
    expect(names(null, 'missing')).toEqual(['Main!A2']);
    expect(readers('Prices!D1')).toEqual(['Main!A1']);
    expect(readers('Prices!E2')).toEqual(['Main!A3', 'Other!A1']);
  });

  test('shared formula children bind by position without an ordering edge to the master', () => {
    const bytes = buildXlsx({
      sheets: [
        {
          name: 'Items',
          rows:
            row(2, [
              '<c r="B2"><v>2</v></c>',
              '<c r="D2"><f t="shared" si="0" ref="D2:D3">B2*C2</f><v>10</v></c>',
            ]) +
            row(3, ['<c r="B3"><v>3</v></c>', '<c r="D3"><f t="shared" si="0"/><v>21</v></c>']) +
            row(4, ['<c r="D4"><f>SUM(D2:D3)</f><v>31</v></c>']),
        },
      ],
    });
    const { snapshot } = open(bytes);
    const inputs = connectedInputs(snapshot);
    const index = load(inputs, ['Items']);
    expect(query(index, (b, f) => index.sharedChildren(ref('Items!D2'), b, f))).toEqual([
      'Items!D3',
    ]);
    expect(query(index, (b, f) => index.readers(ref('Items!D2'), b, f))).toEqual(['Items!D4']);
    expect(query(index, (b, f) => index.readers(ref('Items!B2'), b, f))).toEqual(['Items!D2']);
    expect(query(index, (b, f) => index.readers(ref('Items!B3'), b, f))).toEqual(['Items!D3']);
    expect(query(index, (b, f) => index.prerequisites(index.at(ref('Items!D3'))!, b, f))).toEqual(
      []
    );
    expect(index.retained.templates.hits).toBeGreaterThanOrEqual(1);
    expect(inputs.source.cell('Items', 1, 3)).toMatchObject({ kind: 'formula', stored: null });
  });

  test('unavailable formulas keep identities and dynamic calls remain conservative', () => {
    const { index, readers } = fixture([
      {
        name: 'A',
        cells: {
          B1: { f: 'NOW()' },
          B2: { f: 'INDIRECT(A1)' },
          B3: { f: 'SUBTOTAL(9,A1:A3)' },
          B4: { f: 'A1+' },
        },
      },
      { name: 'Gone', available: false, cells: { A1: { f: '4' } } },
    ]);
    expect(index.formula(index.at(ref('Gone!A1'))!).available).toBe(false);
    expect(index.formula(index.at(ref('A!B4'))!).tree).toBe(null);
    expect(query(index, (b, f) => index.matching('anywhere', b, f))).toContain('A!B2');
    expect(query(index, (b, f) => index.matching('visibility', b, f))).toEqual(['A!B3']);
    expect(query(index, (b, f) => index.matching('volatile', b, f))).toEqual(['A!B1', 'A!B2']);
    expect(readers('A!A3')).toEqual(['A!B3']);
  });

  test('replacing a reference unlinks the old edges and preserves unrelated identities', () => {
    const { source, index, readers, before } = fixture([
      { name: 'S', cells: { B1: { f: 'SUM(A1:A5)' }, C1: { f: 'B1' }, D1: { f: '5' } } },
    ]);
    const other = index.at(ref('S!D1'))!;
    const changed = source.with('S', { B1: { f: 'A7' } });
    const edit = index.editor({ source: changed }, new GraphBudget());
    const at = ref('S!B1');
    edit(at, { ...at, available: true });
    expect(readers('S!A4')).toEqual([]);
    expect(readers('S!A7')).toEqual(['S!B1']);
    expect(before('S!C1')).toEqual(['S!B1']);
    edit(at, null);
    expect(before('S!C1')).toEqual([]);
    expect(readers('S!A7')).toEqual([]);
    expect(readers('S!B1')).toEqual(['S!C1']);
    expect(index.at(ref('S!D1'))).toBe(other);
  });

  test('a rejected patch cannot publish any remaining bindings', () => {
    const { source, index } = fixture([{ name: 'S', cells: { B1: { f: 'A1' }, B2: { f: 'A2' } } }]);
    const edit = index.editor({ source }, new GraphBudget({ codeUnits: 1 }));
    const at = ref('S!B1');
    expect(() => edit(at, { ...at, available: true })).toThrow('codeUnits');
    expect(() => index.at(ref('S!B2'))).toThrow('invalid-source');
  });

  test('a shared translation outside the sheet keeps the master link and withholds its answer', () => {
    const rows =
      row(1, ['<c r="A1"><f t="shared" si="7" ref="A1:A2">B1048576+1</f><v>9</v></c>']) +
      row(2, ['<c r="A2"><f t="shared" si="07"/><v>12</v></c>']);
    const { snapshot } = open(buildXlsx({ sheets: [{ name: 'S', rows }] }));
    const input = connectedInputs(snapshot);
    const index = load(input, ['S']);
    expect(input.source.cell('S', 1, 0)).toEqual({ kind: 'unknown' });
    expect(index.formula(index.at(ref('S!A2'))!).tree).toBeNull();
    expect(
      query(index, (budget, visit) => index.sharedChildren(ref('S!A1'), budget, visit))
    ).toEqual(['S!A2']);
  });

  test('a build can stop between empty sheets, before its first formula', () => {
    const sheets = Array.from({ length: 2100 }, (_, n) => 'S' + n);
    const abort = new AbortController();
    const budget = new GraphBudget({}, abort.signal);
    const run = buildDependencies({ source: memorySource([]) }, sheets, budget);
    expect(run.next().done).toBe(false);
    expect(budget.visits).toBe(2048);
    abort.abort();
    expect(() => run.next()).toThrow('cancelled');
  });

  test('a cold value-only sheet reserves each visit and never keeps partial keys', () => {
    const { snapshot } = open(gridBook(700));
    const input = connectedInputs(snapshot);
    expect(() => load(input, ['Grid'], new GraphBudget({ visits: 1 }))).toThrow('visits');
    expect(snapshot.work().keysSorted).toBe(0);
    const abort = new AbortController();
    const budget = new GraphBudget({}, abort.signal);
    const run = buildDependencies(input, ['Grid'], budget);
    expect(run.next().done).toBe(false);
    expect(snapshot.work().keysSorted).toBe(0);
    abort.abort();
    expect(() => run.next()).toThrow('cancelled');
    expect(load(input, ['Grid']).size).toBe(0);
    expect(snapshot.work().keysSorted).toBe(2100);
    const again = new GraphBudget();
    expect(load(input, ['Grid'], again).size).toBe(0);
    expect(again.visits).toBeGreaterThanOrEqual(2100);
    expect(snapshot.work().keysSorted).toBe(2100);
  });

  test('a page and a child read finish the same index while a build is paused', () => {
    const rows =
      row(1, ['<c r="A1"><f t="shared" si="7" ref="A1:A2">C1+1</f></c>']) +
      row(2, ['<c r="A2"><f t="shared" si="7"/><v>12</v></c>']) +
      Array.from({ length: 2050 }, (_, i) => row(i + 3, [`<c r="C${i + 3}"><v>5</v></c>`])).join(
        ''
      );
    const { snapshot } = open(buildXlsx({ sheets: [{ name: 'S', rows }] }));
    const input = connectedInputs(snapshot);
    const run = buildDependencies(input, ['S'], new GraphBudget());
    expect(run.next().done).toBe(false);
    expect(
      readStoredPage(snapshot, null, {
        revision: snapshot.revision,
        generation: 0,
        sheet: 0,
        r0: 0,
        c0: 0,
        r1: 2,
        c1: 3,
      }).ok
    ).toBe(true);
    expect(input.source.cell('S', 1, 0)).toMatchObject({
      kind: 'formula',
      text: 'C2+1',
      stored: null,
    });
    expect(snapshot.work().translations).toBe(1);
    let next = run.next();
    while (!next.done) next = run.next();
    expect(next.value.size).toBe(2);
    expect(snapshot.work()).toMatchObject({ keysSorted: 2052, sheetsIndexed: 1, translations: 1 });
  });

  test('independent readers keep the correct identity after a thousand sparse lookups', () => {
    const cells = Object.fromEntries(
      Array.from({ length: 10_000 }, (_, i) => ['B' + (i + 1), { f: 'A' + (i + 1) + '*2+1' }])
    );
    const { index } = fixture([{ name: 'S', cells }]);
    expect(index.size).toBe(10_000);
    const budget = new GraphBudget();
    for (let i = 0; i < 1000; i++) {
      const row = (i * 7919) % 10000;
      const seen: number[] = [];
      index.readers({ sheet: 'S', row, col: 0 }, budget, (id) => seen.push(id));
      expect(seen).toHaveLength(1);
      expect(index.formula(seen[0]!).ref).toEqual({ sheet: 'S', row, col: 1 });
    }
    expect(budget.visits).toBeLessThan(12_000);
  });

  // x:f (CT_CellFormula, ECMA-376 Part 1, 18.3.1.40).
  test('a possible read keeps its readers, but it is no prerequisite', () => {
    const { index, readers, before } = fixture([
      { name: 'S', cells: { A1: { f: 'SUM(C1:D9)' }, C2: { f: '1' }, D2: { f: 'A1' } } },
    ]);
    expect(before('S!A1')).toEqual(['S!C2', 'S!D2']);
    const id = index.at(ref('S!A1'))!;
    const area = (left: number, right: number) => [{ top: 0, left, bottom: 8, right }];
    const reads = [
      { sheet: 'S', areas: area(2, 2), start: 0 },
      { sheet: 'S', areas: area(2, 3), start: 0, possible: true as const },
    ];
    for (const _ of index.replaceReads(new Map([[id, reads]]), new GraphBudget()));
    expect(before('S!A1')).toEqual(['S!C2']);
    // An edit of either column still reaches the formula.
    expect(readers('S!C5')).toEqual(['S!A1']);
    expect(readers('S!D5')).toEqual(['S!A1']);
  });

  test('build work and cancellation precede publication', () => {
    const cells = Object.fromEntries(
      Array.from({ length: 500 }, (_, i) => ['B' + (i + 1), { f: 'A' + (i + 1) + '*2+1' }])
    );
    const source = memorySource([{ name: 'S', cells }]);
    for (const cap of ['formulas', 'visits', 'references', 'codeUnits'] as const)
      expect(() => load({ source }, ['S'], new GraphBudget({ [cap]: 1 }))).toThrow(cap);
    const abort = new AbortController();
    const build = buildDependencies({ source }, ['S'], new GraphBudget({}, abort.signal));
    expect(build.next().done).toBe(false);
    abort.abort();
    expect(() => build.next()).toThrow(GraphStopped);
  });
});
