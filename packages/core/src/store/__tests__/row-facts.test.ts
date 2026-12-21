// The facts that the store derives from a row delta (change `workbook-action-performance`, task
// 2.2, part B): the formula fact of the stale flag (`calc.ts#partHasFormula`), and the cell
// lists of the edit state (`clear-range.ts#blockedCells`, `#masterCells` and
// `cells.ts#arrayRangesOf`). Each check compares a derived fact with a build from a fresh copy
// of the same part, after every step of seeded edit sequences, undo and redo included. The
// work checks show that a stable edit reads only its changed row, at every sheet size, and the
// fault controls show that the comparison and the work checks catch a wrong derivation.
//
// The generated workbooks and the delta source of the tests are in `row-facts-helpers.ts`.

import { beforeEach, describe, expect, test } from 'bun:test';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { readXlsx, xmlPartOf, type XlsxPackage } from '../package/package.ts';
import type { Element, XmlPart } from '../package/tree.ts';
import { attr, child } from '../package/query.ts';
import { saveXlsx } from '../package-write/save.ts';
import { workbookIndex } from '../workbook/workbook-index.ts';
import { sheetIndex } from '../workbook/sheet-index.ts';
import type { RowDelta, RowDeltaMiss } from '../workbook/row-delta.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import type { CellInput, WorkbookOp } from '../store/ops.ts';
import { FORMULA_FACT_RULE, partHasFormula } from '../store/calc.ts';
import { ARRAY_FACT_RULE } from '../store/cells.ts';
import { BLOCKED_CELL_RULE } from '../store/clear-range.ts';
import {
  MAX_DELTA_CHAIN,
  cellsOfRow,
  derivedFact,
  rowFactTestRecorder,
} from '../store/row-facts.ts';
import { workProbeTestRecorder, type WorkCounts } from '../work-probe.ts';
import {
  SHEET,
  type BookSpec,
  openBook,
  sheetPart,
  freshCopy,
  rowDiff,
  freshRows,
  sheetDataOf,
  openFixture,
  linkedDeltas,
  type Facts,
  formulaView,
  arraysView,
  newCaches,
  type Rules,
  RULES,
  derivedFacts,
  builtFacts,
  random,
  set,
  randomStep,
  apply,
  publicReads,
  freshReads,
} from './row-facts-helpers.ts';

const outcomes = rowFactTestRecorder();
const probe = workProbeTestRecorder();

beforeEach(() => {
  outcomes.reset();
  probe.reset();
});

// ---------------------------------------------------------------- tests

describe('derived facts equal fresh builds', () => {
  test('rule level: 60 seeded sequences of 20 steps, with undo, redo, refusals and structure', () => {
    let derivations = 0;
    let steps = 0;
    for (let seed = 1; seed <= 60; seed += 1) {
      const next = random(seed);
      const spec: BookSpec =
        seed % 3 === 0
          ? { rows: 14, rich: true }
          : seed % 3 === 1
            ? { rows: 12 }
            : { rows: 12, oneFormula: true };
      const store = new WorkbookDocumentStore(openBook(spec));
      const caches = newCaches();
      const links = new WeakMap<XmlPart, XmlPart>();
      const deltas = linkedDeltas(links);
      let part = sheetPart(store.package);
      expect(derivedFacts(part, caches, deltas)).toEqual(builtFacts(part));
      for (let i = 0; i < 20; i += 1) {
        const step = randomStep(next, spec.rows);
        const revision = store.revision;
        const ok = apply(store, step);
        if (!ok) expect(store.revision).toBe(revision);
        const after = sheetPart(store.package);
        if (after !== part) links.set(after, part);
        part = after;
        const before = outcomes.snapshot()['formula.delta'] ?? 0;
        expect({ seed, i, facts: derivedFacts(part, caches, deltas) }).toEqual({
          seed,
          i,
          facts: builtFacts(freshCopy(part)),
        });
        derivations += (outcomes.snapshot()['formula.delta'] ?? 0) - before;
        steps += 1;
      }
    }
    // Most steps derive: a structural edit or an unproven step builds again, exactly.
    expect(derivations).toBeGreaterThan(steps / 2);
  });

  test('store level: the public reads equal fresh reads after each step, and after save and reopen', () => {
    for (let seed = 101; seed <= 130; seed += 1) {
      const next = random(seed);
      const spec: BookSpec =
        seed % 2 === 0 ? { rows: 14, rich: true, otherSheets: 2 } : { rows: 12 };
      const store = new WorkbookDocumentStore(openBook(spec));
      // Warm: each read caches a fact for the opened part.
      publicReads(store.package, sheetPart(store.package));
      for (let i = 0; i < 20; i += 1) {
        apply(store, randomStep(next, spec.rows));
        const pkg = store.package;
        expect({ seed, i, reads: publicReads(pkg, sheetPart(pkg)) }).toEqual({
          seed,
          i,
          reads: freshReads(pkg),
        });
        if (i % 7 === 6) {
          const reopened = readXlsx(saveXlsx(pkg));
          if (!reopened.ok) throw new Error('the saved workbook does not open');
          expect(publicReads(reopened.pkg, sheetPart(reopened.pkg))).toEqual(freshReads(pkg));
        }
      }
    }
  });

  test('an edit of another sheet keeps the facts of the sheet: a cache hit, no build', () => {
    const store = new WorkbookDocumentStore(openBook({ rows: 20, otherSheets: 1 }));
    const part = sheetPart(store.package);
    publicReads(store.package, part);
    outcomes.reset();
    probe.reset();
    expect(
      store.transact([
        { op: 'setCellValue', sheet: 'Other 1', ref: 'A1', value: { type: 'number', value: 5 } },
      ]).ok
    ).toBe(true);
    expect(sheetPart(store.package)).toBe(part);
    // The edit itself reads the other sheet. The reads of sheet S after it build nothing.
    probe.reset();
    outcomes.reset();
    publicReads(store.package, part);
    const work = probe.snapshot();
    expect([work.blockedCellsBuilds, work.masterCellsBuilds, work.arrayRangesBuilds]).toEqual([
      0, 0, 0,
    ]);
    expect(outcomes.snapshot()['arrays.delta']).toBeUndefined();
    expect(outcomes.snapshot()['arrays.hit']).toBeGreaterThan(0);
  });

  test('a protected sheet refuses an edit and keeps its part and facts', () => {
    const store = new WorkbookDocumentStore(openBook({ rows: 10, protectedSheet: true }));
    const part = sheetPart(store.package);
    const reads = publicReads(store.package, part);
    const r = store.transact([set('A1', { type: 'number', value: 9 })]);
    expect(r.ok ? null : r.rejection.code).toBe('locked');
    expect(sheetPart(store.package)).toBe(part);
    expect(publicReads(store.package, part)).toEqual(reads);
  });

  test('an edit inside an array range is refused and changes no fact', () => {
    const store = new WorkbookDocumentStore(openBook({ rows: 12, rich: true }));
    const part = sheetPart(store.package);
    const reads = publicReads(store.package, part);
    const r = store.transact([set('F2', { type: 'number', value: 9 })]);
    expect(r.ok ? null : r.rejection.code).toBe('shared-formula');
    expect(sheetPart(store.package)).toBe(part);
    expect(freshReads(store.package)).toEqual(reads);
  });
});

describe('the stale flag after formula insertion and removal', () => {
  const fullCalc = (pkg: XlsxPackage) =>
    attr(child(xmlPartOf(pkg, workbookIndex(pkg)!.mainPart)!.root, 'x:calcPr'), 'fullCalcOnLoad');

  test('a workbook with no formula: a value commit derives "none" and sets no flag', () => {
    const store = new WorkbookDocumentStore(openBook({ rows: 50 }));
    expect(partHasFormula(sheetPart(store.package))).toBe(false);
    expect(store.transact([set('B3', { type: 'number', value: 4 })]).ok).toBe(true);
    expect(fullCalc(store.package)).toBeUndefined();
    expect(outcomes.snapshot()['formula.delta']).toBe(1);
    expect(probe.snapshot().formulaScans).toBe(1);
    // A formula insertion derives "some", and the commit sets the flag (design D3).
    expect(store.transact([set('C4', { type: 'formula', text: 'A1+1' })]).ok).toBe(true);
    expect(fullCalc(store.package)).toBe('1');
    expect(partHasFormula(sheetPart(store.package))).toBe(true);
    expect(probe.snapshot().formulaScans).toBe(1);
  });

  test('removing the only formula: an inexact fact counts the part once, and sets no flag', () => {
    const store = new WorkbookDocumentStore(openBook({ rows: 30, oneFormula: true }));
    // The first scan stops at the formula in A1: the count is unknown.
    expect(partHasFormula(sheetPart(store.package))).toBe(true);
    outcomes.reset();
    probe.reset();
    expect(store.transact([set('A1', { type: 'number', value: 2 })]).ok).toBe(true);
    // The removal cannot be proven from an inexact fact: one counted scan, then no flag.
    expect(outcomes.snapshot()['formula.unproven']).toBe(1);
    expect(probe.snapshot().formulaScans).toBe(1);
    expect(fullCalc(store.package)).toBeUndefined();
    expect(partHasFormula(sheetPart(store.package))).toBe(false);
    // The counted fact is exact: the next commit derives, with no scan.
    probe.reset();
    expect(store.transact([set('B2', { type: 'number', value: 3 })]).ok).toBe(true);
    expect(probe.snapshot().formulaScans).toBe(0);
    expect(outcomes.snapshot()['formula.delta']).toBeGreaterThanOrEqual(1);
  });

  test('the counted fact separates the rows from the content outside the cell table', () => {
    const part = sheetPart(openBook({ rows: 14, rich: true }));
    const f = FORMULA_FACT_RULE.build(part, 'unproven', undefined);
    // Rows 1-10 (column C), 12 (column D) and row 8 (a wrapped formula) hold formulas; Z1 is
    // outside the cell table.
    expect(f).toEqual({ exact: true, rows: 11, outside: true });
    expect(FORMULA_FACT_RULE.build(part, 'no-record', undefined)).toEqual({ exact: false });
  });
});

describe('work of a stable edit', () => {
  /** The work of one numeric commit in row 3, after the reads of the opened part. */
  function commitWork(spec: BookSpec, value: CellInput = { type: 'number', value: 7 }): WorkCounts {
    const store = new WorkbookDocumentStore(openBook(spec));
    publicReads(store.package, sheetPart(store.package));
    probe.reset();
    outcomes.reset();
    expect(store.transact([set('B3', value)]).ok).toBe(true);
    publicReads(store.package, sheetPart(store.package));
    return probe.snapshot();
  }

  /** The counters of the facts of this change. */
  const factWork = (w: WorkCounts) => ({
    blockedCellsBuilds: w.blockedCellsBuilds,
    blockedCellsVisits: w.blockedCellsVisits,
    masterCellsBuilds: w.masterCellsBuilds,
    masterCellsVisits: w.masterCellsVisits,
    arrayRangesBuilds: w.arrayRangesBuilds,
    arrayRangesVisits: w.arrayRangesVisits,
    formulaScans: w.formulaScans,
    formulaScanElements: w.formulaScanElements,
  });

  test('reads only the changed row, with the same work at every row count', () => {
    const small = factWork(commitWork({ rows: 200 }));
    const large = factWork(commitWork({ rows: 2000 }));
    expect(large).toEqual(small);
    // Six cells in the row, read once for each list. The formula step reads the row before and
    // after: one row element and six cell and value pairs each.
    expect(small).toEqual({
      blockedCellsBuilds: 0,
      blockedCellsVisits: 6,
      masterCellsBuilds: 0,
      masterCellsVisits: 6,
      arrayRangesBuilds: 0,
      arrayRangesVisits: 6,
      formulaScans: 0,
      formulaScanElements: 26,
    });
    expect(outcomes.snapshot()).toMatchObject({
      'formula.delta': 1,
      'blocked.delta': 1,
      'masters.delta': 1,
      'arrays.delta': 1,
    });
  });

  test('a text commit and other worksheets do not change the work', () => {
    const base = factWork(commitWork({ rows: 200 }));
    expect(factWork(commitWork({ rows: 200 }, { type: 'string', value: 'text' }))).toEqual(base);
    expect(factWork(commitWork({ rows: 200, otherSheets: 6 }))).toEqual(base);
  });

  test('a wide sheet reads the cells of the changed row only', () => {
    const w = factWork(commitWork({ rows: 300, cols: 60 }));
    expect([w.blockedCellsVisits, w.masterCellsVisits, w.arrayRangesVisits]).toEqual([60, 60, 60]);
    expect([
      w.blockedCellsBuilds,
      w.masterCellsBuilds,
      w.arrayRangesBuilds,
      w.formulaScans,
    ]).toEqual([0, 0, 0, 0]);
  });

  test('undo and redo derive from the restored rows', () => {
    const store = new WorkbookDocumentStore(openBook({ rows: 500 }));
    publicReads(store.package, sheetPart(store.package));
    expect(store.transact([set('B3', { type: 'number', value: 7 })]).ok).toBe(true);
    publicReads(store.package, sheetPart(store.package));
    for (const run of [() => store.undo(), () => store.redo()]) {
      probe.reset();
      expect(run().ok).toBe(true);
      const part = sheetPart(store.package);
      expect(publicReads(store.package, part)).toEqual(freshReads(store.package));
      const w = factWork(probe.snapshot());
      // The fresh copy builds once each: the store part itself derived.
      expect([w.blockedCellsBuilds, w.masterCellsBuilds, w.arrayRangesBuilds]).toEqual([1, 1, 1]);
      // Six cells of the restored row, and the 3,000 cells of the fresh copy.
      expect(w.blockedCellsVisits).toBe(6 + 3000);
    }
  });
});

describe('facts carried at the commit', () => {
  test('a read after the previous revision is released finds the derived facts', async () => {
    const store = new WorkbookDocumentStore(openBook({ rows: 400 }));
    publicReads(store.package, sheetPart(store.package));
    expect(store.transact([set('B3', { type: 'number', value: 7 })]).ok).toBe(true);
    // The store derived each cached fact when it adopted the new package.
    expect(outcomes.snapshot()).toMatchObject({
      'formula.delta': 1,
      'blocked.delta': 1,
      'masters.delta': 1,
      'arrays.delta': 1,
    });
    // A later job: the row delta holds the previous revision weakly, and it can be gone.
    await new Promise((r) => setTimeout(r, 0));
    Bun.gc(true);
    probe.reset();
    outcomes.reset();
    publicReads(store.package, sheetPart(store.package));
    const w = probe.snapshot();
    expect([
      w.blockedCellsBuilds,
      w.masterCellsBuilds,
      w.arrayRangesBuilds,
      w.formulaScans,
    ]).toEqual([0, 0, 0, 0]);
    expect(Object.keys(outcomes.snapshot()).every((k) => k.endsWith('.hit'))).toBe(true);
  });

  test('a fact that no reader cached is not built at the commit', () => {
    const store = new WorkbookDocumentStore(openBook({ rows: 400 }));
    expect(store.transact([set('B3', { type: 'number', value: 7 })]).ok).toBe(true);
    const w = probe.snapshot();
    expect([w.blockedCellsBuilds, w.masterCellsBuilds]).toEqual([0, 0]);
    expect([w.blockedCellsDeltas, w.masterCellsDeltas]).toEqual([0, 0]);
    // The write itself checks the array ranges of the opened part (`arrayFormulaAt`), so the
    // commit derives that fact for the new part from it.
    expect([w.arrayRangesBuilds, w.arrayRangesDeltas]).toEqual([1, 1]);
  });
});

describe('derivation rules', () => {
  test('a chain of deltas derives through each step, and a long chain builds', () => {
    const store = new WorkbookDocumentStore(openBook({ rows: 20 }));
    const caches = newCaches();
    const links = new WeakMap<XmlPart, XmlPart>();
    const first = sheetPart(store.package);
    derivedFacts(first, caches, linkedDeltas(links));
    let part = first;
    for (let i = 0; i < 3; i += 1) {
      expect(store.transact([set(`B${i + 2}`, { type: 'number', value: i })]).ok).toBe(true);
      const next = sheetPart(store.package);
      links.set(next, part);
      part = next;
    }
    outcomes.reset();
    expect(derivedFacts(part, caches, linkedDeltas(links))).toEqual(builtFacts(freshCopy(part)));
    expect(outcomes.snapshot()['formula.delta']).toBe(1);
    // A chain longer than the limit builds, with its reason.
    const long = new Map<XmlPart, XmlPart>();
    const tip = { partName: '/x.xml', root: first.root, nextId: first.nextId };
    let at: XmlPart = tip;
    for (let i = 0; i <= MAX_DELTA_CHAIN; i += 1) {
      const prev = { ...at };
      long.set(at, prev);
      at = prev;
    }
    const cache = new WeakMap<XmlPart, ReturnType<typeof FORMULA_FACT_RULE.build>>();
    cache.set(at, { exact: true, rows: 0, outside: false });
    outcomes.reset();
    derivedFact(tip, cache, FORMULA_FACT_RULE, undefined, (next) => ({
      ...rowDiff(first, first)!,
      previous: long.get(next)!,
    }));
    expect(outcomes.snapshot()['formula.chain-limit']).toBe(1);
  });

  test('another child of the root that changed keeps the formula fact only without a formula', () => {
    // A write outside `x:dimension` widens it in the same op, so the root differs in two
    // children. The row delta covers the rows; the step reads the changed `x:dimension`.
    const store = new WorkbookDocumentStore(
      openFixture({ sheets: [{ name: SHEET, dimension: 'A1:B2', rows: row(1, [c('A1', 1)]) }] })
    );
    const prev = sheetPart(store.package);
    expect(store.transact([set('D5', { type: 'number', value: 3 })]).ok).toBe(true);
    const next = sheetPart(store.package);
    expect(child(next.root, 'x:dimension')).not.toBe(child(prev.root, 'x:dimension'));
    const delta = { ...rowDiff(prev, freshRows(prev, next))!, sheetData: sheetDataOf(next) };
    const derive = (target: XmlPart) => {
      const cache = new WeakMap<XmlPart, ReturnType<typeof FORMULA_FACT_RULE.build>>();
      cache.set(prev, FORMULA_FACT_RULE.build(prev, 'no-record', undefined));
      outcomes.reset();
      const f = derivedFact(target, cache, FORMULA_FACT_RULE, undefined, () => delta);
      return { answer: formulaView(f), outcomes: outcomes.snapshot() };
    };
    expect(derive(next)).toEqual({ answer: false, outcomes: { 'formula.delta': 1 } });
    // The same delta, with a formula cell in the changed child: the step cannot prove the
    // answer, and the owner counts the part.
    const dimAt = next.root.children.indexOf(child(next.root, 'x:dimension')!);
    const withFormula: XmlPart = {
      ...next,
      root: {
        ...next.root,
        children: next.root.children.map((n, i) =>
          i === dimAt ? sheetPart(openBook({ rows: 1, oneFormula: true })).root : n
        ),
      },
    };
    expect(derive(withFormula)).toEqual({ answer: true, outcomes: { 'formula.unproven': 1 } });
  });

  test('a delta miss builds and records its reason', () => {
    const part = sheetPart(openBook({ rows: 5 }));
    for (const miss of ['no-record', 'released', 'not-verified'] as RowDeltaMiss[]) {
      outcomes.reset();
      const f = derivedFact(part, new WeakMap(), FORMULA_FACT_RULE, undefined, () => ({ miss }));
      expect(f).toEqual({ exact: true, rows: 0, outside: false });
      expect(outcomes.snapshot()).toEqual({ [`formula.${miss}`]: 1 });
    }
  });

  test('a malformed delta is unproven and builds exactly', () => {
    const store = new WorkbookDocumentStore(openBook({ rows: 6 }));
    const prev = sheetPart(store.package);
    expect(store.transact([set('B2', { type: 'formula', text: 'A1+1' })]).ok).toBe(true);
    const next = sheetPart(store.package);
    const good = rowDiff(prev, next)!;
    const bad: readonly RowDelta[] = [
      { ...good, changes: [...good.changes, ...good.changes] },
      { ...good, changes: good.changes.map((c) => ({ ...c, row: 0 })) },
      { ...good, changes: good.changes.map((c) => ({ ...c, after: next.root })) },
    ];
    for (const d of bad) {
      const cache = new WeakMap<XmlPart, ReturnType<typeof FORMULA_FACT_RULE.build>>();
      cache.set(prev, { exact: true, rows: 0, outside: false });
      outcomes.reset();
      const f = derivedFact(next, cache, FORMULA_FACT_RULE, undefined, () => d);
      expect(outcomes.snapshot()).toEqual({ 'formula.unproven': 1 });
      expect(formulaView(f)).toBe(true);
    }
  });

  test('a sheet index with a problem never derives a cell list', () => {
    // Two cells with one reference: the index records a problem and keeps the first.
    const pkg = openBook({ rows: 3 });
    const part = sheetPart(pkg);
    const sd = child(part.root, 'x:sheetData')!;
    const row1 = sd.children[0] as Element;
    const dup: Element = { ...row1, children: [...row1.children, row1.children[0]!] };
    const bad: XmlPart = {
      ...part,
      root: {
        ...part.root,
        children: part.root.children.map((n) =>
          n === sd ? { ...sd, children: [dup, ...sd.children.slice(1)] } : n
        ),
      },
    };
    expect(sheetIndex(bad).problems.length).toBeGreaterThan(0);
    const cache = new WeakMap<XmlPart, ReturnType<typeof BLOCKED_CELL_RULE.build>>();
    cache.set(part, BLOCKED_CELL_RULE.build(part, 'no-record', sheetIndex(part)));
    outcomes.reset();
    derivedFact(bad, cache, BLOCKED_CELL_RULE, sheetIndex(bad), () => rowDiff(part, bad)!);
    expect(outcomes.snapshot()).toEqual({ 'blocked.unproven': 1 });
  });

  test('cellsOfRow places cells by the rule of the sheet index', () => {
    const pkg = readXlsx(
      buildXlsx({
        sheets: [
          {
            name: SHEET,
            rows: '<row r="2"><c r="B2"><v>1</v></c><c><v>2</v></c><c r="E2"><v>3</v></c></row>',
          },
        ],
      })
    );
    if (!pkg.ok) throw new Error('open');
    const rowEl = child(child(sheetPart(pkg.pkg).root, 'x:sheetData'), 'x:row')!;
    expect(cellsOfRow(1, rowEl)?.map((c) => c.col)).toEqual([1, 2, 4]);
    // The same element read as another row: the references name row 2, so it is refused.
    expect(cellsOfRow(3, rowEl)).toBeUndefined();
  });
});

describe('fault controls', () => {
  /**
   * The facts that differ from fresh builds at the first step where any differs, or none. Each
   * edit changes one fact: a formula inserted and removed in a workbook with no other formula,
   * then a shared master that a value replaces, so its children unshare.
   */
  function firstDifference(alter: (d: RowDelta) => RowDelta, rules: Rules = RULES): string[] {
    const store = new WorkbookDocumentStore(openBook({ rows: 12 }));
    const caches = newCaches();
    const links = new WeakMap<XmlPart, XmlPart>();
    const deltas = linkedDeltas(links, alter);
    let part = sheetPart(store.package);
    derivedFacts(part, caches, deltas, rules);
    const edits: WorkbookOp[] = [
      set('B2', { type: 'formula', text: 'A1+1' }),
      set('B2', { type: 'number', value: 3 }),
    ];
    const run = (s: WorkbookDocumentStore, ops: readonly WorkbookOp[]): string[] => {
      for (const op of ops) {
        expect(s.transact([op]).ok).toBe(true);
        const next = sheetPart(s.package);
        links.set(next, part);
        part = next;
        const a = derivedFacts(part, caches, deltas, rules);
        const b = builtFacts(freshCopy(part));
        const keys = (Object.keys(a) as (keyof Facts)[]).filter(
          (k) => JSON.stringify(a[k]) !== JSON.stringify(b[k])
        );
        if (keys.length > 0) return keys;
      }
      return [];
    };
    const plain = run(store, edits);
    if (plain.length > 0) return plain;
    const rich = new WorkbookDocumentStore(openBook({ rows: 12, rich: true }));
    part = sheetPart(rich.package);
    derivedFacts(part, caches, deltas, rules);
    return run(rich, [set('C1', { type: 'number', value: 1 })]);
  }

  test('the true delta passes', () => {
    expect(firstDifference((d) => d)).toEqual([]);
  });

  test('a delta that leaves out a change is caught at the first edit', () => {
    expect(firstDifference((d) => ({ ...d, changes: [] }))).toEqual(['formula']);
  });

  test('a delta that leaves out the first changed row is caught for the cell lists', () => {
    // The formula edits change one row each, so they derive nothing wrong when only rows after
    // the first are kept: the edit of the shared master is caught.
    const keepAfterFirst = (d: RowDelta): RowDelta =>
      d.changes.length > 1 ? { ...d, changes: d.changes.slice(1) } : d;
    expect(firstDifference(keepAfterFirst)).toEqual(['masters']);
  });

  test('a formula step that ignores the rows it removes is caught', () => {
    const faulty: Rules = {
      ...RULES,
      formula: {
        ...FORMULA_FACT_RULE,
        step: (prev, d, next) =>
          FORMULA_FACT_RULE.step(
            prev,
            { ...d, changes: d.changes.map(({ before: _, ...c }) => c) },
            next
          ),
      },
    };
    expect(firstDifference((d) => d, faulty)).toEqual(['formula']);
  });

  test('an array step that keeps a removed master is caught', () => {
    // No op removes an array master (a write inside its range is refused), so the test removes
    // F1 from row 1 by a tree edit, and the delta names that row.
    const prev = sheetPart(openBook({ rows: 12, rich: true }));
    const sd = child(prev.root, 'x:sheetData')!;
    const row1 = sd.children.find((n) => n.type === 'element' && n.kind === 'row') as Element;
    const without: Element = {
      ...row1,
      children: row1.children.filter((n) => !(n.type === 'element' && attr(n, 'r') === 'F1')),
    };
    const next: XmlPart = {
      ...prev,
      root: {
        ...prev.root,
        children: prev.root.children.map((n) =>
          n === sd ? { ...sd, children: sd.children.map((r) => (r === row1 ? without : r)) } : n
        ),
      },
    };
    const index = sheetIndex(next);
    const fresh = arraysView(ARRAY_FACT_RULE.build(freshCopy(next), 'no-record', index));
    expect(fresh.masters).toBe(1);
    const derive = (rule: typeof ARRAY_FACT_RULE) => {
      const cache = new WeakMap<XmlPart, ReturnType<typeof ARRAY_FACT_RULE.build>>();
      cache.set(prev, ARRAY_FACT_RULE.build(prev, 'no-record', sheetIndex(prev)));
      return arraysView(derivedFact(next, cache, rule, index, () => rowDiff(prev, next)!));
    };
    expect(derive(ARRAY_FACT_RULE)).toEqual(fresh);
    expect(derive({ ...ARRAY_FACT_RULE, step: (p) => p })).not.toEqual(fresh);
  });

  test('a lost derivation shows as a build in the work counters', () => {
    const part = sheetPart(openBook({ rows: 300 }));
    probe.reset();
    derivedFact(part, new WeakMap(), BLOCKED_CELL_RULE, sheetIndex(part), () => ({
      miss: 'released',
    }));
    const w = probe.snapshot();
    // The stable edit check above requires zero builds and six visits.
    expect([w.blockedCellsBuilds, w.blockedCellsVisits]).toEqual([1, 1800]);
  });
});
