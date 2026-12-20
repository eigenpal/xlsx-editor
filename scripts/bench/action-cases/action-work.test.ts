// The work of each action case, pinned (change `workbook-action-performance`, tasks 1.2 and
// 4.1). Each test varies one dimension of the generated workbook: rows, formulas, layout
// content, or other worksheets. The same counters run in `bun run test`, so a count is exact on
// every machine. The negative controls show that the comparison catches an extra build, a lost
// counter and a mixed change, and that a shipped build holds no probe.

import { describe, expect, test, spyOn } from 'bun:test';
import { Window } from 'happy-dom';
import { gridWorkbook } from '../workbooks.ts';
import { partHasFormula } from '../../../packages/core/src/store/store/calc.ts';
import { workProbeTestRecorder } from '../../../packages/core/src/store/work-probe.ts';
import { runActionCase, type ActionName, type CaseWork } from './cases.ts';
import {
  ActionHarness,
  actionCounterNames,
  measureAction,
  workExcess,
  type ActionWork,
} from './harness.ts';
import { FORMULAS, GRID_2000, GRID_500, LAYOUT, SHEETS, type CasePins } from './pins.ts';
import { actionWorkbook, firstSheetCells } from './workbooks.ts';
import { sheetFacts } from '../../../packages/core/src/editor/sheet-facts.ts';
import {
  readXlsx,
  sheetIndex,
  workbookIndex,
  xmlPartOf,
} from '../../../packages/core/src/store/index.ts';
import { workCounterNames } from '../../../packages/core/src/store/work-probe.ts';

/** Every counter of a pin, with 0 for each counter that it leaves out. */
function full(pin: Partial<ActionWork>): ActionWork {
  const out = {} as Record<string, number>;
  for (const name of actionCounterNames()) out[name] = pin[name] ?? 0;
  return out as ActionWork;
}

/** Each action of `pins` did exactly its pinned work, and the case ran no other action. */
function expectPins(work: CaseWork, pins: CasePins): void {
  expect(Object.keys(work).sort()).toEqual(Object.keys(pins).sort());
  for (const [action, pin] of Object.entries(pins) as [ActionName, Partial<ActionWork>][])
    expect({ action, work: work[action] }).toEqual({ action, work: full(pin) });
}

const cases = new Map<string, Promise<CaseWork>>();
/** Each case runs once for the file. */
const once = (id: string, run: () => Promise<CaseWork>): Promise<CaseWork> => {
  let hit = cases.get(id);
  if (!hit) cases.set(id, (hit = run()));
  return hit;
};

const grid500 = () => once('grid.500', () => runActionCase({ rows: 500 }));
const grid2000 = () => once('grid.2000', () => runActionCase({ rows: 2000 }));

describe('action work', () => {
  test('the probe names every counter once, and the harness reads each one', () => {
    const names = actionCounterNames();
    expect(new Set(names).size).toBe(names.length);
    for (const name of workCounterNames()) expect(names).toContain(name);
  });

  test('grid.500: each action does its pinned work', async () => {
    expectPins(await grid500(), GRID_500);
  }, 60_000);

  test('grid.2000: four times the rows', async () => {
    const [small, large] = [await grid500(), await grid2000()];
    expectPins(large, GRID_2000);
    // The counters of a commit that grow with the rows: the linear work of the design. A
    // selection move grows only by its binary search steps.
    const grows = (action: ActionName) =>
      actionCounterNames().filter((n) => small[action]![n] !== large[action]![n]);
    // The sheet index, the edit state caches, the formula fact, the facts, the hidden lines and
    // the keys of the window do not grow: each is derived from the changed row (`row-delta.ts`,
    // `store/row-facts.ts`), the touched part check reads only the changed row, and the window
    // searches the columns of each row. The tree copies of the derived index grow only with the
    // occupied slots on the path of the row: at most 4 nodes of 32 slots. The row axis of the
    // layout is derived from the changed row, so the layout reads no other row height
    // (`layout/row-axis-delta.ts`). The copy of the row list still grows with the rows.
    expect(grows('commit')).toEqual(['sheetIndexSlotsCopied', 'childNodesCopied']);
    expect(large.commit!.rowsCached).toBe(0);
    expect(large.commit!.rowAxisDeltas).toBe(small.commit!.rowAxisDeltas);
    expect(grows('select')).toEqual([]);
    // Each edit state cache of a commit reads the cells of the changed row only: one row of the
    // sheet, at 500 and at 2000 rows.
    expect(large.commit!.blockedCellsVisits).toBe(small.commit!.blockedCellsVisits);
    expect(large.commit!.blockedCellsVisits).toBe(firstSheetCells({ rows: 2000 }) / 2000);
    expect(large.commit!.touchedRowVisits).toBe(0);
  }, 120_000);

  test('formulas: shared, ordinary and array formulas, a refusal and a shared master edit', async () => {
    const spec = { rows: 500, sharedFormulas: true, ordinaryFormulas: true, arrayFormula: true };
    const work = await once('formulas.500', () => runActionCase(spec));
    expectPins(work, FORMULAS);
    // The refused edit does no store or cache work: the editor state refused it before any op.
    // The window lays out once, to show the refusal.
    for (const name of workCounterNames())
      expect({ name, n: work.refusal![name] }).toEqual({ name, n: 0 });
    expect(work.refusal!.sheetIndexes + work.refusal!.rowsMeasured + work.refusal!.rowsCached).toBe(
      0
    );
    // After the first value commit sets `fullCalcOnLoad`, a commit does not scan for formulas.
    // A workbook without formulas does not scan either: the formula fact of the edited sheet
    // is derived from its changed row.
    expect(work.commit!.formulaScans).toBe(0);
    expect(GRID_500.commit!.formulaScans ?? 0).toBe(0);
    expect(GRID_500.commit!.formulaFactDeltas).toBe(1);
  }, 60_000);

  test('layout: wrapped rows, merged ranges, rules and anchored shapes', async () => {
    const spec = { rows: 500, wrapEvery: 50, mergeEvery: 25, rules: true, anchors: 3 };
    const work = await once('layout.500', () => runActionCase(spec));
    expectPins(work, LAYOUT);
    // The edited row of the commit is wrapped. The layout measures it, and no other wrapped
    // row: the other nine keep their heights, because the wrapped text stays under the
    // measurement budget (`layout/row-axis-delta.ts`).
    expect(work.commit!.rowsMeasured).toBe(1);
    expect(work.commit!.rowsCached).toBe(0);
    expect(work.select!.layoutDrawingsRead).toBe(3);
  }, 60_000);

  test('sheets: nine other worksheets', async () => {
    const work = await once('sheets.500', () => runActionCase({ rows: 500, otherSheets: 9 }));
    expectPins(work, SHEETS);
    // Each commit runs the structure check over all ten worksheets: it checks the edited sheet
    // again and reuses the verdict of each of the nine others.
    expect(work.commit!.structureSheetVisits).toBe(1);
    expect(work.commit!.structureSheetReuses).toBe(9);
    // A visited sheet builds nothing again.
    expect(work.revisit!.sheetIndexes + work.revisit!.sheetFactsBuilds).toBe(0);
  }, 60_000);
});

describe('observer', () => {
  test('sees start, then end with the same work, for each action in order', async () => {
    const calls: [ActionName, 'start' | 'end', ActionWork | undefined][] = [];
    const work = await runActionCase({ rows: 500 }, (name, phase, w) =>
      calls.push([name, phase, w])
    );
    const order = Object.keys(GRID_500) as ActionName[];
    expect(calls.map(([name, phase]) => `${name}:${phase}`)).toEqual(
      order.flatMap((name) => [`${name}:start`, `${name}:end`])
    );
    for (const [name, phase, w] of calls) expect(w).toBe(phase === 'end' ? work[name] : undefined);
    expectPins(work, GRID_500);
  }, 60_000);

  test('a failed check throws before its end', async () => {
    const calls: string[] = [];
    // Four rows are too few: the case refuses before any action.
    await expect(runActionCase({ rows: 4 }, (n, p) => calls.push(`${n}:${p}`))).rejects.toThrow();
    expect(calls).toEqual([]);
  });
});

describe('negative controls', () => {
  test('a formula scan accounts for cell and value elements even on one wide row', () => {
    const probe = workProbeTestRecorder();
    for (const cols of [1, 100, 10_000]) {
      const read = readXlsx(gridWorkbook(1, cols));
      if (!read.ok) throw new Error('The one-row grid did not open.');
      const sheet = workbookIndex(read.pkg)!.sheets[0]!;
      const part = xmlPartOf(read.pkg, sheet.partName)!;
      probe.reset();
      expect(partHasFormula({ ...part })).toBe(false);
      expect(probe.snapshot().formulaScanElements).toBe(9 + 2 * cols);
    }
  });

  test('a setup or destroy exception still releases the window', async () => {
    const window = new Window();
    const close = spyOn(window.happyDOM, 'close');
    spyOn(window.document.body, 'append').mockImplementation(() => {
      throw new Error('setup');
    });
    await expect(ActionHarness.create(window)).rejects.toThrow('setup');
    expect(close).toHaveBeenCalledTimes(1);
    const h = await ActionHarness.create();
    const release = spyOn(h.win.happyDOM, 'close');
    const destroy = h.editor.destroy.bind(h.editor);
    spyOn(h.editor, 'destroy').mockImplementation(() => {
      destroy();
      throw new Error('destroy');
    });
    await expect(h.close()).rejects.toThrow('destroy');
    expect(release).toHaveBeenCalledTimes(1);
  });

  test('an extra sheetFacts build in a commit fails the comparison', async () => {
    const h = await ActionHarness.create();
    try {
      const bytes = actionWorkbook({ rows: 500 });
      await h.warm();
      await h.open(bytes);
      h.commit({ row: 249, col: 1 }, '7000');
      h.paint();
      // The index of the same sheet, built before the measured action.
      const read = readXlsx(bytes);
      if (!read.ok) throw new Error('the workbook did not read');
      const partName = workbookIndex(read.pkg)!.sheets[0]!.partName;
      const index = sheetIndex(xmlPartOf(read.pkg, partName)!);
      const work = measureAction(h, () => {
        h.commit({ row: 250, col: 1 }, '7123');
        // The injected fault: one more facts build, over a copy of an index of 1,500 cells.
        sheetFacts({ ...index });
      });
      // Every counter that the pin leaves out has a limit of 0. The commit reads no cell for its
      // facts; the copy is not an index that `sheetIndex` made, so its facts read its cells. The
      // spread reads `order`, an own property of the index, so it makes the order once.
      expect(workExcess(full(GRID_500.commit!), work)).toEqual([
        'sheetFactsBuilds: 2 > 1',
        'sheetFactsVisits: 1500 > 0',
        'sheetIndexOrderCopies: 1 > 0',
        'sheetIndexOrderEntries: 1500 > 0',
      ]);
      expect(workExcess(GRID_500.commit!, full(GRID_500.commit!))).toEqual([]);
    } finally {
      await h.close();
    }
  }, 60_000);

  test('a report without a counter, or with a count that is not one, fails', () => {
    const report: Record<string, number> = { ...full(GRID_500.commit!) };
    delete report.cellsIndexed;
    report.touchedRowVisits = -1;
    report.sortedKeysEntries = Number.NaN;
    expect(workExcess(full(GRID_500.commit!), report)).toEqual([
      'cellsIndexed: missing or not a count',
      'sortedKeysEntries: missing or not a count',
      'touchedRowVisits: missing or not a count',
    ]);
  });

  test('a reduction in one counter cannot cancel a regression in another', () => {
    const pin = GRID_500.commit!;
    const mixed = { ...full(pin), rowsCached: 0, structureSheetVisits: 2 };
    expect(workExcess(pin, mixed)).toEqual(['structureSheetVisits: 2 > 1']);
  });

  test('a shipped build holds no probe, and a development build holds every probe', async () => {
    const build = async (shipping: boolean) => {
      const r = await Bun.build({
        entrypoints: [`${import.meta.dir}/../../../packages/core/src/index.ts`],
        target: 'browser',
        format: 'esm',
        external: ['harfbuzzjs', 'module'],
        minify: { syntax: true, whitespace: false, identifiers: false },
        define: shipping ? { __XLSX_SHIPPING__: 'true' } : {},
      });
      if (!r.success) throw new Error('the build failed');
      return (await Promise.all(r.outputs.map((o) => o.text()))).join('\n');
    };
    const [shipped, development] = [await build(true), await build(false)];
    for (const text of ['countWork', '__XLSX_SHIPPING__', ...workCounterNames()]) {
      expect({ text, shipped: shipped.includes(text) }).toEqual({ text, shipped: false });
      expect({ text, development: development.includes(text) }).toEqual({
        text,
        development: true,
      });
    }
  }, 120_000);
});
