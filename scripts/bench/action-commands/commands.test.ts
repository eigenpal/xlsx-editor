// The work of each command case, pinned (change `workbook-action-performance`, task 4.1). Each
// fixture varies one dimension of the generated workbook: formulas and the calculation chain,
// rows, or wrapped text. The counters are exact on every machine. The controls show that the
// comparison catches a missing counter, excess work, work below a pin and a mixed change, that
// each result check fails when its command does not run, and that the saved package reader
// catches a changed cell and a dangling calculation chain.

import { describe, expect, test } from 'bun:test';
import { unzipSync, zipSync } from 'fflate';
import {
  ActionHarness,
  actionCounterNames,
  measureAction,
  type ActionCounter,
} from '../action-cases/harness.ts';
import { sheetFacts } from '../../../packages/core/src/editor/sheet-facts.ts';
import {
  readXlsx,
  sheetIndex,
  workbookIndex,
  xmlPartOf,
} from '../../../packages/core/src/store/index.ts';
import { workCounterNames } from '../../../packages/core/src/store/work-probe.ts';
import {
  COMMAND_FIXTURES,
  COMMAND_NAMES,
  UNEXERCISED_COUNTERS,
  commandCases,
  commandDiff,
  commandFixture,
  exercisedCounters,
  runCommandCase,
  workDiff,
  type CommandName,
  type CommandWork,
} from './index.ts';
import { modelDiff, readSaved } from './saved.ts';
import { CALC_CHAIN_PART, COMMAND_SHEET, commandModel, commandWorkbook } from './workbooks.ts';

const runs = new Map<string, Promise<CommandWork>>();
/** Each fixture runs once for the file. */
const run = (id: string): Promise<CommandWork> => {
  let hit = runs.get(id);
  if (!hit) runs.set(id, (hit = runCommandCase(commandFixture(id).spec)));
  return hit;
};

/** The counters of `command` that differ between two runs. */
const grows = (a: CommandWork, b: CommandWork, command: CommandName): ActionCounter[] =>
  actionCounterNames().filter((n) => a[command]![n] !== b[command]![n]);

describe('command work', () => {
  for (const id of COMMAND_FIXTURES.keys())
    test(`${id}: each command passes its checks and does its pinned work`, async () => {
      expect(commandDiff(await run(id), commandFixture(id).pins)).toEqual([]);
    }, 60_000);

  test('formulas.2000: the linear work of each command, by counter', async () => {
    const [small, large] = [
      await run('commands.formulas.500'),
      await run('commands.formulas.2000'),
    ];
    // An accepted edit derives the sheet index, the edit state caches (`blockedCells`,
    // `masterCells`, `arrayRangesOf`), the formula fact, `sheetFacts`, the hidden lines and the
    // keys of the window from its changed rows (`row-delta.ts`, `store/row-facts.ts`), and the
    // touched part check reads only the changed rows. None of them grows with the rows. The tree
    // copies of a derived index grow only with the occupied slots on the path of a changed row:
    // at most 4 nodes of 32 slots for each row. The layout derives its row axis from the changed
    // rows, so a commit and a paste read no other row height (`layout/row-axis-delta.ts`).
    const scans = (...more: ActionCounter[]): ActionCounter[] =>
      actionCounterNames().filter((n) => ['sheetIndexSlotsCopied', ...more].includes(n));
    expect(grows(small, large, 'staleCommit')).toEqual(
      scans('formulaScanElements', 'childNodesCopied')
    );
    expect(grows(small, large, 'font')).toEqual(scans('rowsMeasured'));
    expect(grows(small, large, 'paste')).toEqual(scans());
    expect(large.staleCommit!.rowsCached + large.paste!.rowsCached).toBe(0);
    // Undo and redo of a structural edit build nothing again, but no row delta reaches the
    // restored revision, so the touched part check reads every row. The charge of the moved
    // history entry reads the rows that the undo numbers again, which its inverse holds, and the
    // slots of the row list (`store/store/history-charge.ts`): the same rows that the undo writes.
    expect(grows(small, large, 'undo')).toEqual(
      actionCounterNames().filter((n) =>
        [
          'touchedRowVisits',
          'touchedChangedRows',
          'historyChargeNodes',
          'historyChargeSlots',
        ].includes(n)
      )
    );
    // A refused command and a save do no work that grows with the rows.
    for (const command of ['lockedValue', 'lockedWidth', 'lockedInsert'] as const)
      expect({ command, grows: grows(small, large, command) }).toEqual({ command, grows: [] });
    expect(grows(small, large, 'save')).toEqual([]);
    // The edit state caches of a commit read the cells of the changed row only, and the touched
    // part check reads no row.
    expect(large.staleCommit!.blockedCellsVisits).toBe(small.staleCommit!.blockedCellsVisits);
    expect(large.staleCommit!.blockedCellsVisits).toBe(4);
    expect(large.staleCommit!.touchedRowVisits).toBe(0);
  }, 120_000);

  test('wrap.500: a width change measures only the wrapped rows; a font change measures all', async () => {
    const [plain, wrap] = [await run('commands.formulas.500'), await run('commands.wrap.500')];
    expect(plain.columnWidth!.rowsMeasured).toBe(0);
    expect(wrap.columnWidth!.rowsMeasured).toBe(10);
    // The tracked excess work of a font change: every row, with or without wrapped text.
    expect(plain.font!.rowsMeasured).toBe(500);
    expect(wrap.font!.rowsMeasured).toBe(500);
    // The edited row only: the other nine wrapped rows keep their heights, because the wrapped
    // text stays under the measurement budget (`layout/row-axis-delta.ts`).
    expect(wrap.staleCommit!.rowsMeasured).toBe(1);
    expect(wrap.staleCommit!.rowAxisDeltas).toBe(1);
    // A new column width and a new font build the row axis in full.
    expect(wrap.columnWidth!.rowAxisFallbacks + wrap.font!.rowAxisFallbacks).toBe(2);
  }, 60_000);

  test('grid.500: without formulas, a value commit scans both sheets and finds no formula', async () => {
    const grid = await run('commands.grid.500');
    expect(grid.staleCommit!.formulaScans).toBe(2);
    expect((await run('commands.formulas.500')).staleCommit!.formulaScans).toBe(1);
  }, 60_000);

  test('refused commands do no store or cache work', async () => {
    for (const id of COMMAND_FIXTURES.keys()) {
      const work = await run(id);
      for (const command of ['lockedValue', 'lockedWidth', 'lockedInsert'] as const)
        for (const name of [...workCounterNames(), 'sheetIndexes', 'rowsMeasured'] as const)
          expect({ id, command, name, n: work[command]![name] }).toEqual({
            id,
            command,
            name,
            n: 0,
          });
    }
  }, 120_000);

  test('every counter is exercised by a command, except the listed ones', async () => {
    const all = await Promise.all([...COMMAND_FIXTURES.keys()].map(run));
    const seen = exercisedCounters(all);
    const missing = actionCounterNames().filter((n) => !seen.has(n));
    expect(missing).toEqual([...UNEXERCISED_COUNTERS.keys()]);
  }, 120_000);
});

describe('catalog', () => {
  test('lists each command of a fixture once, with its route and outcome', () => {
    const cases = commandCases('commands.formulas.500');
    expect(cases.map((c) => c.command)).toEqual([...COMMAND_NAMES]);
    expect(new Set(cases.map((c) => c.id)).size).toBe(cases.length);
    for (const c of cases) expect(c.caller.length * c.outcome.length).toBeGreaterThan(0);
    expect(() => commandCases('commands.none')).toThrow('Unknown command fixture.');
  });

  test('the observer sees start, then end with the same work, for each command in order', async () => {
    const calls: string[] = [];
    const work = await runCommandCase(
      { rows: 60, formulas: true, calcChain: true },
      {
        observer: (name, phase, w) => {
          calls.push(`${name}:${phase}`);
          if (phase === 'end') expect(w).toBeDefined();
        },
      }
    );
    expect(calls).toEqual(COMMAND_NAMES.flatMap((n) => [`${n}:start`, `${n}:end`]));
    expect(Object.keys(work)).toEqual([...COMMAND_NAMES]);
  }, 60_000);
});

describe('negative controls', () => {
  test('an extra sheetFacts build in a commit is excess work; the same commit matches', async () => {
    const { spec, pins } = commandFixture('commands.formulas.500');
    const bytes = commandWorkbook(spec);
    const read = readXlsx(bytes);
    if (!read.ok) throw new Error('the workbook did not read');
    const index = sheetIndex(xmlPartOf(read.pkg, workbookIndex(read.pkg)!.sheets[0]!.partName)!);
    const commit = async (fault: boolean) => {
      const h = await ActionHarness.create();
      try {
        await h.warm();
        await h.open(bytes);
        h.paint();
        return measureAction(h, () => {
          h.commit({ row: 250, col: 1 }, '7123');
          // The injected fault: one more facts build, over a copy of an index of 2,000 cells.
          if (fault) sheetFacts({ ...index });
        });
      } finally {
        await h.close();
      }
    };
    expect(workDiff(pins.staleCommit!, await commit(false))).toEqual([]);
    // The commit reads no cell for its facts; the copy is not an index that `sheetIndex` made,
    // so its facts read each of its cells. The spread reads `order`, an own property of the
    // index, so it makes the order once.
    expect(workDiff(pins.staleCommit!, await commit(true))).toEqual([
      'sheetFactsBuilds: excess 2 > 1',
      'sheetFactsVisits: excess 2000 > 0',
      'sheetIndexOrderCopies: excess 1 > 0',
      'sheetIndexOrderEntries: excess 2000 > 0',
    ]);
  }, 60_000);

  test('a missing counter, a count that is not one, and an unknown counter fail', () => {
    const pin = commandFixture('commands.formulas.500').pins.staleCommit!;
    const report: Record<string, number> = {};
    for (const name of actionCounterNames()) report[name] = pin[name] ?? 0;
    delete report.cellsIndexed;
    report.touchedRowVisits = -1;
    report.sortedKeysEntries = Number.NaN;
    report.extraCounter = 0;
    expect(workDiff(pin, report)).toEqual([
      'cellsIndexed: missing or not a count',
      'sortedKeysEntries: missing or not a count',
      'touchedRowVisits: missing or not a count',
      'extraCounter: not a known counter',
    ]);
  });

  test('work below a pin fails, and a reduction cannot cancel an increase', () => {
    const pin = commandFixture('commands.formulas.500').pins.paste!;
    const report: Record<string, number> = {};
    for (const name of actionCounterNames()) report[name] = pin[name] ?? 0;
    expect(workDiff(pin, { ...report, sheetIndexRowsReindexed: 2 })).toEqual([
      'sheetIndexRowsReindexed: below 2 < 3',
    ]);
    expect(
      workDiff(pin, { ...report, sheetIndexRowsReindexed: 2, structureSheetVisits: 3 })
    ).toEqual(['sheetIndexRowsReindexed: below 2 < 3', 'structureSheetVisits: excess 3 > 1']);
    expect(commandDiff({}, { paste: pin })[0]).toBe('open: not run');
  });

  for (const skip of COMMAND_NAMES)
    test(`the check of ${skip} fails when the command does not run`, async () => {
      const calls: string[] = [];
      const done = runCommandCase(
        { rows: 60, formulas: true, calcChain: true },
        { skip, observer: (name, phase) => calls.push(`${name}:${phase}`) }
      );
      await expect(done).rejects.toThrow();
      expect(calls.at(-1)).toBe(`${skip}:start`);
    }, 60_000);

  test('the saved reader catches a changed, a missing and an extra cell', () => {
    const spec = { rows: 60, formulas: true, calcChain: true };
    const saved = readSaved(commandWorkbook(spec));
    const model = new Map(commandModel(spec).get(COMMAND_SHEET)!);
    const sheet = saved.sheets.get(COMMAND_SHEET)!;
    expect(modelDiff(sheet, model)).toEqual([]);
    model.set('B2', { value: '1' });
    model.delete('A3');
    model.set('J1', { formula: 'A1' });
    expect(modelDiff(sheet, model)).toEqual([
      'B2: {"style":0,"value":"38"} is not {"value":"1"}',
      'J1: missing',
      'A3: not in the model',
    ]);
  });

  test('the saved reader catches a chain relationship whose part is gone', () => {
    const bytes = commandWorkbook({ rows: 60, formulas: true, calcChain: true });
    const whole = readSaved(bytes);
    expect([whole.parts.has(CALC_CHAIN_PART), whole.calcChainNamed]).toEqual([true, true]);
    const files = unzipSync(bytes);
    delete files[CALC_CHAIN_PART];
    const dangling = readSaved(zipSync(files));
    expect([dangling.parts.has(CALC_CHAIN_PART), dangling.calcChainNamed]).toEqual([false, true]);
    const none = readSaved(commandWorkbook({ rows: 60, formulas: true }));
    expect([none.parts.has(CALC_CHAIN_PART), none.calcChainNamed]).toEqual([false, false]);
  });
});
