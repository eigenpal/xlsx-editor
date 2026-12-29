// The work and the freshness of the table facts of a snapshot (`table-feedback.ts`): the table at
// the active cell (`x:table`, `CT_Table`, ECMA-376 Part 1, 18.5.1.2) and the filters that have
// criteria (`x:filterColumn`, `CT_FilterColumn`, 18.3.2.7). An edit of a cell value compares no
// table part. After each change, the facts equal those of the saved file in a new package, which
// shares no object with the edited one.

import { afterEach, describe, expect, test } from 'bun:test';
import { BANK, bank } from '../../store/__tests__/worksheet-filter-helpers.ts';
import { PEAR, items } from '../../store/__tests__/table-edit-filter-helpers.ts';
import { readXlsx, type WorkbookOp, type XlsxPackage } from '../../store/index.ts';
import { saveXlsx } from '../../store/package-write/save.ts';
import { tableWorkTestRecorder } from '../../store/workbook/table-work.ts';
import { editingOf } from '../cell-editing.ts';
import { statusSlice, statusView, type StatusNotice } from '../chrome-status.ts';
import { EMPTY_SNAPSHOT } from '../editor-model.ts';
import { englishText } from '../english.ts';
import type { XlsxEditorInstance } from '../index.ts';
import { carryTables, tableState } from '../table-feedback.ts';
import { mountConnected } from './connected-mount.ts';

const SHEET = '/xl/worksheets/sheet1.xml';
const TABLE = '/xl/tables/table1.xml';
const B2 = { row: 1, col: 1 };
const viewers: XlsxEditorInstance[] = [];
afterEach(() => {
  for (const v of viewers.splice(0)) v.destroy();
});

async function open(pkg: XlsxPackage): Promise<XlsxEditorInstance> {
  const { viewer } = await mountConnected(viewers, saveXlsx(pkg));
  viewer.select(B2);
  return viewer;
}
const storeOf = (viewer: XlsxEditorInstance) => editingOf(viewer)!.target!.store;
const factsOf = (viewer: XlsxEditorInstance) => {
  const { activeTable, activeWorksheetFilter, filterNotice } = viewer.snapshot();
  return { activeTable, activeWorksheetFilter, filterNotice };
};

/** The facts of the snapshot, after a check that they equal the ones of the saved file. */
function checked(viewer: XlsxEditorInstance) {
  const read = readXlsx(viewer.save()!);
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  const { sheets, activeSheet, selection } = viewer.snapshot();
  const facts = factsOf(viewer);
  expect(facts).toEqual(tableState(read.pkg, sheets[activeSheet]!.name, SHEET, selection!.active));
  return facts;
}

describe('the work of an edit that changes no table', () => {
  for (const [name, pkg] of [
    ['two tables', () => items({ filter: PEAR, side: '' })],
    ['a worksheet filter', () => bank()],
  ] as const)
    test(`${name}: a value, its undo and redo, and a move of the active cell compare no table part`, async () => {
      const viewer = await open(pkg());
      // The first number and the first text can add workbook parts and flags.
      expect(viewer.enterValue('4', B2).ok).toBe(true);
      expect(viewer.enterValue('first', B2).ok).toBe(true);
      const facts = checked(viewer);
      const work = tableWorkTestRecorder();
      const none = () => {
        const { partChecks, sheetBuilds, definitionReads } = work.snapshot();
        expect({ partChecks, sheetBuilds, definitionReads }).toEqual({
          partChecks: 0,
          sheetBuilds: 0,
          definitionReads: 0,
        });
        expect(factsOf(viewer)).toEqual(facts);
      };
      work.reset();
      viewer.select({ row: 2, col: 1 });
      viewer.select(B2);
      none();
      expect(viewer.enterValue('9', B2).ok).toBe(true);
      none();
      expect(viewer.enterValue('a new text', B2).ok).toBe(true);
      none();
      expect(viewer.undo().ok).toBe(true);
      expect(viewer.redo().ok).toBe(true);
      viewer.select(B2);
      none();
      checked(viewer);
    });
});

describe('a change of a table or a filter shows at once', () => {
  const run = (viewer: XlsxEditorInstance, op: WorkbookOp) => {
    expect(storeOf(viewer).transact([op])).toMatchObject({ ok: true });
    return checked(viewer);
  };
  const names = (viewer: XlsxEditorInstance) => {
    const { activeTable, filterNotice } = checked(viewer);
    return [activeTable?.name, activeTable?.filtered, filterNotice?.tables];
  };
  const ITEMS = { sheet: 'Data', table: 'Items' } as const;

  test('a table filter that is set, undone, set again, and cleared between value edits', async () => {
    const viewer = await open(items({ side: '' }));
    const edit = (text: string) =>
      expect(viewer.enterValue(text, { row: 7, col: 7 }).ok).toBe(true);
    edit('one');
    edit('two');
    viewer.select(B2);
    expect(names(viewer)).toEqual(['Items', false, 0]);
    run(viewer, { op: 'setTableFilter', ...ITEMS, column: 2, values: ['pear'] });
    expect(names(viewer)).toEqual(['Items', true, 1]);
    edit('three');
    viewer.select(B2);
    expect(names(viewer)).toEqual(['Items', true, 1]);
    viewer.undo();
    viewer.undo();
    viewer.select(B2);
    expect(names(viewer)).toEqual(['Items', false, 0]);
    viewer.redo();
    viewer.select(B2);
    expect(names(viewer)).toEqual(['Items', true, 1]);
    run(viewer, { op: 'clearTableFilter', ...ITEMS });
    expect(names(viewer)).toEqual(['Items', false, 0]);
  });

  test('the filter of the other table, a new name, a new range, and no table', async () => {
    const viewer = await open(items({ side: '' }));
    viewer.enterValue('4', { row: 7, col: 7 });
    viewer.select(B2);
    const set = run(viewer, {
      op: 'setTableFilter',
      sheet: 'Data',
      table: 'Side',
      column: 1,
      values: ['odd'],
    });
    expect(set).toMatchObject({
      activeTable: { name: 'Items', filtered: false },
      filterNotice: { table: 'Side', tables: 1 },
    });
    run(viewer, { op: 'renameTable', ...ITEMS, name: 'Fruit' });
    expect(viewer.snapshot().activeTable).toMatchObject({ name: 'Fruit', verified: true });
    viewer.select({ row: 7, col: 1 });
    expect(viewer.snapshot().activeTable).toBeNull();
    run(viewer, { op: 'clearTableFilter', sheet: 'Data', table: 'Side' });
    run(viewer, { op: 'resizeTable', sheet: 'Data', table: 'Fruit', ref: 'A1:C9' });
    expect(viewer.snapshot().activeTable?.name).toBe('Fruit');
    run(viewer, { op: 'convertTableToRange', sheet: 'Data', table: 'Fruit' });
    expect(viewer.snapshot().activeTable).toBeNull();
  });

  test('a worksheet filter, which only the worksheet part holds', async () => {
    const viewer = await open(bank());
    viewer.enterValue('first', { row: 7, col: 7 });
    viewer.select(B2);
    expect(checked(viewer).activeWorksheetFilter).toMatchObject({ filtered: false });
    run(viewer, { op: 'setWorksheetFilter', sheet: 'Bank', colId: 1, values: ['PAY-310'] });
    expect(factsOf(viewer)).toMatchObject({
      activeWorksheetFilter: { filtered: true },
      filterNotice: { worksheet: true },
    });
    viewer.undo();
    viewer.select(B2);
    expect(checked(viewer).activeWorksheetFilter).toMatchObject({ filtered: false });
  });

  test('a renamed sheet keeps its table, and another shown sheet has its own facts', async () => {
    const viewer = await open(items({ filter: PEAR }));
    expect(viewer.renameSheet(0, 'Stock').ok).toBe(true);
    viewer.select(B2);
    expect(checked(viewer).activeTable).toMatchObject({ name: 'Items', verified: true });
    expect(viewer.addSheet().ok).toBe(true);
    expect(factsOf(viewer)).toEqual({
      activeTable: null,
      activeWorksheetFilter: null,
      filterNotice: null,
    });
    viewer.setActiveSheet(0);
    viewer.select(B2);
    expect(checked(viewer).filterNotice?.tables).toBe(1);
  });
});

describe('which changed parts keep the facts', () => {
  /** The filter notice after `name` has the part of `other`, with `parts` as the changed parts. */
  const after = (
    base: XlsxPackage,
    other: XlsxPackage,
    sheet: string,
    name: string,
    parts: readonly string[]
  ) => {
    tableState(base, sheet, SHEET, B2);
    const next = { ...base, parts: new Map(base.parts).set(name, other.parts.get(name)!) };
    carryTables(base, next, parts);
    return tableState(next, sheet, SHEET, B2).activeTable?.filtered;
  };

  test('a changed table part keeps none, and a commit that does not name it would', () => {
    const [plain, filtered] = [items(), items({ filter: PEAR })];
    expect(after(plain, filtered, 'Data', TABLE, [TABLE])).toBe(true);
    expect(after(plain, filtered, 'Data', TABLE, [SHEET, TABLE])).toBe(true);
    // The fault that the check of each name prevents: the facts of the earlier revision stay.
    expect(after(items(), filtered, 'Data', TABLE, [])).toBe(false);
  });

  test('a worksheet with another filter element, a removed part, and a new part keep none', () => {
    const read = (base: XlsxPackage, next: XlsxPackage, parts: readonly string[]) => {
      tableState(base, 'Bank', BANK, B2);
      carryTables(base, next, parts);
      const { activeWorksheetFilter } = tableState(next, 'Bank', BANK, B2);
      return activeWorksheetFilter?.filtered;
    };
    const base = bank();
    const filter =
      '<filterColumn colId="1"><filters><filter val="PAY-310"/></filters></filterColumn>';
    const other = bank({ filter }).parts.get(BANK)!;
    expect(read(base, { ...base, parts: new Map(base.parts).set(BANK, other) }, [BANK])).toBe(true);
    const tables = items();
    const without = new Map(tables.parts);
    without.delete(TABLE);
    const gone = { ...tables, parts: without };
    tableState(tables, 'Data', SHEET, B2);
    carryTables(tables, gone, [TABLE]);
    expect(tableState(gone, 'Data', SHEET, B2).activeTable).toBeNull();
    tableState(gone, 'Data', SHEET, B2);
    const back = { ...tables };
    carryTables(gone, back, [TABLE]);
    expect(tableState(back, 'Data', SHEET, B2).activeTable?.name).toBe('Items');
  });
});

describe('the place of the filter notice in the status strip', () => {
  type Slice = ReturnType<typeof statusSlice>;
  /** The notices that show, in order, each with whether it shows its short text. */
  const shown = (slice: Partial<Slice>) => {
    const base = { ...statusSlice(EMPTY_SNAPSHOT), status: 'ready' as const };
    const view = statusView({ ...base, ...slice }, false, englishText);
    if (view.kind !== 'strip') throw new Error(view.kind);
    return view.notices.filter((n) => n.on).map((n) => [n.id, n.short]);
  };
  const FILTER: Partial<Slice> = { filterTable: 'Items', filterTables: 1 };

  test('it is short after each notice before it, and full before the ones after it', () => {
    expect(shown(FILTER)).toEqual([['filter', false]]);
    const before: [StatusNotice['id'], Partial<Slice>][] = [
      ['pasteBelowTable', { pasteBelowTable: { table: 'Items', range: 'A1:C7', count: 1 } }],
      ['formulaReplaced', { replacedCount: 1, replacedRef: 'C2', replacedColumn: 'Qty' }],
      [
        'formulaCaution',
        { formulaCaution: { ref: 'D8', name: 'Kitchen', kind: 'text', others: 0 } },
      ],
      ['stale', { stale: true }],
      ['pivot', { pivotKind: 'stored', pivotName: 'Sales', pivotSheet: 'Report', pivotCount: 1 }],
    ];
    for (const [id, slice] of before)
      expect(shown({ ...FILTER, ...slice })).toEqual([
        [id, false],
        ['filter', true],
      ]);
    expect(shown({ ...FILTER, protected: true, conditionalHidden: true })).toEqual([
      ['filter', false],
      ['protected', true],
      ['conditionalHidden', true],
    ]);
    expect(shown({ ...FILTER, refusal: { code: 'bad-value' } })).toEqual([['filter', true]]);
  });
});
