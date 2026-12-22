// The step that an undo and a redo move next (`history-depth.ts`): one object for one entry,
// through each move, and gone from the history with it.

import { expect, test } from 'bun:test';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { readXlsx, WorkbookDocumentStore, type HistorySelection } from '../index.ts';
import { historySteps } from '../store/history-depth.ts';

const AT = { row: 0, col: 0 };
const after: HistorySelection = {
  sheet: 'S',
  range: [0, 0, 0, 0],
  active: AT,
  anchor: AT,
  focus: AT,
};

function open() {
  const read = readXlsx(buildXlsx({ sheets: [{ name: 'S', rows: row(1, [c('A1', 1)]) }] }));
  if (!read.ok) throw new Error('no workbook');
  const store = new WorkbookDocumentStore(read.pkg);
  const set = (value: number, options: Parameters<typeof store.transact>[1] = {}) =>
    store.transact(
      [{ op: 'setCellValue', sheet: 'S', ref: 'A1', value: { type: 'number', value } }],
      { selectionAfter: after, ...options }
    );
  return { store, set };
}

test('an entry keeps its step through undo and redo, and equal entries have their own', () => {
  const { store, set } = open();
  expect(historySteps(store)).toEqual({ undo: undefined, redo: undefined });
  set(2);
  const first = historySteps(store).undo!;
  set(3);
  const second = historySteps(store).undo!;
  expect(second).toEqual(first);
  expect(second).not.toBe(first);
  for (let round = 0; round < 3; round += 1) {
    store.undo();
    expect(historySteps(store).undo).toBe(first);
    expect(historySteps(store).redo).toBe(second);
    store.undo();
    expect(historySteps(store).undo).toBeUndefined();
    expect(historySteps(store).redo).toBe(first);
    store.redo();
    store.redo();
    expect(historySteps(store).undo).toBe(second);
  }
  // A caller gets a copy, and the step is frozen.
  store.undo();
  expect(store.selectionForRedo()).toEqual(second);
  expect(store.selectionForRedo()).not.toBe(second);
  expect(Object.isFrozen(second)).toBe(true);
});

test('a new edit drops the redo steps, and a change outside the history drops all', () => {
  const { store, set } = open();
  set(2);
  store.undo();
  set(3, { selectionAfter: undefined });
  expect(historySteps(store)).toEqual({ undo: undefined, redo: undefined });
  set(4);
  expect(historySteps(store).undo).toBeDefined();
  set(5, { origin: 'system' });
  expect(historySteps(store)).toEqual({ undo: undefined, redo: undefined });
});
