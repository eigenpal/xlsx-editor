// Clean and incremental reads in both orders (change `workbook-action-performance`, task 2.4).
// Seeded action sequences run on two stores that open the same bytes; store A reads its warm
// revision before the saved bytes read again, store B after them. All four answers, the work of
// the two warm reads, and the history must agree after each action
// (`incremental-reads-helpers.ts`). Each sequence has a refused transaction and a structural op.

import { beforeAll, describe, expect, test } from 'bun:test';
import type { TextMeasurer } from '../../layout/text/measurer.ts';
import { substituteMeasurer } from '../../layout/__tests__/test-fonts.ts';
import {
  action,
  random,
  readPackage,
  reads,
  reopened,
  runSequence,
  workbookBytes,
  workOf,
  type RunTotals,
} from './incremental-reads-helpers.ts';
import { WorkbookDocumentStore } from '../../store/store/document-store.ts';
import type { WorkbookOp } from '../../store/store/ops.ts';

let measurer: TextMeasurer;
beforeAll(async () => {
  measurer = await substituteMeasurer();
});

const SEQUENCES = 24;
const LENGTH = 8;

const expectEqual = (actual: unknown, expected: unknown): void => {
  expect(actual).toEqual(expected);
};

describe('clean and incremental reads in both orders', () => {
  test(`agree after each action of ${SEQUENCES} seeded sequences`, () => {
    const totals: RunTotals = {
      steps: 0,
      accepted: 0,
      refused: 0,
      undos: 0,
      redos: 0,
      unchanged: 0,
      indexDeltas: 0,
      axisDeltas: 0,
      refusals: {},
      axisRebuilds: {},
    };
    for (let seed = 1; seed <= SEQUENCES; seed += 1)
      runSequence(seed, LENGTH, measurer, totals, expectEqual);
    expect(totals.steps).toBe(SEQUENCES * LENGTH);
    // Each sequence refuses at least its forced transaction.
    expect(totals.refused).toBeGreaterThanOrEqual(SEQUENCES);
    // The comparison is not vacuous: many actions change the workbook, undo and redo run, and
    // many warm reads derive.
    expect(totals.accepted).toBeGreaterThan(totals.steps / 3);
    expect(totals.undos).toBeGreaterThan(0);
    expect(totals.redos).toBeGreaterThan(0);
    expect(totals.indexDeltas).toBeGreaterThan(totals.steps / 4);
    expect(totals.axisDeltas).toBeGreaterThan(totals.steps / 4);
  }, 20_000);

  test('the generator is seeded: the same seed gives the same actions', () => {
    const list = (seed: number) => {
      const next = random(seed);
      return Array.from({ length: 20 }, () => action(next));
    };
    expect(list(7)).toEqual(list(7));
    expect(list(7)).not.toEqual(list(8));
  });

  test('a cell edit derives in both orders and reads no other row', () => {
    const bytes = workbookBytes();
    const a = new WorkbookDocumentStore(readPackage(bytes));
    const b = new WorkbookDocumentStore(readPackage(bytes));
    reads(a.package, measurer);
    reads(b.package, measurer);
    const ops: WorkbookOp[] = [
      { op: 'setCellValue', sheet: 'S', ref: 'A2', value: { type: 'number', value: 5 } },
    ];
    const doneA = workOf(() => a.transact(ops));
    const warmA = workOf(() => reads(a.package, measurer));
    const cleanA = reads(reopened(a.package), measurer);
    const doneB = workOf(() => b.transact(ops));
    const cleanB = reads(reopened(b.package), measurer);
    const warmB = workOf(() => reads(b.package, measurer));
    expect(doneA.value.ok && doneB.value.ok).toBe(true);
    expect(warmA.value).toEqual(cleanA);
    expect(warmB.value).toEqual(cleanB);
    expect(doneB.work).toBe(doneA.work);
    expect(warmB.work).toBe(warmA.work);
    // The transaction derives the index of sheet S from its changed row (`adoptRowDelta`).
    expect(JSON.parse(doneA.work)).toMatchObject({ sheetIndexBuilds: 0, sheetIndexDeltas: 1 });
    // The warm read reuses both indexes, and derives the row axis of sheet S in each of the 2
    // profiles; sheet T keeps its revision. Only the changed row is read, once per profile.
    expect(JSON.parse(warmA.work)).toMatchObject({
      sheetIndexBuilds: 0,
      sheetIndexDeltas: 0,
      rowAxisBuilds: 0,
      rowAxisFallbacks: 0,
      rowAxisDeltas: 2,
      rowsRead: 2,
    });
  });
});
