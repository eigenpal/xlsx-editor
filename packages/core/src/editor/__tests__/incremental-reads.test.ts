// Clean and incremental reads in both orders (change `workbook-action-performance`, task 2.4).
// Seeded action sequences run on two stores that open the same bytes; store A reads its warm
// revision before the saved bytes read again, store B after them. All four answers, the work of
// the two warm reads, and the history must agree after each action
// (`incremental-reads-helpers.ts`). Each sequence has a refused transaction and a structural op.
// Task 4.2 runs all 200 sequences, each from its own stores and against its own clean rebuilds.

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

/** 200 sequences, run in chunks of 25 so that each test stays short. */
const SEQUENCES = 200;
const CHUNK = 25;
const LENGTH = 8;

const expectEqual = (actual: unknown, expected: unknown): void => {
  expect(actual).toEqual(expected);
};

const totalsOf = (): RunTotals => ({
  steps: 0,
  accepted: 0,
  refused: 0,
  undos: 0,
  redos: 0,
  undone: 0,
  redone: 0,
  unchanged: 0,
  structural: 0,
  indexDeltas: 0,
  axisDeltas: 0,
  refusals: {},
  axisRebuilds: {},
});

/** The first seed of each chunk. */
const FIRSTS = Array.from({ length: SEQUENCES / CHUNK }, (_, i) => 1 + i * CHUNK);

describe('clean and incremental reads in both orders', () => {
  test('the chunks run each of the 200 seeds once', () => {
    const seeds = FIRSTS.flatMap((first) => Array.from({ length: CHUNK }, (_, i) => first + i));
    expect(seeds).toEqual(Array.from({ length: SEQUENCES }, (_, i) => i + 1));
  });

  for (const first of FIRSTS)
    test(`agree after each action of seeded sequences ${first} to ${first + CHUNK - 1}`, () => {
      const totals = totalsOf();
      for (let seed = first; seed < first + CHUNK; seed += 1)
        runSequence(seed, LENGTH, measurer, totals, expectEqual);
      // Each action is counted once: a transaction that changes the workbook, changes nothing,
      // or is refused, or an undo or a redo, which moves a step or finds an empty stack.
      expect(totals.steps).toBe(CHUNK * LENGTH);
      expect(
        totals.accepted + totals.unchanged + totals.refused + totals.undos + totals.redos
      ).toBe(totals.steps);
      expect(totals.undone).toBeLessThanOrEqual(totals.undos);
      expect(totals.redone).toBeLessThanOrEqual(totals.redos);
      // Each sequence refuses at least its forced transaction.
      expect(totals.refused).toBeGreaterThanOrEqual(CHUNK);
      expect(Object.values(totals.refusals).reduce((x, y) => x + y, 0)).toBe(totals.refused);
      // The comparison is not vacuous: many actions change the workbook, structural edits are
      // accepted, undo moves steps, redo runs, and many warm reads derive. A redo moves a step
      // only after an undo with no edit between, so a chunk can have none.
      expect(totals.accepted).toBeGreaterThan(totals.steps / 3);
      expect(totals.structural).toBeGreaterThan(CHUNK / 4);
      expect(totals.undone).toBeGreaterThan(0);
      expect(totals.redos).toBeGreaterThan(0);
      expect(totals.indexDeltas).toBeGreaterThan(totals.steps / 4);
      expect(totals.axisDeltas).toBeGreaterThan(totals.steps / 4);
    }, 120_000);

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
