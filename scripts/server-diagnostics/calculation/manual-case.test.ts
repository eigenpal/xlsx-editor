// The manual quantity case on the real fixture `items-manual.xlsx`, through the calculation trace
// (`openspec/changes/workbook-pro-modules/acceptance.md`, case `quantity.manual` and section 2,
// task 8.3; work check `quantity.manual`; server diagnostics, "Local cases and expected
// diagnoses", cases 1 and 2).
//
// Two sources of evidence stay apart. The report is the trace: ordinals and counts, checked by
// `checkCalculation` and the quantity oracle. The private oracle of this file decides which
// formulas had to change from the fixture catalog alone (`ITEMS_CELLS`, written before the
// fixture was built), with its own reading of the A1 references, and compares them with the
// addresses that the harness saw evaluated. No address reaches the trace.
import { createHash } from 'node:crypto';
import { describe, expect, test } from 'bun:test';
import { ITEMS_CELLS, ITEMS_EDIT } from '../../fixtures/items-catalog.ts';
import { readRegularFile } from '../../server-isolation/bounded-read';
import { checkCalculation } from './check.ts';
import {
  MANUAL_FIXTURE,
  runManualCase,
  type ManualFault,
  type ManualIdentities,
} from './manual-case.ts';
import {
  DUPLICATE_READER,
  QUANTITY_MANUAL,
  compareQuantities,
  summarizeTrace,
} from './quantity.ts';
import { collectTrace, createCalculationTrace } from './trace.ts';

/** The fixture digest, as the read cases of the server calculation study record it. */
const FIXTURE_DIGEST = '34e9cf8b6d2172489b3b0d1a10e08b087bead8cabcfeb2bd4e875b34e946b8d3';

/** Large raw identities, so no ordinal or count of this run can contain their text. */
const IDS: ManualIdentities = {
  actions: [
    8_402_117_330_001, 8_402_117_330_002, 8_402_117_330_003, 8_402_117_330_004, 8_402_117_330_005,
  ],
  requests: [8_402_117_331_001, 8_402_117_331_002, 8_402_117_331_003, 8_402_117_331_004],
};

// ---- The private oracle ------------------------------------------------------------------------

const col = (letters: string) => [...letters].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);

/** The cells that a formula text reads: each A1 cell and each cell of an A1 area. */
function reads(formula: string): Set<string> {
  const out = new Set<string>();
  for (const m of formula.matchAll(/([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?/g)) {
    const [c1, r1] = [col(m[1]!), Number(m[2])];
    const [c2, r2] = m[3] ? [col(m[3]), Number(m[4])] : [c1, r1];
    for (let c = c1; c <= c2; c += 1)
      for (let r = r1; r <= r2; r += 1) out.add(String.fromCharCode(64 + c) + r);
  }
  return out;
}

/** The formulas that depend on `changed`, directly or through other formulas, sorted. */
function dependents(changed: string): string[] {
  const formulas = ITEMS_CELLS.filter((cell) => cell.formula !== undefined);
  const dirty = new Set<string>();
  let grew = true;
  while (grew) {
    grew = false;
    for (const cell of formulas) {
      if (dirty.has(cell.ref)) continue;
      const inputs = reads(cell.formula!);
      if (inputs.has(changed) || [...inputs].some((ref) => dirty.has(ref))) {
        dirty.add(cell.ref);
        grew = true;
      }
    }
  }
  return [...dirty].sort();
}

// ---- The case ----------------------------------------------------------------------------------

function run(fault: ManualFault = 'none') {
  const trace = createCalculationTrace();
  const result = runManualCase(trace, IDS, fault);
  const collected = collectTrace(trace);
  return { ...result, collected, check: checkCalculation(collected) };
}

describe('manual quantity case on items-manual.xlsx', () => {
  test('the fixture is the recorded one, and the private oracle expects D2 and D4 only', () => {
    const file = readRegularFile(MANUAL_FIXTURE, 64 * 1024);
    if (!file.ok) throw new Error('fixture');
    expect(createHash('sha256').update(file.bytes).digest('hex')).toBe(FIXTURE_DIGEST);
    expect(ITEMS_EDIT.ref).toBe('B2');
    expect(dependents(ITEMS_EDIT.ref)).toEqual(['D2', 'D4']);
  });

  test('one receipt, two distinct evaluations, one reuse, no rebuild, and readers that join', () => {
    const { collected, check, oracle, warmEnd, readersFrom } = run();
    expect(collected.complete).toBe(true);
    expect(check).toEqual({ findings: [], overflow: 0, ok: true });
    expect(compareQuantities(summarizeTrace(collected.records, warmEnd), QUANTITY_MANUAL)).toEqual(
      []
    );
    expect(
      compareQuantities(summarizeTrace(collected.records, readersFrom), DUPLICATE_READER)
    ).toEqual([]);
    // The private oracle: the explicit run evaluated exactly the two distinct dependents.
    const [warm, explicit] = oracle.evaluated;
    expect(warm).toEqual(['D2', 'D3', 'D4']);
    expect(explicit).toEqual(dependents(ITEMS_EDIT.ref));
    expect(new Set(explicit).size).toBe(2);
    expect(oracle.evaluated).toHaveLength(2);
    // D4 is stale after the edit; both readers read 20, 21 and 41.
    expect(oracle.staleBeforeCalculation).toBe(true);
    expect(oracle.reads).toEqual([
      [20, 21, 41],
      [20, 21, 41],
    ]);
    // A publication never advances the edit revision.
    for (const [before, after] of oracle.commitRevisions) expect(after).toBe(before);
    // The decoded reply of each run carries the counts that the harness observed.
    const replies = collected.records.filter((r) => r.kind === 'reply');
    const prepared = collected.records.filter((r) => r.kind === 'prepared');
    expect(replies.map((r) => r.counts)).toEqual(prepared.map((r) => r.counts));
    expect(
      prepared.map((r) => [r.counts.evaluations, r.counts.reused, r.counts.invalidated])
    ).toEqual([
      [3, 0, 3],
      [2, 1, 2],
    ]);
  });

  test('matching totals cannot replace the right invalidation or a distinct delivery', () => {
    const { collected } = run();
    const [cold, edit] = collected.records.filter((r) => r.kind === 'invalidate');
    const [first, second] = collected.records.filter((r) => r.kind === 'read');
    const stale = collected.records.map((r) =>
      r.kind === 'request' && r.causes.includes(edit!.seq) ? { ...r, causes: [cold!.seq] } : r
    );
    const duplicate = collected.records.map((r) => (r === second ? { ...first!, seq: r.seq } : r));
    for (const records of [stale, duplicate, collected.records.slice(0, -1)]) {
      const result = checkCalculation({ ...collected, records, next: records.length });
      expect(result.findings[0]?.code).toBe('evidence-incomplete');
    }
  });

  test('a duplicate reader evaluates again with the same results, and the check names it', () => {
    const { collected, check, oracle, readersFrom } = run('duplicate-reader');
    // The fault changes work, not values: the readers still read 41.
    expect(oracle.reads).toEqual([
      [20, 21, 41],
      [20, 21, 41],
    ]);
    expect(oracle.evaluated.at(-1)).toEqual(['D4']);
    expect(check.findings).toHaveLength(1);
    const excess = collected.records.find((r) => r.kind === 'prepared' && r.request === 4)!;
    // Request ordinals: 1 warm, 2 explicit, 3 first reader, 4 second reader. Revision ordinal 2
    // is the edit; generation ordinal 2 is its accepted result.
    expect(check.findings[0]).toEqual({
      code: 'excess-evaluation',
      seq: excess.seq,
      field: null,
      first: 2,
      excess: 4,
      readers: [3, 4],
      revision: 2,
      generation: 2,
      count: 1,
    });
    expect(
      compareQuantities(summarizeTrace(collected.records, readersFrom), DUPLICATE_READER)
    ).toEqual([
      { count: 'joins', expected: 2, actual: 1 },
      { count: 'readerEvaluations', expected: 0, actual: 1 },
      { count: 'acceptedPublications', expected: 0, actual: 1 },
    ]);
  });

  test('evaluating D3 again and applying a retried edit twice show as count differences', () => {
    const repeated = run('repeat-unchanged');
    expect(repeated.oracle.evaluated[1]).toEqual(['D2', 'D3', 'D4']);
    expect(
      compareQuantities(
        summarizeTrace(repeated.collected.records, repeated.warmEnd),
        QUANTITY_MANUAL
      )
    ).toEqual([
      { count: 'explicitEvaluations', expected: 2, actual: 3 },
      { count: 'reused', expected: 1, actual: 0 },
    ]);
    const twice = run('edit-twice');
    expect(
      compareQuantities(summarizeTrace(twice.collected.records, twice.warmEnd), QUANTITY_MANUAL)
    ).toEqual([{ count: 'receipts', expected: 1, actual: 2 }]);
  });

  test('the trace holds no address, sheet name, formula, raw identity or generation key', () => {
    for (const fault of ['none', 'duplicate-reader'] as const) {
      const text = JSON.stringify(run(fault).collected);
      for (const secret of [
        'Items',
        'B2',
        'D2',
        'D3',
        'D4',
        'SUM',
        ...IDS.actions.map(String),
        ...IDS.requests.map(String),
        '0'.repeat(31) + '2',
        'cdcd',
      ])
        expect(text).not.toContain(secret);
    }
  });
});
