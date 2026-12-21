// The check of a calculation trace over synthetic traces: one clean manual case and one genuine
// count fault for each finding (`openspec/changes/server-workbook-calculation/diagnostics.md`,
// "Local cases and expected diagnoses", cases 1 and 2; task 8.3).
import { describe, expect, test } from 'bun:test';
import { checkCalculation } from './check.ts';
import {
  DUPLICATE_READER,
  QUANTITY_MANUAL,
  compareQuantities,
  summarizeTrace,
} from './quantity.ts';
import { collectTrace, createCalculationTrace, type CalculationTrace } from './trace.ts';
import { RUN_FIELDS } from './vocabulary.ts';

const run = (fields: Record<string, number>) =>
  Object.fromEntries(RUN_FIELDS.map((name) => [name, fields[name] ?? 0]));

/** Options of the synthetic manual case; each one is a fault when it differs from the default. */
interface Plan {
  readonly evaluations?: number;
  readonly dirty?: number;
  readonly route?: 'patch' | 'rebuild';
  readonly rebuildReason?: 'value' | 'lost-proof';
  readonly replyReused?: number;
  readonly publishRevision?: number;
  readonly publish?: boolean;
  readonly receiptAction?: number;
  readonly readerEvaluates?: boolean;
  readonly editAfterRead?: boolean;
}

/**
 * The manual case as a host would record it: revision 1 warm, edit to revision 2, one explicit
 * calculation of 2 formulas with 1 reused, then two readers that join the accepted result.
 */
function manual(trace: CalculationTrace, plan: Plan = {}) {
  const r = (input: Parameters<CalculationTrace['record']>[0]) => trace.record(input).seq!;
  const cold = r({
    source: 'harness',
    kind: 'graph',
    code: 'cold',
    revision: 1,
    counts: { visits: 119 },
  });
  const initial = r({
    source: 'harness',
    kind: 'invalidate',
    code: 'cold',
    revision: 1,
    counts: { dirty: 3, invalidated: 3 },
    causes: [cold],
  });
  const warm = r({
    source: 'host',
    kind: 'request',
    code: 'explicit',
    action: 10,
    request: 100,
    causes: [initial],
  });
  const prior = r({
    source: 'harness',
    kind: 'prepared',
    code: 'dirty',
    request: 100,
    revision: 1,
    counts: run({ evaluations: 3 }),
    causes: [warm],
  });
  const warmPublish = r({
    source: 'host',
    kind: 'publish',
    code: 'accepted',
    request: 100,
    revision: 1,
    generation: 1,
    causes: [prior],
  });
  const receipt = r({
    source: 'host',
    kind: 'receipt',
    code: 'accepted',
    action: plan.receiptAction ?? 11,
    revision: 2,
  });
  const graph = r({
    source: 'harness',
    kind: 'graph',
    code: plan.route ?? 'patch',
    revision: 2,
    counts: { visits: 25 },
    causes: [receipt],
  });
  const dirty = plan.dirty ?? 2;
  const invalidate = r({
    source: 'harness',
    kind: 'invalidate',
    code: plan.rebuildReason ?? 'value',
    revision: 2,
    counts: { dirty, invalidated: dirty },
    causes: [graph],
  });
  const ask = r({
    source: 'host',
    kind: 'request',
    code: 'explicit',
    action: 12,
    request: 101,
    causes: [invalidate],
  });
  const evaluations = plan.evaluations ?? 2;
  const counts = run({ current: 3, evaluations, passes: 1, steps: 12, invalidated: 2, reused: 1 });
  const prepared = r({
    source: 'harness',
    kind: 'prepared',
    code: 'dirty',
    request: 101,
    revision: 2,
    counts,
    causes: [ask],
  });
  const reply = r({
    source: 'reply',
    kind: 'reply',
    code: 'dirty',
    request: 101,
    revision: 2,
    generation: 2,
    counts: { ...counts, reused: plan.replyReused ?? 1 },
    causes: [prepared],
  });
  if (plan.publish === false) return { warmPublish };
  const accepted = r({
    source: 'host',
    kind: 'publish',
    code: 'accepted',
    request: 101,
    revision: plan.publishRevision ?? 2,
    generation: 2,
    counts: { results: 2 },
    causes: [reply],
  });
  if (plan.editAfterRead === true)
    r({ source: 'host', kind: 'receipt', code: 'accepted', action: 15, revision: 3 });
  for (const [action, request] of [
    [13, 102],
    [14, 103],
  ] as const) {
    const reader = r({
      source: 'host',
      kind: 'request',
      code: 'reader',
      action,
      request,
      causes: [accepted],
    });
    if (plan.readerEvaluates === true && request === 103) {
      const again = r({
        source: 'harness',
        kind: 'prepared',
        code: 'dirty',
        request,
        revision: 2,
        counts: run({ current: 3, evaluations: 1, reused: 2 }),
        causes: [reader],
      });
      const later = r({
        source: 'host',
        kind: 'publish',
        code: 'accepted',
        request,
        revision: 2,
        generation: 3,
        causes: [again],
      });
      r({
        source: 'host',
        kind: 'read',
        code: 'proven',
        action,
        request,
        generation: 3,
        causes: [later],
      });
      continue;
    }
    const joined = r({
      source: 'host',
      kind: 'join',
      code: 'proven-result',
      request,
      causes: [accepted],
    });
    r({
      source: 'host',
      kind: 'read',
      code: 'proven',
      action,
      request,
      generation: 2,
      causes: [reader, joined],
    });
  }
  return { warmPublish, accepted };
}

function checked(plan: Plan = {}) {
  const trace = createCalculationTrace();
  manual(trace, plan);
  const collected = collectTrace(trace);
  return { collected, check: checkCalculation(collected) };
}
const codes = (plan: Plan) => checked(plan).check.findings.map((f) => f.code);

describe('calculation check', () => {
  test('an omitted or crossed handoff makes the evidence incomplete', () => {
    const { collected } = checked();
    let tested = 0;
    for (const entry of collected.records)
      for (const link of entry.causes) {
        const records = collected.records.map((r) =>
          r !== entry ? r : { ...r, causes: r.causes.filter((c) => c !== link) }
        );
        const check = checkCalculation({ ...collected, records });
        expect(check.findings[0]).toMatchObject({ code: 'evidence-incomplete', seq: entry.seq });
        tested++;
      }
    expect(tested).toBeGreaterThan(12);
    const joins = collected.records.filter((r) => r.kind === 'join');
    const records = collected.records.map((r) =>
      r === joins[1] ? { ...r, request: joins[0]!.request } : r
    );
    expect(checkCalculation({ ...collected, records }).ok).toBe(false);
  });

  test('a loss of proof at the same revision ends the earlier publication', () => {
    const { collected } = checked();
    const last = collected.records.at(-1)!;
    const invalidation = collected.records.find(
      (r) => r.kind === 'invalidate' && r.revision === 2
    )!;
    const records = [
      ...collected.records.slice(0, -1),
      {
        ...invalidation,
        seq: last.seq,
        code: 'eviction',
        causes: [],
        counts: { invalidated: 3, dirty: 3 },
      },
      { ...last, seq: last.seq + 1 },
    ];
    const check = checkCalculation({ ...collected, records, next: records.length });
    expect(check.findings.map((f) => f.code)).toEqual(['stale-read-current']);
  });

  test('a discarded publication counts the observed preparation once', () => {
    const { collected } = checked();
    const done = collected.records.find((r) => r.kind === 'publish' && r.revision === 2)!;
    const prep = collected.records.find((r) => r.kind === 'prepared' && r.revision === 2)!;
    const records = [
      ...collected.records.slice(0, done.seq),
      { ...done, generation: null, code: 'discarded', causes: [prep.seq, ...done.causes] },
    ];
    expect(checkCalculation({ ...collected, records, next: records.length }).ok).toBe(true);
    expect(summarizeTrace(records).discardedEvaluations).toBe(2);
  });

  test('the clean manual case has no finding and meets both quantity oracles', () => {
    const { collected, check } = checked();
    expect(check).toEqual({ findings: [], overflow: 0, ok: true });
    // Count the edit window separately from the warm calculation.
    const start = collected.records.findIndex((r) => r.kind === 'receipt');
    expect(compareQuantities(summarizeTrace(collected.records, start), QUANTITY_MANUAL)).toEqual(
      []
    );
    const readers = collected.records.findIndex((r) => r.kind === 'request' && r.code === 'reader');
    expect(compareQuantities(summarizeTrace(collected.records, readers), DUPLICATE_READER)).toEqual(
      []
    );
  });

  test('a reader that evaluates a proven result names both callers, the input and the build', () => {
    const { collected, check } = checked({ readerEvaluates: true });
    expect(check.findings).toHaveLength(1);
    const excess = collected.records.find((r) => r.kind === 'prepared' && r.request === 4)!;
    expect(check.findings[0]).toEqual({
      code: 'excess-evaluation',
      seq: excess.seq,
      field: null,
      // Request ordinals: 1 warm, 2 explicit, 3 first reader, 4 second reader.
      first: 2,
      excess: 4,
      readers: [3, 4],
      revision: 2,
      generation: 2,
      count: 1,
    });
    const readers = collected.records.findIndex((r) => r.kind === 'request' && r.code === 'reader');
    expect(compareQuantities(summarizeTrace(collected.records, readers), DUPLICATE_READER)).toEqual(
      [
        { count: 'joins', expected: 2, actual: 1 },
        { count: 'readerEvaluations', expected: 0, actual: 1 },
        { count: 'acceptedPublications', expected: 0, actual: 1 },
      ]
    );
  });

  test('a dirty run with more evaluations than dirty formulas works outside its scope', () => {
    const { check } = checked({ evaluations: 3 });
    // The reply carries the same counts, so only the scope shows the extra work.
    expect(check.findings.map((f) => [f.code, f.count])).toEqual([['evaluation-outside-scope', 1]]);
  });

  test('a warm rebuild needs a fallback reason', () => {
    expect(codes({ route: 'rebuild' })).toEqual(['rebuild-unexplained']);
    expect(codes({ route: 'rebuild', rebuildReason: 'lost-proof' })).toEqual([]);
  });

  test('a receipt of a calculation action shows that publication advanced edit history', () => {
    expect(codes({ receiptAction: 12 })).toEqual(['publication-advanced-history']);
  });

  test('a publication of another revision than the last edit is stale or ahead', () => {
    expect(codes({ publishRevision: 1 })).toEqual([
      'stale-publication',
      'stale-read-current',
      'stale-read-current',
    ]);
    expect(codes({ publishRevision: 3 })).toEqual(['publication-ahead']);
  });

  test('a reply that differs from the observed run names its first differing count', () => {
    const { check } = checked({ replyReused: 0 });
    expect(check.findings.map((f) => [f.code, f.field])).toEqual([['reply-mismatch', 'reused']]);
  });

  test('a prepared run with no end is unresolved work', () => {
    expect(codes({ publish: false })).toEqual(['prepared-unresolved']);
  });

  test('a proven read after a newer edit is stale', () => {
    expect(codes({ editAfterRead: true })).toEqual(['stale-read-current', 'stale-read-current']);
  });

  test('a loss of proof at the same revision reopens it, and a rejected run keeps its work', () => {
    const trace = createCalculationTrace();
    const r = (input: Parameters<CalculationTrace['record']>[0]) => trace.record(input).seq!;
    const graph = r({ source: 'harness', kind: 'graph', code: 'cold', revision: 1 });
    let dirty = r({
      source: 'harness',
      kind: 'invalidate',
      code: 'cold',
      revision: 1,
      counts: { dirty: 3, invalidated: 3 },
      causes: [graph],
    });
    const step = (code: 'accepted' | 'rejected-stale', evaluations: number, request: number) => {
      const asked = r({
        source: 'host',
        kind: 'request',
        code: 'explicit',
        action: request,
        request,
        causes: [dirty],
      });
      const prepared = r({
        source: 'harness',
        kind: 'prepared',
        code: 'dirty',
        request,
        revision: 1,
        counts: run({ evaluations }),
        causes: [asked],
      });
      r({
        source: 'host',
        kind: 'publish',
        code,
        request,
        revision: 1,
        generation: code === 'accepted' ? request : null,
        causes: [prepared],
      });
    };
    step('accepted', 3, 1);
    // An eviction drops one proof of the accepted result: one evaluation is necessary work.
    dirty = r({
      source: 'harness',
      kind: 'invalidate',
      code: 'eviction',
      revision: 1,
      counts: { dirty: 1, invalidated: 1 },
    });
    step('rejected-stale', 1, 2);
    step('accepted', 1, 3);
    const collected = collectTrace(trace);
    expect(checkCalculation(collected)).toEqual({ findings: [], overflow: 0, ok: true });
    expect(summarizeTrace(collected.records)).toMatchObject({
      acceptedPublications: 2,
      rejectedPublications: 1,
      discardedEvaluations: 1,
      explicitEvaluations: 5,
      invalidated: 4,
    });
  });

  test('a trace with a dropped record reports incomplete evidence first', () => {
    const trace = createCalculationTrace({ maxRecords: 6 });
    manual(trace);
    const check = checkCalculation(collectTrace(trace));
    expect(check.findings[0]).toMatchObject({ code: 'evidence-incomplete', seq: null });
    expect(check.ok).toBe(false);
  });
});
