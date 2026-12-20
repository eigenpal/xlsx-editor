// The quantity oracle of the calculation trace (`openspec/changes/workbook-pro-modules/
// acceptance.md`, "First case evidence", case `quantity.manual`, and section 2, task 8.3;
// `openspec/changes/server-workbook-calculation/diagnostics.md`, "Local cases and expected
// diagnoses", cases 1 and 2; work check `quantity.manual`). Test-side only.
//
// `summarizeTrace` counts the records of one window of a collected trace. `QUANTITY_MANUAL` holds
// the expected counts of the manual quantity case after a warm graph, written from the acceptance
// plan before any run: one accepted edit receipt, zero evaluations before the explicit request,
// two evaluations for it (D2 and D4), one reused proof (D3), two invalidated formulas, zero warm
// rebuilds, one accepted result generation, and two reader requests that join that result with
// zero evaluations. `compareQuantities` names each count that differs. The counts name no cell:
// which two formulas were evaluated is checked by a private oracle in the test, never here.

import type { TraceRecord } from './trace.ts';
import { READ_REQUESTS, type RequestCode } from './vocabulary.ts';

/** The counts of one window of a trace. */
export interface QuantitySummary {
  readonly receipts: number;
  readonly duplicateReceipts: number;
  readonly refusedReceipts: number;
  /** Graph rebuilds after the first graph record of the trace. */
  readonly warmRebuilds: number;
  readonly invalidated: number;
  readonly requests: number;
  readonly explicitRequests: number;
  readonly readerRequests: number;
  readonly joins: number;
  /** Evaluations of runs that no explicit request caused. */
  readonly unrequestedEvaluations: number;
  readonly explicitEvaluations: number;
  /** Evaluations of runs caused by reader or viewport requests. */
  readonly readerEvaluations: number;
  readonly reused: number;
  readonly steps: number;
  readonly visits: number;
  readonly acceptedPublications: number;
  readonly rejectedPublications: number;
  /** Evaluations of runs that ended rejected, discarded or cancelled. */
  readonly discardedEvaluations: number;
  readonly provenReads: number;
  readonly replies: number;
}

/** The expected counts of one case; an absent count is not checked. */
export type QuantityExpectation = Partial<Readonly<Record<keyof QuantitySummary, number>>>;

/** The manual quantity case after a warm graph, from the acceptance plan. */
export const QUANTITY_MANUAL: QuantityExpectation = Object.freeze({
  receipts: 1,
  duplicateReceipts: 0,
  refusedReceipts: 0,
  warmRebuilds: 0,
  invalidated: 2,
  explicitRequests: 1,
  unrequestedEvaluations: 0,
  explicitEvaluations: 2,
  reused: 1,
  acceptedPublications: 1,
  rejectedPublications: 0,
  discardedEvaluations: 0,
});

/** The duplicate-reader control after the manual quantity case: two readers, no evaluation. */
export const DUPLICATE_READER: QuantityExpectation = Object.freeze({
  receipts: 0,
  readerRequests: 2,
  joins: 2,
  readerEvaluations: 0,
  unrequestedEvaluations: 0,
  explicitEvaluations: 0,
  acceptedPublications: 0,
  provenReads: 2,
});

/**
 * The counts of the records at or after sequence number `from`. A run counts by the request that
 * caused it; a run with no request cause in the trace counts as unrequested. `warmRebuilds` reads
 * the whole trace, so that a window after warming still sees the first graph record.
 */
export function summarizeTrace(records: readonly TraceRecord[], from = 0): QuantitySummary {
  const requestCode = new Map<number, RequestCode>();
  const runs = new Map<number, { code: RequestCode | null; evaluations: number }>();
  const replyRun = new Map<number, number>(); // reply seq -> prepared seq
  const runOf = (seq: number) => runs.get(seq) ?? runs.get(replyRun.get(seq) ?? -1);
  const discarded = new Set<number>();
  const counts = {
    receipts: 0,
    duplicateReceipts: 0,
    refusedReceipts: 0,
    warmRebuilds: 0,
    invalidated: 0,
    requests: 0,
    explicitRequests: 0,
    readerRequests: 0,
    joins: 0,
    unrequestedEvaluations: 0,
    explicitEvaluations: 0,
    readerEvaluations: 0,
    reused: 0,
    steps: 0,
    visits: 0,
    acceptedPublications: 0,
    rejectedPublications: 0,
    discardedEvaluations: 0,
    provenReads: 0,
    replies: 0,
  };
  let graphs = 0;
  for (const r of records) {
    if (r.kind === 'graph') {
      graphs += 1;
      if (r.code === 'rebuild' && graphs > 1 && r.seq >= from) counts.warmRebuilds += 1;
    }
    if (r.kind === 'request') requestCode.set(r.seq, r.code as RequestCode);
    if (r.kind === 'prepared') {
      const cause = r.causes.map((c) => requestCode.get(c)).find((c) => c !== undefined);
      runs.set(r.seq, { code: cause ?? null, evaluations: r.counts.evaluations ?? 0 });
    }
    if (r.kind === 'reply' || r.kind === 'reply-failure') {
      const prepared = r.causes.find((c) => runs.has(c));
      if (prepared !== undefined) replyRun.set(r.seq, prepared);
    }
    if (r.seq < from) continue;
    switch (r.kind) {
      case 'receipt':
        if (r.code === 'accepted') counts.receipts += 1;
        else if (r.code === 'duplicate') counts.duplicateReceipts += 1;
        else counts.refusedReceipts += 1;
        break;
      case 'graph':
        counts.visits += r.counts.visits ?? 0;
        break;
      case 'invalidate':
        counts.invalidated += r.counts.invalidated ?? 0;
        break;
      case 'request':
        counts.requests += 1;
        if (r.code === 'explicit') counts.explicitRequests += 1;
        if (READ_REQUESTS.includes(r.code as RequestCode)) counts.readerRequests += 1;
        break;
      case 'join':
        counts.joins += 1;
        break;
      case 'prepared': {
        const run = runs.get(r.seq)!;
        if (run.code === 'explicit' || run.code === 'retry')
          counts.explicitEvaluations += run.evaluations;
        else if (run.code !== null) counts.readerEvaluations += run.evaluations;
        else counts.unrequestedEvaluations += run.evaluations;
        counts.reused += r.counts.reused ?? 0;
        counts.steps += r.counts.steps ?? 0;
        counts.visits += r.counts.visits ?? 0;
        break;
      }
      case 'reply':
        counts.replies += 1;
        break;
      case 'publish': {
        if (r.code === 'accepted') counts.acceptedPublications += 1;
        else {
          if (r.code.startsWith('rejected')) counts.rejectedPublications += 1;
          for (const c of r.causes) {
            const prepared = replyRun.get(c) ?? c;
            if (discarded.has(prepared)) continue;
            discarded.add(prepared);
            counts.discardedEvaluations += runOf(c)?.evaluations ?? 0;
          }
        }
        break;
      }
      case 'read':
        if (r.code === 'proven') counts.provenReads += 1;
        break;
    }
  }
  return Object.freeze(counts);
}

/** One count that differs from its expectation. */
export interface QuantityMismatch {
  readonly count: keyof QuantitySummary;
  readonly expected: number;
  readonly actual: number;
}

/** The counts of `summary` that differ from `expected`, in the order of `expected`. */
export function compareQuantities(
  summary: QuantitySummary,
  expected: QuantityExpectation
): readonly QuantityMismatch[] {
  const out: QuantityMismatch[] = [];
  for (const [name, value] of Object.entries(expected) as [keyof QuantitySummary, number][])
    if (summary[name] !== value) out.push({ count: name, expected: value, actual: summary[name] });
  return Object.freeze(out);
}
