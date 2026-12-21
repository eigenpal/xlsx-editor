// Controlled observations inside a calculation worker, for the calculation trace
// (`openspec/changes/server-workbook-calculation/diagnostics.md`, "Account for each boundary",
// dependency index and evaluator rows; task 8.3). Test-side only: a trusted in-process harness
// reads the frame and the prepared candidate of a `ConnectedCalculation`, and turns them into
// bounded counts. Nothing here changes the engine, its proofs or its publication.
//
// - `observeFrame`: the route and work of one synchronized graph revision, and its dirty and
//   invalidated formula counts.
// - `observeCandidate`: the wire counts of one prepared run (`CalculationCounts`). `reused` is the
//   number of publishable entries that the run carried from earlier proofs; `missing` is the
//   number of dirty formulas without a result; `held` is the number of excluded results.
// - `encodeObservedReply`: the calculation reply of an observation, through the wire encoder, so
//   a test can feed the decoded counts to the trace as the worker would send them.
// - `traceFrame` and `tracePrepared`: the records of an observation.
//
// Limits: the adapter does not observe cycles, so `participants` is 0 and a cycle diagnostic is
// never derived; a run with unsupported or missing results names `unsupported-formula` or
// `input-not-calculated`. It reads the candidate before its commit, as `entries()` requires.

import {
  encodeCalculationReply,
  type CalculationCounts,
  type CalculationDiagnostic,
  type CalculationRunKind,
} from '../../../packages/server/src/workbook-wire/calculation-reply';
import type { GraphBudget } from '../../../packages/server/src/workbook-calculation/budget';
import type { Candidate } from '../../../packages/server/src/workbook-calculation/connected';
import type { GraphRevision } from '../../../packages/server/src/workbook-calculation/revision';
import type { CalculationTrace, TraceResult } from './trace.ts';
import type { DirtyReason } from './vocabulary.ts';

export interface FrameObservation {
  readonly route: GraphRevision['route'];
  readonly dirty: number;
  readonly invalidated: number;
  readonly retired: number;
  readonly visits: number;
  readonly formulas: number;
  readonly references: number;
}

/** The counts of one synchronized frame and the budget that built it. */
export function observeFrame(frame: GraphRevision, budget: GraphBudget): FrameObservation {
  const work = budget.work();
  return Object.freeze({
    route: frame.route,
    dirty: frame.dirty.size,
    invalidated: frame.invalidated.size,
    retired: frame.retired.length,
    visits: work.visits,
    formulas: work.formulas,
    references: work.references,
  });
}

export interface RunObservation {
  readonly run: CalculationRunKind;
  readonly counts: CalculationCounts;
  readonly diagnostic: CalculationDiagnostic | null;
}

/** The counts of one prepared candidate, before its commit, and the budget that prepared it. */
export function observeCandidate(
  candidate: Candidate,
  budget: GraphBudget,
  run: CalculationRunKind
): RunObservation {
  let entries = 0;
  let errors = 0;
  let unsupported = 0;
  for (const [, result] of candidate.entries()) {
    entries += 1;
    if (result.kind === 'unsupported') unsupported += 1;
    else if (result.kind === 'error') errors += 1;
  }
  let missing = 0;
  for (const id of candidate.frame.dirty) if (!candidate.results.has(id)) missing += 1;
  const counts: CalculationCounts = Object.freeze({
    current: entries - unsupported,
    errors,
    unsupported,
    missing,
    participants: 0,
    evaluations: candidate.evaluations,
    passes: candidate.passes,
    steps: candidate.steps,
    visits: budget.visits,
    invalidated: candidate.frame.invalidated.size,
    reused: entries - candidate.results.size,
    held: candidate.excluded.size,
  });
  const diagnostic: CalculationDiagnostic | null =
    unsupported > 0 ? 'unsupported-formula' : missing > 0 ? 'input-not-calculated' : null;
  return Object.freeze({ run, counts, diagnostic });
}

/** The identity fields of a reply, as the worker would fill them. */
export interface ReplyIdentity {
  readonly revision: number;
  readonly resultSequence: number;
  readonly generation: string;
  readonly writerToken: number;
  readonly contentDigest: string;
}

/** The canonical reply bytes of an observation, or null when the encoder refuses them. */
export function encodeObservedReply(
  observation: RunObservation,
  identity: ReplyIdentity
): Uint8Array | null {
  return encodeCalculationReply({
    ok: true,
    ...identity,
    run: observation.run,
    counts: observation.counts,
    diagnostic: observation.diagnostic,
  });
}

/** The graph and invalidation records of a frame. */
export function traceFrame(
  trace: CalculationTrace,
  frame: FrameObservation,
  scope: { readonly revision: number; readonly reason: DirtyReason; readonly causes?: number[] }
): { readonly graph: TraceResult; readonly invalidate: TraceResult } {
  const graph = trace.record({
    source: 'harness',
    kind: 'graph',
    code: frame.route,
    revision: scope.revision,
    counts: {
      visits: frame.visits,
      formulas: frame.formulas,
      references: frame.references,
      retired: frame.retired,
    },
    causes: scope.causes,
  });
  const invalidate = trace.record({
    source: 'harness',
    kind: 'invalidate',
    code: scope.reason,
    revision: scope.revision,
    counts: { dirty: frame.dirty, invalidated: frame.invalidated },
    causes: graph.seq === null ? [] : [graph.seq],
  });
  return { graph, invalidate };
}

/** The prepared record of a run observation. */
export function tracePrepared(
  trace: CalculationTrace,
  observation: RunObservation,
  scope: { readonly request: number; readonly revision: number; readonly causes?: number[] }
): TraceResult {
  return trace.record({
    source: 'harness',
    kind: 'prepared',
    code: observation.run,
    request: scope.request,
    revision: scope.revision,
    counts: observation.counts as unknown as Record<string, number>,
    causes: scope.causes,
  });
}
