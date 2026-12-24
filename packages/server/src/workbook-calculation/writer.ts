/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The writer owns the graph and its publication queue. The ledger, the
// graph and the view of a saved x:c must agree on one committed revision.
// Imported x:v values never serve as evaluation inputs (CT_Cell, 18.3.1.4;
// ST_Xstring, 18.3.1.96). A shared child uses the translated master
// formula as its result identity. Saving preserves its own x:f element
// (CT_CellFormula, 18.3.1.40).
import { CapReached } from '../formula-engine/engine-limits';
import { writerProfiles, type WriterRegion } from './writer-functions';
import type { WorkbookWriter, WriterView } from '../workbook-writer/writer';
import type { WriterChange } from '../workbook-writer/types';
import type { ResultLedger } from '../workbook-results/ledger';
import { prepareRefresh, refreshFor } from '../workbook-results/refresh';
import type { ResultGeneration, SuppliedResult } from '../workbook-results/types';
import {
  calculationFailureOfStop,
  type CalculationCounts,
  type CalculationFailureCode,
  type CalculationDiagnostic,
  type CalculationRunKind,
} from '../workbook-wire/calculation-reply';
import { GraphBudget, GraphStopped, GRAPH_LIMITS } from './budget';
import { ConnectedCalculation, type Candidate } from './connected';
import { prepareCalculation, settingsForCalculation } from './request/dispatch';
import { resolveCalculationPlan } from './request/plan';
import type { CalculationRequest } from './request/types';
import { runProperties } from './run-properties';

type Refused = { readonly ok: false; readonly code: CalculationFailureCode };
export interface PublishedCalculation {
  readonly ok: true;
  readonly result: ResultGeneration;
  readonly run: CalculationRunKind;
  readonly counts: CalculationCounts;
  readonly diagnostic: CalculationDiagnostic | null;
}
export type WriterCalculationResult = PublishedCalculation | Refused;
const refuse = (code: CalculationFailureCode): Refused => ({ ok: false, code });
const CHUNK = 512;

function* supply(
  candidate: Candidate,
  budget: GraphBudget,
  ledger: ResultLedger,
  ticket: Parameters<ResultLedger['stage']>[0]
) {
  const { frame, results } = candidate;
  const refresh = refreshFor(ticket);
  const batch: SuppliedResult[] = [];
  let errors = 0,
    participants = 0,
    reused = 0,
    steps = 0;
  let unsupported: CalculationDiagnostic | null = null;
  function flush() {
    if (!batch.length) return;
    const staged = ledger.stage(ticket, batch);
    if (!staged.ok)
      throw new GraphStopped(staged.code === 'too-many-results' ? 'formulas' : 'invalid-source');
    batch.length = 0;
  }
  for (const [id, result] of refresh ? results : candidate.entries()) {
    if (steps++ === CHUNK) {
      flush();
      yield;
      budget.check();
      steps = 1;
    }
    budget.step();
    const ref = frame.index.formula(id).ref;
    const cell = frame.inputs.source.cell(ref.sheet, ref.row, ref.col);
    if (cell.kind !== 'formula' || (cell.type !== 'normal' && cell.type !== 'shared')) {
      unsupported ??= 'unsupported-formula';
      continue;
    }
    if (result.kind === 'unsupported') {
      if (result.reason === 'circular-reference') participants++;
      // The user can act on a work limit, so another unresolved formula never hides it.
      if (result.reason === 'work-limit') unsupported = 'work-limit';
      unsupported ??=
        result.reason === 'input-not-calculated' ? 'input-not-calculated' : 'unsupported-formula';
    } else {
      if (result.kind === 'error') errors++;
      if (!results.has(id)) reused++;
    }
    batch.push({ ...ref, formula: cell.text, result });
  }
  flush();
  return {
    errors: refresh?.errors ?? errors,
    participants,
    reused: refresh?.reused ?? reused,
    unsupported,
  };
}

// This is a bounded list of already released changes, never pending edits
// or a second history. If the reader falls behind, the next request builds
// from the committed snapshot. Never bridge a missing revision by guessing.
const MAX_CHANGES = 256;
const MAX_INPUTS = 4096;

export class WriterCalculation {
  readonly #profiles: ReturnType<typeof writerProfiles>;
  #engine?: ConnectedCalculation;
  #date1904?: boolean;
  #changes: WriterChange[] = [];
  #cost = 0;
  #reset = false;
  #busy = false;
  #disposed = false;
  readonly #stop: () => void;
  #last?: PublishedCalculation;

  constructor(
    private readonly writer: WorkbookWriter,
    private readonly ledger: ResultLedger,
    region?: WriterRegion
  ) {
    // Capture the convention once. Later changes to host settings must not change
    // the meaning of already published values in this writer.
    this.#profiles = writerProfiles(region);
    this.#stop = writer.subscribe((change) => {
      const view = writer.view();
      if (view) this.ledger.observe(view);
      if (this.#reset) return;
      const { parts, cells, rows, effects, wholeWorkbook } = change.counts;
      this.#cost += parts + cells + rows + effects;
      if (wholeWorkbook || this.#changes.length >= MAX_CHANGES || this.#cost > MAX_INPUTS) {
        this.#changes = [];
        this.#reset = true;
      } else this.#changes.push(change);
    });
  }

  dispose() {
    if (this.#disposed) return;
    this.#disposed = true;
    this.#stop();
    this.#changes = [];
    this.#last = undefined;
  }

  #live(view: WriterView) {
    return !this.#disposed && this.writer.state === 'ready' && this.writer.view() === view;
  }

  *run(
    request: CalculationRequest,
    budget: GraphBudget,
    utcMillis: number,
    randomSeed?: number
  ): Generator<void, WriterCalculationResult> {
    try {
      budget.check();
      return yield* this.#run(request, budget, utcMillis, randomSeed);
    } catch (error) {
      if (error instanceof GraphStopped) return refuse(calculationFailureOfStop(error.reason));
      if (error instanceof CapReached) return refuse('work-limit');
      throw error;
    }
  }

  *#run(
    request: CalculationRequest,
    budget: GraphBudget,
    utcMillis: number,
    randomSeed?: number
  ): Generator<void, WriterCalculationResult> {
    if (this.#busy || this.#disposed || this.writer.state !== 'ready') return refuse('unavailable');
    const view = this.writer.view();
    if (!view?.snapshot) return refuse('invalid-source');
    if (Number(view.revision) !== request.revision) return refuse('revision-mismatch');
    const policy = resolveCalculationPlan(request, settingsForCalculation(view.snapshot));
    if (!policy.ok) return refuse(policy.code);
    const props = runProperties(view.snapshot, utcMillis);
    if (!props.ok) return props;
    if (!this.ledger.observe(view).ok) return refuse('revision-mismatch');
    // A new x:workbookPr date1904 changes the interpretation of every date
    // (CT_WorkbookPr, 18.2.28). Never reuse values from the other calendar.
    if (!this.#engine || props.date1904 !== this.#date1904) {
      if (this.#engine) {
        this.#reset = true;
        this.#changes = [];
        this.#cost = 0;
        this.#last = undefined;
      }
      this.#date1904 = props.date1904;
      this.#engine = new ConnectedCalculation(this.#profiles[props.date1904 ? '1904' : '1900']);
    }
    const frame = this.#engine.current;
    const last = this.#last;
    if (
      request.scope.kind === 'workbook' &&
      policy.plan.evaluate === 'dirty' &&
      !this.#engine.unfinished &&
      last &&
      last.result === this.ledger.published() &&
      last.result.snapshot === view.snapshot &&
      Number(last.result.identity.revision) === view.revision &&
      !this.#reset &&
      this.#changes.length === 0 &&
      frame &&
      !frame.dirty.size &&
      frame.index.members('volatile', budget).next().done
    ) {
      budget.check();
      return {
        ...last,
        run: 'dirty',
        counts: {
          ...last.counts,
          invalidated: 0,
          passes: 0,
          evaluations: 0,
          steps: 0,
          visits: budget.visits,
          reused: last.counts.current,
        },
      };
    }
    const queued = this.ledger.request(true);
    if (!queued.ok) return refuse('unavailable');
    const pin = this.ledger.begin();
    if (!pin.ok) return refuse('unavailable');
    this.#busy = true;
    const { ticket } = pin;
    let candidate: Candidate | undefined;
    let result: ResultGeneration | undefined;
    let unverified = false;
    try {
      budget.check();
      const requestPlan = prepareCalculation(
        this.#engine,
        view,
        this.#reset ? [] : this.#changes.slice(),
        request,
        budget,
        undefined,
        props.now,
        randomSeed
      );
      const attempt = yield* requestPlan;
      if (!attempt.ok)
        return refuse(attempt.code === 'revision-changed' ? 'revision-mismatch' : attempt.code);
      candidate = attempt.candidate;
      if (!this.#live(view)) return refuse('revision-mismatch');
      if (
        request.scope.kind === 'workbook' &&
        attempt.plan.evaluate === 'dirty' &&
        last &&
        last.result === this.ledger.published() &&
        last.result.snapshot === frame?.snapshot &&
        !this.#reset &&
        this.#changes.length === 1
      )
        prepareRefresh(ticket, last.result, last.counts.errors, candidate, budget);
      this.#changes = [];
      this.#cost = 0;
      this.#reset = false;
      const { errors, participants, reused, unsupported } = yield* supply(
        candidate,
        budget,
        this.ledger,
        ticket
      );
      const scan = this.ledger.prepare(ticket, GRAPH_LIMITS.formulas);
      let steps = 0;
      let next = scan.next();
      while (!next.done) {
        budget.step();
        if (++steps === CHUNK) {
          yield;
          budget.check();
          if (!this.#live(view)) return refuse('revision-mismatch');
          steps = 0;
        }
        next = scan.next();
      }
      const ready = next.value;
      if (!ready.ok)
        return refuse(ready.code === 'too-many-results' ? 'work-limit' : 'unavailable');
      // One last cancellation and command boundary before installing the
      // proof. An edit released during this pause supersedes the whole run.
      yield;
      budget.check();
      if (!this.#live(view)) return refuse('revision-mismatch');
      let publicationFailure: CalculationFailureCode = 'unavailable';
      const committed = yield* this.#engine.commit(candidate, budget, () => {
        if (!this.#live(view)) return false;
        const published = ready.commit();
        if (!published.ok) {
          if (published.code === 'too-many-results') publicationFailure = 'work-limit';
          return false;
        }
        result = published.generation;
        return true;
      });
      if (!committed || !result)
        return refuse(this.#live(view) ? publicationFailure : 'revision-mismatch');
      const { current, missing, unsupported: unavailable } = result.counts;
      const diagnostic = participants
        ? props.iterate
          ? 'iteration-unverified'
          : 'circular-reference'
        : unavailable || missing
          ? (unsupported ?? 'excluded-by-mode')
          : !result.complete
            ? 'incomplete-snapshot'
            : null;
      const run =
        attempt.plan.edges === 'discard'
          ? 'rebuild'
          : attempt.plan.scope.kind === 'workbook' && attempt.plan.evaluate === 'all'
            ? 'full'
            : 'dirty';
      const counts = {
        current,
        errors,
        unsupported: unavailable,
        missing,
        participants,
        evaluations: candidate.evaluations,
        passes: candidate.passes,
        steps: candidate.steps,
        visits: budget.visits,
        invalidated: frame === candidate.frame ? 0 : candidate.frame.invalidated.size,
        reused,
        held: candidate.excluded.size + candidate.expired.size,
      };
      return (this.#last = { ok: true, result, diagnostic, run, counts });
    } catch (error) {
      if (!this.#live(view)) return refuse('revision-mismatch');
      unverified = error instanceof GraphStopped && error.reason === 'precision-unverified';
      throw error;
    } finally {
      if (!result) {
        if (candidate) this.#engine.cancel(candidate);
        // Nobody cancelled a run that found no verified displayed value (x:calcPr/@fullPrecision,
        // CT_CalcPr, 18.2.2). Its cells keep the states from before the run.
        const end = unverified ? 'withdrawn' : 'cancelled';
        this.ledger.end(ticket, this.#live(view) ? end : 'superseded');
      }
      this.#busy = false;
    }
  }
}
