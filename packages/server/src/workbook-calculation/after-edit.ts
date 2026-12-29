/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
import { statedCalcMode } from '../workbook-source/calc-mode';
import type { WriterChange } from '../workbook-writer/types';
import type { WorkbookWriter, WriterView } from '../workbook-writer/writer';
import type { GraphBudget } from './budget';
import type { CalculationRequest } from './request/types';
import { validateCalculationRequest } from './request/validate';
import type { WriterCalculationResult } from './writer';

type Work = Generator<void, WriterCalculationResult>;
type Start = (request: CalculationRequest, budget: GraphBudget, now: number) => Work;

/** The host posts one turn on its worker queue, outside the commit and
 * after any outstanding write settles. A turn never runs inline. It can
 * be withdrawn on close. A full queue refuses a turn with null. A budget
 * and one time belong to one attempt. */
export interface CalculationTurns {
  post(advance: () => void): (() => void) | null;
  begin(revision: number): { budget: GraphBudget; utcMillis: number };
  /** A full queue can end a request as unavailable before begin allocates a budget. */
  end(revision: number, result: WriterCalculationResult): void;
}

/**
 * One running attempt and one pending revision. The writer owns the union
 * of the changes since publication, including changes that interrupted a
 * run. A fresh attempt takes that union, not just the last cell edited.
 * No timer, input copy, snapshot queue or automatic retry.
 */
export class AfterEdit {
  #pending?: CalculationRequest;
  #running?: { revision: number; work: Work };
  #posted?: { cancel: () => void };
  #advancing = false;
  #closed = false;

  constructor(
    private readonly turns: CalculationTurns,
    private readonly writer: WorkbookWriter,
    private readonly busy: () => boolean,
    private readonly current: () => boolean,
    private readonly start: Start
  ) {}

  committed(change: WriterChange, view: WriterView | null) {
    if (this.#closed) return;
    this.#pending = undefined;
    // A listener can commit again before this delivery. Only the last
    // delivery can request work. Recovery never restarts a failed run.
    if (!change.replayed && view?.snapshot && change.toRevision === view.revision) {
      // x:calcPr/@calcMode (CT_CalcPr, ECMA-376 Part 1, 18.2.2 and
      // ST_CalcMode, 18.18.4). The planner handles data table exclusion.
      const mode = statedCalcMode(view.snapshot);
      if (mode === 'auto' || mode === 'autoNoTable') {
        const checked = validateCalculationRequest({
          job: 'automatic',
          revision: view.revision,
          mode,
          scope: { kind: 'workbook' },
        });
        if (checked.ok) this.#pending = checked.request;
      }
    }
    this.resume();
  }

  resume() {
    if (this.#closed || this.#advancing || this.#posted) return;
    if (!this.#running && (!this.#pending || this.busy())) return;
    const advance = () => {
      if (this.#posted !== ticket) return;
      this.#posted = undefined;
      this.#advancing = true;
      try {
        this.#advance();
      } finally {
        this.#advancing = false;
        this.resume();
      }
    };
    const cancel = this.turns.post(advance);
    if (!cancel) {
      const refused = this.#pending;
      this.#pending = undefined;
      this.#stop('unavailable');
      // There is no running attempt for a request that lost its first
      // turn. Report that revision too, unless it no longer needs work.
      if (
        refused &&
        !this.#closed &&
        this.writer.state === 'ready' &&
        Number(this.writer.revision) === refused.revision &&
        !this.current()
      ) {
        this.turns.end(refused.revision, { ok: false, code: 'unavailable' });
      }
      return;
    }
    const ticket = { cancel };
    this.#posted = ticket;
  }

  #advance() {
    if (this.writer.state !== 'ready') {
      this.#pending = undefined;
      this.#stop('cancelled');
      return;
    }
    if (!this.#running) {
      const request = this.#pending;
      if (!request || this.busy()) return;
      this.#pending = undefined;
      if (Number(this.writer.revision) !== request.revision || this.current()) return;
      const { budget, utcMillis } = this.turns.begin(request.revision);
      this.#running = { revision: request.revision, work: this.start(request, budget, utcMillis) };
    }
    const { revision, work } = this.#running;
    if (this.#closed || Number(this.writer.revision) !== revision) {
      this.#stop('revision-mismatch');
      return;
    }
    let next: IteratorResult<void, WriterCalculationResult>;
    try {
      next = work.next();
    } catch (error) {
      // A broken worker must not post its failed attempt a second time.
      this.#running = undefined;
      this.#pending = undefined;
      this.turns.end(revision, { ok: false, code: 'unavailable' });
      throw error;
    }
    if (next.done) {
      this.#running = undefined;
      this.turns.end(revision, next.value);
    }
  }

  #stop(code: 'cancelled' | 'revision-mismatch' | 'unavailable') {
    const run = this.#running;
    if (!run) return;
    this.#running = undefined;
    const result = { ok: false, code } as const;
    run.work.return(result);
    this.turns.end(run.revision, result);
  }

  dispose() {
    this.#closed = true;
    this.#pending = undefined;
    const posted = this.#posted;
    this.#posted = undefined;
    posted?.cancel();
    this.#stop('cancelled');
  }
}
