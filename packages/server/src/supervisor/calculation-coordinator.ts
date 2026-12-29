/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The calculation runs of editable sessions (server task 3.7; design section 2, step 4: "Coalesce
 * rapid edits", and section 4). The supervisor schedules each run as one admission job in the
 * calculation queue, under the work lease of the session and the writer of its launch. It never
 * reads a workbook: it sends the calculation command, and it checks the fixed reply of the worker
 * against the command, the writer and the revision before any caller sees it.
 *
 * - One run per session at a time. A request with the same content digest (`calculationIdentity`,
 *   which pins the revision), the same writer generation and the same writer token joins the run
 *   in flight: no second admission job and no second evaluation. Any other request while a run
 *   is in flight is refused with `session-busy`, so a run never serves a request that it did not
 *   calculate.
 * - Each caller has its own signal and gate. A caller whose signal aborts, or whose gate fails
 *   when the run begins, leaves alone. The job is cancelled only when no caller is left.
 * - A write of the session preempts the run (`hold` and `preempt`): admission cancels the job as
 *   `preempted`, which charges no retry. A viewport read cannot preempt work on its
 *   own session. Other scheduler preemptions permit at most `MAX_PREEMPTED_RUNS` attempts.
 * - The answer is current only for the writer that calculated it: the reply must name the writer
 *   token of the launch, the writer generation of the command and the digest of the content, and
 *   the session must still be at the revision when the job ends. A new publication advances
 *   the sequence. A read of settled results must match the previous publication.
 *
 * ECMA-376 is silent on scheduling and publication: design section 1 makes them project decisions.
 */
import type { ResidencyManager } from '../residency/manager';
import { collectBody } from '../transport/incoming';
import { validateCalculationRequest } from '../workbook-calculation/request/validate';
import {
  type CalculationIdentity,
  calculationIdentity,
  encodeCalculationCommand,
  encodeCalculationContent,
} from '../workbook-wire/calculate';
import {
  CALCULATION_REPLY_BYTES,
  type CalculationFailureCode,
  type CalculationReply,
  type CalculationReplySuccess,
  decodeCalculationReply,
} from '../workbook-wire/calculation-reply';
import type {
  CalculateFailure,
  CalculateIntent,
  CalculateRequest,
  CalculateResult,
} from './calculation-types';
import { isPositiveId } from './codes';
import type { CommandSink, Resident, SubmitResult, SupervisorCommand } from './supervisor-types';
import { gateAllows, releaseLease, type Transitions } from './wiring';
import type { WriterStorage } from './writer-storage';

/** How often a run that an edit lane read preempted runs again. */
export const MAX_PREEMPTED_RUNS = 3;

const GENERATION = /^[0-9a-f]{32}$/;

export interface CalculationPort {
  readonly residency: ResidencyManager;
  readonly transitions: Transitions;
  readonly storage: WriterStorage;
  sealed(): boolean;
  closing(session: number): boolean;
  resident(session: number): Resident | undefined;
  /** Records a published result of `revision`, also for the next workers of the session. */
  sawResult(session: number, revision: number): void;
  submitCalculation(command: SupervisorCommand<'calculate'>, intent: CalculateIntent): SubmitResult;
  cancel(session: number, request: number, reason?: 'client' | 'preempted'): void;
}

type Failure = Extract<CalculateResult, { ok: false }>;
type Answer = Parameters<NonNullable<CommandSink['reply']>>[0];
type End = Parameters<CommandSink['ended']>[0];

const fail = (reason: CalculateFailure, calculation?: CalculationFailureCode): Failure =>
  Object.freeze(
    calculation === undefined ? { reason, ok: false } : { reason, calculation, ok: false }
  );

interface Participant {
  readonly signal: AbortSignal;
  readonly check: () => boolean;
  readonly joined: boolean;
  readonly settle: (result: CalculateResult) => void;
  left: boolean;
}

interface Run {
  readonly session: number;
  readonly resident: Resident;
  readonly identity: CalculationIdentity;
  readonly generation: string;
  readonly token: number;
  readonly participants: Set<Participant>;
  /** The admission request of the job, once it is submitted. */
  request: number | null;
  /** A write asked to stop the run. */
  preempted: boolean;
  readonly done: Promise<void>;
}

/** One copy of the caller fields, each read once. `null`: not a calculation command. */
function snapshot(input: CalculateRequest): CalculateRequest | null {
  try {
    const { tenant, workbook, session, request, generation, calculation, signal, checkExecution } =
      input;
    if (
      ![tenant, workbook, session, request].every(isPositiveId) ||
      typeof generation !== 'string' ||
      !GENERATION.test(generation) ||
      !(signal instanceof AbortSignal) ||
      typeof checkExecution !== 'function'
    )
      return null;
    const read = validateCalculationRequest(calculation);
    if (!read.ok) return null;
    return {
      tenant,
      workbook,
      session,
      request,
      generation,
      signal,
      checkExecution,
      calculation: read.request,
    };
  } catch {
    return null;
  }
}

/** The failure of a job that did not complete, as a write maps it (`writer-prepare.ts`). */
function ended(end: End, preempted: boolean): Failure {
  if (end.cancelReason === 'cpu-budget' || end.cancelReason === 'elapsed-budget')
    return fail(end.cancelReason);
  if (end.cause === 'memory-limit' || end.cause === 'cpu-limit') return fail(end.cause);
  if (end.shutdown) return fail('closed');
  if (end.cause === 'cancelled')
    return fail(preempted || end.cancelReason === 'preempted' ? 'preempted' : 'aborted');
  return fail('calculation-failed');
}

/** The caller failure of a worker refusal. Each code also travels as it is. */
function refusal(code: CalculationFailureCode): Failure {
  switch (code) {
    case 'revision-mismatch':
      return fail('revision-mismatch', code);
    case 'generation-mismatch':
    case 'writer-token-mismatch':
      return fail('lease-lost', code);
    case 'cancelled':
      return fail('aborted', code);
    case 'malformed':
    case 'work-limit':
    case 'unstable-reads':
    case 'invalid-source':
    case 'unavailable':
      return fail('calculation-failed', code);
    default:
      return fail('calculation-refused', code);
  }
}

export class CalculationCoordinator {
  readonly #p: CalculationPort;
  readonly #busy: (session: number) => boolean;
  readonly #runs = new Map<number, Run>();
  readonly #holds = new Map<number, number>();
  /** The last result sequence accepted for each launch. */
  readonly #latest = new WeakMap<Resident, CalculationReplySuccess>();

  /** `busy`: a write or a save of the session holds the writer. */
  constructor(port: CalculationPort, busy: (session: number) => boolean) {
    this.#p = port;
    this.#busy = busy;
  }

  /** Recheck a delayed receipt against the last confirmed publication of this launch. */
  servesResult(session: number, revision: number, sequence: number, writerToken?: number): boolean {
    const resident = this.#p.resident(session);
    if (!resident || resident.state !== 'live' || resident.summary?.revision !== revision)
      return false;
    const latest = this.#latest.get(resident);
    if (resident.publicationUnconfirmed || latest?.revision !== revision) return false;
    return (
      latest.writerToken === resident.launch &&
      writerToken === resident.launch &&
      latest.generation === resident.writerGeneration &&
      sequence === latest.resultSequence
    );
  }

  /** A run of the session is in flight. */
  busy(session: number): boolean {
    return this.#runs.has(session);
  }

  async idle(session?: number): Promise<void> {
    if (session !== undefined) await this.#runs.get(session)?.done;
    else await Promise.all(Array.from(this.#runs.values(), (run) => run.done));
  }

  /**
   * Keeps new runs of the session out until the returned release, and stops the run in flight.
   * The write that holds the session waits for `preempt` before it takes the writer.
   */
  hold(session: number): () => void {
    this.#holds.set(session, (this.#holds.get(session) ?? 0) + 1);
    let released = false;
    return () => {
      if (released) return;
      released = true;
      const left = this.#holds.get(session)! - 1;
      if (left === 0) this.#holds.delete(session);
      else this.#holds.set(session, left);
    };
  }

  /** Stops the run of the session, if any, and waits until it ended. */
  async preempt(session: number): Promise<void> {
    const run = this.#runs.get(session);
    if (run === undefined) return;
    run.preempted = true;
    if (run.request !== null) this.#p.cancel(session, run.request, 'preempted');
    await run.done;
  }

  async calculate(raw: CalculateRequest): Promise<CalculateResult> {
    const input = snapshot(raw);
    if (input === null) return fail('invalid-command');
    const { calculation } = input;
    // No approval for automatic work exists yet, and a save calculation runs inside its save.
    if (calculation.job === 'automatic')
      return fail('calculation-refused', 'automatic-not-approved');
    if (calculation.job !== 'explicit') return fail('invalid-command');
    const before = this.#admissible(input);
    if (typeof before === 'string') return fail(before);
    const content = encodeCalculationContent(calculation);
    const identity = content === null ? null : await calculationIdentity(content);
    if (identity === null) return fail('invalid-command');
    // The digest took a turn: every check runs again on the state of now.
    const resident = this.#admissible(input);
    if (typeof resident === 'string') return fail(resident);
    const run = this.#runs.get(input.session);
    if (run !== undefined) {
      const same =
        run.resident === resident &&
        run.identity.contentDigest === identity.contentDigest &&
        run.generation === input.generation &&
        run.token === resident.launch &&
        !run.preempted &&
        run.participants.size > 0;
      if (!same) return fail('session-busy');
      if (!gateAllows(input.checkExecution)) return fail('aborted');
      if (!run.participants.size || run.preempted) return fail('session-busy');
      return this.#join(run, input, true);
    }
    return this.#lead(input, resident, identity);
  }

  /** The resident of the request, or why the request cannot run now. */
  #admissible(input: CalculateRequest): Resident | CalculateFailure {
    const port = this.#p;
    const { session } = input;
    if (port.sealed()) return 'closed';
    if (input.signal.aborted) return 'aborted';
    if (port.closing(session) || this.#busy(session) || (this.#holds.get(session) ?? 0) > 0)
      return 'session-busy';
    const resident = port.resident(session);
    if (resident?.state !== 'live') return 'not-resident';
    if (
      resident.tenant !== input.tenant ||
      resident.workbook !== input.workbook ||
      resident.writerGeneration !== input.generation
    )
      return 'key-mismatch';
    if (resident.summary?.revision !== input.calculation.revision) return 'revision-mismatch';
    return resident;
  }

  /** Adds a caller to a run. Its own abort ends only its wait. */
  #join(run: Run, input: CalculateRequest, joined: boolean): Promise<CalculateResult> {
    return new Promise<CalculateResult>((resolve) => {
      const participant: Participant = {
        signal: input.signal,
        check: input.checkExecution,
        joined,
        left: false,
        settle: (result) => {
          if (participant.left) return;
          participant.left = true;
          input.signal.removeEventListener('abort', onAbort);
          run.participants.delete(participant);
          resolve(result);
        },
      };
      const onAbort = (): void => {
        participant.settle(fail('aborted'));
        this.#abandoned(run);
      };
      run.participants.add(participant);
      input.signal.addEventListener('abort', onAbort, { once: true });
      if (input.signal.aborted) onAbort();
    });
  }

  /** Cancels the job of a run that no caller waits for any more. */
  #abandoned(run: Run): void {
    if (run.participants.size > 0 || run.request === null) return;
    this.#p.cancel(run.session, run.request);
  }

  #lead(
    input: CalculateRequest,
    resident: Resident,
    identity: CalculationIdentity
  ): Promise<CalculateResult> {
    const { session } = input;
    let finish!: () => void;
    const run: Run = {
      session,
      resident,
      identity,
      generation: input.generation,
      token: resident.launch,
      participants: new Set(),
      request: null,
      preempted: false,
      done: new Promise<void>((resolve) => {
        finish = resolve;
      }),
    };
    this.#runs.set(session, run);
    const answer = this.#join(run, input, false);
    void this.#execute(run, input)
      .catch(() => fail('calculation-failed'))
      .then((result) => {
        if (this.#runs.get(session) === run) this.#runs.delete(session);
        for (const participant of [...run.participants]) {
          // A worker diagnostic also belongs to this caller's admitted session.
          if (!gateAllows(participant.check)) participant.settle(fail('aborted'));
          else
            participant.settle(
              result.ok ? Object.freeze({ ...result, joined: participant.joined }) : result
            );
        }
        finish();
      });
    return answer;
  }

  async #execute(run: Run, input: CalculateRequest): Promise<CalculateResult> {
    const port = this.#p;
    const { session, calculation } = input;
    const { resident } = run;
    const summary = resident.summary;
    const live = () =>
      !port.sealed() &&
      !port.closing(session) &&
      resident.state === 'live' &&
      port.resident(session) === resident &&
      resident.summary === summary;
    const lease = port.residency.beginWork(session);
    if (!lease.ok) return fail('work-limit');
    try {
      const storage = await port.storage.active(session, resident.launch, () => {
        const opened = port.residency.openStorage(session);
        return opened.ok ? opened.value : null;
      });
      if (run.preempted) return fail('preempted');
      if (run.participants.size === 0) return fail('aborted');
      if (!live()) return fail('aborted');
      const state = storage?.journal.state;
      if (
        !storage ||
        !state ||
        state.closed ||
        (!storage.replayOnly && state.writerToken !== resident.launch) ||
        state.revision !== calculation.revision ||
        storage.replayInfo().generation !== input.generation
      )
        return fail('lease-lost');
      const body = encodeCalculationCommand({
        request: calculation,
        writerToken: resident.launch,
        generation: input.generation,
      });
      if (body === null) return fail('invalid-command');
      for (let runs = 1; ; runs++) {
        const outcome = await this.#job(run, input, body, live);
        if (outcome !== 'again' || runs >= MAX_PREEMPTED_RUNS) {
          return outcome === 'again' ? fail('preempted') : outcome;
        }
      }
    } finally {
      releaseLease(lease.value, port.transitions);
    }
  }

  /** One admission job. `again`: an edit lane read preempted it, and a caller still waits. */
  async #job(
    run: Run,
    input: CalculateRequest,
    body: Uint8Array,
    live: () => boolean
  ): Promise<CalculateResult | 'again'> {
    const port = this.#p;
    const { session, calculation } = input;
    if (run.preempted) return fail('preempted');
    if (run.participants.size === 0) return fail('aborted');
    if (!live()) return fail('aborted');
    let done!: (end: End) => void;
    const finished = new Promise<End>((resolve) => {
      done = resolve;
    });
    let answer: Answer | undefined;
    const sink: CommandSink = {
      reply(value) {
        answer = value;
      },
      ended: done,
    };
    const submit = port.submitCalculation(
      {
        kind: 'calculate',
        tenant: input.tenant,
        workbook: input.workbook,
        session,
        request: input.request,
        revision: calculation.revision,
        body,
        sink,
        checkExecution: () => this.#begins(run) && live(),
      },
      { calculate: true, content: `calc:${run.identity.contentDigest}` }
    );
    if (!submit.ok) {
      const admission = submit.admission;
      return Object.freeze({
        ok: false,
        reason: submit.reason,
        ...(admission !== 'none' && { admission }),
      });
    }
    if (submit.outcome !== 'queued') return fail('invalid-command');
    // The writer can publish before cancellation cuts off its reply. Invalidate older
    // pages now, including stored values. A fresh query uses the worker's own generation
    // check even when the acknowledgement never reaches the supervisor.
    run.resident.viewEpoch = Object.freeze({});
    run.resident.publicationUnconfirmed = true;
    run.request = input.request;
    // A write or the last caller can have left while the job was submitted.
    if (run.preempted) port.cancel(session, input.request, 'preempted');
    else this.#abandoned(run);
    const end = await finished;
    run.request = null;
    // A worker without a calculation handler refuses the command as `unsupported`.
    if (end.cause === 'refused' && answer?.status === 'refused') {
      await answer.body.discard();
      return answer.reason === 'unsupported'
        ? fail('calculation-failed', 'unavailable')
        : fail('calculation-failed');
    }
    if (end.cause !== 'completed' || answer === undefined) {
      await answer?.body.discard();
      const again =
        end.cause === 'cancelled' &&
        end.cancelReason === 'preempted' &&
        !end.shutdown &&
        !run.preempted &&
        run.participants.size > 0 &&
        live();
      return again ? 'again' : ended(end, run.preempted);
    }
    if (answer.status !== 'ok' || answer.revision !== calculation.revision) {
      await answer.body.discard();
      return fail('calculation-failed');
    }
    const read = await collectBody(answer.body, CALCULATION_REPLY_BYTES);
    const reply = read.ok ? decodeCalculationReply(read.bytes) : null;
    if (reply === null) return fail('calculation-failed');
    return this.#checked(run, reply, calculation, live);
  }

  /** The gate of the job: callers whose gate fails leave; the job runs for those left. */
  #begins(run: Run): boolean {
    for (const participant of [...run.participants]) {
      if (!gateAllows(participant.check)) participant.settle(fail('aborted'));
    }
    return run.participants.size > 0 && !run.preempted;
  }

  /** The answer of a decoded reply, after every check against the command and the writer. */
  #checked(
    run: Run,
    reply: CalculationReply,
    calculation: CalculateRequest['calculation'],
    live: () => boolean
  ): CalculateResult {
    const { resident } = run;
    if (!reply.ok && reply.code === 'malformed') return refusal('malformed');
    if (reply.writerToken !== run.token || reply.contentDigest !== run.identity.contentDigest)
      return fail('calculation-failed');
    if (!reply.ok) return refusal(reply.code);
    const last = this.#latest.get(resident);
    const kind = calculation.scope.kind;
    if (
      reply.revision !== calculation.revision ||
      reply.generation !== run.generation ||
      (kind === 'rebuild' && reply.run !== 'rebuild') ||
      (kind === 'full' && reply.run !== 'full') ||
      (reply.run === 'rebuild' && kind !== 'rebuild') ||
      (last &&
        last.writerToken === reply.writerToken &&
        (reply.resultSequence < last.resultSequence ||
          (reply.resultSequence === last.resultSequence &&
            (kind !== 'workbook' || !reusesPublication(last, reply)))))
    )
      return fail('calculation-failed');
    // Only the launch that calculated, still at the revision, makes the answer current.
    if (!sameWriter(this.#p, run)) return fail('lease-lost');
    if (!live()) return fail('aborted');
    this.#latest.set(resident, reply);
    resident.publicationUnconfirmed = false;
    // The results stay in this worker. The record outlives it, so a save knows of the loss.
    this.#p.sawResult(run.session, reply.revision);
    return Object.freeze({ ok: true, reply, writerToken: reply.writerToken, joined: false });
  }
}

// A repeated request can return the same generation when no work remains.
// Reuse cannot evaluate a cell, change a result, or cross a revision.
function reusesPublication(last: CalculationReplySuccess, next: CalculationReplySuccess) {
  const prior = last.counts,
    counts = next.counts;
  return (
    next.run === 'dirty' &&
    last.revision === next.revision &&
    last.generation === next.generation &&
    next.diagnostic === last.diagnostic &&
    counts.evaluations === 0 &&
    counts.invalidated === 0 &&
    counts.passes === 0 &&
    counts.steps === 0 &&
    counts.reused === counts.current &&
    prior.current === counts.current &&
    prior.unsupported === counts.unsupported &&
    prior.errors === counts.errors &&
    prior.participants === counts.participants &&
    prior.missing === counts.missing &&
    prior.held === counts.held
  );
}

/** The session still runs on the launch and the writer generation of the run. */
function sameWriter(p: CalculationPort, run: Run): boolean {
  const resident = p.resident(run.session);
  return (
    resident === run.resident &&
    resident.state === 'live' &&
    resident.launch === run.token &&
    resident.writerGeneration === run.generation
  );
}
