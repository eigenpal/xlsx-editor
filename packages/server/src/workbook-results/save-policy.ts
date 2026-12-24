/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The save policy of a connected session (server task 2.4; design section 5, "Save and recovery";
// spec requirement "Safe save and reopen"). A pure decision over the facts of the ledger: it
// starts no run, writes nothing and reads no clock.
//
// - An unchanged round trip needs no calculation and writes no cache.
// - Results live in one worker. When the host confirmed a result of the revision and the worker
//   that held it is gone (idle eviction, loss), the result is `lost`: the save asks for a new
//   calculation, also on an unedited revision and with `calcOnSave="0"`. A save never drops a
//   confirmed result silently. An attended caller can still ask for a stale save.
// - A proven current revision saves its typed caches, also when a completed run left unsupported
//   formulas: those save with a visible incomplete status. It is never calculated again, except
//   by an explicit `calculate-and-save` while some formula can still have no result (missing
//   work, or a scan that stopped at its limit and so cannot prove that none is missing).
// - The save after such a retry (`after-calculation`) saves the current generation only when the
//   retry published it. While the retry is queued or running, it asks to calculate.
// - When the last run of the revision ended without publication (timeout, cancellation, worker
//   loss, a rejected run) while work is still open, the retry failed: design section 5, "A
//   timeout, cancellation or worker loss aborts the required save". Every save is then refused,
//   a plain save and an unattended one included, with the edits kept. Only an explicit stale save
//   of an attended caller saves the earlier partial generation, with incomplete flags. A
//   completed run whose open results are all unsupported is not a failed retry: it saves.
// - A closed ledger is refused first: it offers no calculation and no stale save.
// - `calcOnSave` (`CT_CalcPr`, ECMA-376 Part 1, 18.2.2) defaults to true, in manual mode too.
//   With pending work it asks for a run before the save. A plain save is automatic work, and
//   automatic work stays blocked until server task 6.4 passes (`AUTOMATIC_CALCULATION`): the
//   decision is `calculation-required`, the published file stays unchanged, and the caller can
//   calculate and save, or ask for a stale save.
// - With `calcOnSave="0"` the save starts no run and keeps the prior caches, with incomplete flags.
// - A stale save keeps the prior caches and records incomplete calculation. Only an attended
//   caller can ask for one: never an unattended caller.
// - After a run that ended without a current generation (timeout, cancellation, worker loss, a
//   rejected publication), the save is refused, with the edits kept, and offers a stale save.
import type { CalcSettings } from './calc-settings';
import type { LedgerActivity, ResultGeneration, RunEnd } from './types';
import type { LogicalRevision } from '../workbook-command/types';

/**
 * Automatic calculation, a plain save that calculates included. One value until server task 6.4
 * qualifies automatic work: the type admits no other value, so no setting can enable it.
 */
export const AUTOMATIC_CALCULATION = 'blocked' as const;
export type AutomaticCalculation = typeof AUTOMATIC_CALCULATION;

/** The facts of a ledger at one committed revision (`ResultLedger.saveFacts`). */
export interface SaveFacts {
  /** False after disposal or a lost lease: the ledger can neither calculate nor pin a save. */
  readonly open: boolean;
  readonly revision: LogicalRevision;
  /** No accepted edit after the published file: an unchanged round trip. */
  readonly unchanged: boolean;
  /** The published generation of the committed revision, or null. */
  readonly current: ResultGeneration | null;
  /** Edits after the published file, in a workbook with formulas, with no current generation. */
  readonly pending: boolean;
  /**
   * The host confirmed a result of this revision, the workbook has formulas, and this ledger has
   * no current generation: the worker that held the result is gone.
   */
  readonly lost: boolean;
  readonly activity: LedgerActivity;
  /** How the last run of the committed revision ended without publication, or null. */
  readonly lastEnd: RunEnd | 'rejected' | null;
  /** The settings of the committed snapshot, or null when it has none. */
  readonly settings: CalcSettings | null;
}

export type SaveRequestKind =
  /** A save with no choice of the caller. */
  | 'plain'
  /** Calculate the committed revision first, then save. */
  | 'calculate-and-save'
  /** The save after the run of a `calculate-and-save`. */
  | 'after-calculation'
  /** Save without the pending results: prior caches and incomplete flags. */
  | 'stale-save';

export interface SaveRequest {
  readonly kind: SaveRequestKind;
  /** No user can confirm a stale save. */
  readonly unattended: boolean;
  /** The supervisor saw a published result of this revision. Default: false. */
  readonly calculated?: boolean;
}

/** A choice that the caller can make after a refusal. */
export type SaveOffer = 'calculate-and-save' | 'stale-save';

export type SaveDecision =
  /** Save with no cache transaction: an unchanged round trip, or an edit with no formula. */
  | {
      readonly action: 'save';
      readonly caches: 'none';
      readonly reason: 'unchanged' | 'no-formulas';
    }
  /** Write the typed caches of a current generation on the save copy. */
  | {
      readonly action: 'save';
      readonly caches: 'current';
      readonly generation: ResultGeneration;
      /** Some formula is not current: the file records incomplete calculation. */
      readonly incomplete: boolean;
    }
  /** Keep the prior caches and record incomplete calculation on the save copy. */
  | {
      readonly action: 'save';
      readonly caches: 'kept';
      readonly reason: 'calc-on-save-off' | 'explicit-stale';
    }
  /** Start the explicit run (or wait for the one in flight), then decide `after-calculation`. */
  | { readonly action: 'calculate'; readonly activity: LedgerActivity }
  /** A plain save needs a run, which only the caller can start. Nothing is written. */
  | {
      readonly action: 'calculation-required';
      readonly automatic: AutomaticCalculation;
      readonly activity: LedgerActivity;
      readonly offers: readonly SaveOffer[];
    }
  /** Nothing is written. */
  | {
      readonly action: 'refused';
      readonly reason:
        /** An unattended caller asked for a stale save. */
        | 'unattended-stale'
        /** The run of a `calculate-and-save` gave no current generation. */
        | 'calculation-failed'
        /** The committed package has no snapshot, so no run can start. */
        | 'calculation-unavailable'
        /** The ledger is closed: it offers nothing. */
        | 'closed';
      readonly lastEnd: RunEnd | 'rejected' | null;
      readonly offers: readonly SaveOffer[];
    };

const NONE: readonly SaveOffer[] = Object.freeze([]);
const STALE_ONLY: readonly SaveOffer[] = Object.freeze(['stale-save']);
const CALCULATE_ONLY: readonly SaveOffer[] = Object.freeze(['calculate-and-save']);
const BOTH: readonly SaveOffer[] = Object.freeze(['calculate-and-save', 'stale-save']);

/** The save decision of `request` over `facts`. */
export function decideSave(facts: SaveFacts, request: SaveRequest): SaveDecision {
  const { kind, unattended } = request;
  const refuse = (
    reason: 'unattended-stale' | 'calculation-failed' | 'calculation-unavailable' | 'closed',
    offers: readonly SaveOffer[]
  ): SaveDecision => ({ action: 'refused', reason, lastEnd: facts.lastEnd, offers });
  // A closed ledger can neither calculate nor pin a save: report it before any other decision.
  if (!facts.open) return refuse('closed', NONE);
  if (facts.current) {
    // A current generation with missing results (not reached, blocked or unavailable), or with a
    // scan that stopped at its limit, leaves work that an explicit run can still do. Unsupported
    // results are final: never asked again.
    const open = () => facts.current!.counts.missing > 0 || facts.current!.scanLimited;
    if (kind === 'calculate-and-save' && open())
      return { action: 'calculate', activity: facts.activity };
    if (kind === 'after-calculation' && open() && facts.activity !== 'idle')
      return { action: 'calculate', activity: facts.activity };
    // A later run of the revision ended without publication while work is still open: the
    // retry failed, and the partial generation is not the result of the revision. Only an
    // attended caller can save it, by an explicit stale save, with incomplete flags.
    if (facts.lastEnd !== null && open()) {
      if (kind !== 'stale-save')
        return refuse('calculation-failed', unattended ? CALCULATE_ONLY : BOTH);
      if (unattended) return refuse('unattended-stale', NONE);
      return { action: 'save', caches: 'current', generation: facts.current, incomplete: true };
    }
    // Otherwise a proven current revision is never calculated again, whatever the request. A
    // completed run with unsupported results only (no missing work) saves here.
    return {
      action: 'save',
      caches: 'current',
      generation: facts.current,
      incomplete: !facts.current.complete,
    };
  }
  if (facts.unchanged && !facts.lost)
    return { action: 'save', caches: 'none', reason: 'unchanged' };
  if (!facts.pending && !facts.lost)
    return { action: 'save', caches: 'none', reason: 'no-formulas' };
  if (kind === 'stale-save')
    return unattended
      ? refuse('unattended-stale', NONE)
      : { action: 'save', caches: 'kept', reason: 'explicit-stale' };
  if (!facts.settings) return refuse('calculation-unavailable', unattended ? NONE : STALE_ONLY);
  if (kind === 'after-calculation')
    return refuse('calculation-failed', unattended ? CALCULATE_ONLY : BOTH);
  if (kind === 'calculate-and-save') return { action: 'calculate', activity: facts.activity };
  if (!facts.settings.calcOnSave && !facts.lost)
    return { action: 'save', caches: 'kept', reason: 'calc-on-save-off' };
  return {
    action: 'calculation-required',
    automatic: AUTOMATIC_CALCULATION,
    activity: facts.activity,
    offers: unattended ? CALCULATE_ONLY : BOTH,
  };
}
