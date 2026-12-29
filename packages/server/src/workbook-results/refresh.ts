/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// A complete publication can reuse its order after a single input edit.
// Recheck every dirty id before reusing a result (x:f and x:v, CT_CellFormula
// and ST_Xstring, ECMA-376 Part 1, 18.3.1.40 and 18.3.1.96).
import type { Candidate } from '../workbook-calculation/connected';
import type { GraphBudget } from '../workbook-calculation/budget';
import { canReplaceProof } from '../workbook-source/proven-source';
import { cacheable } from './save-plan';
import type { ResultGeneration, RunTicket } from './types';

interface Refresh {
  readonly previous: ResultGeneration;
  readonly count: number;
  readonly errors: number;
  readonly reused: number;
}

const requests = new WeakMap<RunTicket, Refresh>();
const eligible = new WeakSet<ResultGeneration>();
export function allowRefresh(generation: ResultGeneration) {
  if (generation.complete && generation.counts.current >= 512) eligible.add(generation);
}

export function refreshFor(ticket: RunTicket) {
  return requests.get(ticket);
}

export function prepareRefresh(
  ticket: RunTicket,
  previous: ResultGeneration,
  errors: number,
  candidate: Candidate,
  budget: GraphBudget
): Refresh | undefined {
  const { frame, results, excluded } = candidate;
  if (
    !eligible.has(previous) ||
    previous.identity.writerToken !== ticket.identity.writerToken ||
    previous.identity.generation !== ticket.identity.generation ||
    frame.snapshot !== ticket.snapshot ||
    frame.route !== 'patch' ||
    excluded.size ||
    frame.dirty.size > results.size ||
    !canReplaceProof(previous.proof, ticket.snapshot, results.size, budget.step)
  )
    return;
  for (const id of frame.dirty) {
    budget.step();
    if (!results.has(id)) return;
  }
  for (const [id, result] of results) {
    budget.step();
    if (result.kind === 'unsupported' || !cacheable(result)) return;
    const { sheet, row, col } = frame.index.formula(id).ref;
    const old = previous.proof.get(sheet, row, col);
    if (!old) return;
    if (old.kind === 'error') errors--;
    if (result.kind === 'error') errors++;
  }
  const refresh = Object.freeze({
    previous,
    count: results.size,
    errors,
    reused: previous.counts.current - results.size,
  });
  requests.set(ticket, refresh);
  return refresh;
}
