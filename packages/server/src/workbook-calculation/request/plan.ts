/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The plan of one validated calculation request against the settings of its session at the pinned
 * revision (server task 3.4; design section 4). Pure: the worker reads the settings and gives
 * them; this module decides what the run must evaluate, or refuses. It runs nothing.
 *
 * The checks, in order, each a fixed refusal:
 * 1. `mode-unknown`: the session mode is not one value of `ST_CalcMode` (ECMA-376 Part 1,
 *    18.18.4). An unsupported setting is refused, never guessed.
 * 2. `mode-changed`: the request carries another mode than the session. Its caller saw an older
 *    view and must read again.
 * 3. `manual-mode`, then `automatic-not-approved`: automatic work never runs in `manual` mode
 *    ("calculations in the workbook be triggered manually by the user"), and runs in `auto` and
 *    `autoNoTable` only with the automatic approval of server task 6.4.
 * 4. `scope-not-allowed`: a save calculation covers the whole workbook.
 * 5. `unknown-sheet`: a target sheet position that the workbook does not have.
 *
 * The plan:
 * - `evaluate`: `dirty` evaluates the formulas of the targets that an input change made stale;
 *   `all` evaluates every formula of the targets. A cell or area request asks for its cells by
 *   name, so it evaluates them all. Dirty prerequisites on any sheet are always evaluated first:
 *   a reader never uses a stale input.
 * - `edges`: `reuse` keeps the dependency edges that are still valid; `discard` builds them again
 *   (`rebuild` only).
 * - `forceFullCalc` of `x:calcPr` (`CT_CalcPr`, 18.2.2) asks for "a full recalculation when one was
 *   not indicated by other calculation properties". When it is true, a `workbook`, `sheet`, `cell`
 *   or `area` request becomes a full calculation of the workbook, which reuses valid edges. When
 *   the session cannot read one value (null), the plan is the same: a full calculation is a
 *   superset of every narrower one, so it is never wrong, only more work.
 * - `dataTables`: `exclude` for automatic work in `autoNoTable` ("tables be excluded during
 *   automatic calculation"): each data table formula (`x:f` with `t="dataTable"`, `ST_CellFormulaType`,
 *   18.18.6) and every reader of one stays stale until an explicit request. Every other plan
 *   includes them.
 */
import { DEFAULT_APPROVALS } from './types';
import type {
  CalculationApprovals,
  CalculationJob,
  CalculationRefusal,
  CalculationRequest,
  CalculationRevision,
  CalculationScope,
  SessionCalcSettings,
} from './types';
import { calculationRefusal } from './validate';

export interface CalculationPlan {
  readonly revision: CalculationRevision;
  readonly job: CalculationJob;
  /** The targets: the whole workbook for `workbook`, `full` and `rebuild`. */
  readonly scope: CalculationScope;
  readonly evaluate: 'dirty' | 'all';
  readonly edges: 'reuse' | 'discard';
  readonly dataTables: 'include' | 'exclude';
  /** `forceFullCalc` (true or unreadable) widened the request to a full calculation. */
  readonly forced: boolean;
}

const WORKBOOK: CalculationScope = Object.freeze({ kind: 'workbook' });

function sheetOf(scope: CalculationScope): number | null {
  return scope.kind === 'sheet' || scope.kind === 'cell' || scope.kind === 'area'
    ? scope.sheet
    : null;
}

/** The plan of `request`, or a refusal. `approvals` defaults to none. */
export function resolveCalculationPlan(
  request: CalculationRequest,
  settings: SessionCalcSettings,
  approvals: CalculationApprovals = DEFAULT_APPROVALS
): { readonly ok: true; readonly plan: CalculationPlan } | CalculationRefusal {
  const mode = settings.calcMode;
  if (mode === null) return calculationRefusal('mode-unknown', 'mode');
  if (request.mode !== mode) return calculationRefusal('mode-changed', 'mode');
  if (request.job === 'automatic') {
    if (mode === 'manual') return calculationRefusal('manual-mode', 'job');
    if (approvals.automatic !== true) return calculationRefusal('automatic-not-approved', 'job');
  }
  const scope = request.scope;
  const whole = scope.kind === 'workbook' || scope.kind === 'full' || scope.kind === 'rebuild';
  if (request.job === 'save' && !whole) return calculationRefusal('scope-not-allowed', 'scope');
  const sheet = sheetOf(scope);
  if (
    sheet !== null &&
    !(Number.isSafeInteger(settings.sheets) && sheet >= 0 && sheet < settings.sheets)
  )
    return calculationRefusal('unknown-sheet', 'sheet');
  const dataTables = request.job === 'automatic' && mode === 'autoNoTable' ? 'exclude' : 'include';
  const base = { revision: request.revision, job: request.job, dataTables } as const;
  if (scope.kind === 'rebuild')
    return plan({ ...base, scope: WORKBOOK, evaluate: 'all', edges: 'discard', forced: false });
  if (scope.kind === 'full')
    return plan({ ...base, scope: WORKBOOK, evaluate: 'all', edges: 'reuse', forced: false });
  if (settings.forceFullCalc !== false)
    return plan({ ...base, scope: WORKBOOK, evaluate: 'all', edges: 'reuse', forced: true });
  const evaluate =
    scope.kind === 'workbook' || (scope.kind === 'sheet' && !scope.allFormulas) ? 'dirty' : 'all';
  return plan({ ...base, scope, evaluate, edges: 'reuse', forced: false });
}

function plan(p: CalculationPlan): { readonly ok: true; readonly plan: CalculationPlan } {
  return { ok: true, plan: Object.freeze(p) };
}
