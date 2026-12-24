/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Translate a typed intent into formula ids only after the writer and
// calculation mode have been checked. No request path runs on file open.
import { MAX_COLS, MAX_ROWS, attr, xmlPartOf } from '@xlsx-editor.dev/core/store';
import { calcSettings } from '../../workbook-results/calc-settings';
import {
  markupCandidates,
  snapshotState,
  xsdBoolean,
  type WorkbookSnapshot,
} from '../../workbook-source/snapshot';
import { GraphStopped, type GraphBudget } from '../budget';
import type { GraphView, Released } from '../committed-ops';
import type { ConnectedCalculation, Candidate } from '../connected';
import type { RunScope } from '../execute';
import type { GraphRevision } from '../revision';
import { resolveCalculationPlan, type CalculationPlan } from './plan';
import {
  DEFAULT_APPROVALS,
  type CalculationApprovals,
  type CalculationRefusal,
  type CalculationRequest,
  type SessionCalcSettings,
} from './types';
import { calculationRefusal } from './validate';
import { excludeDataTables } from './tables';

// An explicit true requests the whole workbook. Without the attribute
// there is no such request. A contradictory or unreadable request
// conservatively forces full calculation (x:calcPr, CT_CalcPr, 18.2.2).
export function settingsForCalculation(snapshot: WorkbookSnapshot): SessionCalcSettings {
  const state = snapshotState(snapshot);
  const settings = calcSettings(snapshot);
  if (!state || !settings) throw new GraphStopped('invalid-source');
  const properties = markupCandidates(xmlPartOf(state.pkg, state.book.mainPart)?.root, 'calcPr');
  const flags = new Set<boolean | null>();
  for (const element of properties) {
    const raw = attr(element, 'forceFullCalc');
    flags.add(raw === undefined ? false : (xsdBoolean(raw) ?? null));
  }
  return {
    calcMode: settings.calcMode,
    forceFullCalc: flags.size === 0 ? false : flags.size === 1 ? [...flags][0]! : null,
    sheets: snapshot.sheets.length,
  };
}

// An area selects only indexed formulas. The graph supplies prerequisites
// from other sheets and keeps omitted readers dirty.
function targets(frame: GraphRevision, plan: CalculationPlan, budget: GraphBudget): RunScope {
  const { scope } = plan;
  if (!('sheet' in scope)) return { full: plan.evaluate === 'all' };
  const sheet = frame.snapshot.sheets[scope.sheet];
  if (!sheet?.worksheet) throw new GraphStopped('invalid-source');
  if (scope.kind === 'sheet' && plan.evaluate === 'dirty') return { dirtySheet: sheet.id };
  const selected = new Set<number>();
  const take = (id: number) => {
    if (!selected.has(id) && selected.size >= budget.limits.formulas)
      throw new GraphStopped('formulas');
    selected.add(id);
  };
  if (scope.kind === 'sheet') {
    frame.index.inArea(
      sheet.id,
      { top: 0, left: 0, bottom: MAX_ROWS - 1, right: MAX_COLS - 1 },
      budget,
      take
    );
  } else if (scope.kind === 'cell') {
    budget.step();
    const id = frame.index.at({ sheet: sheet.id, row: scope.row, col: scope.col });
    if (id !== undefined) take(id);
  } else {
    for (const a of scope.areas) {
      budget.step();
      frame.index.inArea(
        sheet.id,
        { top: a.r0, left: a.c0, bottom: a.r1, right: a.c1 },
        budget,
        take
      );
    }
  }
  return { targets: selected, forceTargets: plan.evaluate === 'all' };
}
export type Attempt =
  | CalculationRefusal
  | { readonly ok: false; readonly code: 'revision-changed'; readonly field: 'revision' }
  | { readonly ok: true; readonly plan: CalculationPlan; readonly candidate: Candidate };

export function* prepareCalculation(
  engine: ConnectedCalculation,
  view: GraphView,
  changes: Iterable<Released>,
  request: CalculationRequest,
  budget: GraphBudget,
  approvals: CalculationApprovals = DEFAULT_APPROVALS,
  now?: number,
  randomSeed?: number
): Generator<void, Attempt> {
  budget.check();
  if (request.revision !== view.revision)
    return { ok: false, code: 'revision-changed', field: 'revision' };
  const snapshot = view.snapshot;
  if (!snapshot || snapshot.revision !== view.storeRevision)
    throw new GraphStopped('invalid-source');
  const result = resolveCalculationPlan(request, settingsForCalculation(snapshot), approvals);
  if (!result.ok) return result;
  const { plan } = result;
  if ('sheet' in request.scope && !snapshot.sheets[request.scope.sheet]?.worksheet)
    return calculationRefusal('unknown-sheet', 'sheet');
  const frame = yield* engine.synchronize(view, changes, budget, plan.edges === 'discard');
  const selection = targets(frame, plan, budget);
  const deferred =
    plan.dataTables === 'exclude' ? yield* excludeDataTables(frame, budget) : undefined;
  // Only a request of a person or a save tries a refused formula again, so no loop can start.
  const retry = request.job !== 'automatic';
  const candidate = yield* engine.prepare(
    frame,
    { ...selection, retry, deferred, mode: request.mode, now, randomSeed, balancePasses: true },
    budget
  );
  return { ok: true, plan, candidate };
}
