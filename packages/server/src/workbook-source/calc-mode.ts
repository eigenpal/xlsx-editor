/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The calculation mode of a pinned snapshot: `x:calcPr/@calcMode` (`CT_CalcPr`, ECMA-376 Part 1,
// 18.2.2; `ST_CalcMode`, 18.18.4, default `auto`). It is here, beside the snapshot, because the
// open of a read-only worker reports it, and that path imports no result or calculation module.
// It is a fact of the file. It starts no calculation and approves none.
import { attr, xmlPartOf } from '@xlsx-editor.dev/core/store';
import { markupCandidates, snapshotState, type WorkbookSnapshot } from './snapshot';

export type CalcMode = 'manual' | 'auto' | 'autoNoTable';

const MODES: ReadonlySet<string> = new Set(['manual', 'auto', 'autoNoTable']);

/**
 * The one mode of these `x:calcPr` elements: `auto` when there is none, or null when they disagree
 * or one value is not an `ST_CalcMode`.
 */
export function oneCalcMode(calcs: ReturnType<typeof markupCandidates>): CalcMode | null {
  // `ST_CalcMode` is an `xsd:string` enumeration: whitespace is kept, so no trim.
  const modes = new Set(calcs.map((c) => attr(c, 'calcMode') ?? 'auto'));
  if (modes.size === 0) return 'auto';
  const [mode] = modes;
  return modes.size === 1 && MODES.has(mode!) ? (mode as CalcMode) : null;
}

/**
 * The mode that an open summary reports, or null when the file does not state one. An `x:calcPr`
 * in a markup-compatibility branch gives null even when no other one disagrees, because a reader
 * that takes another branch sees another mode (Part 3, 7.5 and 9.3). `run-properties.ts` of the
 * calculation refuses such a workbook for the same reason.
 *
 * The package of a snapshot never changes, so the first call keeps its answer, null included, in
 * the state of the snapshot. A read of published results asks again for each page.
 */
export function statedCalcMode(snapshot: WorkbookSnapshot): CalcMode | null {
  const state = snapshotState(snapshot);
  if (!state) return null;
  if (state.statedMode !== undefined) return state.statedMode;
  const root = xmlPartOf(state.pkg, state.book.mainPart)?.root;
  const calcs = markupCandidates(root, 'calcPr');
  const direct = new Set(root?.children);
  state.statedMode = calcs.every((c) => direct.has(c)) ? oneCalcMode(calcs) : null;
  return state.statedMode;
}
