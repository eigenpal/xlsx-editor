/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The calculation settings that the save policy reads (server task 2.4; design section 5). They
// are attributes of `x:calcPr` (`CT_CalcPr`, ECMA-376 Part 1, 18.2.2) of the workbook part of a
// pinned snapshot:
//
// - `calcOnSave` (`xsd:boolean`, default true): whether the values are calculated when the
//   workbook is saved. Design section 5: it "defaults to true, including in manual mode".
// - `calcMode` (`ST_CalcMode`, 18.18.4, default `auto`): `manual`, `auto` or `autoNoTable`. It
//   never starts a run here: automatic work stays blocked until server task 6.4.
//
// Every `x:calcPr` that a reader can see counts, in markup-compatibility branches too (Part 3,
// 9.3), as `snapshot.ts` reads `fullCalcOnLoad`. When they disagree, or a value is not of its
// type, `calcOnSave` reads as true, the default, so a plain save never writes stale results on
// its own; `calcMode` reads as null.
import { attr, xmlPartOf } from '@xlsx-editor.dev/core/store';
import {
  markupCandidates,
  snapshotState,
  xsdBoolean,
  type WorkbookSnapshot,
} from '../workbook-source/snapshot';

export type CalcMode = 'manual' | 'auto' | 'autoNoTable';

export interface CalcSettings {
  /** True unless every visible `x:calcPr` says `calcOnSave="0"` or `"false"`. */
  readonly calcOnSave: boolean;
  /** The mode, or null when the values disagree or one is not an `ST_CalcMode`. */
  readonly calcMode: CalcMode | null;
  /** A value was not of its type, or the values disagreed. */
  readonly conflicting: boolean;
}

const MODES: ReadonlySet<string> = new Set(['manual', 'auto', 'autoNoTable']);

/** The settings of a snapshot that `workbook-source` made, or undefined for any other object. */
export function calcSettings(snapshot: WorkbookSnapshot): CalcSettings | undefined {
  const state = snapshotState(snapshot);
  if (!state) return undefined;
  const calcs = markupCandidates(xmlPartOf(state.pkg, state.book.mainPart)?.root, 'calcPr');
  const saves = new Set<boolean | 'bad'>();
  const modes = new Set<string>();
  for (const c of calcs) {
    const save = attr(c, 'calcOnSave');
    saves.add(save === undefined ? true : (xsdBoolean(save) ?? 'bad'));
    // `ST_CalcMode` is an `xsd:string` enumeration: whitespace is kept, so no trim.
    modes.add(attr(c, 'calcMode') ?? 'auto');
  }
  if (calcs.length === 0) {
    saves.add(true);
    modes.add('auto');
  }
  const mode = modes.size === 1 ? [...modes][0]! : undefined;
  const calcMode = mode !== undefined && MODES.has(mode) ? (mode as CalcMode) : null;
  const calcOnSave = !(saves.size === 1 && saves.has(false));
  const conflicting = saves.size > 1 || saves.has('bad') || calcMode === null;
  return Object.freeze({ calcOnSave, calcMode, conflicting });
}
