/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The worker uses one UTC instant per request. Translate it to the
// workbook's day count once (x:workbookPr, CT_WorkbookPr, 18.2.28;
// ECMA-376 Part 1, 18.17.4.1, 18.17.4.2 and 18.17.4.3). No evaluator
// reads a clock. NOW and TODAY use the same serial (18.17.7.234 and
// 18.17.7.326). An unresolved property must not select an arbitrary epoch.
import { attr, xmlPartOf } from '@xlsx-editor.dev/core/store';
import {
  markupCandidates,
  snapshotState,
  xsdBoolean,
  type WorkbookSnapshot,
} from '../workbook-source/snapshot';
import { calcSettings } from '../workbook-results/calc-settings';

/** A boolean of x:workbookPr or x:calcPr, or undefined when it has no single value. */
export function calculationFlag(
  snapshot: WorkbookSnapshot,
  owner: 'workbookPr' | 'calcPr',
  name: string,
  fallback: boolean
): boolean | undefined {
  const state = snapshotState(snapshot);
  if (!state) return undefined;
  const root = xmlPartOf(state.pkg, state.book.mainPart)?.root;
  // A choice can carry settings that a fallback omits (ECMA-376 Part 3,
  // 7.5 and 9.3). The absence of a second element does not establish a
  // common date base or calculation mode. Require unambiguous placement
  // of x:workbookPr and x:calcPr (CT_WorkbookPr, 18.2.28 and CT_CalcPr, 18.2.2).
  const direct = new Set(root?.children);
  const values = new Set<boolean | undefined>();
  for (const element of markupCandidates(root, owner)) {
    if (!direct.has(element)) return undefined;
    const raw = attr(element, name);
    values.add(raw === undefined ? fallback : (xsdBoolean(raw) ?? undefined));
  }
  return values.size === 0 ? fallback : values.size === 1 ? [...values][0] : undefined;
}

export function runProperties(snapshot: WorkbookSnapshot, utcMillis: number) {
  if (!snapshotState(snapshot) || !Number.isFinite(utcMillis))
    return { ok: false, code: 'invalid-source' } as const;
  // x:calcPr (CT_CalcPr, 18.2.2). Keep a circular component unverified
  // if the workbook requests iteration. Never substitute full precision
  // for calculation at displayed precision (displayed-precision.ts).
  const precision = calculationFlag(snapshot, 'calcPr', 'fullPrecision', true);
  const iterate = calculationFlag(snapshot, 'calcPr', 'iterate', false);
  const date1904 = calculationFlag(snapshot, 'workbookPr', 'date1904', false);
  if (
    date1904 === undefined ||
    iterate === undefined ||
    precision === undefined ||
    calcSettings(snapshot)?.conflicting
  )
    return { ok: false, code: 'settings-conflict' } as const;
  // The writer accepts Transitional workbooks. Part 4, 15.3.4
  // replaces the base dates and bounds in Part 1, 18.17.4.1.
  // The 1900 system reserves serial 60 for the extra February day
  // (core number-format/__tests__/format.test.ts). No UTC instant
  // has that date. Keep the 1904 scale continuous even before its epoch.
  if (
    utcMillis < (date1904 ? Date.parse('0001-01-01T00:00:00Z') : Date.UTC(1900, 0, 1)) ||
    utcMillis >= Date.UTC(10000, 0, 1)
  )
    return { ok: true, iterate, date1904, now: undefined } as const;
  const epoch = date1904
    ? Date.UTC(1904, 0, 1)
    : utcMillis < Date.UTC(1900, 2, 1)
      ? Date.UTC(1899, 11, 31)
      : Date.UTC(1899, 11, 30);
  return { ok: true, iterate, date1904, now: (utcMillis - epoch) / 86_400_000 } as const;
}
