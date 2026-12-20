/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The typed calculation request of a connected workbook session (server task 3.4; design section
 * 4, "Calculation controls and feedback"). Internal to the server. Pure types, fixed code lists and
 * bounded limits: nothing here reads a workbook, evaluates a formula or keeps state.
 *
 * A request names what to calculate (`scope`), why (`job`), the calculation mode that the caller
 * saw (`mode`) and the logical edit revision that it calculates (`revision`).
 *
 * - `mode` is an `ST_CalcMode` (ECMA-376 Part 1, 18.18.4): `manual`, `auto` or `autoNoTable`, as
 *   `x:calcPr/@calcMode` (`CT_CalcPr`, 18.2.2) holds it. It decides only the data table exclusion
 *   of automatic work (`autoNoTable`: "tables be excluded during automatic calculation"). The
 *   worker compares it with the mode of the session, so a request from an older view is refused.
 * - A target sheet is the 0-based position of an `x:sheet` (`CT_Sheet`, 18.2.19) in the workbook at
 *   the pinned revision, never a name, as a view query names it (`workbook/protocol.ts`).
 * - A target area is a rectangle of 0-based rows and columns, both ends inclusive, as one
 *   reference of an `ST_Ref` (18.18.62) names it. An area never bounds work: the engine iterates
 *   the formula cells that exist inside it, never the grid.
 */
import type { CalcMode } from '../../workbook-results/calc-settings';

declare const brand: unique symbol;
type Brand<T, B extends string> = T & { readonly [brand]: B };

export type { CalcMode };

/** The calculation modes, in their code order. Equal to the `ST_CalcMode` enumeration. */
export const CALC_MODES: readonly CalcMode[] = Object.freeze(['manual', 'auto', 'autoNoTable']);

/**
 * Why a run is asked for.
 * - `explicit`: a person or an automation call asked for it. Allowed in every mode.
 * - `automatic`: the session schedules it after a committed input change, in `auto` or
 *   `autoNoTable`. Blocked until automatic worksheet calculation is qualified (server task 6.4).
 * - `save`: the explicit calculation of a calculate-and-save. It needs every formula current, so
 *   its scope is the whole workbook.
 */
export type CalculationJob = 'explicit' | 'automatic' | 'save';
export const CALCULATION_JOBS: readonly CalculationJob[] = Object.freeze([
  'explicit',
  'automatic',
  'save',
]);

/** A rectangle of 0-based rows and columns, both ends inclusive. */
export interface TargetArea {
  readonly r0: number;
  readonly c0: number;
  readonly r1: number;
  readonly c1: number;
}

/**
 * What to calculate (design section 4: "dirty workbook calculation, worksheet and range requests
 * with prerequisites, full calculation and full dependency rebuild").
 * - `workbook`: every dirty formula of the workbook and its prerequisites.
 * - `full`: every formula of the workbook. It reuses the dependency edges that are still valid.
 * - `rebuild`: every formula, after the dependency edges are discarded and built again.
 * - `sheet`: the dirty formulas of one worksheet, or all of its formulas with `allFormulas`, and
 *   their prerequisites on any sheet. Dirty readers outside the scope stay stale.
 * - `cell`: one cell and its prerequisites.
 * - `area`: the formula cells inside 1 to `maxTargetAreas` areas of one worksheet, and their
 *   prerequisites. Canonical: sorted, no exact duplicate, and never one single-cell area (that
 *   is `cell`).
 */
export type CalculationScope =
  | { readonly kind: 'workbook' }
  | { readonly kind: 'full' }
  | { readonly kind: 'rebuild' }
  | { readonly kind: 'sheet'; readonly sheet: number; readonly allFormulas: boolean }
  | { readonly kind: 'cell'; readonly sheet: number; readonly row: number; readonly col: number }
  | { readonly kind: 'area'; readonly sheet: number; readonly areas: readonly TargetArea[] };

export type ScopeKind = CalculationScope['kind'];
/** The scope kinds, in their code order. */
export const SCOPE_KINDS: readonly ScopeKind[] = Object.freeze([
  'workbook',
  'full',
  'rebuild',
  'sheet',
  'cell',
  'area',
]);

/** A logical edit revision: 1 at open. The same brand as the command boundary's. */
export type CalculationRevision = Brand<number, 'LogicalRevision'>;

/** One validated request. Only `validateCalculationRequest` and the decoders make one. */
export interface CalculationRequest {
  readonly revision: CalculationRevision;
  readonly job: CalculationJob;
  readonly mode: CalcMode;
  readonly scope: CalculationScope;
}

/**
 * The approvals that a host gives the session. Each can only stay off until its qualification
 * passes: automatic worksheet calculation needs server task 6.4.
 */
export interface CalculationApprovals {
  readonly automatic: boolean;
}

export const DEFAULT_APPROVALS: CalculationApprovals = Object.freeze({ automatic: false });

/**
 * The settings of the session at the pinned revision, as the worker reads them from `x:calcPr`
 * (18.2.2). `calcMode` is null when the visible values disagree or one is not an `ST_CalcMode`;
 * `forceFullCalc` is null if its value is invalid or the visible requests disagree. An absent
 * attribute means the workbook has no explicit request for a full calculation.
 */
export interface SessionCalcSettings {
  readonly calcMode: CalcMode | null;
  readonly forceFullCalc: boolean | null;
  /** The positions of the worksheets at the pinned revision: `0 <= sheet < sheets`. */
  readonly sheets: number;
}

/** The fields that a refusal can name: a fixed catalog, never a value from the input. */
export type CalculationField =
  'request' | 'revision' | 'job' | 'mode' | 'scope' | 'sheet' | 'cell' | 'areas';

export const CALCULATION_REFUSALS = [
  /** Not a request of this shape, or a value outside its type. */
  'malformed',
  /** More target areas than the limits allow. */
  'too-many-areas',
  /** A target sheet that the workbook does not have at the pinned revision. */
  'unknown-sheet',
  /** The mode of the request is not the mode of the session: the view is older. */
  'mode-changed',
  /** The session mode is not one value of `ST_CalcMode`: nothing can be scheduled by it. */
  'mode-unknown',
  /** Automatic work in `manual` mode. */
  'manual-mode',
  /** Automatic work before its qualification. */
  'automatic-not-approved',
  /** A save calculation of less than the whole workbook. */
  'scope-not-allowed',
] as const;
export type CalculationRefusalCode = (typeof CALCULATION_REFUSALS)[number];

/** A definite refusal: nothing was scheduled. */
export interface CalculationRefusal {
  readonly ok: false;
  readonly code: CalculationRefusalCode;
  readonly field: CalculationField;
}

/** The bounds of a request. Each can only be lowered from its default. */
export interface CalculationRequestLimits {
  /** The most target areas of one `area` request. */
  readonly maxTargetAreas: number;
}

/** The selection bound of the history (64 ranges), so a selected range set fits one request. */
export const DEFAULT_CALCULATION_REQUEST_LIMITS: CalculationRequestLimits = Object.freeze({
  maxTargetAreas: 64,
});

/** Validated limits: the defaults with lower overrides, or null for any other value. */
export function calculationRequestLimits(overrides: unknown = {}): CalculationRequestLimits | null {
  try {
    if (typeof overrides !== 'object' || overrides === null || Array.isArray(overrides))
      return null;
    const keys = Object.keys(overrides);
    if (keys.some((k) => k !== 'maxTargetAreas')) return null;
    const value =
      keys.length === 0
        ? DEFAULT_CALCULATION_REQUEST_LIMITS.maxTargetAreas
        : (overrides as { maxTargetAreas?: unknown }).maxTargetAreas;
    if (
      typeof value !== 'number' ||
      !Number.isSafeInteger(value) ||
      value < 1 ||
      value > DEFAULT_CALCULATION_REQUEST_LIMITS.maxTargetAreas
    )
      return null;
    return Object.freeze({ maxTargetAreas: value });
  } catch {
    return null;
  }
}
