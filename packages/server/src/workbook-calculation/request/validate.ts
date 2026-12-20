/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The typed validation of a calculation request (server task 3.4). A host facade calls it with the
 * object that an automation member or a connected client gave. Every field is untrusted.
 *
 * - Each field is read once, inside one `try`: a getter that throws, or a proxy, gives `malformed`,
 *   never an exception. Keys other than the known ones are ignored: nothing of the input object
 *   is kept. The result is a new frozen object in the canonical form.
 * - A list is counted before it is read, and refused above `maxTargetAreas` before any element is
 *   read. Each number must be a safe integer inside the grid: rows below `MAX_ROWS`, columns below
 *   `MAX_COLS`, sheet positions below `MAX_SHEETS`.
 * - The canonical form has one spelling for each meaning: areas sorted by top, left, bottom and
 *   right, with exact duplicates removed, and a set of one single-cell area is a `cell`. So two
 *   requests for the same targets have the same encoding, the same identity and the same
 *   coalescing key (`workbook-wire/calculate.ts`). Overlapping areas stay: an equal meaning with
 *   another spelling only coalesces less.
 * - A refusal names a field from a fixed catalog and never echoes a value.
 *
 * The automation names map onto scopes and modes here, by their documented values:
 * `Application.calculate` takes `Recalculate`, `Full` or `FullRebuild`; `calculationMode` is
 * `Automatic`, `AutomaticExceptTables` or `Manual`, the `ST_CalcMode` values `auto`, `autoNoTable`
 * and `manual` (ECMA-376 Part 1, 18.18.4).
 */
import { MAX_COLS, MAX_ROWS } from '@xlsx-editor.dev/core/store';
import { MAX_SHEETS } from '../../workbook/protocol';
import {
  CALCULATION_JOBS,
  CALC_MODES,
  DEFAULT_CALCULATION_REQUEST_LIMITS,
  type CalcMode,
  calculationRequestLimits,
  type CalculationField,
  type CalculationRefusal,
  type CalculationRefusalCode,
  type CalculationRequest,
  type CalculationRequestLimits,
  type CalculationRevision,
  type CalculationScope,
  type TargetArea,
} from './types';

class Refused {
  constructor(
    readonly code: CalculationRefusalCode,
    readonly field: CalculationField
  ) {}
}

function fail(code: CalculationRefusalCode, field: CalculationField): never {
  throw new Refused(code, field);
}

/** A refusal value. */
export function calculationRefusal(
  code: CalculationRefusalCode,
  field: CalculationField
): CalculationRefusal {
  return Object.freeze({ ok: false, code, field });
}

const isIndex = (v: unknown, limit: number): v is number =>
  typeof v === 'number' && Number.isSafeInteger(v) && v >= 0 && v < limit;

function sheetOf(v: unknown): number {
  return isIndex(v, MAX_SHEETS) ? v : fail('malformed', 'sheet');
}

function area(v: unknown): TargetArea {
  if (typeof v !== 'object' || v === null) return fail('malformed', 'areas');
  const { r0, c0, r1, c1 } = v as Partial<Record<keyof TargetArea, unknown>>;
  if (
    !isIndex(r0, MAX_ROWS) ||
    !isIndex(c0, MAX_COLS) ||
    !isIndex(r1, MAX_ROWS) ||
    !isIndex(c1, MAX_COLS) ||
    r0 > r1 ||
    c0 > c1
  )
    return fail('malformed', 'areas');
  return Object.freeze({ r0, c0, r1, c1 });
}

const compareAreas = (a: TargetArea, b: TargetArea): number =>
  a.r0 - b.r0 || a.c0 - b.c0 || a.r1 - b.r1 || a.c1 - b.c1;

/**
 * The canonical scope of 1 or more validated areas of one sheet: sorted, without exact
 * duplicates, and a single single-cell area as a `cell`.
 */
export function canonicalAreas(sheet: number, list: readonly TargetArea[]): CalculationScope {
  const sorted = [...list].sort(compareAreas);
  const areas: TargetArea[] = [];
  for (const a of sorted) {
    const last = areas[areas.length - 1];
    if (last === undefined || compareAreas(last, a) !== 0) areas.push(a);
  }
  const only = areas.length === 1 ? areas[0]! : undefined;
  if (only !== undefined && only.r0 === only.r1 && only.c0 === only.c1)
    return Object.freeze({ kind: 'cell', sheet, row: only.r0, col: only.c0 });
  return Object.freeze({ kind: 'area', sheet, areas: Object.freeze(areas) });
}

function scope(v: unknown, limits: CalculationRequestLimits): CalculationScope {
  if (typeof v !== 'object' || v === null) return fail('malformed', 'scope');
  const { kind } = v as { kind?: unknown };
  switch (kind) {
    case 'workbook':
    case 'full':
    case 'rebuild':
      return Object.freeze({ kind });
    case 'sheet': {
      const { sheet, allFormulas } = v as { sheet?: unknown; allFormulas?: unknown };
      if (typeof allFormulas !== 'boolean') return fail('malformed', 'scope');
      return Object.freeze({ kind, sheet: sheetOf(sheet), allFormulas });
    }
    case 'cell': {
      const { sheet, row, col } = v as { sheet?: unknown; row?: unknown; col?: unknown };
      const at = sheetOf(sheet);
      if (!isIndex(row, MAX_ROWS) || !isIndex(col, MAX_COLS)) return fail('malformed', 'cell');
      return Object.freeze({ kind, sheet: at, row, col });
    }
    case 'area': {
      const { sheet, areas } = v as { sheet?: unknown; areas?: unknown };
      const at = sheetOf(sheet);
      if (!Array.isArray(areas)) return fail('malformed', 'areas');
      // Read the length once; a proxy cannot grow the list after the bound check.
      const length: unknown = areas.length;
      if (typeof length !== 'number' || !Number.isSafeInteger(length) || length < 1)
        return fail('malformed', 'areas');
      if (length > limits.maxTargetAreas) return fail('too-many-areas', 'areas');
      const list: TargetArea[] = [];
      for (let i = 0; i < length; i += 1) list.push(area(areas[i] as unknown));
      return canonicalAreas(at, list);
    }
    default:
      return fail('malformed', 'scope');
  }
}

/**
 * Validates one request object. The revision is a positive safe integer; the job, the mode and
 * the scope kind are codes of their fixed lists. The session checks (the sheet count, the mode,
 * the approvals) are in `resolveCalculationPlan`.
 */
export function validateCalculationRequest(
  input: unknown,
  limits: CalculationRequestLimits = DEFAULT_CALCULATION_REQUEST_LIMITS
): { readonly ok: true; readonly request: CalculationRequest } | CalculationRefusal {
  try {
    if (typeof input !== 'object' || input === null)
      return calculationRefusal('malformed', 'request');
    const {
      revision,
      job,
      mode,
      scope: given,
    } = input as Partial<Record<keyof CalculationRequest, unknown>>;
    if (typeof revision !== 'number' || !Number.isSafeInteger(revision) || revision < 1)
      return calculationRefusal('malformed', 'revision');
    if (!CALCULATION_JOBS.some((j) => j === job)) return calculationRefusal('malformed', 'job');
    if (!CALC_MODES.some((m) => m === mode)) return calculationRefusal('malformed', 'mode');
    const accepted = calculationRequestLimits(limits);
    if (!accepted) return calculationRefusal('malformed', 'areas');
    const read = scope(given, accepted);
    return {
      ok: true,
      request: Object.freeze({
        revision: revision as CalculationRevision,
        job: job as CalculationRequest['job'],
        mode: mode as CalcMode,
        scope: read,
      }),
    };
  } catch (error) {
    if (error instanceof Refused) return calculationRefusal(error.code, error.field);
    return calculationRefusal('malformed', 'request');
  }
}

/** The scope of an `Application.calculate` type, or null for any other value. */
export function scopeOfCalculationType(type: unknown): CalculationScope | null {
  switch (type) {
    case 'Recalculate':
      return Object.freeze({ kind: 'workbook' });
    case 'Full':
      return Object.freeze({ kind: 'full' });
    case 'FullRebuild':
      return Object.freeze({ kind: 'rebuild' });
    default:
      return null;
  }
}

/** The `ST_CalcMode` of a `calculationMode` value, or null for any other value. */
export function modeOfCalculationMode(value: unknown): CalcMode | null {
  switch (value) {
    case 'Automatic':
      return 'auto';
    case 'AutomaticExceptTables':
      return 'autoNoTable';
    case 'Manual':
      return 'manual';
    default:
      return null;
  }
}
