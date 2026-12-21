/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The identifiers that `functions.md` keeps outside the 535 register entries ("Additional cases to
// investigate"; server-workbook-calculation tasks 4.1 and 4.7): 17 investigations and two saved
// helpers. None of them counts in any coverage total, and none can be verified here: task 4.7
// reconciles each one with its own reason and test. The check script keeps this list equal to the
// section of `functions.md`.

/**
 * Where an identifier goes:
 * - `regional`: a regional conversion or compatibility name, until its context has evidence;
 * - `context`: check the context first; never execute a data query from a formula;
 * - `inert-code`: embedded code; preserve the expression and its parts, never run it;
 * - `chart-binding`: chart syntax for the binding tests of the diagrams module, never a worksheet
 *   calculation;
 * - `stored-helper`: a saved helper, never a user-callable function.
 */
export type InvestigationRoute =
  'regional' | 'context' | 'inert-code' | 'chart-binding' | 'stored-helper';

export interface Investigation {
  /** The identifier as `functions.md` spells it. */
  readonly name: string;
  readonly route: InvestigationRoute;
  /** True when execution is prohibited, whatever later evidence shows. */
  readonly prohibited: boolean;
}

const regional = (name: string): Investigation => ({ name, route: 'regional', prohibited: false });

export const INVESTIGATIONS: readonly Investigation[] = Object.freeze([
  ...[
    'DATESTRING',
    'NUMBERSTRING',
    'ISTHAIDIGIT',
    'ROUNDBAHTDOWN',
    'ROUNDBAHTUP',
    'THAIDAYOFWEEK',
    'THAIDIGIT',
    'THAIMONTHOFYEAR',
    'THAINUMSOUND',
    'THAINUMSTRING',
    'THAISTRINGLENGTH',
    'THAIYEAR',
  ].map(regional),
  { name: 'LONGTEXT', route: 'context', prohibited: false },
  { name: 'PQSOURCE', route: 'context', prohibited: false },
  { name: 'QUERYSTRING', route: 'context', prohibited: false },
  { name: 'PY', route: 'inert-code', prohibited: true },
  { name: 'SERIES', route: 'chart-binding', prohibited: false },
]);

/** Saved helpers: kept apart from user-callable names (`functions.md`). */
export const STORED_HELPERS: readonly Investigation[] = Object.freeze([
  { name: '_xlfn.SINGLE', route: 'stored-helper', prohibited: false },
  { name: '_xlfn.ANCHORARRAY', route: 'stored-helper', prohibited: false },
]);

/**
 * The saved prefixes that stored text keeps (`functions.md`, "Coverage contract"). ECMA-376 Part 1
 * does not define them, so the register resolves none of them: it records them for preservation
 * checks only.
 */
export const PRESERVED_PREFIXES: readonly string[] = Object.freeze(['_xlfn.', '_xlws.', '_xlpm.']);
