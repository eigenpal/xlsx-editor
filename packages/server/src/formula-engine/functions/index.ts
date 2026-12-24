/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The function table of the formula engine (design D5): a `Map` from the folded name of a
// function (ECMA-376 Part 1, 18.17.2.4; the parser removes `_xlfn.`) to its entry. Each function
// group of tasks 6.1 to 6.5 adds its entries here.
//
// - `INDIRECT` (18.17.7.167) and `OFFSET` (18.17.7.245) give a reference that the formula text
//   does not name: `outside-subset` with `dynamic-range`, and the evaluator reads none of their
//   arguments.
// - A function outside the table gives `function-not-calculated` with its name, never `#NAME?`.
//   So does a call with fewer or more arguments than its entry takes, or with an empty argument
//   where its entry takes none: the engine does not calculate it.
import { unsupported, type Unsupported } from '../../formula/formula-values';
import type { FormulaNode } from '../../formula/parser';
import { subjectText } from '../reasons';
import { AGGREGATE } from './aggregate';
import { LOGICAL } from './logical';
import { LOOKUP } from './lookup';
import { MATH } from './math';
import { TEXT } from './text';
import { TIME } from './time';
import type { FunctionEntry } from './table';

export type {
  ArgumentKind,
  FunctionArg,
  FunctionCall,
  FunctionContext,
  FunctionEntry,
} from './table';

/** Each function that the engine calculates, by its folded name. */
export const FUNCTIONS: ReadonlyMap<string, FunctionEntry> = new Map([
  ...AGGREGATE,
  ...MATH,
  ...LOGICAL,
  ...TEXT,
  ...LOOKUP,
  ...TIME,
]);

// The server treats HYPERLINK and RTD (ECMA-376 Part 1, 18.17.7.145 and
// 18.17.7.284) and the related extension calls as stored text only. An
// optional handler must never change this decision or visit the arguments.
export const INERT: ReadonlySet<string> = new Set([
  'CALL',
  'HYPERLINK',
  'REGISTER.ID',
  'RTD',
  'WEBSERVICE',
  'PY', // Separate investigation. It stays outside the callable inventory.
]);

/** The functions whose result is a reference that the formula text does not name. */
const DYNAMIC_RANGE: ReadonlySet<string> = new Set(['INDIRECT', 'OFFSET']);

/**
 * The entry of a call that the engine calculates, or the unsupported value of a call that it
 * does not calculate, before any argument is evaluated. The check reads no argument list: the
 * count, and the first empty argument that the parser records.
 */
export function callEntry(
  node: Extract<FormulaNode, { kind: 'call' }>,
  connected?: ReadonlyMap<string, FunctionEntry>
): FunctionEntry | Unsupported {
  if (INERT.has(node.name)) return unsupported('function-not-calculated', subjectText(node.name));
  if (DYNAMIC_RANGE.has(node.name) && !connected?.has(node.name))
    return unsupported('outside-subset', 'dynamic-range');
  // The stored SORT and FILTER spellings share their connected handler and evidence.
  // Retain the prefix in the parsed and saved formula. No other call loses a prefix here.
  const name =
    node.name === '_XLWS.SORT' ? 'SORT' : node.name === '_XLWS.FILTER' ? 'FILTER' : node.name;
  const entry = connected?.get(name) ?? FUNCTIONS.get(node.name);
  const count = node.args.length;
  const empty = node.omitted >= 0 && !(entry?.empty !== undefined && node.omitted >= entry.empty);
  if (!entry || count < entry.min || count > entry.max || empty)
    return unsupported('function-not-calculated', subjectText(node.name));
  return entry;
}
