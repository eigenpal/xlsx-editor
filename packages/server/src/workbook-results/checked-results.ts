/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The checks of a supplied result (server task 2.4). An evaluator result is a typed value of the
// engine (`formula/formula-values.ts`) or an unsupported result of design D7 of
// `workbook-formulas`. Each field is read once, and the frozen copy holds the value that was
// checked, so a getter that answers twice cannot change a result after its check.
//
// The four value kinds are the cell types that a cache can hold (`ST_CellType`, ECMA-376 Part 1,
// 18.18.11): a number (`n`), a string (`str`), a logical (`b`) and an error value (`e`, one of the
// error values of 18.17.3). A number is finite: no cell type holds an infinity or a NaN.
import { isFormulaError, type CalculatedValue, type Unsupported } from '../formula/formula-values';
import {
  MAX_SUBJECT_LENGTH,
  UNSUPPORTED_REASONS,
  type UnsupportedReason,
} from '../formula-engine/reasons';
import { MAX_PROOF_TEXT } from '../workbook-source/proven-source';

const REASONS: ReadonlySet<string> = new Set(UNSUPPORTED_REASONS);

/** A typed value, or undefined when `v` is not one. The fields of `v` are read once each. */
export function checkedValue(
  v: Record<string, unknown>,
  kind: unknown
): CalculatedValue | undefined {
  if (kind === 'number') {
    const value = v.value;
    return typeof value === 'number' && Number.isFinite(value)
      ? Object.freeze({ kind, value: value === 0 ? 0 : value })
      : undefined;
  }
  if (kind === 'boolean') {
    const value = v.value;
    return typeof value === 'boolean' ? Object.freeze({ kind, value }) : undefined;
  }
  if (kind === 'string') {
    const text = v.text;
    return typeof text === 'string' && text.length <= MAX_PROOF_TEXT
      ? Object.freeze({ kind, text })
      : undefined;
  }
  if (kind === 'error') {
    const code = v.code;
    return typeof code === 'string' && isFormulaError(code)
      ? Object.freeze({ kind, code })
      : undefined;
  }
  return undefined;
}

/** A supplied result as a frozen copy, or undefined when it is outside its type. */
export function checkedResult(given: unknown): CalculatedValue | Unsupported | undefined {
  if (typeof given !== 'object' || given === null) return undefined;
  const v = given as Record<string, unknown>;
  const kind = v.kind;
  if (kind !== 'unsupported') return checkedValue(v, kind);
  const reason = v.reason;
  const subject = v.subject;
  if (typeof reason !== 'string' || !REASONS.has(reason)) return undefined;
  if (subject === undefined) return Object.freeze({ kind, reason: reason as UnsupportedReason });
  if (typeof subject !== 'string' || subject.length > MAX_SUBJECT_LENGTH) return undefined;
  return Object.freeze({ kind, reason: reason as UnsupportedReason, subject });
}
