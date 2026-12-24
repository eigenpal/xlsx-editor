/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The values of the formula engine (design D3 of the change `workbook-formulas`, task 3.1): the
// calculated value kinds, the error values, the text of a number, the conversions, and the
// comparisons. The types of ECMA-376 Part 1, 18.17.2.6, are number, text, logical, error, and
// array; this file holds the four kinds of one value, and an empty cell as an operand. The value
// kinds and the `code` of an error take the names of `CellValue` (`cascade/values.ts`, design D1).
//
// Where ECMA-376 leaves a conversion to the implementation (18.17.2.6), or where the result can
// depend on the locale, the conversion gives an unsupported result of design D7, never a guessed
// value. The measured record decides the cases that 18.17.2.2 does not specify
// (`fixtures/calculated.json`; `scripts/fixtures/calc-cases.ts`).
import type { UnsupportedReason } from '../formula-engine/reasons';

/** The error values of 18.17.3, in the order of its table. */
export const FORMULA_ERRORS = [
  '#DIV/0!',
  '#GETTING_DATA',
  '#N/A',
  '#NAME?',
  '#NULL!',
  '#NUM!',
  '#REF!',
  '#VALUE!',
] as const;

/** Keep generated errors distinct from literal tokens of 18.17.3. */
export type FormulaError = (typeof FORMULA_ERRORS)[number] | '#FIELD!';

const ERRORS: ReadonlySet<string> = new Set(FORMULA_ERRORS);

/** Whether `code` is an error value of 18.17.3, in upper case. */
export const isFormulaError = (code: string): code is (typeof FORMULA_ERRORS)[number] =>
  ERRORS.has(code);

// The extension for a missing field can travel through a checked result
// and a saved x:v (ST_Xstring, 18.3.1.96). It adds no new formula literal.
export const isResultError = (code: string): code is FormulaError =>
  code === '#FIELD!' || isFormulaError(code);

/** A calculated value: a number, a text, a logical value, or an error (18.17.2.6, 18.17.3). */
export type CalculatedValue =
  | { readonly kind: 'number'; readonly value: number }
  | { readonly kind: 'string'; readonly text: string }
  | { readonly kind: 'boolean'; readonly value: boolean }
  | { readonly kind: 'error'; readonly code: FormulaError };

/** An error value. */
export type ErrorValue = Extract<CalculatedValue, { kind: 'error' }>;

/** A result that the engine does not calculate, with a reason of design D7. */
export interface Unsupported {
  readonly kind: 'unsupported';
  readonly reason: UnsupportedReason;
  readonly subject?: string;
}

/** The result of one formula cell: a calculated value or an unsupported result (design D1). */
export type FormulaResult = CalculatedValue | Unsupported;

/** An operand: a calculated value, or an empty cell, which has no value of its own (D3). */
export type OperandValue = CalculatedValue | { readonly kind: 'empty' };

/** A value that stops an operation: an error value or an unsupported result. */
export type Stop = ErrorValue | Unsupported;

export const EMPTY: OperandValue = Object.freeze({ kind: 'empty' });

/** An error value. */
export const errorValue = (code: FormulaError): ErrorValue => ({ kind: 'error', code });

/** An unsupported result, with its subject when the reason has one. */
export const unsupported = (reason: UnsupportedReason, subject?: string): Unsupported =>
  subject === undefined
    ? { kind: 'unsupported', reason }
    : { kind: 'unsupported', reason, subject };

export const booleanValue = (value: boolean): CalculatedValue => ({ kind: 'boolean', value });

/** Whether a value stops an operation. */
export const isStop = (value: OperandValue | Unsupported): value is Stop =>
  value.kind === 'error' || value.kind === 'unsupported';

/**
 * A number result. A result that is not finite is `#NUM!` (18.17.5.4, design D3). A negative
 * zero is zero, because 18.17.5.3 gives zero one value with either sign.
 */
export function numberResult(value: number): CalculatedValue {
  if (!Number.isFinite(value)) return errorValue('#NUM!');
  return { kind: 'number', value: value === 0 ? 0 : value };
}

/**
 * The shortest decimal text that reads back as the same double (design D1), in the lexical form
 * of 18.17.5.3: a decimal mantissa with an optional sign, then optionally `E` and an integer
 * exponent with its sign. Zero has no sign. A value that is not finite has no text, so the
 * engine gives `#NUM!` for it before it writes a number.
 */
export function numberText(value: number): string {
  if (!Number.isFinite(value)) throw new RangeError('numberText: the value is not finite');
  // The text of an ECMAScript number is the shortest decimal that reads back as the same double
  // (ECMA-262, Number::toString), with a lower-case `e` and a signed exponent.
  return String(value === 0 ? 0 : value).replace('e', 'E');
}

const isDigit = (c: number): boolean => c >= 48 && c <= 57;
const isLetter = (c: number): boolean => (c >= 65 && c <= 90) || (c >= 97 && c <= 122);

/** Whether text is an optional `+` or `-` and then one or more ASCII digits. */
function isSignedDigits(text: string): boolean {
  const start = text.charCodeAt(0) === 43 || text.charCodeAt(0) === 45 ? 1 : 0;
  if (start >= text.length) return false;
  for (let i = start; i < text.length; i += 1) if (!isDigit(text.charCodeAt(i))) return false;
  return true;
}

/** The largest double, 2^1024 - 2^971 (18.17.5.4, step 4), as an exact integer. */
const LARGEST = 2n ** 1024n - 2n ** 971n;
/** The count of the digits of `LARGEST`. */
const LARGEST_DIGITS = LARGEST.toString().length;

/**
 * Whether signed ASCII digits (`isSignedDigits`) name a magnitude above the largest double. The
 * leading zeros do not count. Fewer significant digits than the largest double is below it, and
 * more is above it, so the exact integer comparison runs only for the same count of digits.
 */
function digitsAboveLargest(text: string): boolean {
  let i = text.charCodeAt(0) === 43 || text.charCodeAt(0) === 45 ? 1 : 0;
  while (i < text.length - 1 && text.charCodeAt(i) === 48) i += 1;
  const significant = text.length - i;
  if (significant !== LARGEST_DIGITS) return significant > LARGEST_DIGITS;
  return BigInt(text.slice(i)) > LARGEST;
}

/** Whether text is one or more ASCII letters. */
function isLetters(text: string): boolean {
  if (text.length === 0) return false;
  for (let i = 0; i < text.length; i += 1) if (!isLetter(text.charCodeAt(i))) return false;
  return true;
}

/**
 * An operand in a number context (design D3). A number is itself, an empty cell is 0, and a
 * logical value is 1 or 0. Text of ASCII digits with an optional leading sign is its number:
 * 18.17.2.6 lets an implementation convert text, and these digits read the same in each locale.
 * Text of ASCII letters is `#VALUE!` (18.17.2.2, `"abc"+1`). Every other text, such as `"1.5"`,
 * `"10%"`, or a date, depends on the locale: `text-conversion`. An error stops.
 */
export function toNumber(value: OperandValue): number | Stop {
  switch (value.kind) {
    case 'number':
      return value.value;
    case 'empty':
      return 0;
    case 'boolean':
      return value.value ? 1 : 0;
    case 'error':
      return value;
    case 'string': {
      if (isSignedDigits(value.text)) {
        // Digits past the largest double are #NUM!, as a literal is (18.17.5.4, step 4). The
        // comparison is exact and comes before the conversion, which rounds a value a little
        // above the largest double down to it.
        return digitsAboveLargest(value.text) ? errorValue('#NUM!') : Number(value.text) || 0;
      }
      return isLetters(value.text) ? errorValue('#VALUE!') : unsupported('text-conversion');
    }
  }
}

/** The largest magnitude of an integer that `toText` writes: below 10^15 (design D3). */
const TEXT_INTEGER_LIMIT = 1e15;

/**
 * An operand in a text context (design D3). A text is itself, and an empty cell is `""`. An
 * integer with an absolute value below 10^15 is its ASCII digits with a `-` when negative. Every
 * other number, and each logical value, has a text that depends on the locale:
 * `text-conversion`. An error stops.
 */
export function toText(
  value: OperandValue,
  counter?: { step(units: number): void }
): string | Stop {
  switch (value.kind) {
    case 'string':
      return value.text;
    case 'empty':
      return '';
    case 'number': {
      const n = Math.abs(value.value);
      if (!Number.isInteger(n) || n >= TEXT_INTEGER_LIMIT) return unsupported('text-conversion');
      // Reserve the sign and digits before conversion. Exact powers of ten avoid rounding
      // near a digit boundary. The magnitude limit above permits at most 15 digits.
      let units = value.value < 0 ? 2 : 1;
      for (let power = 10; power <= n; power *= 10) units += 1;
      counter?.step(units);
      return String(value.value === 0 ? 0 : value.value);
    }
    case 'boolean':
      return unsupported('text-conversion');
    case 'error':
      return value;
  }
}

/**
 * An operand in a logical context (design D3). A logical value is itself, a number is true when
 * it is not 0 (18.17.2.2), and an empty cell is false. Text depends on the locale:
 * `text-conversion`. An error stops.
 */
export function toLogical(value: OperandValue): boolean | Stop {
  switch (value.kind) {
    case 'boolean':
      return value.value;
    case 'number':
      return value.value !== 0;
    case 'empty':
      return false;
    case 'string':
      return unsupported('text-conversion');
    case 'error':
      return value;
  }
}

/**
 * The value that stops an operator with two operands, or undefined. An unsupported operand comes
 * first, the left one before the right one: its value is unknown, so it can be an error that
 * wins (design D6, "Inputs"). Then an error: 18.17.2.2 gives the error of an operand, and leaves
 * the result of two different errors unspecified, so the engine gives the left one, as the
 * measured record holds (`TwoErrors!A1`, design D3).
 */
export function firstStop(left: OperandValue | Unsupported, right: OperandValue | Unsupported) {
  if (left.kind === 'unsupported') return left;
  if (right.kind === 'unsupported') return right;
  if (left.kind === 'error') return left;
  if (right.kind === 'error') return right;
  return undefined;
}

/** A comparison operator of 18.17.2.2. */
export type ComparisonOperator = '=' | '<>' | '<' | '<=' | '>' | '>=';

/** The ASCII upper case of text: only `a` to `z` change. */
export function asciiUpper(text: string): string {
  let out = '';
  for (let i = 0; i < text.length; i += 1) {
    const c = text.charCodeAt(i);
    out += c >= 97 && c <= 122 ? String.fromCharCode(c - 32) : text[i];
  }
  return out;
}

/** Whether text holds ASCII code units only. */
export function isAsciiText(text: string): boolean {
  for (let i = 0; i < text.length; i += 1) if (text.charCodeAt(i) > 127) return false;
  return true;
}

/** Whether text holds ASCII letters, ASCII digits, and U+0020 only: the text an order allows. */
function isOrderedText(text: string): boolean {
  for (let i = 0; i < text.length; i += 1) {
    const c = text.charCodeAt(i);
    if (!isLetter(c) && !isDigit(c) && c !== 32) return false;
  }
  return true;
}

/** A value with no error: a number, a text, or a logical value. */
type PlainValue = Exclude<CalculatedValue, ErrorValue>;

/** An operand with no error and no unsupported result. */
type PlainOperand = PlainValue | { readonly kind: 'empty' };

/** The rank of a type in a comparison: numbers, then texts, then logical values (design D3). */
const RANK = { number: 0, string: 1, boolean: 2 } as const;

const ZERO: PlainValue = { kind: 'number', value: 0 };

/** The value of an empty operand in a comparison: 0, `""`, or `FALSE`, by the other operand. */
function emptyAs(other: PlainValue): PlainValue {
  if (other.kind === 'string') return { kind: 'string', text: '' };
  if (other.kind === 'boolean') return { kind: 'boolean', value: false };
  return { kind: 'number', value: 0 };
}

/** A number or a logical value as a number, for an order of two values of one type. */
const plainNumber = (v: PlainValue): number => (v.kind === 'string' ? 0 : Number(v.value));

/** -1, 0, or 1 for an order, from the sign of `a - b` or the code units of two texts. */
const sign = (a: number | string, b: number | string): -1 | 0 | 1 => (a < b ? -1 : a > b ? 1 : 0);

/**
 * A comparison of 18.17.2.2: `TRUE` or `FALSE` (design D3). An unsupported operand or an error
 * stops it (`firstStop`). An empty operand compares as 0, `""`, or `FALSE`, by the type of the
 * other operand, and two empty operands are equal. Numbers come before texts, and texts before
 * logical values. Numbers compare as doubles, and `FALSE` comes before `TRUE`.
 *
 * Two ASCII texts are equal when their ASCII upper case is equal. An ordered comparison of two
 * texts compares their ASCII upper case by code unit, and needs ASCII letters, ASCII digits, and
 * U+0020 only. Every other text comparison depends on the locale: `text-locale`. The measured
 * record holds this order (`TextEqualCase`, `TextLessCase`, `TextLessSpace`, `DigitLessLetter`).
 */
export function compareValues(
  op: ComparisonOperator,
  left: OperandValue | Unsupported,
  right: OperandValue | Unsupported
): CalculatedValue | Unsupported {
  const stop = firstStop(left, right);
  if (stop) return stop;
  const l = left as PlainOperand;
  const r = right as PlainOperand;
  const a = l.kind !== 'empty' ? l : r.kind !== 'empty' ? emptyAs(r) : ZERO;
  const b = r.kind !== 'empty' ? r : emptyAs(a);
  let order: -1 | 0 | 1;
  if (a.kind !== b.kind) {
    order = sign(RANK[a.kind], RANK[b.kind]);
  } else if (a.kind === 'string' && b.kind === 'string') {
    const ordered = op !== '=' && op !== '<>';
    const allowed = ordered
      ? isOrderedText(a.text) && isOrderedText(b.text)
      : isAsciiText(a.text) && isAsciiText(b.text);
    if (!allowed) return unsupported('text-locale');
    order = sign(asciiUpper(a.text), asciiUpper(b.text));
  } else {
    // Two numbers, or two logical values, where FALSE is 0 and TRUE is 1.
    order = sign(plainNumber(a), plainNumber(b));
  }
  return booleanValue(holds(op, order));
}

/** Whether an order satisfies a comparison operator. */
function holds(op: ComparisonOperator, order: -1 | 0 | 1): boolean {
  switch (op) {
    case '=':
      return order === 0;
    case '<>':
      return order !== 0;
    case '<':
      return order < 0;
    case '<=':
      return order <= 0;
    case '>':
      return order > 0;
    case '>=':
      return order >= 0;
  }
}
