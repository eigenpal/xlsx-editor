/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The complex-number text of ECMA-376 Part 1, 18.17.7.45 (COMPLEX) and 18.17.7.149 to
// 18.17.7.165: "x + yi" or "x + yj".
//
// Reading: a real part, an imaginary part with its suffix, or both, in that order. A coefficient
// follows the lexical form of 18.17.5.3: a decimal mantissa with an optional sign and an
// optional exponent. The imaginary coefficient can be absent: "i" and "-i" are 1 and -1. Each
// other text is ill-formed, which each subclause gives as #NUM!.
//
// Writing follows the rules of 18.17.7.45: "x", "yi" or "x+yi", "0" for zero, and a coefficient
// of 1 or -1 is the suffix alone with its sign, as 18.17.7.164 writes "8+i". The text of
// 18.17.7.45 exchanges the real part and the imaginary part for a zero coefficient. Its
// examples, such as COMPLEX(0,2.4) with the result 2.4i, decide.
//
// ECMA-376 does not fix the number text inside a complex number. The engine refuses a number text
// that can depend on the locale (`toText`). So the default `integer` mode reads and writes integer
// coefficients below 10^15 only, and gives `text-conversion` for any other coefficient. The
// `lexical` mode is for a caller that states the period decimals of 18.17.5.3: it writes a
// coefficient with 15 significant digits, as the stated examples do.
import {
  errorValue,
  unsupported,
  type OperandValue,
  type Stop,
  type Unsupported,
} from '../../../formula/formula-values';
import type { RunCounter } from '../../engine-limits';

/** A complex number with the suffix that its text gave, if any. */
export interface Complex {
  readonly re: number;
  readonly im: number;
  readonly suffix?: 'i' | 'j';
}

/** How coefficients with a fraction or an exponent are read and written. */
export type CoefficientMode = 'integer' | 'lexical';

const isDigit = (c: number): boolean => c >= 0x30 && c <= 0x39;

/** The end of a number of the lexical form of 18.17.5.3 from `at`, or `at` when none is there. */
interface Scan {
  /** The end of the number. */
  readonly end: number;
  /** Whether the mantissa has a digit. */
  readonly digits: boolean;
  /** Whether the number has a period or an exponent. */
  readonly decimal: boolean;
}

/** Scan an unsigned mantissa and an optional exponent from `at`. */
function scanNumber(text: string, at: number): Scan {
  let i = at;
  let digits = false;
  let decimal = false;
  while (i < text.length && isDigit(text.charCodeAt(i))) {
    i += 1;
    digits = true;
  }
  if (text.charCodeAt(i) === 0x2e) {
    decimal = true;
    i += 1;
    while (i < text.length && isDigit(text.charCodeAt(i))) {
      i += 1;
      digits = true;
    }
  }
  if (!digits) return { end: at, digits: false, decimal: false };
  const e = text.charCodeAt(i);
  if (e === 0x45 || e === 0x65) {
    let j = i + 1;
    const sign = text.charCodeAt(j);
    if (sign === 0x2b || sign === 0x2d) j += 1;
    const start = j;
    while (j < text.length && isDigit(text.charCodeAt(j))) j += 1;
    // An exponent with no digit is not part of the number.
    if (j > start) return { end: j, digits, decimal: true };
  }
  return { end: i, digits, decimal };
}

const isSign = (c: number): boolean => c === 0x2b || c === 0x2d;
const isSuffix = (c: number): boolean => c === 0x69 || c === 0x6a;

/** The coefficient of a signed number text: Infinity past the largest double is #NUM!. */
function coefficient(text: string): number | Stop {
  const value = Number(text);
  // Zero has one value with either sign (18.17.5.3).
  if (value === 0) return 0;
  return Number.isFinite(value) ? value : errorValue('#NUM!');
}

/**
 * The complex number of a text. Each code unit is one step before the read. An ill-formed text
 * is #NUM!. In `integer` mode, a well-formed text with a period or an exponent is
 * `text-conversion`.
 */
export function parseComplex(
  text: string,
  mode: CoefficientMode,
  counter: RunCounter
): Complex | Stop {
  counter.step(text.length);
  // Without an explicit decimal convention, a comma can mark either a
  // fraction or a grouping boundary. Do not replace a saved value with
  // an error chosen by the server's regional defaults.
  if (mode === 'integer' && text.includes(',')) return unsupported('text-conversion');
  const ill = errorValue('#NUM!');
  let at = 0;
  if (isSign(text.charCodeAt(at))) at += 1;
  const first = scanNumber(text, at);
  let decimal = first.decimal;
  let re = 0;
  let im: number | Stop;
  let suffix: 'i' | 'j';
  const end = first.end;
  if (end === text.length) {
    // A real part alone.
    if (!first.digits) return ill;
    const value = coefficient(text);
    if (typeof value !== 'number') return value;
    if (mode === 'integer' && (decimal || Math.abs(value) >= INTEGER_LIMIT))
      return unsupported('text-conversion');
    return { re: value, im: 0 };
  }
  const next = text.charCodeAt(end);
  if (isSuffix(next) && end + 1 === text.length) {
    // An imaginary part alone: its coefficient is 1 with no digit.
    suffix = next === 0x69 ? 'i' : 'j';
    const head = text.slice(0, end);
    im = first.digits ? coefficient(head) : head === '-' ? -1 : 1;
  } else if (isSign(next) && first.digits) {
    // A real part, then a signed imaginary part with its suffix.
    const value = coefficient(text.slice(0, end));
    if (typeof value !== 'number') return value;
    re = value;
    const second = scanNumber(text, end + 1);
    const last = text.charCodeAt(second.end);
    if (!isSuffix(last) || second.end + 1 !== text.length) return ill;
    decimal ||= second.decimal;
    suffix = last === 0x69 ? 'i' : 'j';
    const head = text.slice(end, second.end);
    im = second.digits ? coefficient(head) : next === 0x2d ? -1 : 1;
  } else return ill;
  if (typeof im !== 'number') return im;
  if (
    mode === 'integer' &&
    (decimal || Math.abs(re) >= INTEGER_LIMIT || Math.abs(im) >= INTEGER_LIMIT)
  )
    return unsupported('text-conversion');
  return { re, im, suffix };
}

/** An integer coefficient in `integer` mode is below 10^15 in magnitude, as for `toText`. */
const INTEGER_LIMIT = 1e15;

/**
 * The text of one coefficient, or undefined when the mode does not fix its form.
 *
 * - `integer`: an integer below 10^15 in magnitude, as `toText` writes it.
 * - `lexical`: 15 significant digits, with no trailing zero. A decimal exponent from -4 to 14
 *   gives a plain decimal. A smaller exponent gives a mantissa, `e`, a sign and at least two
 *   exponent digits. Both are forms of 18.17.5.3, and no subclause chooses between them: the
 *   example of 18.17.7.159 writes 6.34818926783845E-003 for the number that this function writes
 *   as 0.00634818926783845. A number of 10^15 or more is undefined.
 */
export function coefficientText(value: number, mode: CoefficientMode): string | undefined {
  if (value === 0) return '0';
  if (mode === 'integer')
    return Number.isInteger(value) && Math.abs(value) < INTEGER_LIMIT ? String(value) : undefined;
  const [mantissa, power] = value.toExponential(14).split('e') as [string, string];
  const exponent = Number(power);
  if (exponent >= 15) return undefined;
  const trim = (s: string) => (s.includes('.') ? s.replace(/0+$/, '').replace(/\.$/, '') : s);
  if (exponent >= -4) return trim(value.toPrecision(15));
  const digits = String(Math.abs(exponent)).padStart(2, '0');
  return `${trim(mantissa)}e-${digits}`;
}

/**
 * The text of a complex result, by the rules of 18.17.7.45, or the value that stops it: #NUM!
 * for a part that is not finite (18.17.5.4), `text-conversion` for a coefficient
 * whose form the mode does not fix. Each code unit written is one step.
 */
export function complexText(
  value: Complex,
  suffix: 'i' | 'j',
  mode: CoefficientMode,
  counter: RunCounter
): { kind: 'string'; text: string } | Stop {
  const { re, im } = value;
  if (!Number.isFinite(re) || !Number.isFinite(im)) return errorValue('#NUM!');
  const real = coefficientText(re, mode);
  const imaginary = coefficientText(Math.abs(im), mode);
  if (real === undefined || imaginary === undefined) return unsupported('text-conversion');
  let text: string;
  if (im === 0) text = real;
  else {
    const sign = im < 0 ? '-' : re === 0 ? '' : '+';
    const body = `${sign}${imaginary === '1' ? '' : imaginary}${suffix}`;
    text = re === 0 ? body : `${real}${body}`;
  }
  counter.step(text.length);
  return { kind: 'string', text };
}

/**
 * The complex number of one value of a complex-number parameter, which has the type text.
 *
 * - A text is read by `parseComplex`.
 * - An integer below 10^15 is its digits (`toText`): a real number. In `lexical` mode,
 *   another finite number is its text with 15 significant digits, read back. Otherwise it is
 *   `text-conversion`.
 * - A logical value is `text-conversion`.
 * - An empty value is not calculated. The subclauses do not say whether it is zero, is skipped,
 *   or is an ill-formed text, and these give different results. `name` is the function that
 *   refuses it.
 */
export function complexOf(
  name: string,
  value: OperandValue | Unsupported,
  mode: CoefficientMode,
  counter: RunCounter
): Complex | Stop {
  switch (value.kind) {
    case 'unsupported':
    case 'error':
      return value;
    case 'string':
      return parseComplex(value.text, mode, counter);
    case 'empty':
      return unsupported('function-not-calculated', name);
    case 'boolean':
      return unsupported('text-conversion');
    case 'number': {
      const n = value.value;
      if (Number.isInteger(n) && Math.abs(n) < INTEGER_LIMIT) return { re: n, im: 0 };
      const text = mode === 'lexical' ? coefficientText(n, mode) : undefined;
      if (text === undefined) return unsupported('text-conversion');
      counter.step(text.length);
      return { re: Number(text), im: 0 };
    }
  }
}
