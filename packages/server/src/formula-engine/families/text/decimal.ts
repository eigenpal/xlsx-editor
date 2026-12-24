/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The decimal digits of a number for the text family: the decimal form at 15 significant digits,
// rounded half away from zero at a count of decimal places, as ROUND rounds (ECMA-376 Part 1,
// 18.17.7.278; `roundHalfAway` of the math group). FIXED states the same rounding (18.17.7.124).
// The digits come from the decimal form, never from the binary expansion of the double, so a
// large magnitude writes the digits of its 15 significant digits and then zeros.
//
// Every length here is bounded by the double itself: at most 309 integer digits and the count of
// decimal places that a caller allows, never a number from the formula.

/** The most decimal places that a caller of this module may ask for. */
export const MAX_PLACES = 30;

/** `count` zeros; `count` is at most the digits of a double plus `MAX_PLACES`. */
function zeros(count: number): string {
  if (count <= 0) return '';
  if (count > 340) throw new RangeError('zeros: the count is not bounded by a double');
  return ''.padEnd(count, '0');
}

/** The decimal digits of a magnitude: the integer part and exactly `places` decimal places. */
export interface DecimalDigits {
  readonly negative: boolean;
  /** The integer digits, at least "0", with no leading zero otherwise. */
  readonly whole: string;
  /** The decimal places, exactly `max(places, 0)` digits. */
  readonly fraction: string;
  /** Whether the rounded magnitude is zero. */
  readonly zero: boolean;
}

/**
 * The digits of `x` rounded at `places` decimal places (a negative count rounds to the left of the
 * decimal point), from its decimal form at 15 significant digits, half away from zero.
 */
export function decimalDigits(x: number, places: number): DecimalDigits {
  if (!Number.isFinite(x) || !Number.isInteger(places) || places > MAX_PLACES)
    throw new RangeError('decimalDigits: the input is out of range');
  const fractionLength = Math.max(places, 0);
  const negative = x < 0;
  if (x === 0) return { negative: false, whole: '0', fraction: zeros(fractionLength), zero: true };
  // d.dddddddddddddd e±n: the value is the 15 digits times 10^(n - 14).
  const [mantissa, power] = Math.abs(x).toExponential(14).split('e') as [string, string];
  let digits = mantissa.replace('.', '');
  let scale = Number(power) - 14;
  const keep = Number(power) + 1 + places;
  if (keep < 15) {
    if (keep < 0) return { negative, whole: '0', fraction: zeros(fractionLength), zero: true };
    const up = digits.charCodeAt(keep) >= 0x35;
    digits = keep === 0 ? '0' : digits.slice(0, keep);
    scale += 15 - keep;
    if (up) digits = increment(digits);
  }
  // Drop leading zeros of a rounded zero head, such as "0" after a round down of "4...".
  digits = digits.replace(/^0+(?=\d)/, '');
  if (digits === '0') return { negative, whole: '0', fraction: zeros(fractionLength), zero: true };
  let whole: string;
  let fraction: string;
  if (scale >= 0) {
    whole = digits + zeros(scale);
    fraction = zeros(fractionLength);
  } else {
    const point = digits.length + scale;
    whole = point > 0 ? digits.slice(0, point) : '0';
    const tail = point > 0 ? digits.slice(point) : zeros(-point) + digits;
    fraction = (tail + zeros(fractionLength)).slice(0, fractionLength);
  }
  return { negative, whole, fraction, zero: false };
}

/** A decimal digit string plus one, with its carry: "199" gives "200", "99" gives "100". */
function increment(digits: string): string {
  let i = digits.length - 1;
  while (i >= 0 && digits[i] === '9') i -= 1;
  if (i < 0) return '1' + zeros(digits.length);
  return (
    digits.slice(0, i) +
    String.fromCharCode(digits.charCodeAt(i) + 1) +
    zeros(digits.length - 1 - i)
  );
}

/** Integer digits with `group` between each three, from the right: "1234567" gives "1,234,567". */
export function grouped(whole: string, group: string): string {
  if (whole.length <= 3) return whole;
  const head = whole.length % 3 || 3;
  const parts = [whole.slice(0, head)];
  for (let i = head; i < whole.length; i += 3) parts.push(whole.slice(i, i + 3));
  return parts.join(group);
}
