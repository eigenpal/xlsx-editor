/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// BAHTTEXT (ECMA-376 Part 1, 18.17.7.22) of the Thai currency family (server-workbook-calculation
// task 4.3): a number as Thai text, by the Thai convention for an amount of money.
//
// 18.17.7.22 gives one example: BAHTTEXT(1234) is หนึ่งพันสองร้อยสามสิบสี่บาทถ้วน. The local text of the
// standard shows a space before each U+0E49 (tone mark) of that example. U+0E49 is a combining
// mark that cannot start a syllable, so the space comes from the text extraction, and the example
// has none. The subclause says nothing more, and no measured record exists. So the rules below
// come from the number words of the Thai language, and each one keeps to that example:
//
// - The digits 1 to 9 are หนึ่ง สอง สาม สี่ ห้า หก เจ็ด แปด เก้า. The places of one group of six digits
//   are สิบ (10), ร้อย (100), พัน (1000), หมื่น (10^4) and แสน (10^5). A group of a million is a count
//   of ล้าน (10^6), and the count of millions takes the same words, so 10^12 is หนึ่งล้านล้าน.
// - A digit 0 writes no word. A 1 in the tens is สิบ alone, and a 2 in the tens is ยี่สิบ. A 1 in the
//   units is เอ็ด when any digit before it in the same count is not 0 (สิบเอ็ด, ร้อยเอ็ด, หนึ่งล้านเอ็ด),
//   and หนึ่ง otherwise. Every other place writes its digit, also หนึ่ง: 100 is หนึ่งร้อย, as the example
//   writes หนึ่งพัน.
// - The baht are a count, then บาท. With no satang, ถ้วน follows (the example). With satang, the
//   satang count follows, then สตางค์. With no baht and some satang, only the satang are written.
//   An amount of 0 is ศูนย์บาทถ้วน.
// - A negative amount starts with ลบ (minus). An amount that rounds to 0 has no sign.
//
// The amount is the decimal form of the number at 15 significant digits (design D3), rounded at
// two decimal places half away from zero, as ROUND rounds (18.17.7.278). So 1.005 is 1 baht and 1
// satang, 0.995 is 1 baht, and the satang of a number with more than 15 significant digits are
// the satang of its decimal form. An amount of 10^15 baht or more after the rounding is refused
// (`function-not-calculated`): from there the decimal form has no unit baht, and D3 writes no
// integer of 10^15 or more as text. So the longest result is short and bounded by the code here,
// never by a number of the formula.
//
// The argument takes one value (18.17.2.4) and converts to a number by D3: a logical value is 1
// or 0, an empty cell is 0, a text of signed digits is its number, a text of letters is #VALUE!,
// and any other text is `text-conversion`. An unsupported argument, then an error, stops the call. Each code unit of the result counts one step before it is
// written (design D6).
import { unsupported, type OperandValue, type Unsupported } from '../../../formula/formula-values';
import type { RunCounter } from '../../engine-limits';
import { eager, numberArg, ONE, type FunctionEntry } from '../../functions/table';

/** The words of the digits 0 to 9. */
const DIGITS = ['ศูนย์', 'หนึ่ง', 'สอง', 'สาม', 'สี่', 'ห้า', 'หก', 'เจ็ด', 'แปด', 'เก้า'] as const;
/** The words of the places of one group, from the units (index 0) to the hundred thousands. */
const PLACES = ['', 'สิบ', 'ร้อย', 'พัน', 'หมื่น', 'แสน'] as const;
const ONE_AFTER = 'เอ็ด';
const TWENTY = 'ยี่';
const MILLION = 'ล้าน';
const BAHT = 'บาท';
const EXACT_BAHT = 'ถ้วน';
const SATANG = 'สตางค์';
const MINUS = 'ลบ';

/** The digits in one group: a million is the next group. */
const GROUP = 6;
/** The most baht digits, by design D3: an amount of 10^15 baht or more is refused. */
const MAX_BAHT_DIGITS = 15;

/** An amount in baht and satang, from the decimal form of a number. */
export interface BahtAmount {
  readonly negative: boolean;
  /** The baht digits, "0" or with no leading zero. */
  readonly baht: string;
  /** The satang digits, exactly two. */
  readonly satang: string;
}

/**
 * The amount of `x`: its decimal form at 15 significant digits (design D3), rounded at two decimal
 * places half away from zero; or undefined for 10^15 baht or more. At most 17 digits are written.
 */
export function bahtAmount(x: number): BahtAmount | undefined {
  if (!Number.isFinite(x)) throw new RangeError('bahtAmount: the number is not finite');
  const zero: BahtAmount = { negative: false, baht: '0', satang: '00' };
  if (x === 0) return zero;
  // d.dddddddddddddd e±n: the decimal form is the 15 digits times 10^(n - 14). The rounding of
  // `toExponential` at 15 digits is half away from zero on the decimal expansion of the double.
  const [mantissa, power] = Math.abs(x).toExponential(14).split('e') as [string, string];
  const exponent = Number(power);
  // 10^15 or more: no digit of the decimal form is a unit baht.
  if (exponent >= MAX_BAHT_DIGITS) return undefined;
  let digits = mantissa.replace('.', '');
  // The digits of the amount in satang: those before the third decimal place.
  const keep = exponent + 3;
  if (keep < 15) {
    if (keep < 0) return zero;
    const up = digits.charCodeAt(keep) >= 0x35;
    digits = digits.slice(0, keep);
    // A carry adds at most one digit: 0.995 is 100 satang.
    if (up) digits = plusOne(digits);
  } else {
    // 10^12 to 10^15: the 15 digits end at the second decimal place or before it (at most 2
    // places before it, as the exponent is at most 14).
    digits = digits.padEnd(keep, '0');
  }
  const satang = digits.replace(/^0+/, '');
  if (satang === '') return zero;
  const padded = satang.padStart(3, '0');
  return {
    negative: x < 0,
    baht: padded.slice(0, -2).replace(/^0+(?=\d)/, ''),
    satang: padded.slice(-2),
  };
}

/** A string of decimal digits plus one: "" gives "1", "199" gives "200" and "99" gives "100". */
function plusOne(digits: string): string {
  let i = digits.length - 1;
  while (i >= 0 && digits[i] === '9') i -= 1;
  const tail = ''.padEnd(digits.length - 1 - i, '0');
  if (i < 0) return '1' + tail;
  return digits.slice(0, i) + String.fromCharCode(digits.charCodeAt(i) + 1) + tail;
}

/**
 * The words of a count, digits with no leading zero and not "0": each group of six digits, and
 * ล้าน after each group but the last. Each word counts its code units on `counter` first.
 */
function countWords(digits: string, counter: RunCounter, out: string[]): void {
  const write = (word: string) => {
    if (word === '') return;
    counter.step(word.length);
    out.push(word);
  };
  const head = digits.length % GROUP || GROUP;
  // Only the first group has no digit before it: the count has no leading zero.
  let before = false;
  for (let start = 0; start < digits.length; start += start === 0 ? head : GROUP) {
    const group = digits.slice(start, start === 0 ? head : start + GROUP);
    for (let i = 0; i < group.length; i += 1) {
      const digit = group.charCodeAt(i) - 0x30;
      const place = group.length - 1 - i;
      if (digit === 0) continue;
      if (place === 1) write(digit === 1 ? '' : digit === 2 ? TWENTY : DIGITS[digit]!);
      else if (place === 0 && digit === 1) write(before ? ONE_AFTER : DIGITS[1]);
      else write(DIGITS[digit]!);
      write(PLACES[place]!);
      before = true;
    }
    if (start + (start === 0 ? head : GROUP) < digits.length) write(MILLION);
  }
}

/** The Thai text of an amount. Each word counts its code units on `counter` before it is written. */
export function bahtWords(amount: BahtAmount, counter: RunCounter): string {
  const out: string[] = [];
  const write = (word: string) => {
    counter.step(word.length);
    out.push(word);
  };
  const noBaht = amount.baht === '0';
  const noSatang = amount.satang === '00';
  if (noBaht && noSatang) {
    write(DIGITS[0]);
    write(BAHT);
    write(EXACT_BAHT);
    return out.join('');
  }
  if (amount.negative) write(MINUS);
  if (!noBaht) {
    countWords(amount.baht, counter, out);
    write(BAHT);
  }
  if (noSatang) write(EXACT_BAHT);
  else {
    countWords(amount.satang.replace(/^0/, ''), counter, out);
    write(SATANG);
  }
  return out.join('');
}

/** The entry of BAHTTEXT. */
export const BAHTTEXT: FunctionEntry = eager(1, 1, ONE, ([arg], context) => {
  const value = arg as OperandValue | Unsupported;
  if (value.kind === 'unsupported' || value.kind === 'error') return value;
  const n = numberArg(value, context.counter);
  if (typeof n !== 'number') return n;
  const amount = bahtAmount(n);
  if (amount === undefined) return unsupported('function-not-calculated', 'BAHTTEXT');
  return { kind: 'string', text: bahtWords(amount, context.counter) };
});
