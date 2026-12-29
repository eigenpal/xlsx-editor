/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The number text calls of the scalar text family (server-workbook-calculation task 4.3): FIXED
// (ECMA-376 Part 1, 18.17.7.124), DOLLAR (18.17.7.94), USDOLLAR (18.17.7.336) and VALUE
// (18.17.7.337), with the explicit locale that the caller gives (`TextLocale`).
//
// - FIXED rounds as ROUND does and writes "," between thousands and "." before the decimal places
//   (18.17.7.124 and its examples). 18.17.7.124 says the number is "truncated to integer", but it
//   also rounds the number to the decimal places, and its examples keep them. The subclause names
//   commas for the thousands and shows a period, and does not name a locale. So a locale with
//   another thousands separator or radix point leaves two readings: a result that writes the
//   symbol is `text-locale`, and a result without it is the same in both. DOLLAR and TEXT write
//   the symbols of the locale. VALUE in the locale reads "1.234" as 1234 where "." groups.
// - DOLLAR leaves the currency symbol, the thousands separator and the radix point to the
//   implementation (18.17.7.94). The caller names them in `TextLocale`; with no locale, DOLLAR
//   gives `text-locale`. The examples of 18.17.7.94 give each placement that `TextLocale` can
//   name: "$1,234.57" and "($1,234.5670)", "1 234,57 €" and "-1 234,5670 €", "SFr. 1'234.57" and
//   "SFr. -1'234.5670", "kr 1 234,57" and "kr -1 234,5670".
// - USDOLLAR writes `$#,##0.00;($#,##0.00)` with the count of decimal places (18.17.7.336), in
//   every locale.
// - The count of decimal places drops its fraction toward zero (18.17.7.94, and for FIXED the
//   rounding of ROUND: `fixtures/calculated.json`, `RoundFraction`). The examples write up to 10
//   places (`FIXED(.555555,10)`). No text bounds the count or states an error for a large one, so
//   more than 10 places is `function-not-calculated`. A magnitude of 10^16 or more after the
//   rounding has more digits than the 15 that the decimal form holds: not calculated either.
// - A written empty count of FIXED is the omitted one, 2: the syntax of 18.17.7.124 is
//   `[ , [ num-decimal ] [ , suppress-commas-flag ] ]`. A written empty count of DOLLAR is 0
//   (`args.ts`), and an empty flag of FIXED is FALSE. USDOLLAR takes no empty argument.
// - VALUE converts the text of a number (18.17.7.337). Signed ASCII digits read the same in every
//   locale (design D3). Other numbers need the locale: its radix point, its thousands separator
//   and its currency symbol, one sign at most, parentheses for a negative value (the built-in
//   formats 37 to 40 of 18.8.30), an exponent and a percent sign, with U+0020 around them; and a
//   time `h:mm` or `h:mm:ss` of 0 to 23 hours. A date
//   depends on the date order and the month names of the locale: `text-locale`. Text of ASCII
//   letters only is #VALUE!, as D3 gives. A number argument is itself; a logical argument has no
//   text by D3: `text-conversion`. An empty argument is 0 as a number and "" as a text, which is
//   #VALUE!. 18.17.7.337 does not select one: `function-not-calculated`.
import {
  errorValue,
  numberResult,
  toLogical,
  unsupported,
  type Stop,
} from '../../../formula/formula-values';
import type { RunCounter } from '../../engine-limits';
import type { StackValue } from '../../evaluate';
import { eager, ONE, type FunctionEntry } from '../../functions/table';
import {
  notCalculated,
  numberOf,
  ones,
  stopOf,
  textLocale,
  textOf,
  written,
  type Arg,
} from './args';
import { decimalDigits, grouped } from './decimal';

/** How a negative amount of money is written (the examples of 18.17.7.94). */
export type NegativeMoney = 'parentheses' | 'minus-first' | 'minus-after-currency';

/** The number symbols of a locale, given by the caller. */
export interface TextLocale {
  /** The radix point, such as "." or ",". */
  readonly decimal: string;
  /** The thousands separator, such as ",", " " or "'". */
  readonly group: string;
  /** The currency symbol, such as "$", "€" or "SFr.". */
  readonly currency: string;
  /** Whether the symbol follows the number. */
  readonly currencyAfter: boolean;
  /** Whether a U+0020 separates the symbol and the number. */
  readonly currencySpace: boolean;
  /** `minus-after-currency` needs the symbol first. */
  readonly negative: NegativeMoney;
}

/** The longest symbol of a locale, in code units. */
const MAX_SYMBOL = 8;

/** Whether `locale` is complete and bounded; throws a `TypeError` for the first defect. */
export function checkLocale(locale: TextLocale): TextLocale {
  const symbol = (name: string, text: unknown, longest: number) => {
    if (typeof text !== 'string' || text.length < 1 || text.length > longest || /[0-9]/.test(text))
      throw new TypeError(`text locale: ${name} must be 1 to ${longest} code units, no digits`);
  };
  symbol('decimal', locale.decimal, 1);
  symbol('group', locale.group, 1);
  symbol('currency', locale.currency, MAX_SYMBOL);
  if (locale.decimal === locale.group)
    throw new TypeError('text locale: decimal and group must differ');
  if (typeof locale.currencyAfter !== 'boolean' || typeof locale.currencySpace !== 'boolean')
    throw new TypeError('text locale: currencyAfter and currencySpace must be booleans');
  if (!['parentheses', 'minus-first', 'minus-after-currency'].includes(locale.negative))
    throw new TypeError('text locale: negative is not one of its values');
  if (locale.negative === 'minus-after-currency' && locale.currencyAfter)
    throw new TypeError('text locale: minus-after-currency needs the currency first');
  return Object.freeze({ ...locale });
}

/** The fixed symbols of USDOLLAR (18.17.7.336). */
const US: TextLocale = Object.freeze({
  decimal: '.',
  group: ',',
  currency: '$',
  currencyAfter: false,
  currencySpace: false,
  negative: 'parentheses',
});

/** The largest count of decimal places with evidence. */
const MOST_PLACES = 10;

/** The count of decimal places, or the value that stops the call. */
function placesOf(arg: Arg, empty: number, name: string, c: RunCounter) {
  const n = arg === null ? empty : numberOf(arg, c);
  if (typeof n !== 'number') return n;
  const places = Math.trunc(n);
  return places > MOST_PLACES ? notCalculated(name) : places;
}

/** The digits of `x` at `places`, or a refusal past the magnitude with evidence. */
function digitsOf(x: number, places: number, name: string) {
  const d = decimalDigits(x, Math.max(places, -400) | 0);
  return d.whole.length > 16 ? notCalculated(name) : d;
}

const fixed = (locale: TextLocale | undefined): FunctionEntry => ({
  ...eager(1, 3, ONE, (args, context) => {
    const counter = context.counter;
    const values = ones(args);
    const stop = stopOf(values);
    if (stop) return stop;
    const x = numberOf(values[0]!, counter);
    if (typeof x !== 'number') return x;
    const places = values.length > 1 ? placesOf(values[1]!, 2, 'FIXED', counter) : 2;
    if (typeof places !== 'number') return places;
    let plain = false;
    const third = values[2];
    if (third !== undefined && third !== null && third.kind !== 'unsupported') {
      const flag = toLogical(third);
      if (typeof flag !== 'boolean') return flag;
      plain = flag;
    }
    const d = digitsOf(x, places, 'FIXED');
    if ('kind' in d) return d;
    const whole = plain ? d.whole : grouped(d.whole, ',');
    // The locale names another symbol where the result writes "," or ".".
    if (locale && whole !== d.whole && locale.group !== ',') return textLocale();
    if (locale && places > 0 && locale.decimal !== '.') return textLocale();
    const sign = d.negative && !d.zero ? '-' : '';
    return written([sign, whole, places > 0 ? `.${d.fraction}` : ''], counter);
  }),
  empty: 1,
});

/** An amount of money in `locale` (the examples of 18.17.7.94). */
function money(x: number, places: number, locale: TextLocale, name: string, c: RunCounter) {
  const d = digitsOf(x, places, name);
  if ('kind' in d) return d;
  const body =
    grouped(d.whole, locale.group) + (places > 0 ? `${locale.decimal}${d.fraction}` : '');
  const gap = locale.currencySpace ? ' ' : '';
  const negative = d.negative && !d.zero;
  const unsigned = locale.currencyAfter
    ? [body, gap, locale.currency]
    : [locale.currency, gap, body];
  if (!negative) return written(unsigned, c);
  if (locale.negative === 'parentheses') return written(['(', ...unsigned, ')'], c);
  if (locale.negative === 'minus-first') return written(['-', ...unsigned], c);
  return written([locale.currency, gap, '-', body], c);
}

/** DOLLAR or USDOLLAR: the number, then the count of decimal places, 2 when it is not given. */
function currency(name: string, locale: TextLocale | undefined, empty: boolean): FunctionEntry {
  const entry = eager(1, 2, ONE, (args, context) => {
    const counter = context.counter;
    const values = ones(args);
    const stop = stopOf(values);
    if (stop) return stop;
    const x = numberOf(values[0]!, counter);
    if (typeof x !== 'number') return x;
    const places = values.length > 1 ? placesOf(values[1]!, 0, name, counter) : 2;
    if (typeof places !== 'number') return places;
    if (!locale) return textLocale();
    return money(x, places, locale, name, counter);
  });
  return empty ? { ...entry, empty: 1 } : entry;
}

/** Text without U+0020 at either end; each code unit is examined at most once. */
export function spacesOff(text: string): string {
  let start = 0;
  let end = text.length;
  while (start < end && text.charCodeAt(start) === 32) start += 1;
  while (end > start && text.charCodeAt(end - 1) === 32) end -= 1;
  return text.slice(start, end);
}

/** Whether `c` is an ASCII digit. */
const digit = (c: number) => c >= 48 && c <= 57;

/** A time `h:mm` or `h:mm:ss` as a fraction of a day, or undefined when the text is not one. */
function timeOf(text: string, name: string): number | Stop | undefined {
  const parts = text.split(':');
  if (parts.length < 2 || parts.length > 3) return undefined;
  for (const [i, part] of parts.entries()) {
    const sizeOk = i === 0 ? part.length >= 1 && part.length <= 2 : part.length === 2;
    if (!sizeOk || ![...part].every((ch) => digit(ch.charCodeAt(0)))) return undefined;
  }
  const [h, m, s] = parts.map(Number) as [number, number, number | undefined];
  if (m > 59 || (s ?? 0) > 59) return undefined;
  if (h > 23) return notCalculated(name);
  return (h * 3600 + m * 60 + (s ?? 0)) / 86400;
}

/**
 * The number of the text of a number in `locale`, or undefined when the text is not one: U+0020
 * around it, then an optional `(`, one sign before or after the currency symbol, digits with the
 * thousands separator between each three, the radix point and decimal digits, an exponent, a
 * percent sign, and the closing `)`. Each code unit is examined once or twice.
 */
function moneyNumber(text: string, locale: TextLocale): number | undefined {
  let s = text;
  let negative = false;
  let percent = false;
  // Whether a sign or parentheses came: a number has one of them at most.
  let signed = false;
  const sign = () => {
    if (!s.startsWith('-') && !s.startsWith('+')) return true;
    if (signed) return false;
    signed = true;
    negative = s.startsWith('-');
    s = s.slice(1);
    return true;
  };
  if (s.startsWith('(') && s.endsWith(')')) {
    signed = true;
    negative = true;
    s = s.slice(1, -1);
  }
  if (s.endsWith('%')) {
    percent = true;
    s = spacesOff(s.slice(0, -1));
  }
  if (!sign()) return undefined;
  // The currency symbol on the side of the locale only.
  if (!locale.currencyAfter && s.startsWith(locale.currency))
    s = spacesOff(s.slice(locale.currency.length));
  else if (locale.currencyAfter && s.endsWith(locale.currency))
    s = spacesOff(s.slice(0, -locale.currency.length));
  if (!sign()) return undefined;
  // Mantissa: groups, then the radix point and decimals; then an exponent.
  let i = 0;
  let whole = '';
  let groupRun = -1;
  for (; i < s.length; i += 1) {
    const c = s.charCodeAt(i);
    if (digit(c)) {
      whole += s[i];
      if (groupRun >= 0) groupRun += 1;
      continue;
    }
    if (s[i] === locale.group && whole.length > 0) {
      if (groupRun >= 0 && groupRun !== 3) return undefined;
      if (groupRun < 0 && whole.length > 3) return undefined;
      groupRun = 0;
      continue;
    }
    break;
  }
  if (groupRun >= 0 && groupRun !== 3) return undefined;
  let fraction = '';
  if (s[i] === locale.decimal) {
    for (i += 1; i < s.length && digit(s.charCodeAt(i)); i += 1) fraction += s[i];
  }
  if (whole.length === 0 && fraction.length === 0) return undefined;
  let exponent = '';
  if (s[i] === 'e' || s[i] === 'E') {
    exponent = 'e';
    i += 1;
    if (s[i] === '+' || s[i] === '-') exponent += s[i++];
    const start = i;
    for (; i < s.length && digit(s.charCodeAt(i)); i += 1) exponent += s[i];
    if (i === start) return undefined;
  }
  if (i !== s.length) return undefined;
  const value = Number(`${whole || '0'}.${fraction || '0'}${exponent}`);
  const amount = negative ? -value : value;
  return percent ? amount / 100 : amount;
}

/**
 * The number of the text of a number or a time of day, with no U+0020 around it, or undefined
 * when `locale` does not read it as one. Without a locale, only signed ASCII digits read (design
 * D3). `#NUM!` past the largest double. VALUE and TEXT share this reading; `name` is the caller.
 */
export function numberOfText(
  text: string,
  locale: TextLocale | undefined,
  counter: RunCounter,
  name: string
): number | Stop | undefined {
  if (/^[+-]?[0-9]+$/.test(text)) return numberOf({ kind: 'string', text }, counter);
  if (!locale) return undefined;
  const n = timeOf(text, name) ?? moneyNumber(text, locale);
  return n === undefined || typeof n !== 'number' || Number.isFinite(n) ? n : errorValue('#NUM!');
}

/** Whether text is one or more ASCII letters. */
const letters = (text: string) => /^[A-Za-z]+$/.test(text);

function valueEntry(locale: TextLocale | undefined): FunctionEntry {
  return eager(1, 1, ONE, (args, context): StackValue => {
    const counter = context.counter;
    const arg = ones(args)[0]!;
    if (arg === null || arg.kind === 'empty') return notCalculated('VALUE');
    if (arg.kind === 'number') return numberResult(arg.value);
    if (arg.kind === 'boolean') return unsupported('text-conversion');
    const text = textOf(arg, counter);
    if (typeof text !== 'string') return text;
    counter.step(text.length);
    const trimmed = spacesOff(text);
    if (trimmed.length === 0 || letters(trimmed)) return errorValue('#VALUE!');
    const n = numberOfText(trimmed, locale, counter, 'VALUE');
    if (n === undefined) return locale ? textLocale() : unsupported('text-conversion');
    return typeof n === 'number' ? numberResult(n) : n;
  });
}

/** The number text entries for `locale`, by folded name. */
export function numberEntries(
  locale: TextLocale | undefined
): readonly (readonly [string, FunctionEntry])[] {
  return [
    ['DOLLAR', currency('DOLLAR', locale, true)],
    ['FIXED', fixed(locale)],
    ['USDOLLAR', currency('USDOLLAR', US, false)],
    ['VALUE', valueEntry(locale)],
  ];
}
