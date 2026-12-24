/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// TEXT (ECMA-376 Part 1, 18.17.7.322) of the scalar text family (server-workbook-calculation task
// 4.3): a value written with a number format code of 18.8.31. The family calculates a bounded
// subset of the codes, and gives `function-not-calculated` for every other code, never a guess.
//
// - Sections: up to four, for positive numbers, negative numbers, zero, and text (18.8.31). With
//   two sections, the first takes zero too. A negative value in a section of its own is written
//   without its sign, as `fixtures/number-formats.pdf` shows -5 in `0;-0;"zero";"text:"@` as
//   "-5"; with one section it takes "-". A selected section with no code is not calculated for a
//   number: 18.8.31 lets a format skip a section, but does not state what a skipped one shows.
// - Number codes: the digit placeholders `0` and `#`, the decimal point `.`, the thousands
//   separator `,` between placeholders, a `,` after the last placeholder that scales by one
//   thousand, `%` that scales by one hundred, and the scientific codes `E+`, `E-`, `e+` and `e-`
//   with one `0` before the decimal point and one to three `0` after the code, as 18.8.31 and
//   `fixtures/number-formats.pdf` show `0.00E+00`. The value rounds as ROUND does (18.17.7.278).
//   The decimal point and the thousands separator are written in the locale of the caller; a
//   section that writes either needs that locale (`text-locale` without it). `?`, fractions,
//   `*`, `_`, `General`, and codes in brackets (colors, conditions, elapsed time, locales) are
//   not calculated.
// - Date and time codes: `y`, `yy`, `yyyy`, `m`, `mm`, `d`, `dd`, `h`, `hh`, `s` and `ss`, in either
//   case (the example `TEXT(1234.567,"YYYY-MM-DD HH:MM:SS")` of 18.17.7.322). `m` and `mm` are
//   minutes right after an hour code or right before a second code (18.8.31), with literals
//   between. Names of months and days, AM/PM, and decimal seconds are not calculated. A date needs the date system
//   of the workbook, from the caller (18.17.4.1). The 1900 system of 18.17.4.1 has its base on
//   1899-12-30, so serials below 61 differ from the serials that workbooks commonly hold for early
//   1900: not calculated.
// - A section that shows seconds rounds the time to the whole second, and the rounding carries
//   into the minutes and the hours. The example of 18.17.7.322 writes 13:36:28.8 as 13:36:29,
//   and `fixtures/number-formats.pdf` shows 0.0123 in `mm:ss` as 17:43 (17:42.7 in `mm:ss.0`)
//   and 0.999999 in `h:mm:ss` as 0:00:00. A rounding that carries into the next day in a section
//   that also shows a date is not calculated: no text or record shows whether the date moves. A
//   section without seconds shows no rounded part: its day, hour and minute are those of
//   18.17.4.2, as DAY, HOUR and MINUTE read them. SECOND reads the second that runs, so
//   12:00:00.6 is 0 for SECOND and "01" for `ss`.
// - Literals: text in double quotes, a character after `\`, and the characters that 18.8.31
//   lists as displayed without quotes. That holds for `$` in each section, also where the example
//   `TEXT(.125,"$0.0%")` of 18.17.7.322 drops it. 18.8.31 asks for quotes or a backslash around
//   each other character, so one outside them is not calculated.
// - A text value: `value` is a number (18.17.7.322), so a text that names a number or a date is
//   that number or that serial date-time (18.17.4), and never its own characters. Signed ASCII
//   digits read in every locale (design D3), a date or a time of a lexical form of 18.17.4 reads
//   in the date system of the workbook, and another number reads as VALUE reads it, in the locale
//   of the caller. A text without any digit names no number and no date in any locale: it takes
//   the text section, or the one section when that holds `@`, and is itself otherwise (18.8.31,
//   "If the format does not include a text section"). Any other text, such as "3/4/2024",
//   "Mar 5" or "A-100", can be a number or a date where the locale is not known: `text-conversion`
//   without a locale, and `text-locale` when the locale does not read it.
// - A `@` in a section of two or three is not calculated for a text. A number reads the codes of
//   its own section only, so a color of another section does not stop it. A condition in any
//   section can move a number to another section (18.8.31), so it is not calculated. A logical value is 1 or 0, and an empty value is 0, as in a number
//   context (design D3; `fixtures/calculated.json`: `TruePlusOne`, `EmptyCompare`).
import { unsupported, type Stop, type Unsupported } from '../../../formula/formula-values';
import type { RunCounter } from '../../engine-limits';
import type { StackValue } from '../../evaluate';
import { eager, ONE, type FunctionEntry } from '../../functions/table';
import { isoSerial } from '../calendar/text-dates';
import { notCalculated, numberOf, ones, stopOf, textLocale, textOf, writtenBy } from './args';
import { decimalDigits, grouped, MAX_PLACES } from './decimal';
import { numberOfText, spacesOff, type TextLocale } from './numbers';

/** The date system of the workbook (18.17.4.1). */
export type DateSystem = '1900' | '1904';

type Token =
  | { readonly k: 'lit'; readonly text: string }
  | { readonly k: 'digit'; readonly zero: boolean }
  | { readonly k: 'point' }
  | { readonly k: 'comma' }
  | { readonly k: 'percent' }
  | { readonly k: 'exp'; readonly e: string; readonly plus: boolean }
  | { readonly k: 'at' }
  | { readonly k: 'date'; readonly code: 'y' | 'm' | 'd' | 'h' | 's'; readonly size: number };

const NOT = 'TEXT';
const refuse = (): Unsupported => notCalculated(NOT);

/** The characters that 18.8.31 displays without quotes. */
const PLAIN = new Set("$-+():!^&'~{}<>= /");

/** The sections of a format code, split at `;` outside quotes and escapes. */
function sectionsOf(format: string): string[] | Unsupported {
  const sections: string[] = [];
  let start = 0;
  for (let i = 0; i < format.length; i += 1) {
    const c = format[i];
    if (c === '\\') i += 1;
    else if (c === '"') {
      const end = format.indexOf('"', i + 1);
      if (end < 0) return refuse();
      i = end;
    } else if (c === ';') {
      sections.push(format.slice(start, i));
      start = i + 1;
    }
  }
  sections.push(format.slice(start));
  return sections.length > 4 ? refuse() : sections;
}

/** Whether a section holds a condition, such as `[>=100]`, outside quotes and escapes (18.8.31). */
const conditional = (section: string) =>
  /\[\s*[<>=]/.test(section.replace(/"[^"]*"|\\[\s\S]/g, ''));

/** The tokens of one section, or a refusal for a code outside the subset. */
function tokensOf(section: string): Token[] | Unsupported {
  const out: Token[] = [];
  for (let i = 0; i < section.length; i += 1) {
    const c = section[i]!;
    const lower = c.toLowerCase();
    if (c === '"') {
      const end = section.indexOf('"', i + 1);
      out.push({ k: 'lit', text: section.slice(i + 1, end) });
      i = end;
    } else if (c === '\\') {
      if (i + 1 >= section.length) return refuse();
      out.push({ k: 'lit', text: section[i + 1]! });
      i += 1;
    } else if (c === '0' || c === '#') out.push({ k: 'digit', zero: c === '0' });
    else if (c === '.') out.push({ k: 'point' });
    else if (c === ',') out.push({ k: 'comma' });
    else if (c === '%') out.push({ k: 'percent' });
    else if (c === '@') out.push({ k: 'at' });
    else if (lower === 'e' && (section[i + 1] === '+' || section[i + 1] === '-')) {
      out.push({ k: 'exp', e: c, plus: section[i + 1] === '+' });
      i += 1;
    } else if ('ymdhs'.includes(lower)) {
      let size = 1;
      while (section[i + size]?.toLowerCase() === lower) size += 1;
      out.push({ k: 'date', code: lower as 'y', size });
      i += size - 1;
    } else if (c === '/') {
      // A slash between digit placeholders is a fraction (18.8.31).
      const prev = out.at(-1);
      const next = section[i + 1];
      if (prev?.k === 'digit' || (next !== undefined && '0#?'.includes(next))) return refuse();
      out.push({ k: 'lit', text: c });
    } else if (PLAIN.has(c)) out.push({ k: 'lit', text: c });
    else return refuse();
  }
  return out;
}

/** A section of literals and `@` written for a text value. */
function textSection(tokens: readonly Token[], text: string): string[] | Unsupported {
  const parts: string[] = [];
  for (const t of tokens) {
    if (t.k === 'lit') parts.push(t.text);
    else if (t.k === 'at') parts.push(text);
    else return refuse();
  }
  return parts;
}

/** A number written by the number codes of one section (`x` is not negative). */
function numberSection(
  tokens: readonly Token[],
  x: number,
  locale: TextLocale | undefined
): string[] | Unsupported {
  const first = tokens.findIndex((t) => t.k === 'digit');
  const expAt = tokens.findIndex((t) => t.k === 'exp');
  let last = -1;
  for (let i = tokens.length - 1; i >= 0; i -= 1) {
    if (tokens[i]!.k === 'digit') {
      last = i;
      break;
    }
  }
  if (tokens.some((t) => t.k === 'at')) return refuse();
  const prefix: string[] = [];
  const suffix: string[] = [];
  let percent = 0;
  const outside = (t: Token, into: string[]) => {
    if (t.k === 'lit') into.push(t.text);
    else if (t.k === 'percent') {
      percent += 1;
      into.push('%');
    } else return false;
    return true;
  };
  if (first < 0) {
    // Literals and percent signs only, such as "-" or "\"x\"".
    for (const t of tokens) if (!outside(t, prefix)) return refuse();
    return prefix;
  }
  for (let i = 0; i < first; i += 1) if (!outside(tokens[i]!, prefix)) return refuse();
  // The run from the first to the last placeholder: digits, one point, commas, one exponent.
  let intPart = '';
  let fracPart = '';
  let expPart = '';
  let point = false;
  let grouping = false;
  let scale = 0;
  let trailingCommas = 0;
  for (let i = first; i <= last; i += 1) {
    const t = tokens[i]!;
    const afterExp = expAt >= 0 && i > expAt;
    if (t.k === 'digit') {
      const ch = t.zero ? '0' : '#';
      if (afterExp) expPart += ch;
      else if (point) fracPart += ch;
      else {
        if (trailingCommas > 0) grouping = true;
        trailingCommas = 0;
        intPart += ch;
      }
    } else if (t.k === 'point' && !point && !afterExp) point = true;
    else if (t.k === 'comma' && !point && !afterExp) trailingCommas += 1;
    else if (t.k === 'exp' && i === expAt) continue;
    else return refuse();
  }
  for (let i = last + 1; i < tokens.length; i += 1) {
    const t = tokens[i]!;
    if (t.k === 'comma' && suffix.length === 0) scale += 1;
    else if (t.k === 'point' && !point && suffix.length === 0) point = true;
    else if (!outside(t, suffix)) return refuse();
  }
  scale += trailingCommas;
  if (fracPart.length > MAX_PLACES) return refuse();
  if ((point || grouping) && !locale) return textLocale();
  const decimal = locale?.decimal ?? '.';
  const value = x * 100 ** percent;
  if (!Number.isFinite(value)) return refuse();
  if (expAt >= 0) {
    // One `0` before the point, as `0.00E+00` in `fixtures/number-formats.pdf`. Other integer
    // parts are not calculated.
    if (scale > 0 || grouping || intPart !== '0' || expPart.includes('#')) return refuse();
    if (expPart.length === 0 || expPart.length > 3 || fracPart.includes('#')) return refuse();
    const exp = tokens[expAt] as Extract<Token, { k: 'exp' }>;
    return [
      ...prefix,
      scientific(value, fracPart.length, point, decimal, exp, expPart.length),
      ...suffix,
    ];
  }
  const d = decimalDigits(value / 1000 ** scale, fracPart.length);
  if (d.whole.length > 16) return refuse();
  let whole = d.whole;
  const minWhole = [...intPart].filter((ch) => ch === '0').length;
  if (whole === '0' && minWhole === 0) whole = '';
  whole = whole.padStart(minWhole, '0');
  if (grouping) whole = grouped(whole, locale!.group);
  let fraction = d.fraction;
  for (let i = fracPart.length - 1; i >= 0 && fracPart[i] === '#' && fraction[i] === '0'; i -= 1)
    fraction = fraction.slice(0, i);
  return [...prefix, whole, point ? decimal + fraction : '', ...suffix];
}

/** The mantissa, `E`, and exponent of a scientific code with one digit before the point. */
function scientific(
  x: number,
  frac: number,
  point: boolean,
  decimal: string,
  exp: { e: string; plus: boolean },
  expDigits: number
): string {
  let power = 0;
  let mantissa = decimalDigits(0, frac);
  if (x !== 0) {
    // x = m × 10^power with 1 ≤ m < 10 at 15 significant digits; a carry of the rounding, as
    // 9.96 at one place, gives 10.0 and moves to 1.0 with the next power.
    const [m, p] = x.toExponential(14).split('e') as [string, string];
    power = Number(p);
    mantissa = decimalDigits(Number(m), frac);
    if (mantissa.whole.length > 1) {
      power += 1;
      mantissa = decimalDigits(Number(m) / 10, frac);
    }
  }
  const sign = power < 0 ? '-' : exp.plus ? '+' : '';
  const digits = String(Math.abs(power)).padStart(expDigits, '0');
  return mantissa.whole + (point ? decimal + mantissa.fraction : '') + exp.e + sign + digits;
}

/** The last serial date-time of each date system (18.17.4.1), below the next day. */
const LIMIT: Readonly<Record<DateSystem, number>> = { '1900': 2958466, '1904': 2957004 };
/** The base of each date system (18.17.4.1) as a time value of ECMA-262. */
const BASE: Readonly<Record<DateSystem, number>> = {
  '1900': Date.UTC(1899, 11, 30),
  '1904': Date.UTC(1904, 0, 1),
};

/** A serial date-time written by the date and time codes of one section. */
function dateSection(
  tokens: readonly Token[],
  x: number,
  system: DateSystem | undefined
): string[] | Unsupported {
  const dates = tokens.flatMap((t, i) => (t.k === 'date' ? [i] : []));
  // `m` is a minute right after an hour code or right before a second code (18.8.31).
  const minute = new Set<number>();
  for (const [n, i] of dates.entries()) {
    const t = tokens[i] as Extract<Token, { k: 'date' }>;
    if (t.code !== 'm') continue;
    const before = n > 0 ? (tokens[dates[n - 1]!] as Extract<Token, { k: 'date' }>) : undefined;
    const after = tokens[dates[n + 1] ?? -1] as Extract<Token, { k: 'date' }> | undefined;
    if (before?.code === 'h' || after?.code === 's') minute.add(i);
  }
  const needsDate = dates.some((i) => {
    const t = tokens[i] as Extract<Token, { k: 'date' }>;
    return t.code === 'y' || t.code === 'd' || (t.code === 'm' && !minute.has(i));
  });
  if (x < 0) return refuse();
  if (needsDate && !system) return refuse();
  // Past the last day of the date system, or of either system when the caller gives none.
  if (x >= LIMIT[system ?? '1904']) return refuse();
  let days = Math.floor(x);
  const seconds = (x - days) * 86400;
  // TIME adds a fraction of a day to a serial date (18.17.4.3,
  // 18.17.7.323). Near the final day, adjacent doubles differ by about
  // 40 microseconds. So a serial that a whole second recomposes at the
  // same day is that second, also in a section that shows no seconds.
  // The half second rounds from 15 significant digits, for that reason.
  const nearest = Math.round(Number((x * 86400).toPrecision(15))) - days * 86400;
  const exact = days + nearest / 86400 === x || Math.abs(seconds - nearest) <= 1e-6;
  const shown = dates.some((i) => (tokens[i] as Extract<Token, { k: 'date' }>).code === 's');
  let whole = exact || shown ? nearest : Math.floor(seconds);
  if (whole === 86400) {
    if (!exact && needsDate) return refuse();
    days += 1;
    whole = 0;
  }
  if (needsDate && system === '1900' && days < 61) return refuse();
  const date = new Date((system ? BASE[system] : 0) + days * 86400000);
  const two = (n: number) => String(n).padStart(2, '0');
  const parts: string[] = [];
  for (const [i, t] of tokens.entries()) {
    if (t.k === 'lit') {
      parts.push(t.text);
      continue;
    }
    if (t.k !== 'date') return refuse();
    const one = t.size === 1;
    if (t.code === 'y') {
      if (t.size > 4) return refuse();
      const y = date.getUTCFullYear();
      parts.push(t.size <= 2 ? two(y % 100) : String(y).padStart(4, '0'));
    } else if (t.code === 'm' && minute.has(i)) {
      if (t.size > 2) return refuse();
      const m = Math.floor(whole / 60) % 60;
      parts.push(one ? String(m) : two(m));
    } else if (t.size > 2) return refuse();
    else if (t.code === 'm') {
      const m = date.getUTCMonth() + 1;
      parts.push(one ? String(m) : two(m));
    } else if (t.code === 'd') {
      const d = date.getUTCDate();
      parts.push(one ? String(d) : two(d));
    } else if (t.code === 'h') {
      const h = Math.floor(whole / 3600);
      parts.push(one ? String(h) : two(h));
    } else {
      const s = whole % 60;
      parts.push(one ? String(s) : two(s));
    }
  }
  return parts;
}

/**
 * The number or the serial date-time that a text value names, the text itself when it names
 * neither in any locale, or the value that stops the call. Each pass reads each code unit once.
 */
function readText(
  text: string,
  locale: TextLocale | undefined,
  system: DateSystem | undefined,
  counter: RunCounter
): number | string | Stop {
  counter.step(text.length);
  // A number and a date hold a digit in every locale and script.
  if (!/\p{N}/u.test(text)) return text;
  counter.step(text.length);
  const serial = isoSerial(text, system);
  if (serial !== undefined) return serial === 'none' ? refuse() : serial;
  const n = numberOfText(spacesOff(text), locale, counter, NOT);
  if (n !== undefined) return n;
  return locale ? textLocale() : unsupported('text-conversion');
}

/** TEXT with the locale and the date system of the caller. */
export function textEntry(
  locale: TextLocale | undefined,
  system: DateSystem | undefined
): FunctionEntry {
  return eager(2, 2, ONE, (args, context): StackValue => {
    const counter: RunCounter = context.counter;
    const values = ones(args);
    const stop = stopOf(values);
    if (stop) return stop;
    const format = textOf(values[1]!, counter);
    if (typeof format !== 'string') return format;
    counter.step(format.length);
    const value = values[0]!;
    let x: number;
    let text: string | undefined;
    if (value?.kind === 'string') {
      const read = readText(value.text, locale, system, counter);
      if (typeof read === 'object') return read;
      text = typeof read === 'string' ? read : undefined;
      x = typeof read === 'number' ? read : 0;
    } else {
      // A number, a logical value (1 or 0), or an empty value (0): design D3.
      const n = numberOf(value!, counter);
      if (typeof n !== 'number') return n;
      x = n;
    }
    const sections = sectionsOf(format);
    if (!Array.isArray(sections)) return sections;
    if (text !== undefined) {
      // The text section is the last section (18.8.31): the fourth, or the one section when it
      // holds `@`. A `@` in another section has no stated role.
      const parsed: Token[][] = [];
      for (const section of sections) {
        const tokens = tokensOf(section);
        if (!Array.isArray(tokens)) return tokens;
        parsed.push(tokens);
      }
      const hasAt = parsed.map((tokens) => tokens.some((t) => t.k === 'at'));
      const at = parsed.length === 4 ? 3 : parsed.length === 1 && hasAt[0] ? 0 : -1;
      if (at < 0 && hasAt.some(Boolean)) return refuse();
      if (at < 0) return writtenBy(NOT, [text], counter);
      const parts = textSection(parsed[at]!, text);
      return Array.isArray(parts) ? writtenBy(NOT, parts, counter) : parts;
    }
    if (sections.some(conditional)) return refuse();
    const negative = x < 0;
    const own = negative ? sections.length >= 2 : x === 0 && sections.length >= 3;
    const index = negative && own ? 1 : x === 0 && own ? 2 : 0;
    const tokens = tokensOf(sections[index]!);
    if (!Array.isArray(tokens)) return tokens;
    if (tokens.length === 0) return refuse();
    const isDate = tokens.some((t) => t.k === 'date');
    if (isDate && tokens.some((t) => t.k !== 'date' && t.k !== 'lit')) return refuse();
    if (isDate && negative && !own) return refuse();
    const magnitude = Math.abs(x);
    const parts = isDate
      ? dateSection(tokens, magnitude, system)
      : numberSection(tokens, magnitude, locale);
    if (!Array.isArray(parts)) return parts;
    if (negative && !own) {
      // One section: the sign comes first, unless the magnitude writes as zero.
      if (!/[1-9]/.test(parts.join(''))) return refuse();
      return writtenBy(NOT, ['-', ...parts], counter);
    }
    return writtenBy(NOT, parts, counter);
  });
}
