// The typed number forms of the cell editor, DOM-free: text such as `12%`, `$5.50`,
// `1,234.5`, `1 1/2`, `2026-11-12`, or `13:45` read as a number and the number format of its
// form (ECMA-376 Part 1, 18.8.30), and the inverse: the edit text of a stored number with a
// date, time, or percent format, in a form that reads back to the same value.
//
// Each function takes time linear in its input: a typed text of at most `MAX_ENTRY_LENGTH`
// characters, a format code, or the text of one number. The readers of typed text use no regular
// expression. No count from the input bounds a loop.

import {
  builtinFormatCode,
  dateToSerial,
  parseDouble,
  serialToDate,
  type NumberLocale,
} from '../cascade/index.ts';
import { numericDateOrder, type NumericDateOrder } from '../cascade/number-format/date-order.ts';
import { dateSectionOf, showsAsNumber } from '../cascade/number-format/format.ts';
import type { Section } from '../store/number-format/parse.ts';
import type { FormatPatch } from '../store/index.ts';

/** The longest text that reads as a typed number form. Longer text stays a string. */
export const MAX_ENTRY_LENGTH = 64;

/**
 * How typed text reads: the workbook's date system and the year of a date typed with no year.
 *
 * @public
 */
export interface CellEntryOptions {
  /**
   * True when the workbook uses the 1904 date system (`x:workbookPr/@date1904`, Part 1,
   * 18.17.4.1). False when absent.
   */
  readonly date1904?: boolean;
  /**
   * The year of a date typed with no year, such as `3/15`. The year of the host clock when
   * absent. A value that is not an integer, or a year that the date system cannot hold, leaves
   * such a date as text.
   */
  readonly year?: number;
}

/** The entry options of a cell: also the number format code that the workbook gives it. */
export interface CellReadOptions extends CellEntryOptions {
  /**
   * The code of the cell's `x:numFmt` (ECMA-376 Part 1, 18.8.30). Absent for a built-in id with
   * no `x:numFmt`: the UI language can change the code of such an id, so the locale orders it.
   */
  readonly formatCode?: string | undefined;
}

/** The currency symbols that a typed amount can carry, before or after the number. */
const CURRENCY_SYMBOLS = ['$', '€', '£', '¥'] as const;

/** A number format of a patch: a built-in id or a custom code. */
export type NumberFormatRef = NonNullable<FormatPatch['numberFormat']>;

/** A typed number form: the value, and the format that the form implies. */
export interface NumberForm {
  readonly value: number;
  readonly format?: NumberFormatRef;
}

/** Built-in format ids of ECMA-376 Part 1, 18.8.30. */
const FMT = {
  grouped: 3,
  grouped2: 4,
  percent: 9,
  percent2: 10,
  fraction1: 12,
  fraction2: 13,
  date: 14,
  dayMonth: 16,
  time12: 18,
  time12s: 19,
  time: 20,
  times: 21,
  dateTime: 22,
  elapsedSeconds: 46,
} as const;

/**
 * A typed number form, or undefined for text that is no number form or is longer than
 * `MAX_ENTRY_LENGTH`. A plain decimal is not a form here: the caller reads it first.
 */
export function readNumberForm(
  text: string,
  locale: NumberLocale,
  options: CellReadOptions = {}
): NumberForm | undefined {
  if (text.length > MAX_ENTRY_LENGTH) return undefined;
  const form = readFormOf(text, locale, options);
  return form && Number.isFinite(form.value) ? form : undefined;
}

function readFormOf(
  text: string,
  locale: NumberLocale,
  options: CellReadOptions
): NumberForm | undefined {
  return readAmount(text, locale) ?? readFraction(text) ?? readDateTime(text, locale, options);
}

const isDigitCode = (c: number): boolean => c >= 48 && c <= 57;

/** The text with the locale decimal separator as `.`, or undefined when it holds a `.`. */
export function swapDecimal(text: string, decimal: string): string | undefined {
  if (decimal === '.') return text;
  if (text.includes('.')) return undefined;
  return text.split(decimal).join('.');
}

/** Whether `text` is one or more ASCII digits. */
function allDigits(text: string): boolean {
  if (text.length === 0) return false;
  for (let i = 0; i < text.length; i += 1) if (!isDigitCode(text.charCodeAt(i))) return false;
  return true;
}

/** The spaces that can stand between a number and a currency symbol. */
const isSpace = (ch: string | undefined): boolean =>
  ch === ' ' || ch === '\u00a0' || ch === '\u202f';

/**
 * A number with a sign or parentheses, a currency symbol, a percent sign, or group separators.
 * A form that has none of these is a plain number, which `parseDouble` reads.
 */
function readAmount(text: string, locale: NumberLocale): NumberForm | undefined {
  let s = text;
  let negative = false;
  if (s.startsWith('(') && s.endsWith(')') && s.length > 2) {
    negative = true;
    s = s.slice(1, -1);
  } else if (s.startsWith('-')) {
    negative = true;
    s = s.slice(1);
  }
  let currency: string | undefined;
  let after = false;
  for (const sym of CURRENCY_SYMBOLS) {
    if (s.startsWith(sym)) {
      currency = sym;
      s = s.slice(sym.length);
      break;
    }
    if (s.endsWith(sym)) {
      currency = sym;
      after = true;
      s = s.slice(0, -sym.length);
      if (isSpace(s[s.length - 1])) s = s.slice(0, -1);
      break;
    }
  }
  // A sign after a leading currency symbol: `$-5`.
  if (currency !== undefined && !after && !negative && s.startsWith('-')) {
    negative = true;
    s = s.slice(1);
  }
  const percent = currency === undefined && s.endsWith('%');
  if (percent) s = s.slice(0, -1);
  const core = readGrouped(s, locale);
  if (!core) return undefined;
  const marked = negative || currency !== undefined || percent || core.grouped;
  if (!marked) return undefined;
  const sign = negative ? -1 : 1;
  if (percent)
    return {
      // The decimal point moves in the text, so `1.1%` is the double nearest to 0.011: a
      // division of the parsed double by 100 can give 0.011000000000000001.
      value: Number(`${negative ? '-' : ''}${core.text}e-2`),
      format: { id: core.decimals ? FMT.percent2 : FMT.percent },
    };
  if (currency !== undefined) {
    const digits = core.decimals ? '#,##0.00' : '#,##0';
    const code = after ? `${digits} "${currency}"` : `"${currency}"${digits}`;
    return { value: sign * core.value, format: { code } };
  }
  if (core.grouped)
    return {
      value: sign * core.value,
      format: { id: core.decimals ? FMT.grouped2 : FMT.grouped },
    };
  return { value: sign * core.value };
}

/**
 * Digits with optional group separators and an optional decimal part, in the locale's
 * separators: `1,234.5`, `1234`, `.5`. A group after the first holds exactly three digits.
 */
export function readGrouped(
  text: string,
  locale: NumberLocale
): { value: number; text: string; grouped: boolean; decimals: boolean } | undefined {
  const { decimal, group } = locale;
  const at = text.indexOf(decimal);
  const whole = at < 0 ? text : text.slice(0, at);
  const frac = at < 0 ? '' : text.slice(at + decimal.length);
  if (at >= 0 && !allDigits(frac)) return undefined;
  let digits = whole;
  let grouped = false;
  if (group !== decimal && group.length > 0 && whole.includes(group)) {
    const parts = whole.split(group);
    const first = parts[0]!;
    // A first group that starts with `0` (`0,123`) is no grouped number: it can be a decimal
    // in another locale.
    if (first.length < 1 || first.length > 3 || !allDigits(first) || first.startsWith('0'))
      return undefined;
    for (let i = 1; i < parts.length; i += 1)
      if (parts[i]!.length !== 3 || !allDigits(parts[i]!)) return undefined;
    digits = parts.join('');
    grouped = true;
  }
  if (digits.length > 0 && !allDigits(digits)) return undefined;
  if (digits.length === 0 && frac.length === 0) return undefined;
  const plain = `${digits || '0'}${frac ? `.${frac}` : ''}`;
  const value = parseDouble(plain);
  return value === undefined
    ? undefined
    : { value, text: plain, grouped, decimals: frac.length > 0 };
}

/**
 * A fraction with a whole part, as format 12 or 13 shows it: `1 1/2`, `-0 3/16`. A fraction
 * with no whole part (`1/2`) reads as a date, as the locale orders it.
 */
function readFraction(text: string): NumberForm | undefined {
  const negative = text.startsWith('-');
  const s = negative ? text.slice(1) : text;
  const space = s.indexOf(' ');
  const slash = s.indexOf('/');
  if (space < 1 || slash < space) return undefined;
  const whole = s.slice(0, space);
  // Format 13 pads the numerator with spaces (`1  1/16`), so more than one space can come here.
  let start = space + 1;
  while (s[start] === ' ') start += 1;
  const num = s.slice(start, slash);
  const den = s.slice(slash + 1);
  if (!allDigits(whole) || !allDigits(num) || !allDigits(den) || den.length > 2) return undefined;
  const d = Number(den);
  // A proper fraction only, as format 12 or 13 writes it: `1 5/2` is not read.
  if (Number(num) >= d) return undefined;
  const value = Number(whole) + Number(num) / d;
  if (!Number.isFinite(value)) return undefined;
  return {
    value: negative ? -value : value,
    format: { id: den.length === 1 ? FMT.fraction1 : FMT.fraction2 },
  };
}

/**
 * A time as a fraction of a day, and whether it has seconds, a 12-hour clock, or more than 23
 * hours (an elapsed time, such as `36:00`).
 */
interface TypedTime {
  readonly fraction: number;
  readonly seconds: boolean;
  readonly twelve: boolean;
  readonly elapsed: boolean;
}

/**
 * `H:MM`, `H:MM:SS`, each with an optional `AM` or `PM`, with or without a space before it.
 * Without `AM` or `PM`, the hours can be 24 to 9999: an elapsed time.
 */
function readTime(text: string): TypedTime | undefined {
  let s = text;
  let twelve = false;
  let pm = false;
  const tail = s.slice(-2).toUpperCase();
  if (tail === 'AM' || tail === 'PM') {
    twelve = true;
    pm = tail === 'PM';
    s = s.slice(0, -2);
    if (s.endsWith(' ')) s = s.slice(0, -1);
  }
  const parts = s.split(':');
  if (parts.length < 2 || parts.length > 3) return undefined;
  const [h, m, sec] = parts;
  if (!allDigits(h!) || h!.length > 4 || !allDigits(m!) || m!.length !== 2) return undefined;
  if (sec !== undefined && (!allDigits(sec) || sec.length !== 2)) return undefined;
  let hours = Number(h);
  const minutes = Number(m);
  const seconds = sec === undefined ? 0 : Number(sec);
  if (minutes > 59 || seconds > 59) return undefined;
  if (twelve) {
    if (hours < 1 || hours > 12) return undefined;
    hours = (hours % 12) + (pm ? 12 : 0);
  }
  return {
    fraction: (hours * 3600 + minutes * 60 + seconds) / 86400,
    seconds: sec !== undefined,
    twelve,
    elapsed: hours > 23,
  };
}

/** A calendar date as its parts. */
interface TypedDate {
  readonly year: number;
  readonly month: number;
  readonly day: number;
  /** Whether the text gave the year. */
  readonly withYear: boolean;
}

/**
 * How the locale's short date (built-in format 14) orders and separates its parts, or
 * undefined when that code is not a plain date (`plainSeparator`) that `readDate` reads back.
 */
function dateShape(locale: NumberLocale): CodeShape | undefined {
  const code = builtinFormatCode(FMT.date, locale);
  if (code === undefined || !plainSeparator(withoutTags(code))) return undefined;
  const shape = codeShape(code);
  return shape.order.length === 3 ? shape : undefined;
}

/**
 * The order of the numbers of a typed date, from the first of these that states one:
 *
 * 1. The number format code of the cell (`formatCode`), so a date reads as the cell shows it.
 * 2. The short date of the locale (`dateShape`).
 *
 * A `.` between the numbers reads only through a source that uses `.` itself, so `05.12.2026`
 * in an `mm/dd/yyyy` cell takes the order of a locale with `dd.mm.yyyy`. The numbers never
 * select the order: a date that is not valid in it stays text, and no other order is tried.
 */
function entryOrder(
  parts: readonly string[],
  sep: string,
  locale: NumberLocale,
  formatCode: string | undefined
): string | undefined {
  const cell = formatCode === undefined ? undefined : numericDateOrder(formatCode);
  if (cell && ordersEntry(cell, parts, sep))
    return cell.order.includes('y') ? cell.order : `${cell.order}y`;
  const shape = dateShape(locale);
  return shape && (sep !== '.' || shape.dot) ? shape.order : undefined;
}

/**
 * Whether the order of a cell format applies to an entry of this form. A format with the year
 * first says nothing about `05/12/2026` or `05/12`, and `yyyy` says nothing about `05/12/26`.
 */
function ordersEntry(cell: NumericDateOrder, parts: readonly string[], sep: string): boolean {
  if (sep === '.' && !cell.dot) return false;
  const yearFirst = cell.order.startsWith('y');
  if (parts.length === 2) return !yearFirst;
  const long = parts.findIndex((p) => p.length > 2);
  if (long < 0) return !yearFirst || cell.shortYear;
  return long === (cell.order.includes('y') ? cell.order.indexOf('y') : 2);
}

/**
 * A date: ISO 8601 `YYYY-MM-DD` (also with `/`), or two or three numbers in the order of the
 * cell format or the locale (`entryOrder`), separated by `/` or `-`, or by `.` (only with a
 * year). A two-digit year from 00 to 29 is in the 2000s, from 30 to 99 in the 1900s.
 */
function readDate(
  text: string,
  locale: NumberLocale,
  year: number,
  formatCode: string | undefined
): TypedDate | undefined {
  let sep: string | undefined;
  for (const ch of ['/', '-', '.'])
    if (text.includes(ch)) {
      if (sep !== undefined) return undefined;
      sep = ch;
    }
  if (sep === undefined) return undefined;
  const parts = text.split(sep);
  if (parts.length < 2 || parts.length > 3) return undefined;
  if (!parts.every((p) => allDigits(p) && p.length <= 4)) return undefined;
  if (parts.length === 3 && parts[0]!.length === 4 && sep !== '.') {
    if (parts[1]!.length > 2 || parts[2]!.length > 2) return undefined;
    return {
      year: Number(parts[0]),
      month: Number(parts[1]),
      day: Number(parts[2]),
      withYear: true,
    };
  }
  const order = entryOrder(parts, sep, locale, formatCode);
  if (order === undefined) return undefined;
  if (parts.length === 2) {
    if (sep === '.') return undefined;
    const dm = order.replace('y', '');
    if (parts.some((p) => p.length > 2)) return undefined;
    const [a, b] = [Number(parts[0]), Number(parts[1])];
    return dm === 'dm'
      ? { year, month: b, day: a, withYear: false }
      : { year, month: a, day: b, withYear: false };
  }
  const by: Record<string, string> = {};
  for (let i = 0; i < 3; i += 1) by[order[i]!] = parts[i]!;
  const y = by.y!;
  if (by.d!.length > 2 || by.m!.length > 2 || (y.length !== 2 && y.length !== 4)) return undefined;
  const yy = Number(y);
  return {
    year: y.length === 4 ? yy : yy < 30 ? 2000 + yy : 1900 + yy,
    month: Number(by.m),
    day: Number(by.d),
    withYear: true,
  };
}

/** A date, a time, or a date and a time separated by one space. */
function readDateTime(
  text: string,
  locale: NumberLocale,
  options: CellReadOptions
): NumberForm | undefined {
  const time = readTime(text);
  // An elapsed time with no seconds keeps the form it is typed in: `[h]:mm`, which no built-in
  // format of Part 1, 18.8.30 is.
  if (time?.elapsed && !time.seconds) return { value: time.fraction, format: { code: '[h]:mm' } };
  if (time)
    return {
      value: time.fraction,
      format: {
        id: time.elapsed
          ? FMT.elapsedSeconds
          : time.twelve
            ? time.seconds
              ? FMT.time12s
              : FMT.time12
            : time.seconds
              ? FMT.times
              : FMT.time,
      },
    };
  const space = text.indexOf(' ');
  const datePart = space < 0 ? text : text.slice(0, space);
  const timePart = space < 0 ? undefined : readTime(text.slice(space + 1));
  if (space >= 0 && (!timePart || timePart.elapsed)) return undefined;
  const year = options.year ?? new Date().getFullYear();
  const date = readDate(datePart, locale, year, options.formatCode);
  if (!date) return undefined;
  const serial = dateToSerial(isoDate(date.year, date.month, date.day), options.date1904 === true);
  if (serial === undefined) return undefined;
  if (timePart)
    return { value: serial + timePart.fraction, format: dateTimeFormat(locale, timePart) };
  // With no date order in the locale, only ISO 8601 reads back as a date.
  if (!dateShape(locale)) return { value: serial, format: { code: 'yyyy-mm-dd' } };
  return { value: serial, format: { id: date.withYear ? FMT.date : FMT.dayMonth } };
}

/**
 * The format of a date and a time, in a form that the locale reads back. Built-in format 22
 * when it is a plain date (day, month, and year with one separator, in the order of the short
 * date, format 14) and one clock (` h:mm` or ` hh:mm`), for a 24-hour time with no seconds.
 * Typed seconds add `:ss` to that code, and a 12-hour time takes its date and the typed clock,
 * so the cell looks as format 22 shows it. Otherwise the short date code and the typed clock, or
 * `yyyy-mm-dd` and the clock when the locale has no date order.
 */
function dateTimeFormat(locale: NumberLocale, time: TypedTime): NumberFormatRef {
  const clock = `${time.seconds ? 'h:mm:ss' : 'h:mm'}${time.twelve ? ' AM/PM' : ''}`;
  const shape = dateShape(locale);
  // With no date order in the locale, only ISO 8601 reads back as a date.
  if (!shape) return { code: `yyyy-mm-dd ${clock}` };
  const code22 = builtinFormatCode(FMT.dateTime, locale);
  const lower = code22?.toLowerCase();
  const tail = lower && CLOCK_TAILS.find((t) => lower.endsWith(t));
  const date = tail ? code22!.slice(0, -tail.length) : undefined;
  if (date !== undefined && plainDate(date, shape)) {
    if (!time.twelve && !time.seconds) return { id: FMT.dateTime };
    if (time.twelve) return { code: `${date} ${clock}` };
    // The seconds follow the minutes of format 22, also before its AM/PM.
    const at = code22!.length - tail!.length + tail!.indexOf(':mm') + 3;
    return { code: `${code22!.slice(0, at)}:ss${code22!.slice(at)}` };
  }
  return { code: `${builtinFormatCode(FMT.date, locale)!} ${clock}` };
}

/**
 * A code with no leading locale tags (`[$-409]`, `[$-x-sysdate]`), which show nothing. Another
 * tag, such as an elapsed time (`[h]`), stays, so the code is not a plain date.
 */
function withoutTags(code: string): string {
  let at = 0;
  while (code[at] === '[' && code[at + 1] === '$') {
    const end = code.indexOf(']', at);
    if (end < 0) return code;
    at = end + 1;
  }
  return code.slice(at);
}

/** The clocks that can end format 22, in lower case: one clock, also on a 12-hour clock. */
const CLOCK_TAILS = [' hh:mm am/pm', ' h:mm am/pm', ' hh:mm', ' h:mm'];

/** The tokens of a plain date code. */
const DATE_TOKENS = new Set(['d', 'dd', 'm', 'mm', 'yy', 'yyyy']);

/**
 * The separator of a plain date code: three day, month, or year tokens (`dd/mm/yyyy`) with one
 * separator, `/`, `.`, or `-`. Undefined for any other code.
 */
function plainSeparator(code: string): string | undefined {
  let sep: string | undefined;
  for (const ch of code) {
    if (ch !== 'd' && ch !== 'm' && ch !== 'y') {
      sep = ch;
      break;
    }
  }
  if (sep !== '/' && sep !== '.' && sep !== '-') return undefined;
  const parts = code.split(sep);
  return parts.length === 3 && parts.every((part) => DATE_TOKENS.has(part)) ? sep : undefined;
}

/**
 * Whether a date code reads back in the locale: three plain tokens in the order of the short
 * date, with `/` or `-`, or `.` when the short date uses `.` (`readDate`).
 */
function plainDate(code: string, shape: CodeShape): boolean {
  const sep = plainSeparator(withoutTags(code));
  if (!sep || (sep === '.' && !shape.dot)) return false;
  return codeShape(code).order === shape.order;
}

// ------------------------------------------------------------------ edit text

/**
 * The text that the cell editor shows for a stored number, in a form that `readNumberForm`
 * reads back to the same value. A date format gives an ISO 8601 date, a time on a 24-hour
 * clock, or both (`2026-11-12 18:00`); an elapsed-time format (`[h]:mm`) gives the hours
 * (`36:00`); a format with `%` gives a percent (`12%`). The form rounds what the cell does not
 * show: a time to whole seconds, a percent to 15 significant digits. It must read back to the
 * value within that rounding, else the text is the number with the locale decimal separator:
 * serial 60 of the 1900 system, a value past 9999-12-31, or a value with a fraction of a second
 * in a format that shows it (`mm:ss.0`). The editor writes nothing for an unchanged edit text,
 * so the rounding changes no value. A date or a time follows the section of the code that shows
 * the value (`dateSectionOf`). A percent follows the first section, as for a positive value.
 */
export function numberEditText(
  value: number,
  code: string,
  locale: NumberLocale,
  date1904: boolean
): string {
  return editForm(value, code, locale, date1904) ?? String(value).replace('.', locale.decimal);
}

/**
 * The date, time, or percent form of `numberEditText`, or undefined for the plain number. For a
 * copy (`hours`), a format that shows only a clock gives a value of a day or more in hours too.
 */
function editForm(
  value: number,
  code: string,
  locale: NumberLocale,
  date1904: boolean,
  hours = false
): string | undefined {
  const date = dateSectionOf(value, code, true);
  const percent = date === undefined && codeShape(code).percent;
  // A format that shows fractions of a second (`mm:ss.0`) shows more than whole seconds: when
  // the shown fraction is not zero, no form reads back to it, so the text is the plain number.
  // The value rounds to the shown digits as the cell rounds it (`renderDate`).
  const unit = 10 ** (date?.subsec ?? 0);
  if (unit > 1 && Math.round(Number((value * 86400 * unit).toPrecision(15))) % unit !== 0)
    return undefined;
  const form = date
    ? isElapsed(date)
      ? elapsedText(value)
      : ((hours && isClock(date) ? elapsedText(value) : undefined) ??
        dateTimeText(value, date1904, !showsDay(date)))
    : percent
      ? `${String(Number((value * 100).toPrecision(15))).replace('.', locale.decimal)}%`
      : undefined;
  if (form === undefined) return undefined;
  const back = readNumberForm(form, locale, { date1904 });
  if (!back) return undefined;
  // Half a second for a time, else one unit in the 15th significant digit.
  const tolerance = percent ? Math.abs(value) * 1e-14 : 0.5 / 86400;
  return Math.abs(back.value - value) <= tolerance ? form : undefined;
}

/** Whether a date section shows an elapsed time: `[h]`, `[mm]`, or `[ss]`. */
const isElapsed = (s: Section): boolean => s.tokens.some((t) => t.kind === 'elapsed');

/** Whether a date section shows a day or a year, and not only a clock or a month. */
const showsDay = (s: Section): boolean =>
  s.tokens.some((t) => t.kind === 'date' && (t.part === 'd' || t.part === 'y'));

/** Whether a date section shows only a clock: no day, no month, and no year. */
const isClock = (s: Section): boolean =>
  !s.tokens.some((t) => t.kind === 'date' && (t.part === 'd' || t.part === 'm' || t.part === 'y'));

/** A locale whose short date states no order: only a date with a four-digit year first reads. */
const NO_DATE_ORDER: NumberLocale = { decimal: '.', group: ',', builtins: { 14: '' } };

/** Two locales that swap the separators, so one of them reads `1,125` as 1125 and one as 1.125. */
const SWAPPED: readonly NumberLocale[] = [
  { ...NO_DATE_ORDER, decimal: '.', group: ',' },
  { ...NO_DATE_ORDER, decimal: ',', group: '.' },
];

/**
 * Whether shown text reads as this value in the locale, and as no other number in a locale with
 * other separators. So `-$5.25`, `(5.0)`, and `1,234.50` do. `-1` for -1.125, `1,125`, and
 * `$-5 Shortage` do not.
 */
function readsAs(shown: string, value: number, locale: NumberLocale): boolean {
  const read = (l: NumberLocale): number | undefined =>
    parseDouble(swapDecimal(shown, l.decimal) ?? '') ?? readNumberForm(shown, l)?.value;
  return (
    read({ ...locale, builtins: NO_DATE_ORDER.builtins }) === value &&
    SWAPPED.every((other) => (read(other) ?? value) === value)
  );
}

/**
 * A number as plain text for another cell or editor: the exact value, with the decimal separator
 * of the locale. With three decimals, that separator can be the group separator of another
 * editor, which would read `-1,125` as -1125. So -1.125 gives `-1125E-3`, which has no separator
 * and reads to the same double in every number locale. The digits stay text, because more than
 * 15 digits can change in a conversion to a number.
 */
function exactText(value: number, locale: NumberLocale): string {
  const text = String(value);
  const [, sign, whole, decimals, exponent = '0'] =
    /^(-?)(\d+)\.(\d{3})(?:e([-+]\d+))?$/.exec(text) ?? [];
  if (whole === undefined) return text.replace('.', locale.decimal);
  return `${sign}${`${whole}${decimals}`.replace(/^0+/, '')}E${Number(exponent) - 3}`;
}

/**
 * The value of x:v (ST_Xstring, ECMA-376 Part 1, 18.3.1.96) can include whole days even if
 * x:numFmt (CT_NumFmt, 18.8.30) in x:numFmts (CT_NumFmts, 18.8.31) shows only a clock.
 * The plain text of a copied date or time: the shown text when it reads back to the same second
 * in every number locale and every cell, else the edit text (`numberEditText`): an ISO 8601 date,
 * a time, or both. The target of the paste is not known here: it can be a cell with another day
 * and month order (`entryOrder`), or an editor with another locale. So:
 *
 * - A date keeps its shown text only with a four-digit year first, such as `2026/12/5`. A day and
 *   a month with no year (`2-Jan`) never does.
 * - A time keeps its shown text when it reads as hours and minutes, such as `13:45`, `1:45 PM`, or
 *   `36:00`. The `05:30` of `mm:ss` reads as hours, so it gives `0:05:30`.
 * - A time or a date that the format does not show is part of the text, so a paste loses no data:
 *   `2026-12-05 18:00` for a cell that shows only the date, or only `18:00`.
 * - A time of day is a serial under 1 (ECMA-376 Part 1, 18.17.4.2). So a format with only a clock
 *   gives a value from 1 day to 10,000 hours in hours: `30:00` for 1.25. A date in the text would
 *   be another value in a workbook with the other date system. From 10,000 hours, which no time
 *   form reads, the text is the date and the time.
 * - A value with no such form, such as a shown fraction of a second, gives the number
 *   (`exactText`).
 *
 * The section that shows the value decides (`dateSectionOf`). A value that shows as `-` or as
 * nothing, such as a zero in `dd/mm/yyyy;;`, keeps its shown text, as it does with `0;;`.
 *
 * A number that a format with a date section shows as a number (`showsAsNumber`), and each negative
 * number, keeps its shown text only when that text reads as the same number (`readsAs`), as `(5.0)`
 * does. Else the text is the exact value, such as `-0.25` for `-6:00`.
 */
export function copiedDateText(
  shown: string,
  value: number,
  code: string,
  locale: NumberLocale,
  date1904: boolean
): string {
  if (showsAsNumber(value, code))
    return readsAs(shown, value, locale) ? shown : exactText(value, locale);
  if (!dateSectionOf(value, code, false)) return shown;
  const seconds = (serial: number): number => Math.round(serial * 86400);
  const back = readNumberForm(shown, NO_DATE_ORDER, { date1904 });
  if (back && seconds(back.value) === seconds(value)) return shown;
  return editForm(value, code, locale, date1904, true) ?? exactText(value, locale);
}

const pad2 = (n: number): string => String(n).padStart(2, '0');

/** A date as ISO 8601 `YYYY-MM-DD`. */
const isoDate = (year: number, month: number, day: number): string =>
  `${String(year).padStart(4, '0')}-${pad2(month)}-${pad2(day)}`;

/** Whole seconds as `H:MM` or `H:MM:SS`. */
function clockText(seconds: number): string {
  const h = Math.floor(seconds / 3600);
  const m = Math.floor(seconds / 60) % 60;
  const sec = seconds % 60;
  return `${h}:${pad2(m)}${sec ? `:${pad2(sec)}` : ''}`;
}

/**
 * A serial as `YYYY-MM-DD`, `H:MM[:SS]`, or both, or undefined outside the date range. A value
 * under 1 in a format with no day and no year (`timeOnly`) is a time of day.
 */
function dateTimeText(serial: number, date1904: boolean, timeOnly: boolean): string | undefined {
  if (!Number.isFinite(serial) || serial < 0) return undefined;
  // Round the whole value to seconds first, so a value just under midnight is the next day.
  const total = Math.round(serial * 86400);
  const day = Math.floor(total / 86400);
  const seconds = total - day * 86400;
  // A time format shows a value that rounds to a whole day as `0:00`; `24:00` reads back to it.
  if (timeOnly && total === 86400) return '24:00';
  const time = clockText(seconds);
  // Serial 0 is no date in the 1900 system (1900-01-00), so its edit text is a time. In the
  // 1904 system it is 1904-01-01, so only a time format shows it as a time.
  if (day === 0 && (!date1904 || timeOnly)) return time;
  const date = serialToDate(day, date1904);
  if (!date) return undefined;
  const text = isoDate(date.year, date.month, date.day);
  return seconds ? `${text} ${time}` : text;
}

/** An elapsed time as `H:MM[:SS]` with the whole hours, or undefined past 9999 hours. */
function elapsedText(value: number): string | undefined {
  if (!Number.isFinite(value) || value < 0) return undefined;
  const seconds = Math.round(value * 86400);
  return seconds < 10000 * 3600 ? clockText(seconds) : undefined;
}

/** What the first section of a number format code shows. */
interface CodeShape {
  /**
   * The day, month, and year letters in order of their first use, such as `mdy`. An `m` can
   * also be the minute of `h:mm`, so a caller reads only `d` and `y`, or the order of a date.
   */
  readonly order: string;
  /** Whether the section has a `.` as a literal, such as the separator of `dd.mm.yyyy`. */
  readonly dot: boolean;
  readonly percent: boolean;
}

/**
 * The shape of the first section of a code. Quoted text, bracketed sections (`[$-409]`), and
 * the character after `\`, `_` (a space of its width), or `*` (a fill) are literals: they name
 * no part. One pass over the code.
 */
function codeShape(code: string): CodeShape {
  let order = '';
  let dot = false;
  let percent = false;
  let quoted = false;
  let inBracket = false;
  let escaped = false;
  for (const ch of code.toLowerCase()) {
    if (escaped) escaped = false;
    else if (quoted) quoted = ch !== '"';
    else if (inBracket) inBracket = ch !== ']';
    else if (ch === ';') break;
    else if (ch === '"') quoted = true;
    else if (ch === '[') inBracket = true;
    else if (ch === '\\' || ch === '_' || ch === '*') escaped = true;
    else if (ch === '.') dot = true;
    else if (ch === '%') percent = true;
    else if ((ch === 'd' || ch === 'm' || ch === 'y') && !order.includes(ch)) order += ch;
  }
  return { order, dot, percent };
}
