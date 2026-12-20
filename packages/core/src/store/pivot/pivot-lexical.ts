// The lexical forms of the attribute values that the pivot reader reads (change
// `workbook-pivot-tables`, task 1.3). The schema types are W3C XML Schema types, whose
// `whiteSpace` facet is `collapse`: a value with spaces around it is valid, and so is a sign or
// leading zeros on an integer. The reader accepts each valid form, and gives undefined for every
// other value, so a damaged value is never read as a default.
//
// `ST_Xstring` (ECMA-376 Part 1, 22.9.2.19) escapes a character as `_xHHHH_`. A name or a string
// item is decoded once, here.
//
// Whitespace: `collapse` removes only the XML whitespace characters, space, tab, carriage return,
// and line feed. `String.prototype.trim` also removes other characters, such as the no-break
// space (U+00A0) and the narrow no-break space (U+202F), so it is never used here: a value padded
// with one of those is not in the lexical space, and reads as undefined.
//
// `xsd:ID` is an NCName after collapse. The relationship `Id` of the package (`CT_Relationship`,
// `opc-relationships.xsd`, ECMA-376 Part 2) has that type.

import { decodeXstring } from '../workbook/xstring.ts';
import { isNcName } from '../package/xml-names.ts';
import { MAX_COLS, MAX_ROWS } from '../cell-ref.ts';
import type { RangeBox } from '../store/clear-range.ts';
import { attr } from '../package/query.ts';
import type { Element } from '../package/tree.ts';

/** The value with the XML whitespace at its ends removed (the `collapse` facet, for a token). */
export function xmlTrim(raw: string): string;
export function xmlTrim(raw: string | undefined): string | undefined;
export function xmlTrim(raw: string | undefined): string | undefined {
  return raw?.replace(/^[ \t\r\n]+|[ \t\r\n]+$/g, '');
}

/**
 * The value of an `xsd:ID`, or undefined: the value after collapse, when it is an NCName. An
 * NCName holds no whitespace, so whitespace inside the value is never valid.
 */
export function xsId(raw: string | undefined): string | undefined {
  const t = xmlTrim(raw);
  return isNcName(t) ? t : undefined;
}

/** The largest `xsd:unsignedInt`. */
const UNSIGNED_INT_MAX = 4_294_967_295;
/** The bounds of `xsd:int`. */
const INT_MIN = -2_147_483_648;
const INT_MAX = 2_147_483_647;

/** The value of an `xsd:boolean`, or undefined. */
export function xsBoolean(raw: string | undefined): boolean | undefined {
  const t = xmlTrim(raw);
  if (t === '1' || t === 'true') return true;
  if (t === '0' || t === 'false') return false;
  return undefined;
}

/**
 * The value of an integer in the lexical form of `xsd:integer`: an optional sign, then digits.
 * Leading zeros are allowed. Undefined when the value is outside `min` and `max`.
 */
function xsInteger(raw: string | undefined, min: number, max: number): number | undefined {
  const t = xmlTrim(raw);
  if (!t) return undefined;
  let i = t[0] === '+' || t[0] === '-' ? 1 : 0;
  if (i === t.length) return undefined;
  while (i < t.length - 1 && t[i] === '0') i += 1;
  const digits = t.slice(i);
  // More than 10 significant digits is outside every type here.
  if (digits.length > 10 || !/^\d+$/.test(digits)) return undefined;
  const n = (t[0] === '-' ? -1 : 1) * Number(digits);
  return n >= min && n <= max ? n + 0 : undefined;
}

/** The value of an `xsd:unsignedInt`, or undefined. */
export const xsUnsignedInt = (raw: string | undefined): number | undefined =>
  xsInteger(raw, 0, UNSIGNED_INT_MAX);

/** The value of an `xsd:int`, or undefined. */
export const xsInt = (raw: string | undefined): number | undefined =>
  xsInteger(raw, INT_MIN, INT_MAX);

const DOUBLE = /^(?:[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?|-?INF|NaN)$/;

/** The value of an `xsd:double`, or undefined. */
export function xsDouble(raw: string | undefined): number | undefined {
  const t = xmlTrim(raw);
  if (t === undefined || !DOUBLE.test(t)) return undefined;
  if (t === 'INF') return Infinity;
  if (t === '-INF') return -Infinity;
  return Number(t);
}

const DATE_TIME =
  /^(-?)(\d{4,})-(\d\d)-(\d\d)T(\d\d):(\d\d):(\d\d)(\.\d+)?(Z|([+-])(\d\d):(\d\d))?$/;

/** The days of each month of a common year. */
const MONTH_DAYS = [31, 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];

/** A leap year of the proleptic Gregorian calendar, for the signed year of the value. */
const leap = (year: number) => (year % 4 === 0 && year % 100 !== 0) || year % 400 === 0;

/**
 * An `xsd:dateTime` in its collapsed form, or undefined. The value is not converted. `x:d/@v`
 * (`CT_DateTime`, ECMA-376 Part 1, 18.10.1.21) has the W3C XML Schema dateTime datatype:
 *
 * - the year has at least four digits, no leading zero past four, and is never `0000`;
 * - the day exists in its month, with February 29 in a leap year only;
 * - the hour is 00 to 23, or 24 with zero minutes and seconds (the first instant of the next day);
 * - the time zone is `Z` or an offset of at most 14 hours, and exactly `14:00` at 14 hours.
 */
export function xsDateTime(raw: string | undefined): string | undefined {
  const t = xmlTrim(raw);
  const m = t === undefined ? null : DATE_TIME.exec(t);
  if (!m || t === undefined) return undefined;
  const [, sign, y, mo, d, h, mi, sec, frac, zone, , zh, zm] = m;
  if (y!.length > 4 && y![0] === '0') return undefined;
  const year = Number(y) * (sign ? -1 : 1);
  if (year === 0 || !Number.isSafeInteger(year)) return undefined;
  const month = Number(mo);
  const day = Number(d);
  if (month < 1 || month > 12) return undefined;
  const days = month === 2 && leap(year) ? 29 : MONTH_DAYS[month - 1]!;
  if (day < 1 || day > days) return undefined;
  const [hour, minute, second] = [Number(h), Number(mi), Number(sec)];
  if (minute > 59 || second > 59) return undefined;
  if (hour > 24) return undefined;
  if (hour === 24 && (minute !== 0 || second !== 0 || /[1-9]/.test(frac ?? ''))) return undefined;
  if (zone !== undefined && zone !== 'Z') {
    const [oh, om] = [Number(zh), Number(zm)];
    if (om > 59 || oh > 14 || (oh === 14 && om !== 0)) return undefined;
  }
  return t;
}

const A1_CELL = /^\$?([A-Za-z]{1,3})\$?0*(\d{1,7})$/;

/** The 0-based cell of one A1 reference, or undefined. */
function a1Cell(raw: string): readonly [row: number, col: number] | undefined {
  const m = A1_CELL.exec(raw);
  if (!m) return undefined;
  let col = 0;
  for (const ch of m[1]!.toUpperCase()) col = col * 26 + (ch.charCodeAt(0) - 64);
  const row = Number(m[2]);
  return col >= 1 && col <= MAX_COLS && row >= 1 && row <= MAX_ROWS
    ? [row - 1, col - 1]
    : undefined;
}

/**
 * The bounds of an `ST_Ref` (ECMA-376 Part 1, 18.18.62) that names one cell or one range of the
 * sheet, or undefined. The type is an `xsd:string` with no lexical rule of its own, so the reader
 * takes every A1 spelling that another reader can take as the same range: `$` markers, letters in
 * either case, and leading zeros on a row. A location that loses its range loses the owner of
 * its cells, so the reader keeps the range wherever its cells are certain. Only XML whitespace at
 * the ends is removed. More than one `:`, or a cell outside the grid, gives undefined.
 */
export function a1Box(raw: string | undefined): RangeBox | undefined {
  if (raw === undefined) return undefined;
  const ends = xmlTrim(raw).split(':');
  if (ends.length > 2) return undefined;
  const a = a1Cell(ends[0]!);
  const b = ends.length === 2 ? a1Cell(ends[1]!) : a;
  if (!a || !b) return undefined;
  return [Math.min(a[0], b[0]), Math.min(a[1], b[1]), Math.max(a[0], b[0]), Math.max(a[1], b[1])];
}

/** An `ST_Xstring` attribute, decoded, or undefined. */
export function xstringAttr(el: Element | undefined, name: string): string | undefined {
  const raw = attr(el, name);
  return raw === undefined ? undefined : decodeXstring(raw);
}
