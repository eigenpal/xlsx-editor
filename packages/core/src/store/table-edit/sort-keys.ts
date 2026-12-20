// The keys of a table sort (change `workbook-table-editing`, task 2.2): the stored value of each
// key cell, read once before any record moves, and the order of two values. It reads and
// writes nothing else.
//
// The value of a cell is its stored value (`x:c`, `CT_Cell`, ECMA-376 Part 1, 18.3.1.4, with
// `@t` an `ST_CellType`, 18.18.11):
// - `n` (the default): the number of `x:v` (18.3.1.96), a finite `xsd:double`;
// - `s`: the text of the shared string item that `x:v` indexes (`x:si`, 18.4.8), its `x:t`
//   (18.4.12) and the `x:t` of each run (`x:r`, 18.4.4), without phonetic runs; `inlineStr`:
//   the same text of `x:is` (18.3.1.53). `ST_Xstring` escapes (22.9.2.19) are decoded;
// - `b`: a boolean, `e`: an error. A cell with no value, or no cell, is blank;
// - `d`: an ISO 8601 date, time of day, or date and time (18.17.4), as its serial date-time
//   (18.17.4.1): days from the base date of the date system of the workbook, 1899-12-30 or, with
//   `x:workbookPr/@date1904` (18.2.28), 1904-01-01, with the time as a fraction of a day. A time
//   of day alone is that fraction. The value then sorts as a number, so a date cell and a number
//   that is a serial date-time sort together (18.17.4: a calculation on a date acts on its serial
//   date-time). A value outside 0001-01-01 to 9999-12-31, an hour of 24, a time zone, or a form
//   that 18.17.4 does not give does not read.
// A key cell that holds a formula (`x:f`, 18.3.1.40) is refused: its stored result can be out of
// date, and core does not calculate (a stale key). So is any value that does not read.
//
// The order, ascending: numbers (and dates) by value, then text, then `FALSE` and `TRUE`, then errors. Text
// compares by UTF-16 code units, after each letter is lower case (`String.prototype.toLowerCase`
// with no locale) unless the key is case sensitive, so the order does not depend on the
// environment. Errors compare equal. Descending reverses this order. A blank value comes last in
// both directions. Two values that compare equal keep the order of their records (a stable
// sort), and the next key decides between them.

import { carriers } from './formula-carriers.ts';
import { readBoolean } from '../workbook/table-definition.ts';
import { xsDouble } from '../pivot/pivot-lexical.ts';
import { sharedStringOrder } from '../workbook/shared-string-order.ts';
import { xmlPartOf, type XlsxPackage } from '../package/package.ts';
import { attr, child, textOf } from '../package/query.ts';
import type { Element } from '../package/tree.ts';
import { cellMayHoldFormula } from '../workbook/cell-formula.ts';
import { sharedStringItems, type WorkbookIndex } from '../workbook/workbook-index.ts';
import { decodeXstring } from '../workbook/xstring.ts';
import { NS } from '../package/namespaces.ts';

/** The stored value of a key cell, as the sort compares it. */
export type SortValue =
  | { readonly kind: 'number'; readonly value: number }
  | { readonly kind: 'text'; readonly text: string }
  | { readonly kind: 'boolean'; readonly value: boolean }
  | { readonly kind: 'error' }
  | { readonly kind: 'blank' };

const BLANK: SortValue = { kind: 'blank' };

/** The text of a string item (`x:si` or `x:is`), or undefined when it holds other content. */
function itemText(item: Element): string | undefined {
  // x:si and x:is contain plain text or rich runs. Never flatten
  // alternate branches into a sort key (18.4.4, 18.4.8 and 18.4.12).
  let out = '',
    plain = false,
    rich = false;
  for (const n of item.children) {
    if (n.type !== 'element') {
      if (n.value.trim()) return undefined;
      continue;
    }
    if (n.ns !== NS.x) return undefined;
    if (n.local === 'rPh' || n.local === 'phoneticPr') continue;
    let text: Element | undefined;
    if (n.local === 't' && !plain && !rich) {
      plain = true;
      text = n;
    } else if (n.local === 'r' && !plain) {
      rich = true;
      for (const field of n.children) {
        if (field.type === 'text') {
          if (field.value.trim()) return undefined;
          continue;
        }
        if (field.ns !== NS.x) return undefined;
        if (field.local === 'rPr' && !text) continue;
        if (field.local !== 't' || text) return undefined;
        text = field;
      }
    } else return undefined;
    if (!text || text.children.some((c) => c.type !== 'text')) return undefined;
    out += decodeXstring(textOf(text));
  }
  return out;
}

/** What a key read needs from the workbook: the shared string items, and the date system. */
export interface KeyContext {
  readonly text: (i: number) => string | undefined;
  readonly date1904: boolean | null;
}

const DATE = /^(\d{4})-(\d{2})-(\d{2})$/;
const TIME = /^(\d{2}):(\d{2})(?::(\d{2})(\.\d{1,9})?)?$/;

/** The days from 0001-01-01 to the date, in the proleptic Gregorian calendar (18.17.4). */
function dayNumber(y: number, m: number, d: number): number {
  const a = m <= 2 ? y - 1 : y;
  const era = Math.floor(a / 400);
  const yoe = a - era * 400;
  const doy = Math.floor((153 * (m + (m > 2 ? -3 : 9)) + 2) / 5) + d - 1;
  const doe = yoe * 365 + Math.floor(yoe / 4) - Math.floor(yoe / 100) + doy;
  return era * 146097 + doe;
}

const MONTH_DAYS = [31, 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];

/** The serial days of an ISO 8601 date, or undefined. */
function dateDays(raw: string): number | undefined {
  const m = DATE.exec(raw);
  if (!m) return undefined;
  const [y, mo, d] = [Number(m[1]), Number(m[2]), Number(m[3])];
  const leap = (y % 4 === 0 && y % 100 !== 0) || y % 400 === 0;
  if (y < 1 || mo < 1 || mo > 12 || d < 1 || d > (mo === 2 && leap ? 29 : MONTH_DAYS[mo - 1]!))
    return undefined;
  return dayNumber(y, mo, d);
}

/** The fraction of a day of an ISO 8601 time of day, or undefined. */
function timeFraction(raw: string): number | undefined {
  const m = TIME.exec(raw);
  if (!m) return undefined;
  const [h, mi, sec] = [Number(m[1]), Number(m[2]), Number(m[3] ?? '0')];
  const frac = m[4] ? Number(m[4]) : 0;
  // Midnight has the hour 0, never 24, and there are no leap seconds (18.17.4).
  if (h > 23 || mi > 59 || sec > 59) return undefined;
  return (h * 3600 + mi * 60 + sec + frac) / 86400;
}

/** The serial date-time of a `d` cell value (18.17.4, 18.17.4.1), or undefined. */
export function serialDateTime(raw: string, date1904: boolean): number | undefined {
  const base = date1904 ? dayNumber(1904, 1, 1) : dayNumber(1899, 12, 30);
  const t = raw.indexOf('T');
  if (t >= 0) {
    const days = dateDays(raw.slice(0, t));
    const time = timeFraction(raw.slice(t + 1));
    return days === undefined || time === undefined ? undefined : days - base + time;
  }
  if (raw.includes(':')) return timeFraction(raw);
  const days = dateDays(raw);
  return days === undefined ? undefined : days - base;
}

/** The value of the key cell `cell` (undefined for no cell), or why it cannot be a key. */
export function keyValue(cell: Element | undefined, ctx: KeyContext): SortValue | string {
  if (!cell) return BLANK;
  if (cellMayHoldFormula(cell))
    return 'a key cell holds a formula, whose result needs a calculation';
  // An effective x:v or x:is may be inside an alternate branch
  // (CT_Cell, 18.3.1.4). Missing direct content does not prove a blank.
  if (cell.children.some((n) => n.type === 'element' && n.ns !== NS.x))
    return 'a key has alternate content';
  const t = attr(cell, 't') ?? 'n';
  if (t === 'inlineStr') {
    const is = child(cell, 'x:is');
    if (!is) return BLANK;
    const text = itemText(is);
    return text === undefined ? 'a key cell holds text that does not read' : { kind: 'text', text };
  }
  const v = child(cell, 'x:v');
  if (!v) return BLANK;
  if (v.children.some((n) => n.type !== 'text')) return 'a key value holds other content';
  const raw = textOf(v);
  switch (t) {
    case 'n': {
      const n = xsDouble(raw);
      return n !== undefined && Number.isFinite(n)
        ? { kind: 'number', value: n }
        : 'a key cell holds a number that does not read';
    }
    case 's': {
      const i = /^\d{1,9}$/.test(raw) ? Number(raw) : -1;
      const text = i >= 0 ? ctx.text(i) : undefined;
      return text === undefined
        ? 'a key cell names a shared string that does not read'
        : { kind: 'text', text };
    }
    case 'b':
      if (raw === '1' || raw === 'true') return { kind: 'boolean', value: true };
      if (raw === '0' || raw === 'false') return { kind: 'boolean', value: false };
      return 'a key cell holds a boolean that does not read';
    case 'e':
      return { kind: 'error' };
    case 'd': {
      if (ctx.date1904 === null) return 'the workbook date system does not read';
      const serial = serialDateTime(raw, ctx.date1904);
      return serial === undefined
        ? 'a key cell holds a date that does not read (18.17.4)'
        : { kind: 'number', value: serial };
    }
    default:
      return 'a key cell has a type that does not read';
  }
}

/** The key context of the workbook; its shared string items are read at the first use only. */
export function keyContext(pkg: XlsxPackage, index: WorkbookIndex): KeyContext {
  let items: readonly Element[] | undefined;
  // Decode each used CT_Rst (18.4.8) once. Charge the text budget at every use.
  const decoded = new Map<number, string>();
  const root = xmlPartOf(pkg, index.mainPart)?.root;
  // Only a direct CT_WorkbookPr (18.2.28) proves the date base.
  // An alternate branch may replace it or leave it out (Part 3, 7.5).
  const direct = child(root, 'x:workbookPr');
  const uncertain =
    carriers(
      root,
      (e) => e.local === 'workbookPr' && e !== direct,
      undefined,
      undefined,
      undefined,
      false
    ).length > 0;
  const system = uncertain ? null : readBoolean(attr(direct, 'date1904'));
  return {
    text: (i: number) => {
      if (!items) {
        // An indirect x:si can shift every following index (CT_Sst, 18.4.9).
        const shared = xmlPartOf(pkg, index.sharedStringsPart);
        items = shared && sharedStringOrder(shared.root) ? sharedStringItems(pkg, index) : [];
      }
      const prior = decoded.get(i);
      if (prior !== undefined) return prior;
      const item = items[i];
      const value = item && itemText(item);
      if (value !== undefined) decoded.set(i, value);
      return value;
    },
    date1904: system === undefined ? false : system,
  };
}

const RANK: Readonly<Record<SortValue['kind'], number>> = {
  number: 0,
  text: 1,
  boolean: 2,
  error: 3,
  blank: 4,
};

/** A value prepared for comparison: text folded once, before the sort. */
export interface PreparedValue {
  readonly rank: number;
  readonly number: number;
  readonly text: string;
}

/** `value`, prepared for one key. */
export function prepare(value: SortValue, caseSensitive: boolean): PreparedValue {
  switch (value.kind) {
    case 'number':
      return { rank: RANK.number, number: value.value, text: '' };
    case 'text':
      return {
        rank: RANK.text,
        number: 0,
        text: caseSensitive ? value.text : value.text.toLowerCase(),
      };
    case 'boolean':
      return { rank: RANK.boolean, number: value.value ? 1 : 0, text: '' };
    default:
      return { rank: RANK[value.kind], number: 0, text: '' };
  }
}

/**
 * The order of `a` and `b` for one key: negative, zero or positive. A blank value comes last in
 * both directions.
 */
export function compareValues(a: PreparedValue, b: PreparedValue, descending: boolean): number {
  if (a.rank === RANK.blank || b.rank === RANK.blank)
    return (a.rank === RANK.blank ? 1 : 0) - (b.rank === RANK.blank ? 1 : 0);
  let d = a.rank - b.rank;
  if (d === 0)
    d =
      a.rank === RANK.text ? (a.text < b.text ? -1 : a.text > b.text ? 1 : 0) : a.number - b.number;
  return descending ? -d : d;
}
