// The criteria of a table filter that core can evaluate, and the filter key of a cell (change
// `workbook-table-editing`, task 2.3). The module reads and writes nothing else.
//
// ECMA-376 Part 1: `x:autoFilter` (`CT_AutoFilter`, 18.3.1.2) holds `x:filterColumn`*,
// `x:sortState`? and `x:extLst`?. Each `x:filterColumn` (`CT_FilterColumn`, 18.3.2.7) names its
// column by `@colId`, "zero-based" from the left of the filter range, and holds at most one
// criterion. "If a column in the AutoFilter range has no criteria specified, then there is no
// corresponding filterColumn". A `x:filterColumn` with no criterion keeps only its button flags
// (`@hiddenButton`, `@showButton`).
//
// Core evaluates one criterion: `x:filters` (`CT_Filters`, 18.3.2.8) with `x:filter`
// (`CT_Filter`, 18.3.2.6) children only, and `@blank` ("filter by blank"). Each `x:filter/@val`
// is an `ST_Xstring` (22.9.2.19). A `x:dateGroupItem` (18.3.2.4), a `@calendarType` other than
// `none`, and every other criterion (`x:top10`, `x:customFilters`, `x:dynamicFilter`,
// `x:colorFilter`, `x:iconFilter`, `x:extLst`) do not evaluate: a filter op refuses them.
//
// The standard does not say how `@val` compares with a cell. Core decides this, and only for
// cells whose stored value is text (a shared string or an inline string, 18.3.1.4): the text
// equals the value without regard to case (each letter lower case by
// `String.prototype.toLowerCase` with no locale, as the table sort folds text). A cell with no
// value, no cell, and empty text are blank. A number, a date, a boolean and an error have no
// text in the file: the text that a criterion compares depends on the number format of the cell
// (18.8.30), which the store does not render. So a filter op refuses such a cell, and never
// approximates its match. A cell with a formula (`x:f`, 18.3.1.40) is a stale key: its stored
// result can be out of date, and core does not calculate.

import { NS } from '../package/namespaces.ts';
import { readBoolean } from '../workbook/table-definition.ts';
import { attr } from '../package/query.ts';
import type { Element } from '../package/tree.ts';
import { cellHasFormula } from '../workbook/cell-formula.ts';
import { decodeXstring } from '../workbook/xstring.ts';
import { keyValue, type KeyContext } from './sort-keys.ts';

/** The most `x:filter` values of one column that a filter op reads or writes. */
export const MAX_FILTER_VALUES = 10_000;

/** Text compared without regard to case: lower case with no locale. */
export const foldText = (text: string): string => text.toLowerCase();

/** The filter key of a cell: what a values criterion compares. */
export type FilterKey =
  | { readonly kind: 'text'; readonly text: string }
  | { readonly kind: 'blank' }
  /** A stored number, date, boolean or error, which a values criterion cannot match. */
  | { readonly kind: 'other' };

/** Why a cell has no filter key. */
export interface FilterKeyProblem {
  readonly stale: boolean;
  readonly detail: string;
}

/** The criterion of one filter column. */
export type ColumnCriterion =
  | { readonly kind: 'none' }
  | {
      readonly kind: 'values';
      /** The folded values. */
      readonly values: ReadonlySet<string>;
      readonly blank: boolean;
    }
  | { readonly kind: 'unsupported'; readonly detail: string };

// Content a user can explicitly clear. x:filters, x:customFilters,
// x:top10, x:dynamicFilter, x:colorFilter and x:iconFilter are the
// criterion choices of CT_FilterColumn (18.3.2.1–10). An extension
// inside any choice makes replacement unsafe, even in a leaf.
const attributes = new Map<string, readonly string[]>([
  ['filters', ['blank', 'calendarType']],
  ['filter', ['val']],
  ['dateGroupItem', ['year', 'month', 'day', 'hour', 'minute', 'second', 'dateTimeGrouping']],
  ['customFilters', ['and']],
  ['customFilter', ['operator', 'val']],
  ['top10', ['top', 'percent', 'val', 'filterVal']],
  ['dynamicFilter', ['type', 'val', 'maxVal']],
  ['colorFilter', ['dxfId', 'cellColor']],
  ['iconFilter', ['iconSet', 'iconId']],
]);
const criterionTypes = new Set([
  'filters',
  'customFilters',
  'top10',
  'dynamicFilter',
  'colorFilter',
  'iconFilter',
]);
function knownChild(el: Element, allowed: readonly string[]): boolean {
  return el.ns === NS.x && el.attrs.every((a) => a.ns === '' && allowed.includes(a.local));
}
export function clearableCriterion(column: Element): boolean {
  let seen = false;
  for (const el of column.children) {
    if (el.type !== 'element') {
      if (el.value.trim()) return false;
      continue;
    }
    if (seen || !criterionTypes.has(el.local) || !knownChild(el, attributes.get(el.local)!))
      return false;
    seen = true;
    for (const item of el.children) {
      if (item.type !== 'element') {
        if (item.value.trim()) return false;
        continue;
      }
      const valid =
        el.local === 'filters'
          ? item.local === 'filter' || item.local === 'dateGroupItem'
          : el.local === 'customFilters' && item.local === 'customFilter';
      if (
        !valid ||
        !knownChild(item, attributes.get(item.local)!) ||
        item.children.some((n) => n.type === 'element' || n.value.trim() !== '')
      )
        return false;
    }
  }
  return true;
}

const elements = (el: Element) => el.children.filter((n): n is Element => n.type === 'element');

/** The criterion of the `x:filterColumn` `fc`. */
export function columnCriterion(fc: Element): ColumnCriterion {
  const kids = elements(fc);
  if (kids.length === 0) return { kind: 'none' };
  const no = (detail: string): ColumnCriterion => ({ kind: 'unsupported', detail });
  if (!clearableCriterion(fc)) return no('the filter criterion includes unknown content');
  if (kids.length > 1) return no('the filter column holds more than one element');
  const [criterion] = kids as [Element];
  if (criterion.ns !== NS.x) return no(`the filter column holds ${criterion.local} content`);
  if (criterion.local !== 'filters') return no(`a ${criterion.local} criterion does not evaluate`);
  for (const a of criterion.attrs) {
    if (a.ns !== '' || (a.local !== 'blank' && a.local !== 'calendarType'))
      return no(`the filters element has the attribute ${a.local}`);
  }
  const calendar = attr(criterion, 'calendarType');
  if (calendar !== undefined && calendar !== 'none')
    return no('a filter by a calendar type does not evaluate');
  const blankRaw = attr(criterion, 'blank');
  if (readBoolean(blankRaw) === null) return no('the blank flag does not read');
  const values = new Set<string>();
  let count = 0;
  for (const f of elements(criterion)) {
    if (f.ns !== NS.x || f.local !== 'filter')
      return no(`a ${f.local} item of the filters element does not evaluate`);
    count += 1;
    if (count > MAX_FILTER_VALUES)
      return no(`the filters element holds more than ${MAX_FILTER_VALUES} values`);
    const val = attr(f, 'val');
    if (val === undefined || f.attrs.length !== 1) return no('a filter item has no single value');
    values.add(foldText(decodeXstring(val)));
  }
  return { kind: 'values', values, blank: readBoolean(blankRaw) === true };
}

/**
 * Whether `key` passes the values criterion `c`, or `undefined` when the criterion cannot decide
 * (a stored value that is not text).
 */
export function passes(
  c: Extract<ColumnCriterion, { kind: 'values' }>,
  key: FilterKey
): boolean | undefined {
  if (key.kind === 'blank') return c.blank;
  if (key.kind === 'other') return undefined;
  return c.values.has(foldText(key.text));
}

/** The filter key of `cell` (undefined for no cell), or why it has none. */
export function filterKey(
  cell: Element | undefined,
  ctx: KeyContext
): FilterKey | FilterKeyProblem {
  if (!cell) return { kind: 'blank' };
  if (cellHasFormula(cell))
    return { stale: true, detail: 'the cell holds a formula, whose result needs a calculation' };
  const value = keyValue(cell, ctx);
  if (typeof value === 'string')
    return { stale: false, detail: value.replace('a key cell', 'the cell') };
  if (value.kind === 'blank') return { kind: 'blank' };
  if (value.kind === 'text') return value.text === '' ? { kind: 'blank' } : value;
  return { kind: 'other' };
}

/** Whether a filter key read is a problem. */
export const isKeyProblem = (k: FilterKey | FilterKeyProblem): k is FilterKeyProblem =>
  'detail' in k;
