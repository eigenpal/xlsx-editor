/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ECMA-376 Part 1, x:autoFilter (CT_AutoFilter, 18.3.1.2), x:filterColumn
// (CT_FilterColumn, 18.3.2.7), x:filters and x:filter (CT_Filters and CT_Filter,
// 18.3.2.8 and 18.3.2.6), x:customFilters and x:customFilter (CT_CustomFilters,
// CT_CustomFilter, 18.3.2.3 and 18.3.2.2) and ST_FilterOperator (18.18.31).
// Only a decision from stored, unambiguous literals can explain a hidden row.
// Never use a formula cache or change visibility during calculation.
import {
  attr,
  decodeXstring,
  elements,
  is,
  parseCellRef,
  rangeBounds,
  type Element,
} from '@xlsx-editor.dev/core/store';
import type { CellSource, SourceCell } from '../formula-engine/source';
import { xsdBoolean } from './snapshot';

export type Step = () => void;
type Predicate = (value: SourceCell) => boolean | undefined;
export interface FilterTest {
  readonly top: number;
  readonly bottom: number;
  readonly column: number;
  readonly accepts: Predicate;
}

function numericTest(test: Element): Predicate | undefined {
  const text = attr(test, 'val');
  if (
    !is(test, 'x:customFilter') ||
    !text ||
    text.length > 64 ||
    elements(test).length ||
    !/^[+-]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[Ee][+-]?[0-9]+)?$/.test(text)
  )
    return;
  const limit = Number(text);
  if (!Number.isFinite(limit) || (limit === 0 && /[1-9]/.test(text.split(/[Ee]/)[0]!))) return;
  const op = attr(test, 'operator') ?? 'equal';
  return (cell) => {
    if (cell.kind !== 'number') return;
    switch (op) {
      case 'equal':
        return cell.value === limit;
      case 'notEqual':
        return cell.value !== limit;
      case 'lessThan':
        return cell.value < limit;
      case 'lessThanOrEqual':
        return cell.value <= limit;
      case 'greaterThan':
        return cell.value > limit;
      case 'greaterThanOrEqual':
        return cell.value >= limit;
      default:
        return;
    }
  };
}

function criterion(node: Element, step: Step): Predicate | undefined {
  if (is(node, 'x:customFilters')) {
    const tests = elements(node);
    if (!tests.length || tests.length > 2) return;
    const left = numericTest(tests[0]!);
    if (!left || tests.length === 1) return left;
    const right = numericTest(tests[1]!);
    const both = xsdBoolean(attr(node, 'and') ?? '0');
    if (!right || both === null) return;
    return (cell) => {
      const a = left(cell);
      const b = right(cell);
      if (a === undefined || b === undefined) return;
      return both ? a && b : a || b;
    };
  }
  if (!is(node, 'x:filters') || (attr(node, 'calendarType') ?? 'none') !== 'none') return;
  const blank = xsdBoolean(attr(node, 'blank') ?? '0');
  if (blank === null) return;
  const values = new Set<string>();
  // Use the same text and blank rules as table-edit/filter-criteria.ts.
  let units = 0;
  for (const child of elements(node)) {
    step();
    const raw = attr(child, 'val');
    if (raw === undefined || !is(child, 'x:filter') || elements(child).length) return;
    units += raw.length;
    if (units > 1_000_000 || values.size >= 10_000) return;
    values.add(decodeXstring(raw).toLowerCase());
  }
  return (cell) => {
    if (cell.kind === 'empty') return blank;
    if (cell.kind !== 'string' || cell.text.length > 32_767) return;
    return cell.text === '' ? blank : values.has(cell.text.toLowerCase());
  };
}

// ECMA-376 Part 1, x:table (CT_Table, 18.5.1.2). The table includes
// a displayed totals row. Its filter covers the header and data only.
function bounds(element: Element) {
  const ref = attr(element, 'ref');
  if (!ref || ref.length >= 40) return;
  const box = rangeBounds(ref);
  const first = parseCellRef(ref.split(':')[0]!);
  if (box && first && first.row === box[0] && first.col === box[1]) return box;
}

export function addFilter(
  tests: FilterTest[],
  filter: Element,
  step: Step,
  table?: Element
): boolean {
  const box = bounds(filter);
  if (!box) return false;
  const [header, left, bottom, right] = box;
  if (table) {
    const area = bounds(table);
    const totals = attr(table, 'totalsRowCount') ?? '0';
    if (
      !area ||
      (attr(table, 'headerRowCount') ?? '1') !== '1' ||
      (totals !== '0' && totals !== '1') ||
      area[0] !== header ||
      area[1] !== left ||
      area[2] !== bottom + Number(totals) ||
      area[3] !== right
    )
      return false;
  }
  const seen = new Set<number>();
  for (const column of elements(filter)) {
    step();
    if (is(column, 'x:sortState')) continue;
    if (!is(column, 'x:filterColumn')) return false;
    const raw = attr(column, 'colId');
    if (raw === undefined || !/^[0-9]{1,5}$/.test(raw)) return false;
    const place = left + Number(raw);
    if (place > right || seen.has(place)) return false;
    seen.add(place);
    const terms = elements(column);
    if (terms.length === 0) continue;
    if (terms.length !== 1) return false;
    const accepts = criterion(terms[0]!, step);
    if (!accepts) return false;
    tests.push({ top: header + 1, bottom, column: place, accepts });
  }
  return true;
}

// A stored hidden flag alone cannot prove why a row is hidden in a filtered range.
// A key edit does not reapply a filter. Never infer that a newly matching hidden row
// is manually hidden, or that a visible row with a failing key is already filtered.
export function rowMembership(
  tests: readonly FilterTest[],
  source: CellSource,
  sheet: string,
  row: number,
  hidden: boolean,
  skipHidden: boolean,
  step: Step
): 'visible' | 'hidden' | 'filtered' | undefined {
  if (hidden && skipHidden) return 'hidden';
  let inFilter = false;
  let excluded = false;
  for (const test of tests) {
    step();
    if (row < test.top || row > test.bottom) continue;
    inFilter = true;
    // No cache or deferred shared formula can establish a filter key.
    if (source.pendingCodeUnits?.(sheet, row, test.column)) return;
    const key = source.cell(sheet, row, test.column);
    const pass = test.accepts(key);
    if (pass === undefined) return;
    if (!pass) excluded = true;
  }
  if (!inFilter) return hidden ? 'hidden' : 'visible';
  if (hidden === excluded) return excluded ? 'filtered' : 'visible';
  return;
}
