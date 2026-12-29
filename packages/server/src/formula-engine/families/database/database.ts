/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The database functions: DAVERAGE (ECMA-376 Part 1, 18.17.7.77), DCOUNT (18.17.7.81), DCOUNTA
// (18.17.7.82), DGET (18.17.7.90), DMAX (18.17.7.92), DMIN (18.17.7.93), DPRODUCT (18.17.7.97),
// DSTDEV (18.17.7.98), DSTDEVP (18.17.7.99), DSUM (18.17.7.100), DVAR (18.17.7.102), and DVARP
// (18.17.7.103). Each takes a database, a field, and a criteria range (18.17.7.77).
//
// The engine decides a result only where the subclause gives it, or where a cited subclause or
// committed evidence decides the same question. Each other case is open (`DatabaseGap`), and the
// call refuses: it never guesses a value.
//
// Database and field:
// - The database is one area. Its first row holds the labels, and each later row is a record,
//   with or without a cell. A record with no value counts by arithmetic, never by a loop.
// - A field is a label, without ASCII case, or a column number from 1 (18.17.7.77). TRUE is
//   column 1: a logical value is 1 in a number context, as `TRUE+1` in fixtures/calculated.json.
//   The subclause gives no result for another field, so each is open: a label that names no
//   column or two columns, a wildcard in a label, a number that is no column, FALSE, an empty
//   field, and a field of several cells.
//
// Criteria (18.17.7.77):
// - The first row of the criteria range holds labels. Each later row is one set of conditions:
//   a record is selected when it meets every condition of at least one row. A row with no
//   condition selects every record. A label can repeat.
// - "The range shall include at least one column label": when no label of the range names one
//   column of the database, the call is open. Otherwise a reference to the wrong cells, or a
//   label with an error in its spelling, would select every record.
// - A condition is a number, or a text with an optional comparison operator, as `criteria.ts`
//   reads it. A text with no operator matches each text that starts with it, as if it ended with
//   `*`. A digit text with no operator, an empty text, a logical value (the value of a computed
//   criterion), and an error are open. A condition under a label that names no column, or two
//   columns, is open.
// - A record cell meets a condition by `cellMatches`, under the rules of COUNTIF, SUMIF and
//   SUMIFS (`SILENT_RULES`). The subclause is silent on empty and logical cells, as theirs are, so
//   every reading of them applies. An empty cell can be unequal to each operand: `<>0` is open on
//   it, and `>0` does not match it.
//
// Values of the field in the selected records:
// - DCOUNT counts the cells that contain numbers, and DCOUNTA the cells that are not blank
//   (18.17.7.81, 18.17.7.82). The others use numbers, and skip text and empty cells, as the
//   function of the same name does in a reference (18.17.7.306 for DSUM). A logical value or an
//   error in a selected field is open.
// - DSUM and DAVERAGE add as SUM and AVERAGE do (`reductions/total.ts`).
// - No selected number: DSUM is 0, as the SUMIFS example with no match (18.17.7.308). The
//   others are open, and so are DVAR and DSTDEV of one number: no subclause gives a result.
// - DGET returns #VALUE! for no matching records and #NUM! for several (18.17.7.90).
//   Only the numeric result of a single match has evidence.
// - A result that is not finite is #NUM! (18.17.5.4).
//
// Work: the header row, the criteria range, the field column, and the column of each condition
// are read once each, in that order, through `values`: existing cells only, one step each, and
// the first unsupported input stops the call. No other column is read, so a value there is no
// input of the call. Charge one step per condition check and per square for a variance or
// deviation.
import {
  asciiUpper,
  errorValue,
  isAsciiText,
  numberResult,
  type OperandValue,
  type Stop,
} from '../../../formula/formula-values';
import {
  cellMatches,
  parseCriterion,
  SILENT_RULES,
  type CriteriaGap,
  type Criterion,
} from '../../criteria/criteria';
import { Moments } from '../reductions/binary';
import { Product } from '../reductions/lists';
import { Total } from '../reductions/total';
import type { Reference, StackValue } from '../../evaluate';
import type { FunctionArg, FunctionContext } from '../../functions/table';

/** Why a call is open. */
export type DatabaseGap =
  | CriteriaGap
  | 'database-shape'
  | 'criteria-shape'
  | 'field-shape'
  | 'field-number'
  | 'field-label'
  | 'duplicate-header'
  | 'criteria-label'
  | 'computed-criterion'
  | 'criteria-error'
  | 'field-value'
  | 'empty-sample'
  | 'criteria-overlap'
  | 'get-value';

/** What a database function computes from the selected field values. */
export type DatabaseReduce =
  | 'average'
  | 'count'
  | 'counta'
  | 'get'
  | 'max'
  | 'min'
  | 'product'
  | 'stdev'
  | 'stdevp'
  | 'sum'
  | 'var'
  | 'varp';

/** An open call, with its gap for diagnostics. */
export interface OpenCall {
  readonly kind: 'open';
  readonly gap: DatabaseGap;
}

const openCall = (gap: DatabaseGap): OpenCall => ({ kind: 'open', gap });

const OPERATORS = ['<=', '>=', '<>', '<', '>', '='];
const EMPTY: OperandValue = { kind: 'empty' };

type Area = Reference['areas'][number];

interface Range {
  readonly sheet: string;
  readonly area: Area;
}

/** The range of an argument of one area. */
function rangeOf(arg: StackValue): Range | null {
  if (arg.kind !== 'reference' || arg.areas.length !== 1) return null;
  return { sheet: arg.sheet, area: arg.areas[0]! };
}

/** The reference of the row `top` of a range. */
const rowOf = (range: Range, top: number): Reference => ({
  kind: 'reference',
  sheet: range.sheet,
  areas: [{ ...range.area, top, bottom: top }],
});

/** A verdict on one record: selected, not selected, or what stops the call. */
type Verdict = boolean | Stop | OpenCall;

/** A condition of one criteria row: a column and its criterion, or why it is open. */
type Condition = { readonly col: number; readonly criterion: Criterion } | Stop | OpenCall;

/** The columns of the database whose label equals `text`, without ASCII case. */
function columnsOf(
  text: string,
  headers: ReadonlyMap<number, OperandValue>,
  context: FunctionContext
): number[] | Stop | 'other' {
  const found: number[] = [];
  let other = false;
  for (const [col, header] of headers) {
    if (header.kind !== 'string') {
      if (header.kind !== 'empty') other = true;
      continue;
    }
    context.counter.step(text.length + header.text.length);
    if (!isAsciiText(text) || !isAsciiText(header.text))
      return { kind: 'unsupported', reason: 'text-locale' };
    if (asciiUpper(text) === asciiUpper(header.text)) found.push(col);
  }
  // A label can name a column whose label is a number or a logical value only by its text.
  return found.length === 0 && other ? 'other' : found;
}

/** The criterion of a condition cell (18.17.7.77). */
function conditionOf(value: OperandValue, context: FunctionContext): Criterion | Stop | OpenCall {
  switch (value.kind) {
    case 'number':
      return parseCriterion(value, SILENT_RULES, context.counter);
    case 'boolean':
      return openCall('computed-criterion');
    case 'error':
      return openCall('criteria-error');
    case 'empty':
      return openCall('criterion-text');
    case 'string': {
      const text = value.text;
      if (text === '') return openCall('criterion-text');
      const read = parseCriterion(value, SILENT_RULES, context.counter);
      if ('kind' in read || OPERATORS.some((o) => text.startsWith(o))) return read;
      // A digit text with no operator: a number, or a prefix by 18.17.7.77.
      const first = read.readings[0]!;
      if (first.kind === 'compare' && first.operand.kind === 'number')
        return openCall('criterion-text');
      // 18.17.7.77: a text with no operator matches each text that starts with it.
      return parseCriterion({ kind: 'string', text: `${text}*` }, SILENT_RULES, context.counter);
    }
  }
}

/** Whether a verdict stops: not a plain boolean. */
const stops = (v: Verdict): v is Stop | OpenCall => typeof v !== 'boolean';

/** The criteria of a call: its rows of conditions, and whether a row has no condition. */
interface Criteria {
  readonly rows: readonly (readonly Condition[])[];
  readonly selectsAll: boolean;
}

/** Read the criteria range: labels, then one row of conditions for each later row. */
function readCriteria(
  range: Range,
  headers: ReadonlyMap<number, OperandValue>,
  context: FunctionContext
): Criteria | Stop | OpenCall {
  const { top, bottom } = range.area;
  const labels = new Map<number, OperandValue>();
  const cells = new Map<number, Map<number, OperandValue>>();
  const whole: Reference = { kind: 'reference', sheet: range.sheet, areas: [range.area] };
  const stop = context.values(whole, (value, row, col) => {
    if (value.kind === 'empty') return true;
    if (row === top) labels.set(col, value);
    else {
      let line = cells.get(row);
      if (!line) cells.set(row, (line = new Map()));
      line.set(col, value);
    }
    return true;
  });
  if (stop) return stop;
  // The column of each label, read once, or why a condition under it is open.
  const columns = new Map<number, number | Stop | OpenCall>();
  const columnOf = (col: number): number | Stop | OpenCall => {
    const known = columns.get(col);
    if (known !== undefined) return known;
    const label = labels.get(col);
    let found: number | Stop | OpenCall;
    if (label?.kind !== 'string') found = openCall('criteria-label');
    else {
      const cols = columnsOf(label.text, headers, context);
      if (cols === 'other' || (Array.isArray(cols) && cols.length === 0))
        found = openCall('criteria-label');
      else if (!Array.isArray(cols)) found = cols;
      else if (cols.length > 1) found = openCall('duplicate-header');
      else found = cols[0]!;
    }
    columns.set(col, found);
    return found;
  };
  // 18.17.7.77: at least one label. Without one, a blank row would select every record.
  let named: number | Stop | OpenCall = openCall('criteria-label');
  for (const col of labels.keys()) {
    named = columnOf(col);
    if (typeof named === 'number') break;
  }
  if (typeof named !== 'number') return named;
  const rows: Condition[][] = [];
  for (const line of cells.values()) {
    const conditions: Condition[] = [];
    for (const [col, value] of line) {
      const target = columnOf(col);
      if (typeof target !== 'number') {
        conditions.push(target);
        continue;
      }
      const criterion = conditionOf(value, context);
      conditions.push('kind' in criterion ? criterion : { col: target, criterion });
    }
    rows.push(conditions);
  }
  return { rows, selectsAll: bottom - top > rows.length };
}

/** The value of one record in a column. */
type RecordValue = (col: number) => OperandValue;

/** Whether a record is selected: one row of the criteria meets it. */
function selected(criteria: Criteria, record: RecordValue, context: FunctionContext): Verdict {
  if (criteria.selectsAll) return true;
  let open: Stop | OpenCall | undefined;
  for (const row of criteria.rows) {
    let verdict: Verdict = true;
    for (const condition of row) {
      context.counter.step();
      const v: Verdict =
        'col' in condition
          ? cellMatches(condition.criterion, record(condition.col), SILENT_RULES, context.counter)
          : condition;
      if (v === false) {
        verdict = false;
        break;
      }
      if (stops(v) && verdict === true) verdict = v;
    }
    if (verdict === true) return true;
    if (stops(verdict) && open === undefined) open = verdict;
  }
  return open ?? false;
}

/** The column of the field argument (18.17.7.77), or why it is open. */
function fieldOf(
  arg: FunctionArg,
  width: number,
  left: number,
  headers: ReadonlyMap<number, OperandValue>,
  context: FunctionContext
): number | Stop | OpenCall {
  let value: OperandValue;
  if (arg === null || arg.kind === 'array') return openCall('field-shape');
  if (arg.kind === 'reference') {
    const a = arg.areas[0]!;
    if (arg.areas.length !== 1 || a.top !== a.bottom || a.left !== a.right)
      return openCall('field-shape');
    let cell: OperandValue = EMPTY;
    const stop = context.values(arg, (v) => void (cell = v));
    if (stop) return stop;
    value = cell;
  } else if (arg.kind === 'unsupported') return arg;
  else value = arg;
  switch (value.kind) {
    case 'error':
      return value;
    case 'empty':
      return openCall('field-shape');
    case 'boolean':
      return value.value ? left : openCall('field-number');
    case 'number': {
      const n = value.value;
      return Number.isInteger(n) && n >= 1 && n <= width ? left + n - 1 : openCall('field-number');
    }
    case 'string': {
      const text = value.text;
      if (/[*?~]/.test(text)) return openCall('field-label');
      const cols = columnsOf(text, headers, context);
      if (cols === 'other') return openCall('field-label');
      if (!Array.isArray(cols)) return cols;
      if (cols.length > 1) return openCall('duplicate-header');
      return cols[0] ?? openCall('field-label');
    }
  }
}

/** The selected values of one call, folded in the order of the records. */
class Fold {
  private readonly total = new Total();
  private readonly moments = new Moments();
  private readonly product = new Product();
  private count = 0;
  private low = Number.POSITIVE_INFINITY;
  private high = Number.NEGATIVE_INFINITY;
  /** The selected records of DGET, or the selected values of DCOUNTA. */
  private records = 0;
  /** DGET: the value of the last selected record. */
  private got: OperandValue = EMPTY;

  constructor(
    readonly reduce: DatabaseReduce,
    private readonly context: FunctionContext
  ) {}

  /** Take the field value of one record; undefined to go on, else what stops the call. */
  take(verdict: Verdict, value: OperandValue): Stop | OpenCall | undefined {
    if (verdict === false) return undefined;
    if (this.reduce === 'get') return this.takeRecords(verdict, value, 1);
    if (value.kind === 'empty') return undefined;
    if (this.reduce === 'counta') {
      if (stops(verdict)) return verdict;
      this.records += 1;
      return undefined;
    }
    // DCOUNT counts the cells that contain numbers; the others skip text.
    if (value.kind === 'string') return undefined;
    if (value.kind !== 'number') {
      if (this.reduce === 'count') return undefined;
      return stops(verdict) ? verdict : openCall('field-value');
    }
    if (stops(verdict)) return verdict;
    const n = value.value;
    this.count++;
    switch (this.reduce) {
      case 'product':
        this.product.multiply(n);
        break;
      case 'sum':
      case 'average':
        this.total.add(n);
        break;
      case 'var':
      case 'varp':
      case 'stdev':
      case 'stdevp':
        this.context.counter.step();
        this.moments.add(n, true);
    }
    if (n < this.low) this.low = n;
    if (n > this.high) this.high = n;
    return undefined;
  }

  /** DGET: `count` records with one verdict and the field value `value`. */
  takeRecords(verdict: Verdict, value: OperandValue, count: number): Stop | OpenCall | undefined {
    if (count === 0 || verdict === false) return undefined;
    if (stops(verdict)) return verdict;
    this.records += count;
    this.got = value;
    return undefined;
  }

  /** The value of the call. */
  value(): StackValue | OpenCall {
    const n = this.count;
    switch (this.reduce) {
      case 'count':
        return numberResult(n);
      case 'counta':
        return numberResult(this.records);
      case 'get':
        if (this.records === 0) return errorValue('#VALUE!');
        if (this.records > 1) return errorValue('#NUM!');
        return this.got.kind === 'number' ? this.got : openCall('get-value');
      case 'sum':
        return numberResult(this.total.sum);
    }
    // No subclause gives the result of the others with no number.
    if (n === 0) return openCall('empty-sample');
    switch (this.reduce) {
      case 'average':
        return numberResult(this.total.mean());
      case 'max':
        return numberResult(this.high);
      case 'min':
        return numberResult(this.low);
      case 'product':
        return numberResult(this.product.value());
      case 'var':
      case 'stdev':
      case 'varp':
      case 'stdevp': {
        const sample = this.reduce === 'var' || this.reduce === 'stdev';
        if (sample && n === 1) return openCall('empty-sample');
        const root = this.reduce === 'stdev' || this.reduce === 'stdevp';
        return numberResult(this.moments.spread(sample, root));
      }
    }
  }
}

/** The first unsupported argument, else the first error. */
function firstStop(args: readonly FunctionArg[]): Stop | undefined {
  for (const a of args) if (a?.kind === 'unsupported') return a;
  for (const a of args) if (a?.kind === 'error') return a;
  return undefined;
}

/**
 * The value of one database call, or the gap of an open call. `args` are the database, the
 * field, and the criteria range.
 */
export function databaseValue(
  reduce: DatabaseReduce,
  args: readonly FunctionArg[],
  context: FunctionContext
): StackValue | OpenCall {
  const stop = firstStop(args);
  if (stop) return stop;
  const database = rangeOf(args[0]!);
  if (!database) return openCall('database-shape');
  const criteriaRange = rangeOf(args[2]!);
  // 18.17.7.77: a label and at least one cell below it.
  if (!criteriaRange || criteriaRange.area.bottom === criteriaRange.area.top)
    return openCall('criteria-shape');
  const { top, bottom, left, right } = database.area;
  // ECMA-376 Part 1, 18.17.7.77. The criteria must be outside the database.
  const area = criteriaRange.area;
  if (
    database.sheet === criteriaRange.sheet &&
    area.top <= bottom &&
    top <= area.bottom &&
    area.left <= right &&
    left <= area.right
  )
    return openCall('criteria-overlap');
  const headers = new Map<number, OperandValue>();
  const headStop = context.values(rowOf(database, top), (value, _row, col) => {
    headers.set(col, value);
    return true;
  });
  if (headStop) return headStop;
  const field = fieldOf(args[1]!, right - left + 1, left, headers, context);
  if (typeof field !== 'number') return field;
  const criteria = readCriteria(criteriaRange, headers, context);
  if ('kind' in criteria) return criteria;
  const fold = new Fold(reduce, context);
  if (bottom === top) return fold.value();

  // Read the field column first: its rows come in order, so a total adds as SUM does. The other
  // columns are those of the conditions. No value of another column is an input of the call.
  const columns = new Map<number, Map<number, OperandValue>>([[field, new Map()]]);
  if (!criteria.selectsAll)
    for (const row of criteria.rows)
      for (const condition of row)
        if ('col' in condition && !columns.has(condition.col))
          columns.set(condition.col, new Map());
  for (const [col, values] of columns) {
    const column: Reference = {
      kind: 'reference',
      sheet: database.sheet,
      areas: [{ ...database.area, top: top + 1, left: col, right: col }],
    };
    const readStop = context.values(column, (value, row) => {
      if (value.kind !== 'empty') values.set(row, value);
      return true;
    });
    if (readStop) return readStop;
  }
  // A record with no value in the field column changes the result of DGET only.
  const rows = new Set(columns.get(field)!.keys());
  if (reduce === 'get')
    for (const values of columns.values()) for (const row of values.keys()) rows.add(row);
  for (const row of rows) {
    const record: RecordValue = (col) => columns.get(col)?.get(row) ?? EMPTY;
    const halt = fold.take(selected(criteria, record, context), record(field));
    if (halt) return halt;
  }
  if (reduce === 'get') {
    const empty = bottom - top - rows.size;
    if (empty > 0) {
      const halt = fold.takeRecords(
        selected(criteria, () => EMPTY, context),
        EMPTY,
        empty
      );
      if (halt) return halt;
    }
  }
  return fold.value();
}
