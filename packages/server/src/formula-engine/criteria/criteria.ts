/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The selection criteria of the conditional functions: AVERAGEIF (ECMA-376 Part 1, 18.17.7.20),
// AVERAGEIFS (18.17.7.21), COUNTIF (18.17.7.55), COUNTIFS (18.17.7.56), SUMIF (18.17.7.307),
// SUMIFS (18.17.7.308), and the extensions MAXIFS and MINIFS, which ECMA-376 does not define.
//
// A criterion is a number, a text, a logical value, or a reference. A text can start with a
// comparison operator of 18.17.2.2, and its operand can hold the wildcards `?` and `*`, with `~`
// before a literal `?`, `*`, or `~`. The engine decides a match only where the subclauses, or a
// committed operator case of `fixtures/calculated.json`, give one result. That file holds no case
// of a conditional function. Each other case is open (`CriteriaGap`), and the call refuses.
//
// - A criterion and a cell value can each have more than one reading where the standard does not
//   decide. A match is definite only when every reading gives the same result.
// - An empty cell of a range (with or without an `x:c`): COUNTIFS (18.17.7.56) and AVERAGEIFS
//   (18.17.7.21) treat it as 0. An operator compares it as `""` with a text (`EmptyCompare`), so
//   both readings apply there. AVERAGEIF (18.17.7.20) ignores it. COUNTIF, SUMIF, and SUMIFS are
//   silent: the cell is 0, `""`, ignored, or unequal to each operand. So `"<>0"` and `""` are open
//   on an empty cell, and `">0"` does not match it.
// - A logical cell: AVERAGEIF ignores it, AVERAGEIFS reads TRUE as 1 and FALSE as 0. The other
//   subclauses are silent: the cell is read as itself and as 1 or 0.
// - A logical criterion: no subclause lists this type. It is read as itself and as 1 or 0. It
//   matches an equal logical cell under both readings. It is open on the equal number, on a text
//   that names the equal logical value, and on a logical cell that AVERAGEIF ignores.
// - An error criterion is open: no subclause says whether it selects error cells or stops the call.
// - An empty criterion is 0 (18.17.7.20, 18.17.7.21, 18.17.7.56). COUNTIF, SUMIF, and SUMIFS
//   are silent: it is 0 or `""`.
// - An operator needs an operand: `"="` and `"<>"` alone are open.
// - Two numbers that differ as doubles and are equal at 15 significant digits, such as `=0.1+0.2` and
//   0.3, have two orders (`number-order.ts`). The match is open when the operator gives a different
//   result for each. So 4.35*100 is open for `">=435"` and `"<435"`, and it matches `"<=435"`. A text
//   of digits compares as its number in the same way.
// - Two values of different types are not equal. For an ordered comparison and for `<>`, the order
//   of 18.17.2.2 (numbers, texts, logical values; `NumberLessText`) and a comparison of one type
//   only can differ: a match under the order is open.
// - Texts compare without ASCII case (`TextEqualCase`, `TextLessCase`). A text outside ASCII gives
//   `text-locale`. An ordered comparison needs ASCII letters, digits, and U+0020, as
//   `compareValues` does. A text with no operator compares the whole value: only the database
//   functions (18.17.7.77) match a prefix.
// - Signed digits use the number rule in design D3. For equality, an ASCII letter followed by
//   letters and digits names a text code. Other operands with digits, such as ">1.5", can depend
//   on a locale (18.17.2.6). A text with a wildcard or a tilde is a pattern, never a number.
// - A pattern matches texts. It is open on a number or a logical value whose text it could match.
//
// Security: the wildcard matcher has no regular expression and no recursion. Each comparison and
// each matcher iteration counts one step against the run cap.
import {
  asciiUpper,
  isAsciiText,
  isFormulaError,
  toNumber,
  unsupported,
  type OperandValue,
  type Stop,
} from '../../formula/formula-values';
import type { RunCounter } from '../engine-limits';
import { undecidedOrder } from '../families/number-order';

/** A comparison operator of 18.17.2.2. */
export type CriteriaOperator = '=' | '<>' | '<' | '<=' | '>' | '>=';

/**
 * Why a match is open: the subclauses and the committed cases do not give one result.
 *
 * - `empty-cell`, `logical-cell`, `error-cell`: a cell of that kind, where the readings differ.
 * - `mixed-types`: a number, a text, or a logical value against another type, where the
 *   readings differ.
 * - `number-text`: a number criterion against a text with a digit, which can read as a number, or
 *   a pattern against a number whose text it could match.
 * - `number-precision`: two numbers that differ as doubles and are equal at 15 significant digits,
 *   where the operator gives a different result for each reading.
 * - `criterion-text`: a criterion text that names a logical value or an error, an operator with no
 *   operand, or digits past the double range.
 * - `criterion-error`: a criterion that is an error value.
 * - `wildcard-operator`: a wildcard or a tilde with an operator other than `=`.
 * - `tilde`: a `~` that is not before `?`, `*`, or `~`.
 */
export type CriteriaGap =
  | 'empty-cell'
  | 'logical-cell'
  | 'error-cell'
  | 'mixed-types'
  | 'number-text'
  | 'number-precision'
  | 'criterion-text'
  | 'criterion-error'
  | 'wildcard-operator'
  | 'tilde';

/** An open match. The call refuses with it. */
export interface Open {
  readonly kind: 'open';
  readonly gap: CriteriaGap;
}

const open = (gap: CriteriaGap): Open => ({ kind: 'open', gap });

/** How one function reads the cells of a criteria range (the subclause of the function). */
export interface CellRules {
  /**
   * The readings of an empty cell: as `0`, by the type of the operand (`EmptyCompare`), skipped,
   * or as a cell with no value, which is unequal to each operand.
   */
  readonly empty: readonly ('zero' | 'typed' | 'skip' | 'unequal')[];
  /** The readings of a logical cell: as itself, as 1 or 0, or skipped. */
  readonly logical: readonly ('same' | 'number' | 'skip')[];
  /** The readings of an empty criterion: `0` only, or `0` and `""`. */
  readonly emptyCriterion: 'zero' | 'either';
}

/** COUNTIF, SUMIF, and SUMIFS: their subclauses are silent on empty and logical cells. */
export const SILENT_RULES: CellRules = {
  empty: ['typed', 'zero', 'skip', 'unequal'],
  logical: ['same', 'number'],
  emptyCriterion: 'either',
};

/** COUNTIFS (18.17.7.56): an empty cell of any argument is 0. An operator reads it as `""` too. */
export const COUNTIFS_RULES: CellRules = {
  empty: ['zero', 'typed'],
  logical: ['same', 'number'],
  emptyCriterion: 'zero',
};

/** AVERAGEIFS (18.17.7.21): an empty cell is 0, TRUE is 1, and FALSE is 0. */
export const AVERAGEIFS_RULES: CellRules = {
  empty: ['zero', 'typed'],
  logical: ['number'],
  emptyCriterion: 'zero',
};

/** AVERAGEIF (18.17.7.20): an empty cell and a logical cell of the cell range are ignored. */
export const AVERAGEIF_RULES: CellRules = {
  empty: ['skip'],
  logical: ['skip'],
  emptyCriterion: 'zero',
};

/** MAXIFS and MINIFS: no subclause, so every reading applies. */
export const EXTENSION_RULES: CellRules = {
  empty: ['typed', 'zero', 'skip', 'unequal'],
  logical: ['same', 'number'],
  emptyCriterion: 'either',
};

/** One unit of a compiled pattern: an ASCII code in upper case, any one unit, or any run. */
const ANY = -1;
const RUN = -2;

/** A compiled pattern, and whether the text of a number or of a logical value could match it. */
interface Pattern {
  readonly units: readonly number[];
  readonly number: boolean;
  readonly logical: boolean;
}

/** A comparison operand: a number, or a text with its pattern for `=`. */
type Operand =
  | { readonly kind: 'number'; readonly value: number }
  | { readonly kind: 'string'; readonly text: string; readonly pattern: Pattern | null };

/** One reading of a criterion. */
type Reading =
  | { readonly kind: 'compare'; readonly op: CriteriaOperator; readonly operand: Operand }
  | { readonly kind: 'logical'; readonly value: boolean };

/** A criterion: its readings, in order, and the value of a logical criterion. */
export interface Criterion {
  readonly readings: readonly Reading[];
  readonly logical?: boolean;
  /** The spelling of a label is enough only for a comparison with text. */
  readonly textOnly?: true;
}

const OPERATORS: readonly CriteriaOperator[] = ['<=', '>=', '<>', '<', '>', '='];

/** Whether text is ASCII digits with an optional leading sign (design D3). */
export function isSignedDigits(text: string): boolean {
  let i = text.startsWith('+') || text.startsWith('-') ? 1 : 0;
  if (i >= text.length) return false;
  for (; i < text.length; i += 1) if (!isDigit(text.charCodeAt(i))) return false;
  return true;
}

const isDigit = (c: number) => c >= 48 && c <= 57;

/** Whether text holds an ASCII digit. */
export function hasDigit(text: string): boolean {
  for (let i = 0; i < text.length; i += 1) if (isDigit(text.charCodeAt(i))) return true;
  return false;
}

/** Whether text holds ASCII letters, ASCII digits, and U+0020 only (design D3). */
function isOrderedText(text: string): boolean {
  for (let i = 0; i < text.length; i += 1) {
    const c = text.charCodeAt(i);
    const letter = (c >= 65 && c <= 90) || (c >= 97 && c <= 122);
    if (!letter && !isDigit(c) && c !== 32) return false;
  }
  return true;
}

/** The ASCII upper case of one code unit. */
const upper = (c: number) => (c >= 97 && c <= 122 ? c - 32 : c);

/** The units of the text of a number, with either decimal separator, and of a logical value. */
const NUMBER_UNITS = '0123456789+-.,E';
const LOGICAL_UNITS = 'TRUEFALSE';

/**
 * The pattern of a criterion text: one unit per code unit, `?` and `*` as wildcards, and `~`
 * before a literal `?`, `*`, or `~`. Null when the text has no wildcard and no tilde, so plain
 * equality applies. `tilde` for a `~` before any other unit, or at the end.
 */
function compilePattern(text: string): Pattern | null | 'tilde' {
  const units: number[] = [];
  let special = false;
  let number = true;
  let logical = true;
  const literal = (unit: number) => {
    // The text of a number can hold an E, but never starts with one.
    if (units.length === 0 && unit === 69) number = false;
    units.push(unit);
    number &&= NUMBER_UNITS.includes(String.fromCharCode(unit));
    logical &&= LOGICAL_UNITS.includes(String.fromCharCode(unit));
  };
  for (let i = 0; i < text.length; i += 1) {
    const c = text.charCodeAt(i);
    if (c === 126) {
      const next = text.charCodeAt(i + 1);
      if (next !== 63 && next !== 42 && next !== 126) return 'tilde';
      literal(next);
      special = true;
      i += 1;
    } else if (c === 63 || c === 42) {
      units.push(c === 63 ? ANY : RUN);
      special = true;
    } else literal(upper(c));
  }
  return special ? { units, number, logical } : null;
}

/**
 * Whether ASCII `text` matches `pattern`, without case. One pass with one remembered run: each
 * iteration counts one step, so the work is at most the product of the two lengths.
 */
function matchesPattern(pattern: readonly number[], text: string, counter: RunCounter): boolean {
  let p = 0;
  let t = 0;
  let run = -1;
  let mark = 0;
  while (t < text.length) {
    counter.step();
    const c = upper(text.charCodeAt(t));
    if (p < pattern.length && (pattern[p] === ANY || pattern[p] === c)) {
      p += 1;
      t += 1;
    } else if (p < pattern.length && pattern[p] === RUN) {
      run = p;
      p += 1;
      mark = t;
    } else if (run >= 0) {
      p = run + 1;
      mark += 1;
      t = mark;
    } else return false;
  }
  while (p < pattern.length && pattern[p] === RUN) {
    counter.step();
    p += 1;
  }
  return p === pattern.length;
}

/**
 * The criterion of a value, or what stops the call. An error is open: the standard states no
 * result for it. Each code unit of a text counts one step before the parse reads it.
 */
export function parseCriterion(
  value: OperandValue,
  rules: CellRules,
  counter: RunCounter
): Criterion | Stop | Open {
  switch (value.kind) {
    case 'error':
      return open('criterion-error');
    case 'number':
      return { readings: [compare('=', { kind: 'number', value: value.value })] };
    case 'boolean':
      return {
        readings: [
          { kind: 'logical', value: value.value },
          compare('=', { kind: 'number', value: value.value ? 1 : 0 }),
        ],
        logical: value.value,
      };
    case 'empty': {
      const zero = compare('=', { kind: 'number', value: 0 });
      if (rules.emptyCriterion === 'zero') return { readings: [zero] };
      return { readings: [zero, compare('=', { kind: 'string', text: '', pattern: null })] };
    }
    case 'string':
      return parseText(value.text, counter);
  }
}

const compare = (op: CriteriaOperator, operand: Operand): Reading => ({
  kind: 'compare',
  op,
  operand,
});

/** The criterion of a text: an optional operator, then a number or a text operand. */
function parseText(text: string, counter: RunCounter): Criterion | Stop | Open {
  counter.step(text.length);
  const op = OPERATORS.find((o) => text.startsWith(o));
  const operand = op ? text.slice(op.length) : text;
  const folded = asciiUpper(operand);
  if (folded === 'TRUE' || folded === 'FALSE' || isFormulaError(folded))
    return open('criterion-text');
  // 18.17.7.55: an operator is followed by the operand to compare with.
  if (op && operand === '') return open('criterion-text');
  if (isSignedDigits(operand)) {
    const n = toNumber({ kind: 'string', text: operand });
    if (typeof n !== 'number') return open('criterion-text');
    return { readings: [compare(op ?? '=', { kind: 'number', value: n })] };
  }
  const pattern = compilePattern(operand);
  if (pattern === 'tilde') return open('tilde');
  const which = op ?? '=';
  if (pattern !== null && which !== '=') return open('wildcard-operator');
  // A quoted code in x:f (CT_CellFormula, ECMA-376 Part 1, 18.3.1.40) is a text
  // condition (18.17.7.55). Match B12 as text, including its digits. Keep ambiguous
  // conversions (18.17.2.6), such as 1E3, 1/2 and 1.5, out of the text comparison.
  if (pattern === null && hasDigit(operand)) {
    if (which !== '=') return unsupported('text-conversion');
    if (!/^[A-Z][A-Z0-9]*$/.test(folded)) {
      // Keep each separator and each leading zero in codes (AP-0101) and
      // labels (1 to 30). Each separator starts a new nonempty part.
      const code = /^[A-Z][A-Z0-9]*(?:[- ][A-Z0-9]+)+$/.test(folded);
      const label = /^[0-9]+ [A-Z]+(?: [A-Z0-9]+)*$/.test(folded);
      if (!code && !label) return unsupported('text-conversion');
      return {
        readings: [compare(which, { kind: 'string', text: operand, pattern })],
        textOnly: true,
      };
    }
  }
  return { readings: [compare(which, { kind: 'string', text: operand, pattern })] };
}

/** The result of one pair of readings, and of a match: a match, a failure, or what stops it. */
export type Outcome = boolean | Stop | Open;

/** Whether an order of -1, 0, or 1 satisfies an operator. */
function holds(op: CriteriaOperator, order: number): boolean {
  switch (op) {
    case '=':
      return order === 0;
    case '<>':
      return order !== 0;
    case '<':
      return order < 0;
    case '<=':
      return order <= 0;
    case '>':
      return order > 0;
    case '>=':
      return order >= 0;
  }
}

const sign = (a: number | string, b: number | string) => (a < b ? -1 : a > b ? 1 : 0);

/** Two numbers: a result when the doubles and the 15-digit decimals give the same one, else open. */
function compareNumbers(op: CriteriaOperator, a: number, b: number): boolean | Open {
  const result = holds(op, sign(a, b));
  return result !== holds(op, 0) && undecidedOrder(a, b) ? open('number-precision') : result;
}

/** The rank of a type in 18.17.2.2: numbers, then texts, then logical values. */
const RANK = { number: 0, string: 1, boolean: 2 } as const;

/** A plain cell operand: a number, a text, or a logical value. */
type Plain =
  | { readonly kind: 'number'; readonly value: number }
  | { readonly kind: 'string'; readonly text: string }
  | { readonly kind: 'boolean'; readonly value: boolean };

/** The cell side of `cell op operand`: the cell value is the left operand. */
function compareOne(op: CriteriaOperator, cell: Plain, operand: Operand, counter: RunCounter) {
  if (operand.kind === 'number') {
    if (cell.kind === 'number') return compareNumbers(op, cell.value, operand.value);
    if (cell.kind === 'string' && hasDigit(cell.text)) {
      // The text is a text, or the number that its digits give (design D3).
      const n = isSignedDigits(cell.text) ? toNumber(cell) : undefined;
      if (typeof n !== 'number' || compareNumbers(op, n, operand.value) !== false)
        return open('number-text');
      return mixed(op, cell, operand) === false ? false : open('number-text');
    }
    return mixed(op, cell, operand);
  }
  if (cell.kind !== 'string') {
    if (cell.kind === 'number' && operand.pattern?.number) return open('number-text');
    if (cell.kind === 'boolean' && operand.pattern?.logical) return open('logical-cell');
    return mixed(op, cell, operand);
  }
  counter.step(cell.text.length + operand.text.length);
  if (op === '=' || op === '<>') {
    if (!isAsciiText(cell.text) || !isAsciiText(operand.text)) return unsupported('text-locale');
    if (operand.pattern !== null) return matchesPattern(operand.pattern.units, cell.text, counter);
    return holds(op, sign(asciiUpper(cell.text), asciiUpper(operand.text)));
  }
  if (!isOrderedText(cell.text) || !isOrderedText(operand.text)) return unsupported('text-locale');
  return holds(op, sign(asciiUpper(cell.text), asciiUpper(operand.text)));
}

/** Two values of different types: the order of 18.17.2.2, and no match. Open when they differ. */
function mixed(op: CriteriaOperator, cell: Plain, operand: Operand): Outcome {
  const ordered = holds(op, sign(RANK[cell.kind], RANK[operand.kind]));
  return ordered ? open('mixed-types') : false;
}

/** The plain readings of a cell under `rules`, for the operand kind of one reading. */
function cellReadings(
  cell: OperandValue,
  rules: CellRules,
  operand: 'number' | 'string' | 'boolean'
): readonly (Plain | 'skip' | 'unequal')[] | Open {
  switch (cell.kind) {
    case 'number':
    case 'string':
      return [cell];
    case 'error':
      return open('error-cell');
    case 'boolean':
      return rules.logical.map((r) =>
        r === 'skip' ? 'skip' : r === 'same' ? cell : { kind: 'number', value: cell.value ? 1 : 0 }
      );
    case 'empty':
      return rules.empty.map((r): Plain | 'skip' | 'unequal' => {
        if (r === 'skip' || r === 'unequal') return r;
        if (r === 'zero' || operand === 'number') return { kind: 'number', value: 0 };
        return operand === 'string'
          ? { kind: 'string', text: '' }
          : { kind: 'boolean', value: false };
      });
  }
}

/** The outcome of one criterion reading on one plain cell reading. */
function outcomeOf(
  reading: Reading,
  cell: Plain | 'skip' | 'unequal',
  counter: RunCounter
): Outcome {
  if (cell === 'skip') return false;
  if (cell === 'unequal') return reading.kind === 'compare' && reading.op === '<>';
  if (reading.kind === 'logical') {
    if (cell.kind === 'boolean') return cell.value === reading.value;
    // A text that names the value can convert to it. Other values of another type are not equal.
    if (cell.kind === 'string' && asciiUpper(cell.text) === (reading.value ? 'TRUE' : 'FALSE'))
      return open('mixed-types');
    return false;
  }
  return compareOne(reading.op, cell, reading.operand, counter);
}

/** The gap of a cell whose readings differ. */
function gapOf(cell: OperandValue): CriteriaGap {
  if (cell.kind === 'empty') return 'empty-cell';
  return cell.kind === 'boolean' ? 'logical-cell' : 'mixed-types';
}

/**
 * Whether `cell` meets `criterion` under `rules`: true or false when every pair of readings
 * agrees, else `Open`. A reading that cannot compare (`text-locale`) stops the match.
 */
export function cellMatches(
  criterion: Criterion,
  cell: OperandValue,
  rules: CellRules,
  counter: RunCounter
): Outcome {
  // A separated label can resemble a date. Do not choose a number or date
  // conversion (18.17.2.6) for a numeric or logical cell.
  if (criterion.textOnly && (cell.kind === 'number' || cell.kind === 'boolean'))
    return unsupported('text-conversion');
  // Two logical values compare in the same way as themselves and as 1 or 0.
  if (criterion.logical !== undefined && cell.kind === 'boolean') {
    if (cell.value !== criterion.logical) return false;
    return rules.logical.includes('skip') ? open('logical-cell') : true;
  }
  let result: boolean | undefined;
  for (const reading of criterion.readings) {
    const kind = reading.kind === 'logical' ? 'boolean' : reading.operand.kind;
    const readings = cellReadings(cell, rules, kind);
    if (!Array.isArray(readings)) return readings as Open;
    for (const plain of readings) {
      const outcome = outcomeOf(reading, plain, counter);
      if (typeof outcome !== 'boolean')
        return outcome.kind === 'open' && cell.kind === 'empty' ? open('empty-cell') : outcome;
      if (result === undefined) result = outcome;
      else if (result !== outcome) return open(gapOf(cell));
    }
  }
  return result ?? false;
}
