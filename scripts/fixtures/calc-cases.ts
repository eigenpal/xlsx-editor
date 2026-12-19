// The cases of the calculation fixture (design D7 of the change `workbook-formulas`, task 1.2).
//
// Each formula cell of `fixtures/calc/formula-calc.xlsx` (`calc-catalog.ts`) is one case. A case
// names its task, the rule of the design and the subclause it checks, and what the engine must
// give against the measured record (`fixtures/calculated.json`, `calculated.ts`):
//
// - `record`: the same type, text, and double as the measured cell.
// - `unsupported`: a reason of `packages/server/src/formula-engine/reasons.ts`, and its subject.
// - `double-arithmetic` (`DOUBLE_ARITHMETIC`): a difference that the named approximation
//   explains, as the case describes it.
// - `measured-difference`: ECMA-376 or the design states a value, and the measured cell holds
//   another one. The engine must give the stated value (`design`). The case pins the measured
//   cell exactly (`observed`) and the SHA-256 of the fixture that was measured, so a test checks
//   both, each on its own. Such a case is a difference, never an agreement with the record.
//
// `spec` is the value that ECMA-376 or the design states for a case, and a test checks that the
// record holds it. A case whose task has not landed has another current expectation
// (`currentExpect`): a call of a first-set function whose group has not landed gives
// `function-not-calculated` with that function as the subject (design D7). Each task of section
// 6 adds itself to `LANDED_TASKS`, which changes the expected values of its cases.

import {
  DOUBLE_ARITHMETIC,
  type UnsupportedReason,
} from '../../packages/server/src/formula-engine/reasons.ts';
import type { CalculatedCell } from './calculated.ts';

/** What the engine must give for a case, once its task has landed. */
export type CalcExpect =
  | { readonly kind: 'record' }
  | { readonly kind: 'unsupported'; readonly reason: UnsupportedReason; readonly subject?: string }
  | { readonly kind: typeof DOUBLE_ARITHMETIC; readonly difference: string }
  | {
      readonly kind: 'measured-difference';
      /** What the engine must give: a stated value, or `now`, the clock of the run. */
      readonly design: CalculatedCell | 'now';
      /** The measured cell, exactly as the record holds it. */
      readonly observed: CalculatedCell;
      /** The SHA-256 of the fixture that was measured. */
      readonly workbook: string;
      /** The rule that states `design`: a subclause of ECMA-376 Part 1, or a design decision. */
      readonly basis: string;
      readonly detail: string;
    }
  /** The case's task has not landed and the design gives no value before it. */
  | { readonly kind: 'pending'; readonly task: string };

/** One case: a formula cell of the fixture. */
export interface CalcCase {
  /** The task that lands the expectation. */
  readonly task: string;
  /** The design rule and the subclause that the case checks. */
  readonly rule: string;
  /** The first-set functions that the evaluation calls, outermost first. */
  readonly calls?: readonly string[];
  /** The value that ECMA-376 or the design states. */
  readonly spec?: CalculatedCell;
  readonly expect: CalcExpect;
}

/** The task of each first-set function group (tasks 6.1 to 6.5), with `INDIRECT` and `OFFSET`. */
export const FUNCTION_TASKS: ReadonlyMap<string, string> = new Map([
  ...['SUM', 'AVERAGE', 'MIN', 'MAX', 'COUNT', 'COUNTA', 'ROUND', 'ABS', 'INDIRECT', 'OFFSET'].map(
    (name) => [name, '6.1'] as const
  ),
  ...['IF', 'AND', 'OR', 'NOT', 'IFERROR'].map((name) => [name, '6.2'] as const),
  ...['CONCATENATE', 'LEN', 'LEFT', 'RIGHT', 'MID', 'UPPER', 'LOWER', 'TRIM'].map(
    (name) => [name, '6.3'] as const
  ),
  ...['VLOOKUP', 'INDEX', 'MATCH'].map((name) => [name, '6.4'] as const),
  ...['TODAY', 'NOW'].map((name) => [name, '6.5'] as const),
]);

/** The SHA-256 of the fixture that the measured differences were measured on. */
export const MEASURED_WORKBOOK = '7b784a4bb36123002835d353181f6a5d38878cddc4849c4e89ff55ff9705a595';

/** The function group tasks that have landed. Each task of section 6 adds itself. */
export const LANDED_TASKS: ReadonlySet<string> = new Set<string>();

const n = (v: string): CalculatedCell => ({ t: 'n', v });
const s = (v: string): CalculatedCell => ({ t: 'str', v });
const b = (v: boolean): CalculatedCell => ({ t: 'b', v: v ? '1' : '0' });
const e = (v: string): CalculatedCell => ({ t: 'e', v });
const RECORD: CalcExpect = { kind: 'record' };
/** A stated value that the measured cell does not hold. */
const differs = (
  basis: string,
  design: CalculatedCell | 'now',
  observed: CalculatedCell,
  detail: string
): CalcExpect => ({
  kind: 'measured-difference',
  design,
  observed,
  workbook: MEASURED_WORKBOOK,
  basis,
  detail,
});
const no = (reason: UnsupportedReason, subject?: string): CalcExpect => ({
  kind: 'unsupported',
  reason,
  ...(subject ? { subject } : {}),
});
/** A case that the record equals, with the value that the standard or the design states. */
const is = (task: string, rule: string, spec?: CalculatedCell, calls?: readonly string[]) => ({
  task,
  rule,
  ...(spec ? { spec } : {}),
  ...(calls ? { calls } : {}),
  expect: RECORD,
});
/** A case that the record decides between readings (design D5). */
const decided = (task: string, rule: string, calls?: readonly string[]) =>
  is(task, rule, undefined, calls);

const OP = 'D2 and D3, operators (Part 1, 18.17.2.2)';
const JOIN = 'D3 and D5, `&` and number to text (Part 1, 18.17.2.2)';

/** The cases, by `sheet!ref`, in the order of the catalog. */
export const CALC_CASES: ReadonlyMap<string, CalcCase> = new Map<string, CalcCase>([
  ['Ops!A1', is('3.3', `${OP}: unary minus above ^`, n('4'))],
  ['Ops!A2', is('3.3', `${OP}: ^ left to right`, n('64'))],
  ['Ops!A3', is('3.3', `${OP}: * above +`, n('7'))],
  ['Ops!A4', is('3.3', `${OP}: grouping`, n('9'))],
  ['Ops!A5', is('3.3', `${OP}: - left to right`, n('-4'))],
  ['Ops!A6', is('3.3', `${OP}: / left to right`, n('2'))],
  ['Ops!A7', is('3.3', `${OP}: ^ above *`, n('18'))],
  ['Ops!A8', is('3.3', `${OP}: % above ^`, n('2'))],
  ['Ops!A9', is('3.3', `${OP}: % divides by 100, its example`, n('0.105'))],
  ['Ops!A10', is('6.3', `${JOIN}: + above &`, s('a3'))],
  ['Ops!A11', is('6.3', `${JOIN}: + above &`, s('33'))],
  ['Ops!A12', is('6.3', `${JOIN}: & above =, a number and a text are not equal`, b(false))],
  ['Ops!A13', is('3.3', `${OP}: its example with E38 = 4 and F38 = 2`, n('21.5'))],
  ['Ops!A14', is('3.3', 'D3, division by zero (Part 1, 18.17.3)', e('#DIV/0!'))],
  ['Ops!A15', is('3.3', 'D2, number literals (Part 1, 18.17.2.1)', n('0.75'))],
  ['Ops!A16', is('3.3', 'D2, exponent literals (Part 1, 18.17.2.1)', n('2.5'))],
  ['Ops!A17', is('3.3', 'D3, a result that is not finite (Part 1, 18.17.5.4)', e('#NUM!'))],
  ['Ops!A18', is('3.3', `${OP}: its example "abc"+1`, e('#VALUE!'))],
  ['Ops!A19', is('3.3', `${OP}: its example "abc"/0`, e('#VALUE!'))],
  ['Ops!A20', is('3.3', 'D3, ASCII digits to a number (Part 1, 18.17.2.6)', n('13'))],
  ['Ops!A21', is('6.3', `${JOIN}: an integer to text`, s('12a'))],
  ['Ops!A22', is('6.3', `${JOIN}: a negative integer to text`, s('-5'))],
  ['Ops!A23', is('3.3', 'D2, a doubled quote in a string (Part 1, 18.17.2.1)', s('ab"cd'))],
  ['Ops!A24', is('3.3', `${OP}: a comparison`, b(true))],
  ['Ops!A25', is('3.3', 'D2, a logical constant (Part 1, 18.17.2.1)', b(true))],
  ['Ops!A26', is('3.3', 'D2, an error constant (Part 1, 18.17.2.1)', e('#N/A'))],
  ['Ops!A27', is('3.3', 'D3, an ordered comparison of ASCII text', b(true))],
  ['Ops!A28', is('3.3', `${OP}: a comparison`, b(true))],
  [
    'Errors!B1',
    {
      task: '4.1',
      rule: 'D3, a reference to a stored error value (Part 1, 18.17.3)',
      expect: differs(
        'Part 1, 18.17.3 and design D3: a cell that holds an error value gives that error value',
        e('#REF!'),
        e('#NAME?'),
        'A1 stores #REF! (t="e"). The measured calculation reads the stored #REF! as the formula #ref!, a name, so the cell holds #NAME?.'
      ),
    },
  ],
  [
    'Errors!D1',
    is('6.4', 'D5, INDEX past the bounds of its array (18.17.7.166)', e('#REF!'), ['INDEX']),
  ],
  ['Errors!B2', is('4.1', 'D3, a reference to a stored #NAME? (Part 1, 18.17.3)', e('#NAME?'))],
  ['Errors!D2', is('6.4', 'D3, a reference to a calculated #REF! (Part 1, 18.17.3)', e('#REF!'))],
  [
    'Errors!B3',
    {
      task: '4.1',
      rule: 'D3, an operator with one error operand returns it (Part 1, 18.17.2.2)',
      expect: differs(
        'Part 1, 18.17.2.2: an operator with one error operand gives that error value',
        e('#REF!'),
        e('#NAME?'),
        'A1 stores #REF!, so A1+1 is #REF!. The measured cell holds #NAME?, as Errors!B1 does.'
      ),
    },
  ],
  ['Errors!D3', is('6.4', 'D3, an operator on a calculated #REF! (Part 1, 18.17.2.2)', e('#REF!'))],
  ['Errors!B4', is('4.1', 'D3, an operator on a stored #NAME? (Part 1, 18.17.2.2)', e('#NAME?'))],
  [
    // The record holds #VALUE!, where OFFSET (18.17.7.245) gives #REF! outside the worksheet. The
    // engine gives OFFSET `dynamic-range`, so the measured value is not compared.
    'Errors!D4',
    {
      task: '6.1',
      rule: 'D5, OFFSET (18.17.7.245)',
      calls: ['OFFSET'],
      expect: no('outside-subset', 'dynamic-range'),
    },
  ],
  [
    'Errors!B5',
    {
      task: '3.3',
      rule: 'D2, the error constant #REF! (Part 1, 18.17.2.1)',
      expect: differs(
        'Part 1, 18.17.2.1 and 18.17.3: #REF! is an error constant',
        e('#REF!'),
        e('#NAME?'),
        'The measured calculation reads the constant #REF! as the formula #ref!, a name, so the cell holds #NAME?.'
      ),
    },
  ],
  [
    'Errors!D5',
    {
      task: '6.1',
      rule: 'D6, the reader of an unsupported cell',
      expect: no('input-not-calculated', 'D4'),
    },
  ],
  ['Errors!B6', is('3.3', 'D2, the error constant #NAME? (Part 1, 18.17.2.1)', e('#NAME?'))],
  ['PowZeroZero!A1', decided('3.3', `${OP}: no rule for 0^0; POWER (18.17.7.255) gives #DIV/0!`)],
  ['PowZeroNegative!A1', decided('3.3', `${OP}: no rule for 0^-1`)],
  ['TruePlusOne!A1', decided('3.3', `${OP}: a logical operand of +`)],
  ['NumberLessText!A1', decided('3.3', 'D3, numbers before text')],
  ['TextEqualCase!A1', decided('3.3', 'D3, ASCII text equality without case')],
  ['TextLessCase!A1', decided('3.3', 'D3, ASCII text order by the upper-case form')],
  ['TextLessSpace!A1', decided('3.3', 'D3, U+0020 in an ordered comparison')],
  ['DigitLessLetter!A1', decided('3.3', 'D3, digits before letters')],
  ['TwoErrors!A1', decided('3.3', `${OP}: two different errors, the left one`)],
  [
    'UnionIntersection!E5',
    {
      task: '6.1',
      rule: 'D2, union binds tighter than intersection (Part 1, 18.17.2.2)',
      calls: ['SUM'],
      expect: differs(
        'Part 1, 18.17.2.2 and design D2: union binds tighter than intersection',
        n('16'),
        n('23'),
        'By the order of 18.17.2.2 and D2, (A1:A3,B1:B3) meets B2:C2 at B2 only: 16. The measured cell holds 23, the sum of A1:A3 and B2.'
      ),
    },
  ],
  ['UnionOverlap!C1', decided('6.1', 'D4, an overlapping union counts each area', ['SUM'])],
  ['RangeOperatorInside!C2', decided('4.1', 'D4, an operator on a range (Part 1, 18.17.2.4)')],
  ['RangeOperatorOutside!C5', decided('4.1', 'D4, an operator on a range (Part 1, 18.17.2.4)')],
  ['RangeResultInside!C2', decided('4.1', 'D4, a range as the result (Part 1, 18.17.2.7)')],
  ['RangeResultOutside!C5', decided('4.1', 'D4, a range as the result (Part 1, 18.17.2.7)')],
  ['AbsRangeInside!C2', decided('6.1', 'D4, implicit intersection (Part 1, 18.17.2.4)', ['ABS'])],
  ['AbsRangeOutside!C5', decided('6.1', 'D4, implicit intersection (Part 1, 18.17.2.4)', ['ABS'])],
  ['SumIfRange!C2', decided('6.2', 'D5, IF in the parameter kind of SUM', ['SUM', 'IF'])],
  [
    'SumAbsArray!A1',
    {
      task: '6.1',
      rule: 'D4, an element-by-element operation inside SUM (Part 1, 18.17.2.4)',
      calls: ['SUM', 'ABS'],
      expect: no('outside-subset', 'array-operation'),
    },
  ],
  [
    'IferrorEmptyValue!C1',
    decided('6.2', 'D5, an empty value of IFERROR (18.17.7.148)', ['IFERROR']),
  ],
  ['IferrorEmptyFallback!C1', decided('6.2', 'D5, an empty fallback of IFERROR', ['IFERROR'])],
  ['SumIferrorRange!C2', decided('6.2', 'D5, IFERROR over a range in SUM', ['SUM', 'IFERROR'])],
  ['MidPastEnd!A1', decided('6.3', 'D5, MID past the end and its example (18.17.7.210)', ['MID'])],
  ['MidStartPastEnd!A1', decided('6.3', 'D5, MID from past the end (18.17.7.210)', ['MID'])],
  ['CountaText!C1', decided('6.1', 'D5, COUNTA and text in a range (18.17.7.53)', ['COUNTA'])],
  ['OrText!C1', decided('6.2', 'D5, OR with no logical value (18.17.7.246)', ['OR'])],
  ['VlookupCase!C1', decided('6.4', 'D5, an approximate match of text without case', ['VLOOKUP'])],
  ['VlookupEmptyKey!C1', decided('6.4', 'D5, an exact match skips an empty key', ['VLOOKUP'])],
  ['MatchEmptyFour!C1', decided('6.4', 'D5, an empty lookup value, exact', ['MATCH'])],
  ['MatchEmptyFour!B3', is('3.3', 'an empty text result', s(''))],
  ['MatchEmptyThree!C1', decided('6.4', 'D5, an empty lookup value, exact', ['MATCH'])],
  ['MatchEmptyThree!B2', is('3.3', 'an empty text result', s(''))],
  ['VlookupEmptyApprox!C1', decided('6.4', 'D5, an empty lookup value, approximate', ['VLOOKUP'])],
  // The fraction cases: the record truncates toward zero, and checks the sign of the value before
  // truncation (LEFT of -0.5 is #VALUE!, ROUND of 15 to -0.6 digits is 15).
  ['LeftFraction!A1', decided('6.3', 'D5, a count with a fraction', ['LEFT'])],
  ['MidFraction!A1', decided('6.3', 'D5, a position with a fraction', ['MID'])],
  ['IndexFraction!C1', decided('6.4', 'D5, a position with a fraction', ['INDEX'])],
  ['RoundFraction!A1', decided('6.1', 'D5, digits with a fraction', ['ROUND'])],
  ['RoundNegativeFraction!A1', decided('6.1', 'D5, negative digits with a fraction', ['ROUND'])],
  ['LeftNegativeFraction!A1', decided('6.3', 'D5, a negative count with a fraction', ['LEFT'])],
  ['EmptyCompare!B1', is('3.3', 'D3, an empty operand compares as 0', b(true))],
  ['EmptyCompare!C1', is('3.3', 'D3, an empty operand compares as ""', b(true))],
  ['EmptyCompare!D1', is('3.3', 'D3, an empty operand compares as FALSE', b(true))],
  [
    'Doubles!A1',
    {
      task: '3.3',
      rule: 'D3, a result near zero after a subtraction (Part 1, 18.17.5.2)',
      expect: {
        kind: DOUBLE_ARITHMETIC,
        difference:
          'The record holds 0. The doubles of 0.1+0.2-0.3 give 2^-54, and the engine never rounds a result at 15 significant digits.',
      },
    },
  ],
  [
    'Doubles!A2',
    {
      task: '3.3',
      rule: 'D3, two numbers equal at 15 significant digits (Part 1, 18.17.5.2)',
      expect: {
        kind: DOUBLE_ARITHMETIC,
        difference:
          'The record holds TRUE. The doubles of 0.1+0.2 and 0.3 differ, so the engine gives FALSE.',
      },
    },
  ],
  [
    'Doubles!A3',
    {
      task: '3.3',
      rule: 'D3, a literal with more than 15 digits (Part 1, 18.17.5.4)',
      expect: {
        kind: DOUBLE_ARITHMETIC,
        difference:
          'The record holds 1.23456789012346E+017, the value at 15 significant digits. The engine gives the double nearest to the literal, which is equal to it at 15 significant digits.',
      },
    },
  ],
  [
    // 18.17.5.4 picks the smaller magnitude, 4503599627370497. The record holds the even double,
    // as the engine reads it (D3), so the case expects the record.
    'Doubles!A4',
    is('3.3', 'D3, a literal halfway between two doubles (Part 1, 18.17.5.3 and 18.17.5.4)'),
  ],
  [
    'TextConversion!B1',
    { task: '6.3', rule: `${JOIN}: a fraction to text`, expect: no('text-conversion') },
  ],
  ['TextConversion!B2', is('6.3', `${JOIN}: an integer to text`, s('Total 12'))],
  [
    'TextConversion!B3',
    {
      task: '3.3',
      rule: 'D3, text with a decimal point to a number (Part 1, 18.17.2.6)',
      expect: no('text-conversion'),
    },
  ],
  [
    'TextConversion!B4',
    { task: '6.3', rule: `${JOIN}: a logical value to text`, expect: no('text-conversion') },
  ],
  [
    'TextConversion!B5',
    { task: '6.3', rule: `${JOIN}: an integer of 10^15 to text`, expect: no('text-conversion') },
  ],
  [
    'TextConversion!B6',
    { task: '3.3', rule: 'D3, text equality outside ASCII', expect: no('text-locale') },
  ],
  ['Refs!D1', is('6.1', 'D4, a whole column reads its existing cells', n('7'), ['SUM'])],
  ['Refs!D2', is('6.1', 'D4, intersection (Part 1, 18.17.2.2)', n('16'), ['SUM'])],
  ['Refs!D3', is('6.1', 'D4, an empty intersection (Part 1, 18.17.3)', e('#NULL!'), ['SUM'])],
  [
    'Refs!D4',
    {
      task: '4.1',
      rule: 'D4, an undefined sheet',
      expect: differs(
        'Design D4: an undefined sheet is #REF! (Part 1, 18.17.3)',
        e('#REF!'),
        e('#NAME?'),
        'Design D4 and the spec give #REF! for an undefined sheet (18.17.3, a reference that cannot be evaluated). The measured cell holds #NAME?.'
      ),
    },
  ],
  ['Refs!D5', is('4.2', 'D4, an undefined name (Part 1, 18.17.3)', e('#NAME?'))],
  [
    'Refs!D6',
    {
      task: '6.1',
      rule: 'D4, an element-by-element operation inside SUM',
      calls: ['SUM'],
      expect: no('outside-subset', 'array-operation'),
    },
  ],
  [
    'Refs!D7',
    {
      task: '6.1',
      rule: 'D4, several areas where one value is expected',
      calls: ['ABS'],
      expect: no('outside-subset', 'array-operation'),
    },
  ],
  ['Refs!D8', is('4.1', 'D4, a quoted sheet prefix (Part 1, 18.17.2.3)', n('42'))],
  ['NameLocal!B1', is('4.2', 'D4, the sheet scope first (Part 1, 18.2.5)', n('6'))],
  ['NameBook!B1', is('4.2', 'D4, the workbook scope (Part 1, 18.2.5)', n('10'))],
  ['NameBook!C1', is('4.2', 'D4, a sheet-qualified name', n('21'))],
  [
    'NameBook!D1',
    {
      task: '4.2',
      rule: 'D4, a name that holds a formula',
      expect: no('outside-subset', 'complex-name'),
    },
  ],
  ['NameBook!E1', is('6.1', 'D4, a simple whole-column name', n('5'), ['SUM'])],
  ['Functions!C1', is('6.1', 'D5, SUM (18.17.7.306)', n('6'), ['SUM'])],
  ['Functions!C2', is('6.1', 'D5, AVERAGE (18.17.7.18)', n('2'), ['AVERAGE'])],
  ['Functions!C3', is('6.1', 'D5, MIN (18.17.7.212)', n('1'), ['MIN'])],
  ['Functions!C4', is('6.1', 'D5, MAX (18.17.7.205)', n('3'), ['MAX'])],
  [
    'Functions!C5',
    {
      task: '6.1',
      rule: 'D5, COUNT ignores a logical value in a range (18.17.7.52)',
      calls: ['COUNT'],
      expect: differs(
        'Part 1, 18.17.7.52: COUNT ignores a logical value in a reference',
        n('3'),
        n('4'),
        'COUNT (18.17.7.52) ignores the logical value in A5, as its example COUNT(10,E2) does: 3. The measured cell holds 4.'
      ),
    },
  ],
  ['Functions!C6', is('6.1', 'D5, COUNTA counts each argument (18.17.7.53)', n('3'), ['COUNTA'])],
  ['Functions!C7', is('6.1', 'D3, ROUND half away from zero (18.17.7.278)', n('2.68'), ['ROUND'])],
  ['Functions!C8', is('6.1', 'D5, ROUND, its example (18.17.7.278)', n('-1.48'), ['ROUND'])],
  ['Functions!C9', is('6.1', 'D5, ROUND, its example (18.17.7.278)', n('20'), ['ROUND'])],
  ['Functions!C10', is('6.1', 'D5, ABS (18.17.7.1)', n('2.5'), ['ABS'])],
  ['Functions!C11', is('6.2', 'D5, IF (18.17.7.147)', s('pos'), ['IF'])],
  ['Functions!C12', is('6.2', 'D5, AND (18.17.7.9)', b(true), ['AND'])],
  ['Functions!C13', is('6.2', 'D5, OR (18.17.7.246)', b(false), ['OR'])],
  ['Functions!C14', is('6.2', 'D5, NOT (18.17.7.233)', b(true), ['NOT'])],
  ['Functions!C15', is('6.2', 'D5, IFERROR (18.17.7.148)', s('e'), ['IFERROR'])],
  ['Functions!C16', is('6.3', 'D5, CONCATENATE (18.17.7.46)', s('a1b'), ['CONCATENATE'])],
  ['Functions!C17', is('6.3', 'D5, LEN (18.17.7.193)', n('3'), ['LEN'])],
  ['Functions!C18', is('6.3', 'D5, LEFT, its example (18.17.7.191)', s('ab'), ['LEFT'])],
  ['Functions!C19', is('6.3', 'D5, RIGHT (18.17.7.275)', s('ef'), ['RIGHT'])],
  ['Functions!C20', is('6.3', 'D5, MID, its example (18.17.7.210)', s('cd'), ['MID'])],
  ['Functions!C21', is('6.3', 'D5, UPPER of ASCII (18.17.7.335)', s('ABC'), ['UPPER'])],
  ['Functions!C22', is('6.3', 'D5, LOWER of ASCII (18.17.7.203)', s('abc'), ['LOWER'])],
  ['Functions!C23', is('6.3', 'D5, TRIM of U+0020 (18.17.7.329)', s('a b'), ['TRIM'])],
  [
    'Functions!C24',
    {
      task: '6.3',
      rule: 'D5, a length from the file (18.17.7.191)',
      calls: ['LEFT'],
      expect: differs(
        'Part 1, 18.17.7.191: LEFT extracts the whole string past its length',
        s('t'),
        e('#VALUE!'),
        'LEFT (18.17.7.191) extracts the whole string when number-chars exceeds its length: the text of A4, t. The measured cell holds #VALUE!.'
      ),
    },
  ],
  ['Functions!C25', is('6.2', 'D5, IF reads only its branch', n('1'), ['IF'])],
  ['Functions!C26', is('6.3', 'D5, LEFT counts 1 by default (18.17.7.191)', s('a'), ['LEFT'])],
  [
    'Functions!C27',
    is('6.3', 'D5, MID with start-pos below 1 (18.17.7.210)', e('#VALUE!'), ['MID']),
  ],
  [
    'Functions!C28',
    is('6.3', 'D5, LEFT with a negative count (18.17.7.191)', e('#VALUE!'), ['LEFT']),
  ],
  [
    'Functions!C29',
    {
      task: '6.1',
      rule: 'D5, a function outside the first set',
      expect: no('function-not-calculated', 'SIGN'),
    },
  ],
  ['Lookups!L1', is('6.4', 'D5, an exact match with a wildcard (18.17.7.204)', n('2'), ['MATCH'])],
  [
    'Lookups!L2',
    {
      task: '6.4',
      rule: 'D5, an approximate match over unsorted keys',
      calls: ['VLOOKUP'],
      expect: no('unsorted-lookup'),
    },
  ],
  [
    'Lookups!L3',
    {
      task: '6.4',
      rule: 'D5, an approximate match over keys of two types',
      calls: ['VLOOKUP'],
      expect: no('unsorted-lookup'),
    },
  ],
  ['Lookups!L4', is('6.4', 'D5, an approximate match (18.17.7.343)', n('20'), ['VLOOKUP'])],
  ['Lookups!L5', is('6.4', 'D5, an exact match (18.17.7.343)', n('30'), ['VLOOKUP'])],
  ['Lookups!L6', is('6.4', 'D5, INDEX (18.17.7.166)', n('20'), ['INDEX'])],
  ['Lookups!L7', is('6.4', 'D5, MATCH (18.17.7.204)', n('3'), ['MATCH'])],
  [
    'Dynamic!B1',
    {
      task: '6.1',
      rule: 'D5, INDIRECT (18.17.7.167)',
      calls: ['INDIRECT'],
      expect: no('outside-subset', 'dynamic-range'),
    },
  ],
  [
    'Dynamic!C1',
    {
      task: '6.1',
      rule: 'D6, the reader of an unsupported cell',
      expect: no('input-not-calculated', 'B1'),
    },
  ],
  [
    'Dynamic!D1',
    {
      task: '6.1',
      rule: 'D5, OFFSET (18.17.7.245)',
      calls: ['OFFSET'],
      expect: no('outside-subset', 'dynamic-range'),
    },
  ],
  // The record takes its now from Time!A1, so the engine, given that now, gives it exactly.
  ['Time!A1', is('6.5', 'D5, NOW is the now of the run (18.17.7.234)', undefined, ['NOW'])],
  [
    'Time!A2',
    {
      task: '6.5',
      rule: 'D5, NOW is the now of the run (18.17.7.234)',
      calls: ['NOW'],
      expect: differs(
        'Designs D1 and D5: NOW is the now that the caller injects, one for each run',
        'now',
        n('46375.8788445125'),
        'The engine gives every NOW of a run the one now that the caller injects (D1 and D5), here the now of the record, read from Time!A1. The measured cell holds a later instant.'
      ),
    },
  ],
  [
    'Time!A3',
    is('6.5', 'D5, TODAY is the integer part of now (18.17.7.326, 18.17.4.1)', n('46375'), [
      'TODAY',
    ]),
  ],
  ['Shared!B1', is('3.2', 'D1, a shared formula master (Part 1, 18.3.1.40)', n('2'))],
  ['Shared!B2', is('3.2', 'D1, a shared formula child gives the moved text', n('4'))],
  ['Shared!B3', is('3.2', 'D1, a shared formula child gives the moved text', n('6'))],
  [
    'ArrayRange!A1',
    {
      task: '3.2',
      rule: 'D1, an array formula (Part 1, 18.17.2.7)',
      expect: no('outside-subset', 'array-formula'),
    },
  ],
  [
    'ArrayRange!B1',
    {
      task: '6.1',
      rule: 'D1, a cell inside an array formula range is unknown',
      calls: ['SUM'],
      expect: no('unknown-input', 'A2'),
    },
  ],
]);

/** The value that a `measured-difference` requires, with `now` read as the now of the record. */
export function designValue(design: CalculatedCell | 'now', now: number): CalculatedCell {
  return design === 'now' ? { t: 'n', v: String(now) } : design;
}

/**
 * The expectation of a case now: `function-not-calculated` for the first call whose group has not
 * landed; `pending` when only its task has not landed (the `&` operator of task 6.3); else its
 * expectation.
 */
export function currentExpect(c: CalcCase, landed: ReadonlySet<string> = LANDED_TASKS): CalcExpect {
  for (const name of c.calls ?? []) {
    const task = FUNCTION_TASKS.get(name);
    if (task && !landed.has(task)) return no('function-not-calculated', name);
  }
  if (c.task.startsWith('6.') && !landed.has(c.task)) {
    if (c.expect.kind === 'unsupported' && c.expect.reason === 'function-not-calculated')
      return c.expect;
    return { kind: 'pending', task: c.task };
  }
  return c.expect;
}
