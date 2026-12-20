// The calculation fixture `formula-calc` of design D7 (change `workbook-formulas`, task 1.1).
//
// It holds the formula cells that the measured record (`fixtures/calculated.json`) records, and
// their inputs. Every formula cell has an `x:f` and no `x:v`, and `x:calcPr` has
// `fullCalcOnLoad="1"` (ECMA-376 Part 1, 18.2.2), so a consumer that calculates it on load
// writes the calculated `x:v` (18.3.1.96) and `x:c/@t` (`ST_CellType`, 18.18.11) of each cell.
// `x:calcPr` is a `CT_CalcPr`, and each `x:f` is a `CT_CellFormula` (sml.xsd), which extends
// `ST_Formula` (18.3.1.40).
// The cells of each x:row (CT_Row, 18.3.1.73) use x:c (CT_Cell, 18.3.1.4).
// A stored error has x:v (s:ST_Xstring, 18.3.1.96). An uncached formula omits x:v.
// The fixture has no cached value, no external part or link, no connection, no query, and no
// macro. It is outside `FIXTURES` (`catalog.ts`): it has no reference PDF, and it is not
// rendered. `bun run fixtures:build` writes it, `bun run fixtures:check` compares it, and
// `bun run validate:xsd` validates it, original, saved, and edited.
//
// Each case that decides between two readings is on its own worksheet, with its own inputs and
// one formula cell, so each reading gives a different result. The comment of each such sheet
// names the readings. Cases that ECMA-376 or the design specify share a worksheet.
//
// The citations: the formula grammar and operators, 18.17.2 and 18.17.2.2; constants, 18.17.2.1;
// cell references, 18.17.2.3; multi-value arguments and implicit intersection, 18.17.2.4; names,
// 18.17.2.5 and `definedName` (`CT_DefinedName`), 18.2.5; text to number, 18.17.2.6; single-cell
// formulas, 18.17.2.7; error values, 18.17.3; serial date-times, 18.17.4.1; literals,
// 18.17.5.3 and 18.17.5.4; the functions, 18.17.7; a shared or array formula (`x:f/@t`,
// `ST_CellFormulaType`), 18.3.1.40.

import { join } from 'node:path';
import { c, esc, row, type FixtureWorkbook } from './builder.ts';
import { cellKey, parseCellRef } from '../../packages/core/src/store/index.ts';

/** The name of the calculation fixture. */
export const CALC_FIXTURE = 'formula-calc';
/** Its path from the repository root. */
export const CALC_FIXTURE_PATH = join('fixtures', 'calc', `${CALC_FIXTURE}.xlsx`);
/**
 * `x:calcPr` (`CT_CalcPr`, ECMA-376 Part 1, 18.2.2): a full calculation on load, so a consumer
 * writes each `x:v`.
 */
export const CALC_PR = 'calcId="191029" fullCalcOnLoad="1"';

/** One cell of a calculation sheet. */
export type CalcCell =
  /** A stored value: a number, an inline string, or a logical value. */
  | { readonly ref: string; readonly value: number | string | boolean }
  /** A stored error value (`t="e"`). */
  | { readonly ref: string; readonly error: string }
  /** An `x:c` with a cell format and no value. */
  | { readonly ref: string; readonly styled: true }
  | CalcFormulaCell;

/** A formula cell: the text of `x:f` without `=`. Each formula cell is measured. */
export interface CalcFormulaCell {
  readonly ref: string;
  /** The formula text. For a shared formula child, the moved text of its master (design D1). */
  readonly formula: string;
  /** An input of the case on its sheet, not the case itself. */
  readonly input?: true;
  /** A shared formula: the master has `ref`, a child has none. */
  readonly shared?: { readonly si: number; readonly ref?: string };
  /** An array formula over this range. */
  readonly array?: string;
}

/** One worksheet of the fixture. */
export interface CalcSheet {
  readonly name: string;
  /** The sheet holds one case that decides between readings, named here. */
  readonly decides?: string;
  readonly cells: readonly CalcCell[];
}

const v = (ref: string, value: number | string | boolean): CalcCell => ({ ref, value });
const f = (ref: string, formula: string): CalcFormulaCell => ({ ref, formula });
const input = (ref: string, formula: string): CalcFormulaCell => ({ ref, formula, input: true });
/** A sheet with one formula cell `A1` and no input. */
const one = (name: string, formula: string, decides?: string): CalcSheet => ({
  name,
  ...(decides ? { decides } : {}),
  cells: [f('A1', formula)],
});
/** A column of values from `A1` down. */
const column = (col: string, values: readonly (number | string | boolean)[]): CalcCell[] =>
  values.map((value, i) => v(`${col}${i + 1}`, value));
/**
 * A lookup case of task 6.4: A1:A3 = 1, 2, 3, B1:B3 = 10, 20, 30, C1:E1 = 7, 8, 9, and one
 * formula cell.
 */
const lookup = (name: string, ref: string, formula: string, decides: string): CalcSheet => ({
  name,
  decides,
  cells: [
    ...column('A', [1, 2, 3]),
    ...column('B', [10, 20, 30]),
    v('C1', 7),
    v('D1', 8),
    v('E1', 9),
    f(ref, formula),
  ],
});

/**
 * Task 6.4: the result of VLOOKUP (18.17.7.343) inside an aggregate. SUM (18.17.7.306), COUNT
 * (18.17.7.52), AVERAGE (18.17.7.18), and COUNTA (18.17.7.53) count a direct argument and a value
 * in a reference by different rules, so the record decides how they read the result. Each source
 * is a reference A1:B1 with A1 = 1 and B1 = TRUE, text "3", or no cell, or the array of the same
 * values.
 */
const NESTED_SOURCES: readonly (readonly [string, string, boolean | string | null])[] = [
  ['LogicalRef', 'A1:B1', true],
  ['LogicalArray', '{1,TRUE}', null],
  ['TextRef', 'A1:B1', '3'],
  ['TextArray', '{1,"3"}', null],
  ['EmptyRef', 'A1:B1', null],
];
/** The aggregate around VLOOKUP, by the prefix of the sheet name; '' is VLOOKUP alone. */
const NESTED_WRAPPERS: readonly (readonly [string, string])[] = [
  ['', ''],
  ['Sum', 'SUM'],
  ['Count', 'COUNT'],
  ['Average', 'AVERAGE'],
  ['Counta', 'COUNTA'],
];
const nestedLookups = (): CalcSheet[] =>
  NESTED_SOURCES.flatMap(([source, table, b1]) =>
    NESTED_WRAPPERS.map(([prefix, fn]): CalcSheet => {
      const lookup = `VLOOKUP(1,${table},2,FALSE)`;
      return {
        name: `${prefix}Vlookup${source}`,
        decides: fn
          ? `readings: the result of VLOOKUP read as a direct argument of ${fn}, or as a value in a reference`
          : 'readings: the selected value, or 0 or "" for an empty cell',
        cells: [
          ...(table === 'A1:B1' ? [v('A1', 1)] : []),
          ...(b1 === null ? [] : [v('B1', b1)]),
          f('E1', fn ? `${fn}(${lookup})` : lookup),
        ],
      };
    })
  );

/** The worksheets, in order. Sheet names fold to distinct keys. */
export const CALC_SHEETS: readonly CalcSheet[] = [
  {
    // Operators, precedence, association, constants, and literals that ECMA-376 or the design
    // specify (18.17.2.1, 18.17.2.2, 18.17.5.4, and D3).
    name: 'Ops',
    cells: [
      f('A1', '-2^2'),
      f('A2', '2^3^2'),
      f('A3', '1+2*3'),
      f('A4', '(1+2)*3'),
      f('A5', '1-2-3'),
      f('A6', '12/3/2'),
      f('A7', '2*3^2'),
      f('A8', '4^50%'),
      f('A9', '10.5%'),
      f('A10', '"a"&1+2'),
      f('A11', '1+2&3'),
      f('A12', '1&2=12'),
      f('A13', '((-1+4^2)*3-2)/2'),
      f('A14', '1/0'),
      f('A15', '.5+.25'),
      f('A16', '2.5E-3*1E3'),
      f('A17', '1E+300*1E+10'),
      f('A18', '"abc"+1'),
      f('A19', '"abc"/0'),
      f('A20', '"12"+1'),
      f('A21', '12&"a"'),
      f('A22', '-5&""'),
      f('A23', '"ab""cd"'),
      f('A24', '1<>2'),
      f('A25', 'TRUE'),
      f('A26', '#N/A'),
      f('A27', '"b">"a"'),
      f('A28', '3>=3'),
    ],
  },
  {
    // Error values (18.17.3) that propagate: two stored error inputs (`t="e"`), a reference to
    // each, an operator on each, and each error constant. A reference and an operator read the
    // #REF! from INDEX past the end of the array (18.17.7.166). A direct reference reads the
    // result of OFFSET outside the worksheet (18.17.7.245).
    name: 'Errors',
    cells: [
      { ref: 'A1', error: '#REF!' },
      { ref: 'A2', error: '#NAME?' },
      f('B1', 'A1'),
      f('B2', 'A2'),
      f('B3', 'A1+1'),
      f('B4', 'A2+1'),
      f('B5', '#REF!'),
      f('B6', '#NAME?'),
      v('C1', 1),
      v('C2', 2),
      f('D1', 'INDEX(C1:C2,3)'),
      f('D2', 'D1'),
      f('D3', 'D1+1'),
      f('D4', 'OFFSET(C1,-1,0)'),
      f('D5', 'D4'),
    ],
  },
  // 18.17.7.255 gives #DIV/0! for POWER at x = 0 and y <= 0; 18.17.2.2 gives no rule for `^`.
  one('PowZeroZero', '0^0', 'readings: 1, #DIV/0!, or #NUM!'),
  one('PowZeroNegative', '0^-1', 'readings: #DIV/0! or #NUM!'),
  // 18.17.2.2: an operand that ECMA-376 does not specify gives #VALUE!.
  one('TruePlusOne', 'TRUE+1', 'readings: 2 or #VALUE!'),
  one('NumberLessText', '1<"a"', 'readings: TRUE, FALSE, or #VALUE!'),
  one('TextEqualCase', '"a"="A"', 'readings: TRUE (no case) or FALSE (by code unit)'),
  one('TextLessCase', '"a"<"B"', 'readings: TRUE (upper case) or FALSE (by code unit)'),
  one('TextLessSpace', '"a b"<"ab"', 'readings: TRUE (U+0020 first) or FALSE (spaces ignored)'),
  one('DigitLessLetter', '"1"<"a"', 'readings: TRUE (digits first) or FALSE'),
  // 18.17.2.2 leaves the result of two different errors unspecified (D3).
  one('TwoErrors', '#N/A+#VALUE!', 'readings: #N/A (left) or #VALUE! (right)'),
  {
    // 18.17.2.2: union `,` is above intersection (a space). Union first: (A1:A3,B1:B3) meets
    // B2:C2 at B2, 16. Intersection first: A1:A3 and B2, 23.
    name: 'UnionIntersection',
    decides: 'readings: 16 (union first) or 23 (intersection first)',
    cells: [...column('A', [1, 2, 4]), ...column('B', [8, 16, 32]), v('C2', 64)].concat([
      f('E5', 'SUM((A1:A3,B1:B3 B2:C2))'),
    ]),
  },
  {
    // The overlapping union counts A1 once for each area, 10, or once, 5.
    name: 'UnionOverlap',
    decides: 'readings: 10 (each area) or 5 (each cell once)',
    cells: [v('A1', 5), f('C1', 'SUM((A1,A1))')],
  },
  // An operator on a multi-cell range, and a range as the result (18.17.2.4 and 18.17.2.7, D4):
  // element by element and the first value give 2 in C2, implicit intersection gives 3 in C2 and
  // #VALUE! in C5.
  {
    name: 'RangeOperatorInside',
    decides: 'readings: 2 (first value), 3 (implicit intersection)',
    cells: [...column('A', [1, 2, 3]), f('C2', 'A1:A3+1')],
  },
  {
    name: 'RangeOperatorOutside',
    decides: 'readings: 2 (first value) or #VALUE! (implicit intersection)',
    cells: [...column('A', [1, 2, 3]), f('C5', 'A1:A3+1')],
  },
  {
    name: 'RangeResultInside',
    decides: 'readings: 1 (first value), 2 (implicit intersection)',
    cells: [...column('A', [1, 2, 3]), f('C2', 'A1:A3')],
  },
  {
    name: 'RangeResultOutside',
    decides: 'readings: 1 (first value) or #VALUE! (implicit intersection)',
    cells: [...column('A', [1, 2, 3]), f('C5', 'A1:A3')],
  },
  // A range where a function expects one value: 18.17.2.4 allows the first element or the
  // implicit intersection, and D4 uses the implicit intersection.
  {
    name: 'AbsRangeInside',
    decides: 'readings: 1 (first element) or 2 (implicit intersection)',
    cells: [...column('A', [-1, -2, -3]), f('C2', 'ABS(A1:A3)')],
  },
  {
    name: 'AbsRangeOutside',
    decides: 'readings: 1 (first element) or #VALUE! (implicit intersection)',
    cells: [...column('A', [-1, -2, -3]), f('C5', 'ABS(A1:A3)')],
  },
  {
    // IF returns its range in the parameter kind of SUM: 7. Implicit intersection gives 2.
    name: 'SumIfRange',
    decides: 'readings: 7 (the range) or 2 (implicit intersection)',
    cells: [...column('A', [1, 2, 4]), f('C2', 'SUM(IF(TRUE,A1:A3))')],
  },
  one('SumAbsArray', 'SUM(ABS({-1,-2,3}))', 'readings: 6 (element by element) or 1 (first)'),
  {
    // 18.17.7.148 reads an empty value as "", D3 as 0.
    name: 'IferrorEmptyValue',
    decides: 'readings: "" or 0',
    cells: [f('C1', 'IFERROR(A1,0)')],
  },
  {
    name: 'IferrorEmptyFallback',
    decides: 'readings: "" or 0',
    cells: [f('C1', 'IFERROR(1/0,A1)')],
  },
  {
    // Element by element: 5. Implicit intersection in row 2: 0. First element: 2.
    name: 'SumIferrorRange',
    decides: 'readings: 5, 0, or 2',
    cells: [
      v('A1', 2),
      { ref: 'A2', error: '#DIV/0!' },
      v('A3', 3),
      f('C2', 'SUM(IFERROR(A1:A3,0))'),
    ],
  },
  // 18.17.7.210 extracts the whole string past the end; its example gives def.
  one('MidPastEnd', 'MID("abcdef",4,5)', 'readings: def or abcdef'),
  one('MidStartPastEnd', 'MID("abc",5,1)', 'readings: "" or abc'),
  {
    // 18.17.7.53 counts text values and also ignores text in a range: 3 or 2.
    name: 'CountaText',
    decides: 'readings: 3 (text counted) or 2 (text ignored)',
    cells: [...column('A', [1, 'x', 3]), f('C1', 'COUNTA(A1:A3)')],
  },
  {
    // 18.17.7.246 does not specify OR with no logical values.
    name: 'OrText',
    decides: 'readings: FALSE or #VALUE!',
    cells: [...column('A', ['a', 'b']), f('C1', 'OR(A1:A2)')],
  },
  {
    // An approximate lookup of text without case gives 2; by code unit, "B" sorts before "a".
    name: 'VlookupCase',
    decides: 'readings: 2 (no case) or #N/A (by code unit)',
    cells: [...column('A', ['a', 'b', 'c']), ...column('B', [1, 2, 3])].concat([
      f('C1', 'VLOOKUP("B",A1:B3,2,TRUE)'),
    ]),
  },
  {
    // An exact match: an empty key read as 0 gives 1; a skipped empty key gives 2.
    name: 'VlookupEmptyKey',
    decides: 'readings: 1 (empty key is 0) or 2 (empty key skipped)',
    cells: [
      { ref: 'A1', styled: true },
      v('A2', 0),
      v('B1', 1),
      v('B2', 2),
      f('C1', 'VLOOKUP(0,A1:B3,2,FALSE)'),
    ],
  },
  {
    // An empty lookup value read as 0 gives 2, as "" gives 3, as FALSE gives 4, else #N/A.
    name: 'MatchEmptyFour',
    decides: 'readings: 2 (0), 3 (""), 4 (FALSE), or #N/A',
    cells: [
      v('B1', 1),
      v('B2', 0),
      input('B3', '""'),
      v('B4', false),
      f('C1', 'MATCH(A1,B1:B4,0)'),
    ],
  },
  {
    // An empty lookup value read as "" gives 2, as 0 gives 3, else #N/A.
    name: 'MatchEmptyThree',
    decides: 'readings: 2 (""), 3 (0), or #N/A',
    cells: [v('B1', 1), input('B2', '""'), v('B3', 0), f('C1', 'MATCH(A1,B1:B3,0)')],
  },
  {
    // An approximate match of an empty lookup value: read as 0 gives 10, else #N/A.
    name: 'VlookupEmptyApprox',
    decides: 'readings: 10 (0) or #N/A',
    cells: [...column('D', [0, 1, 2]), ...column('E', [10, 20, 30])].concat([
      f('C1', 'VLOOKUP(A1,D1:E3,2,TRUE)'),
    ]),
  },
  // A count, position, or digits argument with a fraction: truncation, floor, or rounding.
  one('LeftFraction', 'LEFT("abc",1.5)', 'readings: a (truncate) or ab (round)'),
  one('MidFraction', 'MID("abcdef",2.5,2)', 'readings: bc (truncate) or cd (round)'),
  {
    name: 'IndexFraction',
    decides: 'readings: 1 (truncate) or 2 (round)',
    cells: [...column('A', [1, 2, 3]), f('C1', 'INDEX(A1:A3,1.5)')],
  },
  one('RoundFraction', 'ROUND(1.25,1.9)', 'readings: 1.3 (truncate or floor) or 1.25 (round)'),
  one('RoundNegativeFraction', 'ROUND(15,-0.6)', 'readings: 15 (truncate) or 20 (floor)'),
  one('LeftNegativeFraction', 'LEFT("abc",-0.5)', 'readings: "" (truncate) or #VALUE! (floor)'),
  {
    // D3: an empty operand compares as 0, "", or FALSE, by the type of the other operand.
    name: 'EmptyCompare',
    cells: [f('B1', 'A1=0'), f('C1', 'A1=""'), f('D1', 'A1=FALSE')],
  },
  {
    // D3 and D7: the cases of the approximation `double-arithmetic`. 4503599627370497.5 is the
    // halfway literal of the example of 18.17.5.3.
    name: 'Doubles',
    cells: [
      f('A1', '0.1+0.2-0.3'),
      f('A2', '0.1+0.2=0.3'),
      f('A3', '123456789012345678'),
      f('A4', '4503599627370497.5'),
    ],
  },
  {
    // D3: conversions that depend on the locale, and text outside ASCII.
    name: 'TextConversion',
    cells: [
      v('A1', 1.5),
      v('A2', 12),
      f('B1', '"Total "&A1'),
      f('B2', '"Total "&A2'),
      f('B3', '"1.5"+1'),
      f('B4', 'TRUE&""'),
      f('B5', '1E+15&""'),
      f('B6', '"\u00e9"="\u00c9"'),
    ],
  },
  {
    // D4: a whole column, an intersection, an empty intersection (#NULL!, 18.17.3), an undefined
    // sheet, an undefined name, an element-by-element operation, several areas, and a quoted
    // sheet prefix.
    name: 'Refs',
    cells: [...column('A', [1, 2, 4]), ...column('B', [8, 16, 32])].concat([
      f('D1', 'SUM(A:A)'),
      f('D2', 'SUM(A1:B3 B2:C2)'),
      f('D3', 'SUM(A1:A3 B1:B3)'),
      f('D4', 'NoSheet!A1+1'),
      f('D5', 'NoSuchName+1'),
      f('D6', 'SUM(A1:A3*2)'),
      f('D7', 'ABS((A1:A2,B1))'),
      f('D8', "'Other Sheet'!A1*2"),
    ]),
  },
  { name: 'Other Sheet', cells: [v('A1', 21)] },
  {
    // D4: `Rate` is defined for this sheet and for the workbook; the sheet scope wins.
    name: 'NameLocal',
    cells: [v('A1', 3), f('B1', 'Rate*2')],
  },
  {
    // D4: the workbook `Rate`, a sheet-qualified name, a name that holds a formula, and a simple
    // whole-column name.
    name: 'NameBook',
    cells: [
      v('A1', 5),
      f('B1', 'Rate*2'),
      f('C1', 'NameLocal!Rate*7'),
      f('D1', 'Total'),
      f('E1', 'SUM(Amounts)'),
    ],
  },
  {
    // D5, each function by its subclause of 18.17.7.
    name: 'Functions',
    cells: [...column('A', [1, 2, 3, 't', true])].concat([
      f('C1', 'SUM(A1:A3)'),
      f('C2', 'AVERAGE(A1:A3)'),
      f('C3', 'MIN(A1:A3)'),
      f('C4', 'MAX(A1:A3)'),
      f('C5', 'COUNT(A1:A6)'),
      f('C6', 'COUNTA(1,"x",TRUE)'),
      f('C7', 'ROUND(2.675,2)'),
      f('C8', 'ROUND(-1.475,2)'),
      f('C9', 'ROUND(21.5,-1)'),
      f('C10', 'ABS(-2.5)'),
      f('C11', 'IF(A1>0,"pos","neg")'),
      f('C12', 'AND(TRUE,1)'),
      f('C13', 'OR(FALSE,0)'),
      f('C14', 'NOT(0)'),
      f('C15', 'IFERROR(1/0,"e")'),
      f('C16', 'CONCATENATE("a",1,"b")'),
      f('C17', 'LEN("abc")'),
      f('C18', 'LEFT("abcdef",2)'),
      f('C19', 'RIGHT("abcdef",2)'),
      f('C20', 'MID("abcdef",3,2)'),
      f('C21', 'UPPER("abC")'),
      f('C22', 'LOWER("AbC")'),
      f('C23', 'TRIM("  a  b  ")'),
      f('C24', 'LEFT(A4,1E+300)'),
      f('C25', 'IF(TRUE,1,INDIRECT("A1"))'),
      f('C26', 'LEFT("abc")'),
      f('C27', 'MID("abcdef",0,2)'),
      f('C28', 'LEFT("abc",-1)'),
      f('C29', 'SIGN(-3)'),
    ]),
  },
  {
    // D5: an exact match with a wildcard, an exact and an approximate match, INDEX, and the key
    // checks of an approximate match: unsorted keys and keys of two types.
    name: 'Lookups',
    cells: [
      ...column('A', ['xyz', 'abc', 'b']),
      ...column('C', [3, 1, 7]),
      ...column('D', [10, 20, 30]),
      ...column('F', [1, 2, 'x']),
      ...column('G', [10, 20, 30]),
      ...column('I', [1, 2, 3]),
      ...column('J', [10, 20, 30]),
    ].concat([
      f('L1', 'MATCH("a*",A1:A3,0)'),
      f('L2', 'VLOOKUP(5,C1:D3,2,TRUE)'),
      f('L3', 'VLOOKUP("a",F1:G3,2,TRUE)'),
      f('L4', 'VLOOKUP(2.5,I1:J3,2,TRUE)'),
      f('L5', 'VLOOKUP(3,I1:J3,2,FALSE)'),
      f('L6', 'INDEX(I1:J3,2,2)'),
      f('L7', 'MATCH(3,I1:I3,0)'),
    ]),
  },
  {
    // D5: INDIRECT and OFFSET give `dynamic-range`, and the reader of one gives
    // `input-not-calculated`.
    name: 'Dynamic',
    cells: [v('A1', 7), f('B1', 'INDIRECT("A1")'), f('C1', 'B1+1'), f('D1', 'OFFSET(A1,0,0)')],
  },
  {
    // D5: NOW and TODAY. The record takes its `now` from A1; A2 checks that one run uses one
    // instant.
    name: 'Time',
    cells: [f('A1', 'NOW()'), f('A2', 'NOW()'), f('A3', 'TODAY()')],
  },
  {
    // D1: a shared formula; each child gives the moved text of its master (18.3.1.40).
    name: 'Shared',
    cells: [
      ...column('A', [1, 2, 3]),
      { ref: 'B1', formula: 'A1*2', shared: { si: 0, ref: 'B1:B3' } },
      { ref: 'B2', formula: 'A2*2', shared: { si: 0 } },
      { ref: 'B3', formula: 'A3*2', shared: { si: 0 } },
    ],
  },
  {
    // D1: an array formula over A1:A3 (18.17.2.7). A2 and A3 have no `x:c`; the source gives
    // them as `unknown`, so B1 reads no 0 there.
    name: 'ArrayRange',
    cells: [{ ref: 'A1', formula: '{1;2;3}', array: 'A1:A3' }, f('B1', 'SUM(A2:A3)')],
  },
  // Subclauses of 18.17.7 whose examples conflict with their own text (task 6.1 and D5). The
  // record decides each case.
  // COUNTA (18.17.7.53) counts each value of an array, so 5, but its example gives 15.
  one('CountaArray', 'COUNTA({1,2,3,4,5})', 'readings: 5 (each value) or 15 (its example)'),
  // The next example of 18.17.7.53 gives 7: 5 for the array. With 15 for the array, 17.
  one(
    'CountaArrayArgs',
    'COUNTA({1,2,3,4,5},6,"7")',
    'readings: 7 (each value, its example) or 17 (15 for the array)'
  ),
  // 18.17.7.53 counts values of any type, and also ignores text in an array.
  one('CountaArrayText', 'COUNTA({1,"x",3})', 'readings: 3 (text counted) or 2 (text ignored)'),
  {
    // MAX (18.17.7.205) includes a cell with the value 0, so 0, but its example with B3 = 0
    // gives -10.
    name: 'MaxZeroCell',
    decides: 'readings: 0 (the 0 cell included) or -10 (its example)',
    cells: [v('B3', 0), f('A1', 'MAX(-10,-12,-15,B3)')],
  },
  {
    // MIN (18.17.7.212) includes a cell with the value 0, so 0, but its example with B3 = 0
    // gives 10.
    name: 'MinZeroCell',
    decides: 'readings: 0 (the 0 cell included) or 10 (its example)',
    cells: [v('B3', 0), f('A1', 'MIN(10,12,15,B3)')],
  },
  // Task 6.4: lookup cases where INDEX (18.17.7.166), MATCH (18.17.7.204), or VLOOKUP
  // (18.17.7.343) is silent or unclear. Each sheet holds A1:A3 = 1, 2, 3, B1:B3 = 10, 20, 30, and
  // C1:E1 = 7, 8, 9, and one formula cell. A cell in row 2 or 9 checks the implicit intersection
  // of a whole row or column (18.17.2.4).
  // 18.17.7.166: with one row, row-number is optional.
  lookup('IndexOneRow', 'G1', 'INDEX(C1:E1,2)', 'readings: 8 (the column) or #REF! (row 2)'),
  // 18.17.7.166: a row-number alone in a 2-D area gives the whole row. Its implicit intersection
  // is by column, so column G meets no column of it, and B9 meets column B.
  lookup(
    'IndexRowOnly2',
    'G2',
    'INDEX(A1:B3,2)',
    'readings: 2 (first value), #VALUE! (intersection), or #REF!'
  ),
  lookup(
    'IndexRowOnly9',
    'G9',
    'INDEX(A1:B3,2)',
    'readings: 2 (first value), #VALUE! (intersection), or #REF!'
  ),
  lookup(
    'IndexRowOnlyB9',
    'B9',
    'INDEX(A1:B3,2)',
    'readings: 20 (intersection), 2 (first value), #VALUE!, or #REF!'
  ),
  // 18.17.7.166: a row-number of 0 gives the whole column.
  lookup(
    'IndexZero2',
    'G2',
    'INDEX(A1:A3,0)',
    'readings: 2 (intersection), 1 (first value), or an error'
  ),
  lookup(
    'IndexZero9',
    'G9',
    'INDEX(A1:A3,0)',
    'readings: 1 (first value), #VALUE! (intersection), or another error'
  ),
  lookup(
    'IndexZeroCol2',
    'G2',
    'INDEX(A1:A3,0,1)',
    'readings: 2 (intersection), 1 (first value), or an error'
  ),
  lookup(
    'IndexZeroCol9',
    'G9',
    'INDEX(A1:A3,0,1)',
    'readings: 1 (first value), #VALUE! (intersection), or another error'
  ),
  // 18.17.7.166 gives #REF! outside the bounds and no rule for a negative position. In row 2, a
  // position of 0 gives 2 by the intersection.
  lookup('IndexNegative', 'G2', 'INDEX(A1:A3,-1)', 'readings: #VALUE! or #REF!'),
  lookup(
    'IndexNegativeFraction',
    'G2',
    'INDEX(A1:A3,-0.5)',
    'readings: 2 (truncated to 0), #VALUE!, or #REF!'
  ),
  // Empty arguments of INDEX (18.17.7.166): omitted, or 0.
  lookup('IndexEmptyColumn', 'G2', 'INDEX(A1:A3,2,)', 'readings: 2, #VALUE!, or #REF!'),
  lookup(
    'IndexEmptyRow',
    'G2',
    'INDEX(A1:A3,,1)',
    'readings: 2 (whole column, intersection), 1, #VALUE!, or #REF!'
  ),
  // 18.17.7.166: an array with two rows and a row-number alone gives its whole row.
  lookup(
    'IndexArrayRow',
    'G1',
    'INDEX({1,2;3,4},2)',
    'readings: 3 (first value), #VALUE!, or #REF!'
  ),
  // 18.17.7.204 gives #NUM! for a match-type out of bounds and lists only -1, 0, and 1.
  lookup('MatchTypeTwo', 'G1', 'MATCH(2,{1,2,3},2)', 'readings: 2 (by its sign, as 1) or #NUM!'),
  lookup(
    'MatchTypeHalf',
    'G1',
    'MATCH(2,{1,2,3},0.5)',
    'readings: 2 (by its sign or as 0) or #NUM!'
  ),
  lookup(
    'MatchTypeNegativeHalf',
    'G1',
    'MATCH(2,{1,2,3},-0.5)',
    'readings: 2 (as 0), #N/A (as -1 over ascending values), or #NUM!'
  ),
  // 18.17.7.204, match-type -1 over descending values.
  lookup('MatchDescending', 'G1', 'MATCH(2,{3,2,1},-1)', 'readings: 2, #N/A, or #NUM!'),
  lookup(
    'MatchDescendingBetween',
    'G1',
    'MATCH(2.5,{3,2,1},-1)',
    'readings: 1 (the smallest value at least 2.5), #N/A, or #NUM!'
  ),
  // 18.17.7.204: lookup-array is a contiguous range; A1:B3 has two rows and two columns.
  lookup('MatchTwoDimensions', 'G1', 'MATCH(2,A1:B3,0)', 'readings: 2 or #N/A'),
  // 18.17.7.204: a tilde before ? or * finds that character. It gives no rule for a tilde at the
  // end or before another character.
  lookup(
    'MatchTildeEnd',
    'G1',
    'MATCH("a~",{"a~","a"},0)',
    'readings: 1 (a literal tilde), 2 (tilde dropped), or #N/A'
  ),
  lookup(
    'MatchTildePlain',
    'G1',
    'MATCH("~x",{"x","~x"},0)',
    'readings: 1 (tilde dropped), 2 (a literal tilde), or #N/A'
  ),
  // 18.17.7.343: range-lookup-flag "TRUE or omitted" is approximate. An empty flag after a comma
  // can be omitted or FALSE. With the key 2, both give 20; with 2.5, 20 or #N/A.
  lookup('VlookupEmptyFlag', 'G1', 'VLOOKUP(2,A1:B3,2,)', 'readings: 20 or #N/A'),
  lookup(
    'VlookupEmptyFlagBetween',
    'G1',
    'VLOOKUP(2.5,A1:B3,2,)',
    'readings: 20 (approximate) or #N/A (exact)'
  ),
  // 18.17.7.343 gives no rule for a col-index-num with a fraction (design D5).
  lookup(
    'VlookupColumnFraction',
    'G1',
    'VLOOKUP(2,A1:B3,2.7)',
    'readings: 20 (truncate) or #REF! (round)'
  ),
  lookup(
    'VlookupColumnBelowOne',
    'G1',
    'VLOOKUP(2,A1:B3,0.5)',
    'readings: #VALUE! (truncate) or 2 (round)'
  ),
  // An empty lookup value with text keys, approximate (design D5). {"","a"} is one row, so its
  // left column holds "" only; {"";"a"} is one column.
  lookup(
    'VlookupEmptyTextRow',
    'G1',
    'VLOOKUP(A9,{"","a"},1,TRUE)',
    'readings: "" (empty is ""), #N/A, or another value'
  ),
  lookup(
    'VlookupEmptyTextColumn',
    'G1',
    'VLOOKUP(A9,{"";"a"},1,TRUE)',
    'readings: "" (empty is ""), #N/A, or another value'
  ),
  // 18.17.7.343: the left column can hold logical values.
  lookup(
    'VlookupLogicalKeys',
    'G1',
    'VLOOKUP(TRUE,{FALSE,1;TRUE,2},2,FALSE)',
    'readings: 2 or #N/A'
  ),
  // Task 6.2: IFERROR (18.17.7.148) reads an empty A9 as "", D3 as 0. Inside COUNT (18.17.7.52)
  // and AVERAGE (18.17.7.18), "" and 0 give different results.
  one('CountIferrorValue', 'COUNT(IFERROR(A9,1))', 'readings: 0 ("") or 1 (0)'),
  one('CountIferrorFallback', 'COUNT(IFERROR(1/0,A9))', 'readings: 0 ("") or 1 (0)'),
  one(
    'AverageIferrorValue',
    'AVERAGE(IFERROR(A9,1))',
    'readings: #VALUE! (""), #DIV/0! (ignored), or 0 (0)'
  ),
  one(
    'AverageIferrorFallback',
    'AVERAGE(IFERROR(1/0,A9))',
    'readings: #VALUE! (""), #DIV/0! (ignored), or 0 (0)'
  ),
  {
    // IFERROR returns its range fallback in the parameter kind of SUM: 7. Implicit intersection
    // in row 2: 2. First value: 1.
    name: 'SumIferrorFallbackRange',
    decides: 'readings: 7 (the range), 2 (implicit intersection), or 1 (first value)',
    cells: [...column('A', [1, 2, 4]), f('C2', 'SUM(IFERROR(1/0,A1:A3))')],
  },
  // Task 6.4: VLOOKUP alone and inside SUM, COUNT, AVERAGE, and COUNTA (`nestedLookups`).
  ...nestedLookups(),
  // 18.17.7.204: match-type is optional, and an empty match-type after a comma can be 1 or 0.
  one('MatchEmptyType', 'MATCH(2.5,{1,2,3},)', 'readings: 2 (as 1) or #N/A (as 0)'),
  {
    // 18.17.7.166: in the reference form with row-number and column-number omitted, INDEX gives
    // the area of area-number, 1 when omitted: A1:B2, 14. Both areas give 36.
    name: 'IndexAreaDefault',
    decides: 'readings: 14 (area 1), 36 (both areas), or an error',
    cells: [...column('A', [1, 5]), ...column('B', [2, 6]), ...column('C', [3, 7])].concat([
      ...column('D', [4, 8]),
      f('F1', 'SUM(INDEX((A1:B2,C1:D2)))'),
    ]),
  },
  {
    // 18.17.7.166: area-number 1 when omitted, so row 2 and column 2 of A1:B2, 6. Of C1:D2, 8.
    name: 'IndexAreaPosition',
    decides: 'readings: 6 (area 1), 8 (area 2), or an error',
    cells: [...column('A', [1, 5]), ...column('B', [2, 6]), ...column('C', [3, 7])].concat([
      ...column('D', [4, 8]),
      f('F1', 'SUM(INDEX((A1:B2,C1:D2),2,2))'),
    ]),
  },
];

/** The defined names (`x:definedName`, 18.2.5), with `localSheetId` from the sheet order. */
function definedNames(): string {
  const local = CALC_SHEETS.findIndex((s) => s.name === 'NameLocal');
  return [
    `<definedName name="Rate" localSheetId="${local}">NameLocal!$A$1</definedName>`,
    '<definedName name="Rate">NameBook!$A$1</definedName>',
    '<definedName name="Total">SUM(NameBook!$A:$A)</definedName>',
    '<definedName name="Amounts">NameBook!$A:$A</definedName>',
  ].join('');
}

/** The `x:c` of one cell. Formula cells have no `x:v`. */
function cellXml(cell: CalcCell): string {
  if ('value' in cell) return c(cell.ref, cell.value);
  if ('error' in cell) return c(cell.ref, cell.error, { t: 'e' });
  if ('styled' in cell) return c(cell.ref, undefined, { s: 1 });
  if (cell.array)
    return `<c r="${cell.ref}"><f t="array" ref="${cell.array}">${esc(cell.formula)}</f></c>`;
  if (cell.shared) {
    const { si, ref } = cell.shared;
    return ref
      ? `<c r="${cell.ref}"><f t="shared" ref="${ref}" si="${si}">${esc(cell.formula)}</f></c>`
      : `<c r="${cell.ref}"><f t="shared" si="${si}"/></c>`;
  }
  return c(cell.ref, undefined, { f: cell.formula });
}

/** The `x:row` elements of a sheet, with the cells of each row in column order. */
function rows(cells: readonly CalcCell[]): string {
  const byRow = new Map<number, { col: number; xml: string }[]>();
  for (const cell of cells) {
    const at = parseCellRef(cell.ref);
    if (!at) throw new Error(`calc-catalog: bad reference ${cell.ref}`);
    const list = byRow.get(at.row) ?? [];
    list.push({ col: at.col, xml: cellXml(cell) });
    byRow.set(at.row, list);
  }
  return [...byRow.keys()]
    .sort((a, b) => a - b)
    .map((r) =>
      row(
        r + 1,
        byRow
          .get(r)!
          .sort((a, b) => a.col - b.col)
          .map((x) => x.xml)
      )
    )
    .join('');
}

/** The workbook of the calculation fixture. */
export function calcWorkbook(): FixtureWorkbook {
  const keys = new Set<string>();
  for (const sheet of CALC_SHEETS) {
    const key = sheet.name.toUpperCase();
    if (keys.has(key) || sheet.name.length > 31)
      throw new Error(`calc-catalog: sheet ${sheet.name}`);
    keys.add(key);
    const cells = new Set<number>();
    for (const cell of sheet.cells) {
      const at = parseCellRef(cell.ref)!;
      if (cells.has(cellKey(at.row, at.col)))
        throw new Error(`calc-catalog: ${sheet.name}!${cell.ref} twice`);
      cells.add(cellKey(at.row, at.col));
    }
  }
  return {
    calcPr: CALC_PR,
    // The empty cell uses x:xf (CT_Xf, 18.8.45) with built-in date format 14
    // (numFmtId, ST_NumFmtId, 18.8.30).
    styles: {
      cellXfs: [
        '<xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>',
      ],
    },
    definedNames: definedNames(),
    sheets: CALC_SHEETS.map((sheet) => ({ name: sheet.name, rows: rows(sheet.cells) })),
  };
}

/** One measured formula cell. */
export interface CalcFormulaRef {
  readonly sheet: string;
  readonly ref: string;
  readonly formula: string;
  readonly input: boolean;
}

/** Every formula cell of the fixture, in sheet order, then row and column order. */
export function calcFormulaCells(): CalcFormulaRef[] {
  return CALC_SHEETS.flatMap((sheet) =>
    sheet.cells
      .filter((cell): cell is CalcFormulaCell => 'formula' in cell)
      .map((cell) => ({ cell, at: parseCellRef(cell.ref)! }))
      .sort((a, b) => a.at.row - b.at.row || a.at.col - b.at.col)
      .map(({ cell }) => ({
        sheet: sheet.name,
        ref: cell.ref,
        formula: cell.formula,
        input: cell.input === true,
      }))
  );
}
