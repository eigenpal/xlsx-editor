/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ROMAN (ECMA-376 Part 1, 18.17.7.277) of the arithmetic family (server-workbook-calculation task
// 4.3): the Roman number of an Arabic number, in one of five forms.
//
// - number gives #VALUE! below 0 or above 3999, and form gives #VALUE! outside the listed values
//   (18.17.7.277). The subclause gives no text for 0, so a number of 0 is refused.
// - form is 0 when omitted. The form table of 18.17.7.277 lists TRUE with 0, the classic form, and
//   FALSE with 4, the simplified form. That table is more specific than the conversion of a logical
//   value to a number (design D3), so it decides a logical form, written or in a cell. Another form
//   converts as a number does. The entry takes no empty form, which has no evidence.
// - A number inside these bounds or a form with a fraction has no evidence: 18.17.7.277 does not
//   say how it becomes an integer, so the call is refused.
// - Each form writes its pairs of letters largest value first. Form 0 has the classic pairs:
//   a power of ten before a letter of at most ten times its value. Forms 1 to 4 add the
//   subtractions of their rows in 18.17.7.277, as pairs that give each example of that subclause:
//   CDXCIX, LDVLIV, XDIX, VDIV and ID for 499, and MMXIII for 2013. In form 4 they give the fewest
//   letters.
// - The rows of forms 2 and 3 allow I before any larger letter, which would give ID for 499. Their
//   examples give XDIX and VDIV instead, and no row states why. So these examples do not decide
//   whether I can stand before C or L: 99 is IC or XCIX in form 2, and IC or VCIV in form 3. No
//   other example has 99 or 49, so the call is refused where forms 2 and 3 reach IC or IL.
// - The row of form 1 allows L and V before a larger letter, but only up to ten times their value.
//   So LM and VC are not in form 1, and no example gives the text that replaces them. The call is
//   refused where form 1 reaches one of these two pairs.
// - The result has at most 15 code units (MMMDCCCLXXXVIII). Each code unit counts one step before
//   it is written, as the text group does (design D5).
import { errorValue } from '../../../formula/formula-values';
import { eager, ONE, type FunctionEntry } from '../../functions/table';
import { numbersOf, refuse } from './args';

/** A value and its letters. */
type Pair = readonly [number, string];

/** The place of a pair that the rows and the examples of a form do not decide (see the header). */
const UNDECIDED = '';

/** The letters of form 0: the classic subtractions. */
const CLASSIC: readonly Pair[] = [
  [1000, 'M'],
  [900, 'CM'],
  [500, 'D'],
  [400, 'CD'],
  [100, 'C'],
  [90, 'XC'],
  [50, 'L'],
  [40, 'XL'],
  [10, 'X'],
  [9, 'IX'],
  [5, 'V'],
  [4, 'IV'],
  [1, 'I'],
];

/** The subtractions that each form adds to the classic ones. */
const ADDED: readonly (readonly Pair[])[] = [
  [],
  [
    [950, UNDECIDED],
    [450, 'LD'],
    [95, UNDECIDED],
    [45, 'VL'],
  ],
  [
    [990, 'XM'],
    [950, 'LM'],
    [490, 'XD'],
    [450, 'LD'],
    [99, UNDECIDED],
    [49, UNDECIDED],
  ],
  [
    [995, 'VM'],
    [990, 'XM'],
    [950, 'LM'],
    [495, 'VD'],
    [490, 'XD'],
    [450, 'LD'],
    [99, UNDECIDED],
    [95, 'VC'],
    [49, UNDECIDED],
    [45, 'VL'],
  ],
  [
    [999, 'IM'],
    [995, 'VM'],
    [990, 'XM'],
    [950, 'LM'],
    [499, 'ID'],
    [495, 'VD'],
    [490, 'XD'],
    [450, 'LD'],
    [99, 'IC'],
    [95, 'VC'],
    [49, 'IL'],
    [45, 'VL'],
  ],
];

/** The letters of each form, largest value first. */
const FORMS: readonly (readonly Pair[])[] = ADDED.map((added) =>
  [...CLASSIC, ...added].sort((a, b) => b[0] - a[0])
);

/** The entry of ROMAN. */
export const ROMAN: FunctionEntry = eager(1, 2, ONE, (args, context) => {
  const numbers = numbersOf(args, context);
  if (!Array.isArray(numbers)) return numbers;
  const [number, listed = 0] = numbers as [number, number?];
  const style = args[1];
  // The form table lists TRUE with 0 and FALSE with 4.
  const form = style?.kind === 'boolean' ? (style.value ? 0 : 4) : listed;
  if (number < 0 || number > 3999) return errorValue('#VALUE!');
  if (!Number.isInteger(number) || !Number.isInteger(form)) return refuse('ROMAN');
  if (form < 0 || form > 4) return errorValue('#VALUE!');
  if (number === 0) return refuse('ROMAN');
  let rest = number;
  let text = '';
  for (const [value, letters] of FORMS[form]!) {
    while (rest >= value) {
      if (letters === UNDECIDED) return refuse('ROMAN');
      context.counter.step(letters.length);
      text += letters;
      rest -= value;
    }
  }
  return { kind: 'string', text };
});
