/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// NUMBERVALUE of the extra text family: an extension name with no subclause in ECMA-376 Part 1.
// It converts text to a number with a radix point and a thousands separator that the call names.
// 18.17.2.6 leaves the conversion of text to a number to the implementation, and gives "10,56"
// as an example that converts in some locales and not in others. So NUMBERVALUE uses only the
// separators that the call gives, else those of the `TextLocale` that the caller gives.
//
// - Each parameter takes one value (`single`) and converts to text by design D3. No argument may
//   be empty: an empty separator could be the locale one or no separator.
// - A separator is one code unit. A separator that is empty or longer, a digit, a sign, a
//   percent sign, U+0020, or the same for both, has no record: `function-not-calculated`.
// - The text loses each U+0020. What is left is an optional sign `+` or `-`, an integer part,
//   an optional radix point with one or more digits, and zero or more percent signs. The integer
//   part is ASCII digits, with the thousands separator only between groups of three digits after
//   a first group of one to three digits. The integer part may be empty when a fraction follows.
//   Each percent sign divides by 100: the decimal exponent moves, and the number is read once, so
//   the result is the double nearest to the exact decimal value.
// - Text of signed ASCII digits, U+0020 and percent signs reads the same in every locale (design
//   D3), so it needs no separator. Other text needs both separators: with no argument and no
//   locale, it gives `text-locale`.
// - Text of ASCII letters only is #VALUE!, as design D3 gives for a conversion to a number. Other
//   text outside that form, an empty text, and a result that is not finite have no record:
//   `function-not-calculated`.
import { errorValue, numberResult } from '../../../formula/formula-values';
import type { RunCounter } from '../../engine-limits';
import { eager, MANY, type FunctionEntry } from '../../functions/table';
import { notCalculated, textLocale, textOf } from '../text/args';
import type { TextLocale } from '../text/numbers';
import { firstStop, single } from './args';

const NAME = 'NUMBERVALUE';

const digit = (c: number) => c >= 48 && c <= 57;

/** Whether a separator is one code unit that the form does not use for another part. */
const separatorOk = (s: string) => s.length === 1 && !/[0-9+\-% ]/.test(s);

/**
 * The number of `text`, with no U+0020, by the form above, or undefined when the text is not in
 * that form. `group` is undefined when the text holds no thousands separator to read.
 */
function parse(text: string, decimal: string, group: string | undefined): number | undefined {
  let i = 0;
  let sign = '';
  if (text[0] === '+' || text[0] === '-') {
    sign = text[0] === '-' ? '-' : '';
    i = 1;
  }
  // The integer part: digits, with a separator only between groups of three digits.
  let whole = '';
  let run = 0;
  let grouped = false;
  for (; i < text.length; i += 1) {
    const c = text.charCodeAt(i);
    if (digit(c)) {
      whole += text[i];
      run += 1;
      if (grouped && run > 3) return undefined;
    } else if (group !== undefined && text[i] === group) {
      if (run === 0 || (grouped ? run !== 3 : run > 3)) return undefined;
      grouped = true;
      run = 0;
    } else break;
  }
  if (grouped && run !== 3) return undefined;
  let fraction = '';
  if (text[i] === decimal) {
    for (i += 1; i < text.length && digit(text.charCodeAt(i)); i += 1) fraction += text[i];
    if (fraction === '') return undefined;
  }
  if (whole === '' && fraction === '') return undefined;
  let percent = 0;
  for (; i < text.length && text[i] === '%'; i += 1) percent += 1;
  if (i !== text.length) return undefined;
  return Number(`${sign}${whole || '0'}.${fraction || '0'}e-${2 * percent}`);
}

/**
 * The separators of a call: given, else those of the locale, or undefined when one is not
 * known. A locale thousands separator U+0020 is dropped with the other spaces. A locale symbol
 * of another length has no reading in this form.
 */
function separatorsOf(
  given: readonly string[],
  locale: TextLocale | undefined
): { decimal: string; group: string | undefined } | undefined {
  const decimal = given[0] ?? locale?.decimal;
  const group = given[1] ?? locale?.group;
  if (decimal === undefined || group === undefined || decimal === group) return undefined;
  if (!separatorOk(decimal)) return undefined;
  if (group === ' ') return { decimal, group: undefined };
  return separatorOk(group) ? { decimal, group } : undefined;
}

/** NUMBERVALUE with the separators of `locale` for an argument that the call does not give. */
export function numberValueEntry(locale: TextLocale | undefined): FunctionEntry {
  return eager(1, 3, MANY, (args, context) => {
    const counter: RunCounter = context.counter;
    const values = args.map((arg) => single(arg, context, NAME));
    const stop = firstStop(values);
    if (stop) return stop;
    const texts = values.map((v) => textOf(v, counter));
    const converted = firstStop(texts);
    if (converted) return converted;
    const [raw, ...given] = texts as string[];
    if (given.some((s) => !separatorOk(s)) || (given.length === 2 && given[0] === given[1]))
      return notCalculated(NAME);
    // Each code unit is read once to drop U+0020, and once to read the form.
    counter.step(2 * raw!.length);
    const text = raw!.replaceAll(' ', '');
    if (text === '') return notCalculated(NAME);
    if (/^[A-Za-z]+$/.test(text)) return errorValue('#VALUE!');
    let n: number | undefined;
    if (/^[+-]?[0-9]*%*$/.test(text)) n = parse(text, '.', undefined);
    else {
      const separators = separatorsOf(given, locale);
      if (separators === undefined) return textLocale();
      n = parse(text, separators.decimal, separators.group);
    }
    if (n === undefined || !Number.isFinite(n)) return notCalculated(NAME);
    return numberResult(n);
  });
}
