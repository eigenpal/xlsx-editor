// The typed keys of the records of a list, such as a day or a customer, that a conditional sum
// compares (`SUMIF`, `SUMIFS`, ECMA-376 Part 1, 18.17.7.307 and 18.17.7.308).
//
// A delete reads them to prove that a total for one key has no amount of another record
// (`record-lost.ts`). The standard does not say how an application compares two texts, so two keys
// differ only when no usual comparison finds them equal: a doubt is no proof.

import type { XlsxPackage } from '../package/package.ts';
import { attr, child, elements, textOf } from '../package/query.ts';
import { decimalIndex, parseDouble } from '../workbook/cell-numbers.ts';
import { wrappedFormulas } from '../workbook/cell-formula.ts';
import type { CellEntry } from '../workbook/sheet-index.ts';
import { sharedStringItems, workbookIndex } from '../workbook/workbook-index.ts';
import { decodeXstring } from '../workbook/xstring.ts';

/**
 * The typed number or plain text of a cell (`x:c`, `CT_Cell`, ECMA-376 Part 1, 18.3.1.4), or undefined
 * for a formula, no value, another type, and a text that a criterion reads as an operator or as a
 * pattern.
 */
export function plainKey(pkg: XlsxPackage, { el }: CellEntry): number | string | undefined {
  if (child(el, 'x:f') || wrappedFormulas(el).length > 0) return undefined;
  // Use the same rules as the grid for x:v (ST_Xstring, 18.3.1.96).
  const type = attr(el, 't') ?? 'n';
  const raw = textOf(child(el, 'x:v'));
  if (type === 'n') return parseDouble(raw);
  const at = type === 's' ? decimalIndex(raw) : undefined;
  const index = at !== undefined ? workbookIndex(pkg) : undefined;
  const inline = type === 'inlineStr' ? child(el, 'x:is') : undefined;
  const item = index && at !== undefined ? sharedStringItems(pkg, index)[at] : inline;
  // Only a plain text: a rich text (`x:r`) has other parts (`CT_Rst`, 18.4.8 and 18.3.1.53).
  const t = item && child(item, 'x:t');
  if (!t || elements(item).length > 1) return undefined;
  const text = decodeXstring(textOf(t));
  return text.trim() !== '' && !/^\s*[=<>]|[*?~]/u.test(text) ? text : undefined;
}

/**
 * `plainKey`, or undefined when the file does not settle what a criterion finds: also for a text that
 * it can read as a number.
 */
export function typedKey(pkg: XlsxPackage, cell: CellEntry): number | string | undefined {
  const key = plainKey(pkg, cell);
  if (typeof key !== 'string') return key;
  const text = key.trim();
  return /^\p{L}/u.test(text) ? text : undefined;
}

/** Without case, accents, width, spaces, and punctuation. */
const letters = new Intl.Collator('und', { sensitivity: 'base', ignorePunctuation: true });

/** Whether two typed keys are surely different for a criterion. */
export function keysDiffer(a: number | string, b: number | string): boolean {
  // A calculation keeps about 15 digits of a number.
  if (typeof a === 'number' && typeof b === 'number')
    return Number(a.toPrecision(14)) !== Number(b.toPrecision(14));
  // A text can be a number or a date for the other cell.
  if (typeof a === 'number' || typeof b === 'number') return false;
  const [own, other] = [a, b].map((text) => text.normalize('NFKC').split(/(\d+)/u));
  // Such as a month: a text with no digit is no date.
  if (own!.length === 1 || other!.length === 1) return letters.compare(a, b) !== 0;
  // One date has many texts, such as `Jan 5` and `January 5`. With the same words around the
  // numbers, another number is another date, unless one is a year with 2 digits.
  const words = (parts: readonly string[]) => parts.filter((_, k) => k % 2 === 0).join('0');
  if (own!.length !== other!.length || letters.compare(words(own!), words(other!)) !== 0)
    return false;
  const pairs = own!.flatMap((text, k) => (k % 2 ? [[Number(text), Number(other![k])]] : []));
  return pairs.some(([x, y]) => x !== y) && pairs.every(([x, y]) => x! < 100 === y! < 100);
}

/** A text of digits and separators, such as a date. */
const DIGITS = /^\d[\d./:-]*$/;

/**
 * Whether a criterion with the key `a` finds the key `b` (`plainKey`), or undefined when usual
 * comparisons can disagree, such as for `Rent` and `RENT`, or for a date and its text. The same text
 * is equal in each of them. Two texts of digits with the same places, such as `2026-11-30` and
 * `2026-12-01`, are never one date.
 */
export function keysMatch(a: number | string, b: number | string): boolean | undefined {
  if (typeof a === 'number' && typeof b === 'number') return !keysDiffer(a, b);
  if (typeof a === 'number' || typeof b === 'number') return undefined;
  if (a === b) return true;
  const places = (text: string) => text.replace(/\d/g, '0');
  if (DIGITS.test(a) && DIGITS.test(b)) return places(a) === places(b) ? false : undefined;
  const isText = (text: string) => /^\p{L}/u.test(text);
  return isText(a) && isText(b) && keysDiffer(a, b) ? false : undefined;
}
