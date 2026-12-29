// The predefined functions that a wrong function name can stand for, such as `AVERAGE` for
// `AVERGE`. The list of a formula (`formula-suggest.ts`) and the message of a refused call
// (`cell-input.ts`) use the same rule. A correction is only a question to the user: no caller
// writes one with no choice of the user.
//
// ECMA-376 Part 1, 18.17.2.4 and 18.17.7 give the names of the functions. The standard has no rule
// for a wrong name, so the limits here are rules of this editor, and
// `__tests__/formula-corrections.test.ts` holds them:
// - one letter typed twice (`SUMM`): this reading wins alone;
// - for a three-letter name, only two adjacent letters in reverse order (`SMU` for `SUM`);
// - else one slip in a name of four or more letters: one letter missing, added or wrong, or two
//   adjacent letters in the wrong order. A digit or a full stop is never the slip: `LOG1` is no
//   `LOG10`. Adding or replacing a letter in a short name would match too many words;
// - or a common word for one function (`MEANINGS`).
//
// Work: one pass over the names of the catalog, with at most one comparison of a short name each.
// A name of the catalog, and text longer than each of them, costs one lookup.

import { PREDEFINED_FUNCTIONS } from '../store/formula/predefined-functions.generated.ts';

/** Words that name the work of one function. `SUM` adds its arguments (18.17.7.306). */
const MEANINGS: ReadonlyMap<string, string> = new Map([
  ['TOTAL', 'SUM'],
  ['ADD', 'SUM'],
]);

/**
 * Names that are one slip away from a function of the catalog, but that stand for another one: a
 * function that the catalog does not have, or the name of a function in another language.
 */
const OTHER_FUNCTIONS: ReadonlySet<string> = new Set(
  'ACOT ACOTH COMBINA COTH IFNA LARGO MEDIA PDURATION RATA REST SORT XLOOKUP XMATCH'.split(' ')
);

/** The shortest name, and the longest text, that a slip can connect. */
const MIN_NAME = 4;
const MAX_TYPED = 32;

/** Whether `typed` and `name` differ by one slip in their letters. */
function oneSlip(typed: string, name: string): boolean {
  if (Math.abs(typed.length - name.length) > 1) return false;
  let start = 0;
  while (start < typed.length && typed[start] === name[start]) start += 1;
  let end = typed.length;
  let to = name.length;
  while (end > start && to > start && typed[end - 1] === name[to - 1]) {
    end -= 1;
    to -= 1;
  }
  const wrong = typed.slice(start, end);
  const right = name.slice(start, to);
  if (!/^[A-Z]+$/.test(wrong + right)) return false;
  if (wrong.length < 2 && right.length < 2) return true;
  return wrong.length === 2 && right === wrong[1]! + wrong[0]!;
}

/** `key` without one of two equal letters that stand together, where that gives a function. */
function withoutDouble(key: string): string[] {
  const names = new Set<string>();
  for (let i = 1; i < key.length; i += 1) {
    if (key[i] !== key[i - 1] || !/[A-Z]/.test(key[i]!)) continue;
    const name = key.slice(0, i) + key.slice(i + 1);
    if (PREDEFINED_FUNCTIONS.has(name)) names.add(name);
  }
  return [...names];
}

/**
 * The functions that the name `typed` can stand for, or none. None for the name of a function, and
 * for a name with a character that no function name has: only ASCII letters match without regard to
 * case. The caller finds out whether the workbook holds the name (18.17.2.5).
 *
 * `open`: the user can still type more letters. Then the start of a function name is no error yet,
 * but a whole word is one: `ADD` also starts `ADDRESS`. @internal
 */
export function functionCorrections(typed: string, open = false): readonly string[] {
  if (typed.length > MAX_TYPED || !/^[A-Za-z][A-Za-z0-9.]+$/.test(typed)) return [];
  const key = typed.toUpperCase();
  if (PREDEFINED_FUNCTIONS.has(key) || OTHER_FUNCTIONS.has(key)) return [];
  const meaning = MEANINGS.get(key);
  if (meaning !== undefined) return [meaning];
  const names = [...PREDEFINED_FUNCTIONS];
  if (open && names.some((name) => name.startsWith(key))) return [];
  const double = withoutDouble(key);
  if (double.length > 0) return double;
  // Try both swaps, with no insertion or substitution. Never choose between two functions.
  if (/^[A-Z]{3}$/.test(key)) {
    const left = key[1]! + key[0]! + key[2]!;
    const right = key[0]! + key[2]! + key[1]!;
    const matches = [left, right].filter((name) => PREDEFINED_FUNCTIONS.has(name));
    return matches.length === 1 ? matches : [];
  }
  if (key.length < MIN_NAME) return [];
  return names.filter((name) => name.length >= MIN_NAME && oneSlip(key, name));
}
