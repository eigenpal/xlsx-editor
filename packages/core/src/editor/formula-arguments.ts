// The guard on a call that has fewer arguments than its function needs, such as `=ROUND(F20)`. The
// call grammar takes any number of arguments (ECMA-376 Part 1, 18.17.2.4), so the store takes the
// text, but the "Syntax" section of the function does not (18.17.7.278 for ROUND). Every end of the
// edit would store it with no message. The commit of the open edit refuses it, and the draft stays.
//
// The rules, which `__tests__/formula-arguments.test.ts` holds:
// - An argument is missing only when its place is missing. A comma makes a place, so `ROUND(F20,)`
//   and `IF(B2,,1)` have an empty argument that the user chose, and both stay as they are.
// - `SUM()` has no argument-list, and a function with one needs at least one argument (18.17.2.4).
// - Only the functions with argument help count, and only the parameters that the help shows without
//   `[ ]`. A name of the workbook with the same text can stand for a formula (18.17.2.5).
// - The stored formula can have such calls, from a file. The draft can have as many of them for each
//   function, in any order and with other operands, so a user can edit the rest of that formula.
//   One more is new, and the commit refuses it.
// - Text from `enterValue`, a paste in the grid, a file, and the store has no such check.
//
// It reads the tokens of the store: a string, a quoted name, a group and an array-constant are never
// calls. Nothing here changes the draft or evaluates it.

import { checkFormulaGrammar } from '../store/formula/grammar.ts';
import { tokenizeFormula, type FormulaToken } from '../store/formula/tokenizer.ts';
import type { CellEditing } from './cell-editing.ts';
import type { EditRefusal } from './cell-input.ts';
import { isWorkbookName, type FormulaNameSource } from './formula-names.ts';
import { neededArgument, takesCriterion, type MissingArgument } from './formula-suggest.ts';

/** The calls of `tokens` that miss an argument, in the order of their closing parentheses. */
function shortCalls(tokens: readonly FormulaToken[]): MissingArgument[] {
  const short: MissingArgument[] = [];
  // The open brackets. A group and an array-constant have no name.
  const open: { readonly name: string | null; places: number }[] = [];
  let called: string | null = null;
  for (const { kind, text } of tokens) {
    if (kind === 'space') continue;
    const top = open.at(-1);
    if (kind === 'close' || kind === 'arrayClose') {
      open.pop();
      const missing = top?.name ? neededArgument(top.name, top.places) : null;
      if (missing) short.push(missing);
    } else {
      // The first token of the argument-list gives the first place, and each comma one more.
      if (top) top.places = Math.max(top.places, 1) + (kind === 'separator' ? 1 : 0);
      if (kind === 'open' || kind === 'arrayOpen') open.push({ name: called, places: 0 });
    }
    called = kind === 'function' ? text : null;
  }
  return short;
}

/** How many times each of `keys` occurs. */
function tally(keys: readonly string[]): Map<string, number> {
  const counts = new Map<string, number>();
  for (const key of keys) counts.set(key, (counts.get(key) ?? 0) + 1);
  return counts;
}

/** Take one `key` out of `counts`, or return false when none is left. */
function take(counts: Map<string, number>, key: string): boolean {
  const left = counts.get(key) ?? 0;
  if (left > 0) counts.set(key, left - 1);
  return left > 0;
}

const placeOf = (call: MissingArgument): string => `${call.function} ${call.argument}`;

/**
 * The first call of `tokens` that misses an argument, is not a name of the workbook, and is not one
 * of the calls that the formula `opened` already had, or null.
 */
export function missingArgumentOf(
  tokens: readonly FormulaToken[],
  target: FormulaNameSource,
  opened = ''
): MissingArgument | null {
  const short = shortCalls(tokens);
  if (short.length === 0) return null;
  const read = opened.startsWith('=') ? tokenizeFormula(opened.slice(1)) : undefined;
  const old = read?.ok ? shortCalls(read.tokens) : [];
  const places = tally(old.map(placeOf));
  const functions = tally(old.map((call) => call.function));
  // A call that misses the same argument as an old one stands for it first, so the reason names the
  // argument of the new call. Then an old call can have lost or gained an argument.
  const changed = short.filter((call) => {
    const same = take(places, placeOf(call));
    if (same) take(functions, call.function);
    return !same;
  });
  return (
    changed.find((c) => !take(functions, c.function) && !isWorkbookName(target, c.function)) ?? null
  );
}

/**
 * The refusal of a commit of `text` with a call that misses an argument, or null. `opened` is the
 * content of the cell when the edit opened. Text with an open parenthesis is not readable here: the
 * store refuses it, and `withFormulaCorrection` adds the argument to that refusal.
 */
export function shortCall(edits: CellEditing, text: string, opened: string): EditRefusal | null {
  const { target } = edits;
  if (!target || !text.startsWith('=') || text === opened) return null;
  const read = tokenizeFormula(text.slice(1));
  const missing = read.ok ? missingArgumentOf(read.tokens, target, opened) : null;
  return missing && { code: 'formula-syntax', missingArgument: missing };
}

/** The comparison operators that start a criterion (18.17.7.55), and the wildcard `*`. */
const CRITERION_STARTS: ReadonlySet<string> = new Set(['=', '<>', '<', '>', '<=', '>=', '*']);

/**
 * The draft offset of the first grammar problem if it needs double quotes, such as `>0` in
 * `COUNTIF(D5:D24,>0)`. A criterion with an operator is text (18.17.7.55 COUNTIF, 18.17.7.307
 * SUMIF), and text is a string-constant (18.17.2.1).
 */
export function unquotedCriterionAt(draft: string): { offset: number; name: string } | null {
  if (!draft.startsWith('=')) return null;
  const read = tokenizeFormula(draft.slice(1));
  if (!read.ok) return null;
  const { tokens } = read;
  const problem = checkFormulaGrammar(tokens);
  if (problem?.problem !== 'missing-operand') return null;
  const open: { readonly name: string | null; place: number }[] = [];
  let before: FormulaToken | undefined;
  for (const token of tokens) {
    if (token.kind === 'space') continue;
    if (token.start === problem.at) {
      const call = open.at(-1);
      return before?.kind === 'separator' &&
        token.kind === 'operator' &&
        CRITERION_STARTS.has(token.text) &&
        !!call?.name &&
        takesCriterion(call.name, call.place)
        ? { offset: token.start + 1, name: call.name }
        : null;
    }
    if (token.kind === 'open' || token.kind === 'arrayOpen')
      open.push({ name: before?.kind === 'function' ? before.text : null, place: 0 });
    else if (token.kind === 'close' || token.kind === 'arrayClose') open.pop();
    else if (token.kind === 'separator' && open.length > 0) open.at(-1)!.place += 1;
    before = token;
  }
  return null;
}
