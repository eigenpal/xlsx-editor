// The formulas that a refused insert asks the user to enter again (`filter-row-notices.ts`).
//
// The user notes a formula, clears its cell and inserts a row. The rows from the new one down have
// moved by then, so the noted text can name other rows. A formula that the workbook held in this
// time would have moved with them. The cell was empty, so its text did not. Nothing in the file
// shows whether the new amount belongs in the cell. An opening balance needs an amount that comes
// before it, and a closing balance can need one too: a late payment belongs in the balance of its
// month. So the steps ask, and give the formula for each answer with the row numbers after the
// insert.
//
// They come only when one reference decides between the two (A1-style references, ECMA-376 Part 1,
// 18.17.2.3.1): one range that ends directly above the new row or starts directly below it, or one
// link to a formula there and no other reference. A range can also be subtracted from a total that
// takes the new row (`SUM(C$1:C$6)-SUM(C$1:C3)`). The amount is then in the result while the
// subtracted range leaves it out, so the two answers change places (`countsAmount`). A conditional
// sum (`SUMIF`, 18.17.7.307) names two ranges of the same rows, and both change together. A sum of
// single cells and ranges (`C2+C3+C4`, `C2*2+SUM(C3:C4)*2`) gets one more part (`sumForms`).
//
// Two other cases have one formula (`againForms`):
//
// - The row went in at another place, inside each range of the text. The moved ranges then hold it.
// - The text does not show what the new row does. The step gives the noted text with its new row
//   numbers, as the store would have moved it, and says to check it.
//
// A text that is too long to show, or that does not move with certainty, gives none, and the steps
// then say in words how the row numbers changed. No formula is evaluated.

import { attr, child, sheetNameKey, textOf, type Element } from '../store/index.ts';
import {
  tokenizeFormula,
  type FormulaToken,
  type ReferenceToken,
} from '../store/formula/tokenizer.ts';
import type { AxisEdit } from '../store/structure/axis.ts';
import { addsRows, type TotalColumn } from './filter-row-counts.ts';
import { partSum, rowsOf, SHOWN, sumWithRow } from './insert-sums.ts';
import {
  moveReferences,
  movedReferenceText,
  referenceWithRows,
} from '../store/structure/references.ts';

/** The two formulas for a cleared cell, without the `=`. */
export interface EnterAgain {
  /** Its result leaves out the amount of the new row. */
  readonly closing: string;
  /** Its result counts the amount of the new row. */
  readonly opening: string;
  /** The column of the balance in the new row that `opening` links to, 0-based. */
  readonly balance?: number;
}

/** What the steps know about the formula of a cleared cell after the insert, without the `=`. */
export interface AgainForms {
  /** With `opening`: `EnterAgain.closing`. */
  readonly closing?: string;
  /** Its result counts the new row. With no `closing`, each range of the noted text holds that row. */
  readonly opening?: string;
  readonly balance?: number;
  /** The noted text with the new row numbers, when it is not certain that it counts the new row. */
  readonly moved?: string;
  /** The result takes the new row only when it meets a condition, such as the key of `SUMIF`. */
  readonly conditional?: true;
  /** The cell holds the total of some records of the list, such as the ones of one day. */
  readonly group?: true;
  /** `opening` and `closing` add single cells with a formula, such as the totals of two days. */
  readonly ofTotals?: true;
  /**
   * The noted text, when it is no answer. Its row numbers are wrong after the insert. It can be the
   * only field, when no formula can show whole.
   */
  readonly old?: string;
}

/**
 * The text of a plain formula (`x:f/@t` is `normal`, `ST_CellFormulaType`, ECMA-376 Part 1,
 * 18.18.6), or `shared` for a cell of a shared formula. Undefined for an array or a data table.
 */
export function plainFormula(el: Element | undefined, shared?: string): string | undefined {
  const f = child(el, 'x:f');
  const type = f && (attr(f, 't') ?? 'normal');
  return type === 'normal' ? textOf(f!) : type === 'shared' ? shared : undefined;
}

/** A formula text on the sheet `host` after `edit` of `sheet`, or undefined when not certain. */
export function movedText(
  text: string | undefined,
  host: string,
  sheet: string,
  edit: AxisEdit
): string | undefined {
  if (text === undefined) return undefined;
  const context = { edit, sheet: sheetNameKey(sheet), host: sheetNameKey(host), order: new Map() };
  const moved = moveReferences(text, context);
  return moved.ok ? moved.text : undefined;
}

/** Whether a cell of a sheet, by the name of the sheet, held a formula before the insert. */
type IsFormula = (sheet: string, row: number, col: number) => boolean;

/**
 * Whether a formula counts an amount that the range or the link `decided` takes, or undefined when
 * not certain. It does not when it subtracts that range from a total of the same column that takes
 * the new row. With a `-`, a cell with a formula can hold such a total too.
 */
function countsAmount(
  tokens: readonly FormulaToken[],
  decided: ReferenceToken,
  [host, key]: readonly [string, string],
  at: number,
  isFormula: IsFormula
): boolean | undefined {
  const read = tokens.filter((t) => t.kind !== 'space');
  const isMinus = (t: FormulaToken | undefined) => t?.kind === 'operator' && t.text === '-';
  const minus = read.filter(isMinus).length;
  if (minus === 0) return true;
  let totals = 0;
  for (const token of read) {
    if (token.kind !== 'reference' || token === decided) continue;
    const sheet = token.sheet?.sheets[0] ?? host;
    const { from, to = from } = token;
    if (token.shape === 'cell') {
      if (isFormula(sheet, from.row!.index, from.col!.index)) return undefined;
      continue;
    }
    if (sheetNameKey(sheet) !== key) continue;
    if (from.row && to.row) {
      const [low, high] = [from.row.index, to.row.index].sort((a, b) => a - b);
      if (low! >= at || high! < at) continue;
    }
    if (from.col?.index !== decided.from.col?.index || to.col?.index !== decided.to?.col?.index)
      return undefined;
    totals += 1;
  }
  if (totals === 0) return true;
  const k = read.indexOf(decided);
  const subtracted = isMinus(read[k - 3]) && read[k - 2]!.text.toUpperCase() === 'SUM';
  return totals === 1 && minus === 1 && subtracted ? false : undefined;
}

/**
 * The formulas for a cell on the sheet `host` that held `text`, after the insert `edit` of one row
 * in `sheet`. `isFormula` tells whether a cell held a formula before the insert, and `row` is the
 * 0-based row of the cell at that time.
 */
export function enterAgain(
  text: string,
  host: string,
  sheet: string,
  edit: AxisEdit,
  isFormula: IsFormula,
  row?: number
): EnterAgain | undefined {
  const read = tokenizeFormula(text);
  if (!read.ok || edit.kind !== 'insert' || edit.axis !== 'rows' || edit.count !== 1)
    return undefined;
  const { at } = edit;
  const key = sheetNameKey(sheet);
  let closing = '';
  let opening = '';
  let last = 0;
  let references = 0;
  let decided: ReferenceToken | undefined;
  /** The rows of the range that decides. A second range of the same rows changes with it. */
  let rows = '';
  let several = false;
  let link: ReferenceToken | undefined;
  for (const token of read.tokens) {
    // A name can hold a reference, and `:` can join two of them.
    if (token.kind === 'name' || token.kind === 'structured') return undefined;
    if (token.kind === 'operator' && token.text === ':') return undefined;
    if (token.kind !== 'reference') continue;
    references += 1;
    const names = token.sheet?.sheets ?? [host];
    if (names.length !== 1 || token.sheet?.book !== undefined) return undefined;
    if (sheetNameKey(names[0]!) !== key || !token.from.row) continue;
    const from = token.from.row.index;
    const to = token.to?.row?.index ?? from;
    const [low, high] = [Math.min(from, to), Math.max(from, to)];
    const kept = movedReferenceText(token, edit);
    let taken = kept;
    // A typed value in the row of the cell itself, such as the key of a conditional sum.
    const isKey =
      token.shape === 'cell' &&
      low === row &&
      sheetNameKey(host) === key &&
      !isFormula(sheet, low, token.from.col!.index);
    if (isKey) {
      closing += text.slice(last, token.start) + kept;
      opening += text.slice(last, token.start) + kept;
      last = token.start + token.text.length;
      continue;
    }
    if (token.shape === 'cell' ? low === at - 1 || low === at : high === at - 1 || low === at) {
      const same = token.shape !== 'cell' && rows === `${low}:${high}`;
      if (decided && !same) return undefined;
      several ||= decided !== undefined;
      decided ??= token;
      if (token.shape !== 'cell') rows = `${low}:${high}`;
      if (token.shape === 'cell') {
        if (!isFormula(sheet, low, token.from.col!.index)) return undefined;
        link = token;
        taken = referenceWithRows(token, at, at);
      } else {
        const span = high === at - 1 ? [low, at] : [at, high + 1];
        taken = referenceWithRows(token, span[0]!, span[1]!);
      }
    }
    const before = text.slice(last, token.start);
    closing += before + kept;
    opening += before + taken;
    last = token.start + token.text.length;
  }
  if (!decided || (link && references !== 1)) return undefined;
  closing += text.slice(last);
  opening += text.slice(last);
  if (closing.length > SHOWN || opening.length > SHOWN) return undefined;
  if (several && read.tokens.some((t) => t.kind === 'operator' && t.text === '-')) return undefined;
  const counts = countsAmount(read.tokens, decided, [host, key], at, isFormula);
  if (counts === undefined) return undefined;
  if (!counts) return { closing: opening, opening: closing };
  return { closing, opening, ...(link && { balance: link.from.col!.index }) };
}

/** The references of `sheet` in a text on `host`, or undefined when `:` or a prefix leaves a doubt. */
function referencesTo(
  tokens: readonly FormulaToken[],
  host: string,
  sheet: string
): readonly ReferenceToken[] | undefined {
  const found: ReferenceToken[] = [];
  for (const token of tokens) {
    if (token.kind === 'operator' && token.text === ':') return undefined;
    if (token.kind !== 'reference') continue;
    const names = token.sheet?.sheets ?? [host];
    if (names.length !== 1) return undefined;
    if (token.sheet?.book === undefined && sheetNameKey(names[0]!) === sheetNameKey(sheet))
      found.push(token);
  }
  return found;
}

/**
 * The text without the row `row`, when that row is an end of each range that takes it, or undefined.
 * `SUM(C2:C4)` without row 4 is `SUM(C2:C3)`.
 */
export function withoutRow(
  text: string,
  host: string,
  sheet: string,
  row: number
): string | undefined {
  const read = tokenizeFormula(text);
  const own = read.ok ? referencesTo(read.tokens, host, sheet) : undefined;
  let next = '';
  let last = 0;
  for (const token of own ?? []) {
    const [a, b] = [token.from.row?.index, token.to?.row?.index ?? token.from.row?.index];
    if (a === undefined || b === undefined) return undefined;
    const [low, high] = [Math.min(a, b), Math.max(a, b)];
    if (low > row || high < row) continue;
    if (low === high || (low !== row && high !== row)) return undefined;
    const span = low === row ? [low + 1, high] : [low, high - 1];
    next += text.slice(last, token.start) + referenceWithRows(token, span[0]!, span[1]!);
    last = token.start + token.text.length;
  }
  return last > 0 ? next + text.slice(last) : undefined;
}

/**
 * The two formulas for a sum of cells and ranges next to the new row (`partSum`): the moved text, and
 * the same text with the new row in its place. The cells hold amounts, or each one holds a formula,
 * such as the totals of two days (`AgainForms.ofTotals`). In a sum with a range, a factor, or a cell
 * with no formula, a part could count the new row already, so the column must show what it holds.
 */
function sumForms(
  text: string,
  host: string,
  sheet: string,
  edit: AxisEdit,
  isFormula: IsFormula,
  { chain, kindOf }: Pick<Place, 'chain' | 'kindOf'>
): AgainForms | undefined {
  const sum = partSum(text, host, sheet);
  const closing = movedText(text, host, sheet, edit);
  if (!sum || closing === undefined || closing.length > SHOWN) return undefined;
  const { parts, col, factor } = sum;
  if (parts.some((p) => p.low < edit.at && p.high >= edit.at)) return { opening: closing };
  const beside = parts[0]!.low <= edit.at && parts.at(-1)!.high >= edit.at - 1;
  const isOne = rowsOf(sum) === 1;
  if (!beside || (isOne && !chain)) return undefined;
  const cells = parts.every((p) => !p.token.to) && factor === '';
  const formulas = cells ? parts.filter((p) => isFormula(sheet, p.low, col)).length : 0;
  let ofTotals = formulas > 0;
  if (isOne || !cells || (ofTotals && formulas < parts.length)) {
    const kind = kindOf?.(col);
    // A link to one total, or a total with a factor, has no certain answer.
    const isAmount = kind === 'typed' || kind === 'record';
    if (!isAmount && (kind !== 'group' || isOne || factor !== '')) return undefined;
    ofTotals = kind !== 'typed';
  }
  const moved = partSum(closing, host, sheet);
  const opening = moved && sumWithRow(closing, moved, edit.at);
  if (opening === undefined || opening.length > SHOWN) return undefined;
  return { closing, opening, ...(ofTotals && { ofTotals: true as const }) };
}

/** Whether a text surely takes no cell of the 0-based row `row` of `sheet`. */
export function omitsRow(text: string, host: string, sheet: string, row: number): boolean {
  const read = tokenizeFormula(text);
  if (!read.ok || read.tokens.some((t) => t.kind === 'name' || t.kind === 'structured'))
    return false;
  const own = referencesTo(read.tokens, host, sheet);
  return !!own?.every(({ from, to }) => {
    if (!from.row) return false;
    const [low, high] = [from.row.index, to?.row?.index ?? from.row.index].sort((a, b) => a - b);
    return low! > row || high! < row;
  });
}

/** Whether each reference of a text to the list is a range that holds the new row, or whole columns. */
function holdsRow(text: string, host: string, sheet: string, at: number, row: number): boolean {
  const read = tokenizeFormula(text);
  const own = read.ok ? referencesTo(read.tokens, host, sheet) : undefined;
  const ranges = own?.filter((t) => !(t.shape === 'cell' && !t.sheet && t.from.row!.index === row));
  return (
    !!ranges?.length &&
    ranges.every(({ from, to }) => {
      if (!to) return false;
      if (!from.row || !to.row) return !from.row && !to.row;
      const [low, high] = [from.row.index, to.row.index].sort((a, b) => a - b);
      return low! < at && high! >= at;
    })
  );
}

/** What the steps know about the cell of a formula and the list. */
export interface Place {
  /** The 0-based row of the cell before the insert. */
  readonly row: number;
  /**
   * The formula reads single records. Its links can be of another kind than a balance, so only a sum
   * of amounts gives both answers.
   */
  readonly chain: boolean;
  /** What a column of the list holds before the insert (`totalColumn`). It is read only when needed. */
  readonly kindOf?: (col: number) => TotalColumn['kind'] | undefined;
}

/**
 * What the steps can show for a cell on `host` that held `text`, after the insert `edit` of one row
 * in `sheet`.
 */
export function againForms(
  text: string,
  host: string,
  sheet: string,
  edit: AxisEdit,
  isFormula: IsFormula,
  place: Place
): AgainForms | undefined {
  const forms = formsOf(text, host, sheet, edit, isFormula, place);
  const isLost = forms?.opening === undefined && losesRecord(text, host, sheet, edit);
  if (!forms) return isLost ? { old: text } : undefined;
  const conditional = hasCondition(text) && { conditional: true as const };
  const isOld =
    isLost || (forms.opening !== undefined && ![forms.closing, forms.opening].includes(text));
  return { ...forms, ...conditional, ...(isOld && { old: text }) };
}

const tokensOf = (text: string): readonly FormulaToken[] => {
  const read = tokenizeFormula(text);
  return read.ok ? read.tokens : [];
};

/**
 * Whether the noted text leaves out a record that it took before the insert `edit`: a range moved, or
 * one of the cells that it adds in one column. One link can still be right, such as `Bank!D2` for the newest balance.
 */
function losesRecord(text: string, host: string, sheet: string, edit: AxisEdit): boolean {
  const moved = movedText(text, host, sheet, edit);
  if (moved === undefined || moved === text) return false;
  const tokens = tokensOf(text);
  const own = referencesTo(tokens, host, sheet);
  if (!own || own.some((t) => t.shape === 'range')) return own !== undefined;
  // `D2-D3` compares the newest records, and it can still be right.
  if (tokens.some((t) => t.kind === 'operator' && t.text === '-')) return false;
  return new Set(own.map((t) => t.from.col?.index)).size < own.length;
}

/** Whether a formula takes some rows by a condition, such as `SUMIF` (18.17.7.307). */
function hasCondition(text: string): boolean {
  const read = tokenizeFormula(text);
  return read.ok && read.tokens.some((t) => t.kind === 'function' && /IFS?$/i.test(t.text));
}

function formsOf(
  text: string,
  host: string,
  sheet: string,
  edit: AxisEdit,
  isFormula: IsFormula,
  place: Place
): AgainForms | undefined {
  const { row, chain } = place;
  const both =
    (chain ? undefined : enterAgain(text, host, sheet, edit, isFormula, row)) ??
    sumForms(text, host, sheet, edit, isFormula, place);
  if (both) return both;
  const moved = movedText(text, host, sheet, edit);
  if (moved === undefined || moved.length > SHOWN) return undefined;
  if (!holdsRow(text, host, sheet, edit.at, row)) return { moved };
  // The row is in the range. `INDEX` or a factor of 0 can still leave its amount out.
  const counts = hasCondition(text) || addsRows({ text: moved, host, row, col: 0 });
  return counts ? { opening: moved } : { moved };
}

/**
 * `forms` with each text changed by `change`, or undefined when one of them gives none. The old text
 * goes, because the user noted it before the change.
 */
export function changedForms(
  { balance, conditional, group, ofTotals, ...texts }: AgainForms,
  change: (text: string) => string | undefined
): AgainForms | undefined {
  const next: { closing?: string; opening?: string; moved?: string } = {};
  for (const key of ['closing', 'opening', 'moved'] as const) {
    const text = texts[key];
    if (text === undefined) continue;
    const changed = change(text);
    if (changed === undefined) return undefined;
    next[key] = changed;
  }
  return {
    ...next,
    ...(balance !== undefined && { balance }),
    ...(conditional && { conditional }),
    ...(group && { group }),
    ...(ofTotals && { ofTotals }),
  };
}
