// The editor flags references to the cell itself and words the workbook does not define, such as
// `Kitchen` in
// `=SUMIF(C5:C24,Kitchen,D5:D24)`. Without its quotes, text reads as a name, so the formula is valid
// and the store takes it. The status strip says which word it is and how to write text. The formula
// stays as the user entered it: the user can define the name later.
//
// ECMA-376 Part 1:
// - 18.2.2: x:calcPr (CT_CalcPr), @iterate. A circular reference may be intentional. The
//   editor warns about a direct reference to the cell. It neither evaluates nor removes the formula.
// - 18.3.1.40: x:f (CT_CellFormula) holds the formula. See formula-point.ts for A1 bounds.
// - 18.17.2.1: a string-constant is text between double quotes.
// - 18.17.2.5: a word with no quotes is a name, in any case.
// - 18.17.2.2: `*` multiplies, and `&` joins text.
// - 18.17.7.307 and 18.17.7.55 (SUMIF, COUNTIF) and 18.17.7.147 (IF): arguments that can be text.
// - 18.2.5 (`CT_DefinedName`): the names of the workbook and of one sheet (`@localSheetId`), and the
//   reserved names that start with `_xlnm.`.
//
// These words get no caution:
// - a name or a table of the workbook (`workbookNames`), also a hidden name and a name of another
//   sheet. The caution never says that one exists;
// - a name with a sheet or a workbook before it, and a reserved name;
// - a name that the formula had when the edit opened, from a file or from the user;
// - a formula from `enterValue`, a paste in the grid, a file, and the store.
//
// When it shows: on the sheet of the cell, while the edit is the newest step of the undo history. The
// next change ends it, and an undo of that change shows it again. A connected edit shows it when the
// writer confirms the edit.
//
// Work: one read of the tokens at the commit, never at a key, and no read of a cell.

import type { GridPoint } from '../contracts/index.ts';
import {
  formatCellRef,
  type StoreChange,
  type WorkbookDocumentStore,
  type WorkbookOp,
} from '../store/index.ts';
import { isA1Cell, tokenizeFormula, type FormulaToken } from '../store/formula/tokenizer.ts';
import { historyDepth } from '../store/store/history-depth.ts';
import { displayName, type EditorTranslate } from './cell-input.ts';
import { workbookNames, type FormulaNameSource } from './formula-names.ts';
import { refersToCell } from './formula-point.ts';
import { takesText } from './formula-suggest.ts';

/**
 * A reference to the cell of a formula or an unknown name in it. The editor keeps the formula as entered.
 *
 * @public
 */
export interface FormulaCaution {
  /** The cell of the formula, such as `D8`. */
  readonly ref: string;
  /** The address for a self-reference or the first unknown name, with any spaces between words. */
  readonly name: string;
  /**
   * The cell itself for a direct reference, or what the word suggests: `text` where a formula takes text, `multiply` for a cell
   * and a cell or a number with an `x` between them (`D5xE5`), `join` for a word after a value
   * (`D5 kg`), else `name`.
   */
  readonly kind: 'text' | 'multiply' | 'join' | 'name' | 'self';
  /** The number of other such words in the formula. */
  readonly others: number;
}

interface Noted {
  readonly partName: string;
  readonly caution: FormulaCaution;
}

// ------------------------------------------------------------------ the words

/** The operators beside which a word is more likely text than a number. */
const TEXT_OPERATORS: ReadonlySet<string> = new Set(['=', '<>', '&']);

/** The two sides of `D5xE5` or `D5x2`, or null. */
function factors(name: string): readonly [string, string] | null {
  // A cell ends in its row number (18.17.2.3.1). Look once for x after a digit.
  // An x in column letters cannot separate the factors.
  const at = name.search(/\d[xX]/) + 1;
  if (at === 0) return null;
  const left = name.slice(0, at);
  const right = name.slice(at + 1);
  if (!isA1Cell(left) || right.includes('$')) return null;
  return isA1Cell(right) || /^\d+$/.test(right) ? [left, right] : null;
}

/** The open call around a token, and the number of commas before the token in it. */
interface Call {
  /** Null for a group and an array-constant. */
  readonly name: string | null;
  place: number;
}

/** What the tokens beside a word suggest. `spaced`: a space and no operator is before the word. */
function kindOf(
  name: string,
  before: FormulaToken | undefined,
  after: FormulaToken | undefined,
  spaced: boolean,
  call: Call | undefined
): FormulaCaution['kind'] {
  const product = factors(name);
  if (product && isA1Cell(product[1])) return 'multiply';
  const ends = after === undefined || after.kind === 'separator' || after.kind === 'close';
  const starts = before?.kind === 'separator' || before?.kind === 'open';
  if (spaced && !starts && before && before.kind !== 'operator') return ends ? 'join' : 'name';
  const beside = (t: FormulaToken | undefined) =>
    t?.kind === 'operator' && TEXT_OPERATORS.has(t.text);
  if ((beside(before) && (ends || beside(after))) || (beside(after) && (starts || !before)))
    return 'text';
  if (starts && ends && call?.name && takesText(call.name, call.place)) return 'text';
  // `M8x20` can be the text of a criterion, so a number is a factor only outside such a place.
  return product ? 'multiply' : 'name';
}

/** The names of `text` with no prefix, in upper case. */
function namesIn(text: string): Set<string> {
  const read = text.startsWith('=') ? tokenizeFormula(text.slice(1)) : undefined;
  const names = (read?.ok ? read.tokens : []).filter((t) => t.kind === 'name' && !t.sheet);
  return new Set(names.map((t) => t.text.toUpperCase()));
}

/**
 * The caution for the formula `text`, or null. `opened` is the content of the cell when the edit
 * opened. @internal
 */
export function cautionFor(
  text: string,
  opened: string,
  source: FormulaNameSource,
  cell?: GridPoint
): Omit<FormulaCaution, 'ref'> | null {
  const read = text.startsWith('=') ? tokenizeFormula(text.slice(1)) : undefined;
  if (!read?.ok) return null;
  const { tokens } = read;
  const sheet = source.index.sheets[source.sheet]?.name;
  if (cell && sheet && refersToCell(tokens, cell, sheet)) {
    const was = opened.startsWith('=') ? tokenizeFormula(opened.slice(1)) : null;
    if (!was?.ok || !refersToCell(was.tokens, cell, sheet))
      return { name: formatCellRef(cell), kind: 'self', others: 0 };
  }
  if (!tokens.some((t) => t.kind === 'name')) return null;
  const [old, holds] = [namesIn(opened), workbookNames(source)];
  const checked = new Map<string, boolean>();
  const unknown = (t: FormulaToken | undefined): boolean => {
    if (t?.kind !== 'name' || t.sheet) return false;
    const key = t.text.toUpperCase();
    let is = checked.get(key);
    if (is === undefined) {
      is = !old.has(key) && !key.startsWith('_XL') && !holds(t.text) && !holds(`_xlnm.${t.text}`);
      checked.set(key, is);
    }
    return is;
  };
  const found = new Map<string, FormulaCaution['kind']>();
  let first = '';
  const calls: Call[] = [];
  let before: FormulaToken | undefined;
  for (let k = 0; k < tokens.length; k += 1) {
    const t = tokens[k]!;
    if (t.kind === 'space') continue;
    if (t.kind === 'open' || t.kind === 'arrayOpen')
      calls.push({ name: before?.kind === 'function' ? before.text : null, place: 0 });
    else if (t.kind === 'close' || t.kind === 'arrayClose') calls.pop();
    else if (t.kind === 'separator' && calls.length > 0) calls.at(-1)!.place += 1;
    else if (unknown(t)) {
      const spaced = tokens[k - 1]?.kind === 'space';
      // `Food Cost` is one text, although it reads as two names with a space between them.
      let end = k;
      while (tokens[end + 1]?.kind === 'space' && unknown(tokens[end + 2])) end += 2;
      let next = end + 1;
      while (tokens[next]?.kind === 'space') next += 1;
      const name = tokens
        .slice(k, end + 1)
        .map((part) => (part.kind === 'space' ? ' ' : part.text))
        .join('');
      const key = name.toUpperCase();
      if (found.size === 0) first = name;
      if (!found.has(key)) found.set(key, kindOf(name, before, tokens[next], spaced, calls.at(-1)));
      k = end;
    }
    before = tokens[k];
  }
  if (found.size === 0) return null;
  return { name: first, kind: found.get(first.toUpperCase())!, others: found.size - 1 };
}

// ------------------------------------------------------------------ the edit and its notice

/**
 * The cautions of an open workbook, by the identity of the history entry of their edit. It holds
 * them weakly: they go when the store drops the entry. @internal
 */
export class FormulaCautions {
  readonly #byEntry = new WeakMap<object, Noted>();

  /** The caution of an edit that the store did not apply yet, by the first op of the edit. */
  readonly #waiting = new WeakMap<object, Noted>();

  /** Keep the caution of the committed formula `text` of a cell with its `ops`, until the store applies them. */
  note(
    ops: readonly WorkbookOp[],
    source: FormulaNameSource,
    partName: string,
    cell: GridPoint,
    text: string,
    opened: string
  ): void {
    const found = cautionFor(text, opened, source, cell);
    if (found && ops[0])
      this.#waiting.set(ops[0], { partName, caution: { ref: formatCellRef(cell), ...found } });
  }

  /** Keep the caution of `ops` with `sent`, the ops that a connected session applies later. */
  carry(ops: readonly WorkbookOp[], sent: readonly object[]): void {
    const noted = ops[0] && this.#waiting.get(ops[0]);
    if (noted && sent[0]) this.#waiting.set(sent[0], noted);
  }

  /** Follow a change that `store` just made. */
  follow(store: WorkbookDocumentStore, change: StoreChange): void {
    if (change.origin === 'undo' || change.origin === 'redo') return;
    const noted = change.ops[0] && this.#waiting.get(change.ops[0]);
    const { newest } = historyDepth(store);
    if (noted && newest) this.#byEntry.set(newest, noted);
  }

  /** The caution for the worksheet part `partName`, or null. The same object while it shows. */
  notice(store: WorkbookDocumentStore, partName: string | undefined): FormulaCaution | null {
    const { newest } = historyDepth(store);
    const noted = newest && this.#byEntry.get(newest);
    return noted && noted.partName === partName ? noted.caution : null;
  }
}

/** The full and the brief text of the caution. @internal */
export function formulaCautionText(
  { ref: cell, name: word, kind, others }: FormulaCaution,
  t: EditorTranslate
): { readonly text: string; readonly brief: string } {
  if (kind === 'self')
    return {
      text: t('status.formulaCaution.self', { cell }),
      brief: t('status.formulaCaution.selfBrief', { cell }),
    };
  const name = displayName(word);
  const product = kind === 'multiply' ? (factors(word)?.join('*') ?? '') : '';
  const main = t(`status.formulaCaution.${kind}`, { cell, name, product });
  return {
    text: others > 0 ? `${main} ${t('status.formulaCaution.more', { count: others })}` : main,
    brief: t('status.formulaCaution.short', { cell, name }),
  };
}
