// Point at cells while a formula is typed: the references of a draft for the grid to outline, the
// draft with a pointed range in it, and the draft with the `$` markers of one reference changed.
// The text is a draft of `x:f` (`CT_CellFormula`, `ST_Formula`, ECMA-376 Part 1, 18.3.1.40) with
// its leading `=`. Every offset counts from that `=`, as the selection of a text area does, and
// every end is exclusive.
//
// The formula tokenizer reads the text, so a string constant (Part 1, 18.17.2.1), a name (Part 1,
// 18.17.2.5) and a function name never read as a reference. A draft can have open parentheses
// (`=SUM(`). Any other text that the tokenizer cannot read refuses an edit.
//
// `pointFormula` writes in three places only:
// - over one reference to the shown sheet, or to any sheet for a pick on a sheet that the user went
//   to in the edit: the selected one, or the one that the caret touches;
// - over the selected end of a cell range of the shown sheet (`E14` in `E5:E14`), which takes one
//   cell;
// - where the syntax (Part 1, 18.17.2 and 18.17.2.2) needs an operand and the draft has none:
//   after the `=`, a `(`, a `,` or an operator other than the postfix `%`.
// `extendFormula` keeps the first cell of a reference, and moves or adds its second cell.
//
// A reference with no sheet name designates cells of the worksheet of the formula (Part 1,
// 18.17.2.3). So while the user picks cells on another worksheet, each written reference gets the
// `work-sheet-prefix` of that worksheet, with an apostrophe in its name doubled. The prefix is
// before both ends of a range, so the second end has none.
// At the end of a complete formula the caret points at nothing, so a press on a cell can commit
// the formula. The result is read again, and is refused unless the written text reads as the
// range that was pointed at.
//
// Nothing here has a DOM, reads the workbook, or evaluates a formula. The cost follows the length
// of the text, which the tokenizer caps, never the size of a range.

import type { GridPoint, GridRange } from '../contracts/index.ts';
import {
  MAX_COLS,
  MAX_FORMULA_DEPTH,
  MAX_FORMULA_LENGTH,
  MAX_ROWS,
  checkFormulaGrammar,
  checkRangeEnds,
  columnLetters,
  sheetNameKey,
  sheetPrefixText,
  tokenizeFormula,
  type FormulaToken,
  type RefEnd,
} from '../store/index.ts';
import { inRange } from './selection.ts';
import { formulaHint, listArgumentAt, MAX_ARGUMENTS } from './formula-suggest.ts';

/** The most references that `formulaReferences` gives. */
const MAX_REFERENCES = 64;
/** The number of colors that the references of a draft take in turn. */
const REFERENCE_COLORS = 6;

/** One reference of a formula draft to cells of the shown sheet. */
export interface FormulaReference {
  /** The offset of its first character, the sheet prefix included. */
  readonly start: number;
  /** The offset after its last character. */
  readonly end: number;
  /** The cells that it names. Whole columns and whole rows reach the edges of the grid. */
  readonly range: GridRange;
  /** A color index from 0 to 5. References to the same range have the same one. */
  readonly color: number;
}

/** A token of a draft that is one reference, with its sheet prefix. */
export type ReferenceToken = Extract<FormulaToken, { kind: 'reference' }>;

/** The tokens of a draft without its `=`. */
export interface Draft {
  readonly tokens: readonly FormulaToken[];
  /** Whether each parenthesis and brace of the draft is closed. */
  readonly closed: boolean;
}

const NO_NAMES: ReadonlySet<string> = new Set();

/** The shown sheet, by the key of its name, and whether the formula is in a cell of another one. */
interface Shown {
  readonly key: string;
  readonly elsewhere: boolean;
}

function shownSheet(sheetName: string, homeName: string): Shown {
  const key = sheetNameKey(sheetName);
  return { key, elsewhere: sheetNameKey(homeName) !== key };
}

/**
 * Read a draft that can end with open parentheses, or null. The tokenizer gives no tokens for
 * such text, so the read adds the missing ends. With more `)` than can be open, it stops at the
 * first one too many, which gives the number of open parentheses in one read. Only the innermost
 * open bracket can be the brace of an array constant, because `array-constant` holds constants
 * and no parentheses (ECMA-376 Part 1, 18.17.2.1).
 */
export function readDraft(body: string): Draft | null {
  const read = tokenizeFormula(body);
  if (read.ok) return { tokens: read.tokens, closed: true };
  if (read.problem === 'empty') return { tokens: [], closed: false };
  if (read.problem !== 'unbalanced' || read.at !== body.length) return null;
  for (const brace of ['', '}']) {
    const text = body + brace;
    const past = tokenizeFormula(text + ')'.repeat(MAX_FORMULA_DEPTH + 1));
    if (past.ok || past.problem !== 'unbalanced') continue;
    const all = tokenizeFormula(text + ')'.repeat(Math.max(0, past.at - text.length)));
    if (all.ok) return { tokens: all.tokens.filter((t) => t.start < body.length), closed: false };
  }
  return null;
}

/**
 * Whether a token is on the shown sheet: by the prefix of that sheet alone, or by no prefix in a
 * formula of that sheet. A prefix can also name another workbook or a range of sheets (ECMA-376
 * Part 1, 18.17.2.3).
 */
function onSheet(token: FormulaToken, { key, elsewhere }: Shown): boolean {
  const prefix = 'sheet' in token ? token.sheet : undefined;
  if (!prefix) return !elsewhere;
  if (prefix.book !== undefined || prefix.sheets.length !== 1) return false;
  return sheetNameKey(prefix.sheets[0]!) === key;
}

/** The cells of a reference. Its ends can be in any order (`B2:A1`). */
function rangeOf({ from, to = from }: ReferenceToken): GridRange {
  const [r1, r2] = [from.row?.index ?? 0, to.row?.index ?? MAX_ROWS - 1];
  const [c1, c2] = [from.col?.index ?? 0, to.col?.index ?? MAX_COLS - 1];
  return {
    start: { row: Math.min(r1, r2), col: Math.min(c1, c2) },
    end: { row: Math.max(r1, r2), col: Math.max(c1, c2) },
  };
}

/**
 * Does a reference name this cell, or a range that contains it? Compare the bounds of each A1
 * reference once, even for a whole column (ECMA-376 Part 1, 18.17.2.3.1). A reference alone cannot
 * tell whether the result depends on the cell. For example, a function may need only its address.
 */
export function refersToCell(
  tokens: readonly FormulaToken[],
  cell: GridPoint,
  sheetName: string
): boolean {
  const sheet = shownSheet(sheetName, sheetName);
  return tokens.some((t, i) => {
    if (t.kind !== 'reference' || !onSheet(t, sheet)) return false;
    // A separate range operator can give its second cell the sheet of the first cell.
    if (!t.sheet && isColon(tokens[before(tokens, i)])) return false;
    return inRange(rangeOf(t), cell);
  });
}

/**
 * The first 64 references of the draft `text` to cells of the sheet `sheetName`, in text order,
 * or none when `text` is not a formula. `homeName` is the sheet of the formula, when it is another
 * one: a reference with no sheet name is on that sheet. When the tokenizer stops inside the text,
 * such as at a string with no closing quote, the references before that place are given.
 */
export function formulaReferences(
  text: string,
  sheetName: string,
  homeName = sheetName
): readonly FormulaReference[] {
  if (!text.startsWith('=')) return [];
  const body = text.slice(1);
  let draft = readDraft(body);
  if (!draft) {
    const read = tokenizeFormula(body);
    if (!read.ok && read.problem !== 'invalid-character') draft = readDraft(body.slice(0, read.at));
  }
  const sheet = shownSheet(sheetName, homeName);
  const colors = new Map<string, number>();
  const out: FormulaReference[] = [];
  for (const token of draft?.tokens ?? []) {
    if (token.kind !== 'reference' || !onSheet(token, sheet)) continue;
    const range = rangeOf(token);
    const key = `${range.start.row},${range.start.col},${range.end.row},${range.end.col}`;
    const color = colors.get(key) ?? colors.size % REFERENCE_COLORS;
    colors.set(key, color);
    const start = token.start + 1;
    out.push({ start, end: start + token.text.length, range, color });
    if (out.length === MAX_REFERENCES) break;
  }
  return out;
}

/** Whether `start` and `end` are offsets in the formula `text`, after its `=`. */
function editable(text: string, start: number, end: number): boolean {
  return (
    text.startsWith('=') &&
    Number.isInteger(start) &&
    Number.isInteger(end) &&
    start >= 1 &&
    start <= end &&
    end <= text.length
  );
}

/** The one reference that is selected from `start` to `end`, or that the caret there touches. */
function referenceAt(
  tokens: readonly FormulaToken[],
  start: number,
  end: number
): ReferenceToken | undefined {
  const found = tokens.filter((t): t is ReferenceToken => {
    if (t.kind !== 'reference') return false;
    const last = t.start + t.text.length;
    return start === end ? t.start <= start && start <= last : t.start === start && last === end;
  });
  return found.length === 1 ? found[0] : undefined;
}

const isColon = (t: FormulaToken | undefined): boolean => t?.kind === 'operator' && t.text === ':';

/** The position of the last token before `k` that is not a space, or -1. */
function before(tokens: readonly FormulaToken[], k: number): number {
  let i = k - 1;
  while (tokens[i]?.kind === 'space') i -= 1;
  return i;
}

/** Whether the token at `k` is an operand of a range operator (`E14` in `E5 : E14`). */
export function besideColon(tokens: readonly FormulaToken[], k: number): boolean {
  let next = k + 1;
  while (tokens[next]?.kind === 'space') next += 1;
  return isColon(tokens[before(tokens, k)]) || isColon(tokens[next]);
}

/** Whether `token` is a cell that is an operand of a range operator. */
const cellOfRange = (tokens: readonly FormulaToken[], token: ReferenceToken): boolean =>
  token.shape === 'cell' && besideColon(tokens, tokens.indexOf(token));

/** Whether the caret `from` is at the end of a complete formula that ends in the reference `old`. */
function endsFormula(
  { tokens, closed }: Draft,
  old: ReferenceToken,
  from: number,
  to: number
): boolean {
  const last = old.start + old.text.length;
  const trailing =
    from === to && from === last && tokens.every((t) => t.start < last || t.kind === 'space');
  return trailing && closed && isComplete(tokens);
}

/** One end of a cell range, with the offsets of its text without the sheet prefix. */
interface SelectedEnd {
  readonly range: ReferenceToken;
  readonly old: RefEnd;
  readonly start: number;
  readonly end: number;
}

/**
 * The end of a cell range (`A1:B2`) that is selected exactly from `start` to `end`, its `$` markers
 * included. The selection of the first end can include the sheet prefix, which belongs to the whole
 * range (`work-sheet-prefix`, ECMA-376 Part 1, 18.17.2.3).
 */
function selectedEnd(
  tokens: readonly FormulaToken[],
  start: number,
  end: number
): SelectedEnd | undefined {
  for (const range of tokens) {
    if (range.kind !== 'reference' || range.shape !== 'range' || !range.to) continue;
    const last = range.start + range.text.length;
    if (start < range.start || last < end) continue;
    const first = range.start + (range.sheet?.raw.length ?? 0);
    // The text after the prefix has one colon. A quoted prefix can have another one.
    const colon = range.start + range.text.lastIndexOf(':');
    if (end === colon && (start === first || start === range.start))
      return { range, old: range.from, start: first, end };
    if (start === colon + 1 && end === last) return { range, old: range.to, start, end };
  }
  return undefined;
}

/**
 * Whether the syntax needs an operand at the caret `at` and the draft has none there, and whether
 * the token before it is the range operator. `%` is a postfix operator, so no operand follows it
 * (ECMA-376 Part 1, 18.17.2.2).
 */
function gapAt(tokens: readonly FormulaToken[], at: number): 'operand' | 'range-end' | null {
  let next = tokens.findIndex((t) => t.start + t.text.length > at);
  if (next < 0) next = tokens.length;
  const here = tokens[next];
  if (here && here.start < at && here.kind !== 'space') return null;
  const left = tokens[before(tokens, next)];
  if (here?.kind === 'space') next += 1;
  const right = tokens[next];
  if (right && right.kind !== 'operator' && right.kind !== 'separator' && right.kind !== 'close')
    return null;
  if (isColon(left)) return 'range-end';
  const open = !left || left.kind === 'open' || left.kind === 'separator';
  return open || (left.kind === 'operator' && left.text !== '%') ? 'operand' : null;
}

/** Whether `range` is inside the grid (ECMA-376 Part 1, 18.17.5.1), with its start first. */
function inGrid({ start, end }: GridRange): boolean {
  const axis = (from: number, to: number, count: number): boolean =>
    Number.isInteger(from) && Number.isInteger(to) && from >= 0 && from <= to && to < count;
  return axis(start.row, end.row, MAX_ROWS) && axis(start.col, end.col, MAX_COLS);
}

const isCell = ({ start, end }: GridRange): boolean =>
  start.row === end.row && start.col === end.col;

/** Whether the first and the last column or row of a reference have a `$` marker. */
function markers(
  old: ReferenceToken | undefined,
  axis: 'row' | 'col'
): readonly [boolean, boolean] {
  const from = old?.from[axis];
  const to = (old?.to ?? old?.from)?.[axis];
  if (!from || !to) return [false, false];
  return from.index <= to.index ? [from.absolute, to.absolute] : [to.absolute, from.absolute];
}

/** One end of an A1 reference, with its `$` markers. */
function endText({ col, row }: RefEnd): string {
  const column = col ? `${col.absolute ? '$' : ''}${columnLetters(col.index + 1)}` : '';
  return column + (row ? `${row.absolute ? '$' : ''}${row.index + 1}` : '');
}

/**
 * The A1 reference of `range`, with the `$` markers of the reference `old` that it replaces: a
 * cell (`A1`), a range (`A1:B2`), whole columns (`A:B`) or whole rows (`1:2`), the forms of
 * `A1-reference` (ECMA-376 Part 1, 18.17.2.3.1). `old` gives a cell's markers to both ends.
 */
function rangeText(range: GridRange, old: ReferenceToken | undefined): string {
  const { start, end } = range;
  const allRows = start.row === 0 && end.row === MAX_ROWS - 1;
  const allCols = !allRows && start.col === 0 && end.col === MAX_COLS - 1;
  const [cols, rows] = [markers(old, 'col'), markers(old, 'row')];
  const side = (at: GridRange['start'], n: 0 | 1): string =>
    endText({
      ...(allCols ? {} : { col: { index: at.col, absolute: cols[n] } }),
      ...(allRows ? {} : { row: { index: at.row, absolute: rows[n] } }),
    });
  return isCell(range) ? side(start, 0) : `${side(start, 0)}:${side(end, 1)}`;
}

/**
 * Whether the draft `body` reads with the text from `start` to `end` as one reference to the
 * sheet `sheet`, in a place that the syntax up to `end` allows. The cell of a range end
 * (`rangeEnd`) can also read as the second end of a longer reference (`A1:` and `B2`).
 */
function readsAs(
  body: string,
  start: number,
  end: number,
  sheet: Shown,
  rangeEnd: boolean
): boolean {
  const tokens = readDraft(body)?.tokens;
  if (!tokens) return false;
  const k = tokens.findIndex((t) => t.start + t.text.length === end);
  const token = tokens[k];
  if (token?.kind !== 'reference' || !onSheet(token, sheet)) return false;
  if (token.start !== start && !(rangeEnd && token.shape === 'range' && token.start < start))
    return false;
  // An array constant holds no reference (ECMA-376 Part 1, 18.17.2.1).
  let braces = 0;
  for (let i = 0; i < k; i += 1) {
    if (tokens[i]!.kind === 'arrayOpen') braces += 1;
    else if (tokens[i]!.kind === 'arrayClose') braces -= 1;
  }
  if (braces > 0) return false;
  // Both operands of the range operator are on one sheet: `Data!A1:B2:` takes no cell of another.
  for (let i = before(tokens, k); isColon(tokens[i]); i = before(tokens, i)) {
    i = before(tokens, i);
    if (tokens[i] && !onSheet(tokens[i]!, sheet)) return false;
  }
  // Text after the reference can be unfinished. A problem before it is one that stays.
  const problem = checkFormulaGrammar(tokens);
  const ends = checkRangeEnds(tokens, NO_NAMES);
  return !(problem && problem.at < end) && !(ends && ends.at < end);
}

/**
 * The draft `body` with the cell `cell` in place of one end of a range, with the `$` markers of
 * that end. The two ends can then be in any order. Null when the range is not on the sheet `sheet`.
 */
function pointEnd(
  body: string,
  { range, old, start, end }: SelectedEnd,
  cell: GridRange['start'],
  sheet: Shown
): { text: string; start: number; end: number } | null {
  if (!onSheet(range, sheet)) return null;
  const written = endText({
    col: { index: cell.col, absolute: old.col?.absolute ?? false },
    row: { index: cell.row, absolute: old.row?.absolute ?? false },
  });
  const next = body.slice(0, start) + written + body.slice(end);
  const last = range.start + range.text.length + written.length - (end - start);
  // The whole range must read as one reference again, not only its new end.
  if (!readsAs(next, range.start, last, sheet, false)) return null;
  return { text: `=${next}`, start: start + 1, end: start + 1 + written.length };
}

/**
 * The draft `text` with a reference to `range` of the shown sheet `sheetName`, at the caret or the
 * selection from `start` to `end`. The offsets of the result span the written reference. A replaced
 * reference keeps its `$` markers and its prefix of that sheet. `homeName` is the sheet of the
 * edited cell, when it is another one: the written reference then names the shown sheet, and it can
 * replace a reference to any sheet, but not one operand of a range operator. `anySheet` lets a pick
 * on the sheet of the edited cell do so too (`Draft.anySheet`). When the selection is exactly one
 * end of a cell range, only that end changes. All other text stays as it is.
 *
 * Null when the draft takes no reference there: at the end of a complete formula, in a string, a
 * number or a name, over a reference to another sheet or workbook with neither of the two above, over
 * a selection that is not exactly one reference or one end, or in text that the tokenizer cannot
 * read. The range operator takes two references (ECMA-376 Part 1, 18.17.2.2), so an end of a range
 * takes only one cell: a range there would make a chain (`E5:E8:E10`). For a drag, pass the draft of
 * its start with each new range. The normalized range loses the direction of a drag. Pass
 * `movingCell` to move one end to the pointer in either direction (18.17.2.3.1, A1-style cell
 * references).
 */
export function pointFormula(
  text: string,
  start: number,
  end: number,
  range: GridRange,
  sheetName: string,
  movingCell?: GridRange['start'],
  homeName = sheetName,
  anySheet = false
): { text: string; start: number; end: number } | null {
  if (!editable(text, start, end) || !inGrid(range)) return null;
  const body = text.slice(1);
  const draft = readDraft(body);
  if (!draft) return null;
  const { tokens } = draft;
  const sheet = shownSheet(sheetName, homeName);
  let [from, to] = [start - 1, end - 1];
  let prefix = '';
  let rangeEnd = false;
  const old = referenceAt(tokens, from, to);
  const one = old ? undefined : selectedEnd(tokens, from, to);
  const cell = isCell(range) ? range.start : movingCell;
  if (
    cell &&
    (!inGrid({ start: range.start, end: cell }) || !inGrid({ start: cell, end: range.end }))
  )
    return null;
  if (one) return cell ? pointEnd(body, one, cell, sheet) : null;
  let singleEnd = false;
  if (old) {
    const here = onSheet(old, sheet);
    singleEnd = cellOfRange(tokens, old);
    // Both operands of the range operator are on one sheet.
    if (!here && (singleEnd || !(sheet.elsewhere || anySheet))) return null;
    if (endsFormula(draft, old, from, to)) return null;
    [from, to] = [old.start, old.start + old.text.length];
    if (here) prefix = old.sheet?.raw ?? '';
    else if (sheet.elsewhere) prefix = sheetPrefixText([sheetName]);
  } else {
    const gap = from === to ? gapAt(tokens, from) : null;
    if (!gap) return null;
    rangeEnd = gap === 'range-end';
    singleEnd = rangeEnd;
    // The prefix of the first end of a range is the prefix of the whole range.
    if (sheet.elsewhere && !rangeEnd) prefix = sheetPrefixText([sheetName]);
  }
  if (singleEnd && !cell) return null;
  const picked = singleEnd && cell ? { start: cell, end: cell } : range;
  const written = prefix + rangeText(picked, old);
  const next = body.slice(0, from) + written + body.slice(to);
  if (!readsAs(next, from, from + written.length, sheet, rangeEnd)) return null;
  return { text: `=${next}`, start: from + 1, end: from + 1 + written.length };
}

/**
 * Where to start moving a selected reference with the arrow keys. A selected end of a range
 * starts at that end, including the second end. A whole row or column has no starting cell.
 * On a different sheet the current selection supplies the start (18.17.2.3).
 * A1-reference, ECMA-376 Part 1, 18.17.2.3.1. See `__tests__/formula-arrows-edit.test.ts`.
 */
export function selectedCellAt(
  text: string,
  start: number,
  end: number,
  sheetName: string,
  homeName = sheetName
): GridPoint | undefined {
  if (start === end || !editable(text, start, end)) return;
  const tokens = readDraft(text.slice(1))?.tokens ?? [];
  const old = referenceAt(tokens, start - 1, end - 1);
  const one = old ? undefined : selectedEnd(tokens, start - 1, end - 1);
  const token = old ?? one?.range;
  if (!token || !onSheet(token, shownSheet(sheetName, homeName))) return;
  const cell = one?.old ?? token.from;
  if (cell?.col && cell.row) return { col: cell.col.index, row: cell.row.index };
}

/**
 * The first cell of the reference that is selected from `start` to `end`, or that the caret there
 * touches, as it is written: `D14` in `D14:D5`. It is the one that stays while `extendFormula` moves
 * the other end. `'lines'` for whole columns or rows, which have no first cell to extend from
 * (`A1-reference`, ECMA-376 Part 1, 18.17.2.3.1). Null for no reference, and for an operand of a
 * separate range operator (`E14` in `E5 : E14`): `pointFormula` changes that end alone.
 */
export function firstCellAt(text: string, start: number, end: number): GridPoint | 'lines' | null {
  if (!editable(text, start, end)) return null;
  const tokens = readDraft(text.slice(1))?.tokens ?? [];
  const old = referenceAt(tokens, start - 1, end - 1);
  if (!old || cellOfRange(tokens, old)) return null;
  const { col, row } = old.from;
  return col && row ? { row: row.index, col: col.index } : 'lines';
}

/**
 * The draft `text` with the reference at the caret or the selection from `start` to `end` going from
 * its first cell to `cell`: `D5` and `D5:D14` give `D5:D24`. The first cell, its `$` markers and the
 * sheet prefix stay as they are written, so the two ends can be in any order. The second end keeps
 * its own markers, or takes those of a single cell. With `cell` on the first cell, the reference is
 * that one cell. The offsets of the result span the reference.
 *
 * Null when there is no such reference to cells of the sheet `sheetName` (`cell-reference`, ECMA-376
 * Part 1, 18.17.2.3).
 */
export function extendFormula(
  text: string,
  start: number,
  end: number,
  cell: GridPoint,
  sheetName: string,
  homeName = sheetName
): { text: string; start: number; end: number } | null {
  const from = firstCellAt(text, start, end);
  if (!from || from === 'lines' || !inGrid({ start: cell, end: cell })) return null;
  const body = text.slice(1);
  const old = referenceAt(readDraft(body)?.tokens ?? [], start - 1, end - 1)!;
  const { col, row } = old.to ?? old.from;
  // The text after the prefix has one colon at most. A quoted prefix can have another one.
  const first = old.to ? old.text.slice(0, old.text.lastIndexOf(':')) : old.text;
  const second = endText({
    col: { index: cell.col, absolute: col?.absolute ?? false },
    row: { index: cell.row, absolute: row?.absolute ?? false },
  });
  const one = from.row === cell.row && from.col === cell.col;
  const written = one ? first : `${first}:${second}`;
  const next = body.slice(0, old.start) + written + body.slice(old.start + old.text.length);
  const last = old.start + written.length;
  if (!readsAs(next, old.start, last, shownSheet(sheetName, homeName), false)) return null;
  return { text: `=${next}`, start: old.start + 1, end: last + 1 };
}

/**
 * The draft `base` with the reference of a pick from the first cell of `range` to `to`. With
 * `base.from`, the reference there keeps that first cell, and only `to` counts (`extendFormula`).
 */
export function pointDraft(
  base: {
    readonly text: string;
    readonly start: number;
    readonly end: number;
    readonly from?: GridPoint;
    readonly anySheet?: boolean;
  },
  range: GridRange,
  sheetName: string,
  to?: GridPoint,
  homeName = sheetName
): { text: string; start: number; end: number } | null {
  const { text, start, end } = base;
  if (!base.from)
    return pointFormula(text, start, end, range, sheetName, to, homeName, base.anySheet);
  const cell = isCell(range) ? range.start : to;
  return cell ? extendFormula(text, start, end, cell, sheetName, homeName) : null;
}

/** The kinds of an operand other than a reference: a constant, a name, or a table reference. */
const OTHER_OPERANDS: ReadonlySet<FormulaToken['kind']> = new Set<FormulaToken['kind']>([
  'name',
  'number',
  'string',
  'boolean',
  'error',
  'structured',
]);

/**
 * The operand that holds a selection that a reference could replace or damage, from `start` to `end`, or null.
 * When the selection is exactly one name (ECMA-376 Part 1, 18.17.2.5) or one number (18.17.2.1),
 * `base` is the draft without it, with the caret in its place: `pointFormula` then writes there, or
 * refuses, such as in an array constant. `base` is null for any other selection inside an operand:
 * a part of a name would leave the rest beside the reference. Spaces at the ends of the selection do
 * not count and stay in the draft: a double-click can select the space after a word.
 */
export function selectedOperand(
  text: string,
  start: number,
  end: number
): {
  readonly base: { readonly text: string; readonly start: number; readonly end: number } | null;
} | null {
  if (start === end || !editable(text, start, end)) return null;
  const chosen = text.slice(start, end);
  const from = start + (chosen.trim() ? chosen.length - chosen.trimStart().length : 0);
  const to = from + (chosen.trim() || chosen).length;
  const token = readDraft(text.slice(1))?.tokens.find(
    (t) => t.start < from && to <= t.start + 1 + t.text.length
  );
  if (!token) return null;
  const whole = token.start + 1 === from && token.text.length === to - from;
  if (token.kind === 'reference') {
    // An A1 address or either end of a range can change as a unit (ECMA-376 Part 1,
    // 18.17.2.3.1). A press over a fragment such as B1:B in B1:B3 must not commit the edit.
    if (whole && from === start && to === end) return null;
    return selectedEnd([token], start - 1, end - 1) ? null : { base: null };
  }
  if (!OTHER_OPERANDS.has(token.kind)) return null;
  if (!whole || (token.kind !== 'name' && token.kind !== 'number')) return { base: null };
  return { base: { text: text.slice(0, from) + text.slice(to), start: from, end: from } };
}

/** Whether the syntax of a formula with these tokens is complete. */
const isComplete = (tokens: readonly FormulaToken[]): boolean =>
  !checkFormulaGrammar(tokens) && !checkRangeEnds(tokens, NO_NAMES);

/** Whether `text` is a formula that ends as it is, so that a commit can take it. */
export function completeFormula(text: string): boolean {
  const read = text.startsWith('=') ? tokenizeFormula(text.slice(1)) : undefined;
  return !!read?.ok && isComplete(read.tokens);
}

/**
 * Whether the draft has a reference, or one end of a cell range, that a pick can replace: exactly the
 * selected text, or the reference that the caret touches. The end of a complete formula is no such
 * place, as for `pointFormula`. The reference can be to any sheet or workbook.
 */
export function coversReference({
  text,
  start,
  end,
}: {
  readonly text: string;
  readonly start: number;
  readonly end: number;
}): boolean {
  const draft = editable(text, start, end) ? readDraft(text.slice(1)) : null;
  if (!draft) return false;
  const [from, to] = [start - 1, end - 1];
  const old = referenceAt(draft.tokens, from, to);
  return old ? !endsFormula(draft, old, from, to) : !!selectedEnd(draft.tokens, from, to);
}

/**
 * Whether the draft `text` waits for a reference at the caret `at`: the syntax needs an operand there
 * and the draft has none, so `pointFormula` only adds text. After a `:` (ECMA-376 Part 1, 18.17.2.2)
 * with one cell of the sheet `sheetName` before it, `from` is that cell: the range starts there.
 */
export function waitsForReference(
  text: string,
  at: number,
  sheetName: string,
  homeName = sheetName
): { readonly from?: GridRange['start'] } | null {
  if (!editable(text, at, at)) return null;
  const tokens = readDraft(text.slice(1))?.tokens;
  const gap = tokens && gapAt(tokens, at - 1);
  if (!gap) return null;
  if (gap === 'operand') return {};
  let colon = tokens.findIndex((t) => t.start + t.text.length > at - 1);
  colon = before(tokens, colon < 0 ? tokens.length : colon);
  const left = tokens[before(tokens, colon)];
  if (left?.kind !== 'reference' || left.shape !== 'cell') return {};
  return onSheet(left, shownSheet(sheetName, homeName)) ? { from: rangeOf(left).start } : {};
}

/**
 * Whether the token `k` ends a whole argument: an expression (ECMA-376 Part 1, 18.17.2.4) from the
 * comma or the parenthesis before it. A name at its end is whole only when it is `known`, because
 * the user can still type the rest of it. A space there can be the intersection operator (Part 1,
 * 18.17.2.2), so it ends no argument.
 */
function endsArgument(
  tokens: readonly FormulaToken[],
  k: number,
  known: (name: string) => boolean
): boolean {
  const last = tokens[k];
  if (!last || last.kind === 'space') return false;
  if (last.kind === 'name') {
    const { sheet, text } = last;
    if (sheet?.book !== undefined || !known(text.slice(sheet?.raw.length ?? 0))) return false;
  }
  let from = k;
  for (let depth = 0; from >= 0; from -= 1) {
    const { kind } = tokens[from]!;
    if (kind === 'close' || kind === 'arrayClose') depth += 1;
    else if (depth === 0 && (kind === 'separator' || kind === 'open' || kind === 'arrayOpen'))
      break;
    else if (kind === 'open' || kind === 'arrayOpen') depth -= 1;
  }
  const argument = tokens.slice(from + 1, k + 1);
  return argument.length > 0 && !checkFormulaGrammar(argument);
}

/**
 * The draft `text` with an empty argument after the one that ends at the caret, and the caret in
 * it: `=SUM(B2` gives `=SUM(B2,`. The caret can also touch the last reference of the argument, or
 * the selection can be that reference. All other text stays. A press then adds one reference there
 * (`pointFormula`). `known` says whether the workbook has a name.
 *
 * Null when the caret is at no end of a whole argument (`endsArgument`), such as inside a number or
 * a string or after an operator, when more of the argument follows, such as `*2`, and when the call
 * takes no longer list of arguments there (`listArgumentAt`). The separator is always the `comma` of
 * the syntax (ECMA-376 Part 1, 18.17.2.4), in every number locale.
 */
export function nextArgument(
  text: string,
  start: number,
  end: number,
  known: (name: string) => boolean = () => false
): { text: string; start: number; end: number } | null {
  if (!editable(text, start, end)) return null;
  const tokens = readDraft(text.slice(1))?.tokens ?? [];
  const old = referenceAt(tokens, start - 1, end - 1);
  const k = old
    ? tokens.indexOf(old)
    : tokens.findIndex((t) => t.start + t.text.length === start - 1);
  const last = tokens[k];
  if (!last || (!old && (start !== end || !endsArgument(tokens, k, known)))) return null;
  const rest = tokens.slice(k + 1).filter((t) => t.kind !== 'space');
  if (rest[0] && rest[0].kind !== 'separator' && rest[0].kind !== 'close') return null;
  const at = last.start + last.text.length + 1;
  let count = listArgumentAt(text, at);
  if (count === null) return null;
  // The arguments after this one count too, up to the end of the call.
  let depth = 0;
  for (const { kind } of rest) {
    if (kind === 'open' || kind === 'arrayOpen') depth += 1;
    else if (kind === 'close' || kind === 'arrayClose') depth -= 1;
    else if (kind === 'separator' && depth === 0) count += 1;
    if (depth < 0) break;
  }
  if (count + 1 >= MAX_ARGUMENTS) return null;
  return { text: `${text.slice(0, at)},${text.slice(at)}`, start: at + 1, end: at + 1 };
}

/**
 * The tokens of a complete formula `text` that has a closing parenthesis, or null. Null also for
 * text that a commit refuses for its syntax (`checkFormulaGrammar`): no such text can be stored.
 */
export function closedFormula(text: string): readonly FormulaToken[] | null {
  const read = text.startsWith('=') ? tokenizeFormula(text.slice(1)) : undefined;
  if (!read?.ok || !read.tokens.some((t) => t.kind === 'close')) return null;
  return checkFormulaGrammar(read.tokens) ? null : read.tokens;
}

/**
 * The draft `text` with an empty argument at the end of its one call, and the caret in it:
 * `=SUM(B2)` gives `=SUM(B2,)`. The caret must be right after the last `)`, and that `)` must close
 * the call that starts the formula (`function-call`, ECMA-376 Part 1, 18.17.2.4). All other text
 * stays. After a press writes there, the caret goes after the `)` again (`after`).
 *
 * Null for a formula with more text around the call, such as `*2`, and where `nextArgument` takes no
 * argument before the `)`.
 */
export function nextArgumentOfClosed(
  text: string,
  start: number,
  end: number,
  known: (name: string) => boolean = () => false
): { text: string; start: number; end: number; after: number } | null {
  if (start !== end || end !== text.length) return null;
  const tokens = closedFormula(text)?.filter((t) => t.kind !== 'space');
  if (tokens?.[0]?.kind !== 'function') return null;
  // The first parenthesis that closes the call is the last character of the text.
  let depth = 0;
  const close = tokens.find(({ kind }) => {
    if (kind === 'open') depth += 1;
    else if (kind === 'close') depth -= 1;
    return kind === 'close' && depth === 0;
  });
  const at = text.length - 1;
  if (close?.start !== at - 1) return null;
  const next = nextArgument(text, at, at, known);
  return next && { ...next, after: 1 };
}

/**
 * Whether the caret of `draft` is in an empty argument of a complete formula, such as the last one
 * of `=SUM(B2,)`. An argument is an expression (ECMA-376 Part 1, 18.17.2.4), so that place still
 * waits for one. A call with no arguments, such as `PI()`, is complete: `()` counts only for a
 * function whose first argument is known and required.
 */
export function blankArgumentAt(draft: {
  readonly text: string;
  readonly start: number;
  readonly end: number;
}): boolean {
  const { text, start: at, end } = draft;
  if (at !== end || !editable(text, at, at)) return false;
  const read = tokenizeFormula(text.slice(1));
  if (!read.ok || checkFormulaGrammar(read.tokens)) return false;
  const tokens = read.tokens.filter((t) => t.kind !== 'space');
  // The first token that ends after the caret. A token around the caret is no empty place.
  const next = tokens.findIndex((t) => t.start + t.text.length >= at);
  const [left, right] = [tokens[next - 1]?.kind, tokens[next]?.kind];
  if (left === 'separator') return right === 'separator' || right === 'close';
  if (left !== 'open') return false;
  if (right !== 'close') return right === 'separator';
  const first = formulaHint(text, at)?.args[0];
  return first !== undefined && !first.startsWith('[');
}

/**
 * The next `$` markers of a reference end: relative, absolute, absolute row, absolute column, and
 * relative again (`A1`, `$A$1`, `A$1`, `$A1`; ECMA-376 Part 1, 18.17.2.3.1). Whole columns and
 * whole rows have one marker, which turns on and off.
 */
function nextMarkers({ col, row }: RefEnd): { readonly col: boolean; readonly row: boolean } {
  if (!col || !row) return { col: !col?.absolute, row: !row?.absolute };
  return { col: !col.absolute, row: row.absolute === col.absolute };
}

/**
 * The draft `text` with the next `$` markers on the selected reference, or on the one that the
 * caret touches, also at the end of a complete formula. Both ends of a range take the markers that
 * follow those of its first end. The offsets of the result span the whole reference. The sheet
 * prefix and all other text stay as they are.
 *
 * Null when there is no such reference, when it names another workbook or a range of sheets, or
 * when the tokenizer cannot read the draft.
 */
export function toggleFormulaReference(
  text: string,
  start: number,
  end: number
): { text: string; start: number; end: number } | null {
  if (!editable(text, start, end)) return null;
  const body = text.slice(1);
  const token = referenceAt(readDraft(body)?.tokens ?? [], start - 1, end - 1);
  if (!token) return null;
  const { sheet, from, to } = token;
  if (sheet && (sheet.book !== undefined || sheet.sheets.length !== 1)) return null;
  const next = nextMarkers(from);
  const side = ({ col, row }: RefEnd): string =>
    endText({
      ...(col ? { col: { index: col.index, absolute: next.col } } : {}),
      ...(row ? { row: { index: row.index, absolute: next.row } } : {}),
    });
  const written = `${sheet?.raw ?? ''}${side(from)}${to ? `:${side(to)}` : ''}`;
  const result = body.slice(0, token.start) + written + body.slice(token.start + token.text.length);
  if (result.length > MAX_FORMULA_LENGTH) return null;
  return { text: `=${result}`, start: token.start + 1, end: token.start + 1 + written.length };
}
