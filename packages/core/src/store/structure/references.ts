// Move the references of formula text for a structural edit (design D4).
//
// The bounded tokenizer reads the text. A reference that points into the edited sheet moves by
// the rules of `axis.ts`: a single cell that the edit deletes becomes `#REF!`, a range that
// loses some of its rows or columns shrinks, and a range that loses all of them becomes `#REF!`.
// Two cells that the range operator joins on one sheet (`Data!A1:Data!A4`) move as one range.
// Absolute (`$`) references move too, because they name a position, not an offset. A string is
// text and never moves, and a name, a structured reference, an error, and a reference to another
// workbook keep their text.
//
// A reference that the move cannot place with certainty refuses the edit instead of guessing:
// text the tokenizer cannot read, a sheet range (`Sheet1:Sheet3!A1`) that spans the edited
// sheet, a reference with no sheet in text that has no host sheet (a defined name), an end of a
// range that `:` builds from other operands (`INDEX(A:A,1):A10`) when the edit deletes it, a move
// that makes the text longer than `MAX_FORMULA_LENGTH`.
//
// A row edit inside the records of the sheet filter (`filter-records.ts`) refuses more texts: one
// with a reference that the delete of the record turns into `#REF!`, one with a range that would lose
// amounts of other records with it (`record-lost.ts`), and one that would leave out the new record
// with no sign (`record-watch.ts`).
//
// Only the moved references change: every other character keeps its text, so a formula that
// the edit does not touch is written back as it was.

import { columnLetters, MAX_COLS, MAX_ROWS } from '../cell-ref.ts';
import {
  MAX_FORMULA_LENGTH,
  tokenizeFormula,
  type FormulaToken,
  type RefEnd,
  type ReferenceToken,
} from '../formula/tokenizer.ts';
import { sheetNameKey } from '../workbook/workbook-index.ts';
import { moveSpan, movePosition, type AxisEdit } from './axis.ts';
import { countMoveWork } from './move-work.ts';
import { meets, type RecordRead, type RecordScope, type RecordText } from './record-cells.ts';
import type { RecordReferenceCode, RecordWatch } from './record-watch.ts';
// Defined as `true` in the package build, so each work probe below is dead code there
// (`move-work.ts`).
declare const __XLSX_SHIPPING__: true | undefined;

/** Where formula text lives, for a structural edit. Sheet names are folded (`sheetNameKey`). */
export interface ReferenceContext {
  readonly edit: AxisEdit;
  /** The edited sheet. */
  readonly sheet: string;
  /** The sheet that holds the text, or undefined for workbook-level text (a defined name). */
  readonly host: string | undefined;
  /** Every sheet by its tab position, for sheet ranges. */
  readonly order: ReadonlyMap<string, number>;
  /** Set when the edit adds or deletes a record of the sheet filter. */
  readonly record?: RecordScope;
  /** The checks of the sheet that holds the text, when the edit adds a record. */
  readonly watch?: RecordWatch;
  /** The cell that holds the text, when a watch reads it. */
  readonly cell?: { readonly row: number; readonly col: number };
}

/** The moved text, or why the text cannot move with certainty. */
export type MovedText =
  | { readonly ok: true; readonly text: string; readonly changed: boolean }
  | {
      readonly ok: false;
      readonly reason: string;
      /** Set when the text would lose or leave out a record of the sheet filter. */
      readonly record?: RecordReferenceCode;
      /** The cell of the deleted record that holds amounts of other records (`record-lost.ts`). */
      readonly cause?: string;
    };

/** Whether a reference points into the edited sheet: yes, no, or not with certainty. */
export function pointsIntoSheet(token: ReferenceToken, ctx: ReferenceContext): boolean | 'unsure' {
  const prefix = token.sheet;
  if (!prefix) return ctx.host === undefined ? 'unsure' : ctx.host === ctx.sheet;
  if (prefix.book !== undefined) return prefix.book === '0' ? 'unsure' : false;
  if (prefix.sheets.length === 1) return sheetNameKey(prefix.sheets[0]!) === ctx.sheet;
  const a = ctx.order.get(sheetNameKey(prefix.sheets[0]!));
  const b = ctx.order.get(sheetNameKey(prefix.sheets[1]!));
  const t = ctx.order.get(ctx.sheet);
  if (a === undefined || b === undefined || t === undefined) return 'unsure';
  return t >= Math.min(a, b) && t <= Math.max(a, b) ? 'unsure' : false;
}

function endText(end: RefEnd): string {
  let out = '';
  if (end.col) out += `${end.col.absolute ? '$' : ''}${columnLetters(end.col.index + 1)}`;
  if (end.row) out += `${end.row.absolute ? '$' : ''}${end.row.index + 1}`;
  return out;
}

function withIndex(end: RefEnd, key: 'row' | 'col', index: number): RefEnd {
  const axis = end[key];
  return axis ? { ...end, [key]: { index, absolute: axis.absolute } } : end;
}

/**
 * The text of a moved reference: the same text when the edit does not move it, or `#REF!` with
 * its sheet prefix when the edit deletes all of it.
 */
export function movedReferenceText(token: ReferenceToken, e: AxisEdit): string {
  const key = e.axis === 'rows' ? 'row' : 'col';
  const prefix = token.sheet?.raw ?? '';
  const gone = `${prefix}#REF!`;
  if (token.shape === 'cell') {
    const p = token.from[key]!.index;
    const q = movePosition(e, p);
    if (q === null) return gone;
    return q === p ? token.text : `${prefix}${endText(withIndex(token.from, key, q))}`;
  }
  // Whole columns do not move with rows, and whole rows do not move with columns.
  if ((token.shape === 'columns' && key === 'row') || (token.shape === 'rows' && key === 'col'))
    return token.text;
  const to = token.to!;
  const a = token.from[key]!.index;
  const b = to[key]!.index;
  const lo = Math.min(a, b);
  const hi = Math.max(a, b);
  const span = moveSpan(e, lo, hi);
  if (span === null) return gone;
  if (span[0] === lo && span[1] === hi) return token.text;
  const from = withIndex(token.from, key, a <= b ? span[0] : span[1]);
  const end = withIndex(to, key, a <= b ? span[1] : span[0]);
  return `${prefix}${endText(from)}:${endText(end)}`;
}

/** The text of a reference with its rows changed to `low` and `high`, in the order of its ends. */
export function referenceWithRows(token: ReferenceToken, low: number, high: number): string {
  const { from, to } = token;
  const prefix = token.sheet?.raw ?? '';
  if (!to) return `${prefix}${endText(withIndex(from, 'row', low))}`;
  const [a, b] = from.row!.index <= to.row!.index ? [low, high] : [high, low];
  return `${prefix}${endText(withIndex(from, 'row', a))}:${endText(withIndex(to, 'row', b))}`;
}

/** The index of the next token after `k` in `dir` that is not a space, or -1. */
function neighbor(tokens: readonly FormulaToken[], k: number, dir: 1 | -1): number {
  for (let j = k + dir; j >= 0 && j < tokens.length; j += dir)
    if (tokens[j]!.kind !== 'space') return j;
  return -1;
}

const isRangeOperator = (t: FormulaToken | undefined) => t?.kind === 'operator' && t.text === ':';

/** The sheet that a reference names, folded, or the host sheet; undefined when not certain. */
function sheetOf(token: ReferenceToken, ctx: ReferenceContext): string | undefined {
  const p = token.sheet;
  if (!p) return ctx.host;
  return p.book === undefined && p.sheets.length === 1 ? sheetNameKey(p.sheets[0]!) : undefined;
}

/**
 * The texts of two cells joined by the range operator (`Data!A1:Data!A4`) on one sheet, moved
 * as one span: an edit that deletes one end shrinks the range, and one that deletes all of it
 * makes it `#REF!` (`from` holds that text, and `to` is empty).
 */
function movedPair(a: ReferenceToken, b: ReferenceToken, e: AxisEdit): [string, string] {
  const key = e.axis === 'rows' ? 'row' : 'col';
  const p = a.from[key]!.index;
  const q = b.from[key]!.index;
  const span = moveSpan(e, Math.min(p, q), Math.max(p, q));
  if (span === null) return [`${a.sheet?.raw ?? ''}#REF!`, ''];
  const ends = p <= q ? span : ([span[1], span[0]] as const);
  const text = (t: ReferenceToken, i: number) =>
    i === t.from[key]!.index
      ? t.text
      : `${t.sheet?.raw ?? ''}${endText(withIndex(t.from, key, i))}`;
  return [text(a, ends[0]), text(b, ends[1])];
}

/** The operators (18.17.2.2) of a difference, a quotient, or a comparison: `C3-C2`, `B4=B3`. */
const COMPARES = new Set(['-', '/', '=', '<>', '<', '<=', '>', '>=']);
/** The operators that scale a value: `C3*$H$2`. */
const SCALES = new Set(['*', '/']);

/**
 * The cells from `a` to `b` as rows and columns, for the text from token `k` to token `m`. A
 * missing axis covers all of the sheet. A range has two ends in the text (18.17.2.3.1).
 */
export function readOf(
  tokens: readonly FormulaToken[],
  [k, m]: readonly [number, number],
  [a, b]: readonly [RefEnd, RefEnd | undefined],
  open?: 'start' | 'end'
): RecordRead {
  const beside = [neighbor(tokens, k, -1), neighbor(tokens, m, 1)].flatMap((j) =>
    tokens[j]?.kind === 'operator' ? [tokens[j].text] : []
  );
  return {
    ...boxOf(a, b ?? a, b !== undefined, open),
    compared: beside.some((text) => COMPARES.has(text)),
    scaled: beside.some((text) => SCALES.has(text)),
  };
}

function boxOf(a: RefEnd, b: RefEnd, range: boolean, open?: 'start' | 'end'): RecordRead {
  const p = a.row?.index ?? 0;
  const q = b.row?.index ?? MAX_ROWS - 1;
  const c = a.col?.index ?? 0;
  const d = b.col?.index ?? MAX_COLS - 1;
  const mixed = a.row && b.row && a.row.absolute !== b.row.absolute;
  // The row with no `$`, and on which side of the other row it is.
  const moving = mixed ? ((a.row.absolute ? q >= p : p >= q) ? 'bottom' : 'top') : undefined;
  return {
    top: Math.min(p, q),
    bottom: Math.max(p, q),
    left: Math.min(c, d),
    right: Math.max(c, d),
    relative: a.row?.absolute === false && b.row?.absolute === false,
    fixed: a.row?.absolute === true && b.row?.absolute === true,
    list: range && (c === d || a.row?.absolute !== b.row?.absolute),
    ...(moving && { moving }),
    ...(open && { open }),
  };
}

/** One read for each reference of a formula text that points into the edited sheet. */
export function readsOf(text: string, ctx: ReferenceContext): readonly RecordRead[] {
  const read = tokenizeFormula(text);
  if (!read.ok) return [];
  return read.tokens.flatMap((token, k) =>
    token.kind === 'reference' && pointsIntoSheet(token, ctx) === true
      ? [readOf(read.tokens, [k, k], [token.from, token.to])]
      : []
  );
}

/** The single cells of its own sheet that a formula reads, when that is not the edited sheet. */
function localCells(
  tokens: readonly FormulaToken[],
  ctx: ReferenceContext
): readonly { row: number; col: number }[] {
  if (ctx.host === undefined || ctx.host === ctx.sheet) return [];
  return tokens.flatMap((token) =>
    token.kind === 'reference' && token.shape === 'cell' && sheetOf(token, ctx) === ctx.host
      ? [{ row: token.from.row!.index, col: token.from.col!.index }]
      : []
  );
}

/** What the checks of a new record read of a formula besides its references. */
const textOfFormula = (tokens: readonly FormulaToken[], ctx: ReferenceContext): RecordText => ({
  local: () => localCells(tokens, ctx),
  divides: () => tokens.some((t) => t.kind === 'operator' && t.text === '/'),
  subtracts: () => tokens.some((t) => t.kind === 'operator' && t.text === '-'),
  links: () =>
    tokens.some(
      (t) =>
        t.kind === 'name' ||
        t.kind === 'structured' ||
        (t.kind === 'reference' && pointsIntoSheet(t, ctx) === false)
    ),
});

/**
 * The cells of other sheets that the formula text of a record reads, each with its distance to the
 * row of the record. A column that takes one value for each record from another sheet repeats the
 * same one: `Report!C4` in row 4 and `Report!C5` in row 5.
 */
export function linksOf(text: string, row: number, ctx: ReferenceContext): readonly string[] {
  const read = tokenizeFormula(text);
  if (!read.ok) return [];
  return read.tokens.flatMap((token) => {
    if (token.kind !== 'reference' || token.shape !== 'cell' || !token.sheet) return [];
    if (pointsIntoSheet(token, ctx) !== false) return [];
    const { book, sheets } = token.sheet;
    const sheet = JSON.stringify([book ?? '', ...sheets.map(sheetNameKey)]);
    return [`${sheet}:${token.from.col!.index}:${token.from.row!.index - row}`];
  });
}

/**
 * Whether the delete of one filter record removes every cell of a reference to its columns, or to
 * a cell beside them that takes an amount of the record.
 */
function losesRecord({ edit, record }: ReferenceContext, r: RecordRead): boolean {
  return (
    record !== undefined &&
    edit.kind === 'delete' &&
    ((r.left <= record.right && r.right >= record.left) || meets(record.amounts ?? [], r)) &&
    r.top >= edit.at &&
    r.bottom < edit.at + edit.count
  );
}

const lostRecord = (what: string): MovedText => ({
  ok: false,
  reason: `${what} names only the deleted filter record`,
  record: 'filter-record-used',
});

/**
 * The functions that count the cells of a range or find a place in it (ECMA-376 Part 1, 18.17.7).
 * They take no amount, so they lose none.
 */
const PLACES = new Set([
  'COLUMN',
  'COLUMNS',
  'COUNT',
  'COUNTA',
  'COUNTBLANK',
  'MATCH',
  'ROW',
  'ROWS',
]);

/** The refusal of a range that would lose amounts of other records with the deleted one. */
function lostAmounts({ record }: ReferenceContext, r: RecordRead): MovedText | undefined {
  const cause = record?.lostBy?.(r);
  return cause === undefined
    ? undefined
    : {
        ok: false,
        reason: `a range takes ${cause}, which holds amounts of other records and goes with the row`,
        record: 'filter-record-used',
        cause,
      };
}

/**
 * Move the references of tokens. The text is the text the tokens were read from. The work
 * counters of the metadata movement checks (`move-work.ts`) count each reference of the text,
 * and each range that `:` joins from two cells, once: moved when its text changes, else
 * untouched. A text without a reference counts nothing. A refused text counts the references
 * that it read before the refusal; the store then counts the refused op (`refusedWrites`).
 */
export function moveTokens(
  text: string,
  tokens: readonly FormulaToken[],
  ctx: ReferenceContext
): MovedText {
  let out = '';
  let last = 0;
  let changed = false;
  // The references into the edited sheet, for the checks of a new filter record.
  const reads: RecordRead[] | undefined = ctx.watch && [];
  const watched = ctx.record !== undefined || reads !== undefined;
  const unsure = (t: FormulaToken): MovedText => ({
    ok: false,
    reason: `the reference ${t.text} cannot be moved with certainty`,
  });
  const put = (start: number, end: number, moved: string) => {
    out += text.slice(last, start) + moved;
    last = end;
    changed = true;
  };
  // For each open parenthesis: whether it is of a function of `PLACES`.
  const places: boolean[] = [];
  const isPlace = () => places.length > 0 && places.every(Boolean);
  for (let k = 0; k < tokens.length; k += 1) {
    const token = tokens[k]!;
    if (token.kind === 'open') {
      const by = tokens[k - 1];
      places.push(by?.kind === 'function' && PLACES.has(by.text.toUpperCase()));
    } else if (token.kind === 'close') places.pop();
    if (token.kind !== 'reference') continue;
    const into = pointsIntoSheet(token, ctx);
    if (into === 'unsure') return unsure(token);
    const op = neighbor(tokens, k, 1);
    const m = op < 0 ? -1 : neighbor(tokens, op, 1);
    const other = m < 0 ? undefined : tokens[m];
    // Two cells joined by `:` on one sheet are one range.
    if (isRangeOperator(tokens[op]) && token.shape === 'cell' && other?.kind === 'reference') {
      const into2 = pointsIntoSheet(other, ctx);
      if (into2 === 'unsure') return unsure(other);
      const same = sheetOf(token, ctx) !== undefined && sheetOf(token, ctx) === sheetOf(other, ctx);
      if (other.shape === 'cell' && same) {
        if (into) {
          const read = watched && readOf(tokens, [k, m], [token.from, other.from]);
          if (read && losesRecord(ctx, read)) return lostRecord(`the range at ${token.text}`);
          const lost = read && !isPlace() ? lostAmounts(ctx, read) : undefined;
          if (lost) return lost;
          if (read) reads?.push(read);
          const [x, y] = movedPair(token, other, ctx.edit);
          const end = other.start + other.text.length;
          if (typeof __XLSX_SHIPPING__ === 'undefined')
            countMoveWork(
              y === '' || x !== token.text || y !== other.text
                ? 'movedReferences'
                : 'untouchedReferences'
            );
          if (y === '') put(token.start, end, x);
          else {
            if (x !== token.text) put(token.start, token.start + token.text.length, x);
            if (y !== other.text) put(other.start, end, y);
          }
        } else if (typeof __XLSX_SHIPPING__ === 'undefined') countMoveWork('untouchedReferences');
        k = m;
        continue;
      }
    }
    if (!into) {
      if (typeof __XLSX_SHIPPING__ === 'undefined') countMoveWork('untouchedReferences');
      continue;
    }
    const starts = isRangeOperator(tokens[op]);
    const joined = starts || isRangeOperator(tokens[neighbor(tokens, k, -1)]);
    const open = joined ? (starts ? 'start' : 'end') : undefined;
    const read = watched && readOf(tokens, [k, k], [token.from, token.to], open);
    if (read && losesRecord(ctx, read)) return lostRecord(`the reference ${token.text}`);
    const lost = read && !isPlace() ? lostAmounts(ctx, read) : undefined;
    if (lost) return lost;
    if (read) reads?.push(read);
    const moved = movedReferenceText(token, ctx.edit);
    if (typeof __XLSX_SHIPPING__ === 'undefined')
      countMoveWork(moved === token.text ? 'untouchedReferences' : 'movedReferences');
    if (moved === token.text) continue;
    // One end of a range that the operator builds from other operands (`INDEX(A:A,1):A10`):
    // when the edit deletes it, the range cannot shrink with certainty.
    if (joined && moved.endsWith('#REF!')) return unsure(token);
    put(token.start, token.start + token.text.length, moved);
  }
  const left = reads && ctx.watch?.check(reads, ctx.cell, textOfFormula(tokens, ctx));
  if (left) return { ok: false, reason: left.reason, record: left.code };
  if (!changed) return { ok: true, text, changed };
  const moved = out + text.slice(last);
  // A longer reference (`#REF!`, more digits) can push the text past the length the tokenizer
  // reads: the engine could not read its own output, so the edit is refused.
  if (moved.length > MAX_FORMULA_LENGTH)
    return {
      ok: false,
      reason: `the moved formula would be longer than ${MAX_FORMULA_LENGTH} characters`,
    };
  return { ok: true, text: moved, changed };
}

/** Read formula text and move its references. */
export function moveReferences(text: string, ctx: ReferenceContext): MovedText {
  const read = tokenizeFormula(text);
  if (!read.ok)
    return { ok: false, reason: `the formula text cannot be read (${read.problem} at ${read.at})` };
  return moveTokens(text, read.tokens, ctx);
}
