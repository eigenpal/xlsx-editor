// The references of a table sort (change `workbook-table-editing`, task 2.2). A sort moves whole
// records inside the data rows of a table (the block). A reference that names a position keeps
// its position, so it reads another record after the sort. The sort accepts such a reference
// only when the set of cells that it names stays the same:
// - a reference that does not meet the block, or that covers every row of the block in the
//   columns that it names (a whole column, or the whole data range), stays as written;
// - a reference that names some of the records, and not all, refuses the sort.
// A formula inside a record moves with the record. Its references to its own row move with it
// (`C2: =B2*2` becomes `C4: =B4*2`); a relative reference to another row, or to another sheet,
// would then name another cell, so it refuses the sort. A structured reference names the table,
// not a position, and stays as written.
//
// The bounded tokenizer reads each text (`formula/tokenizer.ts`). Text that it cannot read, a
// sheet range (`S1:S3!A1`) that spans the sorted sheet, and a reference with no sheet in text
// that has no host sheet (a defined name) refuse the sort. A reference to another workbook keeps
// its text.

import { columnLetters, MAX_COLS, MAX_ROWS } from '../cell-ref.ts';
import {
  MAX_FORMULA_LENGTH,
  tokenizeFormula,
  type RefEnd,
  type ReferenceToken,
  type FormulaToken,
} from '../formula/tokenizer.ts';
import { checkFormulaGrammar } from '../formula/grammar.ts';
import { sheetNameKey } from '../workbook/workbook-index.ts';

/** The records that a sort moves: rows and columns, 0-based, on the sheet `sheet` (folded). */
export interface SortBlock {
  readonly sheet: string;
  /** The folded name of the table that owns the records. A worksheet filter has no name. */
  readonly table: string | undefined;
  readonly top: number;
  readonly bottom: number;
  readonly left: number;
  readonly right: number;
  /** The tab order of the sheets, folded, for a sheet range. */
  readonly order: ReadonlyMap<string, number>;
}

/** The sheet that a reference names, folded; `null` for another workbook; `undefined` unsure. */
function sheetOf(
  token: { readonly sheet?: ReferenceToken['sheet'] },
  host: string | undefined,
  block: SortBlock
): string | null | undefined {
  const p = token.sheet;
  if (!p) return host;
  if (p.book !== undefined) return p.book === '0' ? undefined : null;
  if (p.sheets.length === 1) return sheetNameKey(p.sheets[0]!);
  const a = block.order.get(sheetNameKey(p.sheets[0]!));
  const b = block.order.get(sheetNameKey(p.sheets[1]!));
  const t = block.order.get(block.sheet);
  if (a === undefined || b === undefined || t === undefined) return undefined;
  return t >= Math.min(a, b) && t <= Math.max(a, b) ? undefined : null;
}

/**
 * The rows and the columns that a reference names, 0-based and inclusive. An end with no row
 * (whole columns) names every row, and an end with no column (whole rows) every column.
 */
function spans(token: ReferenceToken): readonly [number, number, number, number] {
  let top = MAX_ROWS - 1;
  let bottom = 0;
  let left = MAX_COLS - 1;
  let right = 0;
  for (const e of token.to ? [token.from, token.to] : [token.from]) {
    top = Math.min(top, e.row ? e.row.index : 0);
    bottom = Math.max(bottom, e.row ? e.row.index : MAX_ROWS - 1);
    left = Math.min(left, e.col ? e.col.index : 0);
    right = Math.max(right, e.col ? e.col.index : MAX_COLS - 1);
  }
  return [top, bottom, left, right];
}

/** Whether a reference on the sorted sheet names some of the records, and not all. */
function namesSome(token: ReferenceToken, block: SortBlock): boolean {
  const [top, bottom, left, right] = spans(token);
  const meets =
    top <= block.bottom && bottom >= block.top && left <= block.right && right >= block.left;
  return meets && !(top <= block.top && bottom >= block.bottom);
}

const relativeRow = (end: RefEnd | undefined): boolean => end?.row?.absolute === false;

// A computed address can point to just one record without a reference
// token for that record. See ECMA-376 Part 1, 18.17.7.167 and 18.17.7.245.
// INDEX (18.17.7.166) can select a particular record even when
// the argument names the complete range or a structured column.
const computedAddress = (t: FormulaToken) =>
  (t.kind === 'function' || t.kind === 'name') &&
  /(?:^|\.)(?:INDIRECT|OFFSET|INDEX)$/i.test(t.text);
const dynamicReason = 'the formula computes a reference to an unverified position';

// A regular scalar argument can pick one cell by implicit intersection
// (ECMA-376 Part 1, 18.17.2). A range that covers every record is safe
// as one direct argument to a reduction such as SUM (18.17.7.306).
// A subexpression inside that argument needs its own proof.
function reductions(tokens: readonly FormulaToken[]) {
  const result = new Set<FormulaToken>();
  const terms = tokens.filter((t) => t.kind !== 'space');
  const owners: (string | undefined)[] = [];
  for (let i = 0; i < terms.length; i++) {
    const t = terms[i]!,
      previous = terms[i - 1],
      next = terms[i + 1];
    if (t.kind === 'open' || t.kind === 'arrayOpen') {
      owners.push(previous?.kind === 'function' ? previous.text.toUpperCase() : undefined);
    } else if (t.kind === 'close' || t.kind === 'arrayClose') owners.pop();
    else if (
      (previous?.kind === 'open' || previous?.kind === 'separator') &&
      (next?.kind === 'close' || next?.kind === 'separator')
    ) {
      const owner = owners.at(-1);
      if (
        owner &&
        (/^(?:SUM|MIN|MAX|COUNT|COUNTA|AVERAGE)$/.test(owner) ||
          (owner === 'SUBTOTAL' && previous.kind === 'separator'))
      )
        result.add(t);
    }
  }
  return result;
}
function wholeBlock(t: ReferenceToken, block: SortBlock) {
  const [top, bottom, left, right] = spans(t);
  return top <= block.top && bottom >= block.bottom && left <= block.right && right >= block.left;
}
const currentRow = (t: FormulaToken) => /\[\s*#This\s+Row\s*\]|\[\s*@/i.test(t.text);
// A row selector for another table can change when a record moves (18.17.2).
function ownRow(t: FormulaToken, block: SortBlock) {
  if (block.table === undefined) return false;
  const name = t.text.slice(0, t.text.indexOf('['));
  return !name || sheetNameKey(name) === block.table;
}

/**
 * Why the references of `text` refuse the sort, or undefined. `host` is the sheet of the text,
 * folded, or undefined for workbook text. `perPosition`: the text is evaluated at each cell of
 * a range that covers the block (a rule of the sorted sheet), so a relative row is not a fixed
 * position. `shared`: the text is the master of a shared formula, whose relative rows shift for
 * each cell of the group.
 */
export function textRejection(
  text: string,
  host: string | undefined,
  block: SortBlock,
  options: {
    readonly perPosition?: boolean;
    readonly shared?: boolean;
    readonly horizontal?: boolean;
  } = {}
): string | undefined {
  const read = tokenizeFormula(text);
  if (!read.ok) return `the formula ${clip(text)} does not read (${read.problem})`;
  const grammar = checkFormulaGrammar(read.tokens);
  if (grammar) return `the formula ${clip(text)} does not read (${grammar.problem})`;
  const reduced = reductions(read.tokens);
  for (const token of read.tokens) {
    // A name can stand for a range (18.17.2.5). Refuse implicit
    // intersection even when the name itself covers every record.
    if (computedAddress(token) || (token.kind === 'name' && !reduced.has(token)))
      return dynamicReason;
    if (
      token.kind === 'structured' &&
      (currentRow(token) ? !options.perPosition || !ownRow(token, block) : !reduced.has(token))
    )
      return dynamicReason;
    if (token.kind !== 'reference') continue;
    const sheet = sheetOf(token, host, block);
    if (sheet === null || (sheet !== undefined && sheet !== block.sheet)) continue;
    if (sheet === undefined) return `the reference ${clip(token.text)} can name the sorted sheet`;
    const relative = relativeRow(token.from) || relativeRow(token.to);
    if (host === undefined && relative) return relativeName(token);
    if (
      options.shared &&
      (relative || token.from.col?.absolute === false || token.to?.col?.absolute === false)
    )
      return `the shared formula ${clip(text)} names the sorted sheet by a relative reference`;
    // A reference with a fixed row can enter the table when a
    // rule spans several columns (CT_ConditionalFormatting, 18.3.1.18).
    if (
      options.horizontal &&
      !relative &&
      (token.from.col?.absolute === false || token.to?.col?.absolute === false)
    ) {
      const [top, bottom] = spans(token);
      if (
        top <= block.bottom &&
        bottom >= block.top &&
        !(top <= block.top && bottom >= block.bottom && reduced.has(token))
      )
        return dynamicReason;
    }
    if (options.perPosition && relative) {
      // Only a base-row relative reference follows this record at every position.
      const ends = token.to ? [token.from, token.to] : [token.from];
      if (ends.every((e) => e.row && !e.row.absolute && e.row.index === block.top)) continue;
      return `the formula ${clip(text)} can name another record`;
    }
    if (
      wholeBlock(token, block) &&
      !reduced.has(token) &&
      !(host === undefined && read.tokens.length === 1)
    )
      return dynamicReason;
    if (namesSome(token, block))
      return `the reference ${clip(token.text)} names some of the records`;
  }
  return undefined;
}

/** The most defined names that one reference goes through. */
const MAX_NAME_DEPTH = 8;

/**
 * Why content that reads or writes cells by their position can read the records of `block`
 * through `text`, or undefined. Such content is not a formula of a cell: a reference that covers
 * every record still gives the first of them as the first value, so any reference that meets the
 * records counts. `textsOf` gives the texts of a name (`x:definedName`, `CT_DefinedName`,
 * 18.2.5), or undefined for a name that the workbook does not hold.
 */
export function readsRecords(
  text: string,
  host: string | undefined,
  block: SortBlock,
  textsOf: (name: string) => readonly string[] | undefined,
  depth = 0
): string | undefined {
  const read = tokenizeFormula(text);
  if (!read.ok) return `the reference ${clip(text)} does not read (${read.problem})`;
  for (const token of read.tokens) {
    if (computedAddress(token)) return dynamicReason;
    if (token.kind === 'structured' && (currentRow(token) || ownRow(token, block)))
      return `the reference ${clip(token.text)} can name the records`;
    if (token.kind === 'name') {
      // A name of another workbook reads no record of this one.
      if (token.sheet && sheetOf(token, host, block) === null && token.sheet.book !== undefined)
        continue;
      const texts = textsOf(token.text.slice(token.sheet?.raw.length ?? 0));
      if (!texts || depth >= MAX_NAME_DEPTH) return `the name ${clip(token.text)} does not read`;
      for (const t of texts) {
        const why = readsRecords(t, undefined, block, textsOf, depth + 1);
        if (why) return why;
      }
      continue;
    }
    if (token.kind !== 'reference') continue;
    const sheet = sheetOf(token, host, block);
    if (sheet === null || (sheet !== undefined && sheet !== block.sheet)) continue;
    if (sheet === undefined) return `the reference ${clip(token.text)} can name the sorted sheet`;
    if (host === undefined && (relativeRow(token.from) || relativeRow(token.to)))
      return relativeName(token);
    const [top, bottom, left, right] = spans(token);
    if (top <= block.bottom && bottom >= block.top && left <= block.right && right >= block.left)
      return `the reference ${clip(token.text)} reads the records by position`;
  }
  return undefined;
}

// A name has no cell of its own, so a relative row in it counts from the cell that uses the name
// (CT_DefinedName, 18.2.5). It then names other rows for each such cell.
const relativeName = (token: ReferenceToken) =>
  `the relative reference ${clip(token.text)} of a name can name some of the records`;

function endText(end: RefEnd): string {
  let out = '';
  if (end.col) out += `${end.col.absolute ? '$' : ''}${columnLetters(end.col.index + 1)}`;
  if (end.row) out += `${end.row.absolute ? '$' : ''}${end.row.index + 1}`;
  return out;
}

const atRow = (end: RefEnd, row: number): RefEnd =>
  end.row ? { ...end, row: { index: row, absolute: end.row.absolute } } : end;

/**
 * The text of a formula of the record that moves from row `from` to row `to` of the sorted
 * sheet (`host`), or why it cannot move. A text without a reference to its own row comes back
 * as it was.
 */
export function movedFormula(
  text: string,
  host: string,
  from: number,
  to: number,
  block: SortBlock
): { readonly text: string } | { readonly reason: string } {
  const read = tokenizeFormula(text);
  if (!read.ok) return { reason: `the formula ${clip(text)} does not read (${read.problem})` };
  const grammar = checkFormulaGrammar(read.tokens);
  if (grammar) return { reason: `the formula ${clip(text)} does not read (${grammar.problem})` };
  let out = '';
  let at = 0;
  const reduced = reductions(read.tokens);
  for (const token of read.tokens) {
    if (
      token.kind === 'structured' &&
      (currentRow(token) ? !ownRow(token, block) : !reduced.has(token))
    )
      return { reason: dynamicReason };
    if (computedAddress(token) || (token.kind === 'name' && !reduced.has(token)))
      return { reason: dynamicReason };
    if (token.kind !== 'reference') continue;
    const sheet = sheetOf(token, host, block);
    const relative = relativeRow(token.from) || relativeRow(token.to);
    if (sheet === undefined)
      return { reason: `the reference ${clip(token.text)} can name the sorted sheet` };
    if (
      sheet === block.sheet &&
      wholeBlock(token, block) &&
      !reduced.has(token) &&
      block.top !== block.bottom
    )
      return { reason: dynamicReason };
    if (!relative) {
      if (sheet === block.sheet && namesSome(token, block))
        return { reason: `the reference ${clip(token.text)} names some of the records` };
      continue;
    }
    if (sheet !== block.sheet)
      return { reason: `the relative reference ${clip(token.text)} names another sheet` };
    const ends = token.to ? [token.from, token.to] : [token.from];
    if (ends.some((e) => e.row && (e.row.absolute || e.row.index !== from)))
      return { reason: `the reference ${clip(token.text)} names another row than its record` };
    if (from === to) continue;
    const moved = ends.map((e) => endText(atRow(e, to)));
    out += text.slice(at, token.start) + (token.sheet?.raw ?? '') + moved.join(':');
    at = token.start + token.text.length;
  }
  const movedText = at === 0 ? text : out + text.slice(at);
  return movedText.length <= MAX_FORMULA_LENGTH
    ? { text: movedText }
    : { reason: 'the adjusted formula would be too long' };
}

const clip = (text: string): string => (text.length > 64 ? `${text.slice(0, 61)}...` : text);
