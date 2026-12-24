// Whether a formula below a worksheet filter repeats amounts of other rows (`filter-row-amounts.ts`).
//
// A user can add up the new rows directly below them, such as `=SUM(C6:C8)` in C9, or link to a
// total on another sheet, such as `=Report!B2`. The row of that formula is no record. If the user
// enters it in the list (`x:autoFilter/@ref`, `CT_AutoFilter`, ECMA-376 Part 1, 18.3.1.2), the
// totals count each payment twice.
//
// Only the text of the formulas (`x:f`, `CT_CellFormula`, 18.3.1.40) decides. No label is read, and
// no formula is evaluated. The cells that count are the cells of the filter columns below the
// header, without the row of the formula itself:
//
// - `subtotal`: the formula only adds, and it reads more than one of these cells, or a range (`:`,
//   18.17.2.2) below the list. It adds with `+`, `SUM` (18.17.7.306) or `SUBTOTAL` (18.17.7.305).
// - `repeat`: the text does not show whether it is a total. It reads more than one of these cells in
//   another way, such as `=SUM(C6:C8)*0.1`. Or it gives one cell below the list as it is, such as
//   `=C6`, the total of one payment. Or a part of it cannot be read (`INDIRECT`, 18.17.7.167).
// - `amount`: each other formula, such as `=C6*0.2` or a link to a typed number.
//
// A reference to a cell with a formula is followed, also on another sheet, because a link to a total
// is a total. The search stops as soon as the answer is certain.
//
// Work: one text for each followed formula, and the cells that exist in a followed range. One change
// reads at most `MAX_FOLLOWED` of them, and a longer search gives `repeat`. Nothing loops over the
// rows that a reference names, or over its columns outside the filter.

import {
  cellKey,
  child,
  sharedFormulaText,
  sheetByName,
  sheetIndex,
  sheetNameKey,
  workbookIndex,
  xmlPartOf,
  type XlsxPackage,
  type XmlPart,
} from '../store/index.ts';
import { MAX_COLS, MAX_ROWS } from '../store/cell-ref.ts';
import { tokenizeFormula, type ReferenceToken } from '../store/formula/tokenizer.ts';
import { rowsBetween } from '../store/workbook/sheet-index.ts';
import type { TableRange } from '../store/workbook/table-types.ts';

/** The most cells that one change reads to follow references. */
export const MAX_FOLLOWED = 4000;
/** The most references from the formula to a cell that it depends on. */
const MAX_DEPTH = 16;

/** The functions that only add, or that round the result. */
const ADDS: ReadonlySet<string> = new Set(['SUM', 'SUBTOTAL', 'ROUND', 'ROUNDUP', 'ROUNDDOWN']);
/** The functions that build a reference which the text does not show. */
export const BUILDS: ReadonlySet<string> = new Set(['INDIRECT', 'OFFSET']);

/** The sheet with the filter. */
export interface TotalSheet {
  readonly pkg: XlsxPackage;
  readonly part: XmlPart;
  readonly name: string;
  readonly range: TableRange;
  /** The cells that the change read already to follow references. */
  followed?: number;
}

/** What a formula takes from the other rows, and each filter column that it reads. */
export interface TotalRead {
  readonly kind: 'amount' | 'repeat' | 'subtotal';
  readonly cols: ReadonlySet<number>;
}

/** The one cell that some formulas read together, by its `cellKey`. A second one makes a total. */
interface Group {
  only?: number;
}

/** The text of a formula, or of a defined name, which has no `host` sheet. */
interface Text {
  readonly text: string;
  /** The key of the sheet that holds the text (`sheetNameKey`). */
  readonly host?: string;
  readonly part?: XmlPart;
  readonly group: Group;
  readonly depth: number;
}

/** Cells whose formulas the search can follow. */
interface Link {
  readonly host: string;
  readonly part: XmlPart;
  readonly group: Group;
  readonly depth: number;
  readonly box: TableRange;
  /** A cell of the rows that count. The formula has taken it already. */
  readonly counted: boolean;
}

/** The rows and columns of a reference, 0-based. A missing axis covers all of the sheet. */
function boxOf({ from, to = from }: ReferenceToken): TableRange {
  const [a, b] = [from.row?.index ?? 0, to.row?.index ?? MAX_ROWS - 1];
  const [c, d] = [from.col?.index ?? 0, to.col?.index ?? MAX_COLS - 1];
  return [Math.min(a, b), Math.min(c, d), Math.max(a, b), Math.max(c, d)];
}

/**
 * What the formula `text` in the row `row`, below the list, takes from the other rows. `named`
 * holds the text of each defined name in it (`CT_DefinedName`, 18.2.5), or undefined for a name
 * with no text.
 */
export function readTotal(
  sheet: TotalSheet,
  text: string,
  named: readonly (string | undefined)[],
  row: number
): TotalRead {
  const { pkg, part, range } = sheet;
  const own = sheetNameKey(sheet.name);
  const [header, left, bottom, right] = range;
  const cols = new Set<number>();
  const top: Group = {};
  const links: Link[] = [];
  const found = {
    /** More than one cell that counts, or a range below the list. */
    many: false,
    /** Each formula only adds. */
    adds: true,
    /** No operator changes the one cell that the formula reads. */
    bare: true,
    /** That cell is below the list. */
    below: false,
    /** A part of the search has no certain answer. */
    unsure: named.includes(undefined),
  };
  const spend = (cells: number) => {
    sheet.followed = (sheet.followed ?? 0) + cells;
    if (sheet.followed > MAX_FOLLOWED) found.unsure = true;
  };

  /** The part that a reference of `from` reads, with its sheet, or undefined when not certain. */
  const placeOf = ({ sheet: prefix }: ReferenceToken, from: Text) => {
    if (prefix && (prefix.book !== undefined || prefix.sheets.length !== 1)) return undefined;
    const host = prefix ? sheetNameKey(prefix.sheets[0]!) : from.host;
    if (host === undefined) return undefined;
    if (host === own) return { host, part };
    if (host === from.host && from.part) return { host, part: from.part };
    const index = workbookIndex(pkg);
    const partName = index && prefix && sheetByName(index, prefix.sheets[0]!)?.partName;
    const target = partName ? xmlPartOf(pkg, partName) : undefined;
    return target && { host, part: target };
  };

  /** Take a reference of `from`: cells that count, or other cells to follow. */
  const take = (token: ReferenceToken, from: Text): void => {
    const place = placeOf(token, from);
    if (!place) {
      found.unsure = true;
      return;
    }
    const { group, depth } = from;
    const box = boxOf(token);
    const [low, high] = [Math.max(box[1], left), Math.min(box[3], right)];
    const [first, last] = [Math.max(box[0], header + 1), box[2]];
    if (place.host !== own || first > last || low > high) {
      links.push({ ...place, group, depth, box, counted: false });
      return;
    }
    spend(high - low);
    if (found.unsure) return;
    for (let col = low; col <= high; col += 1) cols.add(col);
    const rows = last - first + 1 - (row >= first && row <= last ? 1 : 0);
    if (rows === 0) return;
    if (rows > 1 || high > low || (token.to && first > bottom)) {
      found.many = true;
      return;
    }
    // One cell. The range can also hold the row of the formula.
    const at = first === row ? last : first;
    const key = cellKey(at, low);
    if (group.only !== undefined && group.only !== key) found.many = true;
    group.only = key;
    if (group === top) found.below = at > bottom;
    links.push({ ...place, group: {}, depth, box: [at, low, at, low], counted: true });
  };

  const read = (from: Text): void => {
    const result = tokenizeFormula(from.text);
    if (!result.ok) {
      found.unsure = true;
      return;
    }
    let [plus, number] = [false, false];
    for (const token of result.tokens) {
      if (found.unsure) return;
      if (token.kind === 'reference') take(token, from);
      else if (token.kind === 'number') number = true;
      else if (token.kind === 'operator') {
        // A `:` that is not in a reference token builds a range that the text does not show.
        if (token.text === ':') found.unsure = true;
        if (token.text === '+') plus = true;
        else found.adds = false;
        if (from.group === top) found.bare = false;
      } else if (token.kind === 'function') {
        const name = token.text.toUpperCase();
        if (BUILDS.has(name)) found.unsure = true;
        else if (!ADDS.has(name)) found.adds = false;
      } else if (token.kind === 'structured') found.unsure = true;
      // `named` has the names of the first text only.
      else if (token.kind === 'name' && (token.sheet || from.depth > 0 || !from.host))
        found.unsure = true;
    }
    // An added number is an amount of its own.
    if (plus && number) found.adds = false;
  };

  const texts: Text[] = [{ text, host: own, part, group: top, depth: 0 }];
  for (const name of named) texts.push({ text: name ?? '', group: top, depth: 0 });
  /** Add the formulas of the cells of `link` to the texts. */
  const open = ({ host, part: target, group, depth, box, counted: _ }: Link): void => {
    for (const { byCol } of rowsBetween(sheetIndex(target), box[0], box[2]) ?? [])
      for (const entry of byCol) {
        if (entry.col > box[3]) break;
        spend(1);
        if (found.unsure) return;
        if (entry.col < box[1] || !child(entry.el, 'x:f')) continue;
        const next = sharedFormulaText(target, entry);
        if (next === undefined || depth === MAX_DEPTH) found.unsure = true;
        else texts.push({ text: next, host, part: target, group, depth: depth + 1 });
      }
  };
  while (!found.unsure) {
    const next = texts.pop();
    if (next) {
      read(next);
      continue;
    }
    const link = found.many ? undefined : links.pop();
    if (!link) break;
    open(link);
  }
  const { many, adds, bare, below, unsure } = found;
  // A cell that the search did not follow can hold another amount.
  if (many)
    return { kind: adds && !unsure && links.every((l) => l.counted) ? 'subtotal' : 'repeat', cols };
  return { kind: unsure || (below && bare) ? 'repeat' : 'amount', cols };
}
