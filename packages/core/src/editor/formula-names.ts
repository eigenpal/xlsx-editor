// Completion of a worksheet name or a defined name in a formula that a user types, such as
// `=SUM(Payr`, `='Kitchen W` and `=TaxR`. It gives the draft after each choice and changes
// nothing: no DOM, no write, and no evaluation. A choice names a sheet or a defined name only. It
// never has the text of a defined name, a value of a cell, or a name that the file hides.
//
// ECMA-376 Part 1:
// - 18.17.2.3: a sheet prefix is the sheet name and "!". In apostrophes, an apostrophe in the name
//   is doubled. `sheetPrefixText` writes it, as a sheet rename does.
// - 18.17.2.5: the characters of a name, which is not case-sensitive.
// - 18.17.5.1: text of the form `A1` is a cell, so it completes to nothing.
// - 18.2.5 (`CT_DefinedName`): `@hidden`, the marks of functions and procedures, and the reserved
//   names that start with `_xlnm.`. As in the name box (`go-to.ts`), a name that the edited sheet
//   scopes with `@localSheetId` wins over a workbook name.
// - 18.2.19 (`CT_Sheet`): `@state` hides a sheet.
//
// A name that could bind to something else is left out: two sheets or two names of one scope that
// differ in case only, a name that is also a table, and a name that only some readers see
// (`mc:AlternateContent`, Part 3, 7.5).
//
// Work: the bounded tokenizer reads the draft before the caret. The names of the workbook are read
// once for each package revision and edited sheet, not for each key. That read follows the number
// of names, never the size of a range. One list is held, until `clear`.

import {
  attr,
  boolAttr,
  child,
  children,
  decodeXstring,
  intAttr,
  sheetByName,
  sheetNameKey,
  sheetPrefixText,
  textOf,
  tokenizeFormula,
  xmlPartOf,
  type Element,
  type XlsxPackage,
} from '../store/index.ts';
import { PREDEFINED_FUNCTIONS } from '../store/formula/predefined-functions.generated.ts';
import { formulaScope } from '../store/formula/references.ts';
import { isA1Cell, MAX_FORMULA_LENGTH } from '../store/formula/tokenizer.ts';
import { sheetNameProblem } from '../store/structure/sheet-refs.ts';
import { isAlternateContent, wrappedDefinedNames } from '../store/structure/wrapped-formulas.ts';
import { isTableName } from '../store/workbook/table-definition.ts';
import type { EditTarget } from './editing-host.ts';

/** The most choices for one caret. @internal */
export const MAX_NAME_CHOICES = 8;
/** The most sheets, and the most defined names, that a workbook can have to get choices of them. */
const MAX_LISTED = 10_000;
/** The longest defined name to offer: the length that 18.17.2.5 gives as guidance. */
const MAX_NAME = 255;
/** The longest text of a defined name that is read. One reference to one sheet is shorter. */
const MAX_NAME_TEXT = 255;

/** One sheet or defined name that can complete the text at the caret. @internal */
export interface FormulaNameChoice {
  readonly kind: 'sheet' | 'name';
  /** The sheet name or the defined name as the workbook stores it. Untrusted text. */
  readonly name: string;
  /** The whole draft after the choice, with its `=`. */
  readonly text: string;
  /** The caret after the choice: the offset in `text` after the `!` or the defined name. */
  readonly caret: number;
  /** Where the name applies: `sheet` for a defined name that the edited sheet scopes. */
  readonly scope: 'workbook' | 'sheet';
  /** The user typed the whole name already, in any case. */
  readonly exact: boolean;
}

/** The workbook and the sheet of the edited cell. */
export type FormulaNameSource = Pick<EditTarget, 'pkg' | 'index' | 'sheet'>;

interface Listed {
  readonly key: string;
  readonly name: string;
  readonly scope: 'workbook' | 'sheet';
}

interface Lists {
  readonly pkg: XlsxPackage;
  readonly sheet: number;
  /** In tab order. */
  readonly sheets: readonly Listed[];
  /** In the order of their keys. */
  readonly names: readonly Listed[];
  /** Names in scope that the list must never replace with a different default choice. */
  readonly reserved: ReadonlySet<string>;
}

/** The text that a choice replaces. Offsets are in the draft without its `=`. */
interface Place {
  readonly from: number;
  readonly to: number;
  /** The folded name that the user typed. */
  readonly key: string;
  /** Only a sheet can go here: an apostrophe is open, or `!` follows. */
  readonly sheetOnly: boolean;
  /** The replaced text has its `!`. */
  readonly closed: boolean;
  /** A `(` follows the name directly, so only the name of a function can go here. */
  readonly called?: true;
}

/** The key of a name: without case, in canonical composition, as a new sheet name is compared. */
const keyOf = (name: string): string => sheetNameKey(name.normalize('NFC'));

// ------------------------------------------------------------------ the draft

/** A character of a name, a number or a reference, as the tokenizer splits words. */
const isWordChar = (c: string | undefined): boolean =>
  c !== undefined && /[A-Za-z0-9_.\\?$\u0080-\uffff]/.test(c);

/** The bounds of the word around `caret`. They are equal when there is none. */
function wordAt(text: string, caret: number): { readonly from: number; readonly to: number } {
  let [from, to] = [caret, caret];
  while (from > 0 && isWordChar(text[from - 1])) from -= 1;
  while (isWordChar(text[to])) to += 1;
  return { from, to };
}

/** The word around `caret` of `text`, or an empty string. @internal */
export function wordAround(text: string, caret: number): string {
  const { from, to } = wordAt(text, caret);
  return text.slice(from, to);
}

/** Whether the word around `caret` is the whole `name`, in any case (18.17.2.5). @internal */
export function isWholeName(text: string, caret: number, name: string): boolean {
  const { from, to } = wordAt(text, caret);
  return from < to && keyOf(text.slice(from, to)) === keyOf(name);
}

/**
 * Whether an operand can start after `head`: at the start, or after an operator, a `(` or an
 * argument separator. Not in a string, brackets or an array constant (18.17.2.1), and not after
 * `:`, `!` or `]`, where the text is part of an address.
 */
function operandAfter(head: string): boolean {
  let end = head.length;
  while (end > 0 && ' \t\r\n'.includes(head[end - 1]!)) end -= 1;
  const last = head.slice(0, end).slice(-1);
  if (last !== '' && !'(,=+-*/^&<>'.includes(last)) return false;
  const read = tokenizeFormula(head);
  if (read.ok) return last !== ',';
  if (read.problem === 'empty') return true;
  if (read.problem !== 'unbalanced' || read.at !== head.length) return false;
  // One `)` more closes the innermost bracket, unless that is the brace of an array constant.
  const next = tokenizeFormula(`${head})`);
  return next.ok || (next.problem === 'unbalanced' && next.at > head.length);
}

/** The place of a sheet name whose apostrophe is at `from`, or null when it is closed before. */
function quotedPlace(body: string, from: number, caret: number): Place | null {
  let name = '';
  let typed = '';
  let end = -1;
  let i = from + 1;
  for (; i < body.length; i += 1) {
    if (i === caret) typed = name;
    if (body[i] === "'") {
      if (body[i + 1] !== "'") {
        end = i;
        break;
      }
      i += 1;
      if (i === caret) return null;
    }
    name += body[i];
  }
  if (end >= 0 && end < caret) return null;
  if (caret === body.length) typed = name;
  if (end >= 0 && body[end + 1] === '!')
    return { from, to: end + 2, key: keyOf(name), sheetOnly: true, closed: true };
  // The name is open, so the text after the caret stays. It must not look like more of the name.
  const to = end === caret ? caret + 1 : caret;
  if (to < body.length && !' \t\r\n),+-*/^&=<>%'.includes(body[to]!)) return null;
  return { from, to, key: keyOf(typed), sheetOnly: true, closed: false };
}

/** The part of a sheet name or a defined name around `caret`, or null where none can be. */
function placeAt(body: string, caret: number): Place | null {
  const read = tokenizeFormula(body.slice(0, caret));
  if (!read.ok && read.problem === 'unterminated-sheet-name') {
    const place = quotedPlace(body, read.at, caret);
    return place && operandAfter(body.slice(0, read.at)) ? place : null;
  }
  const { from, to } = wordAt(body, caret);
  if (from === caret) return null;
  const word = body.slice(from, to);
  // A number, a row or an absolute reference.
  if (/^[0-9.?$]/.test(word)) return null;
  const closed = body[to] === '!';
  const called = body[to] === '(';
  if (!closed) {
    // The end of a range or a table name, a `(` after a space, or text that is complete as it is.
    if (/^(?:[:[]|[ \t\r\n]+\()/.test(body.slice(to))) return null;
    if (isA1Cell(word) || /^(?:TRUE|FALSE)$/i.test(word)) return null;
  }
  if (!operandAfter(body.slice(0, from))) return null;
  const place = { from, to: closed ? to + 1 : to, key: keyOf(word), sheetOnly: closed, closed };
  return called ? { ...place, called } : place;
}

// ------------------------------------------------------------------ the workbook

/** The visible worksheets whose name is unique and can be written as a prefix, in tab order. */
function listSheets({ index }: FormulaNameSource): Listed[] {
  const all = index.sheets;
  if (all.length > MAX_LISTED) return [];
  const keys = all.map((sheet) => keyOf(sheet.name));
  const count = new Map<string, number>();
  for (const key of keys) count.set(key, (count.get(key) ?? 0) + 1);
  // `count` finds the names that match, so each name is checked without the other ones.
  const alone = { ...index, sheets: [] };
  const out: Listed[] = [];
  all.forEach((sheet, i) => {
    if (sheet.state !== 'visible' || sheet.kind !== 'worksheet' || count.get(keys[i]!) !== 1)
      return;
    if (sheetNameProblem(sheet.name, alone)) return;
    out.push({ key: keys[i]!, name: sheet.name, scope: 'workbook' });
  });
  return out;
}

/** The `x:definedName` elements of the workbook, and the ones that only some readers see. */
function definedNames(root: Element | undefined): { plain: Element[]; wrapped: Element[] } {
  const list = child(root, 'x:definedNames');
  const wrapped: Element[] = [];
  for (const node of [...(root?.children ?? []), ...(list?.children ?? [])])
    if (isAlternateContent(node)) for (const el of wrappedDefinedNames(node)) wrapped.push(el);
  return { plain: children(list, 'x:definedName'), wrapped };
}

/** Whether a defined name is one that a user made for cells of one worksheet of this workbook. */
function namesCells(el: Element, name: string, { index }: FormulaNameSource): boolean {
  if (name.length > MAX_NAME || !isTableName(name) || decodeXstring(name) !== name) return false;
  if (/^_xlnm\./i.test(name)) return false;
  // A mark with a value that is not a boolean counts as set.
  for (const mark of ['hidden', 'function', 'vbProcedure', 'xlm'])
    if (attr(el, mark) !== undefined && boolAttr(el, mark) !== false) return false;
  const text = textOf(el).trim();
  const read = text.length <= MAX_NAME_TEXT ? tokenizeFormula(text) : undefined;
  const token = read?.ok && read.tokens.length === 1 ? read.tokens[0]! : undefined;
  if (token?.kind !== 'reference' || !token.sheet) return false;
  const { book, sheets } = token.sheet;
  if (book !== undefined || sheets.length !== 1) return false;
  return sheetByName(index, sheets[0]!)?.kind === 'worksheet';
}

/** The defined names that a formula of the edited sheet can use for cells, in key order. */
function listNames(source: FormulaNameSource): Pick<Lists, 'names' | 'reserved'> {
  const { plain, wrapped } = definedNames(xmlPartOf(source.pkg, source.index.mainPart)?.root);
  const { tables, names } = formulaScope(source.pkg);
  if (plain.length + wrapped.length > MAX_LISTED) {
    // Do not construct a second index of a large workbook. Its existing scope includes all sheets.
    return { names: [], reserved: names };
  }
  // The elements of each key in the two scopes that the edited sheet reads.
  const found = new Map<string, { local: Element[]; workbook: Element[] }>();
  const unclear = new Set<string>();
  for (const el of wrapped) unclear.add(keyOf(attr(el, 'name') ?? ''));
  for (const el of plain) {
    const key = keyOf(attr(el, 'name') ?? '');
    const scope = intAttr(el, 'localSheetId');
    if (scope === undefined && attr(el, 'localSheetId') !== undefined) unclear.add(key);
    if (scope !== undefined && scope !== source.sheet) continue;
    let both = found.get(key);
    if (!both) found.set(key, (both = { local: [], workbook: [] }));
    (scope === undefined ? both.workbook : both.local).push(el);
  }
  const reserved = new Set(unclear);
  const out: Listed[] = [];
  for (const [key, { local, workbook }] of found) {
    // A constant or formula is a valid name too (18.17.2.5, x:definedName, CT_DefinedName,
    // 18.2.5). Remember the key even for a hidden name. Never put its definition in the list.
    reserved.add(key);
    // The name of the sheet hides the workbook name, also when it cannot be offered itself.
    const bound = local.length > 0 ? local : workbook;
    if (bound.length !== 1 || unclear.has(key)) continue;
    const name = attr(bound[0], 'name') ?? '';
    if (tables.has(name.toUpperCase()) || !namesCells(bound[0]!, name, source)) continue;
    out.push({ key, name, scope: local.length > 0 ? 'sheet' : 'workbook' });
  }
  return { names: out.sort((a, b) => (a.key < b.key ? -1 : a.key > b.key ? 1 : 0)), reserved };
}

/**
 * Whether the workbook holds a table or a defined name `name`, in any case (18.17.2.5): also a hidden
 * name, a constant, a name of another sheet, and a name that only some readers see. @internal
 */
export function isWorkbookName(source: FormulaNameSource, name: string): boolean {
  return workbookNames(source)(name);
}

/** `isWorkbookName` for many names: it reads the wrapped names of the workbook once. @internal */
export function workbookNames({ pkg, index }: FormulaNameSource): (name: string) => boolean {
  const { tables, names } = formulaScope(pkg);
  let wrapped: ReadonlySet<string> | undefined;
  return (name) => {
    const key = name.toUpperCase();
    if (tables.has(key) || names.has(key)) return true;
    wrapped ??= new Set(
      definedNames(xmlPartOf(pkg, index.mainPart)?.root).wrapped.map((el) =>
        keyOf(attr(el, 'name') ?? '')
      )
    );
    return wrapped.has(keyOf(name));
  };
}

// ------------------------------------------------------------------ the choices

/** The first names whose key starts with `key`: the exact one is first in the order of the keys. */
function matchingNames(names: readonly Listed[], key: string): Listed[] {
  let low = 0;
  let high = names.length;
  while (low < high) {
    const middle = (low + high) >> 1;
    if (names[middle]!.key < key) low = middle + 1;
    else high = middle;
  }
  const out: Listed[] = [];
  for (; out.length < MAX_NAME_CHOICES && names[low]?.key.startsWith(key); low += 1)
    out.push(names[low]!);
  return out;
}

/** The first sheets whose key starts with `key`, the exact one first. */
function matchingSheets(sheets: readonly Listed[], key: string, after: string): Listed[] {
  const out: Listed[] = [];
  const next = after === '' ? '' : keyOf(after);
  for (const sheet of sheets) {
    if (sheet.key === key) out.unshift(sheet);
    else if (out.length >= MAX_NAME_CHOICES || !sheet.key.startsWith(key)) continue;
    // The text after the caret can be the rest of this name (`='R|&D`), and it would stay.
    else if (next === '' || sheet.key[key.length] !== next) out.push(sheet);
  }
  return out.slice(0, MAX_NAME_CHOICES);
}

/** The completion of sheet names and defined names for the formula edits of one editor. @internal */
export class FormulaNames {
  #lists: Lists | null = null;

  /**
   * The choices for the caret of the draft `text`, at most `MAX_NAME_CHOICES`: an exact match
   * first, then defined names in the order of their names, then sheets in tab order. When both
   * kinds have many matches, each kind gets half. `start` and `end` are the selection of the field.
   *
   * None for a selection that is not a caret, and where no such name can be: in a string, a
   * number, a cell, brackets, an array constant, or a path to another workbook. A choice replaces
   * the whole name around the caret. All other text stays. A null result also suppresses function
   * suggestions so Enter or Tab cannot change a complete name into a different operand.
   */
  suggest(
    text: string,
    start: number,
    end: number,
    source: FormulaNameSource
  ): readonly FormulaNameChoice[] | null {
    if (start !== end || !Number.isInteger(start) || start < 2 || start > text.length) return [];
    if (text[0] !== '=' || text.length - 1 > MAX_FORMULA_LENGTH) return [];
    const body = text.slice(1);
    const place = placeAt(body, start - 1);
    if (!place) return [];
    const { from, to, key, closed } = place;
    // `PI(` is a call, also when a defined name is `PI`.
    if (place.called && PREDEFINED_FUNCTIONS.has(key)) return [];
    const lists = this.#read(source);
    const reserved = (): boolean =>
      lists.reserved.has(key) || formulaScope(source.pkg).tables.has(key.toUpperCase());
    // Any other complete name stays as typed. The commit tells whether the call is valid.
    if (place.called) return reserved() ? null : [];
    const sheets = matchingSheets(lists.sheets, key, closed ? '' : body.slice(to, to + 1));
    // A whole sheet name with its `!` is a finished choice, not the start of one.
    if (closed && sheets[0]?.key === key) return [];
    const names = place.sheetOnly ? [] : matchingNames(lists.names, key);
    if (!place.sheetOnly && names[0]?.key !== key && reserved()) return null;
    const half = MAX_NAME_CHOICES / 2;
    const most = Math.max(half, MAX_NAME_CHOICES - sheets.length);
    const out: FormulaNameChoice[] = [];
    const add = (kind: FormulaNameChoice['kind'], { name, scope, key: own }: Listed): void => {
      const written = kind === 'sheet' ? sheetPrefixText([name]) : name;
      const next = body.slice(0, from) + written + body.slice(to);
      if (out.length >= MAX_NAME_CHOICES || next.length > MAX_FORMULA_LENGTH) return;
      const caret = from + written.length + 1;
      out.push({ kind, name, text: `=${next}`, caret, scope, exact: own === key });
    };
    for (const name of names.slice(0, most)) add('name', name);
    for (const sheet of sheets) add('sheet', sheet);
    return out.sort((a, b) => Number(b.exact) - Number(a.exact));
  }

  /** Let go of the names and the package that they came from. */
  clear(): void {
    this.#lists = null;
  }

  #read(source: FormulaNameSource): Lists {
    const was = this.#lists;
    if (was?.pkg === source.pkg && was.sheet === source.sheet) return was;
    const { pkg, sheet } = source;
    return (this.#lists = { pkg, sheet, sheets: listSheets(source), ...listNames(source) });
  }
}
