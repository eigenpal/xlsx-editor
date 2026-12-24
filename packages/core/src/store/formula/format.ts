// Write tokens back to formula text: as entered (with function names, references, booleans,
// and error literals in uppercase), or with every relative reference moved by an offset
// (design D4, shared formula children). Strings, names, sheet prefixes, and structured
// references keep their text, except that an unquoted sheet name with the shape of a cell, an
// R1C1 reference, or a boolean is written in quotes.

import { columnLetters, MAX_COLS, MAX_ROWS } from '../cell-ref.ts';
import {
  MAX_FORMULA_LENGTH,
  sheetNameNeedsQuotes,
  tokenizeFormula,
  type FormulaProblem,
  type FormulaToken,
  type RefAxis,
  type RefEnd,
  type ReferenceToken,
  type SheetPrefix,
} from './tokenizer.ts';
import { checkFormulaGrammar, checkRangeEnds } from './grammar.ts';
import { bindingInput } from './binding-input.ts';
import { PREDEFINED_FUNCTIONS } from './predefined-functions.generated.ts';
import {
  checkFormulaReferences,
  type FormulaReferenceProblem,
  type FormulaScope,
} from './references.ts';
import { sheetNameKey } from '../workbook/workbook-index.ts';
import { currentRowText } from './current-row-input.ts';

const NO_NAMES: ReadonlySet<string> = new Set();

// ECMA-376 Part 1, 18.17.2.1 and 18.17.2.4. Logical and error constants
// and the predefined function names in 18.17.7 have ASCII spellings.
// A Unicode upper-case mapping can introduce ASCII letters that were absent.
function isAscii(text: string): boolean {
  for (let i = 0; i < text.length; i++) if (text.charCodeAt(i) > 127) return false;
  return true;
}

/**
 * Why a formula cannot be written. `ambiguous-sheet-range`: an unquoted sheet range whose start
 * or end reads as a cell reference (`ambiguousSheetRange`). `name-rebinds`: a name with no sheet
 * prefix would bind to another defined name (`qualifyFormula`).
 */
export type FormulaWriteProblem =
  | FormulaProblem
  | FormulaReferenceProblem
  | 'out-of-grid'
  | 'unsupported-function'
  | 'ambiguous-sheet-range'
  | 'name-rebinds'
  | 'scoped-function';

/**
 * Whether a sheet range prefix is unquoted and one of its names reads as a cell, row, or R1C1
 * reference (`A1`, `$B$2`, `12`, `R1C1`). The tokenizer reads `A1:Sheet1!B2` as the sheet range
 * `A1:Sheet1`, but the text can also mean the range from `A1` to `Sheet1!B2`. An edit that
 * rewrites or qualifies such a prefix cannot keep its meaning, so it is refused.
 */
export function ambiguousSheetRange(prefix: SheetPrefix): boolean {
  if (prefix.sheets.length !== 2 || prefix.raw.startsWith("'")) return false;
  return prefix.sheets.some(
    (name) =>
      /^\$?[A-Za-z]{1,3}\$?[0-9]+$/.test(name) ||
      /^\$?[0-9]+$/.test(name) ||
      /^[Rr][0-9]*[Cc][0-9]*$/.test(name)
  );
}

export type FormulaTextResult =
  | { readonly ok: true; readonly text: string }
  | {
      readonly ok: false;
      readonly problem: FormulaWriteProblem;
      readonly at: number;
      /** What the problem names: the function name of `unsupported-function`. */
      readonly subject?: string;
    };

/** A row and column offset. */
export interface FormulaOffset {
  readonly rows: number;
  readonly cols: number;
}

function moveAxis(
  axis: RefAxis | undefined,
  by: number,
  limit: number
): RefAxis | null | undefined {
  if (!axis) return undefined;
  if (axis.absolute || by === 0) return axis;
  const index = axis.index + by;
  return index >= 0 && index < limit ? { index, absolute: false } : null;
}

function endText(end: RefEnd, offset: FormulaOffset): string | null {
  const col = moveAxis(end.col, offset.cols, MAX_COLS);
  const row = moveAxis(end.row, offset.rows, MAX_ROWS);
  if (col === null || row === null) return null;
  let out = '';
  if (col) out += `${col.absolute ? '$' : ''}${columnLetters(col.index + 1)}`;
  if (row) out += `${row.absolute ? '$' : ''}${row.index + 1}`;
  return out;
}

/**
 * A sheet prefix as written, or in quotes when it is unquoted and a sheet name in it has the
 * shape of a cell, an R1C1 reference, or a boolean (`TRUE!A1` is written `'TRUE'!A1`).
 */
function prefixText(sheet: SheetPrefix | undefined): string {
  if (!sheet) return '';
  if (sheet.book !== undefined || sheet.raw.startsWith("'")) return sheet.raw;
  return sheet.sheets.some(sheetNameNeedsQuotes) ? `'${sheet.sheets.join(':')}'!` : sheet.raw;
}

function referenceText(token: ReferenceToken, offset: FormulaOffset): string | null {
  const from = endText(token.from, offset);
  const to = token.to ? endText(token.to, offset) : '';
  if (from === null || to === null) return null;
  return `${prefixText(token.sheet)}${from}${token.to ? `:${to}` : ''}`;
}

/**
 * A function name in upper case, with its `_xlfn.` and `_xlws.` prefixes as authored: the
 * prefixes are part of the stored name (ECMA-376 Part 1, 18.17.7), and a rewrite keeps them.
 */
function functionText(text: string): string {
  // A stored function-name (18.17.2.4) can be outside the predefined set.
  // Never turn it into a different call during translation, e.g. ſum into SUM.
  if (!isAscii(text)) return text;
  let i = 0;
  while (/^_xl(fn|ws)\./i.test(text.slice(i, i + 6))) i += 6;
  return text.slice(0, i) + text.slice(i).toUpperCase();
}

/**
 * The text of tokens, with the relative references moved by `offset`. A reference that moves
 * out of the grid fails with `out-of-grid` and its offset.
 */
export function formatTokens(
  tokens: readonly FormulaToken[],
  offset: FormulaOffset = { rows: 0, cols: 0 }
): FormulaTextResult {
  let out = '';
  for (const token of tokens) {
    switch (token.kind) {
      case 'reference': {
        const text = referenceText(token, offset);
        if (text === null) return { ok: false, problem: 'out-of-grid', at: token.start };
        out += text;
        break;
      }
      case 'function':
        out += functionText(token.text);
        break;
      case 'boolean':
        out += isAscii(token.text) ? token.text.toUpperCase() : token.text;
        break;
      case 'error': {
        const code = token.text.slice(token.sheet?.raw.length ?? 0);
        out += prefixText(token.sheet) + (isAscii(code) ? code.toUpperCase() : code);
        break;
      }
      case 'name':
        out += `${prefixText(token.sheet)}${token.text.slice(token.sheet?.raw.length ?? 0)}`;
        break;
      default:
        out += token.text;
    }
  }
  return { ok: true, text: out };
}

/** Read formula text and write it back as entered, or the reason it cannot be read. */
export function normalizeFormula(text: string): FormulaTextResult {
  const read = tokenizeFormula(text);
  return read.ok ? formatTokens(read.tokens) : read;
}

/**
 * Read formula text that a user entered, check its grammar (`checkFormulaGrammar`) and, with
 * `scope`, that each sheet, external workbook, and table it names is one that the workbook
 * holds (`checkFormulaReferences`), and write it back as entered. Formula text from the file
 * goes through `normalizeFormula` or `moveFormula` instead, which never apply these checks. The
 * `@` form of a named table is written with its `#This Row` item (`currentRowText`).
 */
export function readFormulaInput(text: string, scope?: FormulaScope): FormulaTextResult {
  const read = tokenizeFormula(text);
  if (!read.ok) return read;
  const grammar =
    checkFormulaGrammar(read.tokens) ?? checkRangeEnds(read.tokens, scope?.names ?? NO_NAMES);
  if (grammar) return { ok: false, ...grammar };
  const current = new Map<FormulaToken, string>();
  // Keep the predefined functions of ECMA-376 Part 1, 18.17.7 separate
  // from extensions. Only new input gets canonical stored prefixes.
  let extension = false;
  for (const token of read.tokens) {
    if (token.kind === 'structured') {
      const stored = currentRowText(token.text);
      if (stored === undefined)
        return { ok: false, problem: 'unexpected-character', at: token.start };
      if (stored !== token.text) current.set(token, stored);
      continue;
    }
    // Translation must preserve stored spellings when a shared group splits.
    // Refuse ambiguous constants only when the caller introduces new text.
    if (token.kind === 'boolean' && !isAscii(token.text))
      return { ok: false, problem: 'bad-name', at: token.start };
    if (token.kind === 'error' && !isAscii(token.text.slice(token.sheet?.raw.length ?? 0)))
      return { ok: false, problem: 'bad-error', at: token.start };
    if (token.kind === 'function') {
      if (!isAscii(token.text))
        return { ok: false, problem: 'unsupported-function', at: token.start, subject: token.text };
      if (!PREDEFINED_FUNCTIONS.has(token.text.toUpperCase())) extension = true;
    } else if (token.kind === 'name' && !token.sheet && /^_xlpm\./i.test(token.text))
      extension = true;
  }
  const binding = extension ? bindingInput(read.tokens, scope?.names ?? NO_NAMES) : undefined;
  if (binding && !binding.ok) return binding;
  const refs = scope ? checkFormulaReferences(read.tokens, scope) : null;
  if (refs) return { ok: false, ...refs };
  const tokens = binding?.tokens ?? read.tokens;
  const result = formatTokens(
    current.size
      ? tokens.map((t) => (current.has(t) ? { ...t, text: current.get(t)! } : t))
      : tokens
  );
  if (result.ok && result.text.length > MAX_FORMULA_LENGTH)
    return { ok: false, problem: 'too-long', at: MAX_FORMULA_LENGTH };
  return result;
}

/** Formula text with every relative reference moved by `offset`. */
export function moveFormula(text: string, offset: FormulaOffset): FormulaTextResult {
  const read = tokenizeFormula(text);
  return read.ok ? formatTokens(read.tokens, offset) : read;
}

/**
 * The position of the first range whose start has no sheet prefix and whose end has an unquoted
 * prefix of one local sheet, joined by `:` with no space (`A1:S!Area`), or -1. The tokenizer
 * keeps the cell and the qualified name separate. Moving the formula across sheets could
 * change the meaning of the prefix. For a grid target such as `A1:S!B2`, the tokenizer
 * keeps the two sheets together and `ambiguousSheetRange` checks the prefix.
 */
export function crossSheetRangeAt(tokens: readonly FormulaToken[]): number {
  for (let i = 0; i + 2 < tokens.length; i += 1) {
    const [a, op, b] = [tokens[i]!, tokens[i + 1]!, tokens[i + 2]!];
    if (a.kind !== 'reference' || a.sheet || op.kind !== 'operator' || op.text !== ':') continue;
    if (b.kind !== 'reference' && b.kind !== 'name') continue;
    const sheet = b.sheet;
    if (!sheet || sheet.book !== undefined || sheet.raw.startsWith("'")) continue;
    if (sheet.sheets.length !== 1) continue;
    if (op.start === a.start + a.text.length && b.start === op.start + 1) return a.start;
  }
  return -1;
}

/**
 * Copied formula text with every relative reference moved by `offset`, as `moveFormula`, but an
 * unquoted sheet range that `ambiguousSheetRange` reports fails with `ambiguous-sheet-range`:
 * in `A1:S!B2`, the tokenizer reads `A1:S` as a sheet range and would move only `B2`, but the
 * text can also mean the range from `A1` to `S!B2`. A paste refuses such text, as a cut to
 * another sheet does (`qualifyFormula`).
 */
export function moveCopiedFormula(text: string, offset: FormulaOffset): FormulaTextResult {
  const read = tokenizeFormula(text);
  if (!read.ok) return read;
  const cross = crossSheetRangeAt(read.tokens);
  if (cross >= 0) return { ok: false, problem: 'ambiguous-sheet-range', at: cross };
  for (const token of read.tokens) {
    const sheet = token.kind === 'reference' || token.kind === 'name' ? token.sheet : undefined;
    if (sheet && ambiguousSheetRange(sheet))
      return { ok: false, problem: 'ambiguous-sheet-range', at: token.start };
  }
  return formatTokens(read.tokens, offset);
}

/**
 * Formula text with each reference that has no sheet prefix qualified by `prefix`, the prefix
 * text with its `!` (`Data!`, `'My data'!`), unless `references` is false. A cut that moves a
 * formula to another sheet keeps the cells it referred to this way; a copy to another sheet
 * keeps its references on the target sheet and applies only the name rules that follow.
 *
 * A name with no sheet prefix that `localNames` holds (the names that the source sheet scopes,
 * as `sheetNameKey` folds them) gets the prefix too, so it does not bind to a name of the
 * target sheet. A function name counts as a name here, because a defined name can hold a
 * function (`myFn(1)`), but formula text cannot give a function call a sheet prefix: a
 * function name that `localNames` holds fails with `scoped-function`. Every other token keeps
 * its text. A sheet range
 * that `ambiguousSheetRange` reports fails with `ambiguous-sheet-range`. A name with no sheet
 * prefix that the target sheet scopes and the source sheet does not (`targetNames` holds it and
 * `localNames` does not) fails with `name-rebinds`: on the target sheet it would bind to the
 * target's name, and no prefix names the workbook scope.
 */
export function qualifyFormula(
  text: string,
  prefix: string,
  localNames: ReadonlySet<string> = new Set(),
  targetNames: ReadonlySet<string> = new Set(),
  references = true
): FormulaTextResult {
  const read = tokenizeFormula(text);
  if (!read.ok) return read;
  const cross = crossSheetRangeAt(read.tokens);
  if (cross >= 0) return { ok: false, problem: 'ambiguous-sheet-range', at: cross };
  // A declaration or bound use does not refer to a sheet-local name.
  const binding =
    (localNames.size || targetNames.size) &&
    read.tokens.some(
      (t) => t.kind === 'function' && /^(?:_xlfn\.)?(LET|LAMBDA|GROUPBY|PIVOTBY)$/i.test(t.text)
    )
      ? bindingInput(read.tokens, NO_NAMES)
      : undefined;
  let out = '';
  for (const token of read.tokens) {
    const sheet = token.kind === 'reference' || token.kind === 'name' ? token.sheet : undefined;
    if (sheet && ambiguousSheetRange(sheet))
      return { ok: false, problem: 'ambiguous-sheet-range', at: token.start };
    const key = sheetNameKey(token.text);
    const bound = binding?.ok && binding.locals.has(token);
    const bare = !bound && ((token.kind === 'name' && !token.sheet) || token.kind === 'function');
    const local = bare && localNames.has(key);
    if (local && token.kind === 'function')
      return { ok: false, problem: 'scoped-function', at: token.start };
    if (bare && !local && targetNames.has(key))
      return { ok: false, problem: 'name-rebinds', at: token.start };
    const qualify = token.kind === 'reference' ? references && !token.sheet : local;
    out += qualify ? prefix + token.text : token.text;
  }
  return { ok: true, text: out };
}

/**
 * Return editable call and parameter names only if entry can reproduce
 * the exact stored x:f (CT_CellFormula, 18.3.1.40, ST_Formula, 18.18.35).
 * Only a call token or a local name can carry a storage prefix. Keep text,
 * structured references and sheet qualifiers intact (18.17.2.3 to 18.17.2.5).
 * The store checks workbook scope separately when an edit commits.
 */
export function formulaEditText(text: string): string {
  if (text.length > MAX_FORMULA_LENGTH || !text.includes('_xl')) return text;
  const read = tokenizeFormula(text);
  if (!read.ok) return text;
  let start = 0;
  const parts: string[] = [];
  for (const t of read.tokens) {
    if (t.kind === 'function' && t.text.startsWith('_xlfn.')) {
      parts.push(text.slice(start, t.start));
      const prefix = t.text.startsWith('_xlfn._xlws.') ? '_xlfn._xlws.' : '_xlfn.';
      start = t.start + prefix.length;
    } else if (t.kind === 'name' && !t.sheet && t.text.startsWith('_xlpm.')) {
      parts.push(text.slice(start, t.start));
      start = t.start + '_xlpm.'.length;
    }
  }
  if (!start) return text;
  parts.push(text.slice(start));
  const draft = parts.join('');
  const stored = readFormulaInput(draft);
  return stored.ok && stored.text === text ? draft : text;
}
