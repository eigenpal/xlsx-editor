/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Calculation at displayed precision: `x:calcPr/@fullPrecision="0"` (CT_CalcPr, ECMA-376
// Part 1, 18.2.2). A formula reads the displayed value of each cell, and the displayed value of
// a formula is its result. The example of 18.2.2 gives 10.01 + 10.01 = 20.02 for two stored
// values of 10.005. A stored input (x:c, CT_Cell, 18.3.1.4) never changes: only the read rounds.
//
// The displayed value is known for a number format with a fixed count of decimal places. The
// number "rounds to as many decimal places as there are placeholders" (x:numFmt, CT_NumFmt,
// 18.8.30 and 18.8.31). A half rounds away from zero: the example of 18.2.2 for a decimal half,
// and 2.5 and -2.5 through format 1 in the reference PDF of fixtures/number-formats.xlsx.
//
// The format is the one of x:xf/@numFmtId (CT_Xf, 18.8.45), also with `applyNumberFormat="0"`.
// The standard does not say which format such a cell shows. In fixtures/cell-styles.pdf, B26 has
// `numFmtId="0"` and `applyNumberFormat="0"` below a style with format 10, and shows `0,5`, not
// `50,00%`.
//
// Nothing here guesses. Each case below stops the run with `precision-unverified`:
// - a number in `General`, whose decimal places depend on the column width
// - a percentage, a scaled, scientific, fraction, date or conditional format
// - a section that hides the number, or shows its sign or other digits in literal text
// - a zero that shows as a dash or another text: no committed calculation measures it
// - a number of either sign that rounds to zero, or a zero, in a section with no `0` placeholder.
//   `#` "does not display insignificant zeros" and `?` "adds spaces" for them (18.8.31), so such a
//   section shows no digit: 0 in `#,###` is empty and -0.4 in `#;-#` is only a dash
// - a literal separator next to the digits, such as `"."00`, which looks like a decimal point
// - a number with more than 15 significant digits, if the choice of digits changes the result
// - a number that has no proven space in its cell, or whose cell is hidden (displayed-facts.ts)
// - text that a text section changes or hides
// - a number format in a differential format (x:dxf, CT_Dxf, 18.8.14): a rule can select it
// - a style list with no single meaning (ECMA-376 Part 3, 7.5 and 9.3)
import { attr, cellKey } from '@xlsx-editor.dev/core/store';
import { builtinFormatCode, cellFormat, defaultFont, EN_US } from '@xlsx-editor.dev/core/cascade';
import type { CalculatedValue } from '../formula/formula-values';
import { roundDecimalForm, roundHalfAway } from '../formula-engine/functions/math';
import type { CellRef, CellSource, SourceCell } from '../formula-engine/source';
import { sheetIndexOf, snapshotState, type WorkbookSnapshot } from '../workbook-source/snapshot';
import { GraphStopped } from './budget';
import type { DisplayReader } from './displayed-facts';

/** The digits and the space of one kind of number. */
export interface Shown {
  readonly decimals: number;
  /** A digit shows for a zero too: the section has a `0` placeholder. */
  readonly zeroDigit: boolean;
  /** The digits before the decimal point that show for each number. */
  readonly integers: number;
  /** The separator between thousands. */
  readonly grouped: boolean;
  /** The space of the literals and the decimal point, in maximum digit widths. */
  readonly space: number;
}

/** What shows for each kind of number, or undefined for one that is not verified. */
export interface DisplayRule {
  readonly positive: Shown | undefined;
  readonly negative: Shown | undefined;
  readonly zero: Shown | undefined;
  /** Text shows as it is. */
  readonly text: boolean;
}

interface Section {
  /** The digit placeholders after the decimal point, or undefined with no placeholder. */
  decimals: number | undefined;
  zeroDigit: boolean;
  integers: number;
  grouped: boolean;
  space: number;
  /** The sign characters in the shown literals, in order. */
  signs: string;
  /** The section shows another literal character. */
  words: boolean;
  /** The text placeholder (@). */
  text: boolean;
  /** The section holds only tokens that this reader verifies. */
  known: boolean;
}

/** The longest code that is read, as in the number format parser of core. */
const MAX_CODE_LENGTH = 255;
const COLOR = /^(?:black|blue|cyan|green|magenta|red|white|yellow|color ?\d{1,2})$/i;
/** A currency symbol with an optional language, such as `$€-407`. */
const CURRENCY = /^\$([^-]*)(?:-[0-9a-f]{1,4})?$/i;
const NONE: DisplayRule = Object.freeze({
  positive: undefined,
  negative: undefined,
  zero: undefined,
  text: false,
});

// The space of a character. In the faces of `MEASURED_FACES`, in each style, a digit and each of
// these marks take at most one maximum digit width, and each character of `LITERAL` at most two.
// displayed-facts.test.ts measures the open faces.
const MARK = /[0-9 .,()\-$\u00a0\u20ac]/;
const LITERAL = /[ -~\u00a0-\u017f\u20ac]/;
export const spaceOf = (ch: string): number | undefined =>
  MARK.test(ch) ? 1 : LITERAL.test(ch) ? 2 : undefined;
/** The faces of the reference PDFs, and the open faces and names with the same advance widths. */
export const MEASURED_FACES: ReadonlySet<string> = new Set([
  'carlito',
  'calibri',
  'liberation sans',
  'arial',
  'liberation serif',
  'times new roman',
  'liberation mono',
  'courier new',
]);
/** A literal that can look like a decimal point or a thousands separator. */
const SEPARATOR = /[.,'\u2019\u00b7\u066b\u066c]/;

const placeholder = (ch: string | undefined) => ch === '0' || ch === '#' || ch === '?';

/** The sections of a code (18.8.31), or null when a condition or an open token changes them all. */
function sectionsOf(code: string): Section[] | null {
  if (code.length > MAX_CODE_LENGTH) return null;
  const blank = (): Section => ({
    decimals: undefined,
    zeroDigit: false,
    integers: 0,
    grouped: false,
    space: 0,
    signs: '',
    words: false,
    text: false,
    known: true,
  });
  let now = blank();
  const all = [now];
  // The place in the one number of a section: before, integer, decimals, after.
  let place: 'before' | 'integer' | 'decimals' | 'after' = 'before';
  // The last shown character is a digit, or is a literal separator.
  let touching: 'digit' | 'separator' | undefined;
  const space = (ch: string) => {
    const wide = spaceOf(ch);
    if (wide === undefined) now.known = false;
    else now.space += wide;
  };
  const show = (literal: string) => {
    if (place !== 'before' && literal !== '') place = 'after';
    for (const ch of literal) {
      const separator = SEPARATOR.test(ch);
      if (separator && touching === 'digit') now.known = false;
      touching = separator ? 'separator' : undefined;
      space(ch);
      if (ch === '-' || ch === '+' || ch === '(' || ch === ')' || ch === '\u2212') now.signs += ch;
      // A literal digit or percent sign makes the shown number another number.
      else if (/[\p{N}%\u2030]/u.test(ch)) now.known = false;
      else if (ch.trim()) now.words = true;
    }
  };
  for (let i = 0; i < code.length; i += 1) {
    const ch = code[i]!;
    if (ch === ';') {
      if (all.length === 4) return null;
      all.push((now = blank()));
      place = 'before';
      touching = undefined;
    } else if (ch === '"') {
      const end = code.indexOf('"', i + 1);
      if (end < 0) return null;
      show(code.slice(i + 1, end));
      i = end;
    } else if (ch === '\\' || ch === '_' || ch === '*') {
      if (i + 1 >= code.length) return null;
      i += 1;
      // `_` leaves a space. `*` repeats a character: only a space adds nothing to the number.
      if (ch === '\\') show(code[i]!);
      else {
        if (ch === '_') space(code[i]!);
        else if (code[i] !== ' ') now.known = false;
        if (place !== 'before') place = 'after';
      }
    } else if (ch === '[') {
      const end = code.indexOf(']', i + 1);
      if (end < 0) return null;
      const body = code.slice(i + 1, end);
      if (/^[<>=]/.test(body)) return null;
      const currency = CURRENCY.exec(body);
      if (currency) show(currency[1]!);
      else if (!COLOR.test(body)) now.known = false;
      i = end;
    } else if (placeholder(ch)) {
      if (place === 'after' || touching === 'separator') now.known = false;
      else if (place === 'decimals') now.decimals = now.decimals! + 1;
      else {
        place = 'integer';
        now.decimals = 0;
        // `0` and `?` hold their place for each number, and so does each placeholder after them.
        if (ch !== '#' || now.integers > 0) now.integers += 1;
      }
      // Only `0` shows an insignificant zero (18.8.31).
      if (ch === '0') now.zeroDigit = true;
      // `?` can show a space in place of a digit.
      if (ch === '?') now.space += 1;
      touching = 'digit';
    } else if (ch === '.') {
      if (touching === 'separator') now.known = false;
      if (place === 'before' && placeholder(code[i + 1])) now.decimals = 0;
      else if (place !== 'integer') now.known = false;
      // The point shows with no digit after it too: 5 in `0.` is `5.`.
      space(ch);
      place = 'decimals';
      touching = 'digit';
    } else if (ch === ',') {
      // Only a comma between placeholders separates thousands. Another one scales the number.
      if (place !== 'integer' || !placeholder(code[i + 1])) now.known = false;
      now.grouped = true;
    } else if (ch === '@') now.text = true;
    else if (/[-+() $]|\p{Sc}|\p{Zs}/u.test(ch)) show(ch);
    else now.known = false;
  }
  return all;
}

/** What a number format code displays, by 18.8.31: positive, negative, zero and text sections. */
export function displayRule(code: string): DisplayRule {
  const all = sectionsOf(code);
  if (!all) return NONE;
  const [first, second, third, fourth] = all;
  const shown = ({ decimals, zeroDigit, integers, grouped, space }: Section): Shown | undefined =>
    decimals === undefined ? undefined : { decimals, zeroDigit, integers, grouped, space };
  const plain = (s: Section) => (s.known && !s.text && s.signs === '' ? shown(s) : undefined);
  const positive = plain(first!);
  // The second section shows a negative number with no sign of its own.
  const negative = second
    ? second.known && !second.text && /^(?:-|\(\))$/.test(second.signs)
      ? shown(second)
      : undefined
    : positive && { ...positive, space: positive.space + 1 };
  // A dash, a word or nothing in the place of a zero has no measured calculation.
  const zero = third ? plain(third) : positive;
  // Text is unchanged with no text section. The section must otherwise hold only the text.
  const holder = fourth ?? (all.some((s) => s.text) ? first! : undefined);
  const text =
    !holder ||
    ((fourth !== undefined || all.length === 1) &&
      holder.known &&
      holder.text &&
      !holder.words &&
      holder.signs === '' &&
      holder.decimals === undefined);
  return { positive, negative, zero, text };
}

/**
 * The displayed value of a number at a count of decimal places, or undefined when no evidence
 * decides it. The rounding reads the decimal form at 15 significant digits. The shortest decimal
 * form of a double can have 17: 1.3*1.15 is 1.4949999999999999, and 15 digits give 1.495. The
 * two forms must agree.
 */
export function displayedNumber(value: number, decimals: number): number | undefined {
  if (value === 0) return 0;
  if (!Number.isFinite(value)) return undefined;
  const shortest = Math.abs(value).toExponential();
  const [mantissa, power] = shortest.split('e') as [string, string];
  const digits = mantissa.length > 1 ? mantissa.length - 1 : 1;
  if (digits > 15 && Number(power) + 1 + decimals > 15) return undefined;
  const shown = roundHalfAway(value, decimals);
  if (shown !== roundDecimalForm(value, decimals, shortest)) return undefined;
  // A negative number that rounds to zero is zero.
  return shown === 0 ? 0 : shown;
}

/** The space of a displayed number, in maximum digit widths. */
export function spaceOfNumber(value: number, shown: Shown): number {
  const power = value === 0 ? 0 : Number(value.toExponential().split('e')[1]);
  const integers = Math.max(shown.integers, power + 1);
  return (
    shown.space +
    integers +
    (shown.grouped ? Math.floor(Math.max(integers - 1, 0) / 3) : 0) +
    shown.decimals
  );
}

export type Displayed = (ref: CellRef, value: CalculatedValue) => CalculatedValue;

interface CellRule extends DisplayRule {
  /** The space that the alignment takes, or undefined when the cell can show other digits. */
  readonly inset: number | undefined;
  readonly sizePt: number;
}
const NO_RULE: CellRule = Object.freeze({ ...NONE, inset: undefined, sizePt: 0 });

/**
 * The displayed value of a cell with this value. It stops the run when it is not verified. The
 * steps read the lists that a revision changed; `reader` keeps the others for its workbook.
 */
export function* displayedValues(
  snapshot: WorkbookSnapshot,
  reader: DisplayReader
): Generator<undefined, Displayed> {
  const state = snapshotState(snapshot);
  if (!state) throw new GraphStopped('invalid-source');
  const { settled, sheets } = yield* reader.read(state);
  const ordinals = new Map(state.ids.map((id, i) => [id, i]));
  const rules = new Map<string | undefined, CellRule>();
  const ruleOf = (s: string | undefined): CellRule => {
    const known = rules.get(s);
    if (known) return known;
    const { format, problems } = cellFormat(state.pkg, state.book, s);
    const has = (...codes: string[]) => problems.some((p) => codes.includes(p.code));
    const unclear = has('cell-format-out-of-range', 'number-format-id-malformed');
    const code = format.formatCode ?? builtinFormatCode(format.numFmtId, EN_US);
    const usual = defaultFont(state.pkg, state.book);
    const { font, alignment } = format;
    const family = font.family.toLowerCase();
    // The digits of each style of a measured face have one width, so bold text needs no more.
    const measured =
      !has('font-out-of-range') &&
      MEASURED_FACES.has(family) &&
      family === usual.family.toLowerCase() &&
      font.sizePt <= usual.sizePt &&
      alignment.textRotation === 0 &&
      // `fill` repeats the number (ST_HorizontalAlignment, 18.18.40).
      alignment.horizontal !== 'fill';
    const rule: CellRule =
      !settled || unclear || code === undefined
        ? NO_RULE
        : {
            ...displayRule(code),
            // One level is three spaces of the default font (CT_CellAlignment, 18.8.1).
            inset: measured ? alignment.indent * 3 : undefined,
            sizePt: font.sizePt,
          };
    rules.set(s, rule);
    return rule;
  };
  return (ref, value) => {
    // A logical value and an error show no digits, so a number format does not change them.
    if (value.kind !== 'number' && value.kind !== 'string') return value;
    const ordinal = ordinals.get(ref.sheet) ?? -1;
    const index = sheetIndexOf(state, ordinal);
    const cell = index?.cells.get(cellKey(ref.row, ref.col))?.el;
    const rule = cell ? ruleOf(attr(cell, 's')) : NO_RULE;
    if (value.kind === 'string') {
      if (rule.text) return value;
      throw new GraphStopped('precision-unverified');
    }
    const n = value.value;
    const shown = n > 0 ? rule.positive : n < 0 ? rule.negative : rule.zero;
    const rounded = shown && displayedNumber(n, shown.decimals);
    const view = sheets[ordinal];
    if (
      !shown ||
      rounded === undefined ||
      rule.inset === undefined ||
      !view?.shows(ref.row, ref.col, index?.rows.get(ref.row), rule.sizePt) ||
      // A number of either sign can round to zero, and its section can show no digit for it.
      (rounded === 0 && !(view.zeros && shown.zeroDigit)) ||
      spaceOfNumber(rounded, shown) + rule.inset > view.digits(ref.col)
    )
      throw new GraphStopped('precision-unverified');
    return rounded === n ? value : { kind: 'number', value: rounded };
  };
}

/** The source that gives a formula the displayed value of each input cell. */
export function displayedSource(source: CellSource, displayed: Displayed): CellSource {
  const shown = (ref: CellRef, input: SourceCell): SourceCell =>
    input.kind === 'number' || input.kind === 'string' ? displayed(ref, input) : input;
  return {
    ...source,
    cell: (sheet, row, col) => shown({ sheet, row, col }, source.cell(sheet, row, col)),
    *cells(sheet, area) {
      for (const position of source.cells(sheet, area)) {
        const { row, col } = position;
        // Keep the read deferred, so the range reader reserves its step first.
        yield {
          row,
          col,
          get input() {
            return shown({ sheet, row, col }, position.input);
          },
        };
      }
    },
  };
}
