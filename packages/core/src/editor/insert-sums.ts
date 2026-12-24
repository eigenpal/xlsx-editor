// The sums that a refused insert can show with the new row in them (`insert-formulas.ts`).
//
// A total can add its amounts one by one (`F2+F3`), with a range for a part of them
// (`F2+SUM(F3:F5)`), and with a factor (`F2*2+SUM(F3:F5)*2`). A new row next to such a part is in no
// reference, so the text with only its new row numbers leaves out the new amount and shows no error.
// This reader finds the parts, and it writes the same sum with the new row in it one time.
//
// It knows `+`, `*` and `/` (ECMA-376 Part 1, 18.17.2.2), parentheses, and `SUM` (18.17.7.306) over
// cells and ranges of one column (A1-style references, 18.17.2.3.1). A factor is a number other than
// 0, or a cell with `$` in both parts in another column, such as a rate. Each part must have the same
// factor, because the text does not show which one a new row needs. Any other text gives nothing.
// The caller then says that it is not certain. No formula is evaluated.
//
// Security: the text is attacker-controlled. The tokenizer caps the tokens and the nesting. This
// reader makes one pass, and no loop follows the rows that a reference names.

import { columnLetters } from '../store/cell-ref.ts';
import { sheetNameKey } from '../store/index.ts';
import {
  tokenizeFormula,
  type FormulaToken,
  type ReferenceToken,
} from '../store/formula/tokenizer.ts';
import { referenceWithRows } from '../store/structure/references.ts';

/** The most characters of a formula that the steps show whole. */
export const SHOWN = 60;

/** A cell or a range that a sum adds, with 0-based rows. */
export interface SumPart {
  readonly token: ReferenceToken;
  readonly low: number;
  readonly high: number;
  /** The place of the part with its own factor in the text, such as `F2*2`. */
  readonly start: number;
  readonly end: number;
  /** What joins it to the next part: `+`, or the separator of `SUM`. */
  readonly joint: string;
}

/** The parts of a sum over one column, from the top down. */
export interface PartSum {
  readonly parts: readonly SumPart[];
  /** The 0-based column of the amounts. */
  readonly col: number;
  /** The factor of each part, such as `*2`, or an empty text. */
  readonly factor: string;
}

type Found = Omit<SumPart, 'joint'> & { joint: string; factors: string[] };

/** A form that this reader does not know. */
class Unknown extends Error {}

const endOf = (token: FormulaToken) => token.start + token.text.length;
/** Whether a cell has `$` in both parts, so that a copy of the formula reads the same cell. */
const isFixed = ({ from }: ReferenceToken) => !!from.row?.absolute && !!from.col?.absolute;

class SumReader {
  readonly parts: Found[] = [];
  readonly rates: ReferenceToken[] = [];
  private readonly tokens: readonly FormulaToken[];
  private readonly isOwn: (token: ReferenceToken) => boolean;
  private k = 0;

  constructor(tokens: readonly FormulaToken[], isOwn: (token: ReferenceToken) => boolean) {
    this.tokens = tokens.filter((t) => t.kind !== 'space');
    this.isOwn = isOwn;
  }

  private get next(): FormulaToken | undefined {
    return this.tokens[this.k];
  }

  private takes(kind: FormulaToken['kind'], text?: string): FormulaToken | undefined {
    const token = this.next;
    if (token?.kind !== kind || (text !== undefined && token.text !== text)) return undefined;
    this.k += 1;
    return token;
  }

  read(): void {
    this.sum();
    if (this.next) throw new Unknown();
  }

  private sum(): void {
    this.takes('operator', '+');
    do this.term();
    while (this.takes('operator', '+'));
  }

  /** Amounts with their factors: `F2*2`, `2*F2`, `SUM(F3:F5)/4`. */
  private term(): void {
    const { parts } = this;
    const first = this.next;
    const from = parts.length;
    const rates = this.rates.length;
    const factors: string[] = [];
    let direct: ReferenceToken | undefined;
    for (let op = '*'; ;) {
      const before = parts.length;
      const token = this.operand();
      if (parts.length > before) {
        // A product of two amounts, or a division by one.
        if (before > from || op === '/') throw new Unknown();
      } else if (token?.kind === 'reference' && this.isAmount(token, before > from)) {
        if (op === '/') throw new Unknown();
        direct = token;
        const row = token.from.row!.index;
        parts.push({ token, low: row, high: row, start: 0, end: 0, joint: '+', factors: [] });
      } else factors.push(`${op}${this.factor(token)}`);
      const sign = this.takes('operator', '*') ?? this.takes('operator', '/');
      if (!sign) break;
      op = sign.text;
    }
    if (parts.length === from) throw new Unknown();
    for (const part of parts.slice(from)) part.factors.push(...factors);
    if (!direct) return;
    // `$F$2*$H$1` does not show which cell is the rate.
    if (this.rates.length > rates && isFixed(direct)) throw new Unknown();
    const own = parts.pop()!;
    parts.push({ ...own, start: first!.start, end: endOf(this.tokens[this.k - 1]!) });
  }

  /** Whether a cell is the amount of its term. `$H$1` is a rate when an amount is beside it. */
  private isAmount(token: ReferenceToken, hasAmount: boolean): boolean {
    if (hasAmount || token.shape !== 'cell' || !this.isOwn(token)) return false;
    // `$H$1*F2`: the amount comes later.
    const isFirst = this.next?.text === '*' && this.tokens[this.k + 1]?.kind !== 'number';
    return !(isFirst && isFixed(token));
  }

  private factor(token: FormulaToken | undefined): string {
    if (token?.kind === 'number') {
      const value = Number(token.text);
      if (!Number.isFinite(value) || value === 0) throw new Unknown();
      return String(value);
    }
    if (token?.kind !== 'reference' || token.shape !== 'cell') throw new Unknown();
    if (!isFixed(token)) throw new Unknown();
    this.rates.push(token);
    return token.text.toUpperCase();
  }

  /** One operand. The amounts of a group or of `SUM` go to `parts`. */
  private operand(): FormulaToken | undefined {
    const token = this.next;
    this.k += 1;
    if (token?.kind === 'open') {
      this.sum();
      if (!this.takes('close')) throw new Unknown();
      return undefined;
    }
    if (token?.kind !== 'function') return token;
    if (token.text.toUpperCase() !== 'SUM' || !this.takes('open')) throw new Unknown();
    let separator: FormulaToken | undefined;
    let between = ',';
    do {
      const from = this.parts.length;
      const start = this.next?.start;
      if (!this.range()) this.sum();
      const own = this.parts[from]!;
      const isWhole = own.start === start && own.end === endOf(this.tokens[this.k - 1]!);
      separator = this.takes('separator');
      // A part that is a whole argument takes another argument beside it. `SUM(F2+F3,F4)` takes `+`.
      between = separator?.text ?? between;
      if (isWhole) own.joint = between;
    } while (separator);
    if (!this.takes('close')) throw new Unknown();
    return undefined;
  }

  /** A range as a whole argument of `SUM`. In an operation, a range is not a sum of its cells. */
  private range(): boolean {
    const token = this.next;
    if (token?.kind !== 'reference' || token.shape !== 'range') return false;
    const after = this.tokens[this.k + 1]?.kind;
    if (!this.isOwn(token) || (after !== 'separator' && after !== 'close')) throw new Unknown();
    const { from, to } = token;
    if (from.col!.index !== to!.col!.index) throw new Unknown();
    const [low, high] = [from.row!.index, to!.row!.index].sort((a, b) => a - b);
    const [start, end] = [token.start, endOf(token)];
    this.k += 1;
    this.parts.push({ token, low: low!, high: high!, start, end, joint: ',', factors: [] });
    return true;
  }
}

/** The parts of a sum of amounts in one column of `sheet`, for a text on `host`, or undefined. */
export function partSum(text: string, host: string, sheet: string): PartSum | undefined {
  const read = tokenizeFormula(text);
  if (!read.ok) return undefined;
  const key = sheetNameKey(sheet);
  const reader = new SumReader(read.tokens, ({ sheet: prefix }) => {
    if (prefix && (prefix.book !== undefined || prefix.sheets.length !== 1)) return false;
    return sheetNameKey(prefix?.sheets[0] ?? host) === key;
  });
  try {
    reader.read();
  } catch (error) {
    if (!(error instanceof Unknown)) throw error;
    return undefined;
  }
  const parts = reader.parts.sort((a, b) => a.low - b.low);
  const col = parts[0]!.token.from.col!.index;
  const factorOf = (part: Found) => [...part.factors].sort().join('');
  const factor = factorOf(parts[0]!);
  const isSum = parts.every(
    (p, k) =>
      p.token.from.col!.index === col &&
      factorOf(p) === factor &&
      // A row that two parts add counts twice.
      (k === 0 || p.low > parts[k - 1]!.high)
  );
  const isRate = reader.rates.every((t) => t.from.col!.index !== col);
  return isSum && isRate ? { parts, col, factor } : undefined;
}

/**
 * The text of `sum` with the 0-based row `row` in it one time, or undefined when a part has that row.
 * A range next to the row gets one more row. Otherwise, the row is one more part with the same factor.
 */
export function sumWithRow(text: string, { parts }: PartSum, row: number): string | undefined {
  if (parts.some((p) => p.low <= row && p.high >= row)) return undefined;
  const put = (from: number, to: number, own: string) => text.slice(0, from) + own + text.slice(to);
  const after = parts.find((p) => p.low > row);
  const before = parts.filter((p) => p.high < row).at(-1);
  for (const part of [after, before]) {
    if (!part?.token.to || (part.low !== row + 1 && part.high !== row - 1)) continue;
    const { token, low, high } = part;
    const own = referenceWithRows(token, Math.min(low, row), Math.max(high, row));
    return put(token.start, endOf(token), own);
  }
  const part =
    (after && !after.token.to ? after : before && !before.token.to ? before : after) ?? before!;
  const { token, start, end, joint } = part;
  const { to: _to, ...cell } = token;
  const own =
    text.slice(start, token.start) +
    referenceWithRows(cell, row, row) +
    text.slice(endOf(token), end);
  return part === after ? put(start, start, own + joint) : put(end, end, joint + own);
}

/** The number of rows that a sum adds. */
export const rowsOf = ({ parts }: PartSum): number =>
  parts.reduce((count, { low, high }) => count + high - low + 1, 0);

/** The text of a sum of two or more rows with the row `row` in it one time, when it can show whole. */
export function withRow(
  text: string,
  host: string,
  sheet: string,
  row: number
): string | undefined {
  const sum = partSum(text, host, sheet);
  const full = sum && rowsOf(sum) > 1 ? sumWithRow(text, sum, row) : undefined;
  return full !== undefined && full.length <= SHOWN ? full : undefined;
}

/**
 * The sum of a list in one range from its header row, such as `SUM(F$1:F5)`, or undefined when `sum`
 * leaves out a record or adds another row. `SUM` ignores the text of the header (18.17.7.306).
 */
export function sumFromHeader(
  { parts, col, factor }: PartSum,
  [header, last]: readonly [number, number]
): string | undefined {
  let next = header + 1;
  for (const { low, high } of parts) {
    if (low !== next) return undefined;
    next = high + 1;
  }
  if (next !== last + 1) return undefined;
  const letters = columnLetters(col + 1);
  const prefix = parts[0]!.token.sheet?.raw ?? '';
  const text = `SUM(${prefix}${letters}$${header + 1}:${letters}${last + 1})${factor}`;
  return text.length > SHOWN ? undefined : text;
}
