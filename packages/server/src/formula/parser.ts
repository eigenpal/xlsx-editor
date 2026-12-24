/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The formula parser of design D2 (change `workbook-formulas`). It reads the text of `x:f`, a
// `CT_CellFormula` that extends `ST_Formula` (sml.xsd, ECMA-376 Part 1, 18.3.1.40), without its
// `=`. It builds an expression tree from the tokens of the bounded tokenizer of core
// (`tokenizeFormula`), with no second scan of the text. ECMA-376 Part 1, 18.17.2 defines
// constants (18.17.2.1), operators (18.17.2.2),
// cell references (18.17.2.3), function calls (18.17.2.4), and names (18.17.2.5). Operators of
// one precedence associate left to right, so `2^3^2` is 64, and unary minus binds tighter than
// `^`, so `-2^2` is 4.
//
// The reference operators bind tighter than every other operator, in the order of the table of
// 18.17.2.2 and of design D2: the range `:` first, then the union (`,` inside a group), then the
// intersection (a space). The measured record holds another order: `=SUM((A1:A3,B1:B3 B2:C2))`
// is 23 there, where this order gives 16 (`fixtures/calculated.json`, `UnionIntersection!E5`).
// The case file keeps that difference explicit (`scripts/fixtures/calc-cases.ts`).
//
// Function names, logical constants, and error constants compare in ASCII only. The tokenizer of
// core reads `TRUE`, `FALSE`, and the error constants with a case fold that maps some characters
// outside ASCII to ASCII letters (`FALſE`, `#DıV/0!`); the parser refuses such a token, and folds
// a function name in ASCII, so `ſum` never names `SUM`.
//
// Security (AGENTS.md, "Security"): the tokens come from file text. The tokenizer caps the text,
// the tokens, and the nesting. A chain of operators can still be as deep as the token count, so
// the parser never recurses: it keeps its operators, groups, and calls on one explicit stack and
// its operands on another (an operator-precedence parse). Each token makes at most one node, so
// the node count is at most the token count, and the work is linear in it. A reference node keeps
// the bounds of its token and never lists its cells. Each allocation reserves its units from a
// budget of `UNITS_PER_TOKEN` for each token first, so a size from the file, such as the cells of
// a range, is refused before anything is allocated. An array constant grows one item at a time
// and checks its row lengths as it reads. The work record of each parse counts each phase, also
// for a refused text. Text that the parser cannot read gives the reason `unreadable-formula`
// of design D7, with the problem and its offset.
//
// The tree is flat: `nodes` holds each node once, and a node refers to its operands by index. An
// operand always has a smaller index than the node that uses it, and the root is the last node,
// so a consumer can walk the tree in index order with no recursion.

import {
  checkFormulaGrammar,
  tokenizeFormula,
  type FormulaProblem,
  type FormulaToken,
  type ReferenceToken,
  type RefEnd,
  type SheetPrefix,
} from '@xlsx-editor.dev/core/store';

/** The prefix operators. 18.17.2.2 names `-`; the grammar check of core also reads `+`. */
export type PrefixOperator = '-' | '+';

/** The infix operators of 18.17.2.2 that take two values. */
export type ValueOperator =
  '^' | '*' | '/' | '+' | '-' | '&' | '=' | '<>' | '<' | '<=' | '>' | '>=';

/** One element of an array constant (18.17.2.1): a constant, never a reference or a call. */
export type ArrayItem =
  | { readonly kind: 'number'; readonly value: number }
  | { readonly kind: 'string'; readonly text: string }
  | { readonly kind: 'boolean'; readonly value: boolean }
  | { readonly kind: 'error'; readonly code: string };

/** One node of the tree. `start` is the offset of its token in the formula text. */
export type FormulaNode =
  /** A numerical constant, read as the nearest double (18.17.5.4). */
  | { readonly kind: 'number'; readonly value: number; readonly start: number }
  /** A string constant, without its quotes, with each doubled quote read as one (18.17.2.1). */
  | { readonly kind: 'string'; readonly text: string; readonly start: number }
  | { readonly kind: 'boolean'; readonly value: boolean; readonly start: number }
  /**
   * An error constant in upper case (18.17.3), `#NUM!` for a literal out of range, or a
   * sheet-qualified `#REF!` with its sheet prefix.
   */
  | {
      readonly kind: 'error';
      readonly code: string;
      readonly sheet?: SheetPrefix;
      readonly start: number;
    }
  /** A cell, range, whole-column, or whole-row reference (18.17.2.3), as the tokenizer read it. */
  | {
      readonly kind: 'reference';
      readonly shape: ReferenceToken['shape'];
      readonly from: RefEnd;
      readonly to?: RefEnd;
      readonly sheet?: SheetPrefix;
      readonly start: number;
    }
  /** A name (18.17.2.5), as written, without its sheet prefix. */
  | {
      readonly kind: 'name';
      readonly name: string;
      readonly sheet?: SheetPrefix;
      readonly start: number;
    }
  /** A structured reference, as written. `formula-engine/structured.ts` gives it its cells. */
  | { readonly kind: 'structured'; readonly text: string; readonly start: number }
  /** An array constant of `rows` by `cols` items, row by row (18.17.2.1). */
  | {
      readonly kind: 'array';
      readonly rows: number;
      readonly cols: number;
      readonly items: readonly ArrayItem[];
      readonly start: number;
    }
  /**
   * A function call (18.17.2.4). `name` is the name to look up, in upper case: a `_xlfn.` prefix
   * is removed, and an `ECMA.` or `ISO.` prefix stays, because it names another predefined
   * function. An empty argument is `null`.
   */
  | {
      readonly kind: 'call';
      readonly name: string;
      readonly written: string;
      readonly args: readonly (number | null)[];
      /** Number of definition arguments before an immediate invocation. */
      readonly definition?: number;
      /**
       * The index of the first empty argument, or -1: the parser records it as it reads the
       * arguments, so a check of a call reads no argument list.
       */
      readonly omitted: number;
      readonly start: number;
    }
  | {
      readonly kind: 'prefix';
      readonly op: PrefixOperator;
      readonly operand: number;
      readonly start: number;
    }
  /** The postfix `%`, which divides its operand by 100. */
  | { readonly kind: 'percent'; readonly operand: number; readonly start: number }
  | {
      readonly kind: 'binary';
      readonly op: ValueOperator;
      readonly left: number;
      readonly right: number;
      readonly start: number;
    }
  /** The reference operators of 18.17.2.2: the range `:`, the intersection, and the union. */
  | {
      readonly kind: 'range' | 'intersect' | 'union';
      readonly left: number;
      readonly right: number;
      readonly start: number;
    };

/** The tree of one formula. */
export interface FormulaTree {
  readonly nodes: readonly FormulaNode[];
  readonly root: number;
}

/** Why the parser cannot read the tokens: a problem of the tokenizer or the grammar check, or its own. */
export type ParseProblem =
  | FormulaProblem
  /** An array constant with an item that is not a constant, or with rows of unequal length. */
  | 'bad-array'
  /** A reservation past the budget of the parse, refused before it allocated anything. */
  | 'over-budget';

/**
 * The work of one parse, for the work check `formula.parse`: each phase, up to the point where
 * it stopped, also when it refused the text. The counts are records of the work done, never
 * estimates.
 */
export interface ParseWork {
  /** The length of the text, which the tokenizer checks against `MAX_FORMULA_LENGTH` first. */
  readonly codeUnits: number;
  /** The code units of the validity pass of the tokenizer: the text, up to its first invalid one. */
  readonly validated: number;
  /** The tokenizer's problem offset or the end of the text. A problem can start before the last read. */
  readonly scanned: number;
  /**
   * The tokens that the tokenizer gave, or null on refusal. Core supplies no token count
   * on refusal. Its problem offset cannot establish one.
   */
  readonly tokens: number | null;
  /**
   * The tokens that the grammar check of core read: the extent of its reads of the token list,
   * a look-ahead past its problem and the spaces before the end of the text included. Its
   * problem offset is a diagnostic only, and can come before the last token that it read.
   */
  readonly grammarTokens: number;
  /** The tokens that the parse read, up to and with the token where it stopped. */
  readonly parseTokens: number;
  readonly nodes: number;
  readonly arrayItems: number;
  /** The arguments of calls, each empty argument included. */
  readonly callArgs: number;
  readonly maxOperators: number;
  readonly maxOperands: number;
  /** The deepest nesting of groups, calls, and array constants at one time. */
  readonly maxNesting: number;
  /**
   * The units reserved before an allocation: one for each node, each stack entry, each array
   * item, and each argument.
   */
  readonly reserved: number;
  /** The most units that the parse may reserve: `UNITS_PER_TOKEN` for each token. */
  readonly budget: number;
  /** The size of a reservation that the budget refused before allocation, or 0. */
  readonly refused: number;
}

export type ParseResult =
  | { readonly ok: true; readonly tree: FormulaTree; readonly work: ParseWork }
  | {
      readonly ok: false;
      /** The reason of design D7. */
      readonly reason: 'unreadable-formula';
      readonly problem: ParseProblem;
      /** The offset in the formula text where the parse stopped. */
      readonly at: number;
      readonly work: ParseWork;
    };

/**
 * The units that one token can need: a node, an operand entry, an operator entry, and an array
 * item or an argument. So the memory of a parse is linear in its token count.
 */
export const UNITS_PER_TOKEN = 4;

/**
 * The allocation budget of one parse. Each allocation reserves its units first; a reservation
 * past the limit, or of a size that is not a whole number, is refused before anything is
 * allocated. A size from the file, such as the cells of a range, never reaches an allocation
 * past this check.
 */
export class ParseBudget {
  reserved = 0;
  refused = 0;
  constructor(readonly limit: number) {}

  reserve(units: number): boolean {
    if (!Number.isSafeInteger(units) || units < 0 || units > this.limit - this.reserved) {
      this.refused = units;
      return false;
    }
    this.reserved += units;
    return true;
  }
}

/** Thrown inside a parse when its budget refuses a reservation, and caught by `parseFormula`. */
const OVER_BUDGET = Symbol('over-budget');

/**
 * The precedence of each operator, from the table of 18.17.2.2 and design D2: a higher number
 * binds tighter. Each infix operator associates left to right.
 */
const COMPARE = 1;
const JOIN = 2;
const ADD = 3;
const MULTIPLY = 4;
const POWER = 5;
const PERCENT = 6;
const PREFIX = 7;
const INTERSECT = 8;
const UNION = 9;
const RANGE = 10;

const INFIX: ReadonlyMap<string, number> = new Map([
  ['=', COMPARE],
  ['<>', COMPARE],
  ['<', COMPARE],
  ['<=', COMPARE],
  ['>', COMPARE],
  ['>=', COMPARE],
  ['&', JOIN],
  ['+', ADD],
  ['-', ADD],
  ['*', MULTIPLY],
  ['/', MULTIPLY],
  ['^', POWER],
]);

const LEVEL = { union: UNION, intersect: INTERSECT, range: RANGE } as const;

/** A call waiting for its `)`: its arguments so far. */
interface CallFrame {
  readonly kind: 'call';
  readonly name: string;
  readonly written: string;
  readonly args: (number | null)[];
  definition?: number;
  /** The index of the first empty argument, or -1. */
  omitted: number;
  readonly start: number;
}

/** An entry of the operator stack: an operator waiting for its operands, a group, or a call. */
type Pending =
  | { readonly kind: 'prefix'; readonly op: PrefixOperator; readonly start: number }
  | { readonly kind: 'binary'; readonly op: ValueOperator; readonly start: number }
  | { readonly kind: 'range' | 'intersect' | 'union'; readonly start: number }
  | { readonly kind: 'group'; readonly start: number }
  | CallFrame;

function precedence(p: Pending): number {
  switch (p.kind) {
    case 'prefix':
      return PREFIX;
    case 'binary':
      return INFIX.get(p.op)!;
    case 'range':
    case 'intersect':
    case 'union':
      return LEVEL[p.kind];
    default:
      return 0;
  }
}

/** The largest double, 2^1024 - 2^971 (18.17.5.2), as an exact integer. */
const MAX_DOUBLE = 2n ** 1024n - 2n ** 971n;

/**
 * Whether the decimal of a number token is larger than the largest double. The conversion rounds
 * a decimal a little above it down to it, and 18.17.5.4 compares the raw value before rounding,
 * so the exact comparison runs when the conversion gives the largest double. Then the value is
 * near 1.8E+308, so the powers of ten below stay as small as the text.
 */
function aboveMaxDouble(text: string): boolean {
  const e = Math.max(text.indexOf('e'), text.indexOf('E'));
  const mantissa = e < 0 ? text : text.slice(0, e);
  const dot = mantissa.indexOf('.');
  const whole = dot < 0 ? mantissa : mantissa.slice(0, dot);
  const fraction = dot < 0 ? '' : mantissa.slice(dot + 1);
  let start = 0;
  const all = whole + fraction;
  while (start < all.length && all.charCodeAt(start) === 48) start += 1;
  if (start === all.length) return false;
  const digits = BigInt(all.slice(start));
  // The value is digits x 10^scale.
  const scale = (e < 0 ? 0 : Number(text.slice(e + 1))) - fraction.length;
  if (!Number.isSafeInteger(scale)) return scale > 0;
  return scale >= 0
    ? digits * 10n ** BigInt(scale) > MAX_DOUBLE
    : digits > MAX_DOUBLE * 10n ** BigInt(-scale);
}

/**
 * The value of a numerical constant (18.17.2.1): the double nearest to it, with a tie to the even
 * double. 18.17.5.4 picks the smaller magnitude at a tie; the measured record holds the even
 * double for its halfway case (`fixtures/calculated.json`, `Doubles!A4`, design D3). A value
 * larger than the largest double, before rounding, is the error `#NUM!` (18.17.5.4, step 4).
 */
function numberValue(text: string): ArrayItem {
  const value = Number(text);
  if (!Number.isFinite(value) || (value === Number.MAX_VALUE && aboveMaxDouble(text)))
    return { kind: 'error', code: '#NUM!' };
  return { kind: 'number', value };
}

/** The text of a string token: without its quotes, each `""` read as `"`. */
const stringText = (token: string): string => token.slice(1, -1).replaceAll('""', '"');

/** Whether text holds ASCII code units only. */
function isAscii(text: string): boolean {
  for (let i = 0; i < text.length; i += 1) if (text.charCodeAt(i) > 127) return false;
  return true;
}

/**
 * Text in ASCII upper case: only `a` to `z` change. A function name, a logical constant, and an
 * error constant compare in ASCII, so a character outside ASCII never folds into an ASCII letter
 * (`ſum` stays `ſUM`, never `SUM`).
 */
function asciiUpper(text: string): string {
  let out = '';
  for (let i = 0; i < text.length; i += 1) {
    const c = text.charCodeAt(i);
    out += c >= 97 && c <= 122 ? String.fromCharCode(c - 32) : text[i];
  }
  return out;
}

const XLFN = '_XLFN.';

/**
 * The function name to look up: in ASCII upper case, without a `_xlfn.` prefix (design D2), or
 * undefined for a prefix with no name after it.
 */
function functionName(written: string): string | undefined {
  const upper = asciiUpper(written);
  if (!upper.startsWith(XLFN)) return upper;
  return upper.length > XLFN.length ? upper.slice(XLFN.length) : undefined;
}

/**
 * The problem of a token whose kind the tokenizer of core decided with a case fold outside ASCII:
 * a logical constant or an error constant that holds a character outside ASCII (`FALſE`,
 * `#DıV/0!`) is no such constant, and a `_xlfn.` prefix with no name is no function.
 */
function aliasProblem(token: FormulaToken): ParseProblem | undefined {
  if (token.kind === 'boolean' && !isAscii(token.text)) return 'bad-name';
  if (token.kind === 'error') {
    const code = token.text.slice(token.sheet?.raw.length ?? 0);
    // Of the errors in 18.17.3, only a broken reference can follow a sheet prefix.
    if (!isAscii(code) || (token.sheet && asciiUpper(code) !== '#REF!')) return 'bad-error';
  }
  if (token.kind === 'function' && functionName(token.text) === undefined) return 'bad-name';
  return undefined;
}

/** A scalar constant token as an array item or a node value, or undefined for another token. */
function constant(token: FormulaToken): ArrayItem | undefined {
  switch (token.kind) {
    case 'number':
      return numberValue(token.text);
    case 'string':
      return { kind: 'string', text: stringText(token.text) };
    case 'boolean':
      return { kind: 'boolean', value: asciiUpper(token.text) === 'TRUE' };
    case 'error':
      return token.sheet ? undefined : { kind: 'error', code: asciiUpper(token.text) };
    default:
      return undefined;
  }
}

/** The tokenizer phase of a parse: the text that it checked and read, and its tokens. */
interface TextWork {
  readonly codeUnits: number;
  readonly validated: number;
  readonly scanned: number;
  readonly tokens: number | null;
}

class Parse {
  readonly nodes: FormulaNode[] = [];
  readonly operands: number[] = [];
  readonly operators: Pending[] = [];
  /** The positions in `operators` of the open groups and calls, innermost last. */
  readonly frames: number[] = [];
  readonly budget: ParseBudget;
  parseTokens = 0;
  arrayItems = 0;
  callArgs = 0;
  maxOperators = 0;
  maxOperands = 0;
  maxNesting = 0;

  constructor(
    readonly text: TextWork,
    readonly grammarTokens: number,
    tokenCount: number
  ) {
    this.budget = new ParseBudget(UNITS_PER_TOKEN * tokenCount);
  }

  /** Reserve one unit before an allocation, or stop the parse. */
  take(): void {
    if (!this.budget.reserve(1)) throw OVER_BUDGET;
  }

  push(node: FormulaNode): void {
    this.take();
    this.take();
    this.nodes.push(node);
    this.operands.push(this.nodes.length - 1);
    if (this.operands.length > this.maxOperands) this.maxOperands = this.operands.length;
  }

  open(pending: Pending): void {
    this.take();
    if (pending.kind === 'group' || pending.kind === 'call') {
      // A group or a call is two stack entries: its operator and its frame position.
      this.take();
      this.frames.push(this.operators.length);
      this.nest(this.frames.length);
    }
    this.operators.push(pending);
    if (this.operators.length > this.maxOperators) this.maxOperators = this.operators.length;
  }

  nest(depth: number): void {
    if (depth > this.maxNesting) this.maxNesting = depth;
  }

  arg(frame: CallFrame, value: number | null): void {
    this.take();
    if (value === null && frame.omitted < 0) frame.omitted = frame.args.length;
    frame.args.push(value);
    this.callArgs += 1;
  }

  item(items: ArrayItem[], value: ArrayItem): void {
    this.take();
    items.push(value);
    this.arrayItems += 1;
  }

  /** Apply the operator on top of the stack to its operands. */
  reduce(): void {
    const top = this.operators.pop()!;
    if (top.kind === 'prefix') {
      const operand = this.operands.pop()!;
      this.push({ kind: 'prefix', op: top.op, operand, start: top.start });
      return;
    }
    const right = this.operands.pop()!;
    const left = this.operands.pop()!;
    if (top.kind === 'binary')
      this.push({ kind: 'binary', op: top.op, left, right, start: top.start });
    else if (top.kind === 'range' || top.kind === 'intersect' || top.kind === 'union')
      this.push({ kind: top.kind, left, right, start: top.start });
  }

  /** Apply each operator on top of the stack that binds at least as tightly as `level`. */
  reduceTo(level: number): void {
    for (;;) {
      const top = this.operators[this.operators.length - 1];
      if (!top || top.kind === 'group' || top.kind === 'call' || precedence(top) < level) return;
      this.reduce();
    }
  }

  /** The innermost open group or call. */
  frame(): Pending | undefined {
    const at = this.frames[this.frames.length - 1];
    return at === undefined ? undefined : this.operators[at];
  }

  /** Pop the innermost group or call, which must be on top of the operator stack. */
  popFrame(): Pending | undefined {
    if (this.frames[this.frames.length - 1] !== this.operators.length - 1) return undefined;
    this.frames.pop();
    return this.operators.pop();
  }

  get work(): ParseWork {
    return {
      ...this.text,
      grammarTokens: this.grammarTokens,
      parseTokens: this.parseTokens,
      nodes: this.nodes.length,
      arrayItems: this.arrayItems,
      callArgs: this.callArgs,
      maxOperators: this.maxOperators,
      maxOperands: this.maxOperands,
      maxNesting: this.maxNesting,
      reserved: this.budget.reserved,
      budget: this.budget.limit,
      refused: this.budget.refused,
    };
  }
}

/** Whether a token starts an operand. */
const startsOperand = (token: FormulaToken): boolean =>
  token.kind === 'number' ||
  token.kind === 'string' ||
  token.kind === 'boolean' ||
  token.kind === 'error' ||
  token.kind === 'reference' ||
  token.kind === 'name' ||
  token.kind === 'structured' ||
  token.kind === 'function' ||
  token.kind === 'open' ||
  token.kind === 'arrayOpen';

/**
 * Read the array constant that opens at `tokens[from]`: constants, each number with an optional
 * `-` (18.17.2.1), `,` between columns, and `;` between rows of equal length. Each item is
 * reserved before it is kept. Returns the node and the index of its `}`, or the problem.
 */
function readArray(
  p: Parse,
  tokens: readonly FormulaToken[],
  from: number
): { node: FormulaNode; end: number } | { problem: ParseProblem; at: number } {
  p.nest(p.frames.length + 1);
  const items: ArrayItem[] = [];
  let cols = 0;
  let inRow = 0;
  let negative = false;
  let expectItem = true;
  for (let i = from + 1; i < tokens.length; i += 1) {
    const token = tokens[i]!;
    p.parseTokens += 1;
    if (token.kind === 'space') continue;
    const bad = { problem: aliasProblem(token) ?? ('bad-array' as const), at: token.start };
    if (expectItem) {
      if (token.kind === 'operator' && token.text === '-' && !negative) {
        negative = true;
        continue;
      }
      // A sign applies to a number token only. A number past the largest double stays #NUM!.
      if (negative && token.kind !== 'number') return bad;
      const item = aliasProblem(token) ? undefined : constant(token);
      if (!item) return bad;
      p.item(
        items,
        negative && item.kind === 'number' ? { kind: 'number', value: -item.value } : item
      );
      negative = false;
      inRow += 1;
      expectItem = false;
      continue;
    }
    if (token.kind === 'separator' && token.text === ',') {
      expectItem = true;
      continue;
    }
    if (token.kind === 'separator' || token.kind === 'arrayClose') {
      // The end of a row: every row has the length of the first one.
      if (cols === 0) cols = inRow;
      else if (inRow !== cols) return bad;
      inRow = 0;
      if (token.kind === 'arrayClose')
        return {
          node: {
            kind: 'array',
            rows: items.length / cols,
            cols,
            items,
            start: tokens[from]!.start,
          },
          end: i,
        };
      expectItem = true;
      continue;
    }
    return bad;
  }
  return { problem: 'unbalanced', at: tokens[from]!.start };
}

/**
 * The grammar check of core, and the extent of the token list that it read. The check stops at
 * its first problem, but it can read past the token of that problem: the operand after `:`
 * past spaces, and the spaces before the end of the text when the last operand is missing.
 */
function checkedGrammar(tokens: readonly FormulaToken[]): {
  readonly problem: ReturnType<typeof checkFormulaGrammar>;
  readonly read: number;
} {
  let read = 0;
  // A read-only view of the token list: each index that the check reads raises the extent. The
  // check reads by index and `length` only, so the view changes no result.
  const view = new Proxy(tokens, {
    get(target, key, receiver) {
      if (typeof key === 'string' && key.length > 0 && key.length <= 5) {
        const c = key.charCodeAt(0);
        if (c >= 48 && c <= 57) {
          const index = Number(key);
          if (Number.isInteger(index) && index >= read) read = Math.min(index + 1, target.length);
        }
      }
      return Reflect.get(target, key, receiver);
    },
  });
  const problem = checkFormulaGrammar(view);
  return { problem, read };
}

/** The text that a token list covers, for a parse of tokens without their text. */
function tokenText(tokens: readonly FormulaToken[]): TextWork {
  const last = tokens[tokens.length - 1];
  const end = last ? last.start + last.text.length : 0;
  return { codeUnits: end, validated: end, scanned: end, tokens: tokens.length };
}

function parseTokens(tokens: readonly FormulaToken[], text: TextWork): ParseResult {
  const { problem: grammar, read } = checkedGrammar(tokens);
  const p = new Parse(text, read, tokens.length);
  const fail = (problem: ParseProblem, at: number): ParseResult => ({
    ok: false,
    reason: 'unreadable-formula',
    problem,
    at,
    work: p.work,
  });
  if (grammar) return fail(grammar.problem, grammar.at);
  let at = 0;
  try {
    let expectOperand = true;
    /** The last token that is not a space. */
    let prev: FormulaToken | undefined;
    /** A function name was read: the next `(` opens its call. */
    let call: CallFrame | undefined;
    for (let i = 0; i < tokens.length; i += 1) {
      const token = tokens[i]!;
      p.parseTokens += 1;
      if (token.kind === 'space') continue;
      at = token.start;
      const alias = aliasProblem(token);
      if (alias) return fail(alias, at);
      // A field call binds its receiver before any pending arithmetic.
      // Record the receiver as argument zero. Its reference and source
      // position survive template binding (ECMA-376 Part 1, 18.17.2.3).
      if (!expectOperand && token.kind === 'function' && token.text.startsWith('.')) {
        const receiver = p.operands.pop();
        if (receiver === undefined) return fail('missing-operand', at);
        call = {
          kind: 'call',
          name: asciiUpper(token.text),
          written: token.text,
          args: [],
          omitted: -1,
          start: at,
        };
        p.arg(call, receiver);
        expectOperand = true;
        prev = token;
        continue;
      }
      if (!expectOperand && startsOperand(token)) {
        // Two operands with a space between them: the grammar check accepted them as the
        // intersection operator between two references.
        p.reduceTo(INTERSECT);
        // The tokenizer groups consecutive spaces in one token (18.17.2.2).
        p.open({ kind: 'intersect', start: tokens[i - 1]!.start });
        expectOperand = true;
      }
      if (expectOperand) {
        const value = constant(token);
        if (value) {
          p.push({ ...value, start: at });
          expectOperand = false;
        } else if (token.kind === 'error') {
          const code = asciiUpper(token.text.slice(token.sheet!.raw.length));
          p.push({ kind: 'error', code, sheet: token.sheet!, start: at });
          expectOperand = false;
        } else if (token.kind === 'reference') {
          const { shape, from, to, sheet } = token;
          p.push({
            kind: 'reference',
            shape,
            from,
            ...(to ? { to } : {}),
            ...(sheet ? { sheet } : {}),
            start: at,
          });
          expectOperand = false;
        } else if (token.kind === 'name') {
          const name = token.sheet ? token.text.slice(token.sheet.raw.length) : token.text;
          p.push({ kind: 'name', name, ...(token.sheet ? { sheet: token.sheet } : {}), start: at });
          expectOperand = false;
        } else if (token.kind === 'structured') {
          p.push({ kind: 'structured', text: token.text, start: at });
          expectOperand = false;
        } else if (token.kind === 'arrayOpen') {
          const array = readArray(p, tokens, i);
          if ('problem' in array) return fail(array.problem, array.at);
          i = array.end;
          p.push(array.node);
          expectOperand = false;
        } else if (token.kind === 'function') {
          const name = functionName(token.text)!;
          if (name.startsWith('.')) return fail('bad-name', at);
          call = { kind: 'call', name, written: token.text, args: [], omitted: -1, start: at };
        } else if (token.kind === 'open') {
          p.open(call ?? { kind: 'group', start: at });
          call = undefined;
        } else if (token.kind === 'operator' && (token.text === '-' || token.text === '+')) {
          p.open({ kind: 'prefix', op: token.text, start: at });
        } else if (token.kind === 'separator' && p.frame()?.kind === 'call') {
          // An empty argument: `IF(A1,,1)` or `F(,1)`.
          p.arg(p.frame() as CallFrame, null);
        } else if (token.kind === 'close' && p.frame()?.kind === 'call') {
          // `F()` has no argument; `F(1,)` ends with an empty one.
          const frame = p.popFrame() as CallFrame;
          if (prev?.kind === 'separator') p.arg(frame, null);
          const { name, written, args, omitted, start, definition } = frame;
          p.push({
            kind: 'call',
            name,
            written,
            args,
            omitted,
            start,
            ...(definition === undefined ? {} : { definition }),
          });
          expectOperand = false;
        } else return fail('missing-operand', at);
        prev = token;
        continue;
      }
      if (token.kind === 'operator' && token.text === '%') {
        // The postfix operator applies at once, after each tighter operator.
        p.reduceTo(PERCENT + 1);
        p.push({ kind: 'percent', operand: p.operands.pop()!, start: at });
      } else if (token.kind === 'operator' && token.text === ':') {
        // The range operator between operands that are not one reference token (`Rate:B2`).
        p.reduceTo(RANGE);
        p.open({ kind: 'range', start: at });
        expectOperand = true;
      } else if (token.kind === 'operator' && INFIX.has(token.text)) {
        p.reduceTo(INFIX.get(token.text)!);
        p.open({ kind: 'binary', op: token.text as ValueOperator, start: at });
        expectOperand = true;
      } else if (token.kind === 'separator') {
        const frame = p.frame();
        if (frame?.kind === 'call') {
          p.reduceTo(1);
          p.arg(frame, p.operands.pop()!);
        } else if (frame?.kind === 'group') {
          p.reduceTo(UNION);
          p.open({ kind: 'union', start: at });
        } else return fail('misplaced-separator', at);
        expectOperand = true;
      } else if (token.kind === 'close') {
        p.reduceTo(1);
        const frame = p.popFrame();
        if (frame?.kind === 'call') {
          p.arg(frame, p.operands.pop()!);
          // Core checks adjacency. Keep both lists on one node with the
          // original offsets. The second list can be empty or omit inputs.
          if (
            frame.name === 'LAMBDA' &&
            frame.definition === undefined &&
            tokens[i + 1]?.kind === 'open'
          ) {
            frame.definition = frame.args.length;
            call = frame;
            expectOperand = true;
            prev = token;
            continue;
          }
          const { name, written, args, omitted, start, definition } = frame;
          p.push({
            kind: 'call',
            name,
            written,
            args,
            omitted,
            start,
            ...(definition === undefined ? {} : { definition }),
          });
        } else if (frame?.kind !== 'group') return fail('unbalanced', at);
      } else return fail('missing-operator', at);
      prev = token;
    }
    if (expectOperand) return fail('missing-operand', tokens[tokens.length - 1]?.start ?? 0);
    p.reduceTo(1);
  } catch (error) {
    if (error === OVER_BUDGET) return fail('over-budget', at);
    throw error;
  }
  if (p.operators.length > 0 || p.operands.length !== 1)
    return fail('unbalanced', p.operators[p.operators.length - 1]?.start ?? 0);
  return { ok: true, tree: { nodes: p.nodes, root: p.operands[0]! }, work: p.work };
}

/**
 * Build the tree of a formula from the tokens of `tokenizeFormula`. The tokens must first pass
 * the grammar check of core (`checkFormulaGrammar`): an operator with no operand, two operands
 * with no operator, or a misplaced separator gives `unreadable-formula`. A space between two
 * operands is the intersection operator, as that check decides. Never throws.
 */
export function parseFormula(tokens: readonly FormulaToken[]): ParseResult {
  return parseTokens(tokens, tokenText(tokens));
}

/** The operands of a node, left to right, as node indexes. Each is smaller than the node's own. */
export function operandsOf(node: FormulaNode): readonly number[] {
  switch (node.kind) {
    case 'prefix':
    case 'percent':
      return [node.operand];
    case 'binary':
    case 'range':
    case 'intersect':
    case 'union':
      return [node.left, node.right];
    case 'call':
      return node.args.filter((arg): arg is number => arg !== null);
    default:
      return [];
  }
}

/**
 * Tokenize and parse formula text without its leading `=`: the text of `x:f`, a `CT_CellFormula`
 * that extends `ST_Formula` (sml.xsd, ECMA-376 Part 1, 18.3.1.40). Never throws. The work of a
 * refused text records what the tokenizer checked: the length against `MAX_FORMULA_LENGTH`, the
 * validity pass up to its first invalid code unit, and the offset where it stopped.
 */
export function parseFormulaText(text: string): ParseResult {
  const read = tokenizeFormula(text);
  if (read.ok)
    return parseTokens(read.tokens, {
      codeUnits: text.length,
      validated: text.length,
      scanned: text.length,
      tokens: read.tokens.length,
    });
  const validated =
    read.problem === 'too-long'
      ? 0
      : read.problem === 'invalid-character'
        ? read.at + 1
        : text.length;
  return {
    ok: false,
    reason: 'unreadable-formula',
    problem: read.problem,
    at: read.at,
    work: {
      codeUnits: text.length,
      validated,
      scanned: read.problem === 'too-long' || read.problem === 'invalid-character' ? 0 : read.at,
      tokens: null,
      grammarTokens: 0,
      parseTokens: 0,
      nodes: 0,
      arrayItems: 0,
      callArgs: 0,
      maxOperators: 0,
      maxOperands: 0,
      maxNesting: 0,
      reserved: 0,
      budget: 0,
      refused: 0,
    },
  };
}
