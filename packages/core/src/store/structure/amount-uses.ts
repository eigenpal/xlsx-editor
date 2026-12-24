// What a formula does with the amounts of each range that it names (`record-lost.ts`).
//
// Two formulas can name the same range and take different amounts from it. `SUM(C2:C5)`
// (ECMA-376 Part 1, 18.17.7.306) adds each one. `SUMIF(A2:A5,A5,C2:C5)` (18.17.7.307) adds only the
// ones whose key is the key in A5, and `C3/SUM(C2:C5)` divides by them. So a reference to an amount
// does not show that the formula holds it. This reader gives three facts:
//
// - Whether a reference is an amount at all. The key ranges and the criteria of `SUMIF` and `SUMIFS`
//   (18.17.7.308), a divisor, a tested value and the list of a rank (18.17.7.269) are none.
// - Whether the formula adds each amount of it in full, and with which sign (`sure`). That is known
//   through `+`, `-`, `SUM`, a rounding, and an `IF` that gives a text for a blank record.
// - Which records a copy of the formula takes (`rule`), so that a column with one formula in each
//   record can be compared record by record.
//
// It reads the text only and evaluates no formula. A form that it does not know is `unclear`, and
// the store then refuses the edit.
//
// Security: the text is attacker-controlled. The tokenizer caps the tokens and the nesting. The parse
// is one pass with no backtracking, and each node keeps its facts, so the work is linear.

import { MAX_ROWS } from '../cell-ref.ts';
import { tokenizeFormula, type FormulaToken, type ReferenceToken } from '../formula/tokenizer.ts';
import { oneRow, recordReads, type Host, type RecordRead } from './record-cells.ts';
import { pointsIntoSheet, readOf, type ReferenceContext } from './references.ts';

/** One reference of a formula into the edited sheet. */
export interface AmountUse {
  readonly read: RecordRead;
  /** The result can hold amounts of these cells. */
  readonly amount: boolean;
  /** 1 or -1 when the formula adds or subtracts what it takes, with no other factor. */
  readonly sign?: 1 | -1;
  /** The result holds each amount of these cells in full, with `sign`. */
  readonly sure: boolean;
  /** A record gives an amount only when it has the value of the formula's record in these columns. */
  readonly keys?: readonly number[];
  /** `keys` holds each condition, so a record with the same values in them surely gives its amount. */
  readonly byKeys?: true;
}

/**
 * Which amounts a copy of the formula in another record takes from its ranges:
 *
 * - `all`: each one. `same`: the ones that a condition selects, which is the same in each record.
 * - `own`: the ones whose key is the key of the record, so a record takes its own amount.
 * - `unclear`: the text does not show it.
 */
export type CopyRule = 'all' | 'same' | 'own' | 'unclear';
const RULES: readonly CopyRule[] = ['all', 'same', 'own', 'unclear'];
export const strictest = (a: CopyRule, b: CopyRule): CopyRule =>
  RULES[Math.max(RULES.indexOf(a), RULES.indexOf(b))]!;

/** What one formula text does with the edited sheet. */
export interface FormulaUses {
  readonly uses: readonly AmountUse[];
  readonly rule: CopyRule;
  /** The columns that must hold a value in its record: C in `IF(C3="","",SUM(C$1:C3))`. */
  readonly needs: readonly number[];
  /** The text with each relative row as a distance to its cell. A filled column repeats it. */
  readonly shape: string;
  /** The text with the rows of its ranges as they are, for a column that repeats `C2:C5`. */
  readonly ranges: string;
}

/** The functions that count the cells of a range or find a place in it. They take no amount. */
const NO_AMOUNT = new Set([
  ...['COLUMN', 'COLUMNS', 'COUNT', 'COUNTA', 'COUNTBLANK', 'COUNTIF', 'COUNTIFS', 'MATCH'],
  ...['PERCENTRANK', 'RANK', 'RANK.AVG', 'RANK.EQ', 'ROW', 'ROWS'],
]);
/** The functions that give their first argument, or almost: a rounded sum still holds its amounts. */
const PASSES = new Set(['IFERROR', 'ROUND', 'ROUNDDOWN', 'ROUNDUP']);
/** `RANGE, CRITERION, AMOUNTS`, and whether the function adds the amounts. */
const ONE_KEY = new Map([
  ['SUMIF', true],
  ['AVERAGEIF', false],
]);
/** `AMOUNTS, RANGE, CRITERION, RANGE, CRITERION, ...` */
const MORE_KEYS = new Map([
  ['SUMIFS', true],
  ['AVERAGEIFS', false],
  ['MAXIFS', false],
  ['MINIFS', false],
]);
/**
 * The functions that use each value of their ranges. Each other function, such as `INDEX` or
 * `VLOOKUP`, can take one amount of a range, and its copy in the next record another one.
 */
const USES_ALL = new Set([
  ...['ABS', 'AGGREGATE', 'AVERAGE', 'AVERAGEA', 'CEILING', 'DEVSQ', 'FLOOR', 'GEOMEAN', 'HARMEAN'],
  ...['INT', 'MAX', 'MAXA', 'MEDIAN', 'MIN', 'MINA', 'MROUND', 'PRODUCT', 'STDEV', 'STDEVP'],
  ...['SUBTOTAL', 'SUMPRODUCT', 'SUMSQ', 'TRUNC', 'VAR', 'VARP'],
]);

/** The infix operators from the lowest precedence. The parser reads `:` with its references. */
const PRECEDENCE = new Map(
  [['=', '<>', '<', '<=', '>', '>='], ['&'], ['+', '-'], ['*', '/'], ['^']].flatMap((ops, k) =>
    ops.map((op) => [op, k + 1] as const)
  )
);
const COMPARISON = 1;
const PREFIX = 7;

interface Facts {
  /** Each reference has a `$` row, or there is none: the same value in each record. */
  readonly same: boolean;
  /** It names a range of more than one row of the edited sheet. */
  readonly list: boolean;
}
type Node = Facts &
  (
    | { readonly kind: 'read'; readonly read: RecordRead }
    | { readonly kind: 'text'; readonly text: string }
    | { readonly kind: 'value' | 'none' }
    | { readonly kind: 'infix'; readonly op: string; readonly a: Node; readonly b: Node }
    | { readonly kind: 'minus' | 'percent'; readonly a: Node }
    | { readonly kind: 'call'; readonly name: string; readonly args: readonly Node[] }
  );

const PLAIN: Facts = { same: true, list: false };
const factsOf = (nodes: readonly Node[]): Facts => ({
  same: nodes.every((n) => n.same),
  list: nodes.some((n) => n.list),
});

/** A form that the parser does not know. The formula is then `unclear`. */
class Unknown extends Error {}

/** One pass over the tokens of a formula, by the operators of 18.17.2.2. */
class Parser {
  /** The place in `at`, the positions of the tokens that are no space. */
  private k = 0;
  private readonly tokens: readonly FormulaToken[];
  private readonly at: readonly number[];
  private readonly ctx: ReferenceContext;
  private readonly host: Host;

  constructor(tokens: readonly FormulaToken[], ctx: ReferenceContext, host: Host) {
    this.tokens = tokens;
    this.at = [...tokens.keys()].filter((k) => tokens[k]!.kind !== 'space');
    this.ctx = ctx;
    this.host = host;
  }

  private get next(): FormulaToken | undefined {
    return this.tokens[this.at[this.k]!];
  }

  parse(): Node {
    const node = this.expression(1);
    if (this.next) throw new Unknown();
    return node;
  }

  private expression(least: number): Node {
    let a = this.operand();
    for (let t = this.next; t?.kind === 'operator'; t = this.next) {
      if (t.text === '%') {
        this.k += 1;
        a = { kind: 'percent', a, ...factsOf([a]) };
        continue;
      }
      const precedence = PRECEDENCE.get(t.text);
      if (precedence === undefined) throw new Unknown();
      if (precedence < least) break;
      this.k += 1;
      const b = this.expression(precedence + 1);
      a = { kind: 'infix', op: t.text, a, b, ...factsOf([a, b]) };
    }
    return a;
  }

  private operand(): Node {
    const t = this.next;
    if (!t) throw new Unknown();
    const from = this.at[this.k]!;
    this.k += 1;
    switch (t.kind) {
      case 'reference':
        return this.reference(t, from);
      case 'string':
        return { kind: 'text', text: t.text.slice(1, -1), ...PLAIN };
      case 'number':
      case 'boolean':
      case 'error':
      case 'name':
        return { kind: 'value', ...PLAIN };
      case 'operator': {
        if (t.text !== '-' && t.text !== '+') throw new Unknown();
        const a = this.expression(PREFIX);
        return t.text === '+' ? a : { kind: 'minus', a, ...factsOf([a]) };
      }
      case 'function':
        if (this.next?.kind !== 'open') throw new Unknown();
        this.k += 1;
        return this.list(t.text.toUpperCase().replace(/^_XLFN\./, ''));
      case 'open': {
        const group = this.list('');
        const [only, more] = group.kind === 'call' ? group.args : [];
        return only && !more ? only : group;
      }
      case 'arrayOpen':
        while (this.next && this.next.kind !== 'arrayClose') this.k += 1;
        this.k += 1;
        return { kind: 'value', ...PLAIN };
      default:
        throw new Unknown();
    }
  }

  /** The arguments of a call, or the parts of a group, up to its `)`. */
  private list(name: string): Node {
    const args: Node[] = [];
    for (;;) {
      const t = this.next;
      if (!t) throw new Unknown();
      const ends = t.kind === 'separator' || t.kind === 'close';
      // `IF(A1,,2)` has an argument with no text.
      if (ends && (t.kind === 'separator' || args.length > 0))
        args.push({ kind: 'none', ...PLAIN });
      if (!ends) args.push(this.expression(1));
      const after = this.next;
      this.k += 1;
      if (after?.kind === 'close') return { kind: 'call', name, args, ...factsOf(args) };
      if (after?.kind !== 'separator') throw new Unknown();
    }
  }

  /** A reference, or two cells that `:` joins on one sheet: `Bank!C2:Bank!C5`. */
  private reference(token: ReferenceToken, from: number): Node {
    const op = this.next;
    const end = this.tokens[this.at[this.k + 1]!];
    if (op?.kind === 'operator' && op.text === ':') {
      if (end?.kind !== 'reference' || end.shape !== 'cell' || token.shape !== 'cell')
        throw new Unknown();
      const into = pointsIntoSheet(token, this.ctx);
      if (into === 'unsure' || into !== pointsIntoSheet(end, this.ctx)) throw new Unknown();
      const to = this.at[this.k + 1]!;
      this.k += 2;
      return this.read([token, end], into, [from, to]);
    }
    const into = pointsIntoSheet(token, this.ctx);
    if (into === 'unsure') throw new Unknown();
    return this.read([token], into, [from, from]);
  }

  private read(
    [a, b]: readonly [ReferenceToken, ReferenceToken?],
    into: boolean,
    at: readonly [number, number]
  ): Node {
    const to = b?.from ?? a.to;
    const same = a.from.row?.absolute !== false && to?.row?.absolute !== false;
    const [read] = recordReads([readOf(this.tokens, at, [a.from, to])], this.host.row);
    const list = read!.top !== read!.bottom;
    return into ? { kind: 'read', read: read!, same, list } : { kind: 'value', same, list: false };
  }
}

/** How the result of a formula takes a part of its text. */
interface Env {
  readonly amount: boolean;
  readonly sign?: 1 | -1;
  readonly sure: boolean;
  readonly keys?: readonly number[];
  readonly byKeys?: true;
}
const NOTHING: Env = { amount: false, sure: false };

/** Reads the parsed formula of the cell `host`. */
class Uses {
  readonly uses: AmountUse[] = [];
  rule: CopyRule = 'all';
  readonly needs: number[] = [];
  private readonly host: Host;
  /** The rows of the ranges, to compare when a condition selects amounts. */
  private readonly rows = new Set<string>();

  constructor(host: Host) {
    this.host = host;
  }

  /** The rule when each condition selects amounts of the same rows. */
  get finalRule(): CopyRule {
    return this.rule !== 'all' && this.rows.size > 1 ? 'unclear' : this.rule;
  }

  private set(rule: CopyRule): void {
    this.rule = strictest(this.rule, rule);
  }

  visit(node: Node, env: Env): void {
    // What the result takes of a part whose share of it is not known.
    const { sign: _sign, ...rest } = env;
    const some: Env = { ...rest, sure: false };
    switch (node.kind) {
      case 'read':
        if (!oneRow(node.read)) this.rows.add(`${node.read.top}:${node.read.bottom}`);
        this.uses.push({ read: node.read, ...env });
        return;
      case 'minus':
        this.visit(node.a, flipped(env));
        return;
      case 'percent':
        this.visit(node.a, some);
        return;
      case 'infix':
        this.infix(node.op, node.a, node.b, env, some);
        return;
      case 'call':
        this.call(node.name, node.args, env, some);
    }
  }

  private infix(op: string, a: Node, b: Node, env: Env, some: Env): void {
    if (op === '+' || op === '-') {
      this.visit(a, env);
      this.visit(b, op === '-' ? flipped(env) : env);
    } else if (op === '/') {
      this.visit(a, some);
      this.visit(b, NOTHING);
    } else if (PRECEDENCE.get(op) === COMPARISON) {
      if (env.amount && !this.compares(a, op, b)) this.set('unclear');
      this.visit(a, NOTHING);
      this.visit(b, NOTHING);
    } else {
      // A factor of the record itself, such as a flag in B3, can be 0 in another record.
      if (
        env.amount &&
        op === '*' &&
        ((a.list && !b.list && !b.same) || (b.list && !a.list && !a.same))
      )
        this.set('unclear');
      this.visit(a, some);
      this.visit(b, some);
    }
  }

  /** Whether a comparison selects amounts by a rule that this reader knows. */
  private compares(a: Node, op: string, b: Node): boolean {
    if (a.kind === 'read' && a.list) return this.selects(a, op, b);
    const turned = { '<=': '>=', '>=': '<=' }[op] ?? op;
    if (b.kind === 'read' && b.list) return this.selects(b, turned, a);
    return a.same && b.same;
  }

  /** Note the rule of a condition: `range op value`. */
  private selects(range: Node, op: string, value: Node): boolean {
    if (range.kind !== 'read' || range.read.open) return false;
    if (value.same) {
      this.set('same');
      return true;
    }
    const { left, right, top, bottom } = range.read;
    const own =
      value.kind === 'read' &&
      left === right &&
      value.read.left === left &&
      value.read.right === left &&
      value.read.top === this.host.row &&
      value.read.bottom === this.host.row &&
      top <= this.host.row &&
      bottom >= this.host.row;
    // With `<` or `<>`, a record does not take its own amount.
    if (!own || (op !== '=' && op !== '<=' && op !== '>=')) return false;
    this.set('own');
    return true;
  }

  /**
   * A selection criterion: a value, or an operator that `&` joins to one: `"<="&A3`. Returns the
   * column whose value must equal the value of the record itself.
   */
  private criterion(range: Node | undefined, value: Node | undefined): readonly number[] {
    const joined = value?.kind === 'infix' && value.op === '&' && value.a.kind === 'text';
    const known =
      range !== undefined &&
      value !== undefined &&
      (joined ? this.selects(range, value.a.text, value.b) : this.selects(range, '=', value));
    if (!known) this.set('unclear');
    if (range) this.visit(range, NOTHING);
    if (value) this.visit(value, NOTHING);
    const isKey = known && !value.same && !joined && range.kind === 'read';
    return isKey ? [range.read.left] : [];
  }

  /** The amounts of a conditional sum: as many rows as `range`, from the first cell of `amounts`. */
  private selected(amounts: Node | undefined, range: Node | undefined, env: Env): void {
    if (amounts?.kind !== 'read' || range?.kind !== 'read') {
      this.set('unclear');
      if (amounts) this.visit(amounts, env);
      return;
    }
    const { read } = amounts;
    const bottom = read.top + range.read.bottom - range.read.top;
    const right = read.left + range.read.right - range.read.left;
    const extended = { ...read, bottom, right: Math.max(right, read.right), list: true };
    const sized = read.bottom === bottom && read.right >= right;
    this.visit(sized ? amounts : { ...amounts, read: extended, list: true }, env);
  }

  private call(name: string, args: readonly Node[], env: Env, some: Env): void {
    const [first, second, third] = args;
    const each = (list: readonly Node[], to: Env) => {
      for (const arg of list) this.visit(arg, to);
    };
    const adds = (is: boolean): Env => (is ? { ...env, sure: false } : some);
    // An empty name is a group of ranges, such as `(C2:C3,C5)`.
    if (name === 'SUM' || name === '') each(args, env);
    else if (NO_AMOUNT.has(name)) each(args, NOTHING);
    else if (PASSES.has(name)) {
      if (first) this.visit(first, env);
      each(args.slice(1), name === 'IFERROR' ? some : NOTHING);
    } else if (ONE_KEY.has(name) && env.amount) {
      const keys = this.criterion(first, second);
      const all = keys.length === 1 && { byKeys: true as const };
      this.selected(third ?? first, first, { ...adds(ONE_KEY.get(name)!), keys, ...all });
    } else if (MORE_KEYS.has(name) && env.amount) {
      const keys: number[] = [];
      for (let k = 1; k < args.length; k += 2)
        for (const key of this.criterion(args[k], args[k + 1])) keys.push(key);
      const all = keys.length === (args.length - 1) / 2 && { byKeys: true as const };
      this.selected(first, second, { ...adds(MORE_KEYS.get(name)!), keys, ...all });
    } else if (name === 'IF') this.condition(args, env, some);
    else if (name === 'SUMPRODUCT' && args.length === 1 && first!.kind === 'read')
      this.visit(first!, env);
    else {
      if (env.amount && !USES_ALL.has(name) && !args.every((n) => n.same)) this.set('unclear');
      each(args, name === 'SUBTOTAL' || name === 'AGGREGATE' ? adds(true) : some);
    }
  }

  /**
   * An `IF` (18.17.7.147). The text shows its result only for a test of an empty cell in its own row,
   * as in `IF(C3="","",SUM(C$1:C3))`. The stored value can be older than the last edit, so it does not
   * show the result of another test.
   */
  private condition([test, yes, no]: readonly Node[], env: Env, some: Env): void {
    const blank = this.blankTest(test);
    const [empty, filled] = blank?.is ? [yes, no] : [no, yes];
    const known = blank !== undefined && empty?.kind === 'text' && filled !== undefined;
    if (known) this.needs.push(blank.col);
    else if (env.amount) this.set('unclear');
    if (test) this.visit(test, NOTHING);
    for (const result of [yes, no]) if (result) this.visit(result, known ? env : some);
  }

  /** The column of the own row that a test compares with an empty text, and whether it `is` empty. */
  private blankTest(
    test: Node | undefined
  ): { readonly col: number; readonly is: boolean } | undefined {
    if (test?.kind !== 'infix' || (test.op !== '=' && test.op !== '<>')) return undefined;
    const [cell, text] = test.a.kind === 'text' ? [test.b, test.a] : [test.a, test.b];
    if (cell.kind !== 'read' || text.kind !== 'text' || text.text !== '') return undefined;
    const { top, bottom, left, right } = cell.read;
    const own = top === this.host.row && bottom === top && left === right;
    return own ? { col: left, is: test.op === '=' } : undefined;
  }
}

const flipped = (env: Env): Env =>
  env.sign === undefined ? env : { ...env, sign: env.sign === 1 ? -1 : 1 };

/**
 * The text of a formula with each relative row as its distance to the row `row`. With `kept`, only
 * a single cell has a distance, and a range has its rows.
 */
function shapeOf(tokens: readonly FormulaToken[], row: number, kept: boolean): string {
  const texts = tokens.flatMap((t) => {
    if (t.kind === 'space') return [];
    if (t.kind !== 'reference') return [t.kind === 'string' ? t.text : t.text.toUpperCase()];
    const ends = [t.from, ...(t.to ? [t.to] : [])].map(({ col, row: at }) => {
      const moves = at && !at.absolute && !(kept && t.to);
      return [col?.index ?? '', moves ? `+${at.index - row}` : (at?.index ?? '')].join(' ');
    });
    return [`${t.sheet?.raw.toUpperCase() ?? ''}${ends.join(':')}`];
  });
  return JSON.stringify(texts);
}

/** Each reference of a text that the parser does not know, as a part that is not certain. */
function unknownUses(
  tokens: readonly FormulaToken[],
  ctx: ReferenceContext,
  host: Host
): readonly AmountUse[] {
  return tokens.flatMap((token, k) => {
    if (token.kind !== 'reference' || pointsIntoSheet(token, ctx) !== true) return [];
    const [read] = recordReads([readOf(tokens, [k, k], [token.from, token.to])], host.row);
    // The other end of a range that `:` builds from a formula can be in any row.
    const joined = tokens.some((t) => t.kind === 'operator' && t.text === ':');
    const all = joined && { top: 0, bottom: MAX_ROWS - 1, list: true };
    return [{ read: { ...read!, ...all }, amount: true, sure: false }];
  });
}

/** What the formula `text` of the cell `host` does with the cells of the edited sheet. */
export function amountUses(text: string, ctx: ReferenceContext, host: Host): FormulaUses {
  const read = tokenizeFormula(text);
  const none = { uses: [], rule: 'unclear', needs: [] } as const;
  if (!read.ok) return { ...none, shape: text, ranges: text };
  const { tokens } = read;
  const texts = {
    shape: shapeOf(tokens, host.row, false),
    ranges: shapeOf(tokens, host.row, true),
  };
  try {
    const found = new Uses(host);
    found.visit(new Parser(tokens, ctx, host).parse(), { amount: true, sign: 1, sure: true });
    const { uses, finalRule: rule, needs } = found;
    return { uses, rule, needs, ...texts };
  } catch (error) {
    if (!(error instanceof Unknown)) throw error;
    return { ...none, ...texts, uses: unknownUses(tokens, ctx, host) };
  }
}
