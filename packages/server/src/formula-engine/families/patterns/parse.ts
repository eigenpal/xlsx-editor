/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Extension grammar for the local text calls of writer-patterns.test.ts.
// Only match one code point at a time. Caller strings are never compiled
// as host patterns. See ECMA-376 Part 1, 18.17.2.4 and 18.17.2.6.
import type { RunCounter } from '../../engine-limits';

export class BadPattern extends Error {}
export class UnsupportedPattern extends Error {}

type Unit = { low: number; high: number } | { cls: string };
export type Test = { kind: 'set'; parts: Unit[]; negative: boolean } | { kind: 'dot' };
export type Boundary = 'start' | 'end' | 'absoluteEnd' | 'word' | 'nonword';
export type Expr =
  | Test
  | { kind: 'edge'; edge: Boundary }
  | { kind: 'choice' | 'sequence'; nodes: Expr[] }
  | { kind: 'group'; id: number; expr: Expr }
  | { kind: 'repeat'; low: number; high: number; lazy: boolean; expr: Expr };
const simple = (c: string): Unit => ({ low: c.codePointAt(0)!, high: c.codePointAt(0)! });
const decimal = (c: string | undefined) => c !== undefined && c >= '0' && c <= '9';
export const MAX_REPEAT = 128;
const LIMIT = 512;

export function parsePattern(source: string, counter: RunCounter) {
  if (source.length > LIMIT) throw new UnsupportedPattern();
  counter.step(2 * source.length + 1);
  const tokens = Array.from(source);
  let pos = 0;
  let groups = 0;
  const peek = () => tokens[pos];
  function take(): string {
    const c = tokens[pos++];
    if (c === undefined) throw new BadPattern();
    return c;
  }
  function unit(c: string): Unit {
    if (c !== '\\') return simple(c);
    const next = take();
    if ('dDsSwW'.includes(next)) return { cls: next };
    if (next === 'n') return simple('\n');
    if (next === 'r') return simple('\r');
    if (next === 't') return simple('\t');
    if (next === 'f') return simple('\f');
    if (next === 'b') return simple('\b');
    if (/[A-Za-z0-9]/.test(next)) throw new UnsupportedPattern();
    return simple(next);
  }
  function bracket(): Test {
    const negative = peek() === '^';
    if (negative) pos++;
    const parts: Unit[] = [];
    while (peek() !== ']' || !parts.length) {
      const ch = take();
      if (ch === '[' && peek() === ':') throw new UnsupportedPattern();
      const a = unit(ch);
      if (peek() !== '-' || tokens[pos + 1] === ']') parts.push(a);
      else {
        pos++;
        const b = unit(take());
        if (!('low' in a && 'low' in b)) throw new UnsupportedPattern();
        if (b.low < a.low) throw new BadPattern();
        parts.push({ low: a.low, high: b.low });
      }
    }
    pos++;
    return { kind: 'set', negative, parts };
  }
  function atom(depth: number): Expr {
    const ch = take();
    if (ch === '(') {
      if (depth >= 16) throw new UnsupportedPattern();
      const capture = peek() !== '?';
      if (!capture) {
        pos++;
        if (take() !== ':') throw new UnsupportedPattern();
      }
      const id = capture ? ++groups : 0;
      if (id > 16) throw new UnsupportedPattern();
      const expr = choice(depth + 1);
      if (take() !== ')') throw new BadPattern();
      return capture ? { kind: 'group', id, expr } : expr;
    }
    if (ch === '[') return bracket();
    if (ch === '.') return { kind: 'dot' };
    if (ch === '^' || ch === '$') return { kind: 'edge', edge: ch === '^' ? 'start' : 'end' };
    if (ch === '\\') {
      const e = peek();
      if (e === 'A' || e === 'z' || e === 'Z' || e === 'b' || e === 'B') {
        pos++;
        return {
          kind: 'edge',
          edge:
            e === 'A'
              ? 'start'
              : e === 'z'
                ? 'absoluteEnd'
                : e === 'Z'
                  ? 'end'
                  : e === 'b'
                    ? 'word'
                    : 'nonword',
        };
      }
    }
    if ('*?+'.includes(ch)) throw new BadPattern();
    if (ch === '{' || ch === '}') throw new UnsupportedPattern();
    return { kind: 'set', parts: [unit(ch)], negative: false };
  }
  function integer(): number {
    if (!decimal(peek())) throw new UnsupportedPattern();
    let n = 0;
    while (decimal(peek())) {
      n = n * 10 + Number(take());
      if (n > MAX_REPEAT) throw new UnsupportedPattern();
    }
    return n;
  }
  function term(depth: number): Expr {
    const expr = atom(depth);
    const quant = peek();
    if (quant === undefined || !'*?+{'.includes(quant)) return expr;
    if (expr.kind === 'edge') throw new BadPattern();
    pos++;
    let low = quant === '+' ? 1 : 0;
    let high = quant === '?' ? 1 : Infinity;
    if (quant === '{') {
      low = integer();
      if (peek() === ',') {
        pos++;
        high = peek() === '}' ? Infinity : integer();
      } else high = low;
      if (take() !== '}' || low > high) throw new BadPattern();
    }
    if (peek() === '+') throw new UnsupportedPattern();
    const lazy = peek() === '?';
    if (lazy) pos++;
    return { kind: 'repeat', low, high, lazy, expr };
  }
  function choice(depth: number): Expr {
    const alternatives: Expr[] = [];
    for (;;) {
      const nodes: Expr[] = [];
      while (peek() !== undefined && peek() !== ')' && peek() !== '|') nodes.push(term(depth));
      alternatives.push(nodes.length === 1 ? nodes[0]! : { kind: 'sequence', nodes });
      if (peek() !== '|') break;
      pos++;
    }
    return alternatives.length === 1 ? alternatives[0]! : { kind: 'choice', nodes: alternatives };
  }
  const expr = choice(0);
  if (pos !== tokens.length) throw new BadPattern();
  return { expr, groups };
}
