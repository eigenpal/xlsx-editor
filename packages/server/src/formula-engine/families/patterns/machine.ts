/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// A bounded, ordered Thompson machine. Each instruction can enter the
// active list once per text position. Earlier alternatives take priority,
// even when a later alternative consumes a longer prefix. See
// writer-patterns.test.ts and the value rules in ECMA-376 Part 1, 18.17.2.6.
import type { RunCounter } from '../../engine-limits';
import {
  MAX_REPEAT,
  parsePattern,
  UnsupportedPattern,
  type Boundary,
  type Expr,
  type Test,
} from './parse';

type Op =
  | { kind: 'read'; test: Test; next: number }
  | { kind: 'accept' }
  | { kind: 'edge'; edge: Boundary; next: number }
  | { kind: 'save'; slot: number; next: number }
  | { kind: 'split'; a: number; b: number };
interface Program {
  instructions: Op[];
  start: number;
  groups: number;
}
export function compile(source: string, counter: RunCounter): Program {
  const { expr, groups } = parsePattern(source, counter);
  const instructions: Op[] = [];
  let nodes = 0;
  function emit(op: Op): number {
    if (instructions.length >= 512) throw new UnsupportedPattern();
    counter.step(1);
    return instructions.push(op) - 1;
  }
  // A final empty iteration can replace a previous capture. Give its
  // zero-width path separate instruction identities and exit at the
  // first return. Consuming paths reuse the original instructions.
  // This keeps the search bounded to one visit per position and op.
  function loopEntry(body: number, fork: number, exit: number): number {
    const pending = [body];
    const prefix = new Set<number>();
    let empty = false;
    while (pending.length) {
      counter.step(1);
      const at = pending.pop()!;
      if (at === fork) {
        empty = true;
        continue;
      }
      if (prefix.has(at)) continue;
      const op = instructions[at]!;
      if (op.kind === 'read' || op.kind === 'accept') continue;
      prefix.add(at);
      if (op.kind === 'split') pending.push(op.a, op.b);
      else pending.push(op.next);
    }
    if (!empty) return body;
    const copy = new Map([[fork, exit]]);
    for (const at of prefix) copy.set(at, emit({ kind: 'accept' }));
    const target = (at: number) => copy.get(at) ?? at;
    for (const at of prefix) {
      counter.step(1);
      const op = instructions[at]!;
      if (op.kind === 'split')
        instructions[target(at)] = { kind: 'split', a: target(op.a), b: target(op.b) };
      else if (op.kind === 'edge' || op.kind === 'save')
        instructions[target(at)] = { ...op, next: target(op.next) };
    }
    return target(body);
  }
  // The parser caps nesting. Also cap visits during expansion, including
  // empty subexpressions which can consume time without emitting code.
  function build(x: Expr, tail: number): number {
    if (++nodes > 1024) throw new UnsupportedPattern();
    counter.step(1);
    switch (x.kind) {
      case 'dot':
      case 'set':
        return emit({ kind: 'read', test: x, next: tail });
      case 'edge':
        return emit({ kind: 'edge', edge: x.edge, next: tail });
      case 'group': {
        const last = emit({ kind: 'save', slot: 2 * x.id + 1, next: tail });
        const next = build(x.expr, last);
        return emit({ kind: 'save', slot: 2 * x.id, next });
      }
      case 'sequence': {
        let at = tail;
        for (let i = x.nodes.length - 1; i >= 0; i--) at = build(x.nodes[i]!, at);
        return at;
      }
      case 'choice': {
        let at = build(x.nodes.at(-1)!, tail);
        for (let i = x.nodes.length - 2; i >= 0; i--)
          at = emit({ kind: 'split', a: build(x.nodes[i]!, tail), b: at });
        return at;
      }
      case 'repeat': {
        const branch = (read: number, exit: number): Op => ({
          kind: 'split',
          a: x.lazy ? exit : read,
          b: x.lazy ? read : exit,
        });
        let at = tail;
        if (x.high === Infinity) {
          const fork = emit({ kind: 'accept' });
          const loop = build(x.expr, fork);
          instructions[fork] = branch(loopEntry(loop, fork, tail), tail);
          at = fork;
        } else {
          for (let i = 0; i < MAX_REPEAT && i < x.high - x.low; i++) {
            at = emit(branch(build(x.expr, at), tail));
          }
        }
        for (let i = 0; i < MAX_REPEAT && i < x.low; i++) at = build(x.expr, at);
        return at;
      }
    }
  }
  const start = build(expr, emit({ kind: 'accept' }));
  return { instructions, start, groups };
}

const word = (c: string | undefined) => c !== undefined && /^[a-zA-Z0-9_]$/.test(c);
function boundary(b: Boundary, text: string[], i: number): boolean {
  switch (b) {
    case 'start':
      return i === 0;
    case 'absoluteEnd':
      return i === text.length;
    case 'end':
      return i === text.length || (i + 1 === text.length && text[i] === '\n');
    case 'word':
      return word(text[i - 1]) !== word(text[i]);
    case 'nonword':
      return word(text[i - 1]) === word(text[i]);
  }
}

function matches(t: Test, c: string, fold: boolean, counter: RunCounter) {
  if (t.kind === 'dot') return c !== '\n';
  const n = c.codePointAt(0)!;
  const alt = fold && ((n >= 65 && n <= 90) || (n >= 97 && n <= 122)) ? n ^ 32 : n;
  for (const part of t.parts) {
    counter.step(1);
    if ('cls' in part) {
      const cls = part.cls.toLowerCase();
      const yes =
        cls === 'd' ? n >= 48 && n <= 57 : cls === 's' ? n === 32 || (n >= 9 && n <= 13) : word(c);
      if (yes === (part.cls === cls)) return !t.negative;
    } else if ((n >= part.low && n <= part.high) || (alt >= part.low && alt <= part.high))
      return !t.negative;
  }
  return t.negative;
}

interface Thread {
  at: number;
  slots: readonly number[];
}
export interface Match {
  start: number;
  end: number;
  slots: readonly number[];
}
// An accepting thread wins over all later ones. Keep the earlier
// consuming threads until one improves the match or they all expire.
export function find(
  program: Program,
  text: string[],
  from: number,
  fold: boolean,
  counter: RunCounter
): Match | undefined {
  const { instructions, start } = program;
  let best: Match | undefined;
  let live: Thread[] = [];
  const stack: Thread[] = [];
  const seen = new Set<number>();
  for (let i = from; i <= text.length; i++) {
    counter.step(live.length + 1);
    seen.clear();
    const next: Thread[] = [];
    if (!best) live.push({ at: start, slots: [i] });
    let accepted = false;
    for (const seed of live) {
      if (accepted) break;
      stack.push(seed);
      while (stack.length) {
        counter.step(1);
        const { at, slots } = stack.pop()!;
        const op = instructions[at]!;
        if (seen.has(at)) continue;
        seen.add(at);
        switch (op.kind) {
          case 'accept':
            best = { start: slots[0]!, end: i, slots };
            stack.length = 0;
            accepted = true;
            break;
          case 'read':
            if (i < text.length && matches(op.test, text[i]!, fold, counter))
              next.push({ at: op.next, slots });
            break;
          case 'edge':
            if (boundary(op.edge, text, i)) stack.push({ at: op.next, slots });
            break;
          case 'split':
            stack.push({ at: op.b, slots }, { at: op.a, slots });
            break;
          case 'save': {
            counter.step(Math.max(slots.length, op.slot + 1));
            const copy = slots.slice();
            copy[op.slot] = i;
            stack.push({ at: op.next, slots: copy });
            break;
          }
        }
      }
    }
    if (best && !next.length) return best;
    live = next;
  }
  return best;
}
