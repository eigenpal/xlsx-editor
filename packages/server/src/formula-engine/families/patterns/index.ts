/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Bounded local pattern calls. ECMA-376 Part 1, 18.17.2.4, 18.17.2.6,
// 18.17.2.7 and 18.17.3 govern arguments, values, arrays and errors.
// The extension cases are recorded in writer-patterns.test.ts.
import { errorValue, type CalculatedValue } from '../../../formula/formula-values';
import type { StackValue } from '../../evaluate';
import type { RunCounter } from '../../engine-limits';
import { eager, MANY, type FunctionContext, type FunctionEntry } from '../../functions/table';
import { firstStop, MAX_TEXT, single } from '../extra-text/args';
import { notCalculated, numberOf, textOf } from '../text/args';
import { compile, find, type Match } from './machine';
import { BadPattern, UnsupportedPattern } from './parse';

const TEST = 'REGEXTEST';
const REPLACE = 'REGEXREPLACE';
const EXTRACT = 'REGEXEXTRACT';
const invalid = () => errorValue('#VALUE!');
const string = (text: string): CalculatedValue => ({ kind: 'string', text });
type Span = { start: number; end: number };
type Piece = string | number;

// Literal dollars and numbered captures. Never forward an unrecognized
// replacement escape to the host.
function pieces(text: string, groups: number, counter: RunCounter): Piece[] {
  counter.step(text.length);
  const out: Piece[] = [];
  let start = 0;
  for (let i = 0; i < text.length; i++) {
    if (text[i] !== '$') continue;
    if (i > start) out.push(text.slice(start, i));
    if (text[i + 1] === '$') {
      out.push('$');
      i++;
    } else {
      let stop = i + 1;
      while (stop < text.length && text[stop]! >= '0' && text[stop]! <= '9') stop++;
      if (stop === i + 1 || stop - i > 3) throw new UnsupportedPattern();
      const id = Number(text.slice(i + 1, stop));
      if (id > groups) throw new UnsupportedPattern();
      out.push(id);
      i = stop - 1;
    }
    start = i + 1;
  }
  if (start < text.length) out.push(text.slice(start));
  return out;
}

function group(m: Match, id: number): Span {
  if (!id) return m;
  const start = m.slots[2 * id],
    end = m.slots[2 * id + 1];
  if (start === undefined || end === undefined) return { start: 0, end: 0 };
  return { start, end };
}

function apply(
  name: string,
  input: string,
  source: string,
  replacement: string,
  mode: number,
  fold: boolean,
  ctx: FunctionContext
): StackValue {
  const counter = ctx.counter;
  if (input.length > MAX_TEXT || replacement.length > MAX_TEXT) throw new UnsupportedPattern();
  counter.step(input.length + source.length);
  if (fold && (/[^\x00-\x7f]/.test(input) || /[^\x00-\x7f]/.test(source)))
    throw new UnsupportedPattern();
  const program = compile(source, counter);
  const text = Array.from(input);
  const first = find(program, text, 0, fold, counter);
  if (name === TEST) return { kind: 'boolean', value: !!first };
  if (!first) return name === REPLACE ? string(input) : errorValue('#N/A');
  let units = 0;
  function charge(length: number) {
    if (length > MAX_TEXT - units) throw new UnsupportedPattern();
    counter.step(length);
    units += length;
  }
  function get({ start, end }: Span): string {
    const length = end - start;
    if (length > MAX_TEXT - units) throw new UnsupportedPattern();
    counter.step(2 * length);
    const s = text.slice(start, end).join('');
    charge(s.length);
    return s;
  }
  const hits = [first];
  if ((name === REPLACE && mode !== 1) || (name === EXTRACT && mode === 1)) {
    let previous = first;
    while (previous.end <= text.length) {
      if (name === REPLACE && mode > 0 && hits.length === mode) break;
      const from = previous.end + (previous.start === previous.end ? 1 : 0);
      if (from > text.length) break;
      const m = find(program, text, from, fold, counter);
      if (!m) break;
      if (hits.length >= 4096) throw new UnsupportedPattern();
      hits.push(m);
      previous = m;
    }
  }
  if (name === EXTRACT) {
    if (mode === 0) return string(get(first));
    if (mode === 2 && !program.groups) throw new UnsupportedPattern();
    const size = mode === 2 ? program.groups : hits.length;
    if (size > 1 && ctx.kind !== 'many') throw new UnsupportedPattern();
    const items: CalculatedValue[] = [];
    for (let i = 0; i < size; i++) {
      counter.step(1);
      items.push(string(get(mode === 2 ? group(first, i + 1) : hits[i]!)));
    }
    if (items.length === 1) return items[0]!;
    return { kind: 'array', rows: 1, cols: items.length, items };
  }
  const which = mode < 0 ? hits.length + mode : mode - 1;
  if (mode !== 0 && (which >= hits.length || which < 0)) return string(input);
  const parts = pieces(replacement, program.groups, counter);
  let out = '';
  let start = 0;
  for (const [i, m] of hits.entries()) {
    counter.step(1);
    if (mode !== 0 && i !== which) continue;
    out += get({ start, end: m.start });
    for (const piece of parts) {
      counter.step(1);
      if (typeof piece === 'string') {
        charge(piece.length);
        out += piece;
      } else out += get(group(m, piece));
    }
    start = m.end;
  }
  return string(out + get({ start, end: text.length }));
}

function entry(name: string): FunctionEntry {
  const min = name === REPLACE ? 3 : 2;
  return {
    empty: min,
    ...eager(min, min + (name === TEST ? 1 : 2), MANY, (args, ctx) => {
      const values = args.map((a) => single(a, ctx, name));
      const stop = firstStop(values);
      if (stop) return stop;
      const strings: string[] = [];
      for (const v of values.slice(0, min)) {
        const text = textOf(v, ctx.counter);
        if (typeof text !== 'string') return text;
        strings.push(text);
      }
      const mode = name === TEST ? 0 : numberOf(values[min] ?? null, ctx.counter);
      if (typeof mode !== 'number') return mode;
      const fold = numberOf(values[name === TEST ? min : min + 1] ?? null, ctx.counter);
      if (typeof fold !== 'number') return fold;
      if (
        (fold !== 0 && fold !== 1) ||
        !Number.isSafeInteger(mode) ||
        (name === EXTRACT && (mode < 0 || mode > 2))
      )
        return invalid();
      try {
        return apply(name, strings[0]!, strings[1]!, strings[2] ?? '', mode, fold === 1, ctx);
      } catch (e) {
        if (e instanceof BadPattern) return invalid();
        if (e instanceof UnsupportedPattern) return notCalculated(name);
        throw e;
      }
    }),
  };
}
export const patternEntries: readonly (readonly [string, FunctionEntry])[] = [
  TEST,
  EXTRACT,
  REPLACE,
].map((name) => [name, entry(name)] as const);
