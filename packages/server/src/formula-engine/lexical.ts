/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Calls and names use ECMA-376 Part 1, 18.17.2.4 and 18.17.2.5.
// Local functions extend that syntax. writer-bindings.test.ts checks
// parameter scope, omitted values, shadowing, recursion and captured reads.
// The ordinary evaluator still owns every operator and reference read.
import type { FormulaTree, FormulaNode } from '../formula/parser';
import { declaration, groupFunction, localKey, type Call } from '../formula/local-names';
import { entity } from './families/fields/metadata';
import { booleanValue, errorValue, unsupported } from '../formula/formula-values';
import type { EvalContext, StackValue, evaluateValue } from './evaluate';
import type { ParameterKind } from './range-reads';
import { INERT } from './functions';
import { grouped, reduced } from './families/groups';
import { applyArray, ARRAY_CALLS } from './local-arrays';

interface Closure {
  readonly kind: 'closure';
  readonly args: readonly string[];
  readonly body: number;
  readonly parent: Variable | undefined;
  readonly self?: string;
}
type Bound = StackValue | Closure | null;
interface Variable {
  readonly key: string;
  readonly value: Bound;
  readonly parent: Variable | undefined;
}

export interface LocalScope {
  readonly depth: number;
  readonly variable?: Variable | undefined;
}

const reject = (name: string) => unsupported('function-not-calculated', name);
const MAX_DEPTH = 32;
const MAX_SLOTS = 126;
type Walk = typeof evaluateValue;

function find(scope: LocalScope, key: string | undefined, context: EvalContext) {
  if (!key) return;
  for (let v = scope.variable; v; v = v.parent) {
    context.counter.step();
    if (v.key === key) return v.value;
  }
}

function definition(
  tree: FormulaTree,
  call: Call,
  scope: LocalScope,
  context: EvalContext
): Closure | undefined {
  const count = (call.definition ?? call.args.length) - 1;
  const body = call.args[count];
  if (count < 0 || count > MAX_SLOTS || body == null) return;
  const params = new Set<string>();
  for (let i = 0; i < count; i++) {
    context.counter.step();
    const key = declaration(tree, call.args[i]);
    if (!key || params.has(key) || INERT.has(key)) return;
    params.add(key);
  }
  return { kind: 'closure', args: [...params], body, parent: scope.variable };
}

function localValue(
  tree: FormulaTree,
  at: number,
  ctx: EvalContext,
  scope: LocalScope,
  walk: Walk
): Bound {
  const node = tree.nodes[at]!;
  if (node.kind === 'call' && node.name === 'LAMBDA' && node.definition === undefined)
    return definition(tree, node, scope, ctx) ?? reject('LAMBDA');
  if (node.kind === 'name' && !node.sheet) {
    const bound = find(scope, localKey(node.name), ctx);
    if (bound?.kind === 'closure') return bound;
  }
  return walk(tree, at, 'many', { ...ctx, local: scope });
}

function letValue(
  tree: FormulaTree,
  node: Call,
  kind: ParameterKind,
  ctx: EvalContext,
  scope: LocalScope,
  walk: Walk
): StackValue {
  const { args } = node;
  if (
    args.length < 3 ||
    args.length % 2 === 0 ||
    args.length > MAX_SLOTS * 2 + 1 ||
    node.omitted >= 0
  )
    return reject('LET');
  let variable = scope.variable;
  const seen = new Set<string>();
  for (let i = 0; i < args.length - 1; i += 2) {
    ctx.counter.step();
    const key = declaration(tree, args[i]);
    if (!key || seen.has(key) || INERT.has(key)) return reject('LET');
    seen.add(key);
    const value = localValue(tree, args[i + 1]!, ctx, { ...scope, variable }, walk);
    if (value?.kind === 'unsupported' && !entity(value)) return value;
    variable = {
      key,
      value: value?.kind === 'closure' ? { ...value, self: value.self ?? key } : value,
      parent: variable,
    };
  }
  return walk(tree, args.at(-1)!, kind, { ...ctx, local: { ...scope, variable } });
}

// A lambda invocation has a separate draw stream for each item and call
// site. Retrying the same calculation must not consume a different draw.
function callBody(
  tree: FormulaTree,
  at: number,
  item: number,
  fn: Closure,
  values: readonly Bound[],
  kind: ParameterKind,
  ctx: EvalContext,
  scope: LocalScope,
  walk: Walk
): StackValue {
  if (fn.args.length !== values.length) return errorValue('#VALUE!');
  ctx.counter.step(values.length + 1);
  let variable = fn.parent;
  if (fn.self) variable = { key: fn.self, value: fn, parent: variable };
  for (let i = 0; i < values.length; i++)
    variable = { key: fn.args[i]!, value: values[i]!, parent: variable };
  const sample = ctx.samples;
  const salt = Math.imul(at + 1, 0x9e3779b1) ^ Math.imul(item + 1, 0x85ebca77);
  return walk(tree, fn.body, kind, {
    ...ctx,
    local: { depth: scope.depth, variable },
    samples: sample
      ? (site, offset) => sample(Math.imul(site + 1, 0x7feb352d) ^ salt, offset)
      : undefined,
  });
}

function applyCall(
  tree: FormulaTree,
  at: number,
  fn: Closure,
  args: readonly (number | null)[],
  kind: ParameterKind,
  ctx: EvalContext,
  scope: LocalScope,
  walk: Walk
) {
  if (args.length !== fn.args.length) return errorValue('#VALUE!');
  const values: Bound[] = [];
  for (const arg of args) {
    ctx.counter.step();
    const value = arg === null ? null : localValue(tree, arg, ctx, scope, walk);
    if (value?.kind === 'unsupported') return value;
    values.push(value);
  }
  return callBody(tree, at, 0, fn, values, kind, ctx, scope, walk);
}

/** These calls evaluate their own arguments and callbacks outside FunctionEntry.start. */
export function isLocalArray(name: string): boolean {
  return name === 'GROUPBY' || name === 'PIVOTBY' || ARRAY_CALLS.has(name);
}

export function resolveLocal(
  tree: FormulaTree,
  at: number,
  node: Extract<FormulaNode, { kind: 'name' | 'call' }>,
  kind: ParameterKind,
  ctx: EvalContext,
  outer: LocalScope,
  walk: Walk
): StackValue | undefined {
  if (node.kind === 'name') {
    if (node.sheet) return;
    const value = find(outer, localKey(node.name), ctx);
    if (value === null) return { kind: 'empty' };
    return value?.kind === 'closure' ? reject('LAMBDA') : value;
  }
  const { name, args } = node;
  if (INERT.has(name)) return;
  const scope = { ...outer, depth: outer.depth + 1 };
  if (name === 'ISOMITTED') {
    if (args.length !== 1) return reject(name);
    const key = declaration(tree, args[0]);
    const value = find(outer, key, ctx);
    return value === undefined ? reject(name) : booleanValue(value === null);
  }
  if (name === 'GROUPBY' || name === 'PIVOTBY') {
    const pivot = name === 'PIVOTBY';
    const fnIndex = pivot ? 3 : 2;
    const atFn = args[fnIndex];
    if (
      scope.depth > MAX_DEPTH ||
      atFn == null ||
      args.length > (pivot ? 11 : 8) ||
      args.slice(0, fnIndex).includes(null)
    )
      return reject(name);
    const read = (n: number) => walk(tree, n, 'many', { ...ctx, local: scope });
    const shortcut = groupFunction(tree, atFn);
    if (shortcut && find(outer, shortcut, ctx) === undefined) {
      const callback = reduced(shortcut, ctx);
      return callback ? grouped(pivot, args, read, ctx, kind, callback) : reject(name);
    }
    const fn = localValue(tree, atFn, ctx, scope, walk);
    if (fn?.kind !== 'closure' || (fn.args.length !== 1 && fn.args.length !== 2))
      return reject(name);
    return grouped(pivot, args, read, ctx, kind, {
      pair: fn.args.length === 2,
      run: (values, item) => callBody(tree, at, item, fn, values, 'many', ctx, scope, walk),
    });
  }
  if (name === 'LET' || name === 'LAMBDA' || ARRAY_CALLS.has(name)) {
    if (scope.depth > MAX_DEPTH) return reject(name);
    if (name === 'LET') return letValue(tree, node, 'many', ctx, scope, walk);
    if (name === 'LAMBDA') {
      if (node.definition === undefined) return reject(name);
      const lambda = definition(tree, node, scope, ctx);
      return lambda
        ? applyCall(tree, at, lambda, args.slice(node.definition), 'many', ctx, scope, walk)
        : reject(name);
    }
    const last = args.at(-1);
    if (last == null) return reject(name);
    const fn = localValue(tree, last, ctx, scope, walk);
    if (fn?.kind !== 'closure') return reject(name);
    return applyArray(
      name,
      args.slice(0, -1),
      kind,
      ctx,
      fn.args.length,
      (arg) => walk(tree, arg, 'many', { ...ctx, local: scope }),
      (values, item) => callBody(tree, at, item, fn, values, 'many', ctx, scope, walk)
    );
  }
  const fn = find(outer, localKey(name), ctx);
  if (fn === undefined) return;
  if (fn?.kind !== 'closure' || scope.depth > MAX_DEPTH) return reject('LAMBDA');
  return applyCall(tree, at, fn, args, 'many', ctx, scope, walk);
}
