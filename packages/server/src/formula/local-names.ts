/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ECMA-376 Part 1, 18.17.2.4 and 18.17.2.5 define calls and names.
// Local scopes are an extension. See writer-bindings.test.ts for shadowing,
// declaration order and the boundary between a function and its caller.
import type { FormulaNode, FormulaTree } from './parser';

export type Call = Extract<FormulaNode, { kind: 'call' }>;

export function localKey(text: string): string | undefined {
  if (text.length > 261 || !/^[A-Za-z_][A-Za-z0-9_.]*$/.test(text)) return;
  const upper = text.toUpperCase();
  const name = upper.startsWith('_XLPM.') ? upper.slice(6) : upper;
  if (!name || name.length > 255 || !/^[A-Z_]/.test(name) || name.startsWith('_XLFN.')) return;
  return name;
}

export function declaration(tree: FormulaTree, index: number | null | undefined) {
  if (index == null) return;
  const node = tree.nodes[index];
  if (node?.kind === 'name' && !node.sheet) return localKey(node.name);
}

// An aggregate name in this argument denotes a local function, not a
// workbook name. Only these positions take such a name (18.17.2.4).
// The writer tests cover the shortcut and explicit functions separately.
const aggregateNames = new Set([
  'SUM',
  'AVERAGE',
  'MIN',
  'MAX',
  'COUNT',
  'COUNTA',
  'PRODUCT',
  'MEDIAN',
  'STDEV',
  'VAR',
  'SUMSQ',
  'PERCENTOF',
]);

export function groupFunction(tree: FormulaTree, at: number) {
  const node = tree.nodes[at];
  if (node?.kind !== 'name' || node.sheet || node.name.length > 16) return;
  const key = node.name.toUpperCase();
  if (aggregateNames.has(key)) return key;
  if (key === '_XLFN.PERCENTOF') return 'PERCENTOF';
}

// Nodes are in postorder. A LET variable becomes visible immediately after
// its initializer. A parameter is visible only in its function body.
// A second argument list belongs to the caller. Keep qualified names and
// references in initializers visible to the workbook dependency index.
export function localNames(tree: FormulaTree, step: () => void) {
  const names = new Set<number>();
  const changes = new Map<number, [string, number][]>();
  const adjust = (at: number, key: string, n: number) => {
    const entries = changes.get(at);
    if (entries) entries.push([key, n]);
    else changes.set(at, [[key, n]]);
  };
  for (const [i, node] of tree.nodes.entries()) {
    step();
    if (node.kind !== 'call') continue;
    if (node.name === 'GROUPBY' || node.name === 'PIVOTBY') {
      const fn = node.args[node.name === 'GROUPBY' ? 2 : 3];
      if (fn != null && groupFunction(tree, fn)) names.add(fn);
      continue;
    }
    if (node.name !== 'LET' && node.name !== 'LAMBDA') continue;
    const binding = node.name === 'LET';
    const end = (node.definition ?? node.args.length) - 1;
    for (let j = 0; j < end; j += binding ? 2 : 1) {
      step();
      const arg = node.args[j];
      const name = declaration(tree, arg);
      const from = binding ? node.args[j + 1] : node.args[end - 1];
      const stop = binding ? i : node.args[end];
      if (!name || arg == null || from == null || stop == null) continue;
      names.add(arg);
      adjust(from + 1, name, 1);
      adjust(stop + 1, name, -1);
    }
  }
  const active = new Map<string, number>();
  for (const [i, node] of tree.nodes.entries()) {
    step();
    for (const [key, delta] of changes.get(i) ?? []) {
      step();
      const count = (active.get(key) ?? 0) + delta;
      if (count) active.set(key, count);
      else active.delete(key);
    }
    if (node.kind === 'name' && !node.sheet && active.has(localKey(node.name) ?? '')) names.add(i);
  }
  return names;
}
