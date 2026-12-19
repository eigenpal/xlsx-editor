/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Test helpers of the parser tests: the tree of a formula, the tree as text with each operator
// in parentheses, and the structure rules that every tree keeps. Each helper walks the nodes in
// index order, with no recursion.
import { expect } from 'bun:test';
import { tokenizeFormula, type RefEnd } from '@xlsx-editor.dev/core/store';
import { operandsOf, parseFormulaText, type ArrayItem, type FormulaTree } from '../parser';

/** The tree of `text`, or an error. */
export function tree(text: string): FormulaTree {
  const read = parseFormulaText(text);
  if (!read.ok) throw new Error(`${text}: ${read.problem} at ${read.at}`);
  return read.tree;
}

const letters = (col: number): string => {
  let out = '';
  for (let n = col + 1; n > 0; n = Math.floor((n - 1) / 26))
    out = String.fromCharCode(65 + ((n - 1) % 26)) + out;
  return out;
};

const end = (e: RefEnd): string =>
  (e.col ? `${e.col.absolute ? '$' : ''}${letters(e.col.index)}` : '') +
  (e.row ? `${e.row.absolute ? '$' : ''}${e.row.index + 1}` : '');

const item = (i: ArrayItem): string =>
  i.kind === 'number'
    ? String(i.value)
    : i.kind === 'string'
      ? JSON.stringify(i.text)
      : i.kind === 'boolean'
        ? String(i.value).toUpperCase()
        : i.code;

/** The tree as text, with each operator in parentheses. */
export function shape(t: FormulaTree): string {
  const out: string[] = [];
  t.nodes.forEach((node, i) => {
    switch (node.kind) {
      case 'number':
        out[i] = String(node.value);
        break;
      case 'string':
        out[i] = JSON.stringify(node.text);
        break;
      case 'boolean':
        out[i] = node.value ? 'TRUE' : 'FALSE';
        break;
      case 'error':
        out[i] = `${node.sheet?.raw ?? ''}${node.code}`;
        break;
      case 'reference':
        out[i] = `${node.sheet?.raw ?? ''}${end(node.from)}${node.to ? `:${end(node.to)}` : ''}`;
        break;
      case 'name':
        out[i] = `${node.sheet?.raw ?? ''}${node.name}`;
        break;
      case 'structured':
        out[i] = node.text;
        break;
      case 'array': {
        const rows: string[] = [];
        for (let r = 0; r < node.rows; r += 1)
          rows.push(
            node.items
              .slice(r * node.cols, (r + 1) * node.cols)
              .map(item)
              .join(',')
          );
        out[i] = `{${rows.join(';')}}`;
        break;
      }
      case 'call':
        out[i] = `${node.name}(${node.args.map((a) => (a === null ? '' : out[a])).join(',')})`;
        break;
      case 'prefix':
        out[i] = `(${node.op}${out[node.operand]})`;
        break;
      case 'percent':
        out[i] = `(${out[node.operand]}%)`;
        break;
      case 'binary':
        out[i] = `(${out[node.left]}${node.op}${out[node.right]})`;
        break;
      case 'range':
        out[i] = `(${out[node.left]}:${out[node.right]})`;
        break;
      case 'intersect':
        out[i] = `(${out[node.left]} ${out[node.right]})`;
        break;
      case 'union':
        out[i] = `(${out[node.left]},${out[node.right]})`;
        break;
    }
  });
  return out[t.root]!;
}

/** The structure rules of every tree: operands before nodes, the root last, nodes <= tokens. */
export function checkStructure(text: string): void {
  const read = parseFormulaText(text);
  if (!read.ok) throw new Error(text);
  const { nodes, root } = read.tree;
  expect(root).toBe(nodes.length - 1);
  nodes.forEach((node, i) => {
    for (const operand of operandsOf(node)) expect(operand).toBeLessThan(i);
  });
  const tokens = tokenizeFormula(text);
  if (!tokens.ok) throw new Error(text);
  expect(nodes.length).toBeLessThanOrEqual(tokens.tokens.length);
  expect(read.work.nodes).toBe(nodes.length);
  // Each node is the operand of exactly one other node, except the root.
  const uses = new Array<number>(nodes.length).fill(0);
  for (const node of nodes)
    for (const operand of operandsOf(node)) uses[operand] = uses[operand]! + 1;
  expect(uses.filter((n, i) => (i === root ? n !== 0 : n !== 1))).toEqual([]);
}
