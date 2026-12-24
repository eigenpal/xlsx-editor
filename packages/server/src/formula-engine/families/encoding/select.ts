/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ECMA-376 Part 1, 18.17.2.4 and 18.17.3. This extension accepts a
// bounded path over a string. See writer-encoding.test.ts. No entity
// resolver, document lookup or host expression evaluator is available.
import { parseXmlPart, type Element } from '@xlsx-editor.dev/core/store';
import { errorValue, type CalculatedValue } from '../../../formula/formula-values';
import type { FunctionContext } from '../../functions/table';
import type { StackValue } from '../../evaluate';
import { notCalculated } from '../text/args';
import { MAX_TEXT } from '../extra-text/args';

const skip = () => notCalculated('FILTERXML');
const invalid = () => errorValue('#VALUE!');
type Step = { name: string; at?: number | 'last'; attr?: string; value?: string };
const simple = /^[A-Za-z_][A-Za-z0-9_.-]*$/;

function readStep(token: string): Step | undefined {
  const i = token.indexOf('[');
  const name = i === -1 ? token : token.slice(0, i);
  if (name !== '*' && !simple.test(name)) return;
  if (i === -1) return { name };
  if (!token.endsWith(']')) return;
  const test = token.slice(i + 1, -1).trim();
  if (test === 'last()') return { name, at: 'last' };
  if (/^[0-9]+$/.test(test)) return { name, at: Number(test) };
  const attr = /^@([A-Za-z_][A-Za-z0-9_.-]*)(?:\s*=\s*(?:'([^']*)'|"([^"]*)"))?$/.exec(test);
  if (attr) {
    const value = attr[2] ?? attr[3];
    return value === undefined ? { name, attr: attr[1]! } : { name, attr: attr[1]!, value };
  }
  return;
}

function attribute(el: Element, key: string, ctx: FunctionContext): string | undefined {
  for (const a of el.attrs) {
    ctx.counter.step(a.local.length + 1);
    if (!a.ns && a.local === key) return a.value;
  }
  return;
}

// A positional predicate counts siblings with the selected name, even
// on a descendant search. Never allocate from a predicate or a node id.
function addChildren(
  nodes: Element['children'],
  step: Step,
  out: Element[],
  ctx: FunctionContext
): void {
  let count = 0;
  let last: Element | undefined;
  for (const node of nodes) {
    ctx.counter.step(1);
    if (node.type !== 'element') continue;
    ctx.counter.step(node.local.length);
    if (step.name !== '*' && node.local !== step.name) continue;
    if (step.attr !== undefined) {
      const text = attribute(node, step.attr, ctx);
      if (text === undefined) continue;
      ctx.counter.step(text.length);
      if (step.value !== undefined && step.value !== text) continue;
    }
    count++;
    if (step.at === 'last') last = node;
    else if (step.at === undefined || step.at === count) out.push(node);
  }
  if (last) out.push(last);
}

export function selectXml(xml: string, path: string, ctx: FunctionContext): StackValue {
  if (xml.length > MAX_TEXT || path.length > 512) return skip();
  ctx.counter.step(xml.length + path.length);
  const parsed = parseXmlPart('input.xml', xml, { maxBytes: 131072, maxElements: 2048 });
  if (!parsed.ok)
    return ['too-large', 'too-deep', 'too-many-elements', 'invalid-limits'].includes(parsed.reason)
      ? skip()
      : invalid();
  const root = parsed.part.root;
  const query = path.trim();
  if (!query || query === '/' || query.endsWith('/')) return invalid();
  if (!query.startsWith('/')) return skip();
  const deep = query.startsWith('//');
  const parts = query.slice(deep ? 2 : 1).split('/');
  if (parts.length > 24) return skip();
  const tail = parts.at(-1)!;
  const attr = tail.startsWith('@') ? tail.slice(1) : undefined;
  const textOnly = tail === 'text()';
  if (attr !== undefined && !simple.test(attr)) return skip();
  if (textOnly || attr !== undefined) parts.pop();
  if (!parts.length && !deep) return invalid();

  // Record document order. A path can match a node and one of its
  // descendants. The next step can then return their children out of order.
  const all: Element[] = [];
  const stack = [root];
  while (stack.length) {
    const node = stack.pop()!;
    ctx.counter.step(1 + node.children.length + node.attrs.length);
    if (node.ns || node.nsDecls.length || node.attrs.some((a) => !!a.ns)) return skip();
    all.push(node);
    for (let i = node.children.length - 1; i >= 0; i--) {
      const child = node.children[i]!;
      if (child.type === 'element') stack.push(child);
    }
  }
  let current: Element[] = parts.length ? [] : all;
  for (const [i, part] of parts.entries()) {
    const step = readStep(part);
    if (!step) return skip();
    const next: Element[] = [];
    if (!i) addChildren([root], step, next, ctx);
    const parents = i ? current : deep ? all : [];
    for (const parent of parents) addChildren(parent.children, step, next, ctx);
    current = next;
  }
  if (!current.length) return invalid();
  if (current.length > 1 && ctx.kind !== 'many' && attr === undefined && !textOnly) return skip();
  ctx.counter.step(current.length + all.length);
  const selected = new Set(current);
  const items: CalculatedValue[] = [];
  for (const node of all) {
    if (!selected.has(node)) continue;
    let text: string | undefined;
    if (attr !== undefined) text = attribute(node, attr, ctx);
    else {
      // The package reader retains significant leaf text. Do not
      // concatenate a mixed element after whitespace normalization.
      if (node.children.some((child) => child.type === 'element')) return skip();
      if (textOnly && !node.children.length) continue;
      text = '';
      for (const child of node.children) {
        if (child.type !== 'text') return skip();
        ctx.counter.step(child.value.length + 1);
        text += child.value;
      }
    }
    if (text === undefined) continue;
    ctx.counter.step(text.length + 1);
    items.push({ kind: 'string', text });
    if (items.length > 1 && ctx.kind !== 'many') return skip();
  }
  if (!items.length) return invalid();
  if (items.length === 1) return items[0]!;
  return { kind: 'array', rows: items.length, cols: 1, items };
}
