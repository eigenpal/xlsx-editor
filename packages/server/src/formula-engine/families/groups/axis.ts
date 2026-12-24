/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Row and column groups in a temporary array (ECMA-376 Part 1,
// 18.17.2.4 and 18.17.2.7). Only materialized positions enter the index.
// See writer-groups.test.ts for field order, labels and totals.
import {
  asciiUpper,
  errorValue,
  unsupported,
  type CalculatedValue as Value,
  type Stop,
} from '../../../formula/formula-values';
import type { RunCounter } from '../../engine-limits';
import { notCalculated, type Block } from '../rearrange/grid';

export const label = (text: string): Value => ({ kind: 'string', text });
export const blank = label('');
type Key = number | string | boolean;

export interface Group {
  readonly id: number;
  readonly keys: Key[];
  readonly labels: Value[];
  readonly rows: number[];
}

export interface Axis {
  readonly entries: Group[];
  readonly byRow: Map<number, Group>;
  readonly total: Group;
}

// Key type is significant. Numeric text stays distinct from a number.
// Keep original labels for display. Fold only text with a verified order.
export function keyOf(value: Value, counter: RunCounter): Key | Stop {
  if (value.kind === 'error') return value;
  if (value.kind !== 'string') return value.value;
  counter.step(value.text.length + 1);
  if (!/^[0-9A-Za-z ]*$/.test(value.text)) return unsupported('text-locale');
  return asciiUpper(value.text);
}

interface Node {
  children: Map<Key, Node>;
  group?: Group;
}

export function axis(data: Block, selected: number[], counter: RunCounter): Axis | Stop {
  const entries: Group[] = [];
  const byRow = new Map<number, Group>();
  const root: Node = { children: new Map() };
  const total: Group = { id: -1, keys: [], labels: [label('Total')], rows: selected };
  for (const row of selected) {
    const keys: Key[] = [];
    const labels: Value[] = [];
    let node = root;
    for (let c = 0; c < data.cols; c++) {
      counter.step();
      const index = row * data.cols + c;
      if (data.blank[index]) return notCalculated('group-field');
      const value = data.items[index]!;
      const key = keyOf(value, counter);
      if (typeof key === 'object') return key;
      keys.push(key);
      labels.push(value);
      let child = node.children.get(key);
      if (!child) {
        child = { children: new Map() };
        node.children.set(key, child);
      }
      node = child;
    }
    if (!node.group) {
      node.group = { id: entries.length, keys, labels, rows: [] };
      entries.push(node.group);
    }
    byRow.set(row, node.group);
    node.group.rows.push(row);
  }
  return { entries, byRow, total };
}

function rank(key: Key) {
  return typeof key === 'number' ? 0 : typeof key === 'string' ? 1 : 2;
}
function compare(a: Key, b: Key, counter: RunCounter) {
  counter.step(1 + (typeof a === 'string' ? a.length : 0) + (typeof b === 'string' ? b.length : 0));
  if (typeof a !== typeof b) return rank(a) - rank(b);
  return a === b ? 0 : a < b ? -1 : 1;
}

export function order(
  axis: Axis,
  fields: number,
  sort: number,
  totals: number,
  hierarchy: boolean,
  counter: RunCounter,
  metric: (group: Group, index: number) => Value | Stop
): Group[] | Stop {
  const pos = Math.abs(sort) - 1;
  if (pos < 0 || !Number.isInteger(pos)) return errorValue('#VALUE!');
  if (Math.abs(totals) > 1) return notCalculated('group-subtotals');
  const keys = new Map<number, Key>();
  for (const group of axis.entries) {
    counter.step();
    if (pos < fields) keys.set(group.id, group.keys[pos]!);
    else {
      const value = metric(group, pos - fields);
      if (value.kind === 'unsupported' || value.kind === 'error') return value;
      const key = keyOf(value, counter);
      if (typeof key === 'object') return key;
      keys.set(group.id, key);
    }
  }
  const ordered = axis.entries.slice();
  ordered.sort((a, b) => {
    const previous = hierarchy ? Math.min(pos, fields - 1) : 0;
    for (let k = 0; k < previous; k++) {
      const diff = compare(a.keys[k]!, b.keys[k]!, counter);
      if (diff) return diff;
    }
    const diff = compare(keys.get(a.id)!, keys.get(b.id)!, counter);
    if (diff) return sort < 0 ? -diff : diff;
    for (let k = previous; k < fields; k++) {
      const tie = compare(a.keys[k]!, b.keys[k]!, counter);
      if (tie) return tie;
    }
    return 0;
  });
  if (totals > 0) ordered.push(axis.total);
  if (totals < 0) ordered.unshift(axis.total);
  return ordered;
}
