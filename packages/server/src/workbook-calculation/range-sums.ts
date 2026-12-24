/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ECMA-376 Part 1, 18.17.7.306, 18.17.2.3 and 18.3.1.40
// (x:f, CT_CellFormula). A numeric sum of one direct reference depends
// on the values in that rectangle. Each reader retains its own graph edge,
// including gaps. A name, expression or second argument can change that rule.
// A structured reference that the graph bound is a rectangle too (x:table,
// CT_Table, 18.5.1.2). A new table range binds each reader again.
import type { Binding } from './bindings';
import type { GraphBudget } from './budget';

const MAX_SUMS = 1024;

// The schedule resolves all fixed inputs before a reader runs. Discard
// the map after each pass. A later pass can change a dynamic prerequisite.
export class RangeSums {
  readonly #values = new Map<string, number>();

  key(binding: Binding, budget: GraphBudget): string | undefined {
    const { tree, inputs, type } = binding;
    if (
      !binding.available ||
      type === 'array' ||
      type === 'dataTable' ||
      !tree ||
      tree.nodes.length !== 2 ||
      inputs.length !== 1
    )
      return;
    const call = tree.nodes[tree.root]!;
    if (call.kind !== 'call' || call.name !== 'SUM' || call.args.length !== 1) return;
    const i = call.args[0];
    if (i == null) return;
    const { kind } = tree.nodes[i]!;
    if (kind !== 'reference' && kind !== 'structured') return;
    const input = inputs[0]!;
    if (input.areas.length !== 1 || input.sheet.length > 128) return;
    const { top, left, bottom, right } = input.areas[0]!;
    if (top === bottom && left === right) return;
    budget.step();
    // All coordinates are bounded integers. Only the last field contains text.
    return `${top},${left},${bottom},${right},${input.sheet}`;
  }

  get(key: string): number | undefined {
    return this.#values.get(key);
  }

  set(key: string, value: number) {
    if (this.#values.size < MAX_SUMS) this.#values.set(key, value);
  }
}
