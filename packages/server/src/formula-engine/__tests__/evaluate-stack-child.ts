/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The child process of the evaluator stack test (`evaluate.test.ts`). The test runs it with a
// small fixed call stack, so an evaluation that recursed once for each operator would overflow.
//   evaluate   parse and evaluate 4,000 unary minus operators before a number, print the value
//   recurse    the negative control: evaluate the same tree with a recursive walk
import { parseFormulaText, type FormulaTree } from '../../formula/parser';
import { RunCounter, resolveEngineLimits } from '../engine-limits';
import { evaluateTree } from '../evaluate';

const chain = `${'-'.repeat(4000)}1`;
const read = parseFormulaText(chain);
if (!read.ok) throw new Error('parse');
const counter = new RunCounter(resolveEngineLimits());
const refuse = () => {
  throw new Error('no reference');
};

if (process.argv[2] === 'evaluate') {
  const result = evaluateTree(read.tree, {
    sheet: 'S',
    row: 0,
    col: 0,
    counter,
    references: { node: refuse, scalar: refuse, sheetError: refuse, values: refuse },
  });
  console.log(
    `value ${'status' in result ? result.status : 'value' in result ? result.value : result.kind} steps ${counter.steps}`
  );
} else {
  const walk = (tree: FormulaTree, i: number): number => {
    const node = tree.nodes[i]!;
    return node.kind === 'prefix' ? -walk(tree, node.operand) : 1;
  };
  console.log(`value ${walk(read.tree, read.tree.root)}`);
}
