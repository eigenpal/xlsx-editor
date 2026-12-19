/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The child process of the stack test (`parser-operators.test.ts`). The test runs it with a
// small fixed call stack, so a parse that recursed once for each operator would overflow.
//   parse      parse 4,000 unary minus operators before a number and print the node count
//   recurse    the negative control: recurse once for each operator of the same chain
import { parseFormulaText } from '../parser';

const OPERATORS = 4000;
const chain = `${'-'.repeat(OPERATORS)}1`;

if (process.argv[2] === 'parse') {
  const read = parseFormulaText(chain);
  console.log(read.ok ? `nodes ${read.tree.nodes.length}` : `refused ${read.problem}`);
} else {
  const recurse = (i: number): number => (i >= OPERATORS ? 1 : -recurse(i + 1));
  console.log(`value ${recurse(0)}`);
}
