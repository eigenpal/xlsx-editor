/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The evaluator of the formula engine (designs D1 and D3 of the change `workbook-formulas`, task
// 3.3): the operators of ECMA-376 Part 1, 18.17.2.2, on the values of D3, over the tree of the
// parser (design D2).
//
// Security (AGENTS.md, "Security"): a chain of operators can be as deep as the token count, so
// the evaluator never recurses on the tree. It walks the tree from the root with an explicit
// stack of frames, and keeps its values on a second stack. Each node counts one step against
// the step cap before the walk reads it (design D6), and so does each code unit that a text
// comparison or a text conversion reads. A run that reaches a cap gives `Limit`, never a part of
// its results.
//
// The references and names of the tree (cell references, names, structured references, the
// reference operators, and a sheet-qualified `#REF!`) go to a `ReferenceReader`, which task 4.1
// adds with the range reads of design D4. Until task 6.1, each function call gives
// `function-not-calculated`, with the function name as its subject (design D7). The `&`
// operator is in the text group of task 6.3, with the text step count and the text cap (design
// D5), so until then it gives `function-not-calculated` with the subject `&`: an unsupported
// result, never a value. The case file expects these cases as `pending` (`calc-cases.ts`).
import { parseFormulaText, type FormulaNode, type FormulaTree } from '../formula/parser';
import {
  compareValues,
  errorValue,
  firstStop,
  isFormulaError,
  numberResult,
  toNumber,
  unsupported,
  type CalculatedValue,
  type ComparisonOperator,
  type FormulaError,
  type FormulaResult,
  type OperandValue,
  type Unsupported,
} from '../formula/formula-values';
import { CapReached, type Limit, type RunCounter } from './engine-limits';
import { subjectText } from './reasons';
import type { CellArea, SheetId } from './source';

/** A reference value: the areas of one sheet that a reference or a reference operator names. */
export interface Reference {
  readonly kind: 'reference';
  readonly sheet: SheetId;
  readonly areas: readonly CellArea[];
}

/** A value on the stack of the evaluator: an operand, an unsupported result, or a reference. */
export type StackValue = OperandValue | Unsupported | Reference;

/** The nodes that a `ReferenceReader` evaluates. */
export type ReferenceNode = Extract<
  FormulaNode,
  { kind: 'reference' | 'name' | 'structured' | 'range' | 'intersect' | 'union' }
>;

/**
 * The reference side of an evaluation (design D4, task 4.1). `node` gives the value of a
 * reference node, with the values of its operands. `scalar` gives the one value of a reference
 * where one value is expected. `sheetError` gives the value of a sheet-qualified `#REF!`. Each
 * counts its own steps on the counter of the evaluation.
 */
export interface ReferenceReader {
  node(node: ReferenceNode, operands: readonly StackValue[]): StackValue;
  scalar(reference: Reference): OperandValue | Unsupported;
  sheetError(node: Extract<FormulaNode, { kind: 'error' }>): OperandValue | Unsupported;
}

/** What one evaluation reads: the formula cell, the counter of the run, and the reference side. */
export interface EvalContext {
  readonly sheet: SheetId;
  readonly row: number;
  readonly col: number;
  readonly counter: RunCounter;
  readonly references: ReferenceReader;
}

/** Whether a node is a value operator of two operands: it reads one value of each, in order. */
const readsLeftFirst = (node: FormulaNode): boolean => node.kind === 'binary' && node.op !== '&';

/** Each comparison operator of 18.17.2.2. */
const COMPARISONS: ReadonlySet<string> = new Set(['=', '<>', '<', '<=', '>', '>=']);

/** The operands of a node that the evaluator reads, in order. A call reads none until task 6.1. */
function childrenOf(node: FormulaNode): readonly number[] {
  switch (node.kind) {
    case 'prefix':
    case 'percent':
      return [node.operand];
    case 'binary':
      // `&` reads no operand until task 6.3.
      return node.op === '&' ? [] : [node.left, node.right];
    case 'range':
    case 'intersect':
    case 'union':
      return [node.left, node.right];
    default:
      return [];
  }
}

/** One value where one value is expected: a reference gives its implicit intersection (D4). */
function scalarOf(value: StackValue, context: EvalContext): OperandValue | Unsupported {
  return value.kind === 'reference' ? context.references.scalar(value) : value;
}

/** A number of a value in a number context, counting the code units of a text that it reads. */
function numberOf(value: OperandValue, context: EvalContext) {
  if (value.kind === 'string') context.counter.step(value.text.length);
  return toNumber(value);
}

/** The arithmetic of 18.17.2.2 on two numbers (design D3). */
function arithmetic(op: '^' | '*' | '/' | '+' | '-', a: number, b: number): CalculatedValue {
  switch (op) {
    case '+':
      return numberResult(a + b);
    case '-':
      return numberResult(a - b);
    case '*':
      return numberResult(a * b);
    case '/':
      // 18.17.3: a division by zero is #DIV/0!.
      return b === 0 ? errorValue('#DIV/0!') : numberResult(a / b);
    case '^':
      // 18.17.2.2 gives no rule for 0^0 or 0^-1. The measured record holds 1 and #NUM!
      // (`PowZeroZero`, `PowZeroNegative`, design D5); the double power gives 1 and an infinity,
      // which is #NUM!. A result that is not finite, or not a number, is #NUM! (18.17.5.4).
      return numberResult(a ** b);
  }
}

/** The value of one node from the values of its operands. */
function apply(
  node: FormulaNode,
  operands: readonly StackValue[],
  context: EvalContext
): StackValue {
  switch (node.kind) {
    case 'number':
      return numberResult(node.value);
    case 'string':
      return { kind: 'string', text: node.text };
    case 'boolean':
      return { kind: 'boolean', value: node.value };
    case 'error':
      if (node.sheet) return context.references.sheetError(node);
      // An error constant outside 18.17.3, such as one that a later version of a consumer writes,
      // is no value of the grammar of this engine: the formula is unreadable (design D7).
      return isFormulaError(node.code) ? errorValue(node.code) : unsupported('unreadable-formula');
    case 'array': {
      // An array constant where one value is expected gives its first element (18.17.2.4, D4).
      // An error item outside 18.17.3, in any place of the array, makes it unreadable (D7). Each
      // item that the check reads is one step, before it reads the item (design D6).
      for (let at = 0; at < node.items.length; at += 1) {
        context.counter.step();
        const item = node.items[at]!;
        if (item.kind === 'error' && !isFormulaError(item.code))
          return unsupported('unreadable-formula');
      }
      const first = node.items[0]!;
      if (first.kind === 'error') return errorValue(first.code as FormulaError);
      return first.kind === 'number' ? numberResult(first.value) : first;
    }
    case 'call':
      return unsupported('function-not-calculated', subjectText(node.name));
    case 'reference':
    case 'name':
    case 'structured':
    case 'range':
    case 'intersect':
    case 'union':
      return context.references.node(node, operands);
    case 'prefix':
    case 'percent': {
      const value = scalarOf(operands[0]!, context);
      if (value.kind === 'unsupported' || value.kind === 'error') return value;
      // A prefix `+`, which the grammar check of core reads (design D2) and 18.17.2.2 does not
      // define, keeps its operand: its value and its kind, and an empty operand stays empty, so
      // an empty result is 0. A measurement of each kind of operand holds this reading.
      if (node.kind === 'prefix' && node.op === '+') return value;
      const n = numberOf(value, context);
      if (typeof n !== 'number') return n;
      // `-` negates, and `%` divides by 100 (18.17.2.2).
      return numberResult(node.kind === 'percent' ? n / 100 : -n);
    }
    case 'binary': {
      if (node.op === '&') return unsupported('function-not-calculated', '&');
      const left = scalarOf(operands[0]!, context);
      const right = scalarOf(operands[1]!, context);
      if (COMPARISONS.has(node.op)) {
        // A text compares with a text, or with an empty operand read as "" (design D3): each
        // code unit that the comparison reads is a step, before it reads them.
        const text = (v: OperandValue | Unsupported) => (v.kind === 'string' ? v.text.length : 0);
        if (
          (left.kind === 'string' && (right.kind === 'string' || right.kind === 'empty')) ||
          (left.kind === 'empty' && right.kind === 'string')
        )
          context.counter.step(text(left) + text(right));
        return compareValues(node.op as ComparisonOperator, left, right);
      }
      const stop = firstStop(left, right);
      if (stop) return stop;
      // The left operand converts first, so `"abc"/0` is #VALUE! (18.17.2.2).
      const a = numberOf(left as OperandValue, context);
      if (typeof a !== 'number') return a;
      const b = numberOf(right as OperandValue, context);
      if (typeof b !== 'number') return b;
      return arithmetic(node.op as '^' | '*' | '/' | '+' | '-', a, b);
    }
  }
}

/** One frame of the walk: a node, and the count of its operands that are on the value stack. */
interface Frame {
  readonly node: FormulaNode;
  readonly children: readonly number[];
  next: number;
}

/**
 * The result of a formula tree at the cell of the context. The walk evaluates each operand of a
 * node before the node, left to right, with explicit stacks. A result that is a reference gives
 * its implicit intersection, and an empty result is 0 (design D3).
 */
export function evaluateTree(tree: FormulaTree, context: EvalContext): FormulaResult | Limit {
  const frames: Frame[] = [];
  const values: StackValue[] = [];
  const open = (index: number) => {
    // The step of a node counts before the walk reads the node, so a run at its cap reads no
    // node more (design D6).
    context.counter.step();
    const node = tree.nodes[index]!;
    frames.push({ node, children: childrenOf(node), next: 0 });
  };
  try {
    open(tree.root);
    while (frames.length > 0) {
      const frame = frames[frames.length - 1]!;
      if (frame.next < frame.children.length) {
        // A value operator reads its left operand before it walks its right one, so the inputs
        // are read in the order of the formula text (design D6, "Inputs").
        if (frame.next === 1 && readsLeftFirst(frame.node))
          values.push(scalarOf(values.pop()!, context));
        open(frame.children[frame.next]!);
        frame.next += 1;
        continue;
      }
      frames.pop();
      const operands = values.splice(values.length - frame.children.length);
      values.push(apply(frame.node, operands, context));
    }
    const result = scalarOf(values[0]!, context);
    // A text result counts against the text cap of the run (design D6).
    if (result.kind === 'string') context.counter.text(result.text.length);
    return result.kind === 'empty' ? numberResult(0) : result;
  } catch (error) {
    if (error instanceof CapReached) return { status: 'limit', cap: error.cap };
    throw error;
  }
}

/** The result of formula text (without `=`): `unreadable-formula` when it does not parse. */
export function evaluateFormula(text: string, context: EvalContext): FormulaResult | Limit {
  const read = parseFormulaText(text);
  if (!read.ok) return unsupported('unreadable-formula');
  return evaluateTree(read.tree, context);
}
