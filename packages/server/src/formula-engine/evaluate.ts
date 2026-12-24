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
// adds with the range reads of design D4. A function call goes to the function table of design
// D5 (`functions/`): the walk evaluates the arguments that the function asks for, in its order,
// each with the kind of its parameter, and a function outside the table gives
// `function-not-calculated`, with the function name as its subject (design D7). The `&`
// operator converts with the text group of task 6.3 (`functions/text.ts`), which counts each
// code unit that it writes as a step (design D5, D6).
import {
  parseFormulaText,
  type ArrayItem,
  type FormulaNode,
  type FormulaTree,
} from '../formula/parser';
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
import { mapOperator, operatorGrid } from './array-operators';
import { cellResult, entity, plain } from './families/fields/metadata';
import { isLocalArray, resolveLocal, type LocalScope } from './lexical';
import { CapReached, type Limit, type RunCounter } from './engine-limits';
import {
  callEntry,
  type ArgumentKind,
  type FunctionCall,
  type FunctionContext,
  type FunctionEntry,
} from './functions';
import { joinText } from './functions/text';
import { ARRAY_OPERATION, isMultiValue, type ParameterKind } from './range-reads';
import type { SharedRanges } from './criteria/shared-ranges';
import type { CellArea, SheetId } from './source';

/** A reference value: the areas of one sheet that a reference or a reference operator names. */
export interface Reference {
  readonly kind: 'reference';
  readonly sheet: SheetId;
  /** Each area retains the spelling of its own sheet prefix for input diagnostics. */
  readonly areas: readonly (CellArea & { readonly prefix?: string })[];
}

/** The value of an array constant in an argument that takes several values (18.17.2.1). */
export interface ArrayValue {
  /** A single requested item of a larger array. Only its immediate INDEX reads it. */
  readonly selectedAt?: { readonly row: number; readonly col: number };
  readonly kind: 'array';
  readonly rows: number;
  readonly cols: number;
  readonly items: readonly CalculatedValue[];
}

/**
 * A value on the stack of the evaluator: an operand, an unsupported result, a reference, or an
 * array.
 */
export type StackValue = OperandValue | Unsupported | Reference | ArrayValue;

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
  /** The reads of a function that shares the scan of an area with the other calls of a pass. */
  readonly areas?: AreaReader;
  readonly order?: import('./source').SheetOrder | undefined;
  inspectFormula?(sheet: SheetId, row: number, col: number): import('./source').FormulaInspection;
  phonetic?(sheet: SheetId, row: number, col: number): string | undefined;
  node(node: ReferenceNode, operands: readonly StackValue[]): StackValue;
  /**
   * Visit each value of a value: each existing cell of a reference in sheet order, each item of
   * an array, or the value itself, one step each, with its row and column: in the sheet for a
   * reference, in the array for an array, 0 and 0 for one value. A visit that gives `false`
   * stops the walk. Stops at the first unsupported input and gives it.
   */
  values(
    value: StackValue,
    visit: (value: OperandValue, row: number, col: number) => unknown
  ): Unsupported | undefined;
  scalar(reference: Reference): OperandValue | Unsupported;
  sheetError(node: Extract<FormulaNode, { kind: 'error' }>): OperandValue | Unsupported;
}

/**
 * The reads of one area, for a scan that several calls share. A scan reports no input of the
 * formula. Each call then reports the part of the area that its own result depends on.
 */
export interface AreaReader {
  /**
   * Visit each existing cell of an area in sheet order, one step each, and one for the area. The
   * value is undefined for a cell with no result. `settled` is false when a later step of the
   * same pass can still give that result. A visit that gives `false` stops the walk.
   */
  scan(
    sheet: SheetId,
    area: Reference['areas'][number],
    visit: (row: number, col: number, value: OperandValue | undefined, settled: boolean) => unknown
  ): void;
  /** Report the area as an input, through one cell when the call stopped there. */
  observe(sheet: SheetId, area: Reference['areas'][number], row?: number, col?: number): void;
  /** Read the cell with no result that stops this call, and report the input through it. */
  refuse(sheet: SheetId, area: Reference['areas'][number], row: number, col: number): Unsupported;
}

/** What one evaluation reads: the formula cell, the counter of the run, and the reference side. */
export interface EvalContext {
  readonly local?: LocalScope | undefined;
  /** Charge the arguments and all calls of a local array function together. */
  readonly localWork?:
    ((name: string, run: () => StackValue | undefined) => StackValue | undefined) | undefined;
  readonly samples?: ((site: number, offset: number) => number) | undefined;
  readonly mode?: FunctionContext['mode'];
  readonly rowFacts?: FunctionContext['rowFacts'];
  readonly functions?: ReadonlyMap<string, FunctionEntry>;
  readonly sheet: SheetId;
  readonly row: number;
  readonly col: number;
  readonly counter: RunCounter;
  readonly references: ReferenceReader;
  /** Range nodes that require a dynamic endpoint. A lazy branch may never open them. */
  readonly dynamicRanges?: Uint8Array | undefined;
  /** The now of the run, a serial date-time (18.17.4.1), as the caller gives it (design D1). */
  readonly now?: number;
  /** The scans that the conditional calls of one pass share. */
  readonly shared?: SharedRanges;
}

/** Whether a node is a value operator of two operands: it reads one value of each, in order. */
const readsLeftFirst = (node: FormulaNode): boolean => node.kind === 'binary';

/** Each comparison operator of 18.17.2.2. */
const COMPARISONS: ReadonlySet<string> = new Set(['=', '<>', '<', '<=', '>', '>=']);

/** The operands of a node that the evaluator reads, in order. A call reads none until task 6.1. */
function childrenOf(node: FormulaNode): readonly number[] {
  switch (node.kind) {
    case 'prefix':
    case 'percent':
      return [node.operand];
    case 'binary':
      return [node.left, node.right];
    case 'range':
    case 'intersect':
    case 'union':
      return [node.left, node.right];
    default:
      return [];
  }
}

/**
 * One value where one value is expected: a reference gives its implicit intersection, and an
 * array its first element (18.17.2.4, design D4).
 */
function scalarOf(value: StackValue, context: EvalContext): OperandValue | Unsupported {
  if (value.kind === 'reference') return context.references.scalar(value);
  return value.kind === 'array' ? value.items[0]! : value;
}

/**
 * The value of an operand of an operator. In an argument that takes several values, an operand
 * of several values makes the operation element by element: `array-operation` (design D4).
 */
function operandOf(value: StackValue, kind: ParameterKind, context: EvalContext) {
  if (entity(value)) return errorValue('#VALUE!');
  if (kind === 'many' && isMultiValue(value)) return ARRAY_OPERATION;
  return scalarOf(value, context);
}

/**
 * The value of a function argument by the kind of its parameter (`functions/table.ts`), in an
 * argument of `kind`.
 */
function argumentOf(
  value: StackValue,
  parameter: ArgumentKind,
  kind: ParameterKind,
  context: EvalContext
): StackValue {
  switch (parameter) {
    case 'many':
      return value;
    case 'own':
      return kind === 'many' ? value : scalarOf(value, context);
    case 'cell':
      return value.kind === 'reference'
        ? scalarOf(value, context)
        : operandOf(value, kind, context);
    case 'one':
      return operandOf(value, kind, context);
  }
}

/** An item of an array constant as a value. Each error item is one of 18.17.3, as `apply` checks. */
function itemValue(item: ArrayItem): CalculatedValue {
  if (item.kind === 'error') return errorValue(item.code as FormulaError);
  return item.kind === 'number' ? numberResult(item.value) : item;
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
  kind: ParameterKind,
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
      // In an argument that takes several values it stays an array. An error item outside
      // 18.17.3, in any place of the array, makes it unreadable (D7). Each item is one step,
      // before the one pass that reads it, and converts it in an array that stays (design D6).
      const items: CalculatedValue[] = [];
      for (let at = 0; at < node.items.length; at += 1) {
        context.counter.step();
        const item = node.items[at]!;
        if (item.kind === 'error' && !isFormulaError(item.code))
          return unsupported('unreadable-formula');
        if (kind === 'many') items.push(itemValue(item));
      }
      if (kind === 'one') return itemValue(node.items[0]!);
      return { kind: 'array', rows: node.rows, cols: node.cols, items };
    }
    case 'call':
      // A call never reaches here: `open` gives a call its own frame, or its value (D5, D7).
      throw new Error('a call has no operator value');
    case 'reference':
    case 'name':
    case 'structured':
    case 'range':
    case 'intersect':
    case 'union':
      return context.references.node(node, operands);
    case 'prefix':
    case 'percent': {
      const value = operandOf(operands[0]!, kind, context);
      if (value.kind === 'unsupported' || value.kind === 'error') return value;
      // A prefix `+`, which the grammar check of core reads (design D2) and 18.17.2.2 does not
      // define, keeps its operand: its value and its kind, and an empty operand stays empty, so
      // an empty result is 0. A measurement of each kind of operand holds this reading.
      if (node.kind === 'prefix' && node.op === '+')
        return value.kind === 'empty' ? value : plain(value);
      const n = numberOf(value, context);
      if (typeof n !== 'number') return n;
      // `-` negates, and `%` divides by 100 (18.17.2.2).
      return numberResult(node.kind === 'percent' ? n / 100 : -n);
    }
    case 'binary': {
      const left = operandOf(operands[0]!, kind, context);
      const right = operandOf(operands[1]!, kind, context);
      // `&` converts each operand to text (18.17.2.2), with the text group (task 6.3).
      if (node.op === '&') return joinText(left, right, context.counter);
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

/**
 * One frame of the walk: a node, the kind of the argument that it is in, and the count of its
 * operands that are on the value stack.
 */
interface Frame {
  readonly node: FormulaNode;
  readonly kind: ParameterKind;
  readonly children: readonly number[];
  readonly elementwise?: boolean;
  left?: ReturnType<typeof operatorGrid>;
  next: number;
  /** The state of a call that the function table calculates. */
  readonly call?: CallState;
}

/** A call in progress: its entry, the call that takes its arguments, and the one being evaluated. */
interface CallState {
  readonly entry: FunctionEntry;
  readonly args: readonly (number | null)[];
  readonly call: FunctionCall;
  /** The argument being evaluated, or -1. */
  pending: number;
}

/** Only constant positions let the producer select an item before INDEX reads the positions.
 *  A row, a column, an expression or another consumer needs the ordinary array.
 */
function directUse(
  parent: CallState | undefined,
  tree: FormulaTree,
  counter: RunCounter
): FunctionContext['arrayUse'] {
  if (!parent || parent.pending !== 0) return undefined;
  const { args, entry } = parent;
  if (entry.arrayInput === 'sum' && args.length === 1) return { kind: 'sum' };
  if (entry.arrayInput !== 'item' || args.length !== 3) return undefined;
  counter.step(2);
  const position = (at: number | null | undefined) => {
    const node = at == null ? undefined : tree.nodes[at];
    return node?.kind === 'number' && node.value > 0 && Number.isSafeInteger(node.value)
      ? node.value
      : undefined;
  };
  const row = position(args[1]),
    col = position(args[2]);
  return row !== undefined && col !== undefined ? { kind: 'item', row, col } : undefined;
}

/**
 * The value of the node at `index`, in an argument of `kind`. The walk evaluates each operand of
 * a node before the node, left to right, with explicit stacks; an operand is in the argument of
 * its operator. A count past a cap throws `CapReached`, which `evaluateTree` catches.
 */
export function evaluateValue(
  tree: FormulaTree,
  index: number,
  kind: ParameterKind,
  context: EvalContext
): StackValue {
  const frames: Frame[] = [];
  const values: StackValue[] = [];
  const open = (at: number, argument: ParameterKind, elementwise = false) => {
    // The step of a node counts before the walk reads the node, so a run at its cap reads no
    // node more (design D6).
    context.counter.step();
    const node = tree.nodes[at]!;
    // Check here, before either endpoint, so IF and IFERROR can skip the entire range
    // (ECMA-376 Part 1, 18.17.2.2, 18.17.7.147 and 18.17.7.148).
    if (node.kind === 'range' && context.dynamicRanges?.[at] === 1) {
      values.push(unsupported('outside-subset', 'dynamic-range'));
      return;
    }
    if (context.local && (node.kind === 'call' || node.kind === 'name')) {
      const local = context.local;
      const result =
        node.kind === 'call' && context.localWork && isLocalArray(node.name)
          ? context.localWork(node.name, () =>
              resolveLocal(tree, at, node, argument, context, local, evaluateValue)
            )
          : resolveLocal(tree, at, node, argument, context, local, evaluateValue);
      if (result !== undefined) {
        // A local array must reach a consumer intact. A single cache
        // cannot describe its remaining values (18.17.2.7).
        values.push(argument === 'one' && isMultiValue(result) ? ARRAY_OPERATION : result);
        return;
      }
    }
    if (node.kind === 'call') {
      const entry = callEntry(node, context.functions);
      // A call that the engine does not calculate has its value now, and reads no argument.
      if (!('start' in entry)) {
        values.push(entry);
        return;
      }
      const references = context.references;
      const functionContext: FunctionContext = {
        arrayUse: entry.canProject
          ? directUse(frames.at(-1)?.call, tree, context.counter)
          : undefined,
        references,
        mode: context.mode,
        rowFacts: context.rowFacts,
        sample: context.samples ? (offset) => context.samples!(at, offset) : undefined,
        position: { sheet: context.sheet, row: context.row, col: context.col },
        counter: context.counter,
        values: (value, visit) => references.values(value, visit),
        kind: argument,
        ...(context.now === undefined ? {} : { now: context.now }),
        ...(context.shared === undefined ? {} : { shared: context.shared }),
      };
      const call = entry.start(node.args.length, functionContext);
      frames.push({
        node,
        kind: argument,
        children: [],
        next: 0,
        call: { entry, args: node.args, call, pending: -1 },
      });
      return;
    }
    // An array mask evaluates its operator tree position by position.
    // A nested call determines how to read each of its own arguments.
    frames.push({ node, kind: argument, children: childrenOf(node), next: 0, elementwise });
  };
  open(index, kind);
  while (frames.length > 0) {
    const frame = frames[frames.length - 1]!;
    const call = frame.call;
    if (call) {
      // An argument that takes one value reads it as it finishes, so the inputs are read in the
      // order of the formula text; in an argument that takes several values, a value of several
      // cells there is `array-operation` (design D4). The call takes each argument before the
      // walk opens the next one, so it reads the cells of a reference argument in that order
      // too, and the walk evaluates no argument after the value that stops it (design D6).
      if (call.pending >= 0) {
        let raw = values.pop()!;
        // A constructed entity can only enter a field operation as its
        // receiver or give its label to VALUETOTEXT. Refuse other uses
        // before a function can forward its marker as an ordinary result.
        if (raw.kind === 'unsupported' && entity(raw)) {
          const name = frame.node.kind === 'call' ? frame.node.name : '';
          if (
            call.pending !== 0 ||
            !(
              name.startsWith('.') ||
              name === 'FIELDVALUE' ||
              name === 'VALUETOTEXT' ||
              name === 'FORMATNUMBER'
            )
          )
            raw = unsupported('function-not-calculated', 'ENTITY');
        }
        call.call.take(
          call.pending,
          argumentOf(raw, call.entry.kind(call.pending), frame.kind, context)
        );
        call.pending = -1;
      }
      const next = call.call.next();
      if (next !== undefined) {
        const arg = call.args[next]!;
        // An empty argument has no node: the entry takes it as `null`, with no step.
        if (arg === null) {
          call.call.take(next, null);
          continue;
        }
        call.pending = next;
        open(
          arg,
          call.entry.kind(next) === 'many' ? 'many' : frame.kind,
          call.entry.elementwise?.includes(next)
        );
        continue;
      }
      frames.pop();
      values.push(call.call.value());
      continue;
    }
    if (frame.next < frame.children.length) {
      // A value operator reads its left operand before it walks its right one, so the inputs
      // are read in the order of the formula text (design D6, "Inputs").
      if (frame.next === 1 && readsLeftFirst(frame.node)) {
        if (frame.elementwise) frame.left = operatorGrid(values[values.length - 1]!, context);
        else values.push(operandOf(values.pop()!, frame.kind, context));
      }
      open(frame.children[frame.next]!, frame.kind, frame.elementwise);
      frame.next += 1;
      continue;
    }
    frames.pop();
    const operands = values.splice(values.length - frame.children.length);
    const op = frame.node;
    if (
      frame.elementwise &&
      (op.kind === 'binary' || op.kind === 'prefix' || op.kind === 'percent')
    ) {
      const first = frame.left ?? operatorGrid(operands[0]!, context);
      const second = op.kind === 'binary' ? operatorGrid(operands[1]!, context) : undefined;
      values.push(mapOperator(first, second, context, (args) => apply(op, args, 'one', context)));
    } else values.push(apply(op, operands, frame.kind, context));
  }
  return values[0]!;
}

/**
 * The result of a formula tree at the cell of the context: its value where one value is
 * expected. A result that is a reference gives its implicit intersection, and an empty result
 * is 0 (design D3). A cap gives `Limit` and no result.
 */
export function evaluateTree(tree: FormulaTree, context: EvalContext): FormulaResult | Limit {
  try {
    const result = scalarOf(evaluateValue(tree, tree.root, 'one', context), context);
    // A text result counts against the text cap of the run (design D6).
    if (result.kind === 'string') context.counter.text(result.text.length);
    return result.kind === 'empty' ? numberResult(0) : cellResult(result);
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
