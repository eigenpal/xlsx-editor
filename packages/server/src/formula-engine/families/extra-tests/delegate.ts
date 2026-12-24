/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The calls of the extra-tests family that reuse an entry of the distributions family. A reused
// entry reads its arguments in its own order and counts its own steps. Only its refusal changes:
// a `function-not-calculated` result that names the reused entry names the extension call.
import type { StackValue } from '../../evaluate';
import type { FunctionArg, FunctionContext, FunctionEntry } from '../../functions/table';
import { entries as distributions } from '../distributions';
import { refuse } from '../distributions/args';

/** The entries of the distributions family that this family reuses, by folded name. */
const REUSED = distributions();

/** The reused entry of the distributions family with this folded name. */
export function reused(name: string): FunctionEntry {
  const entry = REUSED.get(name);
  if (entry === undefined) throw new Error(`no distributions entry ${name}`);
  return entry;
}

/** A result of the entry `from`, with a refusal that names `from` renamed to `to`. */
export function renamed(result: StackValue, from: string, to: string): StackValue {
  return result.kind === 'unsupported' &&
    result.reason === 'function-not-calculated' &&
    result.subject === from
    ? refuse(to)
    : result;
}

/**
 * The entry of the extension call `name` that is the reused entry `from` with the same arguments:
 * the same counts, parameter kinds and argument order.
 */
export function alias(name: string, from: string): FunctionEntry {
  const entry = reused(from);
  return {
    min: entry.min,
    max: entry.max,
    ...(entry.empty === undefined ? {} : { empty: entry.empty }),
    kind: (index) => entry.kind(index),
    start(count, context) {
      const call = entry.start(count, context);
      return {
        next: () => call.next(),
        take: (index, value) => call.take(index, value),
        value: () => renamed(call.value(), from, name),
      };
    },
  };
}

/**
 * The value of the reused entry `from` for arguments that the extension call `name` has already
 * read and converted: each one is a number or a logical value, so the reused entry reads no
 * reference again and counts no conversion step again.
 */
export function callReused(
  name: string,
  from: string,
  args: readonly FunctionArg[],
  context: FunctionContext
): StackValue {
  const call = reused(from).start(args.length, context);
  for (let index = call.next(); index !== undefined && index < args.length; index = call.next())
    call.take(index, args[index]!);
  return renamed(call.value(), from, name);
}
