/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The extra F family of the server formula engine (server task 4.4): F.DIST, F.DIST.RT, F.INV,
// F.INV.RT and F.TEST, extension names that spell the F calculations of ECMA-376 Part 1,
// 18.17.7.118, 18.17.7.121 and 18.17.7.128 (`profile.ts`, `calls.ts`). The entries plug
// into the connected function table (`EvalContext.functions`) only for a caller that states an
// explicit profile. The map grants no status in the function register.
//
// - Without a profile that accepts the exact signature text of a function, its entry refuses each
//   call with `function-not-calculated` and its name, before it evaluates an argument.
// - A function name with the prefix `_xlfn.`, the saved spelling of an extension, names the same
//   entry (design D2 of `workbook-formulas`): the parser removes the prefix.
// - No result is an array, so nothing spills.
// - A call that the profile accepts but that is open (`ExtraFGap`) also gives
//   `function-not-calculated` with its name; `options.onOpen` receives the gap first.
// - The family reads no clock and no sample. Each kernel term and each search step counts on the
//   run counter (`distributions/special.ts`, `distributions/inverse.ts`), so the run limits bound
//   every call.
import { unsupported } from '../../../formula/formula-values';
import type { StackValue } from '../../evaluate';
import type { FunctionArg, FunctionContext, FunctionEntry } from '../../functions';
import { eager, ONE, type ArgumentKind } from '../../functions/table';
import { fDist, fDistRt, fInv, fTest, type Outcome } from './calls';
import { accepts, type ExtraFFunction, type ExtraFGap, type ExtraFProfile } from './profile';

export {
  profileOf,
  SIGNATURES,
  type ExtraFFunction,
  type ExtraFGap,
  type ExtraFProfile,
} from './profile';

/** The options of the family. */
export interface ExtraFOptions {
  /** The signatures that the caller accepts. With none, no entry calculates. */
  readonly profile?: ExtraFProfile;
  /** Called with the gap of each open call, before the call refuses. For diagnostics only. */
  readonly onOpen?: (name: ExtraFFunction, gap: ExtraFGap) => void;
}

const notCalculated = (name: string) => unsupported('function-not-calculated', name);

/** The parameter kinds of F.TEST: two arrays. */
const DATA = (): ArgumentKind => 'many';

/** An entry that refuses each call before it evaluates an argument. */
function refusing(
  name: string,
  count: number,
  kind: (index: number) => ArgumentKind
): FunctionEntry {
  const base = eager(count, count, kind, () => notCalculated(name));
  return {
    ...base,
    start: () => ({
      next: () => undefined,
      take: () => undefined,
      value: () => notCalculated(name),
    }),
  };
}

/** The entries of the family, by folded name. */
export function entries(options: ExtraFOptions = {}): ReadonlyMap<string, FunctionEntry> {
  const { profile, onOpen } = options;
  const entry = (
    name: ExtraFFunction,
    count: number,
    kind: (index: number) => ArgumentKind,
    compute: (args: readonly FunctionArg[], context: FunctionContext) => Outcome
  ): FunctionEntry => {
    if (!accepts(profile, name)) return refusing(name, count, kind);
    return eager(count, count, kind, (args, context): StackValue => {
      const outcome = compute(args, context);
      if (outcome.kind !== 'open') return outcome;
      onOpen?.(name, outcome.gap);
      return notCalculated(name);
    });
  };
  return new Map<string, FunctionEntry>([
    ['F.DIST', entry('F.DIST', 4, ONE, fDist)],
    ['F.DIST.RT', entry('F.DIST.RT', 3, ONE, fDistRt)],
    ['F.INV', entry('F.INV', 3, ONE, (args, context) => fInv(args, context, 'lower'))],
    ['F.INV.RT', entry('F.INV.RT', 3, ONE, (args, context) => fInv(args, context, 'upper'))],
    ['F.TEST', entry('F.TEST', 2, DATA, fTest)],
  ]);
}
