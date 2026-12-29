/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The extra discrete family of the server formula engine (server-workbook-calculation task
// 4.4): BINOM.DIST, BINOM.DIST.RANGE, BINOM.INV, HYPGEOM.DIST, NEGBINOM.DIST, POISSON.DIST and
// PERMUTATIONA, extension names that spell calculations of ECMA-376 Part 1, 18.17.7
// (`profile.ts`). The connected writer selects the supported signatures.
//
// - The entries plug into the connected function table (`EvalContext.functions`) only for a
//   caller that states an explicit profile. Without a profile that accepts the exact signature
//   text of a function, its entry refuses each call with `function-not-calculated` and its name,
//   before it evaluates an argument.
// - A function name with the prefix `_xlfn.`, the saved spelling of an extension, names the same
//   entry (design D2 of `workbook-formulas`): the parser removes the prefix.
// - Each parameter takes one value (`discrete/args.ts`). No result is an array, so nothing
//   spills.
// - The family reads only its arguments and the run counter: no clock, no sample, no state.
import { unsupported } from '../../../formula/formula-values';
import type { FunctionEntry } from '../../functions';
import { binomDist, binomDistRange, binomInv } from './binomial';
import { hypgeomDist, negbinomDist, poissonDist } from './counts';
import { permutationa } from './permutationa';
import { accepts, type ExtraDiscreteFunction, type ExtraDiscreteProfile } from './profile';

export {
  FUNCTIONS,
  profileOf,
  SIGNATURES,
  type ExtraDiscreteFunction,
  type ExtraDiscreteProfile,
} from './profile';

/** The options of the family. */
export interface ExtraDiscreteOptions {
  /** The signatures that the caller accepts. With none, no entry calculates. */
  readonly profile?: ExtraDiscreteProfile;
}

/** An entry that refuses each call before it evaluates an argument. */
function refusing(name: string, of: FunctionEntry): FunctionEntry {
  const refusal = () => unsupported('function-not-calculated', name);
  return {
    min: of.min,
    max: of.max,
    kind: of.kind,
    start: () => ({ next: () => undefined, take: () => undefined, value: refusal }),
  };
}

/** Keep the handler for each accepted signature explicit. */
export function entries(options: ExtraDiscreteOptions = {}): ReadonlyMap<string, FunctionEntry> {
  const entry = (name: ExtraDiscreteFunction, handler: FunctionEntry): [string, FunctionEntry] => [
    name,
    accepts(options.profile, name) ? handler : refusing(name, handler),
  ];
  return new Map([
    entry('BINOM.DIST', binomDist()),
    entry('BINOM.DIST.RANGE', binomDistRange()),
    entry('BINOM.INV', binomInv()),
    entry('HYPGEOM.DIST', hypgeomDist()),
    entry('NEGBINOM.DIST', negbinomDist()),
    entry('POISSON.DIST', poissonDist()),
    entry('PERMUTATIONA', permutationa()),
  ]);
}
