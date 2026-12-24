/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The engineering functions of ECMA-376 Part 1, 18.17.7, as entries of the function table of
// the formula engine (`functions/table.ts`). A caller passes the map as the connected function
// table of an evaluation, which overrides the built-in table (`functions/index.ts`, `callEntry`).
//
// - Radix conversions: `radix.ts`. DELTA, GESTEP, ERF and ERFC: `error-function.ts`.
// - Bessel functions: `bessel.ts`. CONVERT: `convert-units.ts`.
// - COMPLEX and the IM functions: `complex.ts`, with the complex text of `complex-text.ts`.
//
// A mode without evidence is not calculated (`function-not-calculated`), never guessed. Each
// file names its own gaps.
import type { FunctionEntry } from '../../functions/table';
import { besselEntries } from './bessel';
import { bitwiseExtensions } from './bitwise';
import { complexEntries, complexExtensions } from './complex';
import type { CoefficientMode } from './complex-text';
import { convertEntries } from './convert-units';
import { errorFunctionEntries, errorFunctionExtensions } from './error-function';
import { radixEntries } from './radix';

/** The options of the engineering entries. Each is off by default. */
export interface EngineeringOptions {
  /**
   * Read and write complex coefficients with a fraction or an exponent: the lexical form of
   * ECMA-376 Part 1, 18.17.5.3, written with 15 significant digits. ECMA-376 does not fix the
   * number text inside a complex number, and the engine refuses a text that can depend on the
   * locale. So without this option a coefficient other than an integer below 10^15 gives
   * `text-conversion`. A caller sets it only when its workbook calculation states period
   * decimals.
   */
  readonly decimalCoefficients?: boolean;
  /**
   * Add the extension names BITAND, BITOR, BITXOR, BITLSHIFT, BITRSHIFT, ERF.PRECISE,
   * ERFC.PRECISE, IMCOSH, IMCOT, IMCSC, IMCSCH, IMSEC, IMSECH, IMSINH and IMTAN. ECMA-376 has no
   * subclause for them: each follows the mathematical definition of its name only. The connected
   * writer sets this option (`workbook-calculation/writer-functions.ts`).
   */
  readonly extensions?: boolean;
}

/** The entries of the engineering functions, by folded name. */
export function entries(options: EngineeringOptions = {}): ReadonlyMap<string, FunctionEntry> {
  const mode: CoefficientMode = options.decimalCoefficients ? 'lexical' : 'integer';
  const groups: ReadonlyMap<string, FunctionEntry>[] = [
    radixEntries(),
    errorFunctionEntries(),
    besselEntries(),
    convertEntries(),
    complexEntries(mode),
  ];
  if (options.extensions)
    groups.push(errorFunctionExtensions(), complexExtensions(mode), bitwiseExtensions());
  const map = new Map<string, FunctionEntry>();
  for (const group of groups) for (const [name, entry] of group) map.set(name, entry);
  return map;
}
