/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The extension names of the extra ranks family that are other spellings of a function with a
// subclause (server-workbook-calculation task 4.4): MODE.SNGL is MODE (ECMA-376
// Part 1, 18.17.7.219), PERCENTILE.INC is PERCENTILE (Part 1, 18.17.7.248), QUARTILE.INC is
// QUARTILE (Part 1, 18.17.7.264), and RANK.EQ is RANK (Part 1, 18.17.7.269). ECMA-376 defines none
// of the four names. This engine gives each one the behavior of its base function.
//
// Each alias runs the entry of its base function from the order statistics family, unchanged: the
// same argument kinds, reads, work and results. Only a refusal that the base call makes itself
// (`function-not-calculated` with the base name) names the alias. A refusal that an argument
// gives, such as a nested call of the base function, keeps its own subject.
import type { StackValue } from '../../evaluate';
import type { FunctionEntry } from '../../functions/table';
import { LIST_FUNCTIONS } from '../order-statistics/list-functions';
import { POSITION_FUNCTIONS } from '../order-statistics/positions';
import { notCalculated } from './shared';

/** The entry `base` of the order statistics family under the name `name`. */
export function alias(name: string, base: string, entry: FunctionEntry): FunctionEntry {
  return {
    ...entry,
    start(count, context) {
      const call = entry.start(count, context);
      const taken = new Set<StackValue>();
      return {
        next: () => call.next(),
        take(index, value) {
          if (value !== null) taken.add(value);
          call.take(index, value);
        },
        value() {
          const r = call.value();
          const own =
            r.kind === 'unsupported' &&
            r.reason === 'function-not-calculated' &&
            r.subject === base &&
            !taken.has(r);
          return own ? notCalculated(name) : r;
        },
      };
    },
  };
}

/** The base entry of `name` in `map`; a missing base is a build error, never a silent gap. */
function baseOf(map: ReadonlyMap<string, FunctionEntry>, name: string): FunctionEntry {
  const entry = map.get(name);
  if (!entry) throw new Error(`extra ranks: the base function ${name} is missing`);
  return entry;
}

/** The aliases, by folded name. */
export const ALIASES: ReadonlyMap<string, FunctionEntry> = new Map<string, FunctionEntry>([
  ['MODE.SNGL', alias('MODE.SNGL', 'MODE', baseOf(LIST_FUNCTIONS, 'MODE'))],
  [
    'PERCENTILE.INC',
    alias('PERCENTILE.INC', 'PERCENTILE', baseOf(POSITION_FUNCTIONS, 'PERCENTILE')),
  ],
  ['QUARTILE.INC', alias('QUARTILE.INC', 'QUARTILE', baseOf(POSITION_FUNCTIONS, 'QUARTILE'))],
  ['RANK.EQ', alias('RANK.EQ', 'RANK', baseOf(POSITION_FUNCTIONS, 'RANK'))],
]);
