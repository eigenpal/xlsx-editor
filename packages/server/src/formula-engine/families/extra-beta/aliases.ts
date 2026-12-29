/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The dotted names of the extra beta family whose argument list is that of a legacy function of
// ECMA-376 Part 1, 18.17.7: GAMMA.DIST as GAMMADIST (18.17.7.131), GAMMALN.PRECISE as GAMMALN
// (18.17.7.133), EXPON.DIST as EXPONDIST (18.17.7.114) and WEIBULL.DIST as WEIBULL (18.17.7.346).
//
// The dotted names have no subclause. Each one takes the entry of its legacy function, with the
// same argument kinds, conversions, ranges, errors and work bounds. A refusal of the legacy entry
// names the dotted function instead, so a refusal reports the name that the formula called.
import { unsupported } from '../../../formula/formula-values';
import type { StackValue } from '../../evaluate';
import type { FunctionEntry } from '../../functions/table';
import { entries as discreteEntries } from '../discrete';
import { entries as distributionEntries } from '../distributions';

/** A refusal of `from` named as `to`; every other value unchanged. */
function renamed(value: StackValue, from: string, to: string): StackValue {
  if (value.kind === 'unsupported' && value.reason === 'function-not-calculated')
    return value.subject === from ? unsupported('function-not-calculated', to) : value;
  return value;
}

/** The entry `entry` of `from`, whose refusals name `to`. */
export function alias(entry: FunctionEntry, from: string, to: string): FunctionEntry {
  return {
    ...entry,
    start(count, context) {
      const call = entry.start(count, context);
      return {
        next: () => call.next(),
        take: (index, value) => call.take(index, value),
        value: () => renamed(call.value(), from, to),
      };
    },
  };
}

/** The legacy entry of a name, or an error when the family that holds it does not. */
function legacy(map: ReadonlyMap<string, FunctionEntry>, name: string): FunctionEntry {
  const entry = map.get(name);
  if (entry === undefined) throw new Error(`no legacy entry ${name}`);
  return entry;
}

/** The dotted entries that take a legacy entry, by folded name. */
export function aliasEntries(): [string, FunctionEntry][] {
  const distributions = distributionEntries();
  const discrete = discreteEntries();
  return [
    ['GAMMA.DIST', alias(legacy(distributions, 'GAMMADIST'), 'GAMMADIST', 'GAMMA.DIST')],
    ['GAMMALN.PRECISE', alias(legacy(distributions, 'GAMMALN'), 'GAMMALN', 'GAMMALN.PRECISE')],
    ['EXPON.DIST', alias(legacy(discrete, 'EXPONDIST'), 'EXPONDIST', 'EXPON.DIST')],
    ['WEIBULL.DIST', alias(legacy(discrete, 'WEIBULL'), 'WEIBULL', 'WEIBULL.DIST')],
  ];
}
