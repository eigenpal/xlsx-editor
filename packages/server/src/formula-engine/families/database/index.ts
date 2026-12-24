/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The function entries of the database family (ECMA-376 Part 1, 18.17.7.77, 18.17.7.81,
// 18.17.7.82, 18.17.7.90, 18.17.7.92, 18.17.7.93, 18.17.7.97 to 18.17.7.100, 18.17.7.102, and
// 18.17.7.103). `database.ts` computes each call. A caller adds the entries to the functions of a
// connected evaluation; the shared function table does not hold them.
//
// Each parameter takes several values (18.17.2.4): the database and the criteria are references,
// and the field keeps a reference of several cells, so `database.ts` can refuse it. The field is
// required (18.17.7.77): a call with an empty field is not calculated. An open call gives
// `function-not-calculated` with the function name.
import { unsupported } from '../../../formula/formula-values';
import { eager, MANY, type FunctionEntry } from '../../functions/table';
import { databaseValue, type DatabaseGap, type DatabaseReduce } from './database';

export type { DatabaseGap } from './database';

/** The options of the entries. */
export interface DatabaseOptions {
  /** Called with the gap of each open call, before the call refuses. For diagnostics only. */
  readonly onOpen?: (name: string, gap: DatabaseGap) => void;
}

/** Each function of the family and what it computes. */
const REDUCES: readonly (readonly [string, DatabaseReduce])[] = [
  ['DAVERAGE', 'average'],
  ['DCOUNT', 'count'],
  ['DCOUNTA', 'counta'],
  ['DGET', 'get'],
  ['DMAX', 'max'],
  ['DMIN', 'min'],
  ['DPRODUCT', 'product'],
  ['DSTDEV', 'stdev'],
  ['DSTDEVP', 'stdevp'],
  ['DSUM', 'sum'],
  ['DVAR', 'var'],
  ['DVARP', 'varp'],
];

/** The function entries of the database family, by folded name. */
export function entries(options: DatabaseOptions = {}): ReadonlyMap<string, FunctionEntry> {
  const out = new Map<string, FunctionEntry>();
  for (const [name, reduce] of REDUCES) {
    const entry = eager(3, 3, MANY, (args, context) => {
      const value = databaseValue(reduce, args, context);
      if (value.kind !== 'open') return value;
      options.onOpen?.(name, value.gap);
      return unsupported('function-not-calculated', name);
    });
    out.set(name, entry);
  }
  return out;
}
