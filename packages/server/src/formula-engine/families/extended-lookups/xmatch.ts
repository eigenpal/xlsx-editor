/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// XMATCH takes the lookup value, a line of keys, a match mode (0 when absent) and a
// search mode (1 when absent). The result is the 1-based position of the key that the search
// finds, or #N/A when it finds none.
//
// - Every argument is evaluated, then they stop the call as an operator's operands do (design
//   D3): an unsupported argument first, then the leftmost error.
// - A line of several rows and columns, several areas, an empty lookup value, a mode outside
//   the codes of `search.ts` and a missing required argument are refused.
import { errorValue, numberResult, type OperandValue } from '../../../formula/formula-values';
import { eager, type ArgumentKind, type FunctionEntry } from '../../functions/table';
import { notCalculated, one, stopOf } from '../references/values';
import { lineOf, MATCH_CODES, modeArg, REFUSED, search, SEARCH_CODES } from './search';

const NAME = 'XMATCH';

export const XMATCH: FunctionEntry = {
  empty: 2,
  ...eager(
    2,
    4,
    (index): ArgumentKind => (index === 1 ? 'many' : 'one'),
    (args, context) => {
      const lookup = one(args[0]);
      const keys = args[1]!;
      const matchArg = args[2] == null ? undefined : one(args[2]);
      const searchArg = args[3] == null ? undefined : one(args[3]);
      const stop = stopOf([lookup, keys, matchArg, searchArg]);
      if (stop) return stop;
      const line = lineOf(keys);
      if (!line) return notCalculated(NAME);
      const match = matchArg === undefined ? 'exact' : modeArg(matchArg, MATCH_CODES);
      if (match === REFUSED) return notCalculated(NAME);
      if (typeof match !== 'string') return match;
      const direction = searchArg === undefined ? 'forward' : modeArg(searchArg, SEARCH_CODES);
      if (direction === REFUSED) return notCalculated(NAME);
      if (typeof direction !== 'string') return direction;
      const at = search(lookup as OperandValue, line, match, direction, context);
      if (at === REFUSED) return notCalculated(NAME);
      if (typeof at !== 'number') return at;
      return at < 0 ? errorValue('#N/A') : numberResult(at + 1);
    }
  ),
};
