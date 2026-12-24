/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Z.TEST of the extra normal family (server-workbook-calculation task 4.4). It has no subclause in
// ECMA-376 Part 1, 18.17.7. It is the ZTEST call of the normal family (`normal/ztest.ts`,
// 18.17.7.356), with two changes:
//
// - A refusal of ZTEST names Z.TEST.
// - ZTEST gives #NUM! for a sigma of 0 or less, as 18.17.7.356 states (and an empty sigma reads
//   as 0). No subclause states the error of Z.TEST, so that input is refused. A #NUM! that an
//   argument holds still passes through: the call keeps the first error that it takes, so only a
//   #NUM! that ZTEST makes is refused. The #DIV/0! of a sample of one number or of equal numbers is
//   the division by zero of design D3, and stays.
import type { StackValue } from '../../evaluate';
import type { FunctionArg, FunctionEntry } from '../../functions/table';
import { refuse } from '../distributions/args';
import { ZTEST_ENTRIES } from '../normal/ztest';

const NAME = 'Z.TEST';
const ZTEST = new Map(ZTEST_ENTRIES).get('ZTEST')!;

/** Whether an argument carries a #NUM! that the call can return as it is. */
const carriesNum = (value: FunctionArg) =>
  value !== null && value.kind === 'error' && value.code === '#NUM!';

/** The ZTEST entry, with its refusals and its own #NUM! named for Z.TEST. */
export const Z_TEST: FunctionEntry = {
  min: ZTEST.min,
  max: ZTEST.max,
  ...(ZTEST.empty === undefined ? {} : { empty: ZTEST.empty }),
  kind: (index) => ZTEST.kind(index),
  start(count, context) {
    const call = ZTEST.start(count, context);
    let given = false;
    return {
      next: () => call.next(),
      take(index, value) {
        if (carriesNum(value)) given = true;
        call.take(index, value);
      },
      value(): StackValue {
        const out = call.value();
        if (out.kind === 'unsupported' && out.reason === 'function-not-calculated')
          return refuse(NAME);
        if (out.kind === 'error' && out.code === '#NUM!' && !given) return refuse(NAME);
        return out;
      },
    };
  },
};

/** The Z.TEST entry, by folded name. */
export const ZTEST_ENTRY: readonly [string, FunctionEntry] = [NAME, Z_TEST];
