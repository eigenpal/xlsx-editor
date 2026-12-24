/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The bond family of the server formula engine (ECMA-376 Part 1, 18.17.7): day counts,
// coupon dates, accrued interest, discounted securities, Treasury bills and periodic bonds.
import type { FunctionEntry } from '../../functions/table';
import { bondEntry } from './args';
import type { Calendar } from '../calendar/serial';
import { datesFor, type DateSystem } from './calendar';
import { accrint, COUPON_PICKS, couponValue, duration, mduration, price, yieldOf } from './coupon';
import { oddfprice, oddfyield, oddlprice, oddlyield } from './odd';
import {
  accrintm,
  disc,
  intrate,
  pricedisc,
  pricemat,
  received,
  tbilleq,
  tbillprice,
  tbillyield,
  yielddisc,
  yieldmat,
} from './discount';

/** The options of the family. */
export interface BondOptions {
  /**
   * The date system of the workbook: `date1904` of `CT_WorkbookPr` (ECMA-376 Part 1, 18.2.28).
   * False, the schema default, is the 1900 system.
   */
  readonly date1904?: boolean;
  readonly calendar?: Calendar;
}

const cache = new Map<DateSystem, ReadonlyMap<string, FunctionEntry>>();

/** The entries of the bond family for one date system, by folded name. */
export function entries(options: BondOptions = {}): ReadonlyMap<string, FunctionEntry> {
  const d = datesFor(options);
  const known = cache.get(d);
  if (known) return known;
  const map = new Map<string, FunctionEntry>([
    ['ACCRINT', bondEntry('ACCRINT', 6, 7, [4, 6], d, accrint)],
    ['ACCRINTM', bondEntry('ACCRINTM', 3, 5, [3, 4], d, accrintm)],
    ['DISC', bondEntry('DISC', 4, 5, [4], d, disc)],
    ['INTRATE', bondEntry('INTRATE', 4, 5, [4], d, intrate)],
    ['PRICEDISC', bondEntry('PRICEDISC', 4, 5, [4], d, pricedisc)],
    ['RECEIVED', bondEntry('RECEIVED', 4, 5, [4], d, received)],
    ['YIELDDISC', bondEntry('YIELDDISC', 4, 5, [4], d, yielddisc)],
    ['PRICEMAT', bondEntry('PRICEMAT', 5, 6, [5], d, pricemat)],
    ['YIELDMAT', bondEntry('YIELDMAT', 5, 6, [5], d, yieldmat)],
    ['TBILLEQ', bondEntry('TBILLEQ', 3, 3, [], d, tbilleq)],
    ['TBILLPRICE', bondEntry('TBILLPRICE', 3, 3, [], d, tbillprice)],
    ['TBILLYIELD', bondEntry('TBILLYIELD', 3, 3, [], d, tbillyield)],
    ['PRICE', bondEntry('PRICE', 6, 7, [6], d, price)],
    ['YIELD', bondEntry('YIELD', 6, 7, [6], d, yieldOf)],
    ['DURATION', bondEntry('DURATION', 5, 6, [5], d, duration)],
    ['MDURATION', bondEntry('MDURATION', 5, 6, [5], d, mduration)],
    ['ODDFPRICE', bondEntry('ODDFPRICE', 8, 9, [8], d, oddfprice)],
    ['ODDFYIELD', bondEntry('ODDFYIELD', 8, 9, [8], d, oddfyield)],
    ['ODDLPRICE', bondEntry('ODDLPRICE', 7, 8, [7], d, oddlprice)],
    ['ODDLYIELD', bondEntry('ODDLYIELD', 7, 8, [7], d, oddlyield)],
    ...Object.entries(COUPON_PICKS).map(
      ([name, pick]) => [name, bondEntry(name, 3, 4, [3], d, couponValue(pick))] as const
    ),
  ]);
  cache.set(d, map);
  return map;
}
