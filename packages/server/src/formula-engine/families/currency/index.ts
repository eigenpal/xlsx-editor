/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ECMA-376 Part 1, 18.17.2.4 (arguments), 18.17.3 (calculation),
// 18.17.7.278 (ROUND). The extension and its precision choices are
// covered in writer-currency.test.ts. No exchange service is contacted.
import { asciiUpper, errorValue, numberResult, toLogical } from '../../../formula/formula-values';
import { roundHalfAway } from '../../functions/math';
import { eager, MANY, type FunctionEntry } from '../../functions/table';
import { firstStop, single } from '../extra-text/args';
import { numberOf, textOf } from '../text/args';

// National units per euro, followed by the number of places for a result.
// The fixed rates come from Article 1 of Regulation 2866/98.
// https://eur-lex.europa.eu/eli/reg/1998/2866/2026-01-01/eng
const rates = new Map<string, readonly [number, number]>([
  ['EUR', [1, 2]],
  ['BEF', [40.3399, 0]],
  ['LUF', [40.3399, 0]],
  ['DEM', [1.95583, 2]],
  ['ESP', [166.386, 0]],
  ['FRF', [6.55957, 2]],
  ['IEP', [0.787564, 2]],
  ['ITL', [1936.27, 0]],
  ['NLG', [2.20371, 2]],
  ['ATS', [13.7603, 2]],
  ['PTE', [200.482, 0]],
  ['FIM', [5.94573, 2]],
  ['GRD', [340.75, 0]],
  ['SIT', [239.64, 2]],
]);

const conversion: FunctionEntry = {
  ...eager(3, 5, MANY, (args, context) => {
    const inputs = args.map((a) => single(a, context, 'EUROCONVERT'));
    const stop = firstStop(inputs);
    if (stop) return stop;
    const { counter } = context;
    const value = numberOf(inputs[0]!, counter);
    if (typeof value !== 'number') return value;
    const source = textOf(inputs[1]!, counter);
    if (typeof source !== 'string') return source;
    const target = textOf(inputs[2]!, counter);
    if (typeof target !== 'string') return target;
    if (source.length !== 3 || target.length !== 3) return errorValue('#VALUE!');
    const from = asciiUpper(source);
    const to = asciiUpper(target);
    const a = rates.get(from);
    const b = rates.get(to);
    if (!a || !b) return errorValue('#VALUE!');

    const flag = inputs[3];
    if (flag?.kind === 'unsupported') return flag;
    const full = flag == null ? false : toLogical(flag);
    if (typeof full !== 'boolean') return full;
    const digits = inputs[4] == null ? undefined : numberOf(inputs[4], counter);
    if (digits !== undefined) {
      if (typeof digits !== 'number') return digits;
      if (!Number.isInteger(digits) || digits < 3) return errorValue('#VALUE!');
    }
    if (from === to) return numberResult(value);
    let euro = value / a[0];
    if (!Number.isFinite(euro)) return errorValue('#NUM!');
    // Only a conversion into euros uses an intermediate precision.
    // Keep significant digits here and decimal places at the destination.
    if (from !== 'EUR' && digits !== undefined && digits < 15 && euro !== 0) {
      const exponent = Number(Math.abs(euro).toExponential(14).split('e')[1]);
      euro = roundHalfAway(euro, digits - exponent - 1);
    }
    const result = euro * b[0];
    return numberResult(full ? result : roundHalfAway(result, b[1]));
  }),
  empty: 3,
};

export const currencyEntries: readonly (readonly [string, FunctionEntry])[] = [
  ['EUROCONVERT', conversion],
];
