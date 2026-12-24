/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The statistical extensions use the same argument and array boundaries
// as ECMA-376 Part 1, 18.17.2.4 and 18.17.2.7. FORECAST (18.17.7.126)
// keeps its separate linear regression contract. A confidence result is
// the radius, with the normal quantile from 18.17.7.232 (NORMSINV).
import { errorValue, numberResult, type Stop } from '../../../formula/formula-values';
import { eager, MANY, type FunctionEntry } from '../../functions/table';
import { single, firstStop } from '../extra-text/args';
import { inverseNormal, REFUSED } from '../extra-normal/kernels';
import { numberOf, notCalculated } from '../text/args';
import { timeline, integral } from './timeline';
import { fit, season, prediction, radius, statistic } from './model';

import type { Calendar } from '../calendar/serial';
function entry(name: string, calendar: Calendar): FunctionEntry {
  const interval = name === 'FORECAST.ETS.CONFINT';
  const stat = name === 'FORECAST.ETS.STAT';
  const detect = name === 'FORECAST.ETS.SEASONALITY';
  const target = !stat && !detect;
  const index = target ? 1 : 0;
  const min = detect ? 2 : 3;
  const option = detect ? 2 : interval ? 4 : 3;
  const completion = option + Number(!detect);
  return {
    ...eager(min, completion + 2, MANY, (args, fc) => {
      const { counter } = fc;
      const invalid = () => errorValue('#NUM!');
      const refuse = () => notCalculated(name);
      const stop = firstStop(args);
      if (stop) return stop;
      function value(at: number, otherwise: number): number | Stop {
        const v = args[at];
        return v == null ? otherwise : numberOf(single(v, fc, name), counter);
      }
      const date = target ? value(0, 0) : 0;
      if (typeof date !== 'number') return date;
      const type = stat ? value(2, 0) : 0;
      if (typeof type !== 'number') return type;
      if (stat && (!Number.isInteger(type) || type < 1 || type > 8)) return invalid();
      const confidence = interval ? value(3, 0.95) : 0.95;
      if (typeof confidence !== 'number') return confidence;
      if (!(confidence > 0 && confidence < 1)) return invalid();
      const cycles = detect ? 1 : value(option, 1);
      if (typeof cycles !== 'number') return cycles;
      if (!Number.isInteger(cycles) || cycles < 0 || cycles > 8760) return invalid();
      const fill = value(completion, 1);
      if (typeof fill !== 'number') return fill;
      if (fill !== 0 && fill !== 1) return invalid();
      const grouping = value(completion + 1, 0);
      if (typeof grouping !== 'number') return grouping;
      if (!Number.isInteger(grouping) || grouping < 0 || grouping > 7) return invalid();
      const sample = timeline(args[index]!, args[index + 1]!, fill, grouping, fc, name, calendar);
      if (!('values' in sample)) return sample;
      const { last, step, values } = sample;
      const point = target && sample.unit ? sample.unit(date) : date;
      if (point === undefined) return refuse();
      if (target && point < last) return invalid();
      const horizon = target ? integral((point - last) / step) : 0;
      if (horizon === undefined) return refuse();
      if (cycles > 1 && 2 * cycles > values.length) return invalid();
      if (stat && type === 8) return sample.unit ? refuse() : numberResult(step);
      if (target && horizon === 0) return numberResult(interval ? 0 : values.at(-1)!);

      // Normalize by a power of two before fitting to bound the squares
      // of large residuals without losing precision in small series.
      counter.step(values.length);
      const max = values.reduce((m, v) => Math.max(m, Math.abs(v)), 0);
      const scale = max === 0 ? 1 : 2 ** Math.min(1023, Math.floor(Math.log2(max)));
      if (!Number.isFinite(scale)) return invalid();
      const y = values.map((v) => v / scale);
      const period = cycles === 1 ? season(y, counter) : cycles;
      if (period === undefined || period > 8760) return refuse();
      if (detect) return numberResult(period);
      const model = fit(y, period, scale, counter);
      if (!model) return refuse();
      if (stat) {
        const result = statistic(model, type);
        return result === undefined ? refuse() : numberResult(result);
      }
      if (!interval) return numberResult(prediction(model, horizon));
      if (model.squared === 0) return numberResult(0);
      // Read the lower tail to retain small probabilities at high confidence.
      const z = inverseNormal((1 - confidence) / 2, counter);
      return z === REFUSED ? refuse() : numberResult(radius(model, horizon, -z));
    }),
    empty: min,
  };
}
export const forecastEntries = (
  calendar: Calendar
): readonly (readonly [string, FunctionEntry])[] =>
  ['FORECAST.ETS', 'FORECAST.ETS.CONFINT', 'FORECAST.ETS.SEASONALITY', 'FORECAST.ETS.STAT'].map(
    (name) => [name, entry(name, calendar)] as const
  );
