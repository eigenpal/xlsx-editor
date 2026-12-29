/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// CONVERT (ECMA-376 Part 1, 18.17.7.48): a number from one unit to another unit of the same
// category. The subclause lists the unit strings and the prefixes, case-sensitive. It states
// #N/A for a string that is not one of its defined values, for two categories, and for a prefix
// on a unit that supports none. So a string outside its tables, such as `Pa` or `mph`, is #N/A.
//
// The subclause names each unit but gives a factor for few of them. Each factor here has one of
// these sources, and a unit with none is not calculated:
//
// - stated: the subclause gives the factor, in a table (`Pica`, `ml`) or in an example (`yd` is
//   0.9144 m, a day is 86400 s, 0 K is -273.15 C). Two examples print 914.4000003 and
//   91.44000003 for a yard in `mm` and `cm`. They disagree with 0.9144 m, which the `m` and the
//   `km` examples give and which is the exact international yard. The meter value decides;
// - definition: the base unit of a category, and a unit that is an exact multiple of it, or of a
//   stated unit, by its definition alone: `in` (1/36 yd), `ft` (1/3 yd), `mi` (1760 yd), `Nmi`
//   (1852 m), `mn`, `hr`, `ang`, `Wh`, `e` (erg), `dy` (dyne), `ga` (gauss) and `F`. The example
//   of `mi` to `Nmi` agrees with these.
//
// The avoirdupois units have two sources that disagree. The example of 10 `ozm` gives
// 283.4951521 g, but the international pound of 453.59237 g gives 283.49523125 g. So:
//
// - `ozm` to a metric mass follows the stated example;
// - `lbm` to and from `ozm` is 16 exactly, because the avoirdupois pound has 16 ounces by
//   definition, whatever the mass of either;
// - `lbm` to a metric mass is not calculated. 16 stated ounces are 453.59224336 g, which is not
//   the international pound, and the subclause gives no factor that decides.
//
// A unit whose name alone does not fix a factor, such as `atm`, `BTU`, `cal`, `eV` or `hp`, is not
// calculated. Neither is a liquid measure other than `l`, `lt` and `ml`. The table prints factors
// for the others, but as informative values: some have a tolerance of 0.025 percent (`gal`,
// `tsp`), some are rounded (`US_gal`), and some look exact (`imperial_gal`, `metric_cup`).
//
// A prefix is a power of ten from the prefix table, for "any metric unit". A unit outside the
// metric system takes none (#N/A). Where the subclause does not say whether a unit is metric,
// such as `atm`, `mmHg`, `hp`, `C` or `cal`, a prefixed form is not calculated.
import { errorValue, numberResult, type Stop } from '../../../formula/formula-values';
import { eager, ONE, type FunctionEntry } from '../../functions/table';
import { coefficient, ratio } from '../reductions/binary';
import { firstStopOf, notCalculated, numberOf, textOf } from './engineering-args';

type Category =
  | 'mass'
  | 'distance'
  | 'time'
  | 'pressure'
  | 'force'
  | 'energy'
  | 'power'
  | 'magnetism'
  | 'temperature'
  | 'liquid';

/** Whether a unit takes a prefix: yes, no (#N/A), or open (not calculated). */
type Prefixable = 'yes' | 'no' | 'open';

/** An exact ratio: num / den. */
type Ratio = readonly [bigint, bigint];

interface Unit {
  readonly category: Category;
  readonly prefix: Prefixable;
  /** The size of the unit in the base unit. Undefined for a unit with no evidence for it. */
  readonly factor?: Ratio;
  /** The scale of a temperature, whose zero is not that of the other scales. */
  readonly degrees?: 'C' | 'F' | 'K';
  /** The exact count of avoirdupois ounces in the unit. */
  readonly ounces?: bigint;
}

const u = (category: Category, prefix: Prefixable, factor?: Ratio): Unit =>
  factor === undefined ? { category, prefix } : { category, prefix, factor };
const f = (num: bigint, den = 1n): Ratio => [num, den];

const CELSIUS: Unit = { ...u('temperature', 'open', f(1n)), degrees: 'C' };
const FAHRENHEIT: Unit = { ...u('temperature', 'no', f(1n)), degrees: 'F' };
const KELVIN: Unit = { ...u('temperature', 'yes', f(1n)), degrees: 'K' };

/** The unit strings of 18.17.7.48, by exact spelling. */
const UNITS: ReadonlyMap<string, Unit> = new Map<string, Unit>([
  // Weight and mass. Base: g.
  ['g', u('mass', 'yes', f(1n))],
  ['lbm', { ...u('mass', 'no'), ounces: 16n }],
  ['ozm', { ...u('mass', 'no', f(2834951521n, 10n ** 8n)), ounces: 1n }], // stated example
  ['sg', u('mass', 'no')],
  ['u', u('mass', 'open')],
  // Distance. Base: m.
  ['ang', u('distance', 'open', f(1n, 10n ** 10n))],
  ['ft', u('distance', 'no', f(3048n, 10000n))],
  ['in', u('distance', 'no', f(254n, 10000n))],
  ['m', u('distance', 'yes', f(1n))],
  ['mi', u('distance', 'no', f(1609344n, 1000n))],
  ['Nmi', u('distance', 'no', f(1852n))],
  ['Pica', u('distance', 'no', f(254n, 720000n))], // stated: 1/72 inch
  ['yd', u('distance', 'no', f(9144n, 10000n))], // stated example
  // Time. Base: sec.
  ['day', u('time', 'open', f(86400n))], // stated example
  ['hr', u('time', 'open', f(3600n))],
  ['mn', u('time', 'open', f(60n))],
  ['sec', u('time', 'yes', f(1n))],
  ['yr', u('time', 'open')],
  // Pressure. Base: the pascal.
  ['at', u('pressure', 'open')],
  ['atm', u('pressure', 'open')],
  ['mmHg', u('pressure', 'open')],
  ['P', u('pressure', 'yes', f(1n))],
  ['p', u('pressure', 'yes', f(1n))],
  // Force. Base: the newton.
  ['dy', u('force', 'open', f(1n, 100000n))],
  ['dyn', u('force', 'open', f(1n, 100000n))],
  ['lbf', u('force', 'no')],
  ['N', u('force', 'yes', f(1n))],
  // Energy. Base: the joule.
  ['BTU', u('energy', 'no')],
  ['btu', u('energy', 'no')],
  ['c', u('energy', 'open')],
  ['cal', u('energy', 'open')],
  ['e', u('energy', 'open', f(1n, 10000000n))],
  ['ev', u('energy', 'open')],
  ['eV', u('energy', 'open')],
  ['flb', u('energy', 'no')],
  ['HPh', u('energy', 'open')],
  ['hh', u('energy', 'open')],
  ['J', u('energy', 'yes', f(1n))],
  ['Wh', u('energy', 'yes', f(3600n))],
  ['wh', u('energy', 'yes', f(3600n))],
  // Power. Base: the watt.
  ['H', u('power', 'open')],
  ['hp', u('power', 'open')],
  ['W', u('power', 'yes', f(1n))],
  ['w', u('power', 'yes', f(1n))],
  // Magnetism. Base: the tesla.
  ['ga', u('magnetism', 'open', f(1n, 10000n))],
  ['T', u('magnetism', 'yes', f(1n))],
  // Temperature. Each factor is 1: a factor converts within one scale only, such as K to mK.
  ['C', CELSIUS],
  ['cel', CELSIUS],
  ['F', FAHRENHEIT],
  ['fah', FAHRENHEIT],
  ['K', KELVIN],
  ['kel', KELVIN],
  // Liquid measure. Base: the liter.
  ['l', u('liquid', 'yes', f(1n))],
  ['lt', u('liquid', 'yes', f(1n))],
  ['ml', u('liquid', 'open', f(1n, 1000n))], // stated: 1/1000 l
  // Measures of the United States and the United Kingdom.
  ...[
    'cup',
    'gal',
    'imperial_gal',
    'AU_gal',
    'CA_gal',
    'GB_gal',
    'imperial_oz',
    'AU_oz',
    'CA_oz',
    'GB_oz',
    'imperial_pt',
    'AU_pt',
    'CA_pt',
    'GB_pt',
    'uk_pt',
    'imperial_qt',
    'AU_qt',
    'CA_qt',
    'GB_qt',
    'oz',
    'pt',
    'us_pt',
    'qt',
    'tbs',
    'tsp',
    'US_cup',
    'US_gal',
    'US_oz',
    'US_pt',
    'US_qt',
    'US_tbs',
    'US_tsp',
  ].map((name) => [name, u('liquid', 'no')] as const),
  // Measures with a metric size only. The subclause does not say whether they are metric units.
  ...[
    'AU_tbs',
    'CZ_mass',
    'CZ_mug',
    'GB_tbs',
    'CA_tbs',
    'JP_tbs',
    'JP_cup',
    'metric_cup',
    'AU_cup',
    'CA_cup',
    'NZ_cup',
    'metric_tsp',
    'AU_tsp',
    'CA_tsp',
    'JP_tsp',
    'GB_tsp',
  ].map((name) => [name, u('liquid', 'open')] as const),
]);

/** The prefixes of 18.17.7.48, as powers of ten. */
const PREFIXES: ReadonlyMap<string, number> = new Map([
  ['E', 18],
  ['P', 15],
  ['T', 12],
  ['G', 9],
  ['M', 6],
  ['k', 3],
  ['h', 2],
  ['e', 1],
  ['d', -1],
  ['c', -2],
  ['m', -3],
  ['u', -6],
  ['n', -9],
  ['p', -12],
  ['f', -15],
  ['a', -18],
]);

/** A unit string resolved: its unit and the power of ten of its prefix. */
interface Resolved {
  readonly unit: Unit;
  readonly power: number;
}

/** A string read as a prefix and a unit, whether or not the unit supports the prefix. */
function prefixed(text: string): Resolved | undefined {
  const power = PREFIXES.get(text.slice(0, 1));
  const unit = text.length > 1 ? UNITS.get(text.slice(1)) : undefined;
  return power === undefined || unit === undefined ? undefined : { unit, power };
}

/**
 * The unit of a string: an exact unit first, then a prefix and a unit. A string that is neither
 * is #N/A, and so is a prefix on a unit that takes none.
 */
function resolve(text: string): Resolved | 'na' {
  const exact = UNITS.get(text);
  if (exact) return { unit: exact, power: 0 };
  const read = prefixed(text);
  return read === undefined || read.unit.prefix === 'no' ? 'na' : read;
}

/** value * num / den, rounded once, so no intermediate result can overflow or lose a digit. */
const times = (value: number, [num, den]: Ratio): number =>
  ratio(coefficient(value) * num, coefficient(1) * den);

/** The exact power of ten of a prefix. */
const tens = (power: number): Ratio =>
  power < 0 ? [1n, 10n ** BigInt(-power)] : [10n ** BigInt(power), 1n];

/** A value in the unit of `to`, by the exact factors of two units of one category. */
function scale(value: number, from: Resolved, to: Resolved): number {
  const [fn, fd] = from.unit.factor!;
  const [tn, td] = to.unit.factor!;
  const [pn, pd] = tens(from.power - to.power);
  return times(value, [fn * td * pn, fd * tn * pd]);
}

/**
 * n * a / b in doubles. The product is first, so absolute zero in degrees Fahrenheit is 0 K. A
 * product past the largest double divides first.
 */
const degrees = (n: number, a: number, b: number): number =>
  Number.isFinite(n * a) ? (n * a) / b : (n / b) * a;

/** A temperature in degrees Celsius, and back. 0 K is -273.15 C (stated example). */
function toCelsius(value: number, r: Resolved): number {
  if (r.unit.degrees === 'C') return value;
  if (r.unit.degrees === 'F') return degrees(value - 32, 5, 9);
  return times(value, tens(r.power)) - 273.15;
}
function fromCelsius(value: number, r: Resolved): number {
  if (r.unit.degrees === 'C') return value;
  if (r.unit.degrees === 'F') return degrees(value, 9, 5) + 32;
  return times(value + 273.15, tens(-r.power));
}

/** The converted value, or the value that stops it. */
export function convert(value: number, fromText: string, toText: string): number | Stop {
  const from = resolve(fromText);
  const to = resolve(toText);
  if (from === 'na' || to === 'na') return errorValue('#N/A');
  const category = from.unit.category;
  if (category !== to.unit.category) {
    // `hp` is a horsepower, and also a pascal with the prefix `h`. The subclause gives no order
    // for the two readings, so the other category can be the right one.
    const other =
      prefixed(fromText)?.unit.category === to.unit.category ||
      prefixed(toText)?.unit.category === category;
    return other ? notCalculated('CONVERT') : errorValue('#N/A');
  }
  if (from.unit.ounces !== undefined && to.unit.ounces !== undefined) {
    const ounces = (r: Resolved): Resolved => ({
      ...r,
      unit: { ...r.unit, factor: f(r.unit.ounces!) },
    });
    return scale(value, ounces(from), ounces(to));
  }
  const open = (r: Resolved) =>
    r.unit.factor === undefined || (r.power !== 0 && r.unit.prefix === 'open');
  if (open(from) || open(to)) return notCalculated('CONVERT');
  return from.unit.degrees === to.unit.degrees
    ? scale(value, from, to)
    : fromCelsius(toCelsius(value, from), to);
}

/** The entry of CONVERT. */
export function convertEntries(): ReadonlyMap<string, FunctionEntry> {
  return new Map([
    [
      'CONVERT',
      eager(3, 3, ONE, (args, context) => {
        const stop = firstStopOf(args);
        if (stop) return stop;
        const value = numberOf(args[0]!, context.counter);
        if (typeof value !== 'number') return value;
        const from = textOf(args[1]!, context.counter);
        if (typeof from !== 'string') return from;
        const to = textOf(args[2]!, context.counter);
        if (typeof to !== 'string') return to;
        const result = convert(value, from, to);
        return typeof result === 'number' ? numberResult(result) : result;
      }),
    ],
  ]);
}
