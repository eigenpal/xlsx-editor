/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The extra normal family at one cell over a memory sheet, with its entries as the connected
// function table of the evaluator (`EvalContext.functions`). Each expected number below is
// independent of the code under test. It is an exact value, a closed
// form computed here with the platform's `Math` (the normal density; the Student t quantiles of 1
// and 2 degrees of freedom; an asymptotic tail series), or a classical table value of the normal
// distribution, compared with the tolerance written beside it.
//
// The sheet S has probe cells: Z1 has no cell, Z2 is TRUE, Z3 is the text "2", Z4 is the text "x",
// Z5 is #N/A, Y1:Y3 are 1, 2 and 3, and F1 is a formula cell, which gives
// `input-not-calculated`. The formula cell is S!H2, so a reference to Y1:Y3 meets Y2.
import { describe, expect, test } from 'bun:test';
import { unsupported } from '../../../../formula/formula-values';
import { parseFormulaText } from '../../../../formula/parser';
import { show } from '../../../__tests__/function-eval';
import { memorySource, type MemoryCell } from '../../../__tests__/memory-source';
import { RunCounter, resolveEngineLimits, type EngineLimits } from '../../../engine-limits';
import { evaluateTree } from '../../../evaluate';
import { nameResolver } from '../../../names';
import { rangeReader } from '../../../range-reads';
import { entries } from '../index';
import { STUDENT_DEGREES } from '../calls';
import { REFUSED, studentQuantile } from '../kernels';

const PROBES: Readonly<Record<string, MemoryCell>> = {
  Z2: true,
  Z3: '2',
  Z4: 'x',
  Z5: { error: '#N/A' },
  Y1: 1,
  Y2: 2,
  Y3: 3,
  F1: { f: '1+1', stored: { kind: 'number', value: 2 } },
};

function run(text: string, limits?: Partial<EngineLimits>, functions = entries()) {
  const read = parseFormulaText(text);
  if (!read.ok) throw new Error(`parse ${text}`);
  const source = memorySource([{ name: 'S', cells: PROBES }]);
  const counter = new RunCounter(resolveEngineLimits(limits));
  const names = nameResolver({ source, sheet: 'S', counter });
  const at = { row: 1, col: 7 };
  const references = rangeReader({
    source,
    sheet: 'S',
    ...at,
    counter,
    name: names.resolve,
    input: (_ref, _cell, subject) => unsupported('input-not-calculated', subject),
  });
  const result = evaluateTree(read.tree, { functions, sheet: 'S', ...at, counter, references });
  return { value: show(result), steps: counter.steps };
}

const value = (text: string) => run(text).value;
const numberOf = (text: string) => {
  const v = Number(value(text));
  if (Number.isNaN(v)) throw new Error(`${text} is ${value(text)}`);
  return v;
};
/** |actual - expected| ≤ tolerance × |expected|, or ≤ tolerance when expected is 0. */
function near(text: string, expected: number, tolerance: number) {
  const actual = numberOf(text);
  const bound = expected === 0 ? tolerance : tolerance * Math.abs(expected);
  expect([text, Math.abs(actual - expected) <= bound, actual]).toEqual([text, true, actual]);
}
const cases = (rows: readonly (readonly [string, string])[]) => {
  for (const [text, want] of rows) expect([text, value(text)]).toEqual([text, want]);
};

/** The standard normal density, from its formula (18.17.7.231). */
const phi = (z: number) => Math.exp(-0.5 * z * z) / Math.sqrt(2 * Math.PI);
/** Classical table values of Φ and its inverse. */
const PHI_1 = 0.8413447460685429;
const PHI_2 = 0.9772498680518208;
const PHI_196 = 0.9750021048517795;
const Z_975 = 1.959963984540054;
const Z_95 = 1.6448536269514722;
const Z_995 = 2.5758293035489004;
const Z_9995 = 3.2905267314918945;
/** Φ(√2) = (1 + erf(1)) / 2, with erf(1) = 0.8427007929497149. */
const PHI_SQRT2 = (1 + 0.8427007929497149) / 2;
/** Relative tolerance of the shared kernels (`normal/__tests__/distribution.test.ts`). */
const KERNEL = 1e-14;

describe('the entries', () => {
  test('eleven entries by folded name; the default table and the normal family have none', () => {
    const map = entries();
    expect([...map.keys()].sort()).toEqual([
      'CONFIDENCE.NORM',
      'CONFIDENCE.T',
      'GAUSS',
      'LOGNORM.DIST',
      'LOGNORM.INV',
      'NORM.DIST',
      'NORM.INV',
      'NORM.S.DIST',
      'NORM.S.INV',
      'PHI',
      'Z.TEST',
    ]);
    expect(entries()).not.toBe(map);
    expect(run('NORM.S.DIST(0,TRUE)', undefined, new Map()).value).toBe(
      'function-not-calculated NORM.S.DIST'
    );
    expect(value('_xlfn.NORM.S.DIST(0,TRUE)')).toBe('0.5');
    expect(value('_xlfn.Z.TEST({1,2,3},2)')).toBe('0.5');
  });
});

describe('ordinary values against independent expected values', () => {
  test('NORM.S.DIST, NORM.DIST and PHI', () => {
    cases([
      ['NORM.S.DIST(0,TRUE)', '0.5'],
      ['NORM.DIST(3,3,2,TRUE)', '0.5'],
    ]);
    near('NORM.S.DIST(1,TRUE)', PHI_1, KERNEL);
    near('NORM.S.DIST(-1,TRUE)', 1 - PHI_1, 1e-15 / (1 - PHI_1));
    near('NORM.S.DIST(1.96,TRUE)', PHI_196, KERNEL);
    near('NORM.S.DIST(1.4142135623730951,TRUE)', PHI_SQRT2, KERNEL);
    near('NORM.DIST(12,10,2,TRUE)', PHI_1, KERNEL);
    near('NORM.S.DIST(0,FALSE)', phi(0), 2 ** -52);
    near('NORM.S.DIST(1.5,FALSE)', phi(1.5), 4 * 2 ** -52);
    near('NORM.DIST(12,10,2,FALSE)', phi(1) / 2, 4 * 2 ** -52);
    near('PHI(0)', 0.3989422804014327, 2 ** -52);
    near('PHI(-2.5)', phi(2.5), 4 * 2 ** -52);
  });

  test('GAUSS keeps its relative precision near 0, where Φ(z) - 1/2 loses it', () => {
    near('GAUSS(1)', PHI_1 - 0.5, KERNEL);
    near('GAUSS(-1)', 0.5 - PHI_1, KERNEL);
    near('GAUSS(2)', PHI_2 - 0.5, KERNEL);
    // GAUSS(z) = φ(0)(z - z³/6 + …); at z = 10^-8 the cubic term is 1.7×10^-17 relative.
    near('GAUSS(1E-8)', 1e-8 * phi(0), 2e-16);
    near('GAUSS(-1E-12)', -1e-12 * phi(0), 2e-16);
    const subtracted = numberOf('NORM.S.DIST(1E-8,TRUE)-0.5');
    expect(Math.abs(subtracted - 1e-8 * phi(0)) / (1e-8 * phi(0))).toBeGreaterThan(1e-10);
    cases([
      ['GAUSS(0)', '0'],
      ['GAUSS(40)', '0.5'],
      ['GAUSS(-40)', '-0.5'],
    ]);
  });

  test('the inverses', () => {
    cases([
      ['NORM.S.INV(0.5)', '0'],
      ['NORM.INV(0.5,3,2)', '3'],
    ]);
    near('NORM.S.INV(0.975)', Z_975, KERNEL);
    near('NORM.S.INV(0.05)', -Z_95, KERNEL);
    near('NORM.S.INV(0.995)', Z_995, KERNEL);
    near('NORM.INV(0.975,10,2)', 10 + 2 * Z_975, KERNEL);
    near('LOGNORM.INV(0.5,2,3)', Math.exp(2), 2 ** -52);
    near('LOGNORM.INV(0.975,0,1)', Math.exp(Z_975), 1e-13);
  });

  test('LOGNORM.DIST', () => {
    cases([
      ['LOGNORM.DIST(1,0,1,TRUE)', '0.5'],
      ['LOGNORM.DIST(2.718281828459045,1,2,TRUE)', '0.5'],
    ]);
    near('LOGNORM.DIST(2.718281828459045,0,1,TRUE)', PHI_1, KERNEL);
    near('LOGNORM.DIST(1,0,1,FALSE)', phi(0), 2 ** -52);
    near('LOGNORM.DIST(2,0,1,FALSE)', phi(Math.log(2)) / 2, 8 * 2 ** -52);
    near('LOGNORM.DIST(0.5,1,2,FALSE)', phi((Math.log(0.5) - 1) / 2) / (0.5 * 2), 8 * 2 ** -52);
  });

  test('CONFIDENCE.NORM and CONFIDENCE.T', () => {
    near('CONFIDENCE.NORM(0.05,2,4)', Z_975, KERNEL);
    // The size truncates: 4.9 is 4.
    near('CONFIDENCE.NORM(0.05,1,4.9)', Z_975 / 2, KERNEL);
    near('CONFIDENCE.NORM(0.1,3,9)', Z_95, KERNEL);
    // One degree of freedom: the t quantile is tan(π (p - 1/2)), a Cauchy quantile.
    near('CONFIDENCE.T(0.05,1,2)', Math.tan(0.475 * Math.PI) / Math.SQRT2, 1e-13);
    // Two degrees of freedom: the t quantile is (2p - 1) / √(2p(1 - p)).
    const t2 = 0.95 / Math.sqrt(2 * 0.975 * 0.025);
    near('CONFIDENCE.T(0.05,3,3)', (3 * t2) / Math.sqrt(3), 1e-13);
    near('CONFIDENCE.T(0.5,1,2.7)', Math.tan(0.25 * Math.PI) / Math.SQRT2, 1e-13);
    // Four degrees of freedom: t = 2 √(cos(arccos(√a) / 3) / √a - 1), with a = 4p(1 - p).
    const a = 4 * 0.975 * 0.025;
    const t4 = 2 * Math.sqrt(Math.cos(Math.acos(Math.sqrt(a)) / 3) / Math.sqrt(a) - 1);
    near('CONFIDENCE.T(0.05,1,5)', t4 / Math.sqrt(5), 1e-13);
    // Many degrees of freedom: the expansion of the t quantile in 1/ν (the Cornish-Fisher
    // expansion) to the 1/ν³ term; the next term is below 10^-15 relative here.
    const expansion = (z: number, nu: number) =>
      z +
      (z ** 3 + z) / (4 * nu) +
      (5 * z ** 5 + 16 * z ** 3 + 3 * z) / (96 * nu ** 2) +
      (3 * z ** 7 + 19 * z ** 5 + 17 * z ** 3 - 15 * z) / (384 * nu ** 3);
    for (const [alpha, z] of [
      [0.05, Z_975],
      [0.001, Z_9995],
    ] as const) {
      for (const nu of [1e5, 2e5, 5e5, STUDENT_DEGREES]) {
        near(`CONFIDENCE.T(${alpha},1,${nu + 1})`, expansion(z, nu) / Math.sqrt(nu + 1), 2e-12);
      }
    }
  });

  test('Z.TEST', () => {
    cases([['Z.TEST({1,2,3},2)', '0.5']]);
    // z = (2 - 1) / (√3 / √3) = 1, so the value is 1 - Φ(1).
    near('Z.TEST({1,2,3},1,1.7320508075688772)', 1 - PHI_1, 4e-15 / (1 - PHI_1));
    near('Z.TEST(Y1:Y3,1,1.7320508075688772)', 1 - PHI_1, 4e-15 / (1 - PHI_1));
  });

  test('residuals of each inverse', () => {
    for (const p of [1e-300, 1e-10, 0.001, 0.3, 0.9, 0.999999]) {
      const z = numberOf(`NORM.S.INV(${p})`);
      near(`NORM.S.DIST(${z},TRUE)`, p, p < 1e-9 ? 1e-12 : 1e-14);
    }
    near('NORM.DIST(NORM.INV(0.3,3,2),3,2,TRUE)-0.3', 0, 2.3e-16);
    near('LOGNORM.DIST(LOGNORM.INV(0.3,1,2),1,2,TRUE)-0.3', 0, 2.3e-16);
  });
});

describe('tails and the double range', () => {
  test('a far tail matches its asymptotic series', () => {
    // Φ(-z) = φ(z)/z × (1 - 1/z² + 3/z⁴ - 15/z⁶ + 105/z⁸); the next term is 945/z^10.
    const z = 37;
    const s = 1 - 1 / z ** 2 + 3 / z ** 4 - 15 / z ** 6 + 105 / z ** 8;
    near('NORM.S.DIST(-37,TRUE)', (phi(z) / z) * s, 1e-12);
    cases([
      ['NORM.S.DIST(40,TRUE)', '1'],
      ['NORM.S.DIST(-40,TRUE)', '0'],
      ['NORM.S.DIST(1E+308,TRUE)', '1'],
      ['NORM.S.DIST(-1E+308,TRUE)', '0'],
      ['PHI(1E+308)', '0'],
      ['NORM.DIST(1E+308,-1E+308,1,TRUE)', '1'],
    ]);
  });

  test('a result outside the double range is #NUM!', () => {
    cases([
      ['NORM.DIST(0,0,1E-320,FALSE)', '#NUM!'],
      ['NORM.INV(0.999,0,1E+308)', '#NUM!'],
      ['LOGNORM.INV(0.5,710,1)', '#NUM!'],
    ]);
  });
});

describe('coercion and stops', () => {
  test('number and logical arguments convert by design D3', () => {
    cases([
      ['NORM.S.DIST(Z1,TRUE)', '0.5'],
      ['NORM.S.DIST(0,Z2)', '0.5'],
      ['NORM.S.DIST(0,1)', '0.5'],
      ['NORM.S.DIST(1,"x")', 'text-conversion'],
      ['NORM.S.DIST(Z4,TRUE)', '#VALUE!'],
      ['NORM.S.INV(Z4)', '#VALUE!'],
    ]);
    near('NORM.S.DIST(Z2,TRUE)', PHI_1, KERNEL);
    near('NORM.S.DIST(Z3,TRUE)', PHI_2, KERNEL);
    near('NORM.S.DIST(0,Z1)', phi(0), 2 ** -52);
    near('NORM.S.DIST(Y1:Y3,TRUE)', PHI_2, KERNEL);
  });

  test('an unsupported argument first, then the leftmost error, then the conversions', () => {
    cases([
      ['NORM.S.DIST(Z5,TRUE)', '#N/A'],
      ['NORM.DIST(Z4,3,#N/A,TRUE)', '#N/A'],
      ['NORM.DIST(1,#DIV/0!,1,#N/A)', '#DIV/0!'],
      ['NORM.DIST(#N/A,1,1,F1)', 'input-not-calculated F1'],
      ['CONFIDENCE.T(#NUM!,1,F1)', 'input-not-calculated F1'],
      ['NORM.DIST(1,0,1,"x")', 'text-conversion'],
      ['NORM.DIST(Z4,0,1,"x")', '#VALUE!'],
      ['Z.TEST({1,2},#NUM!)', '#NUM!'],
      ['Z.TEST({1,2},1,#NUM!)', '#NUM!'],
      ['Z.TEST(F1,1)', 'input-not-calculated F1'],
    ]);
  });

  test('several values pass only where the evaluator allows them', () => {
    cases([['SUM(NORM.S.DIST(Y1:Y3,TRUE))', 'outside-subset array-operation']]);
    near('NORM.S.DIST({2,0},TRUE)', PHI_2, KERNEL);
  });
});

describe('refusals', () => {
  test('domain inputs that no rule settles are refused, never given a guessed error', () => {
    for (const call of [
      'NORM.DIST(1,0,0,TRUE)',
      'NORM.DIST(1,0,-1,FALSE)',
      'NORM.DIST(1,0,Z1,TRUE)',
      'NORM.INV(0,0,1)',
      'NORM.INV(1,0,1)',
      'NORM.INV(0.5,0,0)',
      'NORM.S.INV(0)',
      'NORM.S.INV(1)',
      'NORM.S.INV(-0.5)',
      'NORM.S.INV(Z1)',
      'LOGNORM.DIST(0,0,1,TRUE)',
      'LOGNORM.DIST(-1,0,1,FALSE)',
      'LOGNORM.DIST(1,0,0,TRUE)',
      'LOGNORM.INV(1,0,1)',
      'LOGNORM.INV(0.5,0,-1)',
      'CONFIDENCE.NORM(0,1,1)',
      'CONFIDENCE.NORM(1,1,1)',
      'CONFIDENCE.NORM(0.05,0,1)',
      'CONFIDENCE.NORM(0.05,1,0.9)',
      'CONFIDENCE.T(0.05,1,1)',
      'CONFIDENCE.T(0.05,1,1.9)',
      'CONFIDENCE.T(0.05,0,5)',
      'CONFIDENCE.T(1,1,5)',
      'CONFIDENCE.T(0.05,1,1000002)',
      'CONFIDENCE.T(0.05,1,1E+300)',
      'Z.TEST({1,2,3},2,0)',
      'Z.TEST({1,2,3},2,-1)',
      'Z.TEST({1,2,3},2,)',
      'Z.TEST({1,#N/A},1)',
    ]) {
      const name = call.slice(0, call.indexOf('('));
      expect([call, value(call)]).toEqual([call, `function-not-calculated ${name}`]);
    }
  });

  test('the division by zero of a sample with no spread stays #DIV/0!', () => {
    cases([
      ['Z.TEST({1},1)', '#DIV/0!'],
      ['Z.TEST({2,2,2},1)', '#DIV/0!'],
    ]);
  });

  test('argument counts and empty arguments are not calculated', () => {
    for (const call of [
      'NORM.S.DIST(1)',
      'NORM.S.DIST(1,)',
      'NORM.DIST(1,2,3)',
      'NORM.DIST(1,2,3,TRUE,1)',
      'PHI(1,2)',
      'GAUSS()',
      'NORM.S.INV(,)',
      'CONFIDENCE.T(0.05,1)',
      'LOGNORM.DIST(1,0,1)',
    ]) {
      const name = call.slice(0, call.indexOf('('));
      expect([call, value(call)]).toEqual([call, `function-not-calculated ${name}`]);
    }
  });
});

describe('work bounds and faults', () => {
  test('each kernel counts its steps, and the step cap stops it', () => {
    for (const call of [
      'NORM.S.INV(0.975)',
      'NORM.S.DIST(-37,TRUE)',
      'GAUSS(1.5)',
      'CONFIDENCE.T(0.05,1,30)',
      'Z.TEST(Y1:Y3,1)',
    ]) {
      const full = run(call);
      expect(full.value).not.toBe('limit');
      expect(run(call, { maxRunSteps: full.steps - 1 }).value).toBe('limit');
      expect(run(call, { maxRunSteps: full.steps }).value).toBe(full.value);
    }
  });

  test('the work of the searches stays within fixed bounds', () => {
    expect(run('NORM.S.INV(1E-300)').steps).toBeLessThan(200);
    expect(run('NORM.S.DIST(2,TRUE)').steps).toBeLessThan(2100);
    const large = run(`CONFIDENCE.T(0.05,1,${STUDENT_DEGREES + 1})`);
    expect(large.value).not.toMatch(/function-not-calculated|limit/);
    expect(large.steps).toBeLessThan(20_000);
    expect(run('CONFIDENCE.T(1E-300,1,3)').steps).toBeLessThan(20_000);
  });

  test('a search that fails or does not settle refuses the Student t quantile', () => {
    const counter = new RunCounter(resolveEngineLimits());
    expect(studentQuantile(2, 0.05, counter, () => 'not-converged')).toBe(REFUSED);
    expect(studentQuantile(2, 0.05, counter, () => undefined)).toBe(REFUSED);
    expect(studentQuantile(2, 0.05, counter, () => [0, 1])).toBe(REFUSED);
    // One search gives w and 1 - w. It takes p itself, as 1 - p loses the digits of a small p.
    const seen: number[][] = [];
    const x = studentQuantile(4, 1e-20, counter, (a, b, p) => {
      seen.push([a, b, p]);
      return [0.2, 0.8];
    });
    expect(seen).toEqual([[2, 0.5, 1e-20]]);
    expect(x).toBe(Math.sqrt(4 * 0.8) / Math.sqrt(0.2));
  });
});

describe('the confidence calls for each alpha between 0 and 1', () => {
  test('CONFIDENCE.NORM keeps the digits of a small alpha', () => {
    near('CONFIDENCE.NORM(1E-10,1,1)', 6.466951087240516, 1e-14);
    near('CONFIDENCE.NORM(1E-17,1,1)', 8.573944076720883, 1e-14);
    near('CONFIDENCE.NORM(1E-300,1,1)', 37.06578788077213, 1e-14);
  });

  test('CONFIDENCE.T keeps the digits of a small alpha', () => {
    // For an even k, P(|T| > t) = 1 - sin θ (1 + cos²θ/2 + (1·3)/(2·4) cos⁴θ + …), with k/2 terms
    // and tan θ = t/√k, solved in 70-digit decimals.
    near('CONFIDENCE.T(1E-10,1,1001)', 0.20660914603382835, 1e-13);
    near('CONFIDENCE.T(1E-10,1,2001)', 0.14534667539913818, 1e-13);
    near('CONFIDENCE.T(1E-20,1,101)', 1.1775443294970267, 1e-13);
    // One degree of freedom: P(|T| > t) = 1 - (2/π) arctan t, which is 2/(π t) for a large t.
    near('CONFIDENCE.T(1E-300,1,2)', Math.SQRT2 / Math.PI / 1e-300, 1e-14);
    near('CONFIDENCE.T(0.5,1,2)', Math.SQRT1_2, 1e-14);
  });

  test('a size that is not a definite integer is refused', () => {
    const size = '0.57*100';
    for (const name of ['CONFIDENCE.NORM', 'CONFIDENCE.T'])
      expect(run(`${name}(0.05,1,${size})`).value).toBe(`function-not-calculated ${name}`);
  });
});
