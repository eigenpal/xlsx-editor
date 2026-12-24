/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual calculation, save and reopen of x:c, x:f and x:v.
// ECMA-376 Part 1, 18.3.1.4 (CT_Cell), 18.3.1.40 (CT_CellFormula) and 18.3.1.96 (ST_Xstring).
import { test } from 'bun:test';
import { c, check, error, row } from './writer-functions';

function values(list: readonly number[]) {
  return [
    {
      name: 'Inputs',
      rows:
        row(1, [c('A1', 'Group'), c('B1', 'Amount'), c('C1', 'Group')]) +
        list.map((v, i) => row(i + 2, [c('A' + (i + 2), 'a'), c('B' + (i + 2), v)])).join(''),
    },
  ];
}

const tiny = 2 ** -600;
const high = 2 ** 600;
const large = 3 * 2 ** 510;
const far = 2 ** 1023;
const origin = 2 ** 53;
// ECMA-376 Part 1, 18.17.7.99.
test('DSTDEVP handles symmetric control', () => {
  check('DSTDEVP(Inputs!A1:B3,2,Inputs!C1:C2)', 4, values([-4, 4]));
});
// ECMA-376 Part 1, 18.17.7.99.
test('DSTDEVP handles tiny population', () => {
  check('DSTDEVP(Inputs!A1:B3,2,Inputs!C1:C2)', tiny, values([-tiny, tiny]));
});
// ECMA-376 Part 1, 18.17.7.99.
test('DSTDEVP handles large population', () => {
  check('DSTDEVP(Inputs!A1:B3,2,Inputs!C1:C2)', large, values([-large, large]));
});
// ECMA-376 Part 1, 18.17.7.103.
test('DVARP handles large variance', () => {
  check('DVARP(Inputs!A1:B3,2,Inputs!C1:C2)', 9 * 2 ** 1020, values([-large, large]));
});
// ECMA-376 Part 1, 18.17.7.77.
test('DAVERAGE handles large arithmetic mean', () => {
  check('DAVERAGE(Inputs!A1:B3,2,Inputs!C1:C2)', far, values([far, far]));
});
// ECMA-376 Part 1, 18.17.7.103.
test('DVARP handles large constant variance', () => {
  check('DVARP(Inputs!A1:B3,2,Inputs!C1:C2)', 0, values([far, far]));
});
// ECMA-376 Part 1, 18.17.7.103.
test('DVARP handles small centered population', () => {
  check('DVARP(Inputs!A1:B3,2,Inputs!C1:C2)', 1, values([origin, origin + 2]));
});
// ECMA-376 Part 1, 18.17.7.102.
test('DVAR handles small centered sample', () => {
  check('DVAR(Inputs!A1:B3,2,Inputs!C1:C2)', 2, values([origin, origin + 2]));
});
// ECMA-376 Part 1, 18.17.7.99.
test('DSTDEVP handles small centered population deviation', () => {
  check('DSTDEVP(Inputs!A1:B3,2,Inputs!C1:C2)', 1, values([origin, origin + 2]));
});
// ECMA-376 Part 1, 18.17.7.98.
test('DSTDEV handles small centered sample deviation', () => {
  check('DSTDEV(Inputs!A1:B3,2,Inputs!C1:C2)', Math.SQRT2, values([origin, origin + 2]));
});
// ECMA-376 Part 1, 18.17.7.97.
test('DPRODUCT handles product starts small', () => {
  check('DPRODUCT(Inputs!A1:B5,2,Inputs!C1:C2)', 1, values([tiny, tiny, high, high]));
});
// ECMA-376 Part 1, 18.17.7.97.
test('DPRODUCT handles product starts large', () => {
  check('DPRODUCT(Inputs!A1:B5,2,Inputs!C1:C2)', 1, values([high, high, tiny, tiny]));
});
// ECMA-376 Part 1, 18.17.7.97.
test('DPRODUCT handles product with a zero', () => {
  check('DPRODUCT(Inputs!A1:B4,2,Inputs!C1:C2)', 0, values([high, high, 0]));
});
// ECMA-376 Part 1, 18.17.7.100.
test('DSUM reports overflow of a running total, as SUM does', () => {
  check('SUM(Inputs!B2:B4)', error('#NUM!'), values([far, far, -far]));
  check('DSUM(Inputs!A1:B4,2,Inputs!C1:C2)', error('#NUM!'), values([far, far, -far]));
});
// ECMA-376 Part 1, 18.17.7.97.
test('DPRODUCT handles product interleaved control', () => {
  check('DPRODUCT(Inputs!A1:B5,2,Inputs!C1:C2)', 1, values([tiny, high, tiny, high]));
});
// ECMA-376 Part 1, 18.17.7.100.
test('DSUM rounds after each large amount, as SUM does', () => {
  // The double next to 2^53 is 2^53 + 2, so the first 1 is lost.
  check('SUM(Inputs!B2:B5)', 2, values([origin, 1, 2, -origin]));
  check('DSUM(Inputs!A1:B5,2,Inputs!C1:C2)', 2, values([origin, 1, 2, -origin]));
});
// ECMA-376 Part 1, 18.17.7.97.
test('DPRODUCT preserves a subnormal factor until the last multiplication', () => {
  check(
    'DPRODUCT(Inputs!A1:B5,2,Inputs!C1:C2)',
    2 ** -102,
    values([Number.MIN_VALUE, Number.MIN_VALUE, far, far])
  );
});
// ECMA-376 Part 1, 18.17.7.99.
test('DSTDEVP does not overflow the variance before taking a root', () => {
  check('DSTDEVP(Inputs!A1:B3,2,Inputs!C1:C2)', far, values([-far, far]));
});
// ECMA-376 Part 1, 18.17.7.103.
test('DVARP reports overflow when the variance itself is too large', () => {
  check('DVARP(Inputs!A1:B3,2,Inputs!C1:C2)', error('#NUM!'), values([-far, far]));
});
// ECMA-376 Part 1, 18.17.7.99.
test('DSTDEVP uses the smallest positive deviation', () => {
  check(
    'DSTDEVP(Inputs!A1:B3,2,Inputs!C1:C2)',
    Number.MIN_VALUE,
    values([-Number.MIN_VALUE, Number.MIN_VALUE])
  );
});
// ECMA-376 Part 1, 18.17.7.103.
test('DVARP keeps the smallest representable variance', () => {
  check('DVARP(Inputs!A1:B3,2,Inputs!C1:C2)', Number.MIN_VALUE, values([-(2 ** -537), 2 ** -537]));
});
// ECMA-376 Part 1, 18.17.7.103.
test('DVARP rounds an underflow to zero', () => {
  check('DVARP(Inputs!A1:B3,2,Inputs!C1:C2)', 0, values([-tiny, tiny]));
});
