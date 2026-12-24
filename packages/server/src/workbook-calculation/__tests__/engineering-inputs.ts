/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
import { c, row } from './writer-functions';
export const regional = { decimal: '.' } as const;
export const data = [
  {
    name: 'Inputs',
    rows:
      row(1, [
        c('A1', 3),
        c('B1', 4),
        c('C1', -5),
        c('D1', '007'),
        c('F1', true),
        c('G1', '3+4j'),
        c('I1', 0),
        c('J1', 1),
        c('K1', 0.5),
        c('L1', '101011'),
        c('M1', '2'),
      ]) +
      row(2, [
        c('A2', 6),
        c('B2', 8),
        c('C2', -2),
        c('D2', '-12'),
        c('F2', false),
        c('G2', '3-4j'),
        c('I2', -1),
        c('J2', 2),
        c('K2', 0.25),
        c('L2', 'FF'),
        c('M2', 'i'),
      ]) +
      row(3, [
        c('A3', 12),
        c('B3', 5),
        c('C3', -0.125),
        c('D3', 'no'),
        c('G3', '-j'),
        c('J3', 10),
        c('L3', '77'),
        c('M3', '0'),
        c('U3', '#DIV/0!', { t: 'e' }),
      ]) +
      row(4, [c('A4', 15), c('B4', 16), c('J4', 255), c('U4', '#N/A', { t: 'e' })]),
  },
];
