/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
import { c, row } from './writer-functions';

export const values = [1, 2, 3, 4]
  .map((i) => row(i, [c('A' + i, i), c('B' + i, 2 * i), c('C' + i, [4, 2, 1, 3][i - 1]!)]))
  .join('');

export const records = [
  row(2, [c('A2', 'S'), c('B2', 2)]),
  row(3, [c('B3', 3)]),
  row(4, [c('B4', 6)]),
].join('');
