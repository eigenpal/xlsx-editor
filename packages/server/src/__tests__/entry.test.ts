/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The entry is the package boundary only (server-workbook-calculation task 1.1). It claims no
// capability until a task adds one with its own evidence.
import { expect, test } from 'bun:test';
import * as server from '../index';

test('the entry exports nothing at run time yet', () => {
  expect(Object.keys(server)).toEqual([]);
});
