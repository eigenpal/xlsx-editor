/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ECMA-376 Part 1, 18.17.2.4, 18.17.7.187 and 18.3.1.40 (CT_CellFormula).
import { test } from 'bun:test';
import { checkEntered } from './check-entered';
test('entered text conversions and local paths survive undo, redo and a save', () => {
  checkEntered('dbcs(Inputs!A2)', 'DBCS(Inputs!A2)', 'Ａｌ');
  checkEntered('encodeurl("A & "&Inputs!A2)', '_xlfn.ENCODEURL("A & "&Inputs!A2)', 'A%20%26%20Al');
  checkEntered(
    'filterxml("<r><b>Tea</b></r>","//b")',
    '_xlfn.FILTERXML("<r><b>Tea</b></r>","//b")',
    'Tea'
  );
});
