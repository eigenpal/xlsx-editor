/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// INDIRECT and OFFSET, ECMA-376 Part 1, 18.17.7.167 and 18.17.7.245.
// Both read the whole resolved row in a full calculation and a scoped one.
import type { EvidenceRecord } from '../types';

export const CONNECTED_EVIDENCE: readonly EvidenceRecord[] = ['INDIRECT', 'OFFSET'].map((name) => ({
  name,
  signature: null,
  mode: null,
  kind: 'ordinary',
  result: 'pass',
  test: {
    file: 'packages/server/src/workbook-calculation/__tests__/connected.test.ts',
    title: 'a range of unresolved formulas grows as one scheduling dependency',
    sha256: 'eb174f0f8276f7ec048fc433ba7bd1b0469b1b950d3f4e9c8f49707a9fdbf4ee',
  },
}));
export const RESTRICTION_EVIDENCE: readonly EvidenceRecord[] = [
  'CALL',
  'HYPERLINK',
  'REGISTER.ID',
  'RTD',
  'WEBSERVICE',
].flatMap((name) =>
  (['no-action', 'preserved'] as const).map((kind) => ({
    name,
    signature: null,
    mode: null,
    kind,
    result: 'pass' as const,
    test: {
      file: 'packages/server/src/function-register/__tests__/inert.test.ts',
      title: name + (kind === 'no-action' ? ' stays inert' : ' survives an unrelated edit'),
      sha256: 'b502a0daad3faee0afefa04a3436fa7f97b16590e4f99d4d2f7dbc9ebde895ca',
    },
  }))
);
