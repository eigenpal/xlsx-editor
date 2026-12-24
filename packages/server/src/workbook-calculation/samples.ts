/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ECMA-376 Part 1, 18.17.7.267 and 18.17.7.268. Each explicit run
// supplies one seed. A cell, call site and item identify one draw in
// that run. A second graph pass must repeat that draw, even if the
// dependency order, evaluated branches, or set of targets change.
import type { CellRef } from '../formula-engine/source';

// A permutation of 32-bit words. Both multipliers are odd. Mixing the
// fields separately keeps adjacent columns and items in different streams.
function mix(word: number): number {
  word = Math.imul(word ^ (word >>> 16), 0x7feb352d);
  word = Math.imul(word ^ (word >>> 15), 0x846ca68b);
  return (word ^ (word >>> 16)) >>> 0;
}

export function cellSamples(seed: number | undefined, ref: CellRef, step: () => void) {
  if (seed === undefined || !Number.isInteger(seed) || seed < 0 || seed > 0xffffffff) return;
  let base: number | undefined;
  return (site: number, offset: number) => {
    if (base === undefined) {
      let sheet = mix(seed ^ ref.sheet.length);
      for (let i = 0; i < ref.sheet.length; i++) {
        step();
        sheet = mix(sheet ^ ref.sheet.charCodeAt(i));
      }
      base = mix(mix(sheet ^ ref.row) ^ ref.col);
    }
    // Use 53 bits for a double in [0, 1). In particular the largest
    // value stays strictly below the excluded endpoint.
    const lane = mix(base ^ site);
    const high = mix(lane ^ offset);
    const low = mix(mix(lane + 0x9e3779b9) ^ offset);
    return (high * 2097152 + (low >>> 11)) / 9007199254740992;
  };
}
