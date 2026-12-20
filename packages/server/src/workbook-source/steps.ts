/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/** Finish a bounded source scan in a caller which already runs synchronously. */
export function finishScan<T>(steps: Generator<void, T>): T {
  let item = steps.next();
  while (!item.done) item = steps.next();
  return item.value;
}
