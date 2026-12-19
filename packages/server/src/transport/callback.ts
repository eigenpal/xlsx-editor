/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Runs a callback that the owner supplied. A synchronous throw or a rejected promise runs
 * `onFailure` once. Neither escapes.
 */
export function runCallback(run: () => unknown, onFailure: () => void): void {
  let result: unknown;
  try {
    result = run();
  } catch {
    onFailure();
    return;
  }
  if (
    result !== null &&
    (typeof result === 'object' || typeof result === 'function') &&
    typeof (result as PromiseLike<unknown>).then === 'function'
  ) {
    try {
      (result as PromiseLike<unknown>).then(undefined, onFailure);
    } catch {
      onFailure();
    }
  }
}
