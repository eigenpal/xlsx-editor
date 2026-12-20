/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
import type { BridgeScheduler } from './ports';

/**
 * One outstanding host timer. A cancelled callback may already be queued,
 * and a scheduler can reuse the handle for the next turn. Only the object
 * created for that turn can take it or clear it.
 */
export class Wakeup {
  #turn: { cancel?: () => void } | null = null;

  get pending(): boolean {
    return this.#turn !== null;
  }

  arm(scheduler: BridgeScheduler, delay: number, run: () => void): void {
    this.cancel();
    const turn: { cancel?: () => void } = {};
    this.#turn = turn;
    let fired = false;
    const handle = scheduler.setTimeout(() => {
      fired = true;
      if (this.#turn !== turn) return;
      this.#turn = null;
      run();
    }, delay);
    turn.cancel = () => scheduler.clearTimeout(handle);
    if (this.#turn !== turn && !fired) turn.cancel();
  }

  cancel(): void {
    const turn = this.#turn;
    this.#turn = null;
    turn?.cancel?.();
  }
}
