/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The read slots of one facade (server tasks 3.5 and 3.7): the `maxReadsTotal` bound that reads
 * and calculations share. A read and a calculation each hold one slot from admission until their
 * work settles, so the bound counts both kinds together. A slot is taken before any host callback
 * of the work runs, so a nested call sees it taken, and it is given back once, when the work ends.
 * The session work set, which a close and a drop wait for, holds the same work.
 *
 * The bound and its sharing are project decisions: ECMA-376 does not cover them.
 */

export class ReadSlots {
  #used = 0;

  constructor(readonly max: number) {}

  /** The slots that reads and calculations hold now. */
  get used(): number {
    return this.#used;
  }

  /** Whether every slot is taken. */
  get full(): boolean {
    return this.#used >= this.max;
  }

  /** Takes a slot, or gives false when every slot is taken. */
  take(): boolean {
    if (this.full) return false;
    this.#used += 1;
    return true;
  }

  /** Gives back a slot that `take` gave. */
  give(): void {
    if (this.#used > 0) this.#used -= 1;
  }
}
