/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Reclaim bookkeeping of the supervisor (design section 6, "Lost cleanup holds its slot").
 *
 * - A worker whose cleanup was not verified holds its residency slot. A reap of the namespace
 *   that comes back clean confirms only the workers that were already lost when the reap
 *   started: a worker lost during the reap may not be covered by it.
 * - An entry leaves the table only after residency confirmed it, or no longer knows the session.
 *   A confirmation that residency refuses for now (for example during a pending handoff) stays
 *   for the next reap, so the slot is never leaked.
 * - No launch runs during a reap, and no reap starts during a launch.
 * - The last settled cleanup of each session answers an exit hook that arrives after its worker
 *   already settled.
 */
import type { ResidencyManager } from '../residency/manager';
import type { ResidentExecutorPort } from './executor-port';

interface HeldSlot {
  readonly session: number;
  readonly launch: number;
}

export interface ReclaimDeps {
  readonly executor: Pick<ResidentExecutorPort, 'reap'>;
  readonly residency: Pick<ResidencyManager, 'confirmReclaimed'>;
  /** Called once per reap that starts. */
  readonly onReap: () => void;
  /** Called once per clean reap with the number of workers that residency confirmed. */
  readonly onConfirmed: (workers: number) => void;
}

export class ReclaimLedger {
  readonly #deps: ReclaimDeps;
  /** Workers whose cleanup was not verified, by worker id. */
  readonly #held = new Map<number, HeldSlot>();
  /**
   * The last settled cleanup per session, for an exit hook that arrives after its worker settled.
   * An entry leaves when the exit hook reads it, at the next launch or close of the session, or
   * when the supervisor finds that residency no longer knows the session. The cap bounds it.
   */
  readonly #settled = new Map<number, { readonly launch: number; readonly verified: boolean }>();
  readonly #settledCap: number;
  #reap: Promise<void> | null = null;
  #launches = 0;

  constructor(deps: ReclaimDeps, settledCap: number) {
    this.#deps = deps;
    this.#settledCap = Math.max(1, settledCap);
  }

  get held(): number {
    return this.#held.size;
  }

  get busy(): boolean {
    return this.#reap !== null || this.#launches > 0;
  }

  /**
   * Records the end of a worker. An unverified cleanup holds its slot. A failed launch reports
   * through its launch outcome, so no exit hook reads its record: `remember` is then false.
   */
  settled(
    worker: number,
    session: number,
    launch: number,
    verified: boolean,
    remember: boolean
  ): void {
    if (!verified) this.#held.set(worker, { session, launch });
    if (!remember) return;
    this.#settled.delete(session);
    this.#settled.set(session, { launch, verified });
    // Insertion order is age order: the oldest record goes first.
    for (const oldest of this.#settled.keys()) {
      if (this.#settled.size <= this.#settledCap) break;
      this.#settled.delete(oldest);
    }
  }

  /** True when the worker of this launch settled with verified cleanup. Reads the record once. */
  verified(session: number, launch: number): boolean {
    const settled = this.#settled.get(session);
    if (settled?.launch !== launch) return false;
    this.#settled.delete(session);
    return settled.verified;
  }

  get remembered(): number {
    return this.#settled.size;
  }

  /** Drops the settled record of a session that residency closed. */
  forgetSession(session: number): void {
    this.#settled.delete(session);
  }

  /**
   * Records a new worker of a session. Residency starts a launch only after the previous worker
   * of the session left its reclaim phase, so an older held entry of the session can no longer
   * be confirmed: it leaves the table.
   */
  launched(session: number, launch: number): void {
    this.#settled.delete(session);
    for (const [worker, slot] of this.#held) {
      if (slot.session === session && slot.launch < launch) this.#held.delete(worker);
    }
  }

  /** Runs a launch after any reap in flight. No reap starts until it returns. */
  async launch<T>(start: () => Promise<T>): Promise<T> {
    this.#launches++;
    try {
      while (this.#reap !== null) await this.#reap;
      return await start();
    } finally {
      this.#launches--;
    }
  }

  /** Waits until no launch or reap is in flight. `pause` waits one timer period. */
  async idle(pause: () => Promise<void>): Promise<void> {
    while (this.busy) await (this.#reap ?? pause());
  }

  /** Starts a reap when slots are held and no launch or reap is in flight. */
  reap(): void {
    if (this.busy || this.#held.size === 0) return;
    const candidates = [...this.#held.entries()];
    this.#deps.onReap();
    this.#reap = this.#deps.executor
      .reap()
      .then(async (code) => {
        if (code !== 'clean') return;
        let confirmed = 0;
        for (const [worker, slot] of candidates) {
          const result = await this.#deps.residency.confirmReclaimed(slot.session, slot.launch);
          if (result.ok) confirmed++;
          const done = result.ok || result.reason === 'unknown-session';
          if (done && this.#held.get(worker) === slot) this.#held.delete(worker);
        }
        this.#deps.onConfirmed(confirmed);
      })
      .catch(() => undefined)
      .finally(() => {
        this.#reap = null;
      });
  }
}
