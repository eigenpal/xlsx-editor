/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Delivers residency events to an optional sink without letting the sink change state. While the
// sink runs, `active` is true and every state change of the owner is refused as `reentrant`. An
// event raised inside the sink is not delivered again. A sink that throws, or returns a promise that
// rejects, is counted and otherwise ignored, so diagnostics cannot delay enforcement.
import type { ResidencyEvent } from './manager-types.ts';

export class EventGate {
  readonly #sink: ((event: ResidencyEvent) => unknown) | undefined;
  #active = false;
  #failures = 0;
  #dispatched = 0;

  constructor(sink: ((event: ResidencyEvent) => unknown) | undefined) {
    this.#sink = sink;
  }

  /** True while the sink runs. */
  get active(): boolean {
    return this.#active;
  }

  /** Nested refusals and absent sinks do not dispatch an event. */
  get dispatched(): number {
    return this.#dispatched;
  }

  get failures(): number {
    return this.#failures;
  }

  deliver(event: () => ResidencyEvent): void {
    if (this.#sink === undefined || this.#active) return;
    this.#active = true;
    try {
      const message = event();
      this.#dispatched++;
      const result: unknown = this.#sink(message);
      if (typeof (result as PromiseLike<unknown> | null)?.then === 'function') {
        (result as PromiseLike<unknown>).then(undefined, () => {
          this.#failures++;
        });
      }
    } catch {
      this.#failures++;
    } finally {
      this.#active = false;
    }
  }
}
