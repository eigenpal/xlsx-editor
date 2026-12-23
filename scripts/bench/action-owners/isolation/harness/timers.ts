// The timers of one subject. A count of every active timer of the process also counts the timers
// of earlier checks: when one of them expires between two counts, the difference is wrong. This
// probe follows only the timers that start inside its own async context, by their identity.

import { AsyncLocalStorage, createHook } from 'node:async_hooks';

export class SubjectTimers {
  readonly #scope = new AsyncLocalStorage<boolean>();
  readonly #open = new Set<number>();
  readonly #late = new Set<number>();
  #started = 0;
  #ended = false;
  readonly #hook = createHook({
    init: (id, type) => {
      if (type !== 'Timeout' || this.#scope.getStore() !== true) return;
      this.#started++;
      this.#open.add(id);
    },
    before: (id) => {
      if (this.#ended && this.#open.has(id)) this.#late.add(id);
    },
    destroy: (id) => {
      if (!this.#late.has(id)) this.#open.delete(id);
    },
  }).enable();

  /** Run a part of the subject. Its timers count, also those of its later async steps. */
  run<T>(fn: () => T): T {
    return this.#scope.run(true, fn);
  }

  /**
   * End the subject. A timer that runs after this call was not cleared, so it stays in `left`:
   * a slow machine cannot hide a missed clear.
   */
  end(fn: () => void): void {
    this.#ended = true;
    this.run(fn);
  }

  /** The timers that the subject started. */
  get started(): number {
    return this.#started;
  }

  /** The runtime reports cleared timers on the next turn of the event loop. */
  get left(): number {
    return this.#open.size;
  }

  dispose(): void {
    this.#hook.disable();
  }
}
