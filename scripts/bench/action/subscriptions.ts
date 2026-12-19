// Subscription lifecycle counts for the action work checks, test-side (design.md, "Work
// contracts": "Open and close a pane: one initial bounded view, then unsubscribe"; spec, "A
// hidden control"). It wraps the `subscribe` method of an editor instance, or of any object with
// that method, and counts each subscription, each release and each notification by caller. A
// caller is the label of `as(caller, fn)` around the code that subscribes; a subscription made
// outside `as` counts under `unlabeled`.
//
// `on(event, handler)` is wrapped too, when the target has it.
//
// The wrapper changes no behavior. The target gets one stable wrapper for each listener, so it
// sees the same function each time a caller passes the same listener, and keeps its own rule for
// a listener that it already holds: the editor holds a `subscribe` listener once, so a second
// `subscribe(fn)` adds nothing and either release removes it. The tracker passes each release
// through, and `restore` puts the original methods back.
//
// The tracker cannot see the rule of the target. When one listener has two live subscriptions,
// the target can hold it once or twice, so the active count and the notifications of each caller
// involved are unknown. The tracker marks those callers `ambiguous`, credits them no
// notification, and `record` refuses to write their counts. It never guesses.
//
// The counts show a listener that stays after unmount, a duplicate subscription on reopen, a
// release called twice, and a notification that reaches a closed consumer.

import type { ActionCollector } from './collector.ts';

/**
 * An object that the tracker can wrap: its `subscribe(listener)` and, when present, its
 * `on(event, handler)`. Each returns its release function. The editor's `on` subscribes through
 * an internal listener set, not through `subscribe`, so the tracker wraps both.
 */
export interface Subscribable {
  subscribe(listener: () => void): () => void;
}

/** The methods that the tracker wraps when the target has them. */
const METHODS = ['subscribe', 'on'] as const;

/** The counts of one caller. */
export interface SubscriptionCounts {
  readonly added: number;
  readonly removed: number;
  readonly active: number;
  readonly peak: number;
  readonly notified: number;
  /** Releases of a subscription that was already released. */
  readonly duplicateReleases: number;
  /**
   * Whether a duplicate subscription or a failed attachment or release made the counts unknown.
   */
  readonly ambiguous: boolean;
}

/** The tracker of one wrapped object. */
export interface SubscriptionTracker extends SubscriptionCounts {
  /** Runs `fn` and labels the subscriptions that it makes synchronously as `caller`. */
  as<T>(caller: string, fn: () => T): T;
  /** The counts of each caller. */
  byCaller(): ReadonlyMap<string, SubscriptionCounts>;
  /** Writes the counts of each labeled caller as work records of `span`. An ambiguous one throws. */
  record(collector: ActionCollector, span: number): void;
  /** Puts the original methods back. Subscriptions made before stay counted. */
  restore(): void;
}

type Mutable = { -readonly [K in keyof SubscriptionCounts]: SubscriptionCounts[K] };

const zero = (): Mutable => ({
  added: 0,
  removed: 0,
  active: 0,
  peak: 0,
  notified: 0,
  duplicateReleases: 0,
  ambiguous: false,
});

/** One tracked subscription: its caller, and whether it was released. */
interface Subscription {
  readonly counts: Mutable;
  released: boolean;
}

/** One listener of one method: its stable wrapper and its live subscriptions. */
interface Listener {
  readonly wrapper: (...args: unknown[]) => unknown;
  readonly live: Set<Subscription>;
  /** The caller of the last subscription, credited with a notification after its release. */
  last: Mutable | undefined;
}

/** The label of a subscription made outside `as`. */
export const UNLABELED = 'unlabeled';

/** Wraps `target.subscribe` and counts its lifecycle. */
export function trackSubscriptions(target: Subscribable): SubscriptionTracker {
  const methods = METHODS.filter(
    (m) => typeof (target as unknown as Record<string, unknown>)[m] === 'function'
  );
  const owns = methods.map((m) => [m, Object.getOwnPropertyDescriptor(target, m)] as const);
  const total = zero();
  const callers = new Map<string, Mutable>();
  let label = UNLABELED;

  const countsOf = (caller: string): Mutable => {
    let c = callers.get(caller);
    if (!c) callers.set(caller, (c = zero()));
    return c;
  };

  /** Marks the callers of `subs`, and the total, ambiguous. */
  const blur = (subs: Iterable<Subscription>): void => {
    total.ambiguous = true;
    for (const sub of subs) sub.counts.ambiguous = true;
  };

  /** The wrapper of `listener` for one method, made once, so the target sees one identity. */
  const listenerOf = (
    listeners: WeakMap<object, Listener>,
    listener: (...a: unknown[]) => unknown
  ): Listener => {
    const known = listeners.get(listener);
    if (known) return known;
    const entry: Listener = {
      live: new Set(),
      last: undefined,
      wrapper(this: unknown, ...a: unknown[]) {
        total.notified += 1;
        if (entry.live.size === 1) for (const sub of entry.live) sub.counts.notified += 1;
        else if (entry.live.size === 0) {
          if (entry.last) entry.last.notified += 1;
        } else blur(entry.live);
        return listener.apply(this, a);
      },
    };
    listeners.set(listener, entry);
    return entry;
  };

  /** The method `name` of the target, wrapped: its last function argument is the listener. */
  const wrap = (name: string) => {
    const original = (target as unknown as Record<string, (...args: unknown[]) => () => void>)[
      name
    ]!;
    const listeners = new WeakMap<object, Listener>();
    return function (this: unknown, ...args: unknown[]): () => void {
      const caller = label;
      let entry: Listener | undefined;
      for (let i = args.length - 1; i >= 0; i -= 1)
        if (typeof args[i] === 'function') {
          entry = listenerOf(listeners, args[i] as (...a: unknown[]) => unknown);
          args[i] = entry.wrapper;
          break;
        }
      if (!entry) return original.apply(this ?? target, args);
      const c = countsOf(caller);
      const sub: Subscription = { counts: c, released: false };
      // Some targets deliver the first value before subscribe returns.
      if (entry.live.size > 0) blur([...entry.live, sub]);
      entry.live.add(sub);
      entry.last = c;
      let off: () => void;
      try {
        off = original.apply(this ?? target, args);
      } catch (error) {
        // A throw can occur on either side of attachment.
        blur([sub]);
        entry.live.delete(sub);
        throw error;
      }
      for (const k of [total, c]) {
        k.added += 1;
        k.active += 1;
        k.peak = Math.max(k.peak, k.active);
      }
      return () => {
        if (sub.released) {
          total.duplicateReleases += 1;
          c.duplicateReleases += 1;
        }
        try {
          off();
        } catch (error) {
          blur([sub]);
          throw error;
        }
        if (sub.released) return;
        sub.released = true;
        entry.live.delete(sub);
        for (const k of [total, c]) {
          k.removed += 1;
          k.active -= 1;
        }
      };
    };
  };
  for (const [name, own] of owns)
    Object.defineProperty(target, name, {
      configurable: true,
      writable: true,
      enumerable: own?.enumerable ?? false,
      value: wrap(name),
    });

  const tracker: SubscriptionTracker = {
    get added() {
      return total.added;
    },
    get removed() {
      return total.removed;
    },
    get active() {
      return total.active;
    },
    get peak() {
      return total.peak;
    },
    get notified() {
      return total.notified;
    },
    get duplicateReleases() {
      return total.duplicateReleases;
    },
    get ambiguous() {
      return total.ambiguous;
    },
    as(caller, fn) {
      const prev = label;
      label = caller;
      try {
        return fn();
      } finally {
        label = prev;
      }
    },
    byCaller() {
      return new Map([...callers].map(([k, v]) => [k, { ...v }]));
    },
    record(collector, span) {
      const unknown = [...callers]
        .filter(([caller, c]) => caller !== UNLABELED && c.ambiguous)
        .map(([caller]) => caller);
      if (unknown.length > 0) {
        collector.gap('unmeasured-read');
        throw new Error(`the subscription counts of ${unknown.join(', ')} are unknown`);
      }
      for (const [caller, c] of callers) {
        if (caller === UNLABELED) continue;
        collector.work(span, 'subscriptions-added', 'listener', c.added, { read: caller });
        collector.work(span, 'subscriptions-active', 'listener', c.active, { read: caller });
        collector.work(span, 'notifications', 'notification', c.notified, { read: caller });
      }
    },
    restore() {
      for (const [name, own] of owns)
        if (own) Object.defineProperty(target, name, own);
        else delete (target as unknown as Record<string, unknown>)[name];
    },
  };
  return tracker;
}
