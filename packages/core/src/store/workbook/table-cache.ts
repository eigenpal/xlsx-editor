// A bounded cache keyed weakly by an object of the package, for the table readers (change
// `workbook-table-editing`, task 1.1). An entry goes with its key: a collected key releases its
// entry and its charge. The cache also keeps at most `maxEntries` entries and `maxCharge`
// estimated UTF-16 code units, and drops the oldest entry first. A value larger than
// `maxCharge` is not kept, so the caller reads it again on the next use.
//
// The cache holds no strong reference to a key: a `WeakMap` holds the values, and the order list
// holds `WeakRef`s. So a cached value never keeps a package, its bytes or its history alive.

/** What one cache did, for the work counters of its owner. */
export interface CacheEvents {
  readonly evicted: () => void;
  readonly notKept: () => void;
}

interface Slot {
  readonly key: WeakRef<object>;
  readonly charge: number;
}

export class BoundedWeakCache<K extends object, V> {
  private readonly values = new WeakMap<K, V>();
  /** The kept entries, oldest first. */
  private slots: Slot[] = [];

  constructor(
    private readonly maxEntries: number,
    private readonly maxCharge: number,
    private readonly events: CacheEvents
  ) {}

  get(key: K): V | undefined {
    return this.values.get(key);
  }

  /** Keep `value` for `key` with its estimated `charge`, inside the limits. */
  set(key: K, value: V, charge: number): void {
    if (charge > this.maxCharge) {
      this.events.notKept();
      return;
    }
    let kept = 0;
    const live: Slot[] = [];
    for (const slot of this.slots) {
      const k = slot.key.deref() as K | undefined;
      // A slot whose key was replaced keeps no value: drop it with the dead ones.
      if (k !== undefined && k !== key && this.values.has(k)) {
        live.push(slot);
        kept += slot.charge;
      }
    }
    this.slots = live;
    while (
      this.slots.length > 0 &&
      (this.slots.length >= this.maxEntries || kept + charge > this.maxCharge)
    ) {
      const oldest = this.slots.shift()!;
      const k = oldest.key.deref() as K | undefined;
      if (k !== undefined) this.values.delete(k);
      kept -= oldest.charge;
      this.events.evicted();
    }
    this.values.set(key, value);
    this.slots.push({ key: new WeakRef(key), charge });
  }

  /** The live entries and their charge. */
  stats(): { readonly entries: number; readonly charge: number } {
    let entries = 0;
    let charge = 0;
    for (const slot of this.slots) {
      const k = slot.key.deref() as K | undefined;
      if (k !== undefined && this.values.has(k)) {
        entries += 1;
        charge += slot.charge;
      }
    }
    return { entries, charge };
  }

  /** Release every entry. */
  clear(): void {
    for (const slot of this.slots) {
      const k = slot.key.deref() as K | undefined;
      if (k !== undefined) this.values.delete(k);
    }
    this.slots = [];
  }
}
