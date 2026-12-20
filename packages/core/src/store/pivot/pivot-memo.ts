// A bounded cache with weak keys, for the report preview (change `workbook-pivot-tables`, task
// 1.3). Every cache of the preview is one of these: it holds at most `maxEntries` entries and at
// most `maxWeight` units of weight (the bytes of the part that an entry derives from, or 1). It
// never keeps its key alive: a key that the program drops goes, with its entry. When a new entry
// passes a limit, the least recently used entries go first, and each one that goes is counted
// with `onEvict`. A cache is a cost saving, never document state: an evicted entry is read again.

interface Entry<V> {
  readonly value: V;
  readonly weight: number;
  readonly ref: WeakRef<object>;
}

export class BoundedWeakCache<K extends object, V> {
  readonly #entries = new WeakMap<K, Entry<V>>();
  /** The live order, least recently used first, with the weight of each entry. */
  readonly #order = new Map<WeakRef<object>, number>();
  #weight = 0;

  constructor(
    readonly maxEntries: number,
    readonly maxWeight: number,
    readonly onEvict?: () => void
  ) {}

  /** The value of `key`, or undefined. A hit moves the entry to the end of the order. */
  get(key: K): V | undefined {
    const entry = this.#entries.get(key);
    if (!entry) return undefined;
    this.#order.delete(entry.ref);
    this.#order.set(entry.ref, entry.weight);
    return entry.value;
  }

  /**
   * Keep `value` for `key`. An entry heavier than `maxWeight` is not kept. Then the least
   * recently used entries go until both limits hold.
   */
  set(key: K, value: V, weight = 1): void {
    const old = this.#entries.get(key);
    if (old) {
      this.#order.delete(old.ref);
      this.#weight -= old.weight;
      this.#entries.delete(key);
    }
    if (!(weight >= 0) || weight > this.maxWeight) return;
    const ref = new WeakRef<object>(key);
    this.#entries.set(key, { value, weight, ref });
    this.#order.set(ref, weight);
    this.#weight += weight;
    for (const [first, w] of this.#order) {
      if (this.#order.size <= this.maxEntries && this.#weight <= this.maxWeight) break;
      this.#order.delete(first);
      this.#weight -= w;
      const gone = first.deref() as K | undefined;
      if (gone !== undefined && this.#entries.delete(gone)) this.onEvict?.();
    }
  }

  /** The number of entries in the order, also those whose key the program dropped. */
  get size(): number {
    return this.#order.size;
  }

  /** The weight of the entries in the order. */
  get weight(): number {
    return this.#weight;
  }
}
