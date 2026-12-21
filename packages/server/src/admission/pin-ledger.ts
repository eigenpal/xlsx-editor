/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Pinned result layers of one worker (design section 6: "Allow at most two pinned revisions per
 * worker", and "Memory accounting": "Keep at most two pinned result layers, including readers and
 * pending publication. Drop a slow view before admitting a third").
 *
 * A layer is one session generation, edit revision and result generation. Holders of the same layer
 * share it: the layer counts once, and its holders count separately. A layer held only by readers
 * can be dropped. The least recently read such layer goes first. A layer held for publication or a
 * save is never dropped. When no layer can be dropped, a new pin is refused. The total number of
 * holds is bounded too, so readers cannot grow one shared layer without limit.
 */
export type PinHolder = 'reader' | 'publication' | 'save';

export interface LayerKey {
  readonly session: number;
  readonly revision: number;
  readonly generation: number;
}

export type PinResult =
  | {
      readonly ok: true;
      /** A run-local pin ordinal. It names this hold only. */
      readonly pin: number;
      readonly shared: boolean;
      /** Reader pins released to make room. Their readers must request a fresh view. */
      readonly dropped: readonly number[];
    }
  | { readonly ok: false; readonly reason: 'pins' };

interface Layer {
  readonly key: string;
  readonly pins: Map<number, PinHolder>;
  lastReadMs: number;
}

export class PinLedger {
  readonly #max: number;
  readonly #maxHolds: number;
  readonly #layers = new Map<string, Layer>();
  readonly #byPin = new Map<number, Layer>();
  #nextPin: () => number;

  constructor(maxLayers: number, maxHolds: number, nextPin: () => number) {
    this.#max = maxLayers;
    this.#maxHolds = maxHolds;
    this.#nextPin = nextPin;
  }

  get layers(): number {
    return this.#layers.size;
  }

  get holds(): number {
    return this.#byPin.size;
  }

  pin(key: LayerKey, holder: PinHolder, nowMs: number): PinResult {
    const name = `${key.session}:${key.revision}:${key.generation}`;
    let layer = this.#layers.get(name);
    const shared = layer !== undefined;
    const dropped: number[] = [];
    // A full layer table or a full hold count frees room the same way: drop the slowest layer that
    // only readers hold, never the target layer. One drop frees a layer and at least one hold.
    const needLayer = layer === undefined && this.#layers.size >= this.#max;
    if (needLayer || this.#byPin.size >= this.#maxHolds) {
      const victim = this.#slowestReaderLayer(name);
      if (victim === undefined) return { ok: false, reason: 'pins' };
      for (const pin of victim.pins.keys()) {
        dropped.push(pin);
        this.#byPin.delete(pin);
      }
      this.#layers.delete(victim.key);
    }
    if (layer === undefined) {
      layer = { key: name, pins: new Map(), lastReadMs: nowMs };
      this.#layers.set(name, layer);
    }
    const pin = this.#nextPin();
    layer.pins.set(pin, holder);
    layer.lastReadMs = nowMs;
    this.#byPin.set(pin, layer);
    return { ok: true, pin, shared, dropped };
  }

  /** Records a read through a pin, so the layer is not the slowest view. */
  touch(pin: number, nowMs: number): boolean {
    const layer = this.#byPin.get(pin);
    if (layer === undefined) return false;
    layer.lastReadMs = nowMs;
    return true;
  }

  /** Releases one hold. The layer goes when its last hold goes. False for an unknown pin. */
  unpin(pin: number): boolean {
    const layer = this.#byPin.get(pin);
    if (layer === undefined) return false;
    this.#byPin.delete(pin);
    layer.pins.delete(pin);
    if (layer.pins.size === 0) this.#layers.delete(layer.key);
    return true;
  }

  /** Releases every hold, for example after the worker exits. Returns the count released. */
  releaseAll(): number {
    const count = this.#byPin.size;
    this.#byPin.clear();
    this.#layers.clear();
    return count;
  }

  #slowestReaderLayer(except: string): Layer | undefined {
    let victim: Layer | undefined;
    for (const layer of this.#layers.values()) {
      if (layer.key === except) continue;
      let readersOnly = true;
      for (const holder of layer.pins.values()) if (holder !== 'reader') readersOnly = false;
      if (!readersOnly) continue;
      if (victim === undefined || layer.lastReadMs < victim.lastReadMs) victim = layer;
    }
    return victim;
  }
}
