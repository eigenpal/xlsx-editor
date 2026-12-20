/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Run-local correlation of writer operations. An entry lives with the storage record, across
 * restores. Its receipt window uses the journal's eviction order. The key stays private.
 * A missing origin makes the trace incomplete. No decision uses an observation.
 */
export class WriterObservations {
  readonly #receipts = new Map<number, number>();
  constructor(
    readonly ordinal: number,
    readonly limit: number
  ) {}

  append(request: number, action: number): number {
    const earlier = this.#receipts.get(request);
    if (earlier !== undefined) return earlier;
    this.#receipts.set(request, action);
    if (this.#receipts.size > this.limit) {
      let lowest = request;
      for (const id of this.#receipts.keys()) if (id < lowest) lowest = id;
      this.#receipts.delete(lowest);
    }
    return action;
  }

  origin(request: number): number | null {
    return this.#receipts.get(request) ?? null;
  }
}

export interface WriteObservation {
  readonly action: number;
  readonly fromObserver: boolean;
  writer: WriterObservations | null;
  worker: number | null;
  job: number | null;
  origin: number | null;
}
