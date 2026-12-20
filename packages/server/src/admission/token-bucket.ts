/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * A token bucket on a supplied monotonic clock (design section 6: "Rate-limit retries and progress
 * updates"). The caller passes the time, so tests use a manual clock. Whole tokens only.
 */
export class TokenBucket {
  readonly #burst: number;
  readonly #refillMs: number;
  #tokens: number;
  #lastMs: number;

  constructor(burst: number, refillMs: number, nowMs: number) {
    this.#burst = burst;
    this.#refillMs = refillMs;
    this.#tokens = burst;
    this.#lastMs = nowMs;
  }

  /** Takes one token. Returns false, and takes nothing, when the bucket is empty. */
  take(nowMs: number): boolean {
    this.#refill(nowMs);
    if (this.#tokens < 1) return false;
    this.#tokens -= 1;
    return true;
  }

  /** True when the bucket holds its full burst at this time, so a caller can drop it. */
  full(nowMs: number): boolean {
    this.#refill(nowMs);
    return this.#tokens >= this.#burst;
  }

  #refill(nowMs: number): void {
    if (nowMs <= this.#lastMs) return;
    const earned = Math.floor((nowMs - this.#lastMs) / this.#refillMs);
    if (earned <= 0) return;
    this.#tokens = Math.min(this.#burst, this.#tokens + earned);
    // Keep the remainder, so a steady caller is not charged for partial intervals.
    this.#lastMs = this.#tokens >= this.#burst ? nowMs : this.#lastMs + earned * this.#refillMs;
  }
}

/**
 * One token bucket for each tenant, bounded in count. A full bucket carries nothing, so it can
 * go. When the table is full of buckets that are not full, a new tenant gets no token.
 */
export class TenantBuckets {
  readonly #burst: number;
  readonly #refillMs: number;
  readonly #capacity: number;
  readonly #buckets = new Map<number, TokenBucket>();

  constructor(burst: number, refillMs: number, capacity: number) {
    this.#burst = burst;
    this.#refillMs = refillMs;
    this.#capacity = capacity;
  }

  get size(): number {
    return this.#buckets.size;
  }

  take(tenant: number, nowMs: number): boolean {
    let bucket = this.#buckets.get(tenant);
    if (bucket === undefined) {
      if (this.#buckets.size >= this.#capacity) this.prune(nowMs);
      if (this.#buckets.size >= this.#capacity) return false;
      bucket = new TokenBucket(this.#burst, this.#refillMs, nowMs);
      this.#buckets.set(tenant, bucket);
    }
    return bucket.take(nowMs);
  }

  /** True while the tenant has a bucket that is not full: a retry limit that still applies. */
  holds(tenant: number, nowMs: number): boolean {
    const bucket = this.#buckets.get(tenant);
    if (bucket === undefined) return false;
    if (!bucket.full(nowMs)) return true;
    this.#buckets.delete(tenant);
    return false;
  }

  prune(nowMs: number): void {
    for (const [tenant, bucket] of this.#buckets) {
      if (bucket.full(nowMs)) this.#buckets.delete(tenant);
    }
  }
}
