// The reference model of cache accounting for the action work checks, test-side
// (diagnostics.md, "Decide whether a cache helps" and "Calibrate browser memory"). It is the
// contract that each owner cache follows when it reports to the collector (`collector.ts`):
// - each request counts once, as a hit, a join of a build in flight, a miss with its reason, a
//   bypass or a refusal, also when its build, its join or its caller walk fails;
// - a refusal happens after close, and for a key, a reader or a join that the ledger cannot
//   bound; a refusal runs no build and stores nothing of the request;
// - a join serves only a build of the same generation; one build owns admission for its key,
//   and a later generation, an invalidation or `dispose` takes that ownership away, together
//   with the reader holds of that build;
// - the owner counts physical builds apart from requests, and their outcome;
// - a caller walk over a result counts each item, as a first or a repeat visit in its action,
//   so two complete walks of one cached list count twice even when both requests hit;
// - entries and charged bytes stay within finite limits before admission; the charge covers the
//   key, the value and the reader holds, and an incomplete charge is never admitted; a shared
//   backing buffer is charged once and released after its last owner releases it;
// - every map that the ledger keeps has a hard limit: builds in flight, joins and readers of one
//   build, readers of one entry, primitive keys and visited items;
// - an invalidation names its reason, and the next miss of that key carries it;
// - `dispose` releases every entry and every charge, holds no key afterwards, and later requests
//   are refusals.
//
// The charge is an estimate of retained size, not a measure of the live object
// (`chargeOf`, method `structural-v1`). `observeHeap` and `calibrate` compare charges with
// observed growth on the Bun heap. The browser profile measures again (`browser-bench.ts`): an
// estimate of one runtime never transfers to another.

import { types } from 'node:util';
import {
  BIGINT_LIMIT,
  chargeOf,
  isProvenCharge,
  joinCharges,
  stringBytes,
  totalOf,
  type Charge,
} from './cache-charge.ts';
import { DROPPED, type ActionCollector } from './collector.ts';

export { chargeOf, type Charge } from './cache-charge.ts';

const { apply } = Reflect;
const { then: promiseThen } = Promise.prototype;
import type { InvalidationReason, MissReason, Owner } from './schema.ts';

/** The options of a ledger. */
export interface LedgerOptions<V, K = unknown> {
  readonly owner: Owner;
  readonly read: string;
  readonly collector: ActionCollector;
  readonly limitEntries: number;
  readonly limitBytes: number;
  /** The estimate of one value. Defaults to `chargeOf`. It must not call the ledger. */
  readonly charge?: (value: V) => Charge;
  /**
   * The estimate of one key, which the ledger holds as long as its entry. Defaults to `chargeOf`.
   * An owner whose key is held elsewhere for the same lifetime may charge less, with a reason.
   * It must not call the ledger.
   */
  readonly chargeKey?: (key: K) => Charge;
}

/** One request to a ledger. */
export interface LedgerRequest<V> {
  readonly span: number;
  /**
   * The version of the dependencies of the key. A changed generation drops the old entry, and a
   * build in flight for another generation is superseded: it never serves or admits this one.
   */
  readonly generation: number;
  /**
   * The reader that keeps the entry, at most `LEDGER_LIMITS.readerChars` characters;
   * `release(key, reader)` ends its hold. The hold is charged with the entry.
   */
  readonly reader?: string;
  /** Skips the cache: builds without admission, and never touches the builds of other requests. */
  readonly bypass?: boolean;
  readonly build: () => V | Promise<V>;
  /** The items that the caller visits in the result, for the visit counts. */
  readonly walk?: (value: V) => Iterable<unknown>;
}

/** The hard limits of every ledger, whatever its entry and byte limits. */
export const LEDGER_LIMITS = Object.freeze({
  /** The longest string key, in characters. A longer key is refused. */
  keyChars: 256,
  /** The longest reader identity, in characters. A longer one is refused. */
  readerChars: 128,
  /** The reader holds of one entry or of one build in flight. */
  readers: 64,
  /** The joins that wait on one build. */
  joins: 1024,
  /** The builds in flight that own admission, also when the entry limit is larger. */
  pending: 256,
  /** The primitive keys that keep an input ordinal, and those that keep a drop reason. */
  primitiveKeys: 1024,
  /** The actions that keep visited identities, and the primitive items of each. */
  visitActions: 8,
  visitItems: 65_536,
});

/** The input ordinal of a refused request, or of a primitive key past the limit. */
export const UNIDENTIFIED_INPUT = 999_999;

/** The bytes that one reader hold retains: its slot and its identity. */
export const readerBytes = (reader: string): number => 48 + stringBytes(reader);

/** The bytes that one request charged and released, captured for that request only. */
interface Delta {
  charged: number;
  released: number;
}

/**
 * The charge fields of one request record. A request that moved no bytes carries none; one that
 * charged or released bytes names the method too, also when it only released.
 */
const chargeFields = (d: Delta) =>
  d.charged === 0 && d.released === 0
    ? {}
    : {
        chargedBytes: d.charged,
        releasedBytes: d.released,
        chargeMethod: 'structural-v1' as const,
      };

interface Entry<V> {
  readonly value: V;
  readonly generation: number;
  /** The charge of the key, the value and the reader holds, without shared buffers. */
  own: number;
  readonly shared: readonly object[];
  readonly readers: Set<string>;
  used: number;
}

/**
 * One build in flight that may admit its result. Only the record that `pending` holds for its
 * key owns admission: a superseding request, an invalidation or `dispose` removes the record,
 * and the build then completes without admission. Its reader holds go with it.
 */
interface Pending<V> {
  readonly generation: number;
  /**
   * All bytes of the key when the build started, for the hold budget. Admission charges the key
   * again: a key that grows during its build is charged as it is then.
   */
  readonly keyBytes: number;
  /** The holds of the miss and of each join, moved to the entry on admission. */
  readonly readers: Set<string>;
  /** The bytes of `readers`. With `keyBytes`, never above the byte limit. */
  holdBytes: number;
  joins: number;
  /** Absent while a synchronous build runs: nothing can join it. */
  promise?: Promise<V>;
}

/** A cache with full accounting, for the probe tests and as the model for owner caches. */
export interface CacheLedger<K, V> {
  get(key: K, request: LedgerRequest<V>): V | Promise<V> | undefined;
  /**
   * Drops the entry of `key` and any build in flight for it, which then completes without
   * admission. True when it dropped an entry or a build. The next miss of `key` names `reason`.
   */
  invalidate(key: K, reason: InvalidationReason): boolean;
  /**
   * Ends the hold of `reader` on the entry of `key` and releases its charge, or on the build in
   * flight for `key`, which then never gives it to the entry.
   */
  release(key: K, reader: string): void;
  /** The readers that hold the entry of `key`, or else its build in flight. */
  readers(key: K): number;
  readonly entries: number;
  readonly retainedBytes: number;
  /**
   * The built values of misses that the ledger served without admission: a key that it cannot
   * charge within the limit, no free build slot, a charge over the byte limit, an incomplete
   * charge or a charge that is not a whole nonnegative number of bytes.
   */
  readonly refusedAdmissions: number;
  dispose(): void;
}

/** A key that the ledger can hold: an object, or a primitive of bounded size. */
type KeyKind = 'object' | 'primitive';
const keyKindOf = (key: unknown): KeyKind | null => {
  switch (typeof key) {
    case 'object':
      return key === null ? 'primitive' : 'object';
    case 'function':
      return 'object';
    case 'string':
      return key.length <= LEDGER_LIMITS.keyChars ? 'primitive' : null;
    case 'bigint':
      return key > -BIGINT_LIMIT && key < BIGINT_LIMIT ? 'primitive' : null;
    case 'symbol':
      // A symbol may hold a description of any length, and a map would keep it alive.
      return null;
    default:
      return 'primitive';
  }
};

/** A reader identity that the ledger can hold. */
const isReader = (r: unknown): r is string =>
  typeof r === 'string' && r.length > 0 && r.length <= LEDGER_LIMITS.readerChars;

/** A map of primitive keys that forgets its oldest key at its limit. */
const boundedSet = <T>(map: Map<unknown, T>, key: unknown, value: T): boolean => {
  map.delete(key);
  let forgot = false;
  if (map.size >= LEDGER_LIMITS.primitiveKeys) {
    map.delete(map.keys().next().value);
    forgot = true;
  }
  map.set(key, value);
  return forgot;
};

/** A new ledger. */
export function createCacheLedger<K, V>(options: LedgerOptions<V, K>): CacheLedger<K, V> {
  const { owner, read, collector } = options;
  const chargeValue = options.charge ?? ((v: V) => chargeOf(v));
  const chargeKey = options.chargeKey ?? ((k: K) => chargeOf(k));
  collector.cacheLimits(owner, read, { entries: options.limitEntries, bytes: options.limitBytes });
  const pendingLimit = Math.min(options.limitEntries, LEDGER_LIMITS.pending);
  const entries = new Map<K, Entry<V>>();
  /** The build that owns admission for each key. */
  const pending = new Map<K, Pending<V>>();
  type Dropped = { reason: MissReason; invalidation: InvalidationReason | null };
  /**
   * Why the last entry of a key left, for the next miss of that key. Object keys are held
   * weakly: a dropped key never stays alive for its reason. Primitive keys are bounded: once one
   * is forgotten, a primitive miss without a reason names `missing-proof`, never `cold`.
   */
  let droppedObjects = new WeakMap<object, Dropped>();
  const droppedValues = new Map<unknown, Dropped>();
  let forgotDropped = false;
  const isObjectKey = (key: K): key is K & object =>
    (typeof key === 'object' && key !== null) || typeof key === 'function';
  const droppedOf = (key: K): Dropped | undefined =>
    isObjectKey(key) ? droppedObjects.get(key) : droppedValues.get(key);
  const setDropped = (key: K, why: Dropped): void => {
    if (isObjectKey(key)) droppedObjects.set(key, why);
    else if (boundedSet(droppedValues, key, why)) forgotDropped = true;
  };
  const clearDropped = (key: K): void => {
    if (isObjectKey(key)) droppedObjects.delete(key);
    else droppedValues.delete(key);
  };
  const bufferRefs = new Map<object, { bytes: number; refs: number }>();
  /** The identities that one action visited. `lost` once one was not kept: the split is unknown. */
  type VisitIds = { objects: WeakSet<object>; values: Set<unknown>; lost: boolean };
  /** The visited item identities of the latest actions, for first and repeat visits. */
  const visited = new Map<number, VisitIds>();
  /** The newest action whose identities were dropped: an action up to it may have lost some. */
  let droppedAction = Number.NEGATIVE_INFINITY;
  let clock = 0;
  let retained = 0;
  let refusedAdmissions = 0;
  let closed = false;
  /** True while an estimate runs: it must not call the ledger. */
  let charging = false;
  const enter = () => {
    if (charging) throw new Error('a charge estimate called its cache ledger');
  };
  /** Runs an estimate; one that throws or calls the ledger proves nothing. */
  const estimate = <T>(fn: (x: T) => Charge, x: T): Charge | null => {
    charging = true;
    try {
      const c = fn(x);
      return isProvenCharge(c) ? c : null;
    } catch {
      return null;
    } finally {
      charging = false;
    }
  };

  /** A primitive visit item that the ledger can hold, with the bounds of a primitive key. */
  const holdable = (item: unknown) =>
    item === null || (typeof item !== 'symbol' && keyKindOf(item) === 'primitive');

  type Visits = { visits: number; distinctVisits: number; repeatVisits: number };
  /**
   * Counts each item into `into` as it is visited, so a walk that throws keeps its count. An item
   * that the ledger cannot keep, past `visitItems` or not a bounded primitive, marks the
   * identities of its action lost. Returns the identities, whose `lost` says whether the split
   * into first and repeat visits is known.
   */
  const countVisits = (span: number, items: Iterable<unknown>, into: Visits): VisitIds => {
    const action = collector.actionOf(span);
    let seen = visited.get(action);
    if (!seen) {
      if (visited.size >= LEDGER_LIMITS.visitActions) {
        const oldest = visited.keys().next().value!;
        visited.delete(oldest);
        droppedAction = Math.max(droppedAction, oldest);
      }
      const lost = action === DROPPED || action <= droppedAction;
      visited.set(action, (seen = { objects: new WeakSet(), values: new Set(), lost }));
    }
    for (const item of items) {
      into.visits += 1;
      const isObj = (typeof item === 'object' && item !== null) || typeof item === 'function';
      const known = isObj ? seen.objects.has(item) : seen.values.has(item);
      if (known) into.repeatVisits += 1;
      else {
        into.distinctVisits += 1;
        if (isObj) seen.objects.add(item);
        else if (holdable(item) && seen.values.size < LEDGER_LIMITS.visitItems)
          seen.values.add(item);
        else seen.lost = true;
      }
    }
    return seen;
  };

  /** Releases the charge of an entry's shared buffers, and returns the bytes released. */
  const releaseShared = (e: Entry<V>): number => {
    let released = 0;
    for (const buf of e.shared) {
      const ref = bufferRefs.get(buf)!;
      ref.refs -= 1;
      if (ref.refs === 0) {
        bufferRefs.delete(buf);
        released += ref.bytes;
      }
    }
    return released;
  };

  /** Removes an entry and releases its charge, its reader holds and its shared buffers. */
  const remove = (key: K, how: 'evicted' | 'invalidated', reason: InvalidationReason): number => {
    const e = entries.get(key);
    if (!e) return 0;
    entries.delete(key);
    const released = e.own + releaseShared(e);
    retained -= released;
    setDropped(key, {
      reason: how === 'evicted' ? 'evicted' : reason === 'close' ? 'closed' : 'changed-input',
      invalidation: reason,
    });
    collector.cacheEntries({ owner, read, [how]: 1, releasedBytes: released });
    return released;
  };

  /** The bytes that admitting a value adds, with the shared buffers that it newly charges. */
  const costOf = (c: Charge): number => {
    let n = c.own;
    for (const [buf, bytes] of c.shared) if (!bufferRefs.has(buf)) n += bytes;
    return n;
  };

  /** The least recently used entry, if any. `undefined` is a valid key, so a flag tells. */
  const evictOne = (delta: Delta): boolean => {
    let victim: K | undefined;
    let found = false;
    let oldest = Infinity;
    for (const [k, e] of entries)
      if (e.used < oldest) {
        oldest = e.used;
        victim = k;
        found = true;
      }
    if (found) delta.released += remove(victim as K, 'evicted', 'capacity');
    return found;
  };

  /**
   * Admits a built value when its build still owns admission, the ledger is open and the charge
   * of key, value and reader holds is complete and within the limits. Otherwise the value is
   * served only. The key is charged again here: it may have grown during the build. The bytes
   * that admission charges and releases go to `delta`, the request of this build.
   */
  const admit = (key: K, value: V, claim: Pending<V>, delta: Delta): void => {
    if (closed || pending.get(key) !== claim) return;
    pending.delete(key);
    const keyCharge = estimate(chargeKey, key);
    const valueCharge = keyCharge && estimate(chargeValue, value);
    const c = valueCharge && joinCharges(keyCharge, valueCharge, claim.holdBytes);
    if (!isProvenCharge(c) || costOf(c) > options.limitBytes) {
      refusedAdmissions += 1;
      return;
    }
    // A key has one entry: a stale one leaves before the new one is charged.
    delta.released += remove(key, 'invalidated', 'revision');
    // Evict the least recently used entries until the new one fits, before admission.
    while (entries.size >= options.limitEntries || retained + costOf(c) > options.limitBytes)
      if (!evictOne(delta)) {
        refusedAdmissions += 1;
        return;
      }
    let charged = c.own;
    for (const [buf, bytes] of c.shared) {
      const ref = bufferRefs.get(buf);
      if (ref) ref.refs += 1;
      else {
        bufferRefs.set(buf, { bytes, refs: 1 });
        charged += bytes;
      }
    }
    retained += charged;
    delta.charged += charged;
    entries.set(key, {
      value,
      generation: claim.generation,
      own: c.own,
      shared: [...c.shared.keys()],
      readers: new Set(claim.readers),
      used: ++clock,
    });
    clearDropped(key);
    collector.cacheEntries({
      owner,
      read,
      admitted: 1,
      chargedBytes: charged,
      chargeMethod: 'structural-v1',
    });
  };

  /**
   * Records one request exactly once. The caller walk runs first, for the visit counts; when it
   * throws, the request is still recorded with the visits counted so far, then the error goes on.
   */
  const finishRequest = (
    req: LedgerRequest<V>,
    input: number,
    outcome: 'hit' | 'join' | 'miss' | 'bypass',
    reason: MissReason | null,
    invalidation: InvalidationReason | null,
    delta: Delta,
    ...value: [V] | []
  ): void => {
    let visits: Partial<Visits> | undefined;
    let failure: { error: unknown } | undefined;
    if (req.walk && value.length > 0) {
      const counted = { visits: 0, distinctVisits: 0, repeatVisits: 0 };
      let seen: VisitIds | undefined;
      try {
        seen = countVisits(req.span, req.walk(value[0] as V), counted);
      } catch (error) {
        failure = { error };
        seen = visited.get(collector.actionOf(req.span));
      }
      // Once an action lost an identity, its split into first and repeat visits is unknown.
      visits = seen === undefined || seen.lost ? { visits: counted.visits } : counted;
    }
    collector.cacheRequest(req.span, {
      owner,
      read,
      input,
      generation: req.generation,
      outcome,
      reason,
      invalidation,
      ...(visits ?? {}),
      ...chargeFields(delta),
    });
    if (failure) throw failure.error;
  };

  /** Records a refusal: no build, and nothing of the request stays in the ledger. */
  const refuse = (req: LedgerRequest<V>): undefined => {
    collector.cacheRequest(req.span, {
      owner,
      read,
      input: UNIDENTIFIED_INPUT,
      outcome: 'refusal',
      generation: req.generation,
    });
    return undefined;
  };

  /**
   * Runs a build with its accounting. With `claim`, the build owns admission for its key until a
   * later request supersedes it, an invalidation drops it or the ledger closes. A miss without a
   * claim serves its value and counts a refused admission.
   */
  const build = (
    key: K,
    req: LedgerRequest<V>,
    claim: Pending<V> | undefined,
    outcome: 'miss' | 'bypass',
    delta: Delta
  ): V | Promise<V> => {
    if (claim) pending.set(key, claim);
    /** Ends the ownership of this build only: never the record of another build. */
    const disown = () => {
      if (claim && pending.get(key) === claim) pending.delete(key);
    };
    const complete = (v: V) => {
      collector.cacheBuild(owner, read, 'completed');
      if (claim) admit(key, v, claim, delta);
      else if (outcome === 'miss') refusedAdmissions += 1;
    };
    collector.cacheBuild(owner, read, 'started');
    let out: V | Promise<V>;
    try {
      out = req.build();
    } catch (error) {
      disown();
      collector.cacheBuild(owner, read, 'abandoned');
      throw error;
    }
    if (types.isPromise(out)) {
      const p = apply(promiseThen, out, [
        (v: V) => {
          complete(v);
          return v;
        },
        (error: unknown) => {
          disown();
          collector.cacheBuild(owner, read, 'abandoned');
          throw error;
        },
      ]) as Promise<V>;
      if (claim && pending.get(key) === claim) claim.promise = p;
      return p;
    }
    try {
      complete(out as V);
    } finally {
      disown();
    }
    return out as V;
  };

  /**
   * Builds for a miss or a bypass and records the request once, also when the build throws or
   * rejects: a failed build is still a request, and its build counts as abandoned.
   */
  const settle = (
    key: K,
    req: LedgerRequest<V>,
    input: number,
    claim: Pending<V> | undefined,
    outcome: 'miss' | 'bypass',
    reason: MissReason | null,
    invalidation: InvalidationReason | null,
    delta: Delta
  ): V | Promise<V> => {
    let out: V | Promise<V>;
    try {
      out = build(key, req, claim, outcome, delta);
    } catch (error) {
      finishRequest(req, input, outcome, reason, invalidation, delta);
      throw error;
    }
    if (types.isPromise(out))
      return apply(promiseThen, out, [
        (v: V) => {
          finishRequest(req, input, outcome, reason, invalidation, delta, v);
          return v;
        },
        (error: unknown) => {
          finishRequest(req, input, outcome, reason, invalidation, delta);
          throw error;
        },
      ]) as Promise<V>;
    finishRequest(req, input, outcome, reason, invalidation, delta, out as V);
    return out as V;
  };

  /** The ordinals of primitive keys, bounded: past the limit a key is unidentified. */
  const primitiveInputs = new Map<unknown, number>();
  let nextPrimitive = 1_000_000;
  const keyInput = (key: K): number => {
    if (isObjectKey(key)) return collector.inputId(key);
    const id = primitiveInputs.get(key);
    if (id !== undefined) return id;
    if (primitiveInputs.size >= LEDGER_LIMITS.primitiveKeys) return UNIDENTIFIED_INPUT;
    primitiveInputs.set(key, nextPrimitive);
    return nextPrimitive++;
  };

  /** Adds a reader hold to an entry and charges it to `delta`. False when it does not fit. */
  const holdEntry = (e: Entry<V>, reader: string, delta: Delta): boolean => {
    if (e.readers.has(reader)) return true;
    const bytes = readerBytes(reader);
    if (e.readers.size >= LEDGER_LIMITS.readers || retained + bytes > options.limitBytes)
      return false;
    e.readers.add(reader);
    e.own += bytes;
    retained += bytes;
    delta.charged += bytes;
    collector.cacheEntries({ owner, read, chargedBytes: bytes, chargeMethod: 'structural-v1' });
    return true;
  };

  /**
   * Adds a reader hold to a build in flight. False past the reader limit, or when the key and the
   * holds of the build would exceed the byte limit: the build could never admit them.
   */
  const holdBuild = (claim: Pending<V>, reader: string): boolean => {
    if (claim.readers.has(reader)) return true;
    const bytes = readerBytes(reader);
    if (
      claim.readers.size >= LEDGER_LIMITS.readers ||
      claim.keyBytes + claim.holdBytes + bytes > options.limitBytes
    )
      return false;
    claim.readers.add(reader);
    claim.holdBytes += bytes;
    return true;
  };

  return {
    get entries() {
      return entries.size;
    },
    get retainedBytes() {
      return retained;
    },
    get refusedAdmissions() {
      return refusedAdmissions;
    },
    readers(key) {
      enter();
      return entries.get(key)?.readers.size ?? pending.get(key)?.readers.size ?? 0;
    },
    get(key, req) {
      enter();
      const reader = req.reader;
      // Refuse before any build, and before the ledger stores anything of the request.
      if (closed || keyKindOf(key) === null || (reader !== undefined && !isReader(reader)))
        return refuse(req);
      /** The bytes that this request charges and releases, captured for this request only. */
      const delta: Delta = { charged: 0, released: 0 };
      if (req.bypass)
        return settle(key, req, keyInput(key), undefined, 'bypass', null, null, delta);
      const hit = entries.get(key);
      if (hit && hit.generation === req.generation) {
        if (reader !== undefined && !holdEntry(hit, reader, delta)) return refuse(req);
        hit.used = ++clock;
        finishRequest(req, keyInput(key), 'hit', null, null, delta, hit.value);
        return hit.value;
      }
      if (hit) delta.released += remove(key, 'invalidated', 'revision');
      const inFlight = pending.get(key);
      if (inFlight?.promise && inFlight.generation === req.generation) {
        // The hold belongs to this build: it leaves with the build, and never reaches another.
        if (
          inFlight.joins >= LEDGER_LIMITS.joins ||
          (reader !== undefined && !holdBuild(inFlight, reader))
        )
          return refuse(req);
        inFlight.joins += 1;
        const input = keyInput(key);
        // A join of a build that fails is still a request: record it, then pass the error on.
        return apply(promiseThen, inFlight.promise, [
          (v: V) => {
            finishRequest(req, input, 'join', null, null, delta, v);
            return v;
          },
          (error: unknown) => {
            finishRequest(req, input, 'join', null, null, delta);
            throw error;
          },
        ]) as Promise<V>;
      }
      if (inFlight) {
        // A build for another generation, or a synchronous build that cannot be joined, loses
        // admission to this request. Its own callers still receive the value that they asked for.
        pending.delete(key);
        if (inFlight.generation !== req.generation)
          setDropped(key, { reason: 'changed-input', invalidation: 'revision' });
      }
      const why = droppedOf(key);
      const reason: MissReason =
        why?.reason ?? (forgotDropped && !isObjectKey(key) ? 'missing-proof' : 'cold');
      const invalidation = why?.invalidation ?? null;
      // Claim admission only with a free build slot and a key proven within the byte limit.
      let claim: Pending<V> | undefined;
      if (pending.size < pendingLimit) {
        const keyCharge = estimate(chargeKey, key);
        const keyBytes = keyCharge ? totalOf(keyCharge) : Infinity;
        if (keyBytes <= options.limitBytes) {
          const own: Pending<V> = {
            generation: req.generation,
            keyBytes,
            readers: new Set(),
            holdBytes: 0,
            joins: 0,
          };
          // A hold that the build could never admit is refused before the build starts.
          if (reader !== undefined && !holdBuild(own, reader)) return refuse(req);
          claim = own;
        }
      }
      return settle(key, req, keyInput(key), claim, 'miss', reason, invalidation, delta);
    },
    invalidate(key, reason) {
      enter();
      const hadBuild = pending.delete(key);
      const hadEntry = entries.has(key);
      if (hadEntry) remove(key, 'invalidated', reason);
      else if (hadBuild)
        setDropped(key, {
          reason: reason === 'close' ? 'closed' : 'changed-input',
          invalidation: reason,
        });
      return hadEntry || hadBuild;
    },
    release(key, reader) {
      enter();
      const claim = pending.get(key);
      if (claim?.readers.delete(reader)) claim.holdBytes -= readerBytes(reader);
      const e = entries.get(key);
      if (!e?.readers.delete(reader)) return;
      const bytes = readerBytes(reader);
      e.own -= bytes;
      retained -= bytes;
      collector.cacheEntries({ owner, read, releasedBytes: bytes });
    },
    dispose() {
      enter();
      // Release every entry, even when one release throws: collect the keys first.
      closed = true;
      pending.clear();
      const keys = [...entries.keys()];
      let first: unknown;
      for (const k of keys)
        try {
          remove(k, 'invalidated', 'close');
        } catch (error) {
          first ??= error;
        }
      // Hold no key, item or buffer after close: later requests are refusals and miss nothing.
      entries.clear();
      bufferRefs.clear();
      droppedObjects = new WeakMap();
      droppedValues.clear();
      forgotDropped = false;
      primitiveInputs.clear();
      visited.clear();
      if (first !== undefined) throw first;
    },
  };
}

/** One observation of the Bun heap after a full collection, with buffers kept apart. */
export interface HeapObservation {
  /** The heap without the separate backing storage of buffers. */
  readonly heapBytes: number;
  /** The separate backing storage of buffers. Never added to `heapBytes` twice. */
  readonly bufferBytes: number;
}

/** The Bun heap after a full collection. Test-side only: it imports `bun:jsc`. */
export async function observeHeap(): Promise<HeapObservation> {
  const { heapStats } = await import('bun:jsc');
  Bun.gc(true);
  const h = heapStats();
  return { heapBytes: h.heapSize - h.extraMemorySize, bufferBytes: h.extraMemorySize };
}

/** The noise allowance of repeated runs with one cache setting, frozen before a comparison. */
export interface NoiseAllowance {
  readonly bytes: number;
  /** False with fewer than the minimum samples, or with a sample that is not finite. */
  readonly complete: boolean;
}

/**
 * The allowance from the growths of repeated runs with the same setting: twice their spread, and
 * at least `floorBytes`. It is incomplete with fewer than `minSamples` growths or a growth that is
 * not finite. Never raise an allowance to pass a comparison.
 */
export function noiseAllowance(
  growths: readonly number[],
  { minSamples = 5, floorBytes = 64 * 1024 } = {}
): NoiseAllowance {
  // One sample has no spread: at least two, whatever `minSamples` asks.
  const needed = Number.isFinite(minSamples) ? Math.max(2, minSamples) : Infinity;
  if (
    growths.length < needed ||
    !growths.every(Number.isFinite) ||
    !Number.isFinite(floorBytes) ||
    floorBytes < 0
  )
    return { bytes: Infinity, complete: false };
  const spread = Math.max(...growths) - Math.min(...growths);
  return { bytes: Math.max(floorBytes, 2 * spread), complete: true };
}

/** The verdict of one paired calibration run. */
export type CalibrationVerdict =
  | { readonly outcome: 'pass' }
  | { readonly outcome: 'fail'; readonly excessBytes: number }
  | {
      readonly outcome: 'incomplete';
      readonly reason: 'noise' | 'insensitive-control' | 'invalid-sample';
    };

/**
 * Compares the observed growth above the warmed start with the change of unique charges. Fails on
 * growth above the charge plus the frozen allowance. A control that did not detect its injected
 * buffer, an incomplete allowance, or a growth or allowance that is not a finite number (`NaN`,
 * an infinity, a negative allowance) leaves the calibration incomplete, never passed.
 */
export function calibrate(input: {
  readonly observedGrowth: number;
  readonly chargedGrowth: number;
  readonly allowance: NoiseAllowance;
  readonly controlDetected: boolean;
}): CalibrationVerdict {
  if (input.allowance.complete !== true) return { outcome: 'incomplete', reason: 'noise' };
  if (input.controlDetected !== true)
    return { outcome: 'incomplete', reason: 'insensitive-control' };
  const finite = (n: unknown): n is number => typeof n === 'number' && Number.isFinite(n);
  if (
    !finite(input.observedGrowth) ||
    !finite(input.chargedGrowth) ||
    !finite(input.allowance.bytes) ||
    input.allowance.bytes < 0
  )
    return { outcome: 'incomplete', reason: 'invalid-sample' };
  const excess = input.observedGrowth - input.chargedGrowth - input.allowance.bytes;
  return excess > 0 ? { outcome: 'fail', excessBytes: excess } : { outcome: 'pass' };
}
