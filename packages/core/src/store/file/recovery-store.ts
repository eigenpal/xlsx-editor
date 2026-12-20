// The recovery store side of the save session: the reference store in memory, the turn in which
// the sessions of one page write to one store, the allocation of recovery owners, and the
// sequence numbers. What this page knows of a store lives in a WeakMap, as long as the store. The rules
// are those of `save-session.ts`, "Recovery ownership".

import { ownedBytes } from './owned-bytes.ts';

/**
 * Why a recovery copy was written.
 *
 * @public
 */
export type RecoveryReason = 'autosave' | 'failed-save' | 'conflict';

/**
 * A recovery copy, as its store lists it.
 *
 * @public
 */
export interface RecoveryCopy {
  /** Unique in the store: the session never writes an id that the store holds. */
  readonly id: string;
  /**
   * The label of the session that wrote it, such as a tab name, for display. Several sessions
   * can share a label; it never decides which copies a session removes.
   */
  readonly session: string;
  /**
   * The owner of the copy: a token that one save session allocated for itself, unique among the
   * records of the store. Only that session removes the copy; any other copy stays until the host
   * discards it.
   */
  readonly owner?: string;
  /**
   * The order of the copies in the store: a later copy has a larger number, also after the copies
   * before it were removed. The sessions of one page that share a store object write in turn and
   * never reuse a number. See `RecoveryStore.put` for a store that several pages share.
   */
  readonly sequence: number;
  readonly revision: number;
  readonly bytes: number;
  readonly reason: RecoveryReason;
}

/**
 * Where recovery copies go. The host implements it, for example over browser storage.
 * `memoryRecoveryStore` keeps them in memory, and follows every rule here.
 *
 * A store that several pages or windows share must keep these rules atomically, such as in one
 * transaction for each call, because the sessions of different pages do not wait for each other.
 *
 * @public
 */
export interface RecoveryStore {
  /**
   * Keep a copy. Reject, and keep nothing, when the store holds a record with the same `id`, or
   * a record with a `sequence` that is not smaller than the new one. The session then counts a
   * failure and writes another copy later; it never writes over a record. The store owns
   * `bytes`: it can keep or transfer them.
   */
  put(copy: RecoveryCopy, bytes: Uint8Array): Promise<void>;
  /** Every record that the store holds, of every owner. */
  list(): Promise<readonly RecoveryCopy[]>;
  /**
   * Read a copy of the bytes if the id, owner and sequence still match. Compare and read in
   * one operation. Return null if the copy disappeared or another copy now has its id.
   */
  get(expected: RecoveryCopy): Promise<Uint8Array | null>;
  /**
   * Remove the copy only if its id, owner and sequence still match. Compare and remove in
   * one operation. Return false if the copy disappeared or another copy now has its id.
   */
  remove(expected: RecoveryCopy): Promise<boolean>;
}

/**
 * The recovery writes of all sessions over one store object, in turn: each reads the largest
 * sequence number and writes the next, so two copies never take the same number.
 */
const recoveryChains = new WeakMap<RecoveryStore, Promise<unknown>>();

/** Run `step` after the recovery writes before it over `store`. @internal */
export function inTurn<T>(store: RecoveryStore, step: () => Promise<T>): Promise<T> {
  const before = recoveryChains.get(store) ?? Promise.resolve();
  const next = before.then(step, step);
  recoveryChains.set(
    store,
    next.then(
      () => undefined,
      () => undefined
    )
  );
  return next;
}

/**
 * What the sessions of this page know of one store object: the largest sequence number that they
 * wrote, and a count of the owners that they allocated. It lives as long as the store object.
 */
const storeState = new WeakMap<RecoveryStore, { sequence: number; owners: number }>();

function stateOf(store: RecoveryStore): { sequence: number; owners: number } {
  let s = storeState.get(store);
  if (!s) {
    s = { sequence: 0, owners: 0 };
    storeState.set(store, s);
  }
  return s;
}

/** The random source of the platform, where it has one. DOM-free: typed by its shape. */
const randomSource = (
  globalThis as { crypto?: { getRandomValues?: (array: Uint8Array) => Uint8Array } }
).crypto;

/** 128 random bits as hex, or a time and `Math.random` where the platform has no random source. */
function randomPart(): string {
  if (typeof randomSource?.getRandomValues === 'function') {
    const bytes = randomSource.getRandomValues(new Uint8Array(16));
    return Array.from(bytes, (b) => b.toString(16).padStart(2, '0')).join('');
  }
  return `${Date.now().toString(36)}-${Math.random().toString(36).slice(2)}`;
}

/**
 * @internal
 * Allocate an owner for a session labeled `label` over `store`: a random token with the count of
 * the owners that this page allocated over the store, so two sessions of the page never take the
 * same one, and that no record of the store holds. Null when no free token is found.
 */
export function allocateOwner(
  store: RecoveryStore,
  label: string,
  records: readonly RecoveryCopy[]
): string | null {
  const owners = new Set(records.map((c) => c.owner));
  const state = stateOf(store);
  for (let i = 0; i < 8; i += 1) {
    state.owners += 1;
    const candidate = `${label}#${randomPart()}#${state.owners}`;
    if (!owners.has(candidate)) return candidate;
  }
  return null;
}

/**
 * @internal
 * The sequence number of the next copy in `store`: larger than every listed record and than every
 * number that the sessions of this page wrote, also after those copies were removed.
 */
export function nextSequence(store: RecoveryStore, records: readonly RecoveryCopy[]): number {
  const state = stateOf(store);
  const listed = records.reduce(
    (n, c) => (Number.isSafeInteger(c.sequence) ? Math.max(n, c.sequence) : n),
    0
  );
  state.sequence = Math.max(state.sequence, listed) + 1;
  return state.sequence;
}

/** The records of a store list, with the fields that the session reads checked. @internal */
export function recordsOf(listed: unknown): RecoveryCopy[] {
  if (!Array.isArray(listed)) throw new TypeError('the recovery store list is not a list');
  return listed.filter(
    (c): c is RecoveryCopy =>
      c !== null && typeof c === 'object' && typeof (c as RecoveryCopy).id === 'string'
  );
}

/**
 * A recovery store in memory, for a host that keeps copies only for the page's life, and for
 * tests.
 *
 * @public
 */
export function memoryRecoveryStore(): RecoveryStore {
  const copies = new Map<string, { readonly copy: RecoveryCopy; readonly bytes: Uint8Array }>();
  const matching = ({ id, owner, sequence }: RecoveryCopy) => {
    const held = copies.get(id);
    return held && held.copy.owner === owner && held.copy.sequence === sequence ? held : null;
  };
  return {
    async put(copy, bytes) {
      // An id names one copy, and a later copy has a larger number: a put that breaks either is
      // refused, and nothing is written over.
      if (copies.has(copy.id)) throw new Error(`recovery copy ${copy.id} exists`);
      for (const held of copies.values())
        if (held.copy.sequence >= copy.sequence)
          throw new Error(`recovery copy ${copy.id} is not later than ${held.copy.id}`);
      // The store's own copy: a caller that changes or transfers its array changes nothing here.
      const own = ownedBytes(bytes);
      if (!own.ok) throw new Error(`recovery copy ${copy.id}: ${own.code}`);
      copies.set(copy.id, { copy: Object.freeze({ ...copy }), bytes: own.bytes });
    },
    async list() {
      return [...copies.values()].map((c) => c.copy).sort((a, b) => a.sequence - b.sequence);
    },
    async get(expected) {
      // A copy for each caller, so that no caller changes the kept bytes.
      const held = matching(expected);
      return held ? new Uint8Array(held.bytes) : null;
    },
    async remove(expected) {
      const held = matching(expected);
      return held !== null && copies.delete(held.copy.id);
    },
  };
}

/** Recovery copies pinned by one save session, in call order. @internal */
export type OwnedCopies = Map<string, { readonly ticket: number; readonly copy: RecoveryCopy }>;

/** Forget discarded or replaced copies before charging the count and byte limits. The store
 * checks the identity again at removal because another page can change it after the list. */
export async function pruneCopies(
  policy: { store: RecoveryStore; maxBytes: number; maxCopies: number },
  mine: OwnedCopies,
  savedThrough: number,
  work: { prunedCopies: number }
): Promise<void> {
  if (!mine.size) return;
  const held = new Map(recordsOf(await policy.store.list()).map((c) => [c.id, c]));
  let count = 0;
  let bytes = 0;
  // A late ticket cannot precede a newer one. Keep the newest prefix that fits both limits.
  for (const [id, { ticket, copy }] of [...mine].reverse()) {
    const record = held.get(id);
    if (!record || record.owner !== copy.owner || record.sequence !== copy.sequence) {
      mine.delete(id);
      continue;
    }
    count += 1;
    bytes += copy.bytes;
    if (ticket <= savedThrough || count > policy.maxCopies || bytes > policy.maxBytes) {
      if (await policy.store.remove(copy)) work.prunedCopies += 1;
      mine.delete(id);
    }
  }
}
