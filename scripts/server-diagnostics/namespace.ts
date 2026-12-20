// The trace namespace of one test run (`openspec/changes/server-workbook-calculation/
// diagnostics.md`, "Correlation without authority": "Use a fresh trace namespace for each test
// run. Map actual identities to run-local ordinals inside the trusted harness").
//
// An identity is a positive safe integer of one kind: tenant, workbook, session, revision,
// request, attempt, job, worker or handoff. Each kind has its own ordinals, from 1, in the order
// of first use, so the same number of two kinds gives two unrelated ordinals. The namespace never
// returns or exports a raw identity, and it has no reverse lookup. Its size is bounded: past the
// capacity of a kind it refuses new identities and counts them, and the evidence is incomplete.

import { DIAGNOSTIC_LIMITS, IDENTITY_KINDS, type IdentityKind } from './catalog.ts';

export type OrdinalResult =
  | { readonly ok: true; readonly ordinal: number }
  | { readonly ok: false; readonly reason: 'invalid-id' | 'namespace-full' | 'closed' };

export interface NamespaceStats {
  /** The identities mapped, by kind. */
  readonly mapped: Readonly<Record<IdentityKind, number>>;
  readonly refusedInvalid: number;
  readonly refusedFull: number;
}

export interface RunNamespace {
  /** The ordinal of `id`, mapped on first use. Never throws. */
  ordinal(kind: IdentityKind, id: unknown): OrdinalResult;
  /** The ordinal of `id` when it is already mapped, without mapping it. */
  peek(kind: IdentityKind, id: unknown): number | null;
  stats(): NamespaceStats;
  /** Forgets every identity. Later calls refuse with `closed`. */
  close(): void;
}

/** Whether `id` is a positive safe integer. Zero, fractions, strings and big integers are not. */
export const isPositiveId = (id: unknown): id is number =>
  typeof id === 'number' && Number.isSafeInteger(id) && id > 0;

/** A fresh namespace. `capacity` bounds each kind and cannot exceed the design limit. */
export function createRunNamespace(options: { capacity?: number } = {}): RunNamespace {
  const capacity = Math.min(
    options.capacity ?? DIAGNOSTIC_LIMITS.identities,
    DIAGNOSTIC_LIMITS.identities
  );
  if (!Number.isSafeInteger(capacity) || capacity < 1)
    throw new TypeError('namespace capacity is not a positive whole number');
  let maps: Map<IdentityKind, Map<number, number>> | null = new Map(
    IDENTITY_KINDS.map((k) => [k, new Map<number, number>()])
  );
  let refusedInvalid = 0;
  let refusedFull = 0;
  const known = (kind: unknown): kind is IdentityKind =>
    typeof kind === 'string' && (IDENTITY_KINDS as readonly string[]).includes(kind);

  return {
    ordinal(kind, id) {
      if (maps === null) return { ok: false, reason: 'closed' };
      if (!known(kind) || !isPositiveId(id)) {
        refusedInvalid += 1;
        return { ok: false, reason: 'invalid-id' };
      }
      const map = maps.get(kind)!;
      const found = map.get(id);
      if (found !== undefined) return { ok: true, ordinal: found };
      if (map.size >= capacity) {
        refusedFull += 1;
        return { ok: false, reason: 'namespace-full' };
      }
      const ordinal = map.size + 1;
      map.set(id, ordinal);
      return { ok: true, ordinal };
    },
    peek(kind, id) {
      if (maps === null || !known(kind) || !isPositiveId(id)) return null;
      return maps.get(kind)!.get(id) ?? null;
    },
    stats() {
      const mapped = Object.create(null) as Record<IdentityKind, number>;
      for (const k of IDENTITY_KINDS) mapped[k] = maps?.get(k)?.size ?? 0;
      return Object.freeze({ mapped: Object.freeze(mapped), refusedInvalid, refusedFull });
    },
    close() {
      maps = null;
    },
  };
}
