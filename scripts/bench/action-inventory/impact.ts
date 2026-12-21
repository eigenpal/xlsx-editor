// The impact set of a change, for watch mode, staged checks and base comparison: the subjects
// whose fingerprint changed, the new and the removed subjects. A fingerprint holds the binding,
// the enclosing symbol and the helper bodies, so a changed shared helper reaches every subject
// that uses it. An empty set is never assumed: a new or changed dynamic site, an incomplete
// inventory or a missing base selects every subject.

import { subjectsOf } from './coverage.ts';
import { INVENTORY_SCHEMA, type Inventory } from './types.ts';

export interface Impact {
  /** The affected head subject IDs, sorted. Every subject when `all` is true. */
  readonly ids: readonly string[];
  /** Base subject IDs that the head no longer has. */
  readonly removed: readonly string[];
  /** True when the change cannot be bounded statically. */
  readonly all: boolean;
  /** Reason codes for `all`, sorted: `no-base`, `schema-mismatch`, `incomplete`, `dynamic-site`. */
  readonly reasons: readonly string[];
}

/** The subjects that a change from `base` to `head` affects. */
export function affectedSubjects(base: Inventory | undefined, head: Inventory): Impact {
  const now = subjectsOf(head);
  const reasons = new Set<string>();
  if (!base) reasons.add('no-base');
  else if (base.schema !== INVENTORY_SCHEMA) reasons.add('schema-mismatch');
  if (!head.complete || (base && !base.complete)) reasons.add('incomplete');
  const before = base && base.schema === INVENTORY_SCHEMA ? subjectsOf(base) : new Map();
  const ids: string[] = [];
  for (const s of now.values()) {
    const prior = before.get(s.id);
    if (prior && prior.fingerprint === s.fingerprint) continue;
    ids.push(s.id);
    // A new or changed dynamic site can reach any reader: the change is unbounded.
    if (s.kind === 'dynamic' && before.size > 0) reasons.add('dynamic-site');
  }
  const removed = [...before.keys()].filter((id) => !now.has(id)).sort();
  const all = reasons.size > 0;
  return {
    ids: all ? [...now.keys()].sort() : ids.sort(),
    removed,
    all,
    reasons: [...reasons].sort(),
  };
}

/**
 * The subjects owned by, handled in or reached through any of the changed paths, from one
 * inventory: a quick selection before the next link. A dynamic site in a changed path selects
 * every subject.
 */
export function subjectsInPaths(inv: Inventory, changed: readonly string[]): Impact {
  const paths = new Set(changed);
  const hit = (symbol: string): boolean => paths.has(symbol.split('#')[0]!);
  const ids = new Set<string>();
  for (const r of inv.routes) if (hit(r.owner) || r.handlers.some(hit)) ids.add(r.id);
  for (const c of inv.consumers) if (hit(c.site) || c.via.some(hit)) ids.add(c.id);
  let dynamic = false;
  for (const d of inv.dynamic)
    if (hit(d.site)) {
      ids.add(d.id);
      dynamic = true;
    }
  if (!inv.complete || dynamic) {
    const all = [...subjectsOf(inv).keys()].sort();
    return {
      ids: all,
      removed: [],
      all: true,
      reasons: [!inv.complete ? 'incomplete' : 'dynamic-site'],
    };
  }
  return { ids: [...ids].sort(), removed: [], all: false, reasons: [] };
}
