// Build the inventory of one source tree. Facts depend on the file text alone, so a cache keyed
// by path and digest lets a watcher analyze only the changed files and link again.

import { fileFacts, type FileFacts } from './facts.ts';
import { link, type LinkOptions } from './link.ts';
import { safePath, sha256 } from './redact.ts';
import { registrySkips } from './registry.ts';
import type { SourceTree } from './source-tree.ts';
import { INVENTORY_SCHEMA, type Inventory } from './types.ts';

/** File facts by path, each with the digest of the text it came from. */
export type FactCache = Map<string, FileFacts>;

export interface BuildOptions extends LinkOptions {
  /** Reuse facts of unchanged files. The build adds new facts and drops absent paths. */
  readonly cache?: FactCache;
}

/** The inventory of a tree. It reads text only. */
export function buildInventory(tree: SourceTree, options: BuildOptions = {}): Inventory {
  const facts: FileFacts[] = [];
  const skipped = [...tree.skipped];
  const cache = options.cache;
  for (const path of tree.paths) {
    if (!safePath(path)) continue;
    const text = tree.read(path);
    if (text === undefined) {
      skipped.push({ path, reason: 'unreadable' });
      continue;
    }
    const digest = sha256(text);
    let f = cache?.get(path);
    if (!f || f.digest !== digest) {
      try {
        f = fileFacts(path, text);
      } catch (error) {
        skipped.push({
          path,
          reason: error instanceof SyntaxError ? 'syntax-error' : 'parse-limit',
        });
        continue;
      }
      cache?.set(path, f);
    }
    facts.push(f);
    // A registry that the facts hold only in part proves no absence: report it as skipped.
    skipped.push(...registrySkips(f));
  }
  if (cache)
    for (const path of [...cache.keys()]) if (!tree.paths.includes(path)) cache.delete(path);
  const linked = link(facts, options);
  return {
    schema: INVENTORY_SCHEMA,
    revision: tree.label,
    treeDigest: sha256(facts.map((f) => `${f.path}\0${f.digest}`).join('\n')),
    files: facts.length,
    complete: skipped.length === 0,
    ...linked,
    skipped: skipped.sort((a, b) => (a.path < b.path ? -1 : 1)),
  };
}
