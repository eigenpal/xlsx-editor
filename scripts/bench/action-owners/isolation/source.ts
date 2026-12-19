// Bind the isolation checks to the source that they execute. Before the run, `readScope` reads
// the TypeScript files of the owned folders from disk once. `scopeFingerprints` builds an
// inventory of only those files: every listed subject must have the same fingerprint there as
// in the head inventory, so a record can name only the code that ran. The harness bundle loads
// the owned files from this snapshot, never from disk (`snapshotPlugin`). After the run,
// `readScope` runs again and the bytes must be unchanged, so a concurrent edit fails the run.
// The same binding as the supervisor owner checks, for the isolation and transport folders.

import type { BunPlugin } from 'bun';
import { createHash } from 'node:crypto';
import { lstatSync, readdirSync, readFileSync, realpathSync } from 'node:fs';
import { join, relative, sep } from 'node:path';
import { buildInventory, memoryTree, subjectsOf } from '../../action-inventory/index.ts';

/** The folders that the checks execute. Neither imports a module outside the two. */
export const BIND_DIRS: readonly string[] = [
  'packages/server/src/isolation',
  'packages/server/src/transport',
];

/**
 * The harness folder. Its snapshot digest enters every record input, so a changed scenario,
 * size or fixture changes the input of every record.
 */
export const HARNESS_DIRS: readonly string[] = ['scripts/bench/action-owners/isolation/harness'];

const MAX_FILES = 400;
const MAX_FILE_BYTES = 512 * 1024;
const MAX_TOTAL_BYTES = 8 * 1024 * 1024;
const MAX_DEPTH = 4;

export interface ScopeSource {
  /** File text by repository-relative path. */
  readonly files: Readonly<Record<string, string>>;
  /** SHA-256 over every path and its bytes, in path order. */
  readonly digest: string;
}

/**
 * Read the regular `.ts` files under the folders, within fixed counts and sizes. Refuses a
 * symbolic link and a path that resolves outside `root`. A missing folder holds no files.
 */
export function readScope(root: string, dirs: readonly string[] = BIND_DIRS): ScopeSource {
  const realRoot = realpathSync(root);
  const files: Record<string, string> = Object.create(null);
  let count = 0;
  let total = 0;
  const walk = (rel: string, depth: number): void => {
    if (depth > MAX_DEPTH) throw new Error('scope too deep');
    let names: string[];
    try {
      names = readdirSync(join(root, rel)).sort();
    } catch {
      return;
    }
    for (const name of names) {
      const path = `${rel}/${name}`;
      const st = lstatSync(join(root, path));
      if (st.isSymbolicLink()) throw new Error('scope holds a link');
      if (st.isDirectory()) {
        walk(path, depth + 1);
        continue;
      }
      if (!st.isFile() || !name.endsWith('.ts')) continue;
      if (!realpathSync(join(root, path)).startsWith(realRoot + sep))
        throw new Error('scope path outside the root');
      if (++count > MAX_FILES || st.size > MAX_FILE_BYTES || (total += st.size) > MAX_TOTAL_BYTES)
        throw new Error('scope past its limits');
      files[path] = readFileSync(join(root, path), 'utf8');
    }
  };
  for (const dir of dirs) walk(dir, 0);
  const hash = createHash('sha256');
  for (const path of Object.keys(files).sort()) hash.update(path).update('\0').update(files[path]!);
  return { files, digest: hash.digest('hex') };
}

/** The subject fingerprints of an inventory over only the scope files. Empty if incomplete. */
export function scopeFingerprints(source: ScopeSource): Map<string, string> {
  const inventory = buildInventory(memoryTree('isolation-scope', source.files));
  const out = new Map<string, string>();
  if (!inventory.complete) return out;
  for (const [id, s] of subjectsOf(inventory)) out.set(id, s.fingerprint);
  return out;
}

/**
 * A bundler plugin that loads every file of the bound folders from the snapshots. A bound file
 * that the snapshots lack fails the build, so the bundle holds no bytes that were not bound.
 */
export function snapshotPlugin(
  root: string,
  source: ScopeSource,
  harness: ScopeSource,
  bound: readonly string[] = [...BIND_DIRS, ...HARNESS_DIRS]
): BunPlugin {
  const realRoot = realpathSync(root);
  const files: Record<string, string> = Object.assign(
    Object.create(null),
    source.files,
    harness.files
  );
  const dirs = bound.map((d) => d.split('/').join('[\\\\/]'));
  const filter = new RegExp(`[\\\\/](?:${dirs.join('|')})[\\\\/].*\\.ts$`);
  return {
    name: 'isolation-snapshot',
    setup(build) {
      build.onLoad({ filter }, (args) => {
        let rel = relative(root, args.path).split(sep).join('/');
        if (rel.startsWith('..')) rel = relative(realRoot, args.path).split(sep).join('/');
        const contents = files[rel];
        if (contents === undefined) throw new Error('unbound source');
        return { contents, loader: 'ts' };
      });
    },
  };
}
