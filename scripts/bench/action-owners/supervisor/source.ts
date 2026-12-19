// Binds the supervisor owner checks to the source that they execute. Before the checks import
// any server module, `readScope` reads the TypeScript files of the bound folders from disk, and
// `scopeFingerprints` builds an inventory of only those files. Every fixed subject must have the
// same fingerprint there as in the head inventory, so a record can name only the code that ran.
// After the run, `readScope` runs again and the bytes must be unchanged.
import { createHash } from 'node:crypto';
import { lstatSync, readdirSync, readFileSync, realpathSync } from 'node:fs';
import { join, sep } from 'node:path';
import { buildInventory, memoryTree, subjectsOf } from '../../action-inventory/index.ts';
import { SCOPE_DIRS } from './subjects.ts';

/**
 * The folders that the binding reads: the scope, and the transport folder, because the
 * fingerprint of a scope route can cover a transport helper that the route calls.
 */
export const BIND_DIRS: readonly string[] = [...SCOPE_DIRS, 'packages/server/src/transport'];

const MAX_FILES = 400;
const MAX_FILE_BYTES = 512 * 1024;
const MAX_TOTAL_BYTES = 8 * 1024 * 1024;
const MAX_DEPTH = 4;

export interface ScopeSource {
  readonly files: Readonly<Record<string, string>>;
  /** SHA-256 over every path and its bytes, in path order. */
  readonly digest: string;
}

/**
 * Reads the regular `.ts` files under the scope folders, within fixed counts and sizes. Refuses a
 * symbolic link and a path that resolves outside `root`. A missing folder holds no files.
 */
export function readScope(root: string, dirs: readonly string[] = BIND_DIRS): ScopeSource {
  const realRoot = realpathSync(root);
  const files: Record<string, string> = Object.create(null);
  let count = 0;
  let total = 0;
  const walk = (rel: string, depth: number): void => {
    if (depth > MAX_DEPTH) throw new Error('scope too deep');
    const full = join(root, rel);
    let names: string[];
    try {
      names = readdirSync(full).sort();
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

/** The subject fingerprints of an inventory over only the scope files. */
export function scopeFingerprints(source: ScopeSource): Map<string, string> {
  const inventory = buildInventory(memoryTree('supervisor-scope', source.files));
  const out = new Map<string, string>();
  if (!inventory.complete) return out;
  for (const [id, s] of subjectsOf(inventory)) out.set(id, s.fingerprint);
  return out;
}
