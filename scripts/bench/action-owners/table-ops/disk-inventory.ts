// The action inventory of the files on disk, for the table op tests: the paths that the inventory
// analyzes (`analyzedPath`), read straight from the checkout, with no git. So the tests run the
// same in a checkout, an archive and a CI clone of any depth.
//
// The walk is bounded: it follows no symbolic link, skips `node_modules` and dot directories,
// stops below a fixed depth, and refuses more entries than a fixed count. `memoryTree` then
// applies the file and byte limits of every source tree, and a path that it leaves out makes the
// inventory incomplete, never silently smaller.

import { lstatSync, readdirSync, readFileSync } from 'node:fs';
import { join, relative, sep } from 'node:path';
import {
  analyzedPath,
  buildInventory,
  memoryTree,
  PATHSPECS,
  type Inventory,
} from '../../action-inventory/index.ts';

/** The most directory entries that one walk visits. */
const MAX_ENTRIES = 40_000;
/** The deepest directory below a pathspec that one walk enters. */
const MAX_DEPTH = 16;

/** The analyzed files under `root`, by repository-relative path with `/` separators. */
export function diskFiles(root: string): Record<string, string> {
  const files: Record<string, string> = Object.create(null) as Record<string, string>;
  let entries = 0;
  const rel = (path: string) => relative(root, path).split(sep).join('/');
  const walk = (dir: string, depth: number) => {
    if (depth > MAX_DEPTH) throw new Error('the source tree is deeper than the walk allows');
    for (const name of readdirSync(dir).sort()) {
      entries += 1;
      if (entries > MAX_ENTRIES) throw new Error('the source tree has more entries than allowed');
      if (name === 'node_modules' || name.startsWith('.')) continue;
      const path = join(dir, name);
      const stat = lstatSync(path);
      if (stat.isSymbolicLink()) continue;
      if (stat.isDirectory()) walk(path, depth + 1);
      else if (stat.isFile() && analyzedPath(rel(path)))
        files[rel(path)] = readFileSync(path, 'utf8');
    }
  };
  for (const spec of PATHSPECS) {
    const path = join(root, spec);
    const stat = lstatSync(path);
    if (stat.isDirectory()) walk(path, 0);
    else if (stat.isFile()) files[spec] = readFileSync(path, 'utf8');
  }
  return files;
}

/** The inventory of the analyzed files on disk under `root`. */
export function diskInventory(root: string): Inventory {
  return buildInventory(memoryTree('disk', diskFiles(root)));
}
