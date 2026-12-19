// The source trees that the inventory reads: the working tree (with untracked files), the
// staged index, a committed revision, and an in-memory tree for tests. A tree yields text only.
// Nothing here imports, evaluates or builds the files that it reads, so a base revision never
// runs. Git runs without a shell, with fixed arguments, and a revision name must pass
// `safeRevision` before it reaches git.

import { spawnSync } from 'node:child_process';
import {
  closeSync,
  constants,
  fstatSync,
  lstatSync,
  openSync,
  readSync,
  realpathSync,
} from 'node:fs';
import { join, sep } from 'node:path';

import { safePath, sha256 } from './redact.ts';
import type { SkipReason } from './types.ts';

/** One readable source tree. */
export interface SourceTree {
  /** `working`, `staged`, a commit ID, or the label of an in-memory tree. */
  readonly label: string;
  /** The repository-relative paths that the inventory may analyze, sorted. */
  readonly paths: readonly string[];
  /** The text of one path, or undefined when it is unreadable or past a limit. */
  read(path: string): string | undefined;
  /**
   * The files that the tree left out, with a reason code. An analyzed path that a tree leaves
   * out makes its inventory incomplete (`Inventory.complete`), never silently smaller.
   */
  readonly skipped: readonly { readonly path: string; readonly reason: SkipReason }[];
}

/** The limits of one tree. Every tree applies them before it holds text. */
export interface TreeLimits {
  readonly maxFiles: number;
  readonly maxFileBytes: number;
  readonly maxTotalBytes: number;
}

export const DEFAULT_LIMITS: TreeLimits = {
  maxFiles: 4000,
  maxFileBytes: 512 * 1024,
  maxTotalBytes: 48 * 1024 * 1024,
};

/** The git pathspecs that the inventory reads. Data files are listed one by one. */
export const PATHSPECS: readonly string[] = ['packages', 'scripts/parity/parity.contract.json'];

const SOURCE = /\.(ts|tsx|mts)$/;
const DATA = new Set([
  'scripts/parity/parity.contract.json',
  'packages/editor-api/compat/manifest.json',
]);

/**
 * True for a path that the inventory analyzes: shipped source of a package, or one of the data
 * files of `DATA`. Tests, declarations, builds and dependencies are left out.
 */
export function analyzedPath(path: string): boolean {
  if (DATA.has(path)) return true;
  if (!/^packages\/[a-z0-9-]+\/src\//.test(path) || !SOURCE.test(path)) return false;
  if (path.endsWith('.d.ts') || path.includes('/node_modules/')) return false;
  return (
    !/(^|\/)(__tests__|__fixtures__|test|tests)\//.test(path) && !/\.(test|spec)\.tsx?$/.test(path)
  );
}

/** The git modes of regular files. */
const REGULAR = new Set(['100644', '100755']);

/** Record each analyzed path of a symbolic link or a submodule as unsafe. */
function skipUnsafe(
  paths: readonly string[],
  skipped: { path: string; reason: SkipReason }[]
): void {
  for (const path of paths)
    if (analyzedPath(path))
      skipped.push({
        path: safePath(path) ? path : `unsafe#${sha256(path).slice(0, 12)}`,
        reason: 'unsafe-path',
      });
}

const REVISION = /^[A-Za-z0-9_][A-Za-z0-9_./~^@{}-]{0,199}$/;

/** True for a revision name that cannot read as a git option or a shell word. */
export function safeRevision(rev: string): boolean {
  return REVISION.test(rev) && !rev.includes('..') && !rev.includes('@{-');
}

function git(
  root: string,
  args: readonly string[],
  input?: string,
  maxBuffer = 16 * 1024 * 1024
): Buffer {
  const run = spawnSync('git', ['-C', root, ...args], {
    input,
    maxBuffer,
    timeout: 30_000,
    stdio: ['pipe', 'pipe', 'pipe'],
  });
  if (run.status !== 0 || run.error) throw new Error(`git ${args[0]} failed`);
  return run.stdout;
}

function nulList(buf: Buffer): string[] {
  return buf
    .toString('utf8')
    .split('\0')
    .filter((s) => s.length > 0);
}

interface Selection {
  readonly keep: string[];
  readonly skipped: { path: string; reason: SkipReason }[];
}

/** Keep the analyzed and safe paths, sorted, up to the file limit. */
function select(paths: readonly string[], limits: TreeLimits): Selection {
  const keep: string[] = [];
  const skipped: { path: string; reason: SkipReason }[] = [];
  for (const path of [...new Set(paths)].sort()) {
    if (!analyzedPath(path)) continue;
    // An unsafe path is never echoed: the record carries a digest of it.
    if (!safePath(path))
      skipped.push({ path: `unsafe#${sha256(path).slice(0, 12)}`, reason: 'unsafe-path' });
    else if (keep.length >= limits.maxFiles) skipped.push({ path, reason: 'file-limit' });
    else keep.push(path);
  }
  return { keep, skipped };
}

/** A tree over a map of texts, already bounded. */
function textTree(
  label: string,
  texts: ReadonlyMap<string, string>,
  skipped: { path: string; reason: SkipReason }[]
): SourceTree {
  return {
    label,
    paths: [...texts.keys()].sort(),
    read: (path) => texts.get(path),
    skipped,
  };
}

/** Check the object sizes before requesting any body. The same blob can occur at many paths. */
function readBlobs(
  root: string,
  entries: readonly { path: string; oid: string }[],
  limits: TreeLimits,
  skipped: { path: string; reason: SkipReason }[]
): Map<string, string> {
  const texts = new Map<string, string>();
  if (entries.length === 0) return texts;
  // Each response header holds an object ID, type, decimal size and LF.
  const overhead = Math.max(4096, entries.length * 100);
  const info = git(
    root,
    ['cat-file', '--batch-check'],
    entries.map((e) => e.oid).join('\n') + '\n',
    overhead
  )
    .toString('utf8')
    .split('\n');
  const accepted: { path: string; oid: string; size: number }[] = [];
  let total = 0;
  for (const [i, entry] of entries.entries()) {
    const [oid, type, bytes] = (info[i] ?? '').split(' ');
    const size = Number(bytes);
    if (oid !== entry.oid || type !== 'blob' || !Number.isSafeInteger(size) || size < 0)
      skipped.push({ path: entry.path, reason: 'unreadable' });
    else if (size > limits.maxFileBytes || total + size > limits.maxTotalBytes)
      skipped.push({ path: entry.path, reason: 'too-large' });
    else {
      accepted.push({ ...entry, size });
      total += size;
    }
  }
  if (!accepted.length) return texts;
  const out = git(
    root,
    ['cat-file', '--batch'],
    accepted.map((e) => e.oid).join('\n') + '\n',
    total + overhead
  );
  let at = 0;
  for (const { path, oid, size } of accepted) {
    const eol = out.indexOf(10, at);
    if (
      eol < 0 ||
      out.toString('utf8', at, eol) !== `${oid} blob ${size}` ||
      out[eol + size + 1] !== 10
    )
      throw new Error('Incomplete source batch.');
    at = eol + 1;
    texts.set(path, out.toString('utf8', at, at + size));
    at += size + 1;
  }
  return texts;
}

/**
 * The tree of a committed revision, read as blobs. The revision must pass `safeRevision`. The
 * label is the resolved commit ID.
 */
export function revisionTree(root: string, rev: string, limits = DEFAULT_LIMITS): SourceTree {
  if (!safeRevision(rev)) throw new Error('revisionTree: the revision name is not allowed');
  const commit = git(root, [
    'rev-parse',
    '--verify',
    '--quiet',
    '--end-of-options',
    `${rev}^{commit}`,
  ])
    .toString('utf8')
    .trim();
  const rows = nulList(
    git(root, ['ls-tree', '-r', '-z', '--full-tree', commit, '--', ...PATHSPECS])
  );
  const oids = new Map<string, string>();
  const unsafe: string[] = [];
  for (const row of rows) {
    const tab = row.indexOf('\t');
    const [mode, type, oid] = row.slice(0, tab).split(' ');
    // Only regular files: a symbolic link (120000) or a submodule (160000) is unsafe.
    if (type === 'blob' && oid && REGULAR.has(mode!)) oids.set(row.slice(tab + 1), oid);
    else unsafe.push(row.slice(tab + 1));
  }
  const { keep, skipped } = select([...oids.keys()], limits);
  skipUnsafe(unsafe, skipped);
  const texts = readBlobs(
    root,
    keep.map((path) => ({ path, oid: oids.get(path)! })),
    limits,
    skipped
  );
  return textTree(commit, texts, skipped);
}

/** The tree of the staged index: what the next commit holds. */
export function stagedTree(root: string, limits = DEFAULT_LIMITS): SourceTree {
  const rows = nulList(git(root, ['ls-files', '-s', '-z', '--', ...PATHSPECS]));
  const oids = new Map<string, string>();
  const unsafe: string[] = [];
  const conflicted: string[] = [];
  for (const row of rows) {
    const tab = row.indexOf('\t');
    const [mode, oid, stage] = row.slice(0, tab).split(' ');
    const path = row.slice(tab + 1);
    if (!REGULAR.has(mode!)) unsafe.push(path);
    // A conflicted path has stages 1 to 3 and no stage 0 entry: it is unreadable.
    else if (stage !== '0') conflicted.push(path);
    else if (oid) oids.set(path, oid);
  }
  const { keep, skipped } = select([...oids.keys()], limits);
  skipUnsafe(unsafe, skipped);
  for (const path of new Set(conflicted))
    if (analyzedPath(path) && safePath(path)) skipped.push({ path, reason: 'unreadable' });
  const texts = readBlobs(
    root,
    keep.map((path) => ({ path, oid: oids.get(path)! })),
    limits,
    skipped
  );
  return textTree('staged', texts, skipped);
}

/**
 * The working tree: tracked and untracked files that git does not ignore, as they are on disk.
 * A symbolic link, a path under a linked directory, a path that resolves outside the checkout,
 * and any other entry that is not a regular file are skipped as `unsafe-path`. A deleted file is
 * absent from the tree. Any other read error is skipped as `unreadable`.
 */
export function workingTree(root: string, limits = DEFAULT_LIMITS): SourceTree {
  const listed = nulList(
    git(root, ['ls-files', '-z', '--cached', '--others', '--exclude-standard', '--', ...PATHSPECS])
  );
  const { keep, skipped } = select(listed, limits);
  const texts = new Map<string, string>();
  const realRoot = realpathSync(root);
  const dirs = new Map<string, boolean>();
  let total = 0;
  for (const path of keep) {
    const full = join(root, path);
    let size: number;
    try {
      const stat = lstatSync(full);
      if (!stat.isFile() || linkedParent(root, path, dirs)) {
        skipped.push({ path, reason: 'unsafe-path' });
        continue;
      }
      const real = realpathSync(full);
      if (!real.startsWith(realRoot + sep)) {
        skipped.push({ path, reason: 'unsafe-path' });
        continue;
      }
      size = stat.size;
    } catch (error) {
      // Deleted in the working tree: not part of it. Any other failure is a gap.
      if ((error as NodeJS.ErrnoException).code !== 'ENOENT')
        skipped.push({ path, reason: 'unreadable' });
      continue;
    }
    if (size > limits.maxFileBytes || total + size > limits.maxTotalBytes) {
      skipped.push({ path, reason: 'too-large' });
      continue;
    }
    try {
      // An editor can replace a file between the size check and the read.
      const fd = openSync(full, constants.O_RDONLY | constants.O_NOFOLLOW | constants.O_NONBLOCK);
      try {
        const stat = fstatSync(fd);
        if (!stat.isFile() || stat.size !== size) throw new Error('Source changed.');
        const data = Buffer.alloc(size + 1);
        let at = 0;
        while (at < data.length) {
          const n = readSync(fd, data, at, data.length - at, null);
          if (!n) break;
          at += n;
        }
        if (at !== size) throw new Error('Source changed.');
        texts.set(path, data.toString('utf8', 0, size));
      } finally {
        closeSync(fd);
      }
      total += size;
    } catch {
      skipped.push({ path, reason: 'unreadable' });
    }
  }
  return textTree('working', texts, skipped);
}

/** True when a directory on the path, below the root, is a symbolic link or no directory. */
function linkedParent(root: string, path: string, dirs: Map<string, boolean>): boolean {
  const parts = path.split('/').slice(0, -1);
  for (let i = 1; i <= parts.length; i += 1) {
    const dir = parts.slice(0, i).join('/');
    let linked = dirs.get(dir);
    if (linked === undefined) {
      const stat = lstatSync(join(root, dir));
      linked = stat.isSymbolicLink() || !stat.isDirectory();
      dirs.set(dir, linked);
    }
    if (linked) return true;
  }
  return false;
}

/** An in-memory tree, for generated cases. It applies the same path rules and limits. */
export function memoryTree(
  label: string,
  files: Readonly<Record<string, string>>,
  limits = DEFAULT_LIMITS
): SourceTree {
  const { keep, skipped } = select(Object.keys(files), limits);
  const texts = new Map<string, string>();
  let total = 0;
  for (const path of keep) {
    const text = files[path]!;
    const size = Buffer.byteLength(text);
    if (size > limits.maxFileBytes || total + size > limits.maxTotalBytes)
      skipped.push({ path, reason: 'too-large' });
    else {
      texts.set(path, text);
      total += size;
    }
  }
  return textTree(label, texts, skipped);
}
