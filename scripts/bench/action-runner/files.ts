// Input can come from an earlier checkout. Read one bounded, plain JSON file. Never pass
// file contents, flags or revisions to a shell. Never echo an input path on failure.
import { closeSync, constants, fstatSync, openSync, readSync, realpathSync } from 'node:fs';
import { isAbsolute, relative, resolve, sep } from 'node:path';
import { spawnSync } from 'node:child_process';
import { UsageError } from '../args.ts';
import { REPORT_LIMITS, type ActionReport } from '../action/schema.ts';
import { checkReport } from '../action/reconcile.ts';

function inside(folder: string, path: string) {
  const name = relative(folder, path);
  return name !== '' && !isAbsolute(name) && name !== '..' && !name.startsWith('..' + sep);
}

export function readJson(root: string, name: string, maxBytes: number): unknown {
  const dir = realpathSync(root);
  const path = resolve(dir, name);
  const invalid = () =>
    new UsageError('The comparison file must be a bounded action report in the checkout.');
  if (isAbsolute(name) || !inside(dir, path) || !path.endsWith('.json')) throw invalid();
  let fd: number | undefined;
  try {
    const actual = realpathSync(path);
    if (!inside(dir, actual) || path !== actual) throw invalid();
    fd = openSync(actual, constants.O_RDONLY | constants.O_NOFOLLOW | constants.O_NONBLOCK);
    const stat = fstatSync(fd);
    if (!stat.isFile() || stat.size < 2 || stat.size > maxBytes) throw invalid();
    const data = Buffer.alloc(stat.size + 1);
    let at = 0;
    while (at < data.length) {
      const n = readSync(fd, data, at, data.length - at, null);
      if (n === 0) break;
      at += n;
    }
    if (at !== stat.size) throw invalid();
    return JSON.parse(new TextDecoder('utf-8', { fatal: true }).decode(data.subarray(0, at)));
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code === 'ENOENT') return undefined;
    throw invalid();
  } finally {
    if (fd !== undefined) closeSync(fd);
  }
}

export function readBaseline(root: string, name: string): ActionReport | null {
  const value = readJson(root, name, REPORT_LIMITS.bytes * 2);
  if (value === undefined) return null;
  if (!checkReport(value).ok)
    throw new UsageError('The comparison file is not a valid action report.');
  return value as ActionReport;
}

export function revision(root: string): string {
  const args = { cwd: root, encoding: 'utf8' as const, maxBuffer: 1024 * 1024 };
  const status = spawnSync(
    'git',
    ['status', '--porcelain', '--untracked-files=normal', '--', 'packages', 'scripts', 'bun.lock'],
    args
  );
  if (status.status !== 0) return 'unknown';
  if (status.stdout.length) return 'worktree';
  const commit = spawnSync('git', ['rev-parse', '--verify', 'HEAD'], args);
  return commit.status === 0 && /^[a-f0-9]{40}$/.test(commit.stdout.trim())
    ? commit.stdout.trim()
    : 'unknown';
}
