// The source trees over a temporary repository: a committed revision, the staged index and the
// working tree with untracked files. A base file that would leave a marker if it ran never runs.
// Symbolic links, linked directories and unsafe revision names are refused.

import { afterAll, beforeAll, describe, expect, test } from 'bun:test';
import { spawnSync } from 'node:child_process';
import { existsSync, mkdirSync, mkdtempSync, rmSync, symlinkSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

import { buildInventory } from './inventory.ts';
import { revisionTree, safeRevision, stagedTree, workingTree } from './source-tree.ts';
import { BASE, READERS } from './test-fixtures.ts';

let root = '';
let outside = '';

function git(...args: string[]): string {
  const run = spawnSync(
    'git',
    [
      '-C',
      root,
      '-c',
      'user.name=t',
      '-c',
      'user.email=t@example.invalid',
      '-c',
      'core.hooksPath=/dev/null',
      ...args,
    ],
    { encoding: 'utf8' }
  );
  if (run.status !== 0) throw new Error(run.stderr);
  return run.stdout.trim();
}

function write(path: string, text: string): void {
  mkdirSync(join(root, path, '..'), { recursive: true });
  writeFileSync(join(root, path), text);
}

const MARKER = 'ran-marker';

beforeAll(() => {
  root = mkdtempSync(join(tmpdir(), 'action-inventory-'));
  outside = mkdtempSync(join(tmpdir(), 'action-inventory-outside-'));
  git('init', '-q', '-b', 'main');
  for (const [path, text] of Object.entries(BASE)) write(path, text);
  // A module with a top-level side effect: if any tree ran it, the marker would appear.
  write(
    'packages/core/src/editor/side-effect.ts',
    `import { writeFileSync } from 'node:fs';\nwriteFileSync(${JSON.stringify(join(root, MARKER))}, 'x');\nexport const x = 1;\n`
  );
  git('add', '-A');
  git('commit', '-q', '-m', 'base');
  // Staged: a new shortcut. Working: a further untracked file and a deleted file.
  write(
    'packages/core/src/editor/grid-keys.ts',
    BASE['packages/core/src/editor/grid-keys.ts']!.replace(
      "  if (e.key === 'Delete')",
      "  if (mod && e.key === 'k') return (done(), host.toggle('bold'));\n  if (e.key === 'Delete')"
    )
  );
  git('add', 'packages/core/src/editor/grid-keys.ts');
  write('packages/react/src/Pane.tsx', `export function Pane() { return null; }\n`);
  rmSync(join(root, 'packages/core/src/editor/side-effect.ts'));
});

afterAll(() => {
  rmSync(root, { recursive: true, force: true });
  rmSync(outside, { recursive: true, force: true });
});

const keyIds = (tree: Parameters<typeof buildInventory>[0]) =>
  buildInventory(tree, { readers: READERS })
    .routes.map((r) => r.id)
    .filter((id) => id.includes('Mod+K'));

describe('trees', () => {
  test('oversized objects do not displace a later small object in a staged or committed batch', () => {
    const large = 'packages/core/src/a-large.ts';
    const small = 'packages/core/src/b-small.ts';
    const extra = 'packages/core/src/c-extra.ts';
    const paths = [large, small, extra];
    write(large, '/'.repeat(8192));
    write(small, 'export {};');
    write(extra, 'export {};');
    const limits = { maxFiles: 50, maxFileBytes: 64, maxTotalBytes: 10 };
    try {
      git('add', '--', ...paths);
      const staged = stagedTree(root, limits);
      git('commit', '-q', '--only', '-m', 'sizes', '--', ...paths);
      const saved = revisionTree(root, 'HEAD', limits);
      git('reset', '-q', '--soft', 'HEAD~1');
      for (const tree of [staged, saved, workingTree(root, limits)]) {
        expect(tree.paths).toEqual([small]);
        expect(tree.read(small)).toBe('export {};');
        expect(tree.skipped).toContainEqual({ path: large, reason: 'too-large' });
        expect(tree.skipped).toContainEqual({ path: extra, reason: 'too-large' });
      }
    } finally {
      git('rm', '-q', '--cached', '--', ...paths);
      for (const path of paths) rmSync(join(root, path));
    }
  });

  test('the revision tree reads committed blobs and labels them with the commit', () => {
    const tree = revisionTree(root, 'HEAD');
    expect(tree.label).toBe(git('rev-parse', 'HEAD'));
    expect(tree.paths).toContain('packages/core/src/editor/side-effect.ts');
    expect(keyIds(tree)).toEqual([]);
    expect(existsSync(join(root, MARKER))).toBe(false);
  });

  test('the staged tree holds the staged shortcut, not the untracked file', () => {
    const tree = stagedTree(root);
    expect(keyIds(tree)).toEqual(['key:core/handleKey:Mod+K>host.toggle(bold)']);
    expect(tree.paths).not.toContain('packages/react/src/Pane.tsx');
  });

  test('the working tree holds untracked files and leaves out deleted files', () => {
    const tree = workingTree(root);
    expect(tree.paths).toContain('packages/react/src/Pane.tsx');
    expect(tree.paths).not.toContain('packages/core/src/editor/side-effect.ts');
    expect(tree.skipped).toEqual([]);
    expect(existsSync(join(root, MARKER))).toBe(false);
  });

  test('symbolic links and linked directories are unsafe and make the inventory incomplete', () => {
    writeFileSync(join(outside, 'secret.ts'), 'export const secret = 1;\n');
    mkdirSync(join(outside, 'dir'));
    writeFileSync(join(outside, 'dir', 'inner.ts'), 'export const inner = 1;\n');
    symlinkSync(join(outside, 'secret.ts'), join(root, 'packages/core/src/link.ts'));
    symlinkSync(join(outside, 'dir'), join(root, 'packages/core/src/linked'));
    write('packages/core/src/linked-note.txt', 'not analyzed');
    try {
      const working = workingTree(root);
      expect(working.skipped).toEqual([
        { path: 'packages/core/src/link.ts', reason: 'unsafe-path' },
      ]);
      expect(working.paths.some((p) => p.includes('linked'))).toBe(false);
      expect(buildInventory(working, { readers: READERS }).complete).toBe(false);
      git('add', 'packages/core/src/link.ts');
      expect(stagedTree(root).skipped).toEqual([
        { path: 'packages/core/src/link.ts', reason: 'unsafe-path' },
      ]);
      git('commit', '-q', '-m', 'link');
      expect(revisionTree(root, 'HEAD').skipped).toEqual([
        { path: 'packages/core/src/link.ts', reason: 'unsafe-path' },
      ]);
    } finally {
      git('reset', '-q', '--soft', 'HEAD~1');
      git('rm', '-q', '--cached', 'packages/core/src/link.ts');
      rmSync(join(root, 'packages/core/src/link.ts'));
      rmSync(join(root, 'packages/core/src/linked'));
    }
  });

  test('a revision name that reads as an option or a range is refused before git runs', () => {
    for (const bad of ['--output=x', '-x', 'a..b', 'HEAD@{-1}', 'a b', '$(id)', ''])
      expect(safeRevision(bad)).toBe(false);
    for (const ok of ['HEAD', 'origin/main', 'HEAD~1', 'v1.0.0^{commit}', 'abc123'])
      expect(safeRevision(ok)).toBe(true);
    expect(() => revisionTree(root, '--output=/tmp/x')).toThrow('not allowed');
    expect(() => revisionTree(root, 'no-such-branch')).toThrow();
  });
});
