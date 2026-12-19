// The base evidence reader over a temporary git history: a base before the action checks, a
// valid evidence file, the adapter filter, and every unavailable form (no file, malformed JSON,
// an invalid record, a link, a hidden folder, a large blob, an unresolved or unsafe revision).

import { afterAll, beforeAll, describe, expect, test } from 'bun:test';
import { spawnSync } from 'node:child_process';
import { mkdirSync, mkdtempSync, readdirSync, rmSync, symlinkSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join } from 'node:path';

import { sha256 } from '../action-inventory/redact.ts';
import type { OutcomeEvidence } from '../action-inventory/types.ts';
import { RUNNER_ENTRY, VERIFIED_PATH, priorEvidence } from './prior.ts';

let root = '';

function git(...args: string[]): string {
  const env: Record<string, string> = {};
  for (const [k, v] of Object.entries(process.env))
    if (v !== undefined && !k.startsWith('GIT_')) env[k] = v;
  const run = spawnSync(
    'git',
    ['-C', root, '-c', 'user.name=t', '-c', 'user.email=t@example.com', ...args],
    { encoding: 'utf8', env: { ...env, GIT_CONFIG_NOSYSTEM: '1', GIT_CONFIG_GLOBAL: '/dev/null' } }
  );
  if (run.status !== 0) throw new Error(`git ${args[0]}: ${run.stderr}`);
  return run.stdout.trim();
}

/** Replace the whole tree with `files` (a string, or `{ link }` for a symbolic link) and commit. */
function commit(files: Record<string, string | Buffer | { link: string }>): string {
  git('rm', '-r', '-q', '--cached', '--ignore-unmatch', '.');
  for (const name of readdirSync(root))
    if (name !== '.git') rmSync(join(root, name), { recursive: true, force: true });
  for (const [path, body] of Object.entries(files)) {
    const at = join(root, path);
    mkdirSync(dirname(at), { recursive: true });
    if (typeof body === 'object' && !Buffer.isBuffer(body)) symlinkSync(body.link, at);
    else writeFileSync(at, body);
  }
  git('add', '-A');
  git('commit', '-q', '--allow-empty', '-m', 'step');
  return git('rev-parse', 'HEAD');
}

const record = (adapter: OutcomeEvidence['adapter'], check: string): OutcomeEvidence => ({
  subject: { kind: 'route', id: 'toolbar:font.bold' },
  fingerprint: sha256('fp'),
  check,
  adapter,
  state: 'editable',
  inputDigest: sha256('input').slice(0, 32),
  expected: 'applied',
  actual: 'applied',
});
const CORE = record('core', 'case.core');
const REACT = record('react', 'case.react');
const file = (records: unknown[]) => JSON.stringify({ schema: 1, records });

beforeAll(() => {
  root = mkdtempSync(join(tmpdir(), 'prior-evidence-'));
  git('init', '-q');
  writeFileSync(join(root, 'other.txt'), 'x');
});
afterAll(() => {
  if (root) rmSync(root, { recursive: true, force: true });
});

describe('priorEvidence', () => {
  test('a base before the action checks has no prior evidence: an empty list', () => {
    const rev = commit({ 'other.txt': 'base', 'scripts/bench/args.ts': 'export {};' });
    expect(priorEvidence(root, rev, false)).toEqual([]);
    expect(priorEvidence(root, rev, true)).toEqual([]);
  });

  test('a base with the runner and no evidence file is unavailable', () => {
    const rev = commit({ [RUNNER_ENTRY]: 'export {};' });
    expect(priorEvidence(root, rev, false)).toBeUndefined();
  });

  test('a fast run checks core and server and a browser run checks all adapters', () => {
    const server = { ...CORE, adapter: 'server' as const };
    const rev = commit({
      [RUNNER_ENTRY]: 'export {};',
      [VERIFIED_PATH]: file([CORE, server, REACT]),
    });
    expect(priorEvidence(root, rev, false)).toEqual([CORE, server]);
    expect(priorEvidence(root, rev, true)).toEqual([CORE, server, REACT]);
  });

  test('an evidence file without the runner entry still counts', () => {
    const rev = commit({ [VERIFIED_PATH]: file([CORE]) });
    expect(priorEvidence(root, rev, false)).toEqual([CORE]);
  });

  test('a file with only browser records gives an empty core list, not unavailable', () => {
    const rev = commit({ [RUNNER_ENTRY]: 'export {};', [VERIFIED_PATH]: file([REACT]) });
    expect(priorEvidence(root, rev, false)).toEqual([]);
  });

  test('malformed, invalid or unreadable files are unavailable', () => {
    for (const body of [
      '{',
      '',
      '[]',
      JSON.stringify({ schema: 2, records: [] }),
      file([{ ...CORE, check: '$(touch x)' }]),
      file([{ ...CORE, extra: 1 }]),
      Buffer.from([0x7b, 0xff, 0xfe, 0x7d]),
    ]) {
      const rev = commit({ [RUNNER_ENTRY]: 'export {};', [VERIFIED_PATH]: body });
      expect(priorEvidence(root, rev, true)).toBeUndefined();
    }
  });

  test('a large file is unavailable', () => {
    const rev = commit({ [RUNNER_ENTRY]: 'export {};', [VERIFIED_PATH]: file([CORE, REACT]) });
    expect(priorEvidence(root, rev, true, 64)).toBeUndefined();
  });

  test('a link in place of the file or a folder is unavailable, never a first introduction', () => {
    let rev = commit({
      [RUNNER_ENTRY]: 'export {};',
      'outside.json': file([CORE]),
      [VERIFIED_PATH]: { link: '../../../outside.json' },
    });
    expect(priorEvidence(root, rev, false)).toBeUndefined();
    rev = commit({
      'elsewhere/action-runner/verified.json': file([CORE]),
      'scripts/bench': { link: '../elsewhere' },
    });
    expect(priorEvidence(root, rev, false)).toBeUndefined();
    rev = commit({ 'scripts/bench/action-runner': 'not a folder' });
    expect(priorEvidence(root, rev, false)).toBeUndefined();
  });

  test('a similar path does not stand in for the trusted path', () => {
    const rev = commit({
      [RUNNER_ENTRY]: 'export {};',
      [`${VERIFIED_PATH}.bak`]: file([CORE]),
      'scripts/bench/action-runner/verified/x.json': file([CORE]),
    });
    expect(priorEvidence(root, rev, false)).toBeUndefined();
  });

  test('an unresolved, abbreviated, symbolic or non-commit revision is unavailable', () => {
    const rev = commit({ [VERIFIED_PATH]: file([CORE]) });
    const tree = git('rev-parse', `${rev}^{tree}`);
    for (const bad of [
      '0'.repeat(40),
      rev.slice(0, 12),
      'HEAD',
      `${rev}~0`,
      `--output=${rev}`,
      tree,
    ])
      expect(priorEvidence(root, bad, false)).toBeUndefined();
    expect(priorEvidence(join(root, 'missing-folder'), rev, false)).toBeUndefined();
  });
});
