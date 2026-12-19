// The verified outcome evidence of a base revision, read as one committed blob. Nothing here
// checks out, imports, builds or runs the base: git reads the tree and the blob as data, without
// a shell, with fixed arguments and a fixed trusted path. The revision must be a resolved commit
// ID (the label of `revisionTree`). The blob is untrusted and passes `parseEvidence`.
//
// The answer has three forms:
// - a list of records: the base holds a valid evidence file;
// - an empty list: the base predates the action checks (no runner entry and no evidence file),
//   so every check of the head is new;
// - undefined: the base evidence is unavailable (missing, malformed, unreadable or unresolved).
//   A caller treats it as unknown, never as an empty set.

import { spawnSync } from 'node:child_process';

import { parseEvidence } from '../action-inventory/evidence.ts';
import type { OutcomeEvidence } from '../action-inventory/types.ts';

const RUNNER = 'scripts/bench/action-runner';
/** The committed entry point of the action checks. Its absence marks a base before them. */
export const RUNNER_ENTRY = `${RUNNER}/main.ts`;
/** The trusted path of the verified outcome evidence of a revision. */
export const VERIFIED_PATH = `${RUNNER}/verified.json`;
/** The folders above the two paths. Each must be a tree, or absent, in the base. */
const ANCESTORS = ['scripts', 'scripts/bench', RUNNER] as const;

/** The largest evidence blob that the reader accepts. */
export const MAX_PRIOR_BYTES = 32 * 1024 * 1024;

const COMMIT = /^[0-9a-f]{40}$/;
const REGULAR = new Set(['100644', '100755']);
const TIMEOUT_MS = 30_000;

/**
 * Git without the variables that move the repository away from `root`. The arguments of every
 * call are fixed here; the only variable part is a commit ID that matched `COMMIT`.
 */
function git(root: string, args: readonly string[], input?: string, maxBuffer = 1024 * 1024) {
  const env: Record<string, string> = {};
  for (const [k, v] of Object.entries(process.env))
    if (v !== undefined && !k.startsWith('GIT_')) env[k] = v;
  env.GIT_CONFIG_NOSYSTEM = '1';
  env.GIT_TERMINAL_PROMPT = '0';
  const run = spawnSync('git', ['-C', root, ...args], {
    input,
    env,
    maxBuffer,
    timeout: TIMEOUT_MS,
    stdio: ['pipe', 'pipe', 'pipe'],
  });
  return run.status === 0 && !run.error ? run.stdout : undefined;
}

interface Entry {
  readonly mode: string;
  readonly type: string;
  readonly oid: string;
  readonly size: number;
}

/** The type of each object name, or `missing`. Undefined when git fails. */
function types(root: string, names: readonly string[]): string[] | undefined {
  const out = git(root, ['cat-file', '--batch-check'], names.map((n) => `${n}\n`).join(''));
  if (!out) return undefined;
  const lines = out.toString('utf8').split('\n').slice(0, names.length);
  if (lines.length !== names.length) return undefined;
  return lines.map((line, i) =>
    line === `${names[i]} missing` ? 'missing' : (line.split(' ')[1] ?? 'unknown')
  );
}

/** The entries of the two trusted paths, by path. Undefined when git fails. */
function entries(root: string, commit: string): Map<string, Entry> | undefined {
  const out = git(root, [
    'ls-tree',
    '-l',
    '-z',
    '--full-tree',
    commit,
    '--',
    RUNNER_ENTRY,
    VERIFIED_PATH,
  ]);
  if (!out) return undefined;
  const map = new Map<string, Entry>();
  for (const row of out.toString('utf8').split('\0')) {
    if (row.length === 0) continue;
    const tab = row.indexOf('\t');
    if (tab < 0) return undefined;
    const [mode, type, oid, size] = row.slice(0, tab).trim().split(/ +/);
    if (!mode || !type || !oid) return undefined;
    map.set(row.slice(tab + 1), { mode, type, oid, size: size === '-' ? NaN : Number(size) });
  }
  return map;
}

// The server harness has no browser dependency. Run its checks on every source change.
export function needsPage(adapter: OutcomeEvidence['adapter']): boolean {
  return adapter !== 'core' && adapter !== 'server';
}

/**
 * The verified outcome evidence that `revision` committed at `VERIFIED_PATH`. Without `browser`,
 * the core and server records count. See the header for the three forms of the answer.
 */
export function priorEvidence(
  root: string,
  revision: string,
  browser: boolean,
  maxBytes = MAX_PRIOR_BYTES
): OutcomeEvidence[] | undefined {
  if (!COMMIT.test(revision)) return undefined;
  const kinds = types(root, [`${revision}^{commit}`, ...ANCESTORS.map((a) => `${revision}:${a}`)]);
  if (!kinds || kinds[0] !== 'commit') return undefined;
  // A folder that is a link, a file or a submodule hides the two paths: unavailable, not absent.
  if (kinds.slice(1).some((k) => k !== 'tree' && k !== 'missing')) return undefined;
  const found = entries(root, revision);
  if (!found) return undefined;
  const blob = found.get(VERIFIED_PATH);
  if (!blob) return found.has(RUNNER_ENTRY) ? undefined : [];
  if (blob.type !== 'blob' || !REGULAR.has(blob.mode)) return undefined;
  if (!Number.isSafeInteger(blob.size) || blob.size < 2 || blob.size > maxBytes) return undefined;
  if (!/^[0-9a-f]{40,64}$/.test(blob.oid)) return undefined;
  const bytes = git(root, ['cat-file', 'blob', blob.oid], undefined, blob.size + 1);
  if (!bytes || bytes.length !== blob.size) return undefined;
  let value: unknown;
  try {
    value = JSON.parse(new TextDecoder('utf-8', { fatal: true }).decode(bytes));
  } catch {
    return undefined;
  }
  const parsed = parseEvidence(value);
  if (!parsed.ok) return undefined;
  return browser ? parsed.records : parsed.records.filter((r) => !needsPage(r.adapter));
}
