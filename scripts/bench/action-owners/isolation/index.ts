// Executed checks of the isolation and transport owners of the server package
// (server-workbook-calculation, task 1.3, and workbook-action-performance, tasks 1.2 and 1.3).
// `runChecks` binds the outcome of each executed check to the current fingerprint of its
// inventory subject. It runs the checks in a Node.js child, the runtime of the server workers,
// from a bundle of `harness/`, because the stdio listeners behave differently in other runtimes.
//
// The `core` group (lifecycle routes) runs on every call. The `server` group (listener sites and
// the dynamic import) runs when `browser` is true, as the other adapter groups do.
//
// Before it runs anything, it checks the inventory against the fixed list of `sites.ts`: every
// owned subject must be listed, every listed subject must exist with the same kind, adapter and
// states, and every listener ordinal must still register its listed event.
//
// Source binding (`source.ts`): the owned folders and the harness folder are read once, within
// fixed bounds, before the run. Every listed subject must have the head fingerprint over that
// snapshot alone. The bundle loads those files from the snapshot only. After the run both folders
// are read again and must be unchanged. The harness snapshot digest enters every input digest.
// A record holds only fixed codes and digests. An error holds a fixed code and a fixed site key
// or check ID, or a digest of a subject ID.

import { spawn, spawnSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { basename, dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import {
  parseEvidence,
  subjectsOf,
  type Inventory,
  type OutcomeEvidence,
} from '../../action-inventory/index.ts';
import { ordinalProblems } from './ordinals.ts';
import {
  CHECKS,
  DYNAMIC,
  LISTENERS,
  OWNED_PREFIXES,
  ROUTES,
  SITES,
  statesOf,
  type CheckSpec,
  type Group,
  type Site,
} from './sites.ts';
import {
  HARNESS_DIRS,
  readScope,
  scopeFingerprints,
  snapshotPlugin,
  type ScopeSource,
} from './source.ts';

const HERE = dirname(fileURLToPath(import.meta.url));
const ROOT = resolve(HERE, '../../../..');
const HARNESS_BOUND_MS = 120_000;
const MAX_OUTPUT = 1024 * 1024;
const OUTCOME = /^[a-z0-9][a-z0-9.\-]{0,63}$/;
const NODE_MAJOR = 24;

const short = (id: string): string =>
  'd:' + createHash('sha256').update(id).digest('hex').slice(0, 12);

/** A fixed key for each listed site, for errors. */
const KEYS = new Map<string, string>(
  [...Object.entries(ROUTES), ...Object.entries(LISTENERS), ...Object.entries(DYNAMIC)].map(
    ([k, s]) => [s.id, k]
  )
);
const keyOf = (id: string): string => KEYS.get(id) ?? short(id);

/** Problems of the inventory against the fixed list. */
export function subjectProblems(head: Inventory, sites: readonly Site[] = SITES): string[] {
  const problems: string[] = [];
  const subjects = subjectsOf(head);
  const listed = new Set(sites.map((s) => s.id));
  for (const s of subjects.values()) {
    const path = s.owner.split('#')[0] ?? '';
    if (OWNED_PREFIXES.some((p) => path.startsWith(p)) && !listed.has(s.id))
      problems.push(`isolation.unlisted-subject ${short(s.id)}`);
  }
  for (const site of sites) {
    const s = subjects.get(site.id);
    if (!s) {
      problems.push(`isolation.subject-missing ${keyOf(site.id)}`);
      continue;
    }
    const states = statesOf(site);
    if (
      s.kind !== site.kind ||
      s.adapters.length !== 1 ||
      s.adapters[0] !== site.adapter ||
      s.states.length !== states.length ||
      s.states.some((x, i) => x !== states[i])
    )
      problems.push(`isolation.subject-shape ${keyOf(site.id)}`);
  }
  return problems;
}

/**
 * Problems when the bound snapshot does not hold the code that the head inventory names: every
 * listed subject must have the same fingerprint over the snapshot alone as in the head.
 */
export function bindingProblems(head: Inventory, source: ScopeSource): string[] {
  const bound = scopeFingerprints(source);
  if (bound.size === 0) return ['isolation.source-incomplete'];
  const subjects = subjectsOf(head);
  const problems: string[] = [];
  for (const site of SITES) {
    const s = subjects.get(site.id);
    if (s && bound.get(site.id) !== s.fingerprint)
      problems.push(`isolation.source-drift ${keyOf(site.id)}`);
  }
  return problems;
}

/** The checks of the selected groups. */
export function selectedChecks(groups: readonly Group[]): CheckSpec[] {
  const adapter = new Map(SITES.map((s) => [s.id, s.adapter]));
  return CHECKS.filter((c) => groups.includes(adapter.get(c.subject) as Group));
}

export interface Harness {
  readonly rows: { check: string; actual: string; input: string }[];
  readonly errors: string[];
}

/**
 * Bundle the harness for Node.js and run it once. The owned files come from `source` only.
 */
export async function runHarness(
  groups: readonly Group[],
  source: ScopeSource,
  harness: ScopeSource,
  root: string = ROOT
): Promise<Harness> {
  const version = spawnSync('node', ['-p', 'process.versions.node'], {
    encoding: 'utf8',
    timeout: 10_000,
    shell: false,
  });
  const major = Number(String(version.stdout ?? '').split('.')[0]);
  if (version.status !== 0 || !Number.isSafeInteger(major))
    return { rows: [], errors: ['isolation.node-missing'] };
  if (major < NODE_MAJOR) return { rows: [], errors: ['isolation.node-version'] };

  const dir = mkdtempSync(join(tmpdir(), 'isolation-checks-'));
  try {
    const built = await Bun.build({
      entrypoints: [join(HERE, 'harness/main.ts'), join(HERE, 'harness/gate-child.ts')],
      target: 'node',
      format: 'esm',
      root: join(HERE, 'harness'),
      plugins: [snapshotPlugin(root, source, harness)],
      throw: false,
    });
    if (!built.success) return { rows: [], errors: ['isolation.harness-build'] };
    for (const out of built.outputs) {
      const name = basename(out.path).replace(/\.js$/, '.mjs');
      writeFileSync(join(dir, name), await out.text(), { mode: 0o600 });
    }
    return await new Promise<Harness>((done) => {
      const child = spawn('node', [join(dir, 'main.mjs'), ...groups], {
        cwd: dir,
        env: { PATH: process.env.PATH ?? '/usr/bin:/bin' },
        stdio: ['ignore', 'pipe', 'ignore'],
        shell: false,
      });
      let out = '';
      let over = false;
      const timer = setTimeout(() => child.kill('SIGKILL'), HARNESS_BOUND_MS);
      child.stdout.on('data', (b: Buffer) => {
        if (out.length + b.length > MAX_OUTPUT) {
          over = true;
          child.kill('SIGKILL');
          return;
        }
        out += b.toString('utf8');
      });
      child.on('close', (code) => {
        clearTimeout(timer);
        if (over) return done({ rows: [], errors: ['isolation.harness-output-limit'] });
        const rows: Harness['rows'] = [];
        let end = -1;
        for (const line of out.split('\n')) {
          if (line === '') continue;
          let v: unknown;
          try {
            v = JSON.parse(line);
          } catch {
            return done({ rows: [], errors: ['isolation.harness-output'] });
          }
          const r = v as Record<string, unknown>;
          if (Object.keys(r).length === 1 && typeof r.end === 'number') {
            end = r.end;
            continue;
          }
          const keys = Object.keys(r).sort().join(',');
          if (
            keys !== 'actual,check,input' ||
            typeof r.check !== 'string' ||
            typeof r.actual !== 'string' ||
            typeof r.input !== 'string'
          )
            return done({ rows: [], errors: ['isolation.harness-output'] });
          rows.push({ check: r.check, actual: r.actual, input: r.input });
        }
        if (code !== 0 || end !== rows.length)
          return done({ rows, errors: ['isolation.harness-incomplete'] });
        done({ rows, errors: [] });
      });
    });
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
}

/** Turn harness rows into evidence for the inventory. Exported for the tests. */
export function toEvidence(
  head: Inventory,
  specs: readonly CheckSpec[],
  rows: Harness['rows'],
  harnessDigest: string
): { records: OutcomeEvidence[]; errors: string[] } {
  const subjects = subjectsOf(head);
  const site = new Map(SITES.map((s) => [s.id, s]));
  const byCheck = new Map(specs.map((c) => [c.check, c]));
  const seen = new Set<string>();
  const errors: string[] = [];
  const records: OutcomeEvidence[] = [];
  for (const row of rows) {
    const spec = byCheck.get(row.check);
    if (!spec) {
      errors.push('isolation.unexpected-check');
      continue;
    }
    if (seen.has(row.check)) {
      errors.push(`isolation.duplicate-check ${spec.check}`);
      continue;
    }
    seen.add(row.check);
    const subject = subjects.get(spec.subject);
    const s = site.get(spec.subject);
    if (!subject || !s) {
      errors.push(`isolation.subject-missing ${keyOf(spec.subject)}`);
      continue;
    }
    if (!/^[0-9a-f]{64}$/.test(row.input)) {
      errors.push(`isolation.input-digest ${spec.check}`);
      continue;
    }
    const actual = OUTCOME.test(row.actual) ? row.actual : 'invalid-outcome';
    if (actual !== spec.expected) errors.push(`isolation.check-failed ${spec.check}`);
    records.push({
      subject: { kind: subject.kind, id: spec.subject },
      fingerprint: subject.fingerprint,
      check: spec.check,
      adapter: s.adapter,
      state: spec.state,
      // The scenario digest of the harness, bound to the snapshot of the code that produced it.
      inputDigest: createHash('sha256')
        .update(`${spec.check}\0${row.input}\0${harnessDigest}`)
        .digest('hex'),
      expected: spec.expected,
      actual,
    });
  }
  for (const spec of specs)
    if (!seen.has(spec.check)) errors.push(`isolation.check-missing ${spec.check}`);
  const parsed = parseEvidence({ schema: 1, records });
  if (!parsed.ok) return { records: [], errors: errors.concat('isolation.evidence-invalid') };
  return { records: parsed.records, errors };
}

/** The steps of one run, with the harness runner as a parameter for the tests. */
export async function boundRun(
  head: Inventory,
  browser: boolean,
  root: string,
  run: (groups: readonly Group[], source: ScopeSource, harness: ScopeSource) => Promise<Harness>
): Promise<{ records: OutcomeEvidence[]; errors: string[] }> {
  let before: ScopeSource;
  let code: ScopeSource;
  try {
    before = readScope(root);
    code = readScope(root, HARNESS_DIRS);
  } catch {
    return { records: [], errors: ['isolation.source-unreadable'] };
  }
  if (Object.keys(code.files).length === 0)
    return { records: [], errors: ['isolation.source-unreadable'] };
  const errors = [
    ...subjectProblems(head),
    ...ordinalProblems(SITES, (path) => before.files[path]),
  ];
  if (errors.length === 0) errors.push(...bindingProblems(head, before));
  if (errors.length > 0) return { records: [], errors };
  const groups: Group[] = browser ? ['core', 'server'] : ['core'];
  const harness = await run(groups, before, code);
  // A change of the owned files or of the harness during the run makes every record unbound.
  let changed = true;
  try {
    changed =
      readScope(root).digest !== before.digest ||
      readScope(root, HARNESS_DIRS).digest !== code.digest;
  } catch {
    changed = true;
  }
  if (changed) return { records: [], errors: ['isolation.source-changed'] };
  if (harness.errors.length > 0 && harness.rows.length === 0)
    return { records: [], errors: harness.errors };
  const result = toEvidence(head, selectedChecks(groups), harness.rows, code.digest);
  return { records: result.records, errors: [...harness.errors, ...result.errors] };
}

/**
 * Run the isolation and transport checks against the head inventory. Records come only from
 * checks that ran in this call, on the owned files that the head names. An error fails the
 * caller's verdict.
 */
export async function runChecks(
  head: Inventory,
  browser: boolean
): Promise<{ records: OutcomeEvidence[]; errors: string[] }> {
  return boundRun(head, browser, ROOT, (groups, source, harness) =>
    runHarness(groups, source, harness)
  );
}
