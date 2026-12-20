#!/usr/bin/env bun
// The guarded launcher of synthetic, trusted validation studies (server-workbook-calculation
// tasks 1.4 and 2.3; workbook-formulas task 7.1). Development-only. ECMA-376 is silent on server
// resources: design section 6, "Resource limits and failure containment", makes them project
// decisions.
//
//   bun scripts/server-isolation/study.ts --kind limits --seccomp <file> --seccomp-sha256 <hex> \
//     --profile-sha256 <hex> [--case <id>]...
//
// `--kind` names one entry of the fixed table `STUDY_KINDS` (`study-envelope.ts`). No path, module
// or callback comes from the command line. Without `--case` every case of the kind runs, in
// catalog order.
//
// Before it changes anything, the launcher refuses (exit 5) when the kind is unknown, a case is
// outside the kind's fixed synthetic list, a kind that needs every case (`completeCases`) gets a
// subset, a source is missing, the system call profile does not
// match its pin, the kind's limits profile does not match the operator pin, the kind's case
// catalog differs from the table, or the commit is unknown or tracked files differ from it. It
// defers (exit 3) on a busy host: the guards of the task 1.3 probe, another run's units, or the
// per-user run lock (`studyLockPath`), which every checkout of the user shares. Then the shared
// guarded executor (`host-run.ts`) runs the study supervisor in a fresh `xstu<6>` namespace
// inside the design section 6 envelope, checks the envelope from outside the groups before launch,
// and always reaps the namespace.
//
// The study supervisor gets one argument, the per-run configuration (`readStudyConfig`). It writes
// only the result file and the evidence file that the configuration names. The launcher reads
// both with caps, checks that the evidence quotes the profile and the pins of this run, and keeps
// nothing else. The kind's own checker decides acceptance, for example
// `scripts/server-limits/run.ts --mode accept`.
//
// A run that the operator interrupts cannot reap: the supervisor wait blocks signal handling.
// `--reap <ns>` then reaps one `xstu<6>` namespace and its siblings with the same exact-name
// rules, under the run lock, and removes the scratch directories of its run.
//
// Exit codes: 0 pass, 1 failure, 2 usage, 3 deferred, 4 no fresh namespace, 5 refused.
import { createHash } from 'node:crypto';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { isSafePath } from '../../packages/server/src/isolation/config';
import { buildStudyBundles } from './build-bundles';
import { readRegularFile, readRunFile } from './bounded-read';
import {
  type Guards,
  type HostPort,
  type HostRunPlan,
  SCRATCH,
  cleanRevision,
  hostGuards,
  hostInput,
  hostRunTool,
  nodeHostPort,
  reap,
  runHost,
} from './host-run';
import { stageImage } from './stage-image';
import {
  type AvailableStudyKind,
  DESIGN_ENVELOPE,
  MAX_SECCOMP_BYTES,
  MAX_STUDY_EVIDENCE_BYTES,
  MAX_STUDY_RESULTS_BYTES,
  SLICE_FILES,
  STUDY_NAMESPACE,
  STUDY_OUTPUTS,
  type SliceFile,
  type SliceReading,
  type StudyKind,
  type StudyPins,
  availableKind,
  caseRefusal,
  checkStudyEvidence,
  checkStudyResults,
  expectedSliceFiles,
  isStudyKind,
  SEALED_EVIDENCE_KINDS,
  makeStudyConfig,
  selectCases,
  studyOutputs,
} from './study-envelope';

const root = resolve(dirname(fileURLToPath(import.meta.url)), '../..');

export const USAGE =
  'usage: bun scripts/server-isolation/study.ts --kind <kind> --seccomp <file> --seccomp-sha256 <hex> --profile-sha256 <hex> [--case <id>]... | --reap <xstu namespace>';

/**
 * The run lock: one study run or reap at a time for a user, whatever checkout starts it. It is a
 * file in the user runtime directory, so every worktree of the user sees the same lock, and the
 * system clears it at the end of the user session. A stale lock defers every run and reap until
 * the operator removes it.
 */
export function studyLockPath(uid: number): string {
  return `/run/user/${uid}/xlsx-editor-study.lock`;
}

/**
 * Run `body` while this process holds the user study lock. A held or unusable lock defers with
 * exit code 3 and runs nothing. The lock is released when `body` ends, also when it throws.
 */
export async function withStudyLock(
  port: HostPort,
  body: () => number | Promise<number>
): Promise<number> {
  const lock = studyLockPath(port.uid());
  if (!port.lock(lock)) {
    port.print(JSON.stringify({ deferred: true, guards: { lock: false } }));
    return 3;
  }
  try {
    return await body();
  } finally {
    port.unlock(lock);
  }
}

/**
 * Sibling namespaces that a study supervisor may name: `<ns>u` is the namespace without an
 * envelope of the limits refusal case. The launcher never starts it; the reap verifies it.
 */
export const STUDY_SIBLINGS = Object.freeze(['u']);
/** Most `--case` arguments. More than the largest kind is a usage error. */
const MAX_CASE_ARGS = 32;

export interface StudyArgs {
  readonly kind: StudyKind;
  readonly seccomp: string;
  readonly seccompSha256: string;
  readonly profileSha256: string;
  readonly cases: readonly string[];
}

/** Parse the command line strictly. Unknown, repeated or missing values are refused. */
export function parseStudyArgs(
  argv: readonly string[]
): { ok: true; value: StudyArgs } | { ok: false; reason: string } {
  const seen = new Map<string, string>();
  const cases: string[] = [];
  for (let i = 0; i < argv.length; i += 2) {
    const name = argv[i];
    const value = argv[i + 1];
    if (value === undefined || value === '' || value.startsWith('--'))
      return { ok: false, reason: USAGE };
    if (name === '--case') {
      if (cases.length >= MAX_CASE_ARGS) return { ok: false, reason: USAGE };
      cases.push(value);
      continue;
    }
    if (
      !['--kind', '--seccomp', '--seccomp-sha256', '--profile-sha256'].includes(name) ||
      seen.has(name)
    )
      return { ok: false, reason: USAGE };
    seen.set(name, value);
  }
  const kind = seen.get('--kind');
  const seccomp = seen.get('--seccomp');
  const seccompSha256 = seen.get('--seccomp-sha256');
  const profileSha256 = seen.get('--profile-sha256');
  if (!kind || !seccomp || !seccompSha256 || !profileSha256) return { ok: false, reason: USAGE };
  if (!/^[0-9a-f]{64}$/.test(seccompSha256) || !/^[0-9a-f]{64}$/.test(profileSha256))
    return { ok: false, reason: USAGE };
  if (!isStudyKind(kind)) return { ok: false, reason: 'kind-unknown' };
  return { ok: true, value: { kind, seccomp, seccompSha256, profileSha256, cases } };
}

export type StudyRefusal =
  | 'kind-unavailable'
  | 'cases-unknown'
  | 'cases-incomplete'
  | 'source-missing'
  | 'seccomp-unverified'
  | 'profile-unverified'
  | 'cases-unverified'
  | 'commit-unknown'
  | 'tree-dirty';

export interface StudyPreflight {
  readonly spec: AvailableStudyKind;
  readonly cases: readonly string[];
  readonly profile: { readonly id: string; readonly sha256: string };
  readonly seccomp: { readonly path: string; readonly sha256: string };
  readonly commit: string;
}

type Rec = Readonly<Record<string, unknown>>;
const rec = (v: unknown): Rec | null => (v !== null && typeof v === 'object' ? (v as Rec) : null);

/** The SHA-256 of a bounded regular file, or null. */
export function fileSha256(path: string, maxBytes: number): string | null {
  const read = readRegularFile(path, maxBytes);
  return read.ok ? createHash('sha256').update(read.bytes).digest('hex') : null;
}

/**
 * Every check that needs no host change. A refusal names a fixed code; it never copies a value
 * from a file or a module.
 */
export async function preflightStudy(
  args: StudyArgs,
  port: HostPort
): Promise<{ ok: true; value: StudyPreflight } | { ok: false; reason: StudyRefusal }> {
  const spec = availableKind(args.kind);
  if (spec === null) return { ok: false, reason: 'kind-unavailable' };
  const refused = caseRefusal(spec, args.cases);
  if (refused !== null) return { ok: false, reason: refused };
  const cases = selectCases(spec, args.cases);
  if (cases === null) return { ok: false, reason: 'cases-unknown' };
  for (const source of [spec.supervisor, spec.payload, spec.profileModule, spec.catalogModule])
    if (!port.exists(join(port.root, source))) return { ok: false, reason: 'source-missing' };
  const seccompPath = resolve(args.seccomp);
  if (!isSafePath(seccompPath) || fileSha256(seccompPath, MAX_SECCOMP_BYTES) !== args.seccompSha256)
    return { ok: false, reason: 'seccomp-unverified' };
  // The kind's limits profile, from its fixed module, must match the operator pin.
  let profile: Rec | null = null;
  try {
    profile = rec(await port.importModule(spec.profileModule));
  } catch {
    profile = null;
  }
  let profileSha: unknown = null;
  try {
    if (typeof profile?.profileSha256 === 'function') profileSha = profile.profileSha256();
  } catch {
    profileSha = null;
  }
  if (profile?.PROFILE_ID !== spec.profileId || profileSha !== args.profileSha256)
    return { ok: false, reason: 'profile-unverified' };
  // The kind's case catalog must list exactly the cases of the table, in order.
  let catalog: Rec | null = null;
  try {
    catalog = rec(await port.importModule(spec.catalogModule));
  } catch {
    catalog = null;
  }
  const ids = catalog?.CASE_IDS;
  if (
    !Array.isArray(ids) ||
    ids.length !== spec.cases.length ||
    ids.some((id, i) => id !== spec.cases[i])
  )
    return { ok: false, reason: 'cases-unverified' };
  const revision = cleanRevision(port);
  if (!revision.ok) return revision;
  const { commit } = revision;
  return {
    ok: true,
    value: {
      spec,
      cases,
      profile: { id: spec.profileId, sha256: args.profileSha256 },
      seccomp: { path: seccompPath, sha256: args.seccompSha256 },
      commit,
    },
  };
}

/**
 * The guards of a study: the probe guards, and no unit or transient file of another probe or
 * study run. A listing that fails is a false guard.
 */
export function studyGuards(port: HostPort): Guards {
  const g = hostGuards(port);
  const uid = port.uid();
  const runtime = `/run/user/${uid}`;
  let idle = false;
  try {
    const units = port.tool(
      '/usr/bin/systemctl',
      ['--user', '--no-pager', 'list-units', '--all', '--plain', '--no-legend', 'xiso*', 'xstu*'],
      {
        PATH: '/usr/bin:/bin',
        XDG_RUNTIME_DIR: runtime,
        DBUS_SESSION_BUS_ADDRESS: `unix:path=${runtime}/bus`,
        SYSTEMD_PAGER: '',
        SYSTEMD_COLORS: '0',
      },
      15_000
    );
    const transient = `${runtime}/systemd/transient`;
    const files = port.exists(transient) ? port.listDir(transient) : [];
    idle =
      units.status === 0 &&
      units.stdout.trim() === '' &&
      !files.some((f) => /^(xiso|xstu)[a-z0-9]{6,7}[.-]/.test(f));
  } catch {
    idle = false;
  }
  return { ...g, idle };
}

/** Read the limit files of one slice from outside the group. Null when one is unreadable. */
function readSlice(port: HostPort, dir: string): Record<SliceFile, string> | null {
  const out = {} as Record<SliceFile, string>;
  try {
    for (const f of SLICE_FILES) out[f] = port.readText(join(dir, f)).trim();
    const controllers = port.readText(join(dir, 'cgroup.controllers')).split(/\s+/);
    if (!['cpu', 'memory', 'pids'].every((c) => controllers.includes(c))) return null;
  } catch {
    return null;
  }
  return out;
}

// Probe labels and measurements belong to the probe. Each study has its own fixed catalog.
// Only the requested case names and their boolean verdicts may reach the launcher report.
function studyResults(path: string, dir: string, cases: readonly string[]) {
  const read = readRunFile(path, dir, MAX_STUDY_RESULTS_BYTES);
  if (!read.ok) return read;
  const malformed = { ok: false, reason: 'malformed' } as const;
  let data: unknown;
  try {
    data = JSON.parse(read.text);
  } catch {
    return malformed;
  }
  if (!Array.isArray(data) || data.length > MAX_CASE_ARGS) return malformed;
  const rows: { case: string; pass: boolean }[] = [];
  for (const raw of data) {
    const row = rec(raw);
    if (
      !row ||
      typeof row.case !== 'string' ||
      !cases.includes(row.case) ||
      typeof row.pass !== 'boolean'
    )
      return malformed;
    rows.push({ case: row.case, pass: row.pass });
  }
  return { ok: true, rows } as const;
}

/** The guarded host plan of one study. */
export function studyPlan(args: StudyArgs, pre: StudyPreflight): HostRunPlan {
  const { spec, cases } = pre;
  let readings: { parent: SliceReading; work: SliceReading } | null = null;
  let pins: StudyPins | null = null;
  return {
    prefix: 'xstu',
    namespace: STUDY_NAMESPACE,
    label: { kind: args.kind, cases: [...cases], profile: pre.profile },
    guards: studyGuards,
    seccomp: pre.seccomp,
    supervisorBundle: 'study',
    afterEnvelope: async (ctx, port, report) => {
      if (ctx.commit !== pre.commit) throw new Error('revision-changed');
      // The envelope, read from outside its groups before launch: the kernel files must show the
      // exact limits, with the cpu, memory and pids controllers available.
      const parentDir = join(ctx.input.cgroupRoot, `${ctx.ns}.slice`);
      const parts = [
        ['parent', `${ctx.ns}.slice`, parentDir],
        ['work', `${ctx.ns}-work.slice`, join(parentDir, `${ctx.ns}-work.slice`)],
      ] as const;
      const verdict: Record<string, string> = {};
      // A slice start queues a job. Kernel files can exist before the limits take effect.
      // Require both groups in the same pass. Discard all readings between attempts.
      readings = null;
      for (let attempt = 0; attempt <= 20; attempt++) {
        if (attempt > 0) await port.delay(25);
        const read: Partial<Record<'parent' | 'work', SliceReading>> = {};
        for (const [part, unit, dir] of parts) {
          const files = readSlice(port, dir);
          const expected = expectedSliceFiles(DESIGN_ENVELOPE[part]);
          const ok = files !== null && SLICE_FILES.every((f) => files[f] === expected[f]);
          verdict[part] = files === null ? 'unreadable' : ok ? 'verified' : 'mismatch';
          if (ok) read[part] = { unit, limits: { ...DESIGN_ENVELOPE[part] }, files };
        }
        if (read.parent && read.work) {
          readings = { parent: read.parent, work: read.work };
          break;
        }
      }
      report.envelope = verdict;
      if (!readings) throw new Error('envelope-unverified');
      // The pins of this run: fresh bundles and image, and the profile file hashed again now.
      if (fileSha256(pre.seccomp.path, MAX_SECCOMP_BYTES) !== pre.seccomp.sha256)
        throw new Error('seccomp-changed');
      let node = '';
      try {
        node = port.nodeVersion();
      } catch {
        node = '';
      }
      if (!/^v24\.\d+\.\d+$/.test(node)) throw new Error('node-unverified');
      pins = {
        commit: pre.commit,
        seccompSha256: pre.seccomp.sha256,
        gateBundleSha256: ctx.built.gate.sha256,
        payloadBundleSha256: ctx.built.payload.sha256,
        imageId: ctx.input.imageId,
        node,
      };
      report.pins = pins;
    },
    configure: (ctx) => {
      if (readings === null || pins === null) throw new Error('envelope-unverified');
      return {
        name: STUDY_OUTPUTS.config,
        json: makeStudyConfig({
          kind: args.kind,
          spec,
          cases,
          executor: ctx.input,
          profile: pre.profile,
          pins,
          envelope: readings,
          work: ctx.work,
        }),
      };
    },
    fresh: (ctx) => Object.values(studyOutputs(ctx.work)),
    // Keep supervisor allocation bounded across the 100 cycles. This is separate
    // from the two hard worker memory limits and the process-group limit.
    command: (ctx, config) => [
      ctx.node,
      '--max-semi-space-size=2',
      '--max-old-space-size=128',
      ctx.built.study.file,
      config,
    ],
    timeoutMs: spec.timeoutMs,
    quiet: true,
    collect: (ctx, status, port, report) => {
      const out = studyOutputs(ctx.work);
      const read = studyResults(out.results, ctx.work, cases);
      const checked = read.ok ? checkStudyResults(read.rows, cases) : null;
      report.results = read.ok ? 'read' : read.reason;
      // Only the case name and verdict reach the report; the evidence file holds the rest.
      report.cases = read.ok ? read.rows : [];
      report.check = checked;
      report.passed = checked?.passed ?? 0;
      report.total = checked?.total ?? 0;
      const ev = readRunFile(out.evidence, ctx.work, MAX_STUDY_EVIDENCE_BYTES);
      let evidenceOk = false;
      if (!ev.ok) report.evidence = ev.reason;
      else {
        let parsed: unknown;
        try {
          parsed = JSON.parse(ev.text);
        } catch {
          parsed = undefined;
        }
        const verdict =
          parsed === undefined || pins === null
            ? ({ ok: false, reason: 'malformed' } as const)
            : checkStudyEvidence(parsed, {
                schema: spec.evidenceSchema,
                profile: pre.profile,
                pins,
              });
        report.evidence = verdict.ok ? 'read' : verdict.reason;
        evidenceOk = verdict.ok;
        // Two runs of the same build can have identical pins. Associate the cleanup and
        // resource checks with exactly the bytes collected during this run.
        if (verdict.ok && SEALED_EVIDENCE_KINDS.includes(args.kind))
          report.evidenceSha256 = createHash('sha256').update(ev.bytes).digest('hex');
      }
      const storeRemoved = !port.exists(out.store);
      report.storeRemoved = storeRemoved;
      return status === 0 && checked?.ok === true && evidenceOk && storeRemoved;
    },
    keep: [STUDY_OUTPUTS.results, STUDY_OUTPUTS.evidence],
    siblings: STUDY_SIBLINGS,
    verifyFresh: true,
  };
}

/**
 * Reap one study namespace and its siblings after an interrupted run. It removes only the exact
 * names of `reap` and the scratch directories of the run; it keeps the run outputs.
 */
export function reapStudy(ns: string, port: HostPort): Promise<number> {
  if (!STUDY_NAMESPACE.test(ns)) {
    port.print(USAGE);
    return Promise.resolve(2);
  }
  return withStudyLock(port, () => {
    let containerTool: string;
    try {
      containerTool = port.which('docker');
    } catch {
      port.print(JSON.stringify({ deferred: true, guards: { tools: false } }));
      return 3;
    }
    const uid = port.uid();
    const work = join(port.root, 'local/triage/server-isolation', ns);
    const client = join(work, 'client');
    port.mkdir(client, true);
    const run = hostRunTool(
      port,
      hostInput(ns, uid, work, containerTool, { path: '/', sha256: '' }),
      client
    );
    const main = reap(ns, `${ns}-worker:probe`, uid, run, port);
    const siblings: Record<string, Record<string, unknown>> = {};
    for (const suffix of STUDY_SIBLINGS)
      siblings[suffix] = reap(`${ns}${suffix}`, null, uid, run, port);
    for (const dir of SCRATCH) port.remove(join(work, dir));
    const clean = main.clean === true && Object.values(siblings).every((r) => r.clean === true);
    port.print(JSON.stringify({ reap: { ...main, siblings, clean } }, null, 1));
    return clean ? 0 : 1;
  });
}

/** The whole launch over a host port. `main` supplies the real host; tests supply a fake. */
export async function launchStudy(argv: readonly string[], port: HostPort): Promise<number> {
  if (argv[0] === '--reap') {
    if (argv.length !== 2) {
      port.print(USAGE);
      return 2;
    }
    return reapStudy(argv[1], port);
  }
  const parsed = parseStudyArgs(argv);
  if (!parsed.ok) {
    port.print(parsed.reason === USAGE ? USAGE : `refused: ${parsed.reason}\n${USAGE}`);
    return 2;
  }
  const pre = await preflightStudy(parsed.value, port);
  if (!pre.ok) {
    port.print(JSON.stringify({ refused: pre.reason }));
    return 5;
  }
  return withStudyLock(port, () => runHost(studyPlan(parsed.value, pre.value), port));
}

if (import.meta.main) {
  const argv = process.argv.slice(2);
  const parsed = parseStudyArgs(argv);
  const port = nodeHostPort(root, {
    build: (outDir) => {
      if (!parsed.ok) throw new Error('usage');
      return buildStudyBundles(outDir, parsed.value.kind);
    },
    stage: (node, outDir) => {
      stageImage(node, outDir);
    },
  });
  process.exit(await launchStudy(argv, port));
}
