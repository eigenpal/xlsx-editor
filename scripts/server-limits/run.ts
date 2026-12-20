#!/usr/bin/env bun
// The local orchestrator of the failure harness (server-workbook-calculation task 1.4;
// validation.md, "Checks to add before release", `bun run test:server-limits`).
//
//   bun scripts/server-limits/run.ts --mode pure
//   bun scripts/server-limits/run.ts --mode accept --evidence <file> \
//     --probe-report <test report.json> --probe-report <echo report.json> \
//     --probe-report <synthetic report.json>
//
// Both modes run the synthetic scenarios and their negative controls in process. Nothing here
// starts a worker, a container or a unit, opens a socket or changes the host.
// - `pure` is the default and never claims acceptance. It reports absent live evidence and exits 0
//   only when every synthetic scenario passes and every control fails.
// - `accept` also checks one evidence file of a controlled live run and the three task 1.3 probe
//   reports. It exits 0 only with zero gaps. The run must be pinned to the current commit with
//   no tracked change.
// Exit codes: 0 pass, 1 gap or failure, 2 usage.
import { execFileSync } from 'node:child_process';
import { type Gap } from './cases';
import {
  type EvidenceCheck,
  MAX_EVIDENCE_BYTES,
  MAX_PROBE_REPORT_BYTES,
  checkEvidence,
  readBoundedJson,
} from './evidence';
import { PROFILE_ID, profileSha256 } from './profile';
import { SCENARIOS, type SyntheticResult, runSynthetic } from './synthetic';

export const USAGE =
  'usage: bun run test:server-limits [--mode pure] | --mode accept --evidence <file> --probe-report <file> (three times)';

export type RunArgs =
  | { readonly mode: 'pure' }
  | {
      readonly mode: 'accept';
      readonly evidence: string;
      readonly probeReports: readonly string[];
    };

/** Strict arguments: unknown, repeated, missing or misplaced values are refused. */
export function parseRunArgs(
  argv: readonly string[]
): { ok: true; value: RunArgs } | { ok: false } {
  if (argv.length === 0) return { ok: true, value: { mode: 'pure' } };
  let mode: string | undefined;
  let evidence: string | undefined;
  const probeReports: string[] = [];
  for (let i = 0; i < argv.length; i += 2) {
    const name = argv[i];
    const value = argv[i + 1];
    if (value === undefined || value === '' || value.startsWith('--')) return { ok: false };
    if (name === '--mode' && mode === undefined) mode = value;
    else if (name === '--evidence' && evidence === undefined) evidence = value;
    else if (name === '--probe-report' && probeReports.length < 3) probeReports.push(value);
    else return { ok: false };
  }
  if (mode === 'pure' && evidence === undefined && probeReports.length === 0) {
    return { ok: true, value: { mode } };
  }
  if (mode === 'accept' && evidence !== undefined && probeReports.length === 3) {
    return { ok: true, value: { mode, evidence, probeReports } };
  }
  return { ok: false };
}

export interface ControlResult {
  readonly id: string;
  /** True when the control made its scenario fail, as required. */
  readonly detected: boolean;
}

/** Run each scenario with its fault. A control that still passes is a harness defect. */
export async function runControls(): Promise<ControlResult[]> {
  const out: ControlResult[] = [];
  for (const [id, run] of Object.entries(SCENARIOS)) {
    let detected: boolean;
    try {
      detected = !(await run(true)).pass;
    } catch {
      detected = false;
    }
    out.push({ id, detected });
  }
  return out;
}

export interface RunReport {
  readonly mode: 'pure' | 'accept';
  readonly profile: { readonly id: string; readonly sha256: string };
  readonly synthetic: readonly SyntheticResult[];
  readonly controls: readonly ControlResult[];
  readonly live: {
    readonly status: 'absent' | 'gap' | 'accepted';
    readonly gaps: readonly Gap[];
    readonly cases?: EvidenceCheck['cases'];
    readonly probes?: EvidenceCheck['probes'];
  };
  /** Live acceptance of task 1.4. Never true in `pure` mode. */
  readonly accepted: boolean;
  readonly pass: boolean;
}

/** Build the report from parts. Pure, so the exit decision is testable without a run. */
export function buildReport(
  mode: 'pure' | 'accept',
  synthetic: readonly SyntheticResult[],
  controls: readonly ControlResult[],
  live: EvidenceCheck | null
): RunReport {
  const syntheticOk =
    synthetic.length === Object.keys(SCENARIOS).length && synthetic.every((r) => r.pass);
  const controlsOk =
    controls.length === Object.keys(SCENARIOS).length && controls.every((c) => c.detected);
  const gaps: Gap[] = [];
  if (!syntheticOk) gaps.push({ code: 'synthetic-failed' });
  if (!controlsOk) gaps.push({ code: 'synthetic-failed', field: 'controls' });
  const liveSection =
    live === null
      ? { status: 'absent' as const, gaps: [{ code: 'live-evidence-absent' as const }] }
      : {
          status: live.accepted ? ('accepted' as const) : ('gap' as const),
          gaps: live.gaps,
          cases: live.cases,
          probes: live.probes,
        };
  const accepted = mode === 'accept' && live !== null && live.accepted && syntheticOk && controlsOk;
  const pass = mode === 'pure' ? syntheticOk && controlsOk : accepted;
  return {
    mode,
    profile: { id: PROFILE_ID, sha256: profileSha256() },
    synthetic,
    controls,
    live: { ...liveSection, gaps: [...gaps, ...liveSection.gaps] },
    accepted,
    pass,
  };
}

/** Run git without inherited `GIT_*` variables, so no hook setting can redirect it. */
function git(args: string[]): string | null {
  const env: Record<string, string> = {};
  for (const [k, v] of Object.entries(process.env)) {
    if (!k.startsWith('GIT_') && v !== undefined) env[k] = v;
  }
  try {
    return execFileSync('git', args, {
      encoding: 'utf8',
      env,
      timeout: 10_000,
      maxBuffer: 1 << 20,
    });
  } catch {
    return null;
  }
}

async function main(): Promise<number> {
  const args = parseRunArgs(process.argv.slice(2));
  if (!args.ok) {
    console.error(USAGE);
    return 2;
  }
  const synthetic = await runSynthetic();
  const controls = await runControls();
  let live: EvidenceCheck | null = null;
  if (args.value.mode === 'accept') {
    const head = git(['rev-parse', 'HEAD'])?.trim() ?? null;
    const status = git(['status', '--porcelain', '--untracked-files=normal']);
    const evidence = readBoundedJson(args.value.evidence, MAX_EVIDENCE_BYTES);
    const probeReports = args.value.probeReports.map((p) =>
      readBoundedJson(p, MAX_PROBE_REPORT_BYTES)
    );
    const ctx = {
      expectedCommit: head !== null && /^[0-9a-f]{40}$/.test(head) ? head : null,
      treeDirty: status === null || status.trim() !== '',
      probeReports,
    };
    // An unreadable file is checked as an empty record too, so the report names every gap.
    const checked = checkEvidence(evidence.ok ? evidence.value : null, ctx);
    live = evidence.ok
      ? checked
      : {
          ...checked,
          accepted: false,
          gaps: [
            {
              code: evidence.reason === 'missing' ? 'evidence-missing' : 'evidence-unreadable',
              field: evidence.reason,
            },
            ...checked.gaps,
          ],
        };
  }
  const report = buildReport(args.value.mode, synthetic, controls, live);
  console.log(JSON.stringify(report, null, 1));
  if (!report.accepted) console.error('server-limits: live acceptance not established');
  return report.pass ? 0 : 1;
}

if (import.meta.main) process.exit(await main());
