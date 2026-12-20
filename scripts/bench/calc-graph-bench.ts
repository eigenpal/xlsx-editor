#!/usr/bin/env bun
// The formula benchmark (workbook-formulas task 7.1, design D6, "Caps" and "Target").
// Development-only. The caps of `packages/server/src/formula-engine/engine-limits.ts` are
// project decisions of design D6; ECMA-376 is silent on calculation resources and timings.
//
//   bun scripts/bench/calc-graph-bench.ts --mode work
//   bun scripts/bench/calc-graph-bench.ts --mode accept --evidence <evidence.json> --report <report.json>
//
// - `work` runs the deterministic work check of every workload at the size `tiny`, in process:
//   the timed result has the closed-form result count and exact answers, and each timed unit
//   finishes at exactly its unit count and stops at one less with its cap. It makes no timing
//   claim, starts no process and changes nothing. Routine checks gate on it.
// - `accept` checks the outputs of one controlled study run (`scripts/server-isolation/study.ts
//   --kind formula`): every launcher report check of the limits study (`reportGaps` of
//   `scripts/server-limits/merge.ts`) with the formula kind and case list in place of the limits
//   ones (`formulaReportGaps`), the same profile and six pins in the report and the evidence, the
//   commit pin equal to the current commit of a clean checkout, and an evidence file with zero
//   gaps.
// The timings at the caps come only from the controlled study, inside the verified worker
// boundary with enforced CPU and memory limits (design D6). This script never measures at the
// caps and never starts the study.
//
// Exit codes: 0 pass, 1 gap or failure, 2 usage.
import { spawnSync } from 'node:child_process';
import { MAX_STUDY_EVIDENCE_BYTES } from '../server-isolation/study-envelope';
import type { Gap as LauncherGap } from '../server-limits/cases';
import { own, readBoundedJson, rec } from '../server-limits/json';
import { MAX_REPORT_BYTES, reportGaps } from '../server-limits/merge';
import { type BenchCheck, type Gap, checkBenchEvidence } from './calc-graph/evidence';
import { PROFILE_ID, profileSha256 } from './calc-graph/profile';
import { type WorkProblem, checkTable, checkWork, sameWork } from './calc-graph/work-check';
import { BENCH_WORKLOADS } from './calc-graph/workload-table';
import type { Workload } from './calc-graph/workload-types';

export const USAGE =
  'usage: bun scripts/bench/calc-graph-bench.ts --mode work | --mode accept --evidence <file> --report <file>';

export type BenchArgs =
  | { readonly mode: 'work' }
  | { readonly mode: 'accept'; readonly evidence: string; readonly report: string };

/** Strict arguments: unknown, repeated, missing or misplaced values are refused. */
export function parseBenchArgs(argv: readonly string[]): BenchArgs | null {
  const seen = new Map<string, string>();
  for (let i = 0; i < argv.length; i += 2) {
    const name = argv[i]!;
    const value = argv[i + 1];
    if (!['--mode', '--evidence', '--report'].includes(name) || seen.has(name)) return null;
    if (value === undefined || value === '' || value.startsWith('--')) return null;
    seen.set(name, value);
  }
  const mode = seen.get('--mode');
  if (mode === 'work' && seen.size === 1) return { mode };
  const evidence = seen.get('--evidence');
  const report = seen.get('--report');
  if (mode === 'accept' && evidence && report && seen.size === 3) return { mode, evidence, report };
  return null;
}

export interface WorkRow {
  readonly id: string;
  readonly unit: Workload['unit'];
  readonly cap: Workload['cap'];
  readonly double: boolean;
  readonly units: number | null;
  readonly work: 'ok' | WorkProblem | 'prepare-failed';
}

/** The work check of every workload at the size `tiny`. */
export function runWork(table: readonly Workload[] = BENCH_WORKLOADS) {
  const problem = checkTable(table);
  const rows: WorkRow[] = [];
  if (problem === null) {
    for (const w of table) {
      let prepared;
      try {
        prepared = w.prepare('tiny');
      } catch {
        rows.push({
          id: w.id,
          unit: w.unit,
          cap: w.cap,
          double: w.double,
          units: null,
          work: 'prepare-failed',
        });
        continue;
      }
      let check: ReturnType<typeof checkWork>;
      try {
        const timed = prepared.timed();
        check =
          timed.status !== 'done'
            ? { ok: false, reason: 'not-done-at-units' }
            : sameWork(w, prepared, timed)
              ? checkWork(w, prepared, 'tiny', {
                  ...timed.summarize(),
                  units: timed.units,
                  exact: timed.exact(),
                })
              : { ok: false, reason: 'units-mismatch' };
      } catch {
        check = { ok: false, reason: 'threw' };
      }
      rows.push({
        id: w.id,
        unit: w.unit,
        cap: w.cap,
        double: w.double,
        units: check.ok ? check.units : null,
        work: check.ok ? 'ok' : check.reason,
      });
    }
  }
  return {
    mode: 'work' as const,
    profile: { id: PROFILE_ID, sha256: profileSha256() },
    table: problem ?? 'ok',
    workloads: rows,
    pass: problem === null && rows.every((r) => r.work === 'ok'),
  };
}

export function formulaReportGaps(
  report: unknown,
  header: { profile: unknown; pins: unknown }
): LauncherGap[] {
  return reportGaps(rec(report), header, 'formula');
}

export interface Checkout {
  readonly commit: string | null;
  readonly dirty: boolean;
}

export type AcceptGap =
  | Gap
  | LauncherGap
  | {
      readonly code: 'evidence-unread' | 'commit-mismatch' | 'tree-dirty';
      readonly field?: string;
    };

/**
 * Accept one study run. The launcher report passes `formulaReportGaps` with the profile of this
 * checkout and the pins of the evidence; the evidence passes `checkBenchEvidence` with
 * the pins of the report, so both hold the same six pins; the commit pin is the current commit;
 * the checkout has no change. Any gap refuses the run.
 */
export function acceptBench(
  evidence: unknown,
  report: unknown,
  checkout: Checkout
): { accepted: boolean; gaps: AcceptGap[]; check: BenchCheck | null } {
  const gaps: AcceptGap[] = [];
  const evidencePins = own(rec(evidence), 'pins');
  const profile = { id: PROFILE_ID, sha256: profileSha256() };
  gaps.push(...formulaReportGaps(report, { profile, pins: evidencePins }));
  const reportPins = own(rec(report), 'pins');
  const commit = own(rec(reportPins), 'commit');
  if (checkout.commit === null || typeof commit !== 'string' || commit !== checkout.commit)
    gaps.push({ code: 'commit-mismatch' });
  if (checkout.dirty) gaps.push({ code: 'tree-dirty' });
  const check = checkBenchEvidence(evidence, reportPins);
  gaps.push(...check.gaps);
  return { accepted: gaps.length === 0 && check.accepted, gaps, check };
}

function checkout(): Checkout {
  const git = (args: string[]) =>
    spawnSync('git', args, { encoding: 'utf8', timeout: 30_000, maxBuffer: 1024 * 1024 });
  const head = git(['rev-parse', '--verify', 'HEAD']);
  const commit =
    head.status === 0 && /^[0-9a-f]{40}\n?$/.test(head.stdout) ? head.stdout.trim() : null;
  const status = git(['status', '--porcelain', '--untracked-files=normal']);
  return { commit, dirty: status.status !== 0 || status.stdout.trim() !== '' };
}

if (import.meta.main) {
  const args = parseBenchArgs(process.argv.slice(2));
  if (args === null) {
    console.error(USAGE);
    process.exit(2);
  }
  if (args.mode === 'work') {
    const out = runWork();
    console.log(JSON.stringify(out, null, 1));
    process.exit(out.pass ? 0 : 1);
  }
  const evidence = readBoundedJson(args.evidence, MAX_STUDY_EVIDENCE_BYTES);
  const report = readBoundedJson(args.report, MAX_REPORT_BYTES);
  const out = !evidence.ok
    ? { accepted: false, gaps: [{ code: 'evidence-unread' }], check: null }
    : acceptBench(evidence.value, report.ok ? report.value : null, checkout());
  console.log(JSON.stringify(out, null, 1));
  process.exit(out.accepted ? 0 : 1);
}
