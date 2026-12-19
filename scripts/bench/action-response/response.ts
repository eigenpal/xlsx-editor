// The `response` command (change `workbook-action-performance`, task 5.5): the planned runs of
// `plan.ts` in each adapter and build profile, the fault self-test, the comparison of the fresh
// views of both builds, the timing of each input and the cleanup check. The production profile
// runs with no harness script in the page. The instrumented profile adds the tracer, which
// attributes phases and holds the deferred work of an overlap case.
//
// Every server, browser and folder is registered in one resource scope (`withResources`), which
// releases all of them in every path. A failure stops the run with a bounded reason and the
// count of release failures; it never carries tool output, a path or a stack.
//
// No ECMA-376 subclause applies: this file runs browser checks.

import { existsSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { buildDemo, portFree, serveBuild } from './builds.ts';
import { RESPONSE_CASES, type ResponseCase, type ViewSpec } from './cases.ts';
import type { ResponseArgs } from './cli.ts';
import { responseWorkbook } from './fixture.ts';
import type { AdapterName, BuildProfile } from './names.ts';
import { runCase, type CaseRun } from './observer.ts';
import type { FaultConfig } from './page.ts';
import { difference } from './pixels.ts';
import { FAULT_HOLD_MS, plannedRuns, type PlannedRun, type Selection } from './plan.ts';
import { freshView, type Reference } from './reference.ts';
import {
  reportOutcome,
  RESPONSE_SCHEMA,
  RESPONSE_VERSION,
  runOutcome,
  selfTestOf,
  timingOf,
  validateResponseReport,
  type EquivalenceReport,
  type ResponseReport,
  type RunGap,
  type RunReport,
} from './report.ts';
import { step, withResources } from './resources.ts';
import { closeSession, launch, openSession, VIEWPORT, type BrowserHandle } from './session.ts';
import { RESPONSE_LIMIT_MS } from './timeline.ts';
import { NOISE_PIXELS, type ExpectedView } from './verdict.ts';

/** The tracer's record bound for one page. */
const TRACE_RECORDS = 4096;

interface Target {
  readonly adapter: AdapterName;
  readonly profile: BuildProfile;
  readonly url: string;
}

type Log = (line: string) => void;

/** The steps that start owners: replaced by tests to inject failures with no build or browser. */
export interface ResponseDeps {
  readonly buildDemo: typeof buildDemo;
  readonly serveBuild: typeof serveBuild;
  readonly launch: typeof launch;
  readonly portFree: typeof portFree;
  readonly tmpRoot: () => string;
}

const DEPS: ResponseDeps = { buildDemo, serveBuild, launch, portFree, tmpRoot: () => tmpdir() };

const caseOf = (id: string): ResponseCase => RESPONSE_CASES.find((c) => c.id === id)!;

/** The report record of one run. Its outcome comes from `runOutcome`, as the validator's does. */
export function runReport(
  planned: PlannedRun,
  run: CaseRun | null,
  refGap: RunGap | null,
  enforceTiming: boolean
): RunReport {
  const def = caseOf(planned.case);
  const required = planned.profile === 'instrumented' && def.hold !== null;
  const notRun = {
    required,
    observed: false,
    heldCallbacks: 0,
    attribution: 'unavailable' as const,
    gap: 'not-run' as const,
  };
  const base = {
    adapter: planned.adapter,
    profile: planned.profile,
    case: planned.case,
    sample: planned.sample,
    fault: planned.fault,
    injectedDelayMs: planned.injectedDelayMs,
  };
  if (!run) {
    const record = {
      ...base,
      inputs: [],
      state: 'not-run' as const,
      overlap: notRun,
      framesJudged: 0,
      framesLost: 0,
      observerLagMs: 0,
      pageErrors: 0,
      gaps: refGap ? [refGap] : [],
    };
    return { ...record, outcome: runOutcome(record, enforceTiming) };
  }
  const gaps: RunGap[] = [];
  if (run.framesLost > 0) gaps.push('frames-lost');
  if (run.pageErrors > 0) gaps.push('page-errors');
  if (run.state === 'mismatch') gaps.push('state-mismatch');
  if (planned.profile === 'instrumented' && run.phaseGap) gaps.push(run.phaseGap);
  const overlap = required && run.overlap ? { required, ...run.overlap } : notRun;
  if (required) {
    if (!run.overlap) gaps.push('overlap-incomplete');
    else if (run.overlap.gap !== null) gaps.push('overlap-incomplete');
    else if (!run.overlap.observed) gaps.push('overlap-unobserved');
  }
  const phases = planned.profile === 'instrumented' && !run.phaseGap ? run.phases : null;
  const inputs = run.inputs.map((r, i) => ({
    index: r.index,
    outcome: r.outcome,
    code: r.code,
    latencyMs: r.latencyMs,
    queueMs: r.queueMs,
    feedbackMs: r.feedbackMs,
    frames: r.frames,
    pageQueueMs: phases?.[i]?.queueMs ?? null,
    acceptedMs: phases?.[i]?.acceptedMs ?? null,
    settledMs: phases?.[i]?.settledMs ?? null,
    callbacks: phases?.[i]?.callbacks ?? null,
  }));
  const record = {
    ...base,
    inputs,
    state: run.state,
    overlap,
    framesJudged: run.framesJudged,
    framesLost: run.framesLost,
    observerLagMs: Math.round(run.observerLagMs * 10) / 10,
    pageErrors: run.pageErrors,
    gaps,
  };
  return { ...record, outcome: runOutcome(record, enforceTiming) };
}

/** Runs the `response` command. Returns the report; the caller validates and prints it. */
export async function runResponse(
  args: ResponseArgs,
  root: string,
  log: Log,
  deps: ResponseDeps = DEPS
): Promise<ResponseReport> {
  const selection: Selection = {
    adapters: args.adapters,
    profiles: args.profiles,
    cases: args.cases,
    samples: args.samples,
    selfTest: args.selfTest,
  };
  const plan = plannedRuns(selection);
  const ports: number[] = [];
  let folder: string | null = null;
  const { value, failures } = await withResources(async (resources) => {
    folder = mkdtempSync(join(deps.tmpRoot(), 'xlsx-response-'));
    const own = folder;
    resources.add('build-folder', () => rmSync(own, { recursive: true, force: true }));
    const references = new Map<string, Reference>();
    resources.add('references', () => references.clear());
    const targets: Target[] = [];
    for (const adapter of args.adapters)
      for (const profile of args.profiles) {
        const out = join(own, `${adapter}-${profile}`);
        log(`build ${adapter} ${profile}`);
        await step('build-failed', () => deps.buildDemo(adapter, profile, out));
        const port = args.port + targets.length;
        ports.push(port);
        const served = await step('serve-failed', () => deps.serveBuild(adapter, out, port));
        resources.add(`server-${adapter}-${profile}`, served.close);
        targets.push({ adapter, profile, url: served.url });
      }
    const handle = await step('browser-launch-failed', () => deps.launch(resources));

    const viewsOf = async (target: Target, def: ResponseCase): Promise<ExpectedView[] | RunGap> => {
      const views: ExpectedView[] = [];
      for (const input of def.inputs) {
        handle.watch.restart();
        const ref = await step('reference-failed', () =>
          referenceOf(handle, target, input.expect, references)
        );
        if (!ref.ok) return ref.gap;
        views.push(ref.view);
      }
      return views;
    };

    const measure = async (target: Target, planned: PlannedRun): Promise<RunReport> => {
      const def = caseOf(planned.case);
      const views = await viewsOf(target, def);
      if (typeof views === 'string') return runReport(planned, null, views, args.enforceTiming);
      const instrumented = target.profile === 'instrumented';
      const { fault, injectedDelayMs } = planned;
      const display = fault !== null && fault !== 'misattributed-continuation';
      const faults: FaultConfig | undefined =
        display || injectedDelayMs > 0
          ? {
              fault: display ? fault : null,
              delayMs: injectedDelayMs,
              keys: def.faultKeys,
              holdMs: FAULT_HOLD_MS,
            }
          : undefined;
      handle.watch.restart();
      const session = await step('page-open-failed', () =>
        openSession(handle, {
          url: target.url,
          workbook: responseWorkbook(def.variant),
          faults,
          tracer: instrumented
            ? {
                attribution: fault === 'misattributed-continuation' ? 'latest' : 'cause',
                maxRecords: TRACE_RECORDS,
              }
            : undefined,
        })
      );
      try {
        const run = await step('measure-failed', () =>
          runCase(session, def, views, { instrumented, limitMs: RESPONSE_LIMIT_MS })
        );
        if (args.evidence) {
          const dir = args.evidence;
          await step('evidence-write-failed', () =>
            run.evidence.forEach((png, i) => {
              const name = `${target.adapter}-${target.profile}-${def.id}-${fault ?? (injectedDelayMs ? 'delay' : 'measured')}-s${planned.sample}-i${i}.png`;
              if (png) writeFileSync(join(dir, name), png);
            })
          );
        }
        return runReport(planned, run, null, args.enforceTiming);
      } finally {
        await closeSession(handle, session);
      }
    };

    const runs: RunReport[] = [];
    for (const planned of plan) {
      const target = targets.find(
        (t) => t.adapter === planned.adapter && t.profile === planned.profile
      )!;
      const what =
        planned.fault ??
        (planned.injectedDelayMs ? 'delay-control' : `${planned.sample + 1}/${args.samples}`);
      log(`run ${planned.adapter} ${planned.profile} ${planned.case} ${what}`);
      runs.push(await measure(target, planned));
    }

    // The fresh views of both builds must paint the same pixels.
    const equivalence: EquivalenceReport[] = [];
    if (args.profiles.length === 2)
      for (const adapter of args.adapters)
        for (const id of args.cases)
          caseOf(id).inputs.forEach((input, view) => {
            const a = references.get(refKey(adapter, 'production', input.expect));
            const b = references.get(refKey(adapter, 'instrumented', input.expect));
            const pixels = a?.ok && b?.ok ? difference(a.frame, b.frame).pixels : null;
            equivalence.push({
              adapter,
              case: id,
              view,
              pixels,
              equal: pixels !== null && pixels <= NOISE_PIXELS,
            });
          });
    return { runs, equivalence, browser: handle.version };
  });
  let portsFree = true;
  for (const port of ports) portsFree &&= await deps.portFree(port);
  const foldersLeft = folder !== null && existsSync(folder) ? 1 : 0;
  for (const f of failures) log(`cleanup: ${f.owner} ${f.reason}`);
  const partial: Omit<ResponseReport, 'outcome'> = {
    schema: RESPONSE_SCHEMA,
    version: RESPONSE_VERSION,
    revision: revisionOf(root),
    browser: value.browser,
    viewport: { width: VIEWPORT.width, height: VIEWPORT.height },
    limitMs: RESPONSE_LIMIT_MS,
    enforceTiming: args.enforceTiming,
    selection,
    runs: value.runs,
    selfTest: selfTestOf(value.runs, selection),
    equivalence: value.equivalence,
    timing: timingOf(value.runs, selection, RESPONSE_LIMIT_MS),
    cleanup: { failures: failures.length, portsFree, foldersLeft },
  };
  return { ...partial, outcome: reportOutcome(partial) };
}

const refKey = (adapter: AdapterName, profile: BuildProfile, spec: ViewSpec) =>
  `${adapter}|${profile}|${JSON.stringify(spec)}`;

async function referenceOf(
  handle: BrowserHandle,
  target: Target,
  spec: ViewSpec,
  cache: Map<string, Reference>
): Promise<Reference> {
  const key = refKey(target.adapter, target.profile, spec);
  const hit = cache.get(key);
  if (hit) return hit;
  const ref = await freshView(handle, target.url, spec);
  cache.set(key, ref);
  return ref;
}

/** The checked-out revision, or `worktree` when the work tree has changes, or `unknown`. */
export function revisionOf(root: string): string {
  try {
    const head = Bun.spawnSync(['git', 'rev-parse', '--short=12', 'HEAD'], { cwd: root })
      .stdout.toString()
      .trim();
    const dirty = Bun.spawnSync(['git', 'status', '--porcelain', '--untracked-files=no'], {
      cwd: root,
    })
      .stdout.toString()
      .trim();
    if (!/^[0-9a-f]{7,40}$/.test(head)) return 'unknown';
    return dirty ? 'worktree' : head;
  } catch {
    return 'unknown';
  }
}

/**
 * Checks the report before it leaves the process. The in-memory report is checked as it is, so a
 * number that is not finite is refused before serialization could turn it into null.
 */
export function checkedReport(report: ResponseReport): {
  report: ResponseReport;
  problem: string | null;
} {
  return { report, problem: validateResponseReport(structuredClone(report)) };
}
