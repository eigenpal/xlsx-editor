// The event summary of one workbook study case (server-workbook-calculation task 2.2; server
// diagnostics, "Account for each boundary"). Development-only. ECMA-376 is silent on server
// events.
//
// The study keeps the supervisor and residency events of a case and writes only this summary:
// counts under keys that are built from fixed code lists. An event field outside those lists
// counts as `unknown`; its text never enters a file. No worker, operation or job ordinal, time,
// byte count, session or tenant enters the summary. The evidence check compares the summary with
// the workload of the case (`expectedTelemetry`).
import { END_CAUSES } from '../../packages/server/src/admission/codes';
import { CLEANUP_CODES, EXIT_ATTRIBUTIONS } from '../../packages/server/src/isolation/codes';
import type { ResidencyEvent } from '../../packages/server/src/residency/manager-types';
import type { ResidencyStep } from '../../packages/server/src/residency/types';
import {
  COMMAND_KINDS,
  OPERATION_ENDS,
  RETIRE_CAUSES,
  SUPERVISOR_REFUSALS,
} from '../../packages/server/src/supervisor/codes';
import type { SupervisorEvent } from '../../packages/server/src/supervisor/telemetry';
import { CASE_PLAN, OPEN_MODES, type WorkbookCaseId } from './cases';

/** Every residency step. `satisfies` and the check below keep it equal to `ResidencyStep`. */
export const RESIDENCY_STEPS = [
  'activate-begin',
  'evict-begin',
  'idle-reserved',
  'checkpoint-durable',
  'checkpoint-rolled-back',
  'transfer-verified',
  'exit-requested',
  'worker-reclaimed',
  'active-released',
  'idle-released',
  'slot-released',
  'active-reserved',
  'slot-reserved',
  'launch-begin',
  'launched',
  'restore-verified',
  'handoff-confirmed',
  'save-queued',
  'save-acquired',
  'save-released',
  'worker-lost',
  'worker-discarded',
  'refused',
  'completed',
] as const satisfies readonly ResidencyStep[];
// A step that the list lacks fails the typecheck here.
type MissingStep = Exclude<ResidencyStep, (typeof RESIDENCY_STEPS)[number]>;
const allSteps: [MissingStep] extends [never] ? true : never = true;
void allSteps;

/** The exit attributions of a `worker-retired` event: the exit record's, or none, or refused. */
const RETIRE_ATTRIBUTIONS = [...EXIT_ATTRIBUTIONS, 'refused', 'none'] as const;
/** The limits that admission can charge to a retired worker. */
const RETIRE_LIMITS = ['none', 'memory', 'cpu', 'elapsed'] as const;

/** The summary keys, in a fixed order. Each is a code of a fixed list, never event text. */
export const TELEMETRY_KEYS: readonly string[] = Object.freeze([
  ...COMMAND_KINDS.map((c) => `began.${c}`),
  ...COMMAND_KINDS.flatMap((c) => OPERATION_ENDS.map((e) => `ended.${c}.${e}`)),
  ...END_CAUSES.map((c) => `jobs.${c}`),
  'jobsShutdown',
  'preempted',
  'workersReady',
  ...RETIRE_CAUSES.map((c) => `retired.${c}`),
  // Each retirement also counts once under its exit attribution, its limit and its cleanup, so a
  // failed exit can never pass under an expected cause.
  ...RETIRE_ATTRIBUTIONS.map((a) => `exit.${a}`),
  ...RETIRE_LIMITS.map((l) => `limit.${l}`),
  ...CLEANUP_CODES.map((c) => `cleanup.${c}`),
  // Retirements with an outside observation of `pids.max` events.
  'pidsEvents',
  'reclaims',
  ...OPEN_MODES.map((m) => `opened.${m}`),
  ...SUPERVISOR_REFUSALS.map((r) => `refused.${r}`),
  ...RESIDENCY_STEPS.map((s) => `residency.${s}`),
  'residencyRefused',
  'peakResidentWorkers',
  'unknown',
]);

export type Telemetry = Readonly<Record<string, number>>;

const listed = <T extends string>(list: readonly T[], v: unknown): v is T =>
  typeof v === 'string' && (list as readonly string[]).includes(v);

/** The summary of the kept events of one case. Pure; reads only fixed code fields. */
export function summarizeTelemetry(
  events: readonly SupervisorEvent[],
  residency: readonly ResidencyEvent[]
): Telemetry {
  const out: Record<string, number> = Object.create(null);
  for (const k of TELEMETRY_KEYS) out[k] = 0;
  // Every key below is built from a code that `listed` found in its fixed list.
  const add = (key: string | null) => {
    out[key ?? 'unknown']!++;
  };
  for (const e of events) {
    const r = e as unknown as Record<string, unknown>;
    switch (r.kind) {
      case 'operation-began':
        add(listed(COMMAND_KINDS, r.command) ? `began.${r.command}` : null);
        break;
      case 'operation-ended':
        add(
          listed(COMMAND_KINDS, r.command) && listed(OPERATION_ENDS, r.end)
            ? `ended.${r.command}.${r.end}`
            : null
        );
        break;
      case 'job-ended':
        add(listed(END_CAUSES, r.cause) ? `jobs.${r.cause}` : null);
        if (r.shutdown === true) add('jobsShutdown');
        else if (r.shutdown !== false) add(null);
        break;
      case 'preempted':
        add('preempted');
        break;
      case 'worker-ready':
        add('workersReady');
        break;
      case 'worker-retired': {
        add(listed(RETIRE_CAUSES, r.cause) ? `retired.${r.cause}` : null);
        add(listed(RETIRE_ATTRIBUTIONS, r.attribution) ? `exit.${r.attribution}` : null);
        add(listed(RETIRE_LIMITS, r.limit) ? `limit.${r.limit}` : null);
        add(listed(CLEANUP_CODES, r.cleanup) ? `cleanup.${r.cleanup}` : null);
        // `null`: the observation is unavailable, which is no event. Anything else must count.
        const pids = r.pidsEvents;
        if (typeof pids === 'number' && Number.isSafeInteger(pids) && pids > 0) add('pidsEvents');
        else if (pids !== null && pids !== 0) add(null);
        break;
      }
      case 'reclaim-confirmed':
        add('reclaims');
        break;
      case 'workbook-opened':
        add(listed(OPEN_MODES, r.mode) ? `opened.${r.mode}` : null);
        break;
      case 'refused':
        add(listed(SUPERVISOR_REFUSALS, r.reason) ? `refused.${r.reason}` : null);
        break;
      default:
        add(null);
    }
  }
  for (const e of residency) {
    const r = e as unknown as Record<string, unknown>;
    add(listed(RESIDENCY_STEPS, r.step) ? `residency.${r.step}` : null);
    if (r.reason !== null) add('residencyRefused');
    const w = r.residentWorkers;
    if (typeof w === 'number' && Number.isSafeInteger(w) && w >= 0)
      out.peakResidentWorkers = Math.max(out.peakResidentWorkers!, w);
    else add(null);
  }
  return out;
}

/**
 * The retire causes of a planned loss. The supervisor names it `connection-closed` when the link
 * closes first and `lost` when the exit comes first; the order is not fixed. Their sum is exact.
 */
export const LOSS_CAUSES = ['retired.lost', 'retired.connection-closed'] as const;

/**
 * The summary that the workload of a case requires. Each activation (the cold open, and the
 * recovery after a loss) runs one `open` operation on a new worker and emits one
 * `workbook-opened` event of its mode; each delivered page runs one `view`
 * operation and ends one job. A stale revision never reaches the supervisor. The first read
 * after a loss is refused before admission. The session close retires the last worker. Every
 * worker, the lost one too, exits as `closed` with no limit charged and verified cleanup: the
 * planned loss closes the worker connection, and nothing else may end a worker. Nothing is checkpointed, evicted,
 * preempted or refused by residency, and at most one worker is resident. Loss causes are in
 * `LOSS_CAUSES`, counted together, and are zero here.
 */
export function expectedTelemetry(id: WorkbookCaseId): Telemetry {
  const p = CASE_PLAN[id];
  const launches = 1 + p.losses;
  const out: Record<string, number> = Object.create(null);
  for (const k of TELEMETRY_KEYS) out[k] = 0;
  Object.assign(out, {
    'began.open': launches,
    'ended.open.completed': launches,
    'began.view': p.pages,
    'ended.view.completed': p.pages,
    'jobs.completed': p.pages,
    workersReady: launches,
    'opened.new': 1,
    'opened.recover': p.losses,
    'retired.close': 1,
    'exit.closed': launches,
    'limit.none': launches,
    'cleanup.verified': launches,
    'refused.revision-mismatch': 0,
    'refused.not-resident': p.losses,
    'residency.activate-begin': launches,
    'residency.active-reserved': 1,
    'residency.slot-reserved': launches,
    'residency.launch-begin': launches,
    'residency.launched': launches,
    'residency.completed': 2 * launches,
    'residency.worker-lost': p.losses,
    'residency.worker-reclaimed': launches,
    'residency.slot-released': launches,
    'residency.handoff-confirmed': 1,
    'residency.exit-requested': 1,
    'residency.active-released': 1,
    peakResidentWorkers: 1,
  });
  return Object.freeze(out);
}

/** The keys of a summary that differ from the workload. The loss causes are compared as a sum. */
export function telemetryMismatches(id: WorkbookCaseId, t: Telemetry): string[] {
  const want = expectedTelemetry(id);
  const loss = new Set<string>(LOSS_CAUSES);
  const out = TELEMETRY_KEYS.filter((k) => !loss.has(k) && t[k] !== want[k]);
  const lost = LOSS_CAUSES.reduce((n, k) => n + (t[k] ?? Number.NaN), 0);
  if (lost !== CASE_PLAN[id].losses) out.push('retired.loss');
  return out;
}
