// Outside readings of the workbook study (server-workbook-calculation task 2.2; validation.md,
// "Checks to add before release": cgroup values read from outside the worker group). ECMA-376 is
// silent on server resources.
//
// The study reads the worker groups of its executor namespace from outside, at each step that
// the exercise names. Every read is bounded and every parser is strict (`CgroupReader`,
// `createCgroupOutsideProbe`). An unreadable value stays `null`: it is never a zero. The limits
// and the usage of a worker group are read only when exactly one worker group exists, so a
// reading always names one worker. `pids.current` samples the processes of that worker.
import {
  type CgroupFs,
  CgroupReader,
  type GroupUsage,
  isCgroupPath,
  parseCounter,
} from '../../packages/server/src/isolation/cgroup';
import { CONTAINER_ID_PATTERN, workerOrdinal } from '../../packages/server/src/isolation/naming';
import { createNodeCgroupFs } from '../../packages/server/src/isolation/node-host';
import { type GroupLimitsReading, createCgroupOutsideProbe } from '../server-limits/outside';
import { STEP_CODE } from './cases';

/** The outside reads that a sample needs. The live study binds them to one namespace. */
export interface ObserverSource {
  /** The worker groups that exist now, as opaque handles, or null when the listing failed. */
  workerGroups(): Promise<readonly string[] | null>;
  /** The case creates a new executor, whose launches issue worker slices in order. */
  matchesLaunch(group: string, number: number): boolean;
  limits(group: string): Promise<GroupLimitsReading>;
  usage(group: string): Promise<GroupUsage>;
  pidsCurrent(group: string): Promise<number | null>;
  /** `oom_kill` of the group that holds every worker group. It counts removed workers too. */
  workOomKills(): Promise<number | null>;
}

/** One outside reading at a named step. */
export interface OutsideSample {
  readonly step: string;
  /** Supervisor monotonic microseconds since the case started. */
  readonly tMicros: number;
  /** The live worker groups of the namespace, or null when the listing failed. */
  readonly workerGroups: number | null;
  /** First-seen order of this group in the case. Its host name stays private. */
  readonly groupNumber: number | null;
  /** The limits of the single worker group, or null without exactly one. */
  readonly limits: GroupLimitsReading | null;
  readonly memoryCurrentBytes: number | null;
  readonly memoryPeakBytes: number | null;
  readonly oomKill: number | null;
  readonly cpuUsageMicros: number | null;
  readonly pidsCurrent: number | null;
  /** `oom_kill` of the work group, which holds every worker group of the namespace. */
  readonly workOomKills: number | null;
}

export interface Observer {
  /** Take one reading. Throws for a step outside `labels`, or past `maxSamples`. */
  sample(step: string): Promise<OutsideSample>;
  readonly samples: readonly OutsideSample[];
}

export function createObserver(
  source: ObserverSource,
  now: () => number,
  maxSamples: number,
  labels: readonly string[]
): Observer {
  const samples: OutsideSample[] = [];
  // Capacity is taken before the first await, so calls at the same time never pass the bound.
  let reserved = 0;
  // At most maxSamples entries. Reuse an ordinal only for the same live container scope.
  const numbers = new Map<string, number>();
  return {
    samples,
    async sample(step) {
      if (typeof step !== 'string' || !STEP_CODE.test(step) || !labels.includes(step))
        throw new Error('sample-step');
      if (reserved >= maxSamples) throw new Error('sample-limit');
      reserved++;
      const groups = await source.workerGroups();
      const one = groups !== null && groups.length === 1 ? groups[0]! : null;
      if (one !== null && !numbers.has(one)) numbers.set(one, numbers.size + 1);
      const number = one !== null ? numbers.get(one)! : null;
      const [limits, usage, pids, workOomKills] = await Promise.all([
        one === null ? null : source.limits(one),
        one === null ? null : source.usage(one),
        one === null ? null : source.pidsCurrent(one),
        source.workOomKills(),
      ]);
      const s: OutsideSample = {
        step,
        tMicros: now(),
        workerGroups: groups === null ? null : groups.length,
        groupNumber:
          number !== null && one !== null && source.matchesLaunch(one, number) ? number : null,
        limits: limits === null ? null : Object.freeze({ ...limits }),
        memoryCurrentBytes: usage?.memoryCurrentBytes ?? null,
        memoryPeakBytes: usage?.memoryPeakBytes ?? null,
        oomKill: usage?.oomKill ?? null,
        cpuUsageMicros: usage?.cpuUsageMicros ?? null,
        pidsCurrent: pids,
        workOomKills,
      };
      samples.push(Object.freeze(s));
      return s;
    },
  };
}

/** The live outside reads of one executor namespace, or null for an unusable work directory. */
export function liveObserverSource(
  namespace: string,
  workDir: string,
  fs: CgroupFs = createNodeCgroupFs()
): ObserverSource | null {
  const probe = createCgroupOutsideProbe({ namespace, workDir, fs });
  if (probe === null || !isCgroupPath(workDir)) return null;
  const reader = new CgroupReader(fs);
  // Discovery returns the live container scope. WorkerRun measures its parent worker slice
  // at each operation boundary. Use that same slice for all outside usage readings. Limits
  // must still match on both groups, as they do at launch.
  const workerSlice = (group: string): string | null => {
    if (!isCgroupPath(group) || !group.startsWith(`${workDir}/`)) return null;
    const parts = group.slice(workDir.length + 1).split('/');
    if (parts.length !== 2 || workerOrdinal(namespace, 'slice', parts[0]!) === null) return null;
    const scope = parts[1]!;
    if (
      !scope.startsWith('docker-') ||
      !scope.endsWith('.scope') ||
      !CONTAINER_ID_PATTERN.test(scope.slice('docker-'.length, -'.scope'.length))
    )
      return null;
    return `${workDir}/${parts[0]}`;
  };
  return {
    workerGroups: () => probe.workerGroups(),
    matchesLaunch(group, number) {
      const slice = workerSlice(group);
      return (
        slice !== null &&
        workerOrdinal(namespace, 'slice', slice.slice(workDir.length + 1)) === number
      );
    },
    async limits(group) {
      const slice = workerSlice(group);
      if (slice !== null) {
        const [inner, outer] = await Promise.all([probe.limits(group), probe.limits(slice)]);
        if (
          (Object.keys(inner) as (keyof GroupLimitsReading)[]).every((k) => inner[k] === outer[k])
        )
          return outer;
      }
      return {
        memoryMaxBytes: null,
        swapMaxBytes: null,
        cpuQuotaMicros: null,
        cpuPeriodMicros: null,
        pidsMax: null,
      };
    },
    async usage(group) {
      const slice = workerSlice(group);
      if (slice !== null) return reader.usage(slice);
      return {
        memoryPeakBytes: null,
        memoryCurrentBytes: null,
        oom: null,
        oomKill: null,
        memoryMaxEvents: null,
        cpuUsageMicros: null,
        cpuThrottled: null,
        pidsPeak: null,
        pidsMaxEvents: null,
      };
    },
    async pidsCurrent(group) {
      const slice = workerSlice(group);
      if (slice === null) return null;
      const text = await reader.text(`${slice}/pids.current`);
      return text === null ? null : parseCounter(text);
    },
    async workOomKills() {
      return (await probe.workGroup()).oomKills;
    },
  };
}
