// Outside readings and the published sentinel of the failure harness (server-workbook-calculation
// task 1.4; validation.md, "Checks to add before release": cgroup values read from outside the
// worker group, `oom_kill` for the memory case). ECMA-376 is silent on server resources.
//
// The harness reads these values itself, from outside every worker group. They form the
// `external` part of a case row, independent of the supervisor codes and counters. Every read is
// bounded, every parser is strict, and an unreadable value stays `null`: it is never a zero.
//
// `createCgroupOutsideProbe` reads the cgroup v2 tree of one executor namespace. It never writes.
// The live run passes the executor's own `workDir` and namespace. Unit tests pass a fake probe.
import { createHash } from 'node:crypto';
import { closeSync, constants as fsConstants, fstatSync, openSync, readSync } from 'node:fs';
import { opendir, writeFile } from 'node:fs/promises';
import {
  CgroupReader,
  type CgroupFs,
  isCgroupPath,
  parseCounter,
} from '../../packages/server/src/isolation/cgroup';
import { createNodeCgroupFs } from '../../packages/server/src/isolation/node-host';
import { NAMESPACE_PATTERN, workerOrdinal } from '../../packages/server/src/isolation/naming';

/** The limits of one worker group, read from outside. `null` when unreadable or `max`. */
export interface GroupLimitsReading {
  readonly memoryMaxBytes: number | null;
  readonly swapMaxBytes: number | null;
  readonly cpuQuotaMicros: number | null;
  readonly cpuPeriodMicros: number | null;
  readonly pidsMax: number | null;
}

/** High-water marks of one worker group, read from outside. */
export interface GroupPeaks {
  readonly memoryPeakBytes: number | null;
  readonly swapPeakBytes: number | null;
}

/** Hierarchical counters of the group that holds every worker group. They survive a removal. */
export interface WorkGroupReading {
  readonly oomKills: number | null;
  readonly cpuUsageMicros: number | null;
}

export interface OutsideProbe {
  /** The worker groups that exist now, as opaque handles, or null when the listing failed. */
  workerGroups(): Promise<readonly string[] | null>;
  limits(group: string): Promise<GroupLimitsReading>;
  peaks(group: string): Promise<GroupPeaks>;
  workGroup(): Promise<WorkGroupReading>;
}

/** Entries read from one directory. The executor makes at most two worker slices. */
const MAX_LIST_ENTRIES = 64;
const SCOPE_PATTERN = /^docker-[0-9a-f]{64}\.scope$/;

async function listBounded(
  dir: string,
  matches: (name: string) => boolean
): Promise<string[] | null> {
  if (!isCgroupPath(dir)) return null;
  const out: string[] = [];
  let seen = 0;
  try {
    const handle = await opendir(dir);
    try {
      for await (const entry of handle) {
        if (++seen > MAX_LIST_ENTRIES) return null;
        if (entry.isDirectory() && matches(entry.name)) out.push(`${dir}/${entry.name}`);
      }
    } finally {
      await handle.close().catch(() => undefined);
    }
  } catch (e) {
    return (e as NodeJS.ErrnoException).code === 'ENOENT' ? [] : null;
  }
  return out.sort();
}

/**
 * Reads the worker groups of one executor namespace: `<workDir>/<ns>-work-w<n>.slice/docker-
 * <id>.scope`, the layout of `naming.ts` and `worker-run.ts`. Read only.
 */
export function createCgroupOutsideProbe(options: {
  readonly workDir: string;
  readonly namespace: string;
  readonly fs?: CgroupFs;
}): OutsideProbe | null {
  const { workDir, namespace } = options;
  if (!isCgroupPath(workDir) || !NAMESPACE_PATTERN.test(namespace)) return null;
  const reader = new CgroupReader(options.fs ?? createNodeCgroupFs());
  const counter = async (path: string): Promise<number | null> => {
    const text = await reader.text(path);
    return text === null ? null : parseCounter(text);
  };
  return {
    async workerGroups() {
      const slices = await listBounded(
        workDir,
        (name) => workerOrdinal(namespace, 'slice', name) !== null
      );
      if (slices === null) return null;
      const out: string[] = [];
      for (const slice of slices) {
        const scopes = await listBounded(slice, (name) => SCOPE_PATTERN.test(name));
        if (scopes === null) return null;
        out.push(...scopes);
      }
      return out;
    },
    async limits(group) {
      if (!isCgroupPath(group) || !group.startsWith(`${workDir}/`)) {
        return {
          memoryMaxBytes: null,
          swapMaxBytes: null,
          cpuQuotaMicros: null,
          cpuPeriodMicros: null,
          pidsMax: null,
        };
      }
      const l = await reader.limits(group);
      const num = (v: number | 'max' | null): number | null => (typeof v === 'number' ? v : null);
      return {
        memoryMaxBytes: num(l.memoryMax),
        swapMaxBytes: num(l.swapMax),
        cpuQuotaMicros: l.cpuMax === null ? null : num(l.cpuMax.quota),
        cpuPeriodMicros: l.cpuMax?.period ?? null,
        pidsMax: num(l.pidsMax),
      };
    },
    async peaks(group) {
      if (!isCgroupPath(group) || !group.startsWith(`${workDir}/`)) {
        return { memoryPeakBytes: null, swapPeakBytes: null };
      }
      const [memoryPeakBytes, swapPeakBytes] = await Promise.all([
        counter(`${group}/memory.peak`),
        counter(`${group}/memory.swap.peak`),
      ]);
      return { memoryPeakBytes, swapPeakBytes };
    },
    async workGroup() {
      // `memory.events` and `cpu.stat` of a parent group count its removed children too.
      const usage = await reader.usage(workDir);
      return { oomKills: usage.oomKill, cpuUsageMicros: usage.cpuUsageMicros };
    },
  };
}

/** The fixed bytes of the prior published sentinel. Synthetic: no workbook. */
export const SENTINEL_BYTES: Uint8Array = (() => {
  const out = new Uint8Array(256);
  for (let i = 0; i < out.length; i++) out[i] = (i * 13 + 5) & 0xff;
  return out;
})();
const MAX_SENTINEL_BYTES = 4096;

export const sha256Hex = (bytes: Uint8Array): string =>
  createHash('sha256').update(bytes).digest('hex');

/** The prior published bytes. `read` gives the SHA-256 of the current bytes, or null. */
export interface PublishedSentinel {
  readonly expectedSha256: string;
  read(): Promise<string | null>;
}

/** Reads a regular file, not a link, of at most `MAX_SENTINEL_BYTES`. */
function readSentinel(path: string): string | null {
  let fd: number;
  try {
    fd = openSync(path, fsConstants.O_RDONLY | fsConstants.O_NOFOLLOW);
  } catch {
    return null;
  }
  try {
    if (!fstatSync(fd).isFile()) return null;
    const buf = Buffer.alloc(MAX_SENTINEL_BYTES + 1);
    let used = 0;
    for (;;) {
      const n = readSync(fd, buf, used, buf.length - used, null);
      if (n === 0) break;
      used += n;
      if (used > MAX_SENTINEL_BYTES) return null;
    }
    return sha256Hex(buf.subarray(0, used));
  } catch {
    return null;
  } finally {
    closeSync(fd);
  }
}

/**
 * Writes the fixed sentinel to a new file (never over an existing one), then reads it back. Put
 * it beside the disposable region store, under the ignored `local/` directory.
 */
export async function createFileSentinel(path: string): Promise<PublishedSentinel | null> {
  try {
    await writeFile(path, SENTINEL_BYTES, { flag: 'wx', mode: 0o600 });
  } catch {
    return null;
  }
  const expectedSha256 = sha256Hex(SENTINEL_BYTES);
  if (readSentinel(path) !== expectedSha256) return null;
  return { expectedSha256, read: async () => readSentinel(path) };
}
