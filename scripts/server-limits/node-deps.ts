// The real host of the live producer (server-workbook-calculation task 1.4). Test-only. The study
// entry of the envelope runner calls `createNodeProducerDeps` inside `<ns>-sup.scope`, then
// `runLimitsProducer`. Each case opens its own executor and its own store at `storePath`, and
// removes the store again. The missing-isolation control builds an executor for the namespace
// `<ns>u`, which has no envelope: its `open` refuses at the envelope check before it stages or
// reaps anything, and its `close` is never called, because that would reap the namespace.
import { existsSync, readdirSync } from 'node:fs';
import { CgroupReader } from '../../packages/server/src/isolation/cgroup';
import {
  type LinuxExecutorConfigInput,
  validateExecutorConfig,
} from '../../packages/server/src/isolation/config';
import { LinuxExecutor } from '../../packages/server/src/isolation/executor';
import {
  createNodeCgroupFs,
  createNodeHostRunner,
  nodeClock,
  nodeScheduler,
} from '../../packages/server/src/isolation/node-host';
import { createNodeStagingFiles } from '../../packages/server/src/isolation/staging';
import { FileRegionStore, layoutFor } from '../../packages/server/src/residency/region-store';
import { resolveSupervisorLimits } from '../../packages/server/src/supervisor/limits';
import type { DiagnosticBridge } from '../server-diagnostics/bridge';
import { type OpenedCase, PRODUCER_LIMITS, type ProducerDeps } from './producer';

const CGROUP_MOUNT = '/sys/fs/cgroup';

export interface NodeProducerInput {
  /** The executor configuration of the study, as given. It is validated here. */
  readonly executor: LinuxExecutorConfigInput;
  /** A path that does not exist. Each case creates the store there and removes it. */
  readonly storePath: string;
  /** The commit of the bundled tree, 40 hexadecimal digits. */
  readonly commit: string;
}

/** The real host dependencies, or a refusal code. Nothing starts until a case opens. */
export function createNodeProducerDeps(
  args: NodeProducerInput
): { ok: true; value: ProducerDeps } | { ok: false; reason: string } {
  const input = args.executor;
  const config = validateExecutorConfig(input);
  if (!config.ok) return { ok: false, reason: `config-${config.reason}` };
  const limits = resolveSupervisorLimits(PRODUCER_LIMITS);
  if (!limits.ok) return { ok: false, reason: `limits-${limits.reason}` };
  if (existsSync(args.storePath)) return { ok: false, reason: 'store-exists' };
  const storePath = args.storePath;
  const commit = args.commit;
  const cgroupFs = createNodeCgroupFs();
  const cgroup = new CgroupReader(cgroupFs);
  const files = createNodeStagingFiles();
  let meterTarget: DiagnosticBridge | null = null;
  const deps: ProducerDeps = {
    config: config.value,
    commit: commit,
    nodeVersion: process.version,
    cgroup,
    readPinned: (path, max) => files.readPinned(path, max),
    openCase: async () => {
      const executor = new LinuxExecutor(config.value, {
        onWorkerMeter: ({ op, ...record }) => {
          meterTarget?.onWorkerRecord({ ...record, operation: op });
        },
        host: createNodeHostRunner(config.value),
        cgroupFs,
        files,
        clock: nodeClock,
        scheduler: nodeScheduler,
        arch: process.arch,
      });
      const opened = await executor.open();
      if (!opened.ok) return { ok: false, reason: opened.reason };
      let store: FileRegionStore;
      try {
        store = await FileRegionStore.create(
          storePath,
          layoutFor(limits.value.residency),
          limits.value.residency.ioChunkBytes
        );
      } catch {
        await executor.close();
        return { ok: false, reason: 'store' };
      }
      const value: OpenedCase = {
        executor,
        controllers: opened.value.controllers,
        reaped: opened.value.reaped,
        store,
        disposeStore: async () => {
          try {
            await store.dispose();
          } catch {
            // The check below reports a store that remains.
          }
          return !existsSync(storePath);
        },
        attachMeter: (bridge) => {
          meterTarget = bridge;
        },
      };
      return { ok: true, value };
    },
    // The control namespace has no envelope. `open` refuses at its envelope check, before it
    // stages or reaps anything. `close` is never called: it would reap that namespace.
    openUnproven: async (namespace) => {
      const unproven = validateExecutorConfig({ ...input, namespace });
      if (!unproven.ok)
        return { refusal: `config-${unproven.reason}`, ready: false, launchRequests: 0 };
      const executor = new LinuxExecutor(unproven.value, {
        host: createNodeHostRunner(unproven.value),
        cgroupFs,
        files,
        clock: nodeClock,
        scheduler: nodeScheduler,
        arch: process.arch,
      });
      const opened = await executor.open();
      return {
        refusal: opened.ok ? null : opened.reason,
        ready: executor.ready,
        launchRequests: executor.snapshot().launchRequests,
      };
    },
    openHandles: async () => {
      try {
        return readdirSync('/proc/self/fd').length;
      } catch {
        return null;
      }
    },
    supervisorGroup: async () => {
      const group = await cgroup.processGroup('self');
      return group === null ? null : `${CGROUP_MOUNT}${group}`;
    },
  };
  return { ok: true, value: deps };
}
