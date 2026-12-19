/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The Linux executor of `@xlsx-editor.dev/server` (server-workbook-calculation, task 1.3). This
 * barrel is internal: the package entry does not export it. The parent supervisor composes it
 * with admission, residency and transport.
 */
import {
  type ConfigProblem,
  type LinuxExecutorConfigInput,
  validateExecutorConfig,
} from './config';
import { type Result, err, ok } from './codes';
import { LinuxExecutor } from './executor';
import { createNodeCgroupFs, createNodeHostRunner, nodeClock, nodeScheduler } from './node-host';
import { createNodeStagingFiles } from './staging';

export type {
  CleanupCode,
  ExitAttribution,
  KillReason,
  OperationRefusal,
  OperationStatus,
  ReapCode,
  RecycleReason,
  RefusalCode,
  Result,
  RunState,
  ShutdownReason,
  WorkerPhase,
} from './codes';
export type {
  BeginRequest,
  OperationPhase,
  OperationRecord,
  OperationScope,
  ResidentOutcome,
  ResidentPressure,
  ResidentRecord,
  ResidentState,
  ResidentWorker,
} from './resident';
export type { ProvenIsolation } from './proof';
export { isExecutorProof } from './proof';
export type { ByteLink, ByteLinkHandlers } from './byte-link';
export type { CounterSnapshot, JobRecord } from './counters';
export type { LinuxExecutorConfig, LinuxExecutorConfigInput, PinnedFile } from './config';
export type { ExecutorDeps, PreflightReport } from './executor';
export type { WorkerJob, WorkerOutcome, WorkerRun } from './worker-run';
export type { IsolationProfile, ProfileLowering } from './limits';
export { DESIGN_PROFILE, resolveIsolationProfile } from './limits';
export { LinuxExecutor } from './executor';
export { validateExecutorConfig } from './config';

/** Validate trusted configuration and build an executor over the real host. Call `open` next. */
export function createLinuxExecutor(
  input: LinuxExecutorConfigInput
): Result<LinuxExecutor, ConfigProblem> {
  const config = validateExecutorConfig(input);
  if (!config.ok) return err(config.reason);
  return ok(
    new LinuxExecutor(config.value, {
      host: createNodeHostRunner(config.value),
      cgroupFs: createNodeCgroupFs(),
      files: createNodeStagingFiles(),
      clock: nodeClock,
      scheduler: nodeScheduler,
      arch: process.arch,
    })
  );
}
