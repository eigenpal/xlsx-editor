/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The production composition (server-workbook-calculation task 1.3, design section 6). It binds
 * the supervisor to an opened `LinuxExecutor`, the process clock and the capsule's fixed
 * transport limits and payload mode. Nothing here can name an isolation flag, a proof, a payload
 * mode or a transport limit: the executor proves each worker, the supervisor checks each proof
 * with `isExecutorProof`, and a refusal stops the worker before any byte is accepted.
 */
import type { LinuxExecutor } from '../isolation/executor';
import type { RegionStore } from '../residency/region-store';
import { systemClock } from '../transport/clock';
import { CAPSULE_MODE, CAPSULE_TRANSPORT_LIMITS } from './capsule-payload';
import type { ComposeFault, Result } from './codes';
import type { ResidentExecutorPort } from './executor-port';
import type { SupervisorLimitsInput } from './limits';
import { WorkbookSupervisor } from './supervisor';
import type { SupervisorOptions } from './supervisor-types';

/** The executor members that the port forwards. `LinuxExecutor` has each of them. */
type ResidentExecutor = Pick<LinuxExecutor, 'ready' | 'startResident' | 'forgetJob' | 'reap'>;

/** Adapts an opened executor to the port. It forwards calls and adds no behavior. */
export function linuxExecutorPort(executor: ResidentExecutor): ResidentExecutorPort {
  return Object.freeze({
    startResident: (spec: { readonly mode: number }) => executor.startResident(spec),
    forgetJob: (job: number) => executor.forgetJob(job),
    reap: () => executor.reap(),
  });
}

export interface ProductionSupervisorOptions {
  /** An executor whose `open` succeeded. The host owns its `close`. */
  readonly executor: ResidentExecutor;
  /** The storage regions, for example a `FileRegionStore` with the profile layout. */
  readonly store: RegionStore;
  /** Trusted lower limits. Transport limits and the payload mode are fixed by the capsule. */
  readonly limits?: Omit<SupervisorLimitsInput, 'transport'>;
  readonly sessionFormat?: SupervisorOptions['sessionFormat'];
  readonly measureWorkbookOpen?: boolean;
  readonly handoff?: SupervisorOptions['handoff'];
  readonly onIntakeOpen?: SupervisorOptions['onIntakeOpen'];
  readonly onEvent?: SupervisorOptions['onEvent'];
  readonly onResidencyEvent?: SupervisorOptions['onResidencyEvent'];
}

/**
 * Composes the production supervisor. Refuses an executor that is not open, a transport limit
 * (the capsule bundle pins its own) and a payload mode other than the capsule mode.
 */
export function createProductionSupervisor(
  options: ProductionSupervisorOptions
): Result<WorkbookSupervisor, ComposeFault> {
  if (options === null || typeof options !== 'object' || options.executor?.ready !== true) {
    return { ok: false, reason: 'executor-not-open' };
  }
  const limits = options.limits ?? {};
  if ('transport' in limits) return { ok: false, reason: 'transport-limits' };
  const mode = limits.supervisor?.capsuleMode;
  if (mode !== undefined && mode !== CAPSULE_MODE) return { ok: false, reason: 'options-invalid' };
  return WorkbookSupervisor.create({
    executor: linuxExecutorPort(options.executor),
    measureWorkbookOpen: options.measureWorkbookOpen === true,
    store: options.store,
    clock: systemClock(),
    limits: { ...limits, transport: CAPSULE_TRANSPORT_LIMITS },
    ...(options.sessionFormat === undefined ? {} : { sessionFormat: options.sessionFormat }),
    ...(options.handoff === undefined ? {} : { handoff: options.handoff }),
    ...(options.onIntakeOpen === undefined ? {} : { onIntakeOpen: options.onIntakeOpen }),
    ...(options.onEvent === undefined ? {} : { onEvent: options.onEvent }),
    ...(options.onResidencyEvent === undefined
      ? {}
      : { onResidencyEvent: options.onResidencyEvent }),
  });
}
