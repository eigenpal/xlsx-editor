/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The payload wiring of the worker capsule (design section 6). The gate loads a pinned payload
 * bundle after the release barrier and calls its `run`. `capsuleRun` gives that `run`: it accepts
 * only the resident capsule mode, starts the capsule over the gate's byte link with the fixed
 * transport limits below, registers the capsule as the gate's operation handler, and lives until
 * the gate aborts (input closed or shutdown) or the transport connection closes. Then it closes
 * the capsule and resolves, so the gate exits.
 *
 * The supervisor and this bundle must use the same transport limits, or the hello fingerprint
 * closes the connection before any exchange. `createProductionSupervisor` therefore takes the
 * transport limits from `CAPSULE_TRANSPORT_LIMITS` and refuses any other value. The bundle
 * imports nothing outside this package and Node.js built-ins.
 */
import { PHASE_FINISHING, PHASE_WORKING } from '../isolation/control';
import type { PayloadControl } from '../isolation/gate';
import { systemClock } from '../transport/clock';
import { TRANSPORT_PROFILE, type TransportLimits } from '../transport/limits';
import { type CapsuleHandlers, startCapsule } from './capsule';

/** The only payload mode that the capsule accepts. */
export const CAPSULE_MODE = 0;

/** The transport limits of every capsule bundle: the design profile. */
export const CAPSULE_TRANSPORT_LIMITS: TransportLimits = TRANSPORT_PROFILE;

/** Builds the payload `run` for a fixed set of trusted handlers. */
export function capsuleRun(
  handlers: CapsuleHandlers
): (control: PayloadControl) => Promise<number> {
  const limits = CAPSULE_TRANSPORT_LIMITS;
  return async (control) => {
    if (control.mode !== CAPSULE_MODE || control.resident !== true) throw new Error('mode');
    const started = startCapsule({ link: control.link, limits, clock: systemClock(), handlers });
    if (!started.ok) throw new Error('capsule');
    const capsule = started.value;
    const taken = control.operations((op) =>
      capsule.operation({
        job: op.job,
        attempt: op.attempt,
        signal: op.signal,
        phase: (phase) => op.phase(phase === 'working' ? PHASE_WORKING : PHASE_FINISHING),
      })
    );
    if (!taken) {
      capsule.close();
      throw new Error('operations');
    }
    await new Promise<void>((resolve) => {
      if (control.signal.aborted) return resolve();
      // The listener goes when the run ends either way, so the control signal keeps nothing.
      const onAbort = (): void => resolve();
      control.signal.addEventListener('abort', onAbort, { once: true });
      void capsule.closed.then(() => {
        control.signal.removeEventListener('abort', onAbort);
        resolve();
      });
    });
    capsule.close();
    return 0;
  };
}
