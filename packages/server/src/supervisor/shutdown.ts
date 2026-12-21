/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Once the supervisor has sealed and drained its work, no session may join
// the set. Try every handoff and count sessions whose durable state survives.
import type { AdmissionController } from '../admission/controller';
import type { ResidencyManager } from '../residency/manager';
import type { ResidentOutcome } from './executor-port';
import type { Resident } from './supervisor-types';
import { stopWorker } from './wiring';

interface ShutdownPort {
  readonly known: ReadonlySet<number>;
  readonly workers: Iterable<Resident>;
  readonly bySession: ReadonlyMap<number, Resident>;
  readonly residency: Pick<ResidencyManager, 'close'>;
  readonly admission: Pick<AdmissionController, 'drainWorker'>;
  forgetSession(session: number): void;
  settleWorker(resident: Resident, outcome: ResidentOutcome): void;
}

export async function closeSessions(port: ShutdownPort): Promise<number> {
  const sessions = new Set(port.known);
  for (const resident of port.workers) sessions.add(resident.session);

  /** Closes one session for shutdown. Returns false when residency keeps its durable state. */
  async function closeOne(session: number): Promise<boolean> {
    const before = port.bySession.get(session);
    if (before !== undefined) before.cause ??= 'shutdown';
    const result = await port.residency.close(session);
    const gone = result.ok || result.reason === 'unknown-session';
    if (gone) port.forgetSession(session);
    // Residency kept the session (handoff refused, or busy). A worker that still runs stops; the
    // loss report releases its residency slot and keeps the session's durable state.
    const resident = port.bySession.get(session);
    if (resident !== undefined && resident.state !== 'gone') {
      resident.cause ??= 'shutdown';
      resident.state = 'retiring';
      if (resident.registered) port.admission.drainWorker(resident.worker);
      resident.closeConnection();
      port.settleWorker(resident, await stopWorker(resident));
    }
    return gone;
  }

  const closed = await Promise.all([...sessions].map(closeOne));
  return closed.filter((ok) => !ok).length;
}
