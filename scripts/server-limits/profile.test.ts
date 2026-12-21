// The pinned profile matches design.md section 6 and the owning modules of task 1.3. A drift on
// either side fails here, before any evidence can quote a stale digest.
import { describe, expect, test } from 'bun:test';
import { ADMISSION_PROFILE } from '../../packages/server/src/admission/limits';
import { DESIGN_PROFILE, cpuMaxText } from '../../packages/server/src/isolation/limits';
import { DESIGN_RESIDENCY_PROFILE } from '../../packages/server/src/residency/limits';
import {
  TRANSPORT_IN_FLIGHT_BYTES,
  TRANSPORT_PROFILE,
} from '../../packages/server/src/transport/limits';
import { LIMITS_PROFILE as P, PROFILE_ID, canonicalJson, profileSha256 } from './profile';

describe('pinned profile', () => {
  test('isolation owner', () => {
    expect(DESIGN_PROFILE.worker.memoryBytes).toBe(P.worker.hardMemoryBytes);
    expect(DESIGN_PROFILE.worker.pids).toBe(Number(P.cgroup.worker.pidsMax));
    expect(String(DESIGN_PROFILE.worker.memoryBytes)).toBe(P.cgroup.worker.memoryMax);
    expect(cpuMaxText(DESIGN_PROFILE.worker.cpuQuotaMicros)).toBe(P.cgroup.worker.cpuMax);
    const e = DESIGN_PROFILE.envelope;
    expect(String(e.parentMemoryBytes)).toBe(P.cgroup.parent.memoryMax);
    expect(cpuMaxText(e.parentCpuQuotaMicros)).toBe(P.cgroup.parent.cpuMax);
    expect(String(e.parentTasks)).toBe(P.cgroup.parent.pidsMax);
    expect(String(e.workMemoryBytes)).toBe(P.cgroup.work.memoryMax);
    expect(cpuMaxText(e.workCpuQuotaMicros)).toBe(P.cgroup.work.cpuMax);
    expect(String(e.workTasks)).toBe(P.cgroup.work.pidsMax);
    expect(e.parentCpuQuotaMicros / 100_000).toBe(P.host.envelopeCpuCores);
    expect(DESIGN_PROFILE.envelope.parentMemoryBytes).toBe(P.host.envelopeMemoryBytes);
    expect(DESIGN_PROFILE.envelope.supervisorMemoryBytes).toBe(P.host.supervisorReserveBytes);
    expect(DESIGN_PROFILE.maxWorkers).toBe(P.host.maxWorkers);
    expect(DESIGN_PROFILE.budgets.cpuMicros).toBe(P.time.jobCpuMicros);
    expect(DESIGN_PROFILE.budgets.elapsedMs).toBe(P.time.jobElapsedMs);
    expect(DESIGN_PROFILE.budgets.cancelAckMs).toBe(P.time.cancelAckMs);
    expect(DESIGN_PROFILE.budgets.residentIdleMs).toBe(P.lifetime.idleWorkerMs);
  });

  test('admission owner', () => {
    expect(ADMISSION_PROFILE.calculationGlobal).toBe(P.queue.calculationGlobal);
    expect(ADMISSION_PROFILE.calculationPerTenant).toBe(P.queue.calculationPerTenant);
    expect(ADMISSION_PROFILE.metadataBytes).toBe(P.queue.metadataBytes);
    expect(ADMISSION_PROFILE.editBatchesPerSession).toBe(P.queue.editBatchesPerSession);
    expect(ADMISSION_PROFILE.editBytesPerSession).toBe(P.queue.editBytesPerSession);
    expect(ADMISSION_PROFILE.workers).toBe(P.host.maxWorkers);
    expect(ADMISSION_PROFILE.workerSoftMemoryBytes).toBe(P.worker.softMemoryBytes);
    expect(ADMISSION_PROFILE.workerHardMemoryBytes).toBe(P.worker.hardMemoryBytes);
    expect(ADMISSION_PROFILE.jobCpuMicros).toBe(P.time.jobCpuMicros);
    expect(ADMISSION_PROFILE.jobElapsedMs).toBe(P.time.jobElapsedMs);
    expect(ADMISSION_PROFILE.queueExpiryMs).toBe(P.time.queueExpiryMs);
    expect(ADMISSION_PROFILE.cancelAckMs).toBe(P.time.cancelAckMs);
  });

  test('residency owner', () => {
    expect(DESIGN_RESIDENCY_PROFILE.workerSlots).toBe(P.host.maxWorkers);
    expect(DESIGN_RESIDENCY_PROFILE.activeSessions).toBe(P.lifetime.activeSessions);
    expect(DESIGN_RESIDENCY_PROFILE.idleSessions).toBe(P.lifetime.idleSessions);
    expect(DESIGN_RESIDENCY_PROFILE.activeStorageBytes).toBe(P.storage.activeBytes);
    expect(DESIGN_RESIDENCY_PROFILE.idleStorageBytes).toBe(P.storage.idleBytes);
    expect(DESIGN_RESIDENCY_PROFILE.saveSlotBytes).toBe(P.storage.saveSlotBytes);
    expect(DESIGN_RESIDENCY_PROFILE.totalStorageBytes).toBe(P.storage.totalBytes);
    expect(DESIGN_RESIDENCY_PROFILE.idleWorkerTimeoutMs).toBe(P.lifetime.idleWorkerMs);
  });

  test('transport owner', () => {
    expect(TRANSPORT_PROFILE.maxPageBytes).toBe(P.transport.pageBytes);
    expect(TRANSPORT_PROFILE.sessionWindowPages).toBe(P.transport.sessionWindowPages);
    expect(TRANSPORT_PROFILE.maxMetadataBytes).toBe(P.queue.metadataBytes);
    expect(TRANSPORT_PROFILE.cancelAckMs).toBe(P.time.cancelAckMs);
    expect(TRANSPORT_IN_FLIGHT_BYTES).toBe(P.transport.inFlightBytes);
  });

  test('the envelope fits two workers, the supervisor and the spare', () => {
    expect(
      P.host.maxWorkers * P.worker.hardMemoryBytes +
        P.host.supervisorReserveBytes +
        P.host.spareBytes
    ).toBe(P.host.envelopeMemoryBytes);
    expect(
      2 * P.storage.activeBytes + 4 * P.storage.idleBytes + P.storage.saveSlotBytes
    ).toBeLessThanOrEqual(P.storage.totalBytes);
  });

  test('the digest is stable and changes with any value', () => {
    expect(profileSha256()).toMatch(/^[0-9a-f]{64}$/);
    expect(profileSha256()).toBe(profileSha256(JSON.parse(JSON.stringify(P))));
    const changed = JSON.parse(JSON.stringify(P));
    changed.time.cancelAckMs = 251;
    expect(profileSha256(changed)).not.toBe(profileSha256());
    expect(PROFILE_ID).toBe('server-limits/design-6/1');
    expect(canonicalJson({ b: 1, a: [2, { d: 3, c: 4 }] })).toBe('{"a":[2,{"c":4,"d":3}],"b":1}');
  });

  test('the profile cannot be changed in place', () => {
    expect(Object.isFrozen(P)).toBe(true);
    for (const section of Object.values(P)) expect(Object.isFrozen(section)).toBe(true);
    for (const group of Object.values(P.cgroup)) expect(Object.isFrozen(group)).toBe(true);
  });
});
