// The exact values and operation counts of the case checks (server-workbook-calculation task
// 1.4): each one is a value that its producer fixes (`producer.ts`, `failure-cases.ts`). The
// fixtures hold those values, and one change to any of them is a gap. Synthetic rows only.
import { describe, expect, test } from 'bun:test';
import { CAPACITY_CHECKPOINTS, HELD_REPLY_BYTES } from './cases';
import { checkEvidence } from './evidence';
import { completeSummary, context, validEvidence } from './fixtures';
import { LIMITS_PROFILE } from './profile';

type Rec = Record<string, unknown>;

function caseRow(e: Rec, id: string): Rec {
  return (e.cases as Rec[]).find((c) => c.id === id) as Rec;
}

function codes(e: unknown): string[] {
  return checkEvidence(e, context()).gaps.map((g) => g.code);
}

describe('exact producer values', () => {
  /** The gaps of one case after one change to its row, as `code:field`. */
  const gapsAfter = (id: string, change: (row: Rec) => void): string[] => {
    const e = validEvidence();
    change(caseRow(e, id));
    return checkEvidence(e, context())
      .gaps.filter((g) => g.case === id)
      .map((g) => `${g.code}:${g.field ?? ''}`);
  };
  const sup = (row: Rec) => row.supervisor as Rec;
  const ext = (row: Rec) => row.external as Rec;

  test('the fixtures hold the values that the producers record', () => {
    const e = validEvidence();
    expect(sup(caseRow(e, 'cpu')).bufferedReplyBytes).toBe(HELD_REPLY_BYTES);
    expect(sup(caseRow(e, 'queue'))).toMatchObject({
      admission: 'edit-batches',
      pendingOutcome: 'coalesced',
      joinedCause: 'expired',
      queuedEditsPeak: LIMITS_PROFILE.queue.editBatchesPerSession - 1,
      calculationRequestsPeak: 2,
    });
    expect(sup(caseRow(e, 'capacity'))).toMatchObject({
      checkpointsDurable: CAPACITY_CHECKPOINTS,
      peakResidents: LIMITS_PROFILE.host.maxWorkers,
      peakResidentWorkers: LIMITS_PROFILE.host.maxWorkers,
    });
    expect(ext(caseRow(e, 'capacity'))).toMatchObject({
      slotsPeak: LIMITS_PROFILE.host.maxWorkers,
      workerGroupsPeak: LIMITS_PROFILE.host.maxWorkers,
    });
    expect(checkEvidence(e, context()).gaps).toEqual([]);
  });

  test('cpu: the held reply bytes are exactly the held edit body', () => {
    const inFlight = LIMITS_PROFILE.transport.inFlightBytes;
    for (const [bytes, gaps] of [
      [HELD_REPLY_BYTES - 1, ['case-failed:supervisor.bufferedReplyBytes']],
      [HELD_REPLY_BYTES + 1, ['case-failed:supervisor.bufferedReplyBytes']],
      [0, ['case-failed:supervisor.bufferedReplyBytes']],
      [inFlight, ['case-failed:supervisor.bufferedReplyBytes']],
      [inFlight + 1, ['threshold-exceeded:supervisor.bufferedReplyBytes']],
    ] as const) {
      const got = gapsAfter('cpu', (r) => (sup(r).bufferedReplyBytes = bytes));
      // The interruption proof repeats the check of the case.
      expect([bytes, got]).toEqual([
        bytes,
        [...gaps, 'diagnostics-incomplete:proof.supervisor.bufferedReplyBytes'],
      ]);
    }
  });

  test('queue: one refusal limit, one pending outcome with its end, and both peaks', () => {
    const queue: [(row: Rec) => void, string][] = [
      [(r) => (sup(r).admission = 'calculation-global'), 'supervisor.admission'],
      [(r) => (sup(r).admission = 'workbook-pending'), 'supervisor.admission'],
      [(r) => (sup(r).joinedCause = 'refused'), 'supervisor.joinedCause'],
      [(r) => (sup(r).queuedEditsPeak = 0), 'supervisor.queuedEditsPeak'],
      [
        (r) => (sup(r).queuedEditsPeak = LIMITS_PROFILE.queue.editBatchesPerSession),
        'supervisor.queuedEditsPeak',
      ],
      [(r) => (sup(r).calculationRequestsPeak = 0), 'supervisor.calculationRequestsPeak'],
      [(r) => (sup(r).calculationRequestsPeak = 1), 'supervisor.calculationRequestsPeak'],
    ];
    for (const [change, at] of queue) {
      expect([at, gapsAfter('queue', change)]).toEqual([at, [`case-failed:${at}`]]);
    }
    // A refused second calculation keeps the expired end and the joined count: both fail.
    expect(gapsAfter('queue', (r) => (sup(r).pendingOutcome = 'workbook-pending'))).toEqual([
      'case-failed:supervisor.joinedCause',
      'case-failed:supervisor.calculationRequestsPeak',
    ]);
    // A refused second calculation ends refused, and only the pending one counts.
    expect(
      gapsAfter('queue', (r) => {
        Object.assign(sup(r), {
          pendingOutcome: 'workbook-pending',
          joinedCause: 'refused',
          calculationRequestsPeak: 1,
        });
      })
    ).toEqual([]);
  });

  test('capacity: every worker slot in use, every checkpoint, and the storage of six regions', () => {
    const max = LIMITS_PROFILE.host.maxWorkers;
    const capacity: [(row: Rec) => void, string][] = [
      [(r) => (sup(r).peakResidents = max - 1), 'supervisor.peakResidents'],
      [(r) => (sup(r).peakResidentWorkers = max - 1), 'supervisor.peakResidentWorkers'],
      [(r) => (ext(r).slotsPeak = max - 1), 'external.slotsPeak'],
      [(r) => (ext(r).workerGroupsPeak = max - 1), 'external.workerGroupsPeak'],
      [(r) => (sup(r).checkpointsDurable = 1), 'supervisor.checkpointsDurable'],
      [(r) => (sup(r).checkpointsDurable = 4), 'supervisor.checkpointsDurable'],
      [(r) => (sup(r).checkpointsDurable = 6), 'supervisor.checkpointsDurable'],
      [
        (r) => (ext(r).storageChargedPeakBytes = (ext(r).storageChargedPeakBytes as number) - 1),
        'external.storageChargedPeakBytes',
      ],
      [
        (r) => (ext(r).storageChargedPeakBytes = (ext(r).storageChargedPeakBytes as number) + 1),
        'external.storageChargedPeakBytes',
      ],
      [
        (r) => (ext(r).storageChargedPeakBytes = (ext(r).storageTotalBytes as number) / 2),
        'external.storageChargedPeakBytes',
      ],
    ];
    for (const [change, at] of capacity) {
      expect([at, gapsAfter('capacity', change)]).toEqual([at, [`case-failed:${at}`]]);
    }
    // Other storage totals with the same proportions pass.
    expect(
      gapsAfter('capacity', (r) => {
        Object.assign(ext(r), { storageTotalBytes: 65_536, storageChargedPeakBytes: 49_152 });
      })
    ).toEqual([]);
  });
});

describe('worker records absent', () => {
  test('an abrupt loss may lack worker records only, with every other check', () => {
    // The supervisor still traces each operation: memory at least its seven measured ones and
    // the lost one, cancel-timeout exactly its lost one.
    const absent = (operations: number) => ({
      ...completeSummary(operations, 0),
      unsupported: ['worker-records-absent'],
      workerElapsedMeasured: 0,
      records: 40 + operations,
    });
    const interrupted = absent(8);
    for (const [id, operations] of [
      ['memory', 8],
      ['memory', 9],
      ['cancel-timeout', 1],
    ] as const) {
      const e = validEvidence();
      caseRow(e, id).diagnostics = absent(operations);
      delete caseRow(e, id).interruption;
      expect([id, operations, codes(e)]).toEqual([id, operations, []]);
    }
    // Missing worker clocks never erase the supervisor count.
    for (const [id, operations] of [
      ['memory', 0],
      ['memory', 1],
      ['memory', 7],
      ['cancel-timeout', 0],
      ['cancel-timeout', 2],
      ['cancel-timeout', 50],
    ] as const) {
      const e = validEvidence();
      caseRow(e, id).diagnostics = absent(operations);
      delete caseRow(e, id).interruption;
      expect([id, operations, codes(e)]).toEqual([id, operations, ['diagnostics-incomplete']]);
    }
    // No other case has the allowance.
    for (const id of ['cpu', 'cancel-ack', 'queue', 'second-session', 'cleanup', 'capacity']) {
      const f = validEvidence();
      caseRow(f, id).diagnostics = interrupted;
      expect(codes(f)).toEqual(['diagnostics-incomplete']);
    }
    // The allowance never covers a failed, incomplete or lossy summary, nor a second gap.
    for (const patch of [
      { pass: false },
      { complete: false },
      { lostEvents: 3 },
      { findings: ['worker-end-missing'] },
      { unsupported: ['worker-records-absent', 'memory-peak-unavailable'] },
      { unsupported: ['memory-peak-unavailable'] },
      { workerRecords: 2 },
      { workerWorkUnits: 1 },
      { workerElapsedMeasured: 1 },
      { memoryPeakMaxBytes: null },
      { exportBytes: 0 },
    ]) {
      const g = validEvidence();
      caseRow(g, 'memory').diagnostics = { ...interrupted, ...patch };
      delete caseRow(g, 'memory').interruption;
      expect([JSON.stringify(patch), codes(g)]).toEqual([
        JSON.stringify(patch),
        ['diagnostics-incomplete'],
      ]);
    }
  });
});
