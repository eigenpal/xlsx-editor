// Shared inputs of the tests of this folder: manual clocks, a small scenario and planted
// synthetic secrets. Test-side only.

import { manualClocks, type ManualClocks, type Scenario } from './oracle.ts';
import { createRunNamespace, type RunNamespace } from './namespace.ts';
import { createRecorder, type Recorder, type RecorderOptions } from './recorder.ts';

/**
 * Distinct synthetic secrets. The raw identities are large, so no ordinal, count or time of a
 * small test run can contain their decimal text by chance.
 */
export const SECRET = Object.freeze({
  tenant: 7_301_946_258_113,
  workbook: 7_301_946_258_127,
  jobs: [201, 202, 203, 204, 205, 206].map((n) => 7_301_946_258_000 + n),
  attempts: [301, 302, 303, 304, 305, 306, 307].map((n) => 7_301_946_258_000 + n),
  workers: [401, 402, 403, 404, 405, 406].map((n) => 7_301_946_258_000 + n),
  handoffBase: 7_301_946_258_500,
  text: 'zq-secret-cell-A1-formula',
  path: '/zq/secret/workbook.xlsx',
});

/**
 * Six jobs: one completes after a failed attempt, one loses its worker, one hits a proven memory
 * limit, one is superseded by the next, which completes, and one expires in the queue. Every
 * expected answer differs, so a swap of two jobs shows.
 */
export function standardScenario(): Scenario {
  const [j1, j2, j3, j4, j5, j6] = SECRET.jobs as [number, number, number, number, number, number];
  const [a1, a2, a3, a4, a5, a6, a7] = SECRET.attempts as [
    number,
    number,
    number,
    number,
    number,
    number,
    number,
  ];
  const [w1, w2, w3, w4, w5, w6] = SECRET.workers as [
    number,
    number,
    number,
    number,
    number,
    number,
  ];
  return {
    handoffBase: SECRET.handoffBase,
    jobs: [
      {
        id: j1,
        attempts: [
          { id: a1, worker: w1, fate: 'failed', cpuMicros: 1_000, phases: 2 },
          { id: a2, worker: w2, fate: 'completed', cpuMicros: 3_000, phases: 6 },
        ],
      },
      { id: j2, attempts: [{ id: a3, worker: w3, fate: 'lost', cpuMicros: 5_000, phases: 3 }] },
      {
        id: j3,
        attempts: [
          { id: a4, worker: w4, fate: 'memory-limit', proven: true, cpuMicros: 7_000, phases: 4 },
        ],
      },
      {
        id: j4,
        attempts: [{ id: a5, worker: w5, fate: 'completed', cpuMicros: 11_000, phases: 1 }],
        supersededBy: j5,
      },
      {
        id: j5,
        attempts: [{ id: a6, worker: w6, fate: 'completed', cpuMicros: 13_000, phases: 5 }],
      },
      { id: j6, attempts: [{ id: a7, worker: w1, fate: 'expired', cpuMicros: 0, phases: 0 }] },
    ],
  };
}

/** A recorder over manual clocks and its own namespace. */
export function testRecorder(options: Omit<RecorderOptions, 'clocks'> = {}): {
  recorder: Recorder;
  clocks: ManualClocks;
  namespace: RunNamespace;
} {
  const clocks = manualClocks();
  const namespace = options.namespace ?? createRunNamespace();
  const recorder = createRecorder({ ...options, clocks: clocks.clocks, namespace });
  return { recorder, clocks, namespace };
}
