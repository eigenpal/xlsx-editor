// Rehearse every live case against an in-memory capsule. Inject mistakes at the actual reader,
// before framing. No host isolation claim follows from a simulated worker.
import { describe, expect, test } from 'bun:test';
import { harness } from '../../packages/server/src/supervisor/__tests__/fakes';
import { type WorkbookReader, workbookHandlers } from '../../packages/server/src/workbook/handlers';
import { snapshotReader } from '../../packages/server/src/workbook/snapshot-reader';
import { CASE_IDS, CASE_STEPS, type WorkbookCaseId } from './cases';
import { exercise } from './exercise';
import { goodSample } from './test-fixtures';

type Fault =
  'wrong-result' | 'wrong-type' | 'stale' | 'missing' | 'no-loss' | 'no-worker' | 'abort';
async function rehearse(caseId: WorkbookCaseId, fault?: Fault) {
  const controller = new AbortController();
  const reader: WorkbookReader = {
    open(bytes, revision) {
      const source = snapshotReader.open(bytes, revision);
      if (!source.ok) return source;
      const { workbook } = source;
      return {
        ok: true,
        workbook: {
          revision: workbook.revision,
          facts: () => workbook.facts(),
          cells(...args) {
            const result = workbook.cells(...args);
            if (typeof result === 'string') return result;
            const cells = result.cells.map((cell) => {
              if (cell.row !== 3 || cell.col !== 3) return cell;
              if (fault === 'wrong-result')
                return { ...cell, value: { kind: 'number' as const, value: 41 } };
              if (fault === 'wrong-type')
                return { ...cell, value: { kind: 'string' as const, value: '31' } };
              if (fault === 'stale') return { ...cell, stale: true };
              return cell;
            });
            return { ...result, cells: fault === 'missing' ? cells.slice(0, -1) : cells };
          },
        },
      };
    },
  };
  const h = harness(
    () => workbookHandlers(reader, { maxInputBytes: 4096, maxPageBytes: 512 }),
    {
      sessionFormat: 'workbook',
      handoff: async () => ({ kind: 'handed-off' }),
    },
    { idleStorageBytes: 4096 }
  );
  const result = exercise({
    caseId,
    compose: () => h.supervisor,
    events: h.events,
    residencyEvents: [],
    launches: () => h.exec.workers.length,
    now: () => h.clock.now() * 1000,
    sample: async (step) => {
      if (fault === 'abort') controller.abort();
      return { ...goodSample(step, 100), workerGroups: fault === 'no-worker' ? 0 : 1 };
    },
    loseWorker: async () => {
      if (fault !== 'no-loss') {
        h.exec.workers[0]!.crash();
        await h.advance(100);
      }
    },
    signal: controller.signal,
  });
  let done = false;
  void result.finally(() => {
    done = true;
  });
  for (let i = 0; i < 200 && !done; i++) await h.advance(50);
  expect(done).toBe(true);
  const res = await result;
  const close = await h.supervisor.close();
  expect(close).toMatchObject({
    sessionsRetained: 0,
    retainedStorageBytes: 0,
    heldSlots: 0,
    unverifiedCleanups: 0,
  });
  return res;
}
describe('isolated read exercise with in-memory links', () => {
  for (const id of CASE_IDS)
    test(id, async () => {
      const result = await rehearse(id);
      expect(result.steps).toEqual(CASE_STEPS[id].map((step) => ({ step, outcome: 'ok' })));
      expect(result.pass).toBe(true);
      expect(result.counts).toMatchObject({
        evaluations: 0,
        backendOpens: 1,
        uploadBytes: 3439,
        activeDecisions: 0,
        formulaCells: id === 'owner-refusal' || id === 'revocation' ? 0 : 3,
      });
    });
  test('detects an ignored worker loss and failures before the first read', async () => {
    expect((await rehearse('recover', 'no-loss')).pass).toBe(false);
    expect((await rehearse('stored-values', 'no-worker')).pass).toBe(false);
    expect((await rehearse('stored-values', 'abort')).pass).toBe(false);
  });
  test('detects changes to the last stored formula on a full read, a last page or after recovery', async () => {
    for (const id of ['stored-values', 'read-pages', 'recover'] as const)
      for (const fault of ['wrong-result', 'wrong-type', 'stale', 'missing'] as const)
        expect((await rehearse(id, fault)).pass).toBe(false);
  });
});
