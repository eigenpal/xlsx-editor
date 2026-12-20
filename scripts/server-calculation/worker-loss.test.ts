// The planned worker loss of the workbook study (server-workbook-calculation task 2.2). Test-only.
// The executor and its resident workers are fakes: nothing here starts a process, a worker, a
// unit or a container, or sends a signal.
import { describe, expect, test } from 'bun:test';
import type { WorkbookCaseId } from './cases';
import { type ResidentExecutor, createLossGate } from './worker-loss';

interface FakeWorker {
  state: string;
  closes: number;
  close(): Promise<unknown>;
}

/** A fake executor that logs every call and returns fake workers. */
function fakeExecutor(refuse = false) {
  const log: string[] = [];
  const workers: FakeWorker[] = [];
  const executor = {
    ready: true,
    startResident(request: { readonly mode: number }) {
      log.push(`start:${request.mode}`);
      if (refuse) return { ok: false, reason: 'worker-slots-full' };
      const worker: FakeWorker = {
        state: 'launching',
        closes: 0,
        async close() {
          worker.closes++;
          worker.state = 'ended';
          return { kind: 'stopped' };
        },
      };
      workers.push(worker);
      return { ok: true, value: worker };
    },
    forgetJob: (job: number) => (log.push(`forget:${job}`), true),
    reap: async () => (log.push('reap'), 'clean'),
  } as unknown as ResidentExecutor & { ready: boolean };
  return { executor, log, workers };
}

const start = (e: ResidentExecutor) => e.startResident({ mode: 1 });

describe('the forwarding executor', () => {
  test('calls the real executor for every member and adds nothing', async () => {
    const fake = fakeExecutor();
    const gate = createLossGate(fake.executor, 'stored-values');
    expect(gate.executor.ready).toBe(true);
    fake.executor.ready = false;
    expect(gate.executor.ready).toBe(false);
    const made = start(gate.executor);
    expect(made.ok && made.value).toBe(fake.workers[0] as never);
    expect(gate.executor.forgetJob(4)).toBe(true);
    expect(await gate.executor.reap()).toBe('clean');
    expect(fake.log).toEqual(['start:1', 'forget:4', 'reap']);
    expect(Object.isFrozen(gate.executor)).toBe(true);
  });
});

describe('the planned loss', () => {
  test('closes the first idle worker of recover once, through its regular close', async () => {
    const fake = fakeExecutor();
    const gate = createLossGate(fake.executor, 'recover');
    start(gate.executor);
    fake.workers[0]!.state = 'idle';
    await gate.loseWorker();
    expect(fake.workers[0]!.closes).toBe(1);
    await expect(gate.loseWorker()).rejects.toThrow('loss-twice');
    expect(fake.workers[0]!.closes).toBe(1);
    // The supervisor may start the next worker after the loss: the gate keeps forwarding.
    expect(start(gate.executor).ok).toBe(true);
    expect(fake.workers).toHaveLength(2);
  });

  test('refuses every other case, a missing, replaced or busy worker, and closes nothing', async () => {
    const others: WorkbookCaseId[] = ['stored-values', 'read-pages', 'owner-refusal', 'revocation'];
    for (const id of others) {
      const fake = fakeExecutor();
      const gate = createLossGate(fake.executor, id);
      start(gate.executor);
      fake.workers[0]!.state = 'idle';
      await expect(gate.loseWorker()).rejects.toThrow('loss-case');
      expect(fake.workers[0]!.closes).toBe(0);
    }
    const none = createLossGate(fakeExecutor().executor, 'recover');
    await expect(none.loseWorker()).rejects.toThrow('loss-none');
    const refused = fakeExecutor(true);
    const noStart = createLossGate(refused.executor, 'recover');
    expect(start(noStart.executor).ok).toBe(false);
    await expect(noStart.loseWorker()).rejects.toThrow('loss-none');
    const replaced = fakeExecutor();
    const second = createLossGate(replaced.executor, 'recover');
    start(second.executor);
    start(second.executor);
    for (const w of replaced.workers) w.state = 'idle';
    await expect(second.loseWorker()).rejects.toThrow('loss-replaced');
    for (const state of ['launching', 'busy', 'stopping', 'ended']) {
      const fake = fakeExecutor();
      const gate = createLossGate(fake.executor, 'recover');
      start(gate.executor);
      fake.workers[0]!.state = state;
      await expect(gate.loseWorker()).rejects.toThrow('loss-busy');
      expect(fake.workers[0]!.closes).toBe(0);
      // A refused call does not use the one loss.
      fake.workers[0]!.state = 'idle';
      await gate.loseWorker();
      expect(fake.workers[0]!.closes).toBe(1);
    }
    expect(replaced.workers.every((w) => w.closes === 0)).toBe(true);
  });
});
