import { observedWriter } from './observed-writer.ts';
import { test, expect } from 'bun:test';
import {
  writerBook,
  editCommand,
  WRITER_KEY,
} from '../../packages/server/src/supervisor/__tests__/writer-host.ts';
import { testRecorder } from './test-support.ts';
import { collect } from './recorder.ts';
import { reconcile } from './reconcile.ts';
import { supervisorSink, residencySink } from './sinks.ts';
import { ownerEvidence } from './owner.ts';
const k2 = { tenant: 7, workbook: 71, session: 702 };
async function setup(multi: boolean) {
  const { recorder, namespace } = testRecorder();
  const sup = supervisorSink(recorder),
    res = residencySink(recorder);
  const h = observedWriter({ onTrace: sup.sink, onRes: res.sink });
  const first = await h.open(writerBook());
  if (!first.ok) throw Error('open');
  const second = multi ? await h.open(writerBook(), k2) : first;
  if (!second.ok) throw Error('open2');
  const write = (index: number, requestId: number, baseRevision: number, value: number) => {
    const generation = (index === 1 ? first : second).value.writerGeneration!;
    return h.write(
      editCommand({ generation, requestId, baseRevision, cells: [['B2', value]] }),
      generation,
      index === 1 ? WRITER_KEY : k2
    );
  };
  const close = async () => {
    await h.settle(h.supervisor.close());
    await h.advance(100);
    const counts = h.supervisor.counters();
    const owner = ownerEvidence(counts, h.supervisor.records(), namespace);
    const trace = collect(recorder);
    const r = reconcile(trace, { owner });

    return { r, counts, trace };
  };
  return { h, write, close };
}
test('count one loss once with both ordinary diagnostic sinks', async () => {
  const { h, write, close } = await setup(false);
  expect(await write(1, 1, 1, 4)).toMatchObject({ ok: true, answer: { kind: 'committed' } });
  h.exec.workers[0]!.crash();
  await h.advance(100);
  expect(await h.open()).toMatchObject({ ok: true, value: { mode: 'recover' } });
  expect(await write(1, 1, 1, 4)).toMatchObject({ ok: true, answer: { kind: 'duplicate' } });
  const { r, counts } = await close();
  expect(counts.residency.workerLosses).toBe(1);
  expect(r.totals.writer.losses).toBe(1);
});
test('two sessions independently start each journal and commit revision 2', async () => {
  const { write, close } = await setup(true);
  for (const index of [1, 2])
    expect(await write(index, 1, 1, index + 5)).toMatchObject({
      ok: true,
      answer: { kind: 'committed', receipt: { revision: 2 } },
    });
  const { r } = await close();
  expect(r.complete).toBe(true);
});
test('a session may still write while the other recovers', async () => {
  const { h, write, close } = await setup(true);
  expect(await write(2, 1, 1, 8)).toMatchObject({ ok: true, answer: { kind: 'committed' } });
  h.exec.workers[0]!.crash();
  await h.advance(100);
  expect(await write(2, 2, 2, 9)).toMatchObject({ ok: true, answer: { kind: 'committed' } });
  const { r } = await close();
  expect(r.complete).toBe(true);
});
test('lost durable no-op followed by exact retry', async () => {
  const { h, write, close } = await setup(false);
  expect(await write(1, 1, 1, 4)).toMatchObject({ ok: true, answer: { kind: 'committed' } });
  const sync = h.store.sync.bind(h.store);
  let first = true;
  h.store.sync = async () => {
    await sync();
    if (first) {
      first = false;
      h.exec.workers[0]!.crash();
    }
  };
  expect(await write(1, 2, 2, 4)).toMatchObject({ ok: false, reason: 'uncertain' });
  expect(await h.open()).toMatchObject({ ok: true, value: { mode: 'recover' } });
  expect(await write(1, 2, 2, 4)).toMatchObject({
    ok: true,
    answer: { kind: 'duplicate', receipt: { outcome: 'no-op', revision: 2 } },
  });
  const { r } = await close();
  expect(r.complete).toBe(true);
});
test('a session-busy admission refusal cannot disappear', async () => {
  const { h, write, close } = await setup(false);
  const a = write(1, 1, 1, 4),
    b = write(1, 2, 2, 5);
  expect(await a).toMatchObject({ ok: true });
  expect(await b).toMatchObject({ ok: false, reason: 'session-busy' });
  const { r, counts } = await close();

  expect(h.events.some((e) => e.kind === 'writer-stopped' && e.reason === 'session-busy')).toBe(
    true
  );
  expect(r.complete).toBe(true);
  expect(r.totals.writer.refusals).toBe(1);
  expect(counts.supervisor.events.writesStopped).toBe(1);
});
test('a successful save header and a revoked delivery do not mean a file was delivered', async () => {
  const { recorder, namespace } = testRecorder();
  const sup = supervisorSink(recorder),
    res = residencySink(recorder);
  const h = observedWriter({ onTrace: sup.sink, onRes: res.sink });
  const first = await h.open(writerBook());
  if (!first.ok) throw Error('open');
  let authorized = true;
  const r = await h.settle(
    h.supervisor.save({
      ...WRITER_KEY,
      request: h.nextRequest(),
      revision: 1,
      generation: first.value.writerGeneration!,
      kind: 'plain',
      unattended: false,
      maxOutputBytes: 4096,
      signal: new AbortController().signal,
      checkExecution: () => true,
      checkPublication: () => true,
      checkDelivery: () => authorized,
    })
  );
  if (!r.ok) throw Error(r.reason);
  authorized = false;
  await expect(h.settle(r.delivery.chunks[Symbol.asyncIterator]().next())).rejects.toThrow();
  await h.settle(h.supervisor.close());
  await h.advance(100);
  const owner = ownerEvidence(h.supervisor.counters(), h.supervisor.records(), namespace);
  const t = reconcile(collect(recorder), { owner });

  expect(t.complete).toBe(true);
  expect(t.totals.writer.saved).toBe(1);
  expect(t.totals.writerWork).toMatchObject({
    delivered: 0,
    interrupted: 1,
    bytes: 0,
    released: 1,
  });
  expect(h.events.find((e) => e.kind === 'delivery-ended')).toMatchObject({
    outcome: 'revoked',
    released: true,
    bytes: 0,
  });
});

test('the first edit owns its retry even after a second command at the same revision', async () => {
  const { write, close } = await setup(false);
  expect(await write(1, 1, 1, 4)).toMatchObject({ ok: true, answer: { kind: 'committed' } });
  expect(await write(1, 2, 2, 4)).toMatchObject({
    ok: true,
    answer: { kind: 'committed', receipt: { outcome: 'no-op' } },
  });
  expect(await write(1, 1, 1, 4)).toMatchObject({ ok: true, answer: { kind: 'duplicate' } });
  const { r, trace } = await close();
  expect(r.complete).toBe(true);
  const receipts = trace.events.filter((e) => e.kind === 'edit-receipt');
  expect(receipts[2]!.causes).toEqual([receipts[0]!.seq]);
  expect(r.totals.writerWork).toMatchObject({ attempts: 3, mutations: 1, noOps: 1 });
});
