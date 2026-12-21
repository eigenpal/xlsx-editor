import { observedWriter } from './observed-writer.ts';
import { test, expect } from 'bun:test';
import {
  writerBook,
  editCommand,
} from '../../packages/server/src/supervisor/__tests__/writer-host.ts';
import { testRecorder } from './test-support.ts';
import { collect } from './recorder.ts';
import { reconcile } from './reconcile.ts';
import { supervisorSink, residencySink } from './sinks.ts';
import { ownerEvidence } from './owner.ts';

async function run({
  removeOpen = false,
  badCommands = false,
  badRevision = false,
  badHistory = false,
  badSave = false,
} = {}) {
  const { recorder, namespace } = testRecorder();
  const sup = supervisorSink(recorder),
    res = residencySink(recorder);
  const h = observedWriter({
    onTrace: (e) => {
      if (removeOpen && e.kind === 'workbook-opened' && e.mode === 'new') return;
      if (badCommands && e.kind === 'writer-replayed') e = { ...e, commands: 0 };
      if (badRevision && e.kind === 'journal-appended') e = { ...e, revision: 7 };
      if (badHistory && e.kind === 'writer-answered' && e.answer === 'committed')
        e = { ...e, command: 'redo', history: 'moved' };
      if (badSave && e.kind === 'save-ended') {
        sup.sink({ ...e, bytes: null, caches: null });
        return;
      }
      sup.sink(e);
    },
    onRes: res.sink,
  });
  const first = await h.open(writerBook());
  if (!first.ok) throw Error('open');
  const generation = first.value.writerGeneration!;
  const write = () =>
    h.write(
      editCommand({ generation, requestId: 1, baseRevision: 1, cells: [['B2', 4]] }),
      generation
    );
  expect(await write()).toMatchObject({ ok: true, answer: { kind: 'committed' } });
  const copy = await h.settle(
    h.supervisor.save({
      tenant: 7,
      workbook: 70,
      session: 701,
      request: h.nextRequest(),
      revision: 2,
      generation,
      kind: 'plain',
      unattended: false,
      maxOutputBytes: 4096,
      signal: new AbortController().signal,
      checkExecution: () => true,
      checkPublication: () => true,
      checkDelivery: () => true,
    })
  );
  if (!copy.ok) throw Error(copy.reason);
  const it = copy.delivery.chunks[Symbol.asyncIterator]();
  while (!(await h.settle(it.next())).done) {}
  const worker = h.exec.workers[0]!;
  worker.pressure = 'recycle-soon';
  await h.advance(200);
  expect(worker.state).toBe('ended');
  expect(await h.open()).toMatchObject({ ok: true, value: { mode: 'restore' } });
  expect(await write()).toMatchObject({ ok: true, answer: { kind: 'duplicate' } });
  await h.settle(h.supervisor.close());
  await h.advance(100);
  const counts = h.supervisor.counters();
  const owner = ownerEvidence(counts, h.supervisor.records(), namespace);
  const trace = collect(recorder);
  const r = reconcile(trace, { owner });
  expect(counts.supervisor.events).toMatchObject({
    opens: 2,
    journalAppends: 1,
    writesAccepted: 1,
    writesDuplicate: 1,
    replays: 1,
    replayedCommands: 1,
    saves: 1,
    savesSaved: 1,
    checkpointsDurable: 1,
  });

  return r;
}
test('real save eviction restoration duplicate is complete', async () =>
  expect((await run()).complete).toBe(true));
for (const key of ['removeOpen', 'badCommands', 'badRevision', 'badHistory', 'badSave'] as const)
  test(key, async () => expect((await run({ [key]: true })).complete).toBe(false));

for (const edited of [true, false])
  for (const fault of [
    'none',
    'revision',
    'identity',
    'both',
    'worker',
    'unassigned',
    'unknown',
  ] as const) {
    test(`checkpoint of an open writer, edited=${edited}, fault=${fault}`, async () => {
      const { recorder, namespace } = testRecorder();
      const sup = supervisorSink(recorder);
      const h = observedWriter({
        onRes: residencySink(recorder).sink,
        onTrace(e) {
          if (e.kind === 'checkpoint-ended') {
            if (fault === 'identity' || fault === 'both') e = { ...e, writer: null };
            if (fault === 'revision' || fault === 'both') e = { ...e, revision: 7 };
            if (fault === 'worker') e = { ...e, worker: null };
            if (fault === 'unassigned') e = { ...e, worker: null, writer: null };
            if (fault === 'unknown') e = { ...e, worker: 42, writer: null };
          }
          sup.sink(e);
        },
      });
      const first = await h.open(writerBook());
      if (!first.ok) throw Error('open');
      if (edited) {
        const generation = first.value.writerGeneration!;
        const command = editCommand({
          generation,
          requestId: 1,
          baseRevision: 1,
          cells: [['B2', 7]],
        });
        expect(await h.write(command, generation)).toMatchObject({
          ok: true,
          answer: { kind: 'committed' },
        });
      }
      const worker = h.exec.workers[0]!;
      worker.pressure = 'recycle-soon';
      await h.advance(200);
      expect(worker.state).toBe('ended');
      await h.settle(h.supervisor.close());
      await h.advance(100);
      const counters = h.supervisor.counters();
      expect(counters.supervisor.events.checkpointsDurable).toBe(1);
      const owner = ownerEvidence(counters, h.supervisor.records(), namespace);
      const report = reconcile(collect(recorder), { owner });
      expect(report.complete).toBe(fault === 'none');
      expect(report.findings.map((f) => f.code)).toEqual(
        fault === 'none' ? [] : ['checkpoint-mismatch']
      );
      expect(report.totals.writer.source).toBe('supervisor');
    });
  }
