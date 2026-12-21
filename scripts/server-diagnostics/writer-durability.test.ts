// The edit.retry work check for server-workbook-calculation 8.2. The test store observes
// successful journal syncs independently of worker confirmation and supervisor events.
// B2 is a numeric x:c (CT_Cell) with a direct x:v (ST_Xstring), ECMA-376 Part 1,
// 18.3.1.4 and 18.3.1.96.
import { observedWriter, type SyncedCommand, type WriterHost } from './observed-writer.ts';
import { describe, expect, test } from 'bun:test';
import {
  cellsOf,
  editCommand,
  undoCommand,
  writerBook,
} from '../../packages/server/src/supervisor/__tests__/writer-host.ts';
import { decodeCommand } from '../../packages/server/src/workbook-command/decode.ts';
import {
  openWorkbookSnapshot,
  captureSnapshot,
} from '../../packages/server/src/workbook-source/snapshot.ts';
import { snapshotCellSource } from '../../packages/server/src/workbook-source/sheet-reader.ts';
import { collect } from './recorder.ts';
import { reconcile } from './reconcile.ts';
import { testRecorder } from './test-support.ts';
import { writerHarness, writerRecords } from './writer-trace.ts';
import { supervisorSink } from './sinks.ts';

const frames = (h: WriterHost) =>
  h.observations.filter((e): e is SyncedCommand => e.kind === 'test-journal-synced');

async function opened() {
  const h = observedWriter();
  const result = await h.open(writerBook());
  if (!result.ok || !result.value.writerGeneration) throw new Error('writer open failed');
  const generation = result.value.writerGeneration;
  const edit = (requestId: number, baseRevision: number, value: number) =>
    editCommand({ generation, requestId, baseRevision, cells: [['B2', value]] });
  return { h, generation, edit };
}

describe('command durability in the test store', () => {
  for (const lose of ['before confirm', 'after confirm'] as const) {
    for (const value of [11, 7]) {
      const noOp = value === 7;
      test(`loss ${lose} after ${noOp ? 'a no-op' : 'an edit'}`, async () => {
        const { h, generation, edit } = await opened();
        const revision = noOp ? 2 : 3;
        const { recorder } = testRecorder();
        const harness = writerHarness(recorder, h.observations, supervisorSink(recorder).sink);
        const write = async (input: Uint8Array) => {
          const result = await h.write(input, generation);
          harness.write(result);
          return result;
        };
        const bytes = edit(2, 2, value);
        const first = await write(edit(1, 1, 7));
        expect(first).toMatchObject({ ok: true, answer: { kind: 'committed' } });
        expect(frames(h)).toMatchObject([{ requestId: 1, revision: 2 }]);
        const worker = h.exec.workers[0]!;
        if (lose === 'before confirm') {
          const sync = h.store.sync.bind(h.store);
          h.store.sync = async () => {
            await sync();
            h.store.sync = sync;
            worker.crash();
          };
          expect(await write(bytes)).toMatchObject({
            ok: false,
            reason: 'uncertain',
          });
        } else {
          expect(await write(bytes)).toMatchObject({
            ok: true,
            answer: { kind: 'committed' },
          });
          worker.crash();
          await h.advance(100);
        }
        const durable = frames(h);
        expect(durable).toMatchObject([
          { requestId: 1, revision: 2 },
          { requestId: 2, revision },
        ]);
        expect(durable[1]!.sequence).toBe(durable[0]!.sequence + 1);
        expect(await h.open()).toMatchObject({ ok: true, value: { mode: 'recover' } });
        expect(await write(bytes)).toMatchObject({
          ok: true,
          answer: { kind: 'duplicate', receipt: { revision, requestId: 2 } },
        });
        expect(cellsOf((await h.view(revision)).page)).toEqual({ A1: 1, B2: value });
        await h.settle(h.supervisor.close());
        expect(frames(h)).toEqual(durable);
        expect(
          h.events.filter(
            (e) => e.kind === 'operation-ended' && e.command === 'confirm' && e.end === 'completed'
          )
        ).toHaveLength(lose === 'before confirm' ? 1 : 2);
        harness.flush();
        const result = reconcile(collect(recorder));
        expect(result.findings).toEqual([]);
        expect(result.totals.writer).toMatchObject({
          source: 'harness',
          appends: 2,
          duplicates: 1,
          replays: 1,
          losses: 1,
        });
      });
    }
  }

  test('eviction and restoration copy earlier commands without recording a fresh append', async () => {
    const { h, generation, edit } = await opened();
    const bytes = edit(1, 1, 7);
    expect(await h.write(bytes, generation)).toMatchObject({
      ok: true,
      answer: { kind: 'committed' },
    });
    const before = frames(h);
    expect(before).toHaveLength(1);
    h.exec.workers[0]!.pressure = 'recycle-soon';
    await h.advance(200);
    expect(await h.open()).toMatchObject({ ok: true, value: { mode: 'restore' } });
    expect(await h.write(bytes, generation)).toMatchObject({
      ok: true,
      answer: { kind: 'duplicate' },
    });
    expect(frames(h)).toEqual(before);
    expect(await h.write(edit(2, 2, 11), generation)).toMatchObject({
      ok: true,
      answer: { kind: 'committed' },
    });
    await h.settle(h.supervisor.close());
    expect(frames(h)).toMatchObject([
      { requestId: 1, revision: 2 },
      { requestId: 2, revision: 3 },
    ]);
  });

  test('a failed sync never appears as a durable command on a later sync', async () => {
    const { h, generation, edit } = await opened();
    h.store.failNextSync = true;
    const bytes = edit(1, 1, 7);
    expect(await h.write(bytes, generation)).toMatchObject({ ok: false, reason: 'uncertain' });
    expect(frames(h)).toEqual([]);
    expect(await h.open()).toMatchObject({ ok: true, value: { mode: 'recover' } });
    expect(frames(h)).toEqual([]);
    expect(await h.write(bytes, generation)).toMatchObject({
      ok: true,
      answer: { kind: 'committed' },
    });
    await h.settle(h.supervisor.close());
    expect(frames(h)).toMatchObject([{ requestId: 1, revision: 2 }]);
  });
});

// An identical setCellValue can hide a second application. A second undo changes B2 again.
// Deliberately omit the receipt lookup on the second call in the fault store only.
function replayUndo(fault: boolean) {
  const opened = openWorkbookSnapshot(writerBook());
  if (!opened.ok) throw new Error('test store open failed');
  const store = opened.store;
  const start = store.revision;
  const revision = () => 1 + store.revision - start;
  const { recorder } = testRecorder();
  const w = writerRecords(recorder, 'harness');
  const generation = 'a'.repeat(32);
  const bytes = undoCommand({ generation, requestId: 3, baseRevision: 3 });
  const apply = (raw: Uint8Array) => {
    const decoded = decodeCommand(raw);
    if (!decoded.ok) throw new Error('test command refused');
    const { requestId: key, command } = decoded.envelope;
    if (command.kind === 'redo') throw new Error('unexpected command');
    const result = command.kind === 'edit' ? store.transact(command.ops) : store.undo();
    expect(result.ok).toBe(true);
    w.appended(revision() - 1);
    w.answered({
      answer: 'committed',
      command: command.kind,
      key,
      revision: revision(),
      outcome: 'accepted',
      history: command.kind === 'edit' ? 'added' : 'moved',
    });
  };
  apply(editCommand({ generation, requestId: 1, baseRevision: 1, cells: [['B2', 7]] }));
  apply(editCommand({ generation, requestId: 2, baseRevision: 2, cells: [['B2', 11]] }));
  apply(bytes);
  if (fault) apply(bytes);
  else
    w.answered({
      answer: 'duplicate',
      command: 'undo',
      key: 3,
      revision: revision(),
      outcome: null,
      history: null,
    });
  const captured = captureSnapshot(store);
  if (!captured.ok) throw new Error('test store read failed');
  const b2 = snapshotCellSource(captured.snapshot)?.cell('S', 1, 1);
  const checked = reconcile(collect(recorder));
  return { b2, revision: revision(), findings: checked.findings.map((f) => f.code) };
}

test('edit.retry catches an actual second application of the same undo in a test store', () => {
  expect(replayUndo(false)).toEqual({
    b2: { kind: 'number', value: 7 },
    revision: 4,
    findings: [],
  });
  const fault = replayUndo(true);
  expect(fault).toMatchObject({ b2: { kind: 'number', value: 2 }, revision: 5 });
  expect(fault.findings).toContain('mutation-duplicated');
});
