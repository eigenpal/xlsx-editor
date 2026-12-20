// A history entry can move without changing the workbook. Use the wire
// contract as an independent check before replaying the recorded steps.
import { expect, test } from 'bun:test';
import { changeAgrees } from '../../packages/server/src/workbook-wire/write.ts';
import {
  editCommand,
  undoCommand,
  redoCommand,
  writerBook,
} from '../../packages/server/src/supervisor/__tests__/writer-host.ts';
import { observedWriter } from './observed-writer.ts';
import { testRecorder } from './test-support.ts';
import { supervisorSink } from './sinks.ts';
import { writerRecords } from './writer-trace.ts';
import { reconcile } from './reconcile.ts';
import { collect } from './recorder.ts';

for (const fault of [false, true])
  test(`history moves without advancing the revision, repeated undo=${fault}`, async () => {
    const h = observedWriter();
    const result = await h.open(writerBook());
    if (!result.ok) throw Error('open');
    const generation = result.value.writerGeneration!;
    const replies = [
      await h.write(
        editCommand({ generation, requestId: 1, baseRevision: 1, cells: [['B2', 7]] }),
        generation
      ),
      await h.write(undoCommand({ generation, requestId: 2, baseRevision: 2 }), generation),
      await h.write(redoCommand({ generation, requestId: 3, baseRevision: 3 }), generation),
    ];
    await h.settle(h.supervisor.close());
    await h.advance(100);
    const witness = testRecorder().recorder;
    const w = writerRecords(witness, 'harness');
    for (const reply of replies) {
      if (!reply.ok || reply.answer.kind !== 'committed') throw Error('command');
      const { receipt, change } = reply.answer;
      const move = receipt.kind !== 'edit';
      const command = move && fault ? 'undo' : receipt.kind;
      const outcome = move ? 'no-op' : 'accepted';
      expect(
        changeAgrees(
          { ...receipt, kind: command, baseRevision: move ? 2 : 1, revision: 2, outcome },
          move
            ? {
                parts: 0,
                cells: 0,
                rows: 0,
                effects: 0,
                wholeWorkbook: false,
                history: 'moved',
                stepRefused: null,
              }
            : change
        )
      ).toBe(true);
      w.appended(receipt.requestId);
      w.answered({
        command,
        key: receipt.requestId,
        revision: 2,
        outcome,
        history: change.history,
        answer: 'committed',
      });
    }
    const direct = testRecorder().recorder;
    const sup = supervisorSink(direct);
    for (const e of h.events) {
      sup.sink(
        (e.kind === 'writer-answered' || e.kind === 'journal-appended') && e.command !== 'edit'
          ? { ...e, command: fault ? 'undo' : e.command, revision: 2, outcome: 'no-op' }
          : e
      );
    }
    // The independent harness checks only the shape of the history effect.
    // The supervisor must also prove a matching entry at the top of the stack.
    expect(reconcile(collect(witness)).findings).toEqual([]);
    const found = reconcile(collect(direct)).findings;
    expect(found.map((f) => f.code)).toEqual(fault ? ['history-mismatch'] : []);
  });
