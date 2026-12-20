// The writer records and their check (`writer-trace.ts`; task 8.2, work check `edit.retry`), on
// hand-built traces. Each finding has a fault case and a control that passes. The sink cases feed
// the proposed supervisor writer events through the generic supervisor sink.

import { describe, expect, test } from 'bun:test';

import { disclosureCount, exportRun, exportSpecs } from './declassify.ts';
import { collect, type Recorder } from './recorder.ts';
import { reconcile } from './reconcile.ts';
import { supervisorSink } from './sinks.ts';
import {
  writerHost,
  writerBook,
  editCommand,
  WRITER_KEY,
} from '../../packages/server/src/supervisor/__tests__/writer-host.ts';
import { SECRET, testRecorder } from './test-support.ts';
import { writerRecords, type WriterRecords } from './writer-trace.ts';

/** Request ids far from any revision, so a leak of one into a record shows. */
const KEY = (n: number) => SECRET.handoffBase + n;

function run(build: (w: WriterRecords, recorder: Recorder) => void) {
  const { recorder } = testRecorder();
  const w = writerRecords(recorder, 'harness');
  build(w, recorder);
  const trace = collect(recorder);
  const r = reconcile(trace);
  return { trace, r, codes: r.findings.map((f) => f.code), writer: r.totals.writer };
}

/** One accepted edit: its frame, then its receipt and history. */
function edit(w: WriterRecords, key: number, revision: number, history = 'added'): void {
  w.appended(null);
  w.answered({
    command: 'edit',
    answer: 'committed',
    outcome: 'accepted',
    revision,
    history,
    key: KEY(key),
  });
}
function step(w: WriterRecords, kind: 'undo' | 'redo', key: number, revision: number) {
  w.appended(null);
  w.answered({
    command: kind,
    answer: 'committed',
    outcome: 'accepted',
    revision,
    history: 'moved',
    key: KEY(key),
  });
}
function noOp(w: WriterRecords, kind: 'undo' | 'redo', key: number, revision: number) {
  w.appended(null);
  w.answered({
    command: kind,
    answer: 'committed',
    outcome: 'no-op',
    revision,
    history: 'cleared',
    key: KEY(key),
  });
}
const duplicate = (w: WriterRecords, key: number, revision: number) =>
  w.answered({
    command: 'edit',
    answer: 'duplicate',
    outcome: null,
    revision,
    history: null,
    key: KEY(key),
  });
const refused = (w: WriterRecords, revision: number) =>
  w.answered({
    command: 'edit',
    answer: 'refused',
    outcome: null,
    revision,
    history: null,
    key: null,
  });
const lose = (recorder: Recorder) =>
  recorder.record({
    author: 'residency',
    kind: 'residency-step',
    code: 'worker-lost',
    action: 9,
    value: 0,
  });

describe('a clean writer trace', () => {
  test('edits, retries, history, a save, a writer loss and its replay: one receipt each', () => {
    const { codes, writer, trace } = run((w, recorder) => {
      edit(w, 1, 2);
      edit(w, 2, 3);
      duplicate(w, 1, 2); // an exact retry of request 1
      refused(w, 3); // a changed retry of request 1: request-reused
      step(w, 'undo', 3, 4);
      noOp(w, 'redo', 4, 4); // a redo whose inverse no longer applied
      w.saved('saved', 4);
      lose(recorder);
      w.replayed('recover', 4);
      duplicate(w, 3, 4); // the undo retried after the recovery
      edit(w, 5, 5);
    });
    expect(codes).toEqual([]);
    expect(writer).toEqual({
      source: 'harness',
      accepted: 4,
      noOps: 1,
      duplicates: 2,
      refusals: 1,
      appends: 5,
      saved: 1,
      saveRefusals: 0,
      replays: 1,
      losses: 1,
    });
    // No request id reaches a record.
    for (const n of [1, 2, 3, 4, 5]) expect(JSON.stringify(trace)).not.toContain(String(KEY(n)));
  });

  test('a lost reply: the frame is durable, and the retry after the replay is its receipt', () => {
    const { codes, writer } = run((w, recorder) => {
      edit(w, 1, 2);
      w.appended(null); // request 2 reached the journal; its reply was lost
      lose(recorder);
      w.replayed('recover', 3);
      duplicate(w, 2, 3);
      edit(w, 3, 4);
    });
    expect(codes).toEqual([]);
    expect(writer).toMatchObject({ accepted: 2, duplicates: 1, appends: 3, replays: 1 });
  });
});

describe('each writer finding, with a control', () => {
  test('mutation-duplicated: a retry applied twice writes a second frame', () => {
    const fault = run((w) => {
      edit(w, 1, 2);
      w.appended(null); // the retry journaled again
      duplicate(w, 1, 2);
    });
    expect(fault.codes).toEqual(['mutation-duplicated']);
    const control = run((w) => {
      edit(w, 1, 2);
      duplicate(w, 1, 2);
    });
    expect(control.codes).toEqual([]);
  });

  test('mutation-duplicated: two frames before one answer, or a sequence that does not grow', () => {
    expect(
      run((w) => {
        w.appended(null);
        edit(w, 1, 2);
      }).codes
    ).toEqual(['mutation-duplicated']);
    expect(
      run((w) => {
        w.appended(5);
        w.answered({
          command: 'edit',
          answer: 'committed',
          outcome: 'accepted',
          revision: 2,
          history: 'added',
          key: KEY(1),
        });
        w.appended(5);
        w.answered({
          command: 'edit',
          answer: 'committed',
          outcome: 'accepted',
          revision: 3,
          history: 'added',
          key: KEY(2),
        });
      }).codes
    ).toEqual(['mutation-duplicated']);
  });

  test('receipt-unjournaled: a committed answer with no frame', () => {
    const fault = run((w) => {
      edit(w, 1, 2);
      w.answered({
        command: 'edit',
        answer: 'committed',
        outcome: 'accepted',
        revision: 3,
        history: 'added',
        key: KEY(2),
      });
    });
    expect(fault.codes).toEqual(['receipt-unjournaled']);
  });

  test('receipt-revision-gap: a skipped revision, a repeated one, and a refusal off the revision', () => {
    expect(run((w) => (edit(w, 1, 2), edit(w, 2, 4))).codes).toEqual(['receipt-revision-gap']);
    expect(run((w) => (edit(w, 1, 2), edit(w, 2, 2))).codes).toEqual(['receipt-revision-gap']);
    expect(run((w) => (edit(w, 1, 2), refused(w, 1))).codes).toEqual(['receipt-revision-gap']);
  });

  test('a save that altered edit history shows at the next edit; a save does not by itself', () => {
    const fault = run((w) => {
      edit(w, 1, 2);
      w.saved('saved', 2);
      edit(w, 2, 4); // the save advanced the revision
    });
    expect(fault.codes).toEqual(['receipt-revision-gap']);
    const control = run((w) => {
      edit(w, 1, 2);
      w.saved('saved', 2);
      w.saved('calculation-required', null);
      edit(w, 2, 3);
    });
    expect(control.codes).toEqual([]);
    expect(control.writer).toMatchObject({ saved: 1, saveRefusals: 1 });
  });

  test('save-revision-mismatch: a saved copy of another revision', () => {
    expect(run((w) => (edit(w, 1, 2), w.saved('saved', 1))).codes).toEqual([
      'save-revision-mismatch',
    ]);
  });

  test('duplicate-unlinked: a duplicate of no known receipt that claims no frame', () => {
    expect(run((w) => (edit(w, 1, 2), duplicate(w, 9, 7))).codes).toEqual(['duplicate-unlinked']);
  });

  test('history-mismatch: a wrong effect, a missing record and a record of another answer', () => {
    expect(run((w) => edit(w, 1, 2, 'moved')).codes).toEqual(['history-mismatch']);
    expect(
      run((w) => {
        w.appended(null);
        w.answered({
          command: 'edit',
          answer: 'committed',
          outcome: 'no-op',
          revision: 1,
          history: 'cleared',
          key: KEY(1),
        });
      }).codes
    ).toEqual(['history-mismatch']);
    const missing = run((w, recorder) => {
      w.appended(null);
      // A committed answer whose history record the recorder refused.
      w.answered({
        command: 'edit',
        answer: 'committed',
        outcome: 'accepted',
        revision: 2,
        history: 'sideways',
        key: KEY(1),
      });
      edit(w, 2, 3);
      void recorder;
    });
    expect(missing.codes).toContain('history-mismatch');
    expect(missing.codes).toContain('records-refused');
    const stray = run((w, recorder) => {
      edit(w, 1, 2);
      recorder.record({ author: 'harness', kind: 'edit-history', code: 'edit-added', causes: [0] });
    });
    expect(stray.codes).toEqual(['history-mismatch']);
  });

  test('replay-mismatch: a replay one revision short; a replay of an unanswered frame passes', () => {
    const fault = run((w, recorder) => {
      edit(w, 1, 2);
      edit(w, 2, 3);
      lose(recorder);
      w.replayed('recover', 2);
    });
    expect(fault.codes).toEqual(['replay-mismatch']);
    const restore = run((w) => {
      edit(w, 1, 2);
      w.replayed('restore', 2);
      edit(w, 2, 3);
    });
    expect(restore.codes).toEqual([]);
  });

  test('loss-unrecovered: an answer after a writer loss with no replay', () => {
    const fault = run((w, recorder) => {
      edit(w, 1, 2);
      lose(recorder);
      edit(w, 2, 3);
    });
    expect(fault.codes).toEqual(['loss-unrecovered']);
  });

  test('append-unanswered: a frame that no answer claimed by the end', () => {
    expect(run((w) => (edit(w, 1, 2), w.appended(null))).codes).toEqual(['append-unanswered']);
  });

  test('writer-source-mismatch: records of two authors in one trace', () => {
    const { recorder } = testRecorder();
    edit(writerRecords(recorder, 'harness'), 1, 2);
    edit(writerRecords(recorder, 'supervisor'), 2, 3);
    const codes = reconcile(collect(recorder)).findings.map((f) => f.code);
    expect(codes.filter((c) => c === 'writer-source-mismatch').length).toBe(3);
  });
});

describe('the supervisor writer events through the generic sink', () => {
  const answered = (extra: Record<string, unknown>) => ({
    kind: 'writer-answered',
    atMs: 1,
    worker: SECRET.workers[0],
    op: 3,
    writer: 1,
    action: 1,
    origin: 1,
    job: 1,
    command: 'edit',
    answer: 'committed',
    outcome: 'accepted',
    revision: 2,
    history: 'added',
    code: 'none',
    ...extra,
  });

  test('a session of events gives supervisor writer records and a clean check', async () => {
    const { recorder } = testRecorder();
    const sink = supervisorSink(recorder);
    const h = writerHost();
    const entry = await h.open(writerBook());
    if (!entry.ok) throw new Error('open');
    const generation = entry.value.writerGeneration!;
    const write = (requestId: number, baseRevision: number, value: number) =>
      h.write(
        editCommand({ requestId, baseRevision, generation, cells: [['B2', value]] }),
        generation
      );
    for (const result of [
      await write(1, 1, 3),
      await write(2, 2, 4),
      await write(1, 1, 3),
      await write(1, 1, 8),
    ])
      expect(result.ok).toBe(true);
    const save = async (maxOutputBytes: number) =>
      h.settle(
        h.supervisor.save({
          ...WRITER_KEY,
          request: h.nextRequest(),
          revision: 3,
          generation,
          kind: 'plain',
          unattended: false,
          maxOutputBytes,
          signal: new AbortController().signal,
          checkExecution: () => true,
          checkPublication: () => true,
          checkDelivery: () => true,
        })
      );
    const saved = await save(4096);
    if (!saved.ok) throw new Error('save');
    const reader = saved.delivery.chunks[Symbol.asyncIterator]();
    while (!(await h.settle(reader.next())).done) {
      /* Drain this bounded synthetic copy. */
    }
    expect(await save(16)).toMatchObject({ ok: false });
    h.exec.workers.at(-1)!.crash();
    await h.advance(200);
    expect(await h.open()).toMatchObject({ ok: true });
    await h.settle(h.supervisor.close());
    const events = h.events.map((e) => ({ ...e, requestId: KEY(2), text: SECRET.text }));
    for (const e of events) sink.sink(e);
    expect(sink.stats()).toEqual({ events: events.length, unreadable: 0, overflow: 0 });
    const trace = collect(recorder);
    const r = reconcile(trace);
    expect(r.findings).toEqual([]);
    expect(r.totals.writer).toEqual({
      source: 'supervisor',
      accepted: 2,
      noOps: 0,
      duplicates: 1,
      refusals: 1,
      appends: 2,
      saved: 1,
      saveRefusals: 1,
      replays: 1,
      losses: 1,
    });
    const out = exportRun(exportSpecs(4), {
      reconciliation: r,
      loss: trace.loss,
      isolation: null,
      supervisor: null,
      sinks: sink.stats(),
    });
    if (!out.ok) throw new Error(out.reason);
    expect(JSON.parse(out.json).totals.writer).toEqual(r.totals.writer);
    const secrets = { strings: [SECRET.text], numbers: [KEY(2), SECRET.workers[0]!] };
    expect(disclosureCount(out.json, secrets)).toBe(0);
    expect(disclosureCount(JSON.stringify(trace), secrets)).toBe(0);
  });

  test('an event of a writer kind that it cannot read is unreadable, never a record', () => {
    const { recorder } = testRecorder();
    const sink = supervisorSink(recorder);
    for (const e of [
      answered({ answer: 'maybe' }),
      answered({ revision: -1 }),
      answered({ history: 7 }),
      { kind: 'journal-appended', sequence: 'one' },
      { kind: 'save-ended', outcome: 3, revision: 1 },
      { kind: 'writer-replayed', mode: 'new', revision: 2 },
    ])
      sink.sink(e);
    expect(sink.stats()).toEqual({ events: 0, unreadable: 6, overflow: 0 });
    const trace = collect(recorder);
    expect(trace.events.filter((e) => e.kind !== 'refuse')).toEqual([]);
  });
});

test('two durable frames with the same receipt key are a repeated mutation', () => {
  const fault = run((w) => {
    edit(w, 1, 2);
    edit(w, 1, 3);
  });
  expect(fault.codes).toContain('mutation-duplicated');
});
test('a new key cannot claim an existing revision as a retry', () => {
  const fault = run((w) => {
    edit(w, 1, 2);
    duplicate(w, 2, 2);
  });
  expect(fault.codes).toEqual(['duplicate-unlinked']);
});
test('a recovered revision cannot lag the subsequent proof of an unanswered append', () => {
  const fault = run((w, rec) => {
    edit(w, 1, 2);
    w.appended(null);
    lose(rec);
    w.replayed('recover', 2);
    duplicate(w, 2, 3);
  });
  expect(fault.codes).toContain('receipt-revision-gap');
});
