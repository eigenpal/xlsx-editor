// The writer records of a trusted synthetic session (task 8.2; work check `edit.retry`): the real
// supervisor of the writer host with the production writer handlers over the fake executor, the
// access facade and the test authority. Synthetic workbook only: sheet `S` with A1 = 1, B2 = 2.
//
// The session runs once and leaves a tape: the supervisor events and the result of each step. The
// clean trace and each fault trace are built from that tape through the trusted bridge
// (`writerHarness`). A fault changes the tape only, as a bounded test double of the event stream:
// a second journal sync for a retry (a retry applied twice), a lost sync, a lost recovery
// open and a recovery that ends one revision short. The cell values that the session reads back
// are the independent answer: each edit applied exactly once.

import { observedWriter } from './observed-writer.ts';
import { describe, expect, test } from 'bun:test';

import { fixture } from '../../packages/server/src/authority/__tests__/support.ts';
import type { DocumentOperation } from '../../packages/server/src/authority/types.ts';
import {
  AREA_ALL,
  cellsOf,
  editCommand,
  input,
  redoCommand,
  undoCommand,
  writerBook,
} from '../../packages/server/src/supervisor/__tests__/writer-host.ts';
import { attachWorkbookEdits } from '../../packages/server/src/workbook-access/supervised-edits.ts';
import type { FindingCode } from './catalog.ts';
import { disclosureCount, exportRun, exportSpecs } from './declassify.ts';
import { collect } from './recorder.ts';
import { reconcile } from './reconcile.ts';
import { supervisorSink } from './sinks.ts';
import { testRecorder } from './test-support.ts';
import { writerHarness } from './writer-trace.ts';

const OPS: readonly DocumentOperation[] = ['workbook.read', 'workbook.edit', 'output.deliver'];

/** The findings of the writer check. Other checks of the reconciliation are reported apart. */
const WRITER_FINDINGS: readonly FindingCode[] = [
  'receipt-revision-gap',
  'receipt-unjournaled',
  'mutation-duplicated',
  'append-unanswered',
  'duplicate-unlinked',
  'history-mismatch',
  'save-revision-mismatch',
  'replay-mismatch',
  'loss-unrecovered',
  'writer-source-mismatch',
];

interface Step {
  readonly name: string;
  readonly kind: 'write' | 'save';
  readonly events: readonly unknown[];
  readonly result: unknown;
}

/** Runs the session once. Gives the tape, the cells read back and the private values to hide. */
async function session() {
  const h = observedWriter();
  const f = fixture();
  const access = attachWorkbookEdits(f.authority, h.supervisor);
  const token = f.grant(f.a, { operations: [...OPS] });
  const opened = await h.settle(
    access.open({
      token,
      tenant: f.a.tenant,
      principal: 'user-1',
      document: f.a.document,
      upload: input(writerBook()),
    })
  );
  if (!opened.ok) throw new Error(`open: ${opened.failure}`);
  const { handle } = opened.value;
  const generation = handle.generation;
  const tape: Step[] = [];
  let seen = 0;
  const take = (name: string, kind: Step['kind'], result: unknown) => {
    tape.push({ name, kind, events: h.observations.slice(seen), result });
    seen = h.observations.length;
  };
  const write = async (name: string, bytes: Uint8Array) => {
    const r = await h.settle(access.write(handle, token, bytes));
    take(name, 'write', r);
    return r;
  };
  const edit = (id: number, base: number, value: number) =>
    editCommand({ generation, requestId: id, baseRevision: base, cells: [['B2', value]] });
  const answer = (r: unknown) => {
    const v = r as { ok: boolean; value?: { answer: { kind: string; code?: string } } };
    if (!v.ok || v.value === undefined) throw new Error('write failed');
    const a = v.value.answer;
    return a.kind === 'refused' ? a.code : a.kind;
  };

  expect(answer(await write('edit 1', edit(1, 1, 11)))).toBe('committed');
  expect(answer(await write('edit 2', edit(2, 2, 12)))).toBe('committed');
  expect(answer(await write('exact retry 1', edit(1, 1, 11)))).toBe('duplicate');
  expect(answer(await write('changed retry 1', edit(1, 1, 99)))).toBe('request-reused');
  expect(
    answer(await write('undo', undoCommand({ generation, requestId: 3, baseRevision: 3 })))
  ).toBe('committed');
  expect(
    answer(await write('redo', redoCommand({ generation, requestId: 4, baseRevision: 4 })))
  ).toBe('committed');
  const saved = await h.settle(
    access.save(handle, token, {
      kind: 'plain',
      unattended: false,
      revision: 5,
      maxOutputBytes: 4096,
      signal: new AbortController().signal,
    })
  );
  if (!saved.ok) throw new Error(`save: ${saved.failure}`);
  // Deliver the whole copy, so the slot is released before the next edit.
  const it = saved.value.chunks[Symbol.asyncIterator]();
  for (;;) if ((await h.settle(it.next())).done) break;
  take('save', 'save', saved);
  expect(answer(await write('edit 5', edit(5, 5, 13)))).toBe('committed');
  // A writer loss: the worker crashes, and the next write recovers it from the journal.
  h.exec.workers.at(-1)!.crash();
  await h.advance(200);
  expect(answer(await write('retry 5 after loss', edit(5, 5, 13)))).toBe('duplicate');
  expect(answer(await write('edit 6', edit(6, 6, 14)))).toBe('committed');
  const page = await h.settle(
    access.read(handle, token, {
      revision: 7,
      generation: 0,
      sheet: 0,
      area: AREA_ALL,
      maxCells: 32,
      after: null,
    })
  );
  if (!page.ok) throw new Error(`read: ${page.failure}`);
  const losses = h.supervisor.counters().residency.workerLosses;
  await h.settle(access.close(handle));
  await h.settle(h.supervisor.close());
  take('close', 'write', null);
  return { tape, cells: cellsOf(page.value.page), losses, secrets: { generation, token, f } };
}

/** The trace of a tape through the trusted bridge, and its reconciliation. */
function traceOf(tape: readonly Step[]) {
  const { recorder } = testRecorder();
  const events: unknown[] = [];
  const sink = supervisorSink(recorder);
  const harness = writerHarness(recorder, events, sink.sink);
  for (const step of tape) {
    events.push(...step.events);
    if (step.result === null) harness.flush();
    else if (step.kind === 'save') harness.save(step.result);
    else harness.write(step.result);
  }
  const trace = collect(recorder);
  const r = reconcile(trace);
  const codes = r.findings.map((x) => x.code);
  return {
    trace,
    r,
    sink,
    harness,
    writerCodes: codes.filter((c) => WRITER_FINDINGS.includes(c)),
    otherCodes: codes.filter((c) => !WRITER_FINDINGS.includes(c)),
  };
}

const isJournalSync = (e: unknown) => {
  const x = e as { kind?: string; command?: string; end?: string };
  return x.kind === 'test-journal-synced';
};
const isRecoverOpen = (e: unknown) => {
  const x = e as { kind?: string; mode?: string };
  return x.kind === 'workbook-opened' && x.mode === 'recover';
};

/** The tape with the step `name` changed by `change`. */
function changed(tape: readonly Step[], name: string, change: (s: Step) => Step): Step[] {
  let found = false;
  const out = tape.map((s) => {
    if (s.name !== name) return s;
    found = true;
    return change(s);
  });
  if (!found) throw new Error(`no step ${name}`);
  return out;
}

const ran = session();

describe('a trusted writer session through the bridge', () => {
  test('each edit applies once: the cells, the receipts and the frames agree', async () => {
    const { tape, cells, losses } = await ran;
    // The independent answer: B2 holds the last edit, and nothing else changed.
    expect(cells).toEqual({ A1: 1, B2: 14 });
    expect(losses).toBe(1);
    const t = traceOf(tape);
    expect(t.writerCodes).toEqual([]);
    expect(t.r.totals.writer).toEqual({
      source: 'harness',
      // Edits 1, 2, 5 and 6, the undo and the redo.
      accepted: 6,
      noOps: 0,
      // The exact retry of request 1, and request 5 after the loss.
      duplicates: 2,
      refusals: 1,
      appends: 6,
      saved: 1,
      saveRefusals: 0,
      replays: 1,
      losses: 1,
    });
    expect(t.sink.stats().unreadable).toBe(0);
    expect(t.harness.stats()).toEqual({ results: tape.length - 1, unreadable: 0 });
  });

  test('the export carries the writer totals and no private value', async () => {
    const { tape, secrets } = await ran;
    const t = traceOf(tape);
    const out = exportRun(exportSpecs(8), {
      reconciliation: t.r,
      loss: t.trace.loss,
      isolation: null,
      supervisor: null,
      sinks: t.sink.stats(),
    });
    if (!out.ok) throw new Error(out.reason);
    expect(JSON.parse(out.json).totals.writer).toEqual(t.r.totals.writer);
    const hidden = {
      strings: [
        secrets.generation,
        secrets.token,
        secrets.f.a.document,
        secrets.f.a.tenant,
        'user-1',
      ],
    };
    expect(disclosureCount(out.json, hidden)).toBe(0);
    expect(disclosureCount(JSON.stringify(t.trace), hidden)).toBe(0);
  });

  test('fault: a retry applied twice shows as a duplicated mutation', async () => {
    const { tape } = await ran;
    const synced = tape.find((s) => s.name === 'edit 1')!.events.find(isJournalSync);
    const fault = changed(tape, 'exact retry 1', (s) => ({ ...s, events: [...s.events, synced] }));
    // This fault adds one sync. Keep the remaining frame sequence increasing.
    let sequence = 1;
    const numbered = fault.map((step) => ({
      ...step,
      events: step.events.map((e) =>
        isJournalSync(e) ? { ...(e as object), sequence: sequence++ } : e
      ),
    }));
    expect(traceOf(numbered).writerCodes).toEqual(['mutation-duplicated']);
  });

  test('fault: a committed edit without its durable sync is unjournaled', async () => {
    const { tape } = await ran;
    const fault = changed(tape, 'edit 2', (s) => ({
      ...s,
      events: s.events.filter((e) => !isJournalSync(e)),
    }));
    expect(traceOf(fault).writerCodes).toEqual(['receipt-unjournaled']);
  });

  test('fault: an answer after the loss with no recovery open is unrecovered', async () => {
    const { tape } = await ran;
    const fault = changed(tape, 'retry 5 after loss', (s) => ({
      ...s,
      events: s.events.filter((e) => !isRecoverOpen(e)),
    }));
    expect(traceOf(fault).writerCodes).toEqual(['loss-unrecovered']);
  });

  test('fault: a recovery that ends one revision short is a replay mismatch', async () => {
    const { tape } = await ran;
    const fault = changed(tape, 'retry 5 after loss', (s) => {
      const r = s.result as { value: { summary: { revision: number } } };
      return {
        ...s,
        result: {
          ...r,
          value: {
            ...r.value,
            summary: { ...r.value.summary, revision: r.value.summary.revision - 1 },
          },
        },
      };
    });
    expect(traceOf(fault).writerCodes).toEqual(['replay-mismatch']);
  });

  test('the recorder of the session is bounded and the other checks are named', async () => {
    const { tape } = await ran;
    const t = traceOf(tape);
    expect(t.trace.loss.events).toBe(0);
    // The supervisor checks of the same trace, reported apart from the writer checks.
    expect(t.otherCodes).toEqual([]);
  });
});
