// The supervisor writer events end to end (task 8.2; work check `edit.retry`): the real
// supervisor of the writer host with the production writer handlers over the fake executor, the
// access facade and the test authority. Synthetic workbook only: sheet `S` with A1 = 1, B2 = 2.
//
// One session: edits, an exact and a changed retry, an undo and a redo, a saved copy delivered
// whole, a save refused by its bound, an edit, a worker crash, the retry after the recovery, and
// a last edit. Its supervisor events go through the generic sink. The trace is checked three
// ways: by the writer check, against the owner counters (`ownerEvidence`), and against the trace
// that the trusted bridge derives from the results alone. The cells read back are the
// independent answer. The same session then runs with an observer that throws and with one that
// calls back into the supervisor: every answer, the cells and the cleanup stay the same.

import { observedWriter, type WriterHost } from './observed-writer.ts';
import { describe, expect, test } from 'bun:test';

import { fixture } from '../../packages/server/src/authority/__tests__/support.ts';
import type { DocumentOperation } from '../../packages/server/src/authority/types.ts';
import {
  AREA_ALL,
  WRITER_KEY,
  cellsOf,
  editCommand,
  input,
  redoCommand,
  undoCommand,
  writerBook,
} from '../../packages/server/src/supervisor/__tests__/writer-host.ts';
import type { SupervisorEvent } from '../../packages/server/src/supervisor/telemetry.ts';
import { attachWorkbookEdits } from '../../packages/server/src/workbook-access/supervised-edits.ts';
import type { FindingCode } from './catalog.ts';
import { disclosureCount, exportRun, exportSpecs } from './declassify.ts';
import { ownerEvidence } from './owner.ts';
import { collect } from './recorder.ts';
import { reconcile } from './reconcile.ts';
import { supervisorSink } from './sinks.ts';
import { testRecorder } from './test-support.ts';
import { WRITER_EVENTS, WRITER_KINDS, writerHarness } from './writer-trace.ts';

const OPS: readonly DocumentOperation[] = ['workbook.read', 'workbook.edit', 'output.deliver'];

/** The fields of each writer event: nothing else may leave the supervisor. */
const FIELDS: Readonly<Record<string, readonly string[]>> = {
  'writer-attempt': ['kind', 'atMs', 'worker', 'writer', 'action'],
  'writer-stopped': ['kind', 'atMs', 'job', 'writer', 'action', 'reason'],
  'delivery-ended': ['kind', 'atMs', 'action', 'writer', 'outcome', 'bytes', 'released'],
  'journal-appended': [
    'action',
    'job',
    'writer',
    'origin',
    'command',
    'outcome',
    'history',
    'kind',
    'atMs',
    'worker',
    'revision',
    'sequence',
    'bytes',
  ],
  'writer-answered': [
    'action',
    'job',
    'writer',
    'origin',
    'kind',
    'atMs',
    'worker',
    'command',
    'answer',
    'outcome',
    'revision',
    'history',
    'code',
  ],
  'save-ended': ['action', 'writer', 'kind', 'atMs', 'outcome', 'revision', 'bytes', 'caches'],
  'writer-replayed': ['writer', 'kind', 'atMs', 'worker', 'mode', 'revision', 'commands'],
};

type Observer = (event: SupervisorEvent, h: WriterHost) => void;

interface Step {
  readonly kind: 'write' | 'save';
  readonly events: readonly unknown[];
  readonly result: unknown;
}

/**
 * Runs the session. `observe` sees each supervisor event synchronously inside the telemetry sink,
 * after the host stored it. Every answer of the session is checked here, whatever it does.
 */
async function session(observe?: Observer) {
  const h = observedWriter();
  if (observe !== undefined) {
    // The host's sink pushes each event into this array: observe right after the push.
    const push = h.events.push.bind(h.events);
    h.events.push = (...items: SupervisorEvent[]) => {
      const n = push(...items);
      for (const e of items) observe(e, h);
      return n;
    };
  }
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
  const take = (kind: Step['kind'], result: unknown) => {
    tape.push({ kind, events: h.observations.slice(seen), result });
    seen = h.observations.length;
  };
  const write = async (bytes: Uint8Array) => {
    const r = await h.settle(access.write(handle, token, bytes));
    take('write', r);
    if (!r.ok) throw new Error(`write: ${r.failure}`);
    const a = r.value.answer;
    return a.kind === 'refused' ? a.code : a.kind;
  };
  const edit = (id: number, base: number, value: number) =>
    editCommand({ generation, requestId: id, baseRevision: base, cells: [['B2', value]] });
  const save = async (revision: number, maxOutputBytes: number) => {
    const r = await h.settle(
      access.save(handle, token, {
        kind: 'plain',
        unattended: false,
        revision,
        maxOutputBytes,
        signal: new AbortController().signal,
      })
    );
    if (r.ok) {
      const it = r.value.chunks[Symbol.asyncIterator]();
      for (;;) if ((await h.settle(it.next())).done) break;
    }
    take('save', r);
    return r;
  };

  expect(await write(edit(1, 1, 11))).toBe('committed');
  expect(await write(edit(2, 2, 12))).toBe('committed');
  expect(await write(edit(1, 1, 11))).toBe('duplicate');
  expect(await write(edit(1, 1, 99))).toBe('request-reused');
  expect(await write(undoCommand({ generation, requestId: 3, baseRevision: 3 }))).toBe('committed');
  expect(await write(redoCommand({ generation, requestId: 4, baseRevision: 4 }))).toBe('committed');
  const saved = await save(5, 4096);
  expect(saved).toMatchObject({ ok: true, value: { status: { revision: 5 } } });
  // A bound below the file: the worker refuses the copy with its fixed header.
  expect(await save(5, 16)).toMatchObject({ ok: false });
  expect(await write(edit(5, 5, 13))).toBe('committed');
  h.exec.workers.at(-1)!.crash();
  await h.advance(200);
  expect(await write(edit(5, 5, 13))).toBe('duplicate');
  expect(await write(edit(6, 6, 14))).toBe('committed');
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
  await h.settle(access.close(handle));
  await h.settle(h.supervisor.close());
  take('write', null);
  const counters = h.supervisor.counters();
  return {
    h,
    tape,
    cells: cellsOf(page.value.page),
    counters,
    decisions: f.authority.counters().activeDecisions,
    hidden: {
      strings: [generation, token, f.a.document, f.a.tenant, 'user-1'],
    },
  };
}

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

/**
 * The owner evidence of a session with the writer counts only for the counted records. The writer
 * host connects no residency sink, so its residency steps are not in the trace; the other owner
 * fields (undelivered events, workers, residents, job records) stay.
 */
function writerOwner(
  s: Awaited<ReturnType<typeof session>>,
  namespace: Parameters<typeof ownerEvidence>[2]
) {
  const owner = ownerEvidence(s.counters, s.h.supervisor.records(), namespace);
  return { ...owner, counts: owner.counts.filter((c) => WRITER_KINDS.includes(c.kind)) };
}

/** The supervisor trace of a session: every event through the generic sink, with the owner. */
function supervisorTrace(s: Awaited<ReturnType<typeof session>>) {
  const { recorder, namespace } = testRecorder();
  const sink = supervisorSink(recorder);
  for (const e of s.h.events) sink.sink(e);
  const owner = writerOwner(s, namespace);
  const trace = collect(recorder);
  return { trace, sink, r: reconcile(trace, { owner }) };
}

/** The trace that the trusted bridge derives from the results, without the writer events. */
function harnessTrace(tape: readonly Step[]) {
  const { recorder } = testRecorder();
  const events: unknown[] = [];
  const harness = writerHarness(recorder, events, supervisorSink(recorder).sink);
  for (const step of tape) {
    events.push(...step.events);
    if (step.result === null) harness.flush();
    else if (step.kind === 'save') harness.save(step.result);
    else harness.write(step.result);
  }
  return reconcile(collect(recorder));
}

const ran = session();

describe('the supervisor writer events of a real session', () => {
  test('the writer check, the owner counters and the cells agree', async () => {
    const s = await ran;
    expect(s.cells).toEqual({ A1: 1, B2: 14 });
    const t = supervisorTrace(s);
    expect(t.r.findings.map((f) => f.code)).toEqual([]);
    expect(t.sink.stats()).toEqual({ events: s.h.events.length, unreadable: 0, overflow: 0 });
    expect(t.r.totals.writer).toEqual({
      source: 'supervisor',
      accepted: 6,
      noOps: 0,
      duplicates: 2,
      refusals: 2,
      appends: 6,
      saved: 1,
      saveRefusals: 1,
      replays: 1,
      losses: 1,
    });
    expect(s.counters.supervisor.events).toMatchObject({
      journalAppends: 6,
      writesAccepted: 6,
      writesNoOp: 0,
      writesDuplicate: 2,
      writesRefused: 1,
      saves: 2,
      savesSaved: 1,
      replays: 1,
      observerFailures: 0,
    });
  });

  test('the bridge derives the same writer totals from the results alone', async () => {
    const s = await ran;
    const supervisor = supervisorTrace(s).r.totals.writer;
    const derived = harnessTrace(s.tape);
    expect(derived.findings.filter((f) => WRITER_FINDINGS.includes(f.code))).toEqual([]);
    // The facade automatically restores a retired worker. Only the supervisor observes
    // the initial not-resident attempt before the completed retry.
    expect(s.h.events.filter((e) => e.kind === 'writer-stopped').map((e) => e.reason)).toEqual([
      'not-resident',
    ]);
    expect({
      ...derived.totals.writer,
      refusals: derived.totals.writer.refusals + 1,
      source: 'supervisor',
    }).toEqual(supervisor);
  });

  test('each writer event holds its fixed fields only, and the saved copy its header', async () => {
    const s = await ran;
    const writer = s.h.events.filter((e) => WRITER_EVENTS.includes(e.kind));
    expect(writer.length).toBe(10 + 1 + 6 + 9 + 2 + 1 + 1);
    for (const e of writer) expect(Object.keys(e).sort()).toEqual([...FIELDS[e.kind]!].sort());
    const saves = writer.filter((e) => e.kind === 'save-ended');
    expect(saves.map((e) => [e.outcome, e.revision, e.caches])).toEqual([
      ['saved', 5, 'none'],
      ['too-large', null, null],
    ]);
    const appended = writer.filter((e) => e.kind === 'journal-appended');
    expect(appended.map((e) => e.revision)).toEqual([2, 3, 4, 5, 6, 7]);
    const sequences = appended.map((e) => e.sequence);
    expect([...sequences].sort((a, b) => a - b)).toEqual(sequences);
    expect(writer.find((e) => e.kind === 'writer-replayed')).toMatchObject({
      mode: 'recover',
      revision: 6,
    });
  });

  test('the export holds the writer totals and no private value', async () => {
    const s = await ran;
    const t = supervisorTrace(s);
    const out = exportRun(exportSpecs(8), {
      reconciliation: t.r,
      loss: t.trace.loss,
      isolation: null,
      supervisor: null,
      sinks: t.sink.stats(),
    });
    if (!out.ok) throw new Error(out.reason);
    expect(JSON.parse(out.json).totals.writer.source).toBe('supervisor');
    expect(disclosureCount(out.json, s.hidden)).toBe(0);
    expect(disclosureCount(JSON.stringify(s.h.events), s.hidden)).toBe(0);
  });

  test('fault: an owner counter that moved without its event is an owner mismatch', async () => {
    const s = await ran;
    const { recorder, namespace } = testRecorder();
    const sink = supervisorSink(recorder);
    // One journal event lost on its way to the trace.
    let dropped = false;
    for (const e of s.h.events) {
      if (!dropped && e.kind === 'journal-appended') {
        dropped = true;
        continue;
      }
      sink.sink(e);
    }
    const owner = writerOwner(s, namespace);
    const codes = reconcile(collect(recorder), { owner }).findings.map((f) => f.code);
    expect(codes).toContain('owner-count-mismatch');
    expect(codes).toContain('receipt-unjournaled');
  });
});

describe('an observer cannot change answers or cleanup', () => {
  test('an observer that throws on every event: the same session, counted failures', async () => {
    const s = await session(() => {
      throw new Error('observer');
    });
    expect(s.cells).toEqual({ A1: 1, B2: 14 });
    expect(s.counters.supervisor.events.observerFailures).toBe(s.h.events.length);
    expect(s.counters.supervisor).toMatchObject({ residents: 0, activeOperations: 0, jobs: 0 });
    expect(s.decisions).toBe(0);
    // The counters still move with each event.
    expect(s.counters.supervisor.events).toMatchObject({ journalAppends: 6, savesSaved: 1 });
  });

  test('an observer that calls back in, then throws: the same session and cleanup', async () => {
    const calls: Promise<unknown>[] = [];
    let inside = 0;
    let observations = 0;
    const s = await session((event, h) => {
      if (!WRITER_EVENTS.includes(event.kind)) return;
      // Refusal counters include calls initiated by this observer. It must not be notified of
      // its own calls, even if a refusal finishes after another event.
      if (++observations > 32) throw new Error('recursive notification');
      inside += 1;
      // Each call refuses or runs on its own; none may change the session in progress.
      h.supervisor.counters();
      h.supervisor.records();
      calls.push(
        h.supervisor.write({
          ...WRITER_KEY,
          request: h.nextRequest(),
          generation: '0'.repeat(32),
          bytes: new Uint8Array([1]),
          signal: new AbortController().signal,
          checkExecution: () => true,
          checkCommit: () => true,
        })
      );
      calls.push(h.supervisor.save({} as never));
      throw new Error('observer');
    });
    expect(observations).toBe(10 + 1 + 6 + 9 + 2 + 1 + 1);
    expect(inside).toBe(observations);
    expect(s.cells).toEqual({ A1: 1, B2: 14 });
    const results = await Promise.all(calls);
    // Every call back refused: none wrote or saved.
    for (const r of results) expect(r).toMatchObject({ ok: false });
    // Callbacks refuse without a durable write or a copy.
    expect(s.counters.supervisor.events).toMatchObject({
      journalAppends: 6,
      writesAccepted: 6,
      savesSaved: 1,
      saves: 2 + inside,
      writeAttempts: 10 + inside,
      writesStopped: 1 + inside,
    });
    expect(s.counters.supervisor).toMatchObject({ residents: 0, activeOperations: 0, jobs: 0 });
    expect(s.decisions).toBe(0);
  });
});
