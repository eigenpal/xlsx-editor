// Executed checks of the worker writer and the teardown of the writer handlers (server task 2.3;
// design section 2, steps 2 and 5). Each check calls the real `openWriter` of
// `packages/server/src/workbook-writer/writer.ts`, or the production `writerHandlers` through the
// in-process supervisor side of the writer tests (`workbook-writer/__tests__/harness.ts`: an
// in-memory journal region, the real open stream, write and confirm codecs). The workbooks are
// small synthetic ones from the fixture builder. Nothing here starts a worker process, a timer or
// a file, and no code holds a cell value: a check compares a value with its fixed input and
// gives only `yes` or `no`.
//
// The writer subscribes to its private store once. The subscription stages the change of the
// command in `prepare`; `commit`, after a durable journal answer, releases it to the writer's
// subscribers and captures the snapshot of the new revision. States of the subscription:
// `active` stages an accepted edit and releases it at commit; `inactive` sees a command that
// changes no content (a no-op) and stages nothing; `reopened` is a new writer over the
// checkpoint of an earlier one, whose subscription stages only its own changes; `disposed`
// abandons an applied change, which disposes the writer and ends the subscription. The controls
// are the revision guard (a stale base revision) and the commit guards (a sequence that does not
// increase, a ticket of no command), which stage and release nothing.
//
// `close` of the writer handlers drops the session as no fault (worker teardown): a held command
// is abandoned, a later confirm is refused with no reply bytes (`invalid`: a session that is
// gone has no committed revision to report), and a new worker opens from the journal at the last
// durable revision, where the same request id is free again. The controls are a confirm at
// another revision, which drops the session as a fault, and a write path with no close.
import { readableRevision } from '../../../../packages/server/src/workbook-writer/reader.ts';
import type {
  PendingTicket,
  WriterChange,
  WriterInput,
} from '../../../../packages/server/src/workbook-writer/types.ts';
import {
  openWriter,
  type WorkbookWriter,
  type WriterView,
} from '../../../../packages/server/src/workbook-writer/writer.ts';
import type { WriterHandlers } from '../../../../packages/server/src/workbook-writer/handlers.ts';
import {
  Supervisor,
  setA1,
} from '../../../../packages/server/src/workbook-writer/__tests__/harness.ts';
import { buildXlsx, c, row } from '../../../fixtures/builder.ts';
import { code, runCase, type Observation } from '../supervisor/observe.ts';
import { loadedIdentity } from './harness.ts';
import { HANDLERS_CLOSE, WRITER_INDEX, WRITER_SUBSCRIBE } from './subjects.ts';

/** The harness identity of this family, taken when the module loads: the code that runs. */
export const WRITER_IDENTITY = loadedIdentity('writer');

/** The one sheet of the synthetic workbook: a number and a formula with its stored value. */
const SHEET = 'S';
const book = (): Uint8Array =>
  buildXlsx({
    calcPr: 'calcId="191029"',
    sheets: [{ name: SHEET, rows: row(1, [c('A1', 1), c('B1', 2, { f: 'A1+1' })]) }],
  });
/** The stored number of A1 in the synthetic workbook, and the number each edit writes. */
const FIRST = 1;
const EDITED = 5;

const edit = (base: number, value: number): WriterInput => ({
  kind: 'edit',
  baseRevision: base,
  ops: [{ op: 'setCellValue', sheet: SHEET, ref: 'A1', value: { type: 'number', value } }],
  selectionBefore: null,
  selectionAfter: null,
});

/**
 * The steps that a check takes through the writer and the handlers. A fault control substitutes
 * one step with a harness-only defect.
 */
export interface WriterSteps {
  commit(w: WorkbookWriter, ticket: PendingTicket, sequence: number): string;
  abandon(w: WorkbookWriter, ticket: PendingTicket): string;
  view(w: WorkbookWriter): WriterView | null;
  closeHandlers(h: WriterHandlers): void;
}

export const REAL_STEPS: WriterSteps = Object.freeze<WriterSteps>({
  commit: (w, ticket, sequence) => {
    const r = w.commit(ticket, { sequence });
    return r.ok ? 'ok' : r.fault;
  },
  abandon: (w, ticket) => w.abandon(ticket),
  view: (w) => w.view(),
  closeHandlers: (h) => h.close(),
});

function open(bytes = book(), revision = 1): WorkbookWriter {
  const r = openWriter(bytes, revision);
  if (!r.ok) throw new Error('synthetic workbook refused');
  return r.writer;
}

/** Counts the changes that the writer releases, and the last revision that one reached. */
function listen(w: WorkbookWriter) {
  let count = 0;
  let to = 0;
  let cells = 0;
  w.subscribe((change: WriterChange) => {
    count += 1;
    to = change.toRevision;
    cells += change.counts.cells;
  });
  return {
    get count() {
      return count;
    },
    get to() {
      return to;
    },
    get cells() {
      return cells;
    },
  };
}

/** True when A1 of the view holds `value`. The value itself never leaves this function. */
function holds(view: WriterView | null, value: number): 'yes' | 'no' | 'none' {
  if (view === null) return 'none';
  const read = readableRevision(view).cells(
    0,
    { r0: 0, c0: 0, r1: 0, c1: 0 },
    { row: 0, col: 0 },
    4,
    4096
  );
  if (typeof read === 'string') return 'none';
  const cell = read.cells[0]?.value as { kind?: unknown; value?: unknown } | undefined;
  return cell?.kind === 'number' && cell.value === value ? 'yes' : 'no';
}

function prepared(w: WorkbookWriter, input: WriterInput) {
  const p = w.prepare(input);
  if (!p.ok) throw new Error('synthetic edit refused');
  return p;
}

// ---- The store subscription -------------------------------------------------------------------

/** An accepted edit: nothing is released before the commit, one change after it. */
async function subscribeActive(s: WriterSteps): Promise<string> {
  const w = open();
  const got = listen(w);
  const p = prepared(w, edit(1, EDITED));
  const before = got.count;
  const done = s.commit(w, p.ticket, 1);
  return code([
    ['outcome', p.outcome],
    ['before', before],
    ['commit', done],
    ['after', got.count],
    ['cells', got.cells],
    ['to', got.to],
  ]);
}

/** An edit that writes the stored value: a no-op that stages and releases nothing. */
async function subscribeInactive(s: WriterSteps): Promise<string> {
  const w = open();
  const got = listen(w);
  const p = prepared(w, edit(1, FIRST));
  const done = s.commit(w, p.ticket, 1);
  return code([
    ['outcome', p.outcome],
    ['commit', done],
    ['recv', got.count],
    ['rev', w.revision],
    ['noops', w.counters().noOps],
  ]);
}

/**
 * A writer reopened from the checkpoint of an earlier one, at its revision: its subscription
 * stages and releases only its own change, and the earlier writer, disposed, takes none.
 */
async function subscribeReopened(s: WriterSteps): Promise<string> {
  const a = open();
  const gotA = listen(a);
  const p = prepared(a, edit(1, EDITED));
  s.commit(a, p.ticket, 1);
  const image = a.checkpoint();
  if (image === null) return code([['checkpoint', 'none']]);
  a.dispose();
  const b = open(image.bytes, image.revision);
  const gotB = listen(b);
  const q = prepared(b, edit(image.revision, EDITED + 1));
  const done = s.commit(b, q.ticket, 1);
  const late = a.prepare(edit(2, EDITED + 2));
  return code([
    ['from', image.revision],
    ['commit', done],
    ['a', gotA.count],
    ['b', gotB.count],
    ['to', gotB.to],
    ['old', late.ok ? 'ok' : late.code],
  ]);
}

/** Abandon of an applied change disposes the writer: nothing is released, and nothing reads. */
async function subscribeDisposed(s: WriterSteps): Promise<string> {
  const w = open();
  const got = listen(w);
  const p = prepared(w, edit(1, EDITED));
  const abandoned = s.abandon(w, p.ticket);
  const late = listen(w);
  const again = w.prepare(edit(1, EDITED));
  return code([
    ['abandon', abandoned],
    ['recv', got.count + late.count],
    ['view', s.view(w) === null ? 'none' : 'kept'],
    ['again', again.ok ? 'ok' : again.code],
    ['disposed', w.counters().disposed],
  ]);
}

/** Control: a stale base revision is refused before the store: nothing is staged. */
async function subscribeStale(): Promise<string> {
  const w = open();
  const got = listen(w);
  const r = w.prepare(edit(2, EDITED));
  return code([
    ['prepare', r.ok ? 'ok' : r.code],
    ['state', w.state],
    ['recv', got.count],
    ['prepared', w.counters().prepared],
  ]);
}

/** Control: a sequence that does not increase, and a ticket of no command, release nothing. */
async function subscribeGuards(s: WriterSteps): Promise<string> {
  const w = open();
  const got = listen(w);
  const p = prepared(w, edit(1, EDITED));
  const zero = s.commit(w, p.ticket, 0);
  const foreign = s.commit(w, Object.freeze({}) as PendingTicket, 1);
  return code([
    ['zero', zero],
    ['foreign', foreign],
    ['state', w.state],
    ['recv', got.count],
  ]);
}

// ---- The snapshot of a committed revision -----------------------------------------------------

/** An accepted commit captures a new snapshot: the committed view reads the new value. */
async function indexActive(s: WriterSteps): Promise<string> {
  const w = open();
  const first = s.view(w);
  const p = prepared(w, edit(1, EDITED));
  const pendingNew = holds(s.view(w), EDITED);
  s.commit(w, p.ticket, 1);
  const view = s.view(w);
  return code([
    ['pending', pendingNew],
    ['rev', view?.revision ?? 0],
    ['fresh', view !== null && view !== first ? 'yes' : 'no'],
    ['new', holds(view, EDITED)],
    ['snapshots', w.counters().snapshots],
  ]);
}

/** Control: a no-op commit keeps the view of the open, and captures nothing. */
async function indexNoOp(s: WriterSteps): Promise<string> {
  const w = open();
  const first = s.view(w);
  const p = prepared(w, edit(1, FIRST));
  s.commit(w, p.ticket, 1);
  const view = s.view(w);
  return code([
    ['rev', view?.revision ?? 0],
    ['fresh', view !== null && view !== first ? 'yes' : 'no'],
    ['stored', holds(view, FIRST)],
    ['snapshots', w.counters().snapshots],
  ]);
}

// ---- The teardown of the writer handlers ------------------------------------------------------

const confirmCode = (r: Awaited<ReturnType<Supervisor['confirm']>>): string => {
  if (!r.raw.ok) return r.raw.reason;
  if (r.reply === null || r.reply.kind === 'fault') return 'fault';
  return r.reply.kind === 'refused' ? r.reply.code : r.reply.kind;
};

/**
 * Close with a held command: a later confirm is refused, the teardown is no fault, and a new
 * worker opens at the last durable revision, where the same request id is free again.
 */
async function closeHeld(s: WriterSteps): Promise<string> {
  const sup = await Supervisor.create();
  await sup.boot();
  const reply = await sup.prepare(setA1(1, 1, EDITED));
  const worker = sup.worker!;
  s.closeHandlers(worker);
  const late = confirmCode(await sup.confirm(1, 1, 2));
  const faults = worker.counters().disposals;
  const reboot = await sup.boot();
  const retry = await sup.write(setA1(1, 1, EDITED));
  return code([
    ['prep', reply.kind],
    ['confirm', late],
    ['faults', faults],
    ['reboot', reboot.summary?.revision ?? 0],
    ['retry', retry.reply.kind === 'prepared' ? sup.revision : 0],
  ]);
}

/** Close twice: the second close changes nothing, and a write finds no session. */
async function closeTwice(s: WriterSteps): Promise<string> {
  const sup = await Supervisor.create();
  await sup.boot();
  const worker = sup.worker!;
  s.closeHandlers(worker);
  s.closeHandlers(worker);
  let write = 'ok';
  try {
    await sup.prepare(setA1(1, 1, EDITED));
  } catch {
    write = 'refused';
  }
  const n = worker.counters();
  return code([
    ['write', write],
    ['faults', n.disposals],
    ['prepared', n.prepared],
    ['opens', n.opens],
  ]);
}

/** Control: a confirm at another revision drops the session as a fault. */
async function confirmMismatch(): Promise<string> {
  const sup = await Supervisor.create();
  await sup.boot();
  const reply = await sup.prepare(setA1(1, 1, EDITED));
  const worker = sup.worker!;
  const refused = confirmCode(await sup.confirm(1, 1, 3));
  const late = confirmCode(await sup.confirm(1, 1, 2));
  return code([
    ['prep', reply.kind],
    ['confirm', refused],
    ['late', late],
    ['faults', worker.counters().disposals],
  ]);
}

/** Control: the write path with no close: the command commits at the next revision. */
async function noClose(): Promise<string> {
  const sup = await Supervisor.create();
  await sup.boot();
  const step = await sup.write(setA1(1, 1, EDITED));
  const confirmed = step.confirm && 'kind' in step.confirm ? step.confirm.kind : 'none';
  return code([
    ['prep', step.reply.kind],
    ['confirm', confirmed],
    ['faults', sup.worker!.counters().disposals],
    ['rev', sup.revision],
  ]);
}

export interface WriterCase {
  readonly id: string;
  readonly check: string;
  readonly adapter: 'core' | 'server';
  readonly state: 'active' | 'inactive' | 'reopened' | 'disposed';
  readonly role: Observation['role'];
  readonly expected: string;
  readonly body: (steps: WriterSteps) => Promise<string>;
}

const S = 'workbook-write.writer.subscribe';
const I = 'workbook-write.writer.snapshot';
const H = 'workbook-write.handlers.close';

export const WRITER_CASES: readonly WriterCase[] = [
  {
    id: WRITER_SUBSCRIBE,
    check: `${S}.active.accepted`,
    adapter: 'server',
    state: 'active',
    role: 'positive',
    expected: 'outcome-accepted.before-0.commit-ok.after-1.cells-1.to-2',
    body: subscribeActive,
  },
  {
    id: WRITER_SUBSCRIBE,
    check: `${S}.inactive.no-op`,
    adapter: 'server',
    state: 'inactive',
    role: 'positive',
    expected: 'outcome-no-op.commit-ok.recv-0.rev-1.noops-1',
    body: subscribeInactive,
  },
  {
    id: WRITER_SUBSCRIBE,
    check: `${S}.reopened.checkpoint`,
    adapter: 'server',
    state: 'reopened',
    role: 'positive',
    expected: 'from-2.commit-ok.a-1.b-1.to-3.old-disposed',
    body: subscribeReopened,
  },
  {
    id: WRITER_SUBSCRIBE,
    check: `${S}.disposed.abandoned`,
    adapter: 'server',
    state: 'disposed',
    role: 'positive',
    expected: 'abandon-disposed.recv-0.view-none.again-disposed.disposed-1',
    body: subscribeDisposed,
  },
  {
    id: WRITER_SUBSCRIBE,
    check: `${S}.active.stale-revision`,
    adapter: 'server',
    state: 'active',
    role: 'control',
    expected: 'prepare-stale-revision.state-ready.recv-0.prepared-0',
    body: () => subscribeStale(),
  },
  {
    id: WRITER_SUBSCRIBE,
    check: `${S}.active.commit-guards`,
    adapter: 'server',
    state: 'active',
    role: 'control',
    expected: 'zero-bad-sequence.foreign-unknown-ticket.state-pending.recv-0',
    body: subscribeGuards,
  },
  {
    id: WRITER_INDEX,
    check: `${I}.active.accepted`,
    adapter: 'server',
    state: 'active',
    role: 'positive',
    expected: 'pending-no.rev-2.fresh-yes.new-yes.snapshots-2',
    body: indexActive,
  },
  {
    id: WRITER_INDEX,
    check: `${I}.active.no-op`,
    adapter: 'server',
    state: 'active',
    role: 'control',
    expected: 'rev-1.fresh-no.stored-yes.snapshots-1',
    body: indexNoOp,
  },
  {
    id: HANDLERS_CLOSE,
    check: `${H}.active.held`,
    adapter: 'core',
    state: 'active',
    role: 'positive',
    expected: 'prep-prepared.confirm-invalid.faults-0.reboot-1.retry-2',
    body: closeHeld,
  },
  {
    id: HANDLERS_CLOSE,
    check: `${H}.disposed.twice`,
    adapter: 'core',
    state: 'disposed',
    role: 'positive',
    expected: 'write-refused.faults-0.prepared-0.opens-1',
    body: closeTwice,
  },
  {
    id: HANDLERS_CLOSE,
    check: `${H}.active.confirm-revision`,
    adapter: 'core',
    state: 'active',
    role: 'control',
    expected: 'prep-prepared.confirm-revision.late-invalid.faults-1',
    body: () => confirmMismatch(),
  },
  {
    id: HANDLERS_CLOSE,
    check: `${H}.active.no-close`,
    adapter: 'core',
    state: 'active',
    role: 'control',
    expected: 'prep-prepared.confirm-confirmed.faults-0.rev-2',
    body: () => noClose(),
  },
];

/** Runs the writer checks. A fault control passes other steps or a subset of the cases. */
export async function writerChecks(
  steps: WriterSteps = REAL_STEPS,
  cases: readonly WriterCase[] = WRITER_CASES
): Promise<Observation[]> {
  const out: Observation[] = [];
  for (const k of cases)
    out.push(
      await runCase({
        id: k.id,
        check: k.check,
        adapter: k.adapter,
        state: k.state,
        role: k.role,
        input: {
          harness: k.id === HANDLERS_CLOSE ? 'writer-handlers-memory-journal' : 'writer-in-process',
          source: WRITER_IDENTITY.digest,
          first: FIRST,
          edited: EDITED,
          check: k.check,
        },
        expected: k.expected,
        run: () => k.body(steps),
      })
    );
  return out;
}
