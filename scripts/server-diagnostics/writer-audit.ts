// Reconcile the supervisor side of edit.retry. A worker lasts until retirement. The writer
// ordinal lasts through replay. An attempt lasts one transport call. The receipt refers to
// the attempt that appended the durable effect, even when confirmation did not reach the caller.
// All maps are per bounded trace and contain only recorder ordinals and counters.
import type { FindingCode } from './catalog.ts';
import type { DiagnosticEvent as Event } from './recorder.ts';
import type { WriterTotals } from './writer-trace.ts';

type Report = (code: FindingCode, seq: number | null) => void;
interface Frame {
  event: Event;
  effect?: Event;
  answer?: Event;
  history?: Event;
  stopped?: boolean;
}
interface Session {
  worker: number | null;
  revision: number;
  sequence: number;
  undo: number;
  redo: number;
  lost: boolean;
  replay: Event | null;
  count: number;
  frames: Map<number, Frame>;
}

function start(): Session {
  return {
    worker: null,
    revision: 1,
    sequence: 0,
    undo: 0,
    redo: 0,
    lost: false,
    replay: null,
    count: 0,
    frames: new Map(),
  };
}

function history(state: Session, e: Event, find: Report): void {
  const valid = e.code !== null && e.value !== null;
  if (!valid) {
    find('history-mismatch', e.seq);
    return;
  }
  const accepted = e.code!.startsWith('accepted-');
  const want = state.revision + (accepted ? 1 : 0);
  if (e.value !== want) find('receipt-revision-gap', e.seq);
  state.revision = want;
  // A positive depth proves only that a move is possible. Pruning can drop old
  // entries, so a no-op on an unavailable entry does not prove a new revision.
  switch (e.code) {
    case 'accepted-edit-added':
      state.undo++;
      state.redo = 0;
      break;
    case 'no-op-undo-moved':
    case 'accepted-undo-moved':
      if (state.undo === 0) find('history-mismatch', e.seq);
      else {
        state.undo--;
        state.redo++;
      }
      break;
    case 'no-op-redo-moved':
    case 'accepted-redo-moved':
      if (state.redo === 0) find('history-mismatch', e.seq);
      else {
        state.redo--;
        state.undo++;
      }
      break;
    case 'no-op-edit-unchanged':
    case 'no-op-undo-unchanged':
    case 'no-op-redo-unchanged':
      break;
    case 'no-op-undo-cleared':
    case 'no-op-redo-cleared':
      if ((e.code === 'no-op-undo-cleared' ? state.undo : state.redo) === 0)
        find('history-mismatch', e.seq);
      state.undo = 0;
      state.redo = 0;
      break;
    default:
      find('history-mismatch', e.seq);
  }
}

/** A fenced header is not a delivered file. Count effects separately from replies. */
export function writerWork(events: readonly Event[]) {
  let attempts = 0,
    stopped = 0,
    mutations = 0,
    noOps = 0,
    delivered = 0,
    interrupted = 0,
    bytes = 0,
    released = 0;
  let seen = false;
  for (const e of events) {
    if (
      e.author === 'harness' &&
      (e.kind === 'edit-receipt' || e.kind === 'journal-append' || e.kind === 'save-copy')
    )
      return null;
    if (e.author !== 'supervisor') continue;
    if (e.kind === 'writer-open' || e.kind === 'write-attempt' || e.kind === 'save-copy')
      seen = true;
    if (e.kind === 'write-attempt') attempts++;
    if (e.kind === 'write-stopped') stopped++;
    if (e.kind === 'journal-effect') {
      if (e.code?.startsWith('accepted-')) mutations++;
      else noOps++;
    }
    if (e.kind === 'copy-delivery') {
      if (e.code === 'delivered') {
        delivered++;
        bytes += e.value ?? 0;
      } else interrupted++;
    }
    if (e.kind === 'copy-release' && e.code === 'released') released++;
  }
  return seen
    ? Object.freeze({
        attempts,
        stopped,
        mutations,
        noOps,
        delivered,
        interrupted,
        bytes,
        released,
      })
    : null;
}

export function auditedWrites(
  events: readonly Event[],
  find: Report,
  losses: number
): WriterTotals {
  const sessions = new Map<number, Session>();
  const residents = new Map<number, Session>();
  const ready = new Set<number>();
  const attempts = new Map<number, Event>();
  const opens = new Map<number, Event>();
  const jobs = new Map<number, Event>();
  const closedJobs = new Set<number>();
  const usedJobs = new Set<number>();
  const actions = new Set<number>();
  const copies = new Map<number, { header: Event; meta?: Event; delivery?: Event }>();
  const waiting = new Map<number, Frame>();
  const totals = {
    source: 'supervisor' as const,
    accepted: 0,
    noOps: 0,
    duplicates: 0,
    refusals: 0,
    appends: 0,
    saved: 0,
    saveRefusals: 0,
    replays: 0,
    losses,
  };
  const end = (e: Event) => {
    const a = attempts.get(e.action ?? 0);
    if (!a || a.session !== e.session || (e.kind === 'edit-receipt' && e.worker !== a.worker))
      find('attempt-mismatch', e.seq);
    attempts.delete(e.action ?? 0);
    if (e.job !== null) {
      const op = jobs.get(e.job);
      if (
        usedJobs.has(e.job) ||
        !closedJobs.has(e.job) ||
        (e.kind === 'edit-receipt' && (!op || op.worker !== e.worker || op.seq <= (a?.seq ?? 0)))
      )
        find('attempt-mismatch', e.seq);
      usedJobs.add(e.job);
    } else if (e.kind === 'edit-receipt') find('attempt-mismatch', e.seq);
  };
  for (const e of events) {
    if (e.author !== 'supervisor') continue;
    const writer = e.session ?? 0;
    const worker = e.worker ?? 0;
    const action = e.action ?? 0;
    const receipt = e.receipt ?? 0;
    const state = sessions.get(writer);
    if (e.kind === 'operation-begin' && e.job !== null && e.code === 'write') jobs.set(e.job, e);
    if (e.kind === 'end' && e.job !== null) closedJobs.add(e.job);
    if (e.kind === 'workbook-open' && writer) opens.set(worker, e);
    if (e.kind === 'worker-ready') ready.add(worker);
    if (e.kind === 'retire') {
      ready.delete(worker);
      const old = residents.get(worker);
      if (old) {
        if (e.code === 'lost') old.lost = true;
        old.worker = null;
        residents.delete(worker);
      }
      continue;
    }
    if (e.kind === 'writer-open') {
      const opened = opens.get(worker);
      if (
        !opened ||
        opened.code !== e.code ||
        opened.session !== writer ||
        !writer ||
        !worker ||
        (e.code === 'new') === !!state ||
        state?.worker ||
        state?.replay
      )
        find('writer-open-mismatch', e.seq);
      opens.delete(worker);
      const s = state ?? start();
      sessions.set(writer, s);
      residents.set(worker, s);
      s.worker = worker;
      if (e.value !== s.revision) find('replay-mismatch', e.seq);
      if (e.code !== 'new') s.replay = e;
      continue;
    }
    if (e.kind === 'writer-checkpoint') {
      // An untouched writer can be evicted at revision one. Resolve the
      // worker independently so a missing writer cannot hide its checkpoint.
      const resident = residents.get(worker);
      if (
        e.code === 'durable'
          ? !worker ||
            !ready.has(worker) ||
            ((writer || resident) &&
              (!state ||
                resident !== state ||
                state.worker !== worker ||
                e.value !== state.revision))
          : e.value !== null
      )
        find('checkpoint-mismatch', e.seq);
      continue;
    }
    if (e.kind === 'write-attempt') {
      if (actions.has(action) || !action || (worker && (!state || state.worker !== worker)))
        find('attempt-mismatch', e.seq);
      actions.add(action);
      attempts.set(action, e);
      continue;
    }
    if (e.kind === 'write-stopped') {
      end(e);
      const frame = waiting.get(action);
      if (frame) {
        if (e.code !== 'uncertain') find('attempt-mismatch', e.seq);
        frame.stopped = true;
        waiting.delete(action);
      }
      totals.refusals++;
      continue;
    }
    if (e.kind === 'save-copy') {
      if (actions.has(action) || !action) find('attempt-mismatch', e.seq);
      actions.add(action);
      if (e.code !== 'saved') {
        totals.saveRefusals++;
        continue;
      }
      if (!state || e.value !== state.revision) find('save-revision-mismatch', e.seq);
      totals.saved++;
      copies.set(action, { header: e });
      continue;
    }
    if (e.kind === 'save-meta' || e.kind === 'copy-delivery' || e.kind === 'copy-release') {
      const copy = copies.get(action);
      if (!copy || copy.header.session !== writer) {
        find('delivery-mismatch', e.seq);
        continue;
      }
      if (e.kind === 'save-meta') {
        if (copy.meta || !e.value) find('delivery-mismatch', e.seq);
        copy.meta = e;
      } else if (e.kind === 'copy-delivery') {
        if (
          copy.delivery ||
          !copy.meta ||
          e.value === null ||
          e.value > (copy.meta?.value ?? 0) ||
          (e.code === 'delivered' && e.value !== copy.meta?.value)
        )
          find('delivery-mismatch', e.seq);
        copy.delivery = e;
      } else {
        if (!copy.delivery || e.code !== 'released') find('delivery-mismatch', e.seq);
        copies.delete(action);
      }
      continue;
    }
    if (
      ![
        'journal-append',
        'journal-effect',
        'edit-receipt',
        'edit-history',
        'writer-replay',
        'replay-commands',
      ].includes(e.kind)
    )
      continue;
    if (!state) {
      find('writer-open-mismatch', e.seq);
      continue;
    }
    if (e.kind === 'writer-replay') {
      totals.replays++;
      if (
        !state.replay ||
        state.replay.kind !== 'writer-open' ||
        state.replay.code !== e.code ||
        state.worker !== worker ||
        state.revision !== e.value
      )
        find('replay-mismatch', e.seq);
      state.replay = e;
      continue;
    }
    if (e.kind === 'replay-commands') {
      if (
        state.replay?.kind !== 'writer-replay' ||
        state.replay.code !== e.code ||
        state.worker !== worker ||
        e.value !== state.count
      )
        find('replay-mismatch', e.seq);
      state.lost = false;
      state.replay = null;
      continue;
    }
    const frame = state.frames.get(receipt);
    if (e.kind === 'journal-append') {
      totals.appends++;
      const began = attempts.get(action);
      const op = jobs.get(e.job ?? 0);
      if (
        !began ||
        began.worker !== worker ||
        began.session !== writer ||
        !op ||
        op.worker !== worker ||
        op.seq <= began.seq ||
        !closedJobs.has(e.job ?? 0)
      )
        find('attempt-mismatch', e.seq);
      if (!receipt || frame || waiting.has(action) || !e.value || e.value <= state.sequence)
        find('mutation-duplicated', e.seq);
      state.sequence = e.value ?? 0;
      state.count++;
      const f = { event: e };
      state.frames.set(receipt, f);
      waiting.set(action, f);
      continue;
    }
    if (e.kind === 'journal-effect') {
      if (
        !frame ||
        frame.effect ||
        frame.event.action !== e.action ||
        frame.event.job !== e.job ||
        frame.event.worker !== worker
      )
        find('receipt-unjournaled', e.seq);
      else {
        frame.effect = e;
        history(state, e, find);
      }
      continue;
    }
    if (e.kind === 'edit-history') {
      if (
        !frame ||
        frame.history ||
        frame.answer?.action !== action ||
        e.causes.length !== 1 ||
        e.causes[0] !== frame.answer.seq ||
        frame.effect?.code !== frame.answer.code + '-' + e.code
      )
        find('history-mismatch', e.seq);
      else frame.history = e;
      continue;
    }
    end(e);
    if (state.lost || state.replay || state.worker !== worker) find('loss-unrecovered', e.seq);
    if (e.code === 'refused') {
      totals.refusals++;
      if (e.value !== state.revision) find('receipt-revision-gap', e.seq);
      continue;
    }
    if (e.code === 'duplicate') {
      totals.duplicates++;
      if (
        !frame ||
        (!frame.stopped && !frame.answer) ||
        frame.effect?.value !== e.value ||
        e.causes.length !== 1 ||
        e.causes[0] !== (frame.answer ?? frame.event).seq
      )
        find('duplicate-unlinked', e.seq);
      if (frame) frame.answer ??= e;
      continue;
    }
    if (e.code === 'accepted') totals.accepted++;
    else totals.noOps++;
    if (
      !frame?.effect ||
      frame.answer ||
      frame.event.action !== action ||
      frame.event.job !== e.job ||
      e.causes.length !== 1 ||
      e.causes[0] !== frame.event.seq
    )
      find('receipt-unjournaled', e.seq);
    if (frame) {
      if (frame.effect?.value !== e.value || !frame.effect?.code?.startsWith(e.code + '-'))
        find('receipt-revision-gap', e.seq);
      frame.answer = e;
    }
    waiting.delete(action);
  }
  for (const a of attempts.values()) find('attempt-mismatch', a.seq);
  for (const o of opens.values()) find('writer-open-mismatch', o.seq);
  for (const c of copies.values()) find('delivery-mismatch', c.header.seq);
  for (const s of sessions.values()) {
    if (s.replay) find('replay-mismatch', s.replay.seq);
    for (const f of s.frames.values()) {
      if (!f.effect || (!f.answer && !f.stopped)) find('append-unanswered', f.event.seq);
      if (f.answer && !f.stopped && !f.history) find('history-mismatch', f.answer.seq);
    }
  }
  return Object.freeze(totals);
}
