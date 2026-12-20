// The writer records of a server trace: acceptance, retries, history, save copies, writer loss and
// replay (`openspec/changes/server-workbook-calculation/diagnostics.md`, "Account for each
// boundary", writer and save rows, and "Correlation without authority"; task 8.2; work check
// `edit.retry`). Test-side only.
//
// One record writer (`writerRecords`) serves two authors:
// - `supervisor` records attempts, worker jobs, journal effects, receipts,
//   replays, saves and delivery through `supervisorSink`. `auditedWrites`
//   checks them by writer, action and original receipt across worker loss.
// - `harness` uses the in-process host (`writerHarness`). It observes durable
//   frames, worker opens and replies independently of the writer events.
//   The export names the source (`WriterTotals.source`), so harness evidence never stands for
//   production evidence.
//
// Records of one write, in order: one `journal-append` for each durable journal frame, then the
// `edit-receipt` of the answer, then, for a committed answer, its `edit-history`. A committed
// receipt names its frame as its cause. A duplicate names the earlier receipt
// for the same request or its frame after a lost reply. Several commands can
// share a revision. The bounded map of request keys stays private to this run.
// Each confirmed sync advances the durable revision independently of the reply.
//
// The check (`checkWriter`) reads the records in sequence order, with the loss records of the
// supervisor (`retire` with cause `lost`) and of residency (`worker-lost`):
// - `receipt-revision-gap`: an accepted receipt that is not the last revision plus one, a no-op or
//   a refusal that is not the last revision, or a duplicate above it that claims no frame.
// - `receipt-unjournaled`: a committed receipt that claims no unclaimed frame.
// - `mutation-duplicated`: repeated effects for one request or a frame sequence
//   that does not grow. Anonymous controls can have only one pending frame.
// - `append-unanswered`: a frame that no answer claimed by the end of the trace.
// - `duplicate-unlinked`: a duplicate that names no earlier receipt of its revision and claims no
//   frame.
// - `history-mismatch`: a committed answer without exactly one history record, a history record of
//   another answer, or an effect that the command and the outcome exclude
//   (`workbook-writer/types.ts`, `HistoryEffect`). An accepted edit adds an entry.
//   Undo and redo can move an entry even when the parts stay the same.
//   A refused history step can clear the stacks or leave them unchanged.
// - `save-revision-mismatch`: a saved copy of another revision than the last durable one.
// - `replay-mismatch`: a replay that did not reach the last durable revision.
// - `loss-unrecovered`: an answer after a writer loss with no replay between them.
// - `writer-source-mismatch`: a writer record of another author than the first one, or of an
//   author other than the supervisor or the harness.
// A save never changes the last durable revision, so an edit after a save that skipped or
// repeated a revision shows as `receipt-revision-gap`: a save that altered edit history.

import { auditedWrites } from './writer-audit.ts';
import type { Author, EventKind, FindingCode } from './catalog.ts';
import { DIAGNOSTIC_LIMITS } from './catalog.ts';
import { COPY_FAILURES, REPLAY_MODES } from './codes.ts';
import type { DiagnosticEvent, Recorder } from './recorder.ts';

/** The kinds of the writer records. */
export const WRITER_KINDS: readonly EventKind[] = Object.freeze([
  'synced-revision',
  'replay-summary',
  'write-attempt',
  'write-stopped',
  'journal-effect',
  'writer-open',
  'writer-checkpoint',
  'save-meta',
  'copy-delivery',
  'copy-release',
  'replay-commands',
  'journal-append',
  'edit-receipt',
  'edit-history',
  'save-copy',
  'writer-replay',
]);

/** The authors that may write writer records. */
const WRITER_AUTHORS: readonly Author[] = ['supervisor', 'harness'];

export const WRITER_SOURCES = ['supervisor', 'harness', 'none'] as const;
export type WriterSource = (typeof WRITER_SOURCES)[number];

export interface WriterTotals {
  /** The author of the writer records: `harness` for the trusted bridge, `none` for no record. */
  readonly source: WriterSource;
  readonly accepted: number;
  readonly noOps: number;
  readonly duplicates: number;
  readonly refusals: number;
  readonly appends: number;
  readonly saved: number;
  readonly saveRefusals: number;
  readonly replays: number;
  readonly losses: number;
}

const isCount = (v: unknown): v is number =>
  typeof v === 'number' && Number.isSafeInteger(v) && v >= 0;

/** Reads `key` of `value` once. A getter that throws, or a non-object, gives `undefined`. */
function field(value: unknown, key: string): unknown {
  try {
    return value !== null && typeof value === 'object'
      ? (value as Record<string, unknown>)[key]
      : undefined;
  } catch {
    return undefined;
  }
}

/** The answer of one write, as the writer records it. Codes are checked by the recorder. */
export interface WriterAnswer {
  readonly command: string;
  readonly answer: 'committed' | 'duplicate' | 'refused';
  /** The receipt outcome of a committed answer. */
  readonly outcome: string | null;
  readonly revision: number;
  /** The history effect of a committed answer. */
  readonly history: string | null;
  /** The receipt key: compared in this module only, never recorded. */
  readonly key: number | null;
}

type Scope = {
  session?: number | null;
  action?: number | null;
  worker?: number | null;
  job?: number | null;
  receipt?: number | null;
};

/** One source keeps only bounded run-local correlations. Keys never enter a report. */
export function writerRecords(recorder: Recorder, author: 'supervisor' | 'harness') {
  const receipts = new Map<string, number>();
  const frames = new Map<string, number>();
  const record = (input: Parameters<Recorder['record']>[0]): number | null => {
    const r = recorder.record(input);
    return r.ok ? r.seq : null;
  };
  return {
    record,
    appended(sequence: number | null, scope: Scope = {}, key: number | null = null): boolean {
      const session = scope.session ?? 0;
      const id = session + '/' + key;
      // Anonymous frames occur only in the hand-built controls. A second identified
      // append for a pending or delivered command is a separate, repeated effect.
      const prior = key === null ? undefined : (receipts.get(id) ?? frames.get(id));
      const seq = record({
        author,
        kind: 'journal-append',
        value: sequence,
        causes: prior === undefined ? [] : [prior],
        ...scope,
      });
      if (seq === null) return false;
      if (prior === undefined && frames.size < DIAGNOSTIC_LIMITS.identities) frames.set(id, seq);
      return true;
    },
    answered(a: WriterAnswer, scope: Scope = {}): boolean {
      if (a.answer === 'refused')
        return (
          record({ author, kind: 'edit-receipt', code: 'refused', value: a.revision, ...scope }) !==
          null
        );
      const session = scope.session ?? 0;
      const id = a.key === null ? null : session + '/' + a.key;
      const prior = id === null ? undefined : receipts.get(id);
      const frameKey = id !== null && frames.has(id) ? id : session + '/null';
      const own = frames.get(frameKey);
      const causes = prior !== undefined ? [prior] : own !== undefined ? [own] : [];
      const code = a.answer === 'committed' ? a.outcome : 'duplicate';
      const seq = record({
        author,
        kind: 'edit-receipt',
        code,
        value: a.revision,
        causes,
        ...scope,
      });
      if (seq === null) return false;
      if (own !== undefined) frames.delete(frameKey);
      if (
        id !== null &&
        prior === undefined &&
        own !== undefined &&
        receipts.size < DIAGNOSTIC_LIMITS.identities
      )
        receipts.set(id, seq);
      if (a.answer !== 'committed') return true;
      const effect = a.history === null ? null : a.command + '-' + a.history;
      return (
        record({ author, kind: 'edit-history', code: effect, causes: [seq], ...scope }) !== null
      );
    },
    saved(code: string, revision: number | null, scope: Scope = {}): boolean {
      return record({ author, kind: 'save-copy', code, value: revision, ...scope }) !== null;
    },
    replayed(mode: string, revision: number, scope: Scope = {}): boolean {
      return (
        record({ author, kind: 'writer-replay', code: mode, value: revision, ...scope }) !== null
      );
    },
  };
}

export type WriterRecords = ReturnType<typeof writerRecords>;

/** The independent harness omits these supervisor events. */
export const WRITER_EVENTS: readonly string[] = Object.freeze([
  'writer-attempt',
  'writer-stopped',
  'journal-appended',
  'writer-answered',
  'save-ended',
  'delivery-ended',
  'writer-replayed',
]);
const positive = (v: unknown): v is number => isCount(v) && v > 0;
const nullable = (v: unknown): v is number | null => v === null || positive(v);

/** Map allowlisted fields only. An absent observation cannot stand for a zero count. */
export function mapWriterEvent(records: WriterRecords, event: unknown): boolean | undefined {
  const kind = field(event, 'kind');
  if (typeof kind !== 'string' || (!WRITER_EVENTS.includes(kind) && kind !== 'checkpoint-ended'))
    return undefined;
  const writer = field(event, 'writer');
  if (!nullable(writer)) return false;
  const author = 'supervisor';
  const record = records.record;
  const worker = field(event, 'worker');
  const revision = field(event, 'revision');
  const outcome = field(event, 'outcome');
  if (kind === 'checkpoint-ended') {
    if (!nullable(worker) || !nullable(revision) || (outcome !== 'durable' && outcome !== 'failed'))
      return false;
    record({
      author,
      kind: 'writer-checkpoint',
      session: writer,
      worker,
      code: outcome,
      value: revision,
    });
    return true;
  }
  if (kind === 'writer-replayed') {
    const commands = field(event, 'commands');
    const mode = field(event, 'mode');
    if (
      !positive(worker) ||
      !positive(writer) ||
      !positive(revision) ||
      !isCount(commands) ||
      typeof mode !== 'string' ||
      !(REPLAY_MODES as readonly string[]).includes(mode)
    )
      return false;
    const scope = { session: writer, worker };
    records.replayed(mode, revision, scope);
    record({ author, kind: 'replay-commands', code: mode, value: commands, ...scope });
    return true;
  }
  const action = field(event, 'action');
  if (!positive(action)) return false;
  const scope = { session: writer, action };
  if (kind === 'writer-attempt') {
    if (!nullable(worker)) return false;
    record({ author, kind: 'write-attempt', worker, ...scope });
    return true;
  }
  const bytes = field(event, 'bytes');
  if (kind === 'save-ended') {
    const caches = field(event, 'caches');
    if (typeof outcome !== 'string' || !nullable(revision)) return false;
    if (outcome === 'saved') {
      if (
        !positive(revision) ||
        !positive(writer) ||
        !positive(bytes) ||
        typeof caches !== 'string'
      )
        return false;
      records.saved('saved', revision, scope);
      record({ author, kind: 'save-meta', code: caches, value: bytes, ...scope });
    } else {
      if (revision !== null || bytes !== null || caches !== null) return false;
      records.saved(saveCode(outcome), null, scope);
    }
    return true;
  }
  if (kind === 'delivery-ended') {
    const released = field(event, 'released');
    if (
      !positive(writer) ||
      typeof outcome !== 'string' ||
      !isCount(bytes) ||
      typeof released !== 'boolean'
    )
      return false;
    record({ author, kind: 'copy-delivery', code: outcome, value: bytes, ...scope });
    record({ author, kind: 'copy-release', code: released ? 'released' : 'failed', ...scope });
    return true;
  }
  const job = field(event, 'job');
  if (!nullable(job)) return false;
  if (kind === 'writer-stopped') {
    const reason = field(event, 'reason');
    if (typeof reason !== 'string') return false;
    record({ author, kind: 'write-stopped', job, code: reason, ...scope });
    return true;
  }
  const history = field(event, 'history');
  const command = field(event, 'command');
  const origin = field(event, 'origin');
  if (
    !positive(writer) ||
    !positive(job) ||
    !positive(worker) ||
    !positive(revision) ||
    !nullable(origin) ||
    typeof command !== 'string' ||
    typeof history !== 'string' ||
    typeof outcome !== 'string'
  )
    return false;
  const write = { ...scope, worker, job, receipt: origin };
  if (kind === 'journal-appended') {
    const sequence = field(event, 'sequence');
    if (
      !positive(sequence) ||
      !positive(bytes) ||
      !positive(origin) ||
      !['accepted', 'no-op'].includes(outcome)
    )
      return false;
    records.appended(sequence, write, origin);
    record({
      author,
      kind: 'journal-effect',
      code: outcome + '-' + command + '-' + history,
      value: revision,
      ...write,
    });
    return true;
  }
  const answer = field(event, 'answer');
  if (answer !== 'committed' && answer !== 'duplicate' && answer !== 'refused') return false;
  if ((answer === 'refused') !== (origin === null)) return false;
  records.answered({ command, answer, outcome, revision, history, key: origin }, write);
  return true;
}

/** The save code of an outcome: `saved`, a header failure, or `not-saved` for the rest. */
export function saveCode(outcome: string): string {
  const failures: readonly string[] = COPY_FAILURES;
  return outcome === 'saved' || failures.includes(outcome) ? outcome : 'not-saved';
}

/**
 * The trusted bridge of an in-process writer host. `forward` gives the supervisor events of the
 * host that are new since the last call to `sink` (the generic supervisor sink), in order, and
 * writes the harness writer records that those events prove:
 * - The test store records each command frame at successful sync, before confirmation.
 * - A restored or recovered open proves the revision even before a caller asks for a retry.
 * Each tape belongs to one test writer. The supervisor checks all writers together.
 * `write` and `save` read one real result without trusting its shape, then record it.
 */
export function writerHarness(
  recorder: Recorder,
  events: readonly unknown[],
  sink: (event: unknown) => void
) {
  const records = writerRecords(recorder, 'harness');
  let seen = 0;
  const stats = { results: 0, unreadable: 0 };

  function forward(replayRevision: number | null): void {
    for (; seen < events.length; seen++) {
      const event = events[seen];
      const kind = field(event, 'kind');
      if (typeof kind === 'string' && WRITER_EVENTS.includes(kind)) continue;
      if (kind === 'test-journal-synced') {
        const sequence = field(event, 'sequence'),
          key = field(event, 'requestId'),
          revision = field(event, 'revision');
        if (positive(sequence) && positive(key) && positive(revision)) {
          records.appended(sequence, {}, key);
          records.record({ author: 'harness', kind: 'synced-revision', value: revision });
        } else {
          stats.unreadable++;
          sink(null);
        }
        continue;
      }
      sink(event);
      if (kind === 'workbook-opened') {
        const mode = field(event, 'mode');
        const modes: readonly unknown[] = REPLAY_MODES;
        const revision = field(event, 'revision');
        if (modes.includes(mode)) {
          if (positive(revision)) {
            records.replayed(mode as string, revision);
            // The opened workbook and the reply are independent witnesses.
            if (replayRevision !== null)
              records.record({ author: 'harness', kind: 'replay-summary', value: replayRevision });
          } else if (replayRevision !== null) records.replayed(mode as string, replayRevision);
          else {
            stats.unreadable++;
            sink(null);
          }
        }
      }
    }
  }

  return {
    stats: () => Object.freeze({ ...stats }),
    /** Forwards the new events with no result, for example at the end of a run. */
    flush: () => forward(null),
    /** One `WriteResult` of `supervisor.write`, or one access write result with `value`. */
    write(result: unknown): void {
      stats.results += 1;
      const ok = field(result, 'ok');
      const body = field(result, 'value') ?? result;
      const answer = field(body, 'answer');
      const kind = field(answer, 'kind');
      const summary = field(field(body, 'summary'), 'revision');
      const committedRevision = isCount(summary) ? summary : null;
      if (ok !== true || committedRevision === null) {
        // No answer: an uncertain or failed write. Forward what the host saw, record no receipt.
        stats.unreadable += ok === true ? 1 : 0;
        forward(null);
        return;
      }
      const receipt = field(answer, 'receipt');
      const revision = kind === 'refused' ? field(answer, 'revision') : field(receipt, 'revision');
      const outcome = field(receipt, 'outcome');
      const key = field(receipt, 'requestId');
      const command = field(receipt, 'kind');
      const history = field(field(answer, 'change'), 'history');
      if (!isCount(revision)) {
        stats.unreadable += 1;
        forward(null);
        return;
      }
      // A replay in this call reached the committed revision before this answer: the summary
      // revision, less the revision that an accepted answer of this call added.
      const accepted = kind === 'committed' && outcome === 'accepted';
      forward(accepted ? committedRevision - 1 : committedRevision);
      if (kind === 'committed' || kind === 'duplicate' || kind === 'refused')
        records.answered({
          command: typeof command === 'string' ? command : 'edit',
          answer: kind,
          outcome: typeof outcome === 'string' ? outcome : null,
          revision,
          history: typeof history === 'string' ? history : null,
          key: isCount(key) ? key : null,
        });
      else stats.unreadable += 1;
    },
    /** One save result of the access facade: `{ ok, value: { status } }` or `{ ok, failure }`. */
    save(result: unknown): void {
      stats.results += 1;
      forward(null);
      if (field(result, 'ok') === true) {
        const revision = field(field(field(result, 'value'), 'status'), 'revision');
        records.saved('saved', isCount(revision) ? revision : null);
        return;
      }
      const failure = field(result, 'failure');
      records.saved(saveCode(typeof failure === 'string' ? failure : ''), null);
    },
  };
}

const LOSS = (e: DiagnosticEvent): boolean =>
  (e.kind === 'retire' && e.code === 'lost' && e.author === 'supervisor') ||
  (e.kind === 'residency-step' && e.code === 'worker-lost' && e.author === 'residency');

/** The effects that a committed answer allows, by its outcome and command. */
function historyAllowed(outcome: string | null, history: string | null): boolean {
  if (history === null) return false;
  const [command, effect] = history.split('-') as [string, string | undefined];
  if (outcome === 'accepted') return command === 'edit' ? effect === 'added' : effect === 'moved';
  if (outcome === 'no-op')
    return (
      effect === 'unchanged' || (command !== 'edit' && (effect === 'cleared' || effect === 'moved'))
    );
  return false;
}

/**
 * Checks the writer records of `events`, in sequence order (see the header). Gives the totals of
 * the writer records. A count is of records that the trace holds: a dropped record is reported
 * by the loss checks of the reconciliation, never read as an absent answer.
 */
export function checkWriter(
  events: readonly DiagnosticEvent[],
  find: (code: FindingCode, seq: number | null) => void
): WriterTotals {
  // With both sinks present the two loss records describe the same retirement.
  const retired = events.filter((e) => LOSS(e) && e.author === 'supervisor').length;
  const residency = events.filter((e) => LOSS(e) && e.author === 'residency').length;
  const supervisor = events.some(
    (e) =>
      e.author === 'supervisor' &&
      ((WRITER_KINDS.includes(e.kind) && (e.kind !== 'writer-checkpoint' || e.session != null)) ||
        (e.kind === 'workbook-open' && e.session != null))
  );
  const harness = events.some((e) => e.author === 'harness' && WRITER_KINDS.includes(e.kind));
  if (supervisor && !harness) return auditedWrites(events, find, Math.max(retired, residency));
  let source: Author | null = null;
  const t = {
    accepted: 0,
    noOps: 0,
    duplicates: 0,
    refusals: 0,
    appends: 0,
    saved: 0,
    saveRefusals: 0,
    replays: 0,
    losses: 0,
  };
  /** The last durable revision that an answer proved, or null before the first one. */
  let current: number | null = null;
  let lastSequence: number | null = null;
  /** The frame that no answer claimed yet. */
  let frame: DiagnosticEvent | null = null;
  let replayedRevision: number | null = null;
  let opened: DiagnosticEvent | null = null;
  // A durable effect may outlive its answer. An intervening command or save
  // cannot consume it. A later exact retry must name this particular frame.
  const synced = new Map<number, { revision: number; accepted: boolean }>();
  /** The committed receipt that waits for its history record. */
  let pending: DiagnosticEvent | null = null;
  /** The receipt records by sequence number, with the revision they proved. */
  const receipts = new Map<number, number>();
  let loss: DiagnosticEvent | null = null;

  /** A committed answer whose history did not follow is a history mismatch. */
  const closeHistory = (): void => {
    if (pending !== null) find('history-mismatch', pending.seq);
    pending = null;
  };

  for (const e of events) {
    if (e.kind === 'writer-open' || e.kind === 'writer-checkpoint') continue;
    if (LOSS(e)) {
      if (retired > 0 && e.author === 'residency') continue;
      t.losses += 1;
      loss ??= e;
      continue;
    }
    if (!WRITER_KINDS.includes(e.kind)) continue;
    if (!WRITER_AUTHORS.includes(e.author) || (source !== null && e.author !== source)) {
      find('writer-source-mismatch', e.seq);
      continue;
    }
    source ??= e.author;
    if (e.kind === 'edit-history') {
      const target = e.causes.length === 1 ? e.causes[0] : undefined;
      if (pending === null || target !== pending.seq || !historyAllowed(pending.code, e.code))
        find('history-mismatch', e.seq);
      pending = null;
      continue;
    }
    closeHistory();
    switch (e.kind) {
      case 'journal-append': {
        t.appends += 1;
        // A second frame before an answer, or a sequence that does not grow: a mutation twice.
        if (frame !== null) find('mutation-duplicated', frame.seq);
        if (e.value !== null) {
          if (lastSequence !== null && e.value <= lastSequence) find('mutation-duplicated', e.seq);
          lastSequence = e.value;
        }
        frame = e;
        replayedRevision = null;
        if (e.causes.length !== 0) find('mutation-duplicated', e.seq);
        break;
      }
      case 'synced-revision': {
        if (!frame || e.value === null) {
          find('receipt-unjournaled', e.seq);
          break;
        }
        const before: number = current ?? 1;
        if (frame.causes.length === 0) {
          if (e.value !== before && e.value !== before + 1) find('receipt-revision-gap', e.seq);
          synced.set(frame.seq, { revision: e.value, accepted: e.value > before });
          current = e.value;
        }
        frame = null;
        break;
      }
      case 'edit-receipt': {
        if (loss !== null) {
          find('loss-unrecovered', e.seq);
          loss = null;
        }
        const revision = e.value;
        const claims = frame !== null && e.causes.includes(frame.seq);
        const target = e.causes[0] ?? -1;
        const durable = synced.get(target);
        if (durable) {
          if (
            durable.revision !== revision ||
            (e.code !== 'duplicate' && durable.accepted !== (e.code === 'accepted'))
          )
            find('receipt-revision-gap', e.seq);
          synced.delete(target);
          receipts.set(e.seq, durable.revision);
          if (e.code === 'duplicate') t.duplicates++;
          else if (e.code === 'accepted' || e.code === 'no-op') {
            if (e.code === 'accepted') t.accepted++;
            else t.noOps++;
            pending = e;
          } else find('receipt-unjournaled', e.seq);
          break;
        }
        if (e.code === 'accepted' || e.code === 'no-op') {
          if (e.code === 'accepted') t.accepted += 1;
          else t.noOps += 1;
          const want: number | null =
            current === null ? null : e.code === 'accepted' ? current + 1 : current;
          if (revision === null || (want !== null && revision !== want))
            find('receipt-revision-gap', e.seq);
          if (!claims) find('receipt-unjournaled', e.seq);
          if (frame !== null && !claims) find('mutation-duplicated', frame.seq);
          frame = null;
          if (revision !== null) {
            current = revision;
            receipts.set(e.seq, revision);
          }
          pending = e;
        } else if (e.code === 'duplicate') {
          t.duplicates += 1;
          const earlier = e.causes.find((c) => receipts.get(c) === revision);
          if (earlier === undefined && claims) {
            // The first receipt of a frame whose reply was lost: it proves the revision.
            if (
              revision === null ||
              (replayedRevision !== null && revision !== replayedRevision) ||
              (current !== null && revision !== current + 1 && revision !== current)
            )
              find('receipt-revision-gap', e.seq);
            if (revision !== null) {
              current = revision;
              receipts.set(e.seq, revision);
            }
          } else {
            if (earlier === undefined) find('duplicate-unlinked', e.seq);
            // A frame that the duplicate does not claim was written for a retry: applied twice.
            if (frame !== null) find('mutation-duplicated', frame.seq);
          }
          frame = null;
        } else {
          t.refusals += 1;
          if (frame !== null) find('mutation-duplicated', frame.seq);
          frame = null;
          if (current !== null && revision !== current) find('receipt-revision-gap', e.seq);
        }
        break;
      }
      case 'save-copy': {
        if (e.code === 'saved') {
          t.saved += 1;
          if (e.value === null || (current !== null && e.value !== current))
            find('save-revision-mismatch', e.seq);
        } else t.saveRefusals += 1;
        break;
      }
      case 'replay-summary': {
        if (!opened || e.value === null || opened.value !== e.value || opened.seq + 1 !== e.seq)
          find('replay-mismatch', e.seq);
        opened = null;
        break;
      }
      case 'writer-replay': {
        opened = e;
        t.replays += 1;
        // A frame that no answer claimed yet can be part of the replay: one revision more, or the
        // same revision for a no-op.
        if (frame !== null) replayedRevision = e.value;
        const reached =
          current === null || e.value === current || (frame !== null && e.value === current + 1);
        if (e.value === null || !reached) find('replay-mismatch', e.seq);
        loss = null;
        break;
      }
    }
  }
  closeHistory();
  if (frame !== null) find('append-unanswered', frame.seq);
  for (const seq of synced.keys()) find('append-unanswered', seq);
  return Object.freeze({ source: source === null ? 'none' : (source as WriterSource), ...t });
}
