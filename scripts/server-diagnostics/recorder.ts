// The bounded causal recorder of one instrumented process
// (`openspec/changes/server-workbook-calculation/diagnostics.md`, "Explain invalidation and
// memory" and "Local cases and expected diagnoses", case 5; tasks 1.3 and 8.1). Test-side only.
//
// Rules:
// - `record` is synchronous, constant time and never throws. It returns a tagged result. A full
//   recorder drops the record and counts it, so a recorder can never delay cancellation, receipt
//   durability or reclaiming a worker. Enforcement never reads a recorder.
// - The recorder reads the clock of the author (`AUTHOR_CLOCK`). An author cannot supply a time.
//   A reading that is not finite, is negative or goes back on its clock is kept as `null`
//   (unavailable) and counted. It is never clamped into an invented time. The worker clock is
//   one clock per worker: a record with a worker subject is checked against that worker's last
//   reading only, so two workers never order each other's times.
// - Every identity passes through the run namespace (`namespace.ts`). A record holds ordinals,
//   fixed codes and bounded numbers only. A malformed input is refused and counted. The refusal
//   never echoes the input.
// - Bounds: at most `maxEvents` retained records and `maxBytes` retained serialized bytes. One
//   record slot and the bytes of the widest loss marker stay reserved, so the marker and the
//   dropped counts always fit. A dropped record still takes a sequence number, so a reader sees
//   where the gap is.
// - Reading: `readPage` returns the oldest retained records, at most `pageBytes` serialized bytes
//   with the envelope. It returns the same page until `ack` releases it. Each token acknowledges
//   once. A reader that stops reading only makes later records drop.
// - Release: `ack` clears each acknowledged entry before it subtracts the entry's bytes, so the
//   recorder holds no reference to an acknowledged record. The array of entries is compacted
//   in amortized steps, and emptied at once when nothing stays retained.

import {
  AUTHOR_CLOCK,
  AUTHORS,
  DIAGNOSTIC_LIMITS,
  EVENT_KINDS,
  KIND_CODES,
  KIND_REQUIRES,
  KIND_VALUE,
  SUBJECT_FIELDS,
  VALUE_OPTIONAL,
  SUBJECT_KIND,
  type Author,
  type Clock,
  type EventKind,
  type SubjectField,
} from './catalog.ts';
import { createRunNamespace, type NamespaceStats, type RunNamespace } from './namespace.ts';

/** One kept record. Every field is an allowlisted code, an ordinal or a bounded number. */
export interface DiagnosticEvent {
  /** The recorder sequence number. Dropped records take a number too. */
  readonly seq: number;
  readonly author: Author;
  readonly clock: Clock;
  /** Monotonic milliseconds on `clock`, or null when the reading was unavailable. */
  readonly at: number | null;
  readonly kind: EventKind;
  readonly code: string | null;
  readonly job: number | null;
  readonly attempt: number | null;
  readonly worker: number | null;
  readonly handoff: number | null;
  readonly related: number | null;
  readonly operation: number | null;
  readonly session?: number | null;
  readonly receipt?: number | null;
  readonly action: number | null;
  /** A count in the unit of the kind (`KIND_VALUE`), or null. */
  readonly value: number | null;
  /** Sequence numbers of earlier records that caused this one. */
  readonly causes: readonly number[];
  /** Request ordinals of an exact coalesced set. */
  readonly members: readonly number[];
}

/** What a boundary reports. Subject fields and members hold raw identities. */
export interface EventInput {
  readonly author: Author;
  readonly kind: EventKind;
  readonly code?: string | null;
  readonly job?: unknown;
  readonly attempt?: unknown;
  readonly worker?: unknown;
  readonly handoff?: unknown;
  readonly related?: unknown;
  readonly operation?: unknown;
  readonly session?: unknown;
  readonly receipt?: unknown;
  readonly action?: unknown;
  readonly value?: number | null;
  readonly causes?: readonly number[];
  readonly members?: readonly unknown[];
}

export type RecordResult =
  | { readonly ok: true; readonly seq: number }
  | {
      readonly ok: false;
      readonly reason: 'dropped-events' | 'dropped-bytes';
      readonly seq: number;
    }
  | {
      readonly ok: false;
      readonly reason: 'invalid' | 'namespace-full' | 'closed';
      readonly seq: null;
    };

/** The loss and refusal counts so far. They travel on every page. */
export interface LossMarker {
  readonly events: number;
  readonly bytes: number;
  /** Malformed or unmappable inputs, which took no sequence number. */
  readonly refused: number;
  /** Clock readings kept as unavailable. */
  readonly unclocked: number;
}

export interface Page {
  /** The single-use acknowledgement token of this page. */
  readonly token: number;
  readonly events: readonly DiagnosticEvent[];
  readonly loss: LossMarker;
  /** The next sequence number. Records below it were kept, dropped or are on a later page. */
  readonly next: number;
  /** False once any record was dropped, refused or unclocked. */
  readonly complete: boolean;
}

export interface RecorderStats {
  readonly kept: number;
  readonly retainedEvents: number;
  readonly retainedBytes: number;
  readonly peakRetainedBytes: number;
  /** The serialized bytes of every kept record. */
  readonly chargedBytes: number;
  /** The causes and members of every kept record. */
  readonly links: number;
  readonly loss: LossMarker;
  readonly afterClose: number;
  readonly next: number;
  readonly namespace: NamespaceStats;
  readonly closed: boolean;
}

export interface Recorder {
  record(input: EventInput): RecordResult;
  readPage(maxBytes?: number): Page;
  ack(
    token: number
  ): { readonly ok: true } | { readonly ok: false; readonly reason: 'stale-token' };
  stats(): RecorderStats;
  /** Releases every retained record. Later records refuse with `closed`. */
  close(): void;
}

export interface RecorderOptions {
  /** One monotonic clock in milliseconds for each process. Tests inject manual clocks. */
  readonly clocks: Readonly<Record<Clock, () => number>>;
  readonly maxEvents?: number;
  readonly maxBytes?: number;
  readonly namespace?: RunNamespace;
}

/** As long as the longest JSON text of a finite number. */
const WIDEST_NUMBER = -1.2345678901234567e-300;
/** The widest loss marker, charged in advance so that it always fits. */
const WIDEST_MARKER: LossMarker = {
  events: WIDEST_NUMBER,
  bytes: WIDEST_NUMBER,
  refused: WIDEST_NUMBER,
  unclocked: WIDEST_NUMBER,
};
/** The serialized bytes of the widest page envelope with no records. */
const ENVELOPE_BYTES = JSON.stringify({
  token: WIDEST_NUMBER,
  events: [],
  loss: WIDEST_MARKER,
  next: WIDEST_NUMBER,
  complete: false,
}).length;
/** The bytes that stay reserved in the recorder for the marker. */
export const MARKER_RESERVE_BYTES = JSON.stringify(WIDEST_MARKER).length;
/** The smallest page a reader can ask for: an envelope and one record of the widest kind. */
export const MIN_PAGE_BYTES = 4096;

/** The serialized bytes of a page. */
export const pageBytes = (page: Page): number => JSON.stringify(page).length;

const isCount = (v: unknown): v is number =>
  typeof v === 'number' && Number.isSafeInteger(v) && v >= 0;

/** Whether `value` fits the unit of `kind` (`KIND_VALUE`, `VALUE_OPTIONAL`). */
function validValue(kind: EventKind, value: unknown): boolean {
  const unit = KIND_VALUE[kind];
  if (value === null) return unit === 'none' || VALUE_OPTIONAL.includes(kind);
  if (unit === 'none') return false;
  if (unit === 'ms') return typeof value === 'number' && Number.isFinite(value) && value >= 0;
  return isCount(value);
}

function boundedOption(
  value: number | undefined,
  cap: number,
  floor: number,
  what: string
): number {
  if (value === undefined) return cap;
  if (!Number.isSafeInteger(value) || value < floor || value > cap)
    throw new TypeError(`${what} is outside ${floor} to ${cap}`);
  return value;
}

/** A new recorder for one instrumented process. */
export function createRecorder(options: RecorderOptions): Recorder {
  const maxEvents = boundedOption(options.maxEvents, DIAGNOSTIC_LIMITS.events, 2, 'maxEvents');
  const maxBytes = boundedOption(
    options.maxBytes,
    DIAGNOSTIC_LIMITS.bytes,
    MARKER_RESERVE_BYTES + MIN_PAGE_BYTES,
    'maxBytes'
  );
  // One slot and the marker bytes stay reserved.
  const eventCapacity = maxEvents - 1;
  const byteCapacity = maxBytes - MARKER_RESERVE_BYTES;
  const namespace = options.namespace ?? createRunNamespace();
  const clocks = options.clocks;
  // The last reading of each clock. Each worker has its own clock, keyed by its ordinal.
  const lastReading = new Map<string, number>();

  let closed = false;
  let seq = 0;
  let kept = 0;
  let chargedBytes = 0;
  let links = 0;
  let afterClose = 0;
  const loss = { events: 0, bytes: 0, refused: 0, unclocked: 0 };
  // Entries before `head` were acknowledged: each is `undefined`, never a record.
  let retained: ({ event: DiagnosticEvent; bytes: number } | undefined)[] = [];
  let head = 0;
  let retainedBytes = 0;
  let peakRetainedBytes = 0;
  let nextToken = 1;
  let outstanding: { page: Page; count: number; bytes: number } | null = null;

  const marker = (): LossMarker => Object.freeze({ ...loss });

  const read = (clock: Clock, worker: number | null): number | null => {
    let reading: unknown;
    try {
      reading = clocks[clock]();
    } catch {
      reading = undefined;
    }
    const key = clock === 'worker' && worker !== null ? `worker:${worker}` : clock;
    const last = lastReading.get(key) ?? 0;
    if (typeof reading !== 'number' || !Number.isFinite(reading) || reading < last) {
      loss.unclocked += 1;
      return null;
    }
    lastReading.set(key, reading);
    return reading;
  };

  const refuse = (reason: 'invalid' | 'namespace-full'): RecordResult => {
    loss.refused += 1;
    return { ok: false, reason, seq: null };
  };

  /** The ordinals of the subject fields, or a refusal. */
  const subjects = (
    input: EventInput
  ): Record<SubjectField, number | null> | 'invalid' | 'namespace-full' => {
    const out = Object.create(null) as Record<SubjectField, number | null>;
    const required = KIND_REQUIRES[input.kind];
    for (const field of SUBJECT_FIELDS) {
      const raw = input[field];
      if (raw === undefined || raw === null) {
        if (required.includes(field)) return 'invalid';
        // Writer-only links do not enlarge unrelated worker and admission records.
        if (field === 'session' || field === 'receipt') continue;
        out[field] = null;
        continue;
      }
      const mapped = namespace.ordinal(SUBJECT_KIND[field], raw);
      if (!mapped.ok) return mapped.reason === 'namespace-full' ? 'namespace-full' : 'invalid';
      out[field] = mapped.ordinal;
    }
    return out;
  };

  const validCauses = (causes: readonly number[] | undefined): readonly number[] | null => {
    if (causes === undefined) return [];
    if (!Array.isArray(causes) || causes.length > DIAGNOSTIC_LIMITS.links) return null;
    const seen = new Set<number>();
    for (const c of causes) {
      if (!isCount(c) || c >= seq || seen.has(c)) return null;
      seen.add(c);
    }
    return [...causes].sort((a, b) => a - b);
  };

  return {
    record(input) {
      if (closed) {
        afterClose += 1;
        return { ok: false, reason: 'closed', seq: null };
      }
      if (
        input === null ||
        typeof input !== 'object' ||
        !(AUTHORS as readonly string[]).includes(input.author) ||
        !(EVENT_KINDS as readonly string[]).includes(input.kind)
      )
        return refuse('invalid');
      const kind = input.kind;
      const codes = KIND_CODES[kind];
      const code = input.code ?? null;
      if (codes.length === 0 ? code !== null : typeof code !== 'string' || !codes.includes(code))
        return refuse('invalid');
      const value = input.value ?? null;
      if (!validValue(kind, value)) return refuse('invalid');
      const causes = validCauses(input.causes);
      if (causes === null) return refuse('invalid');
      // Members name an exact coalesced set: only `coalesce` with code `exact`, one per counted
      // request. A contiguous or incomplete set has a count and no invented membership.
      const rawMembers = input.members ?? [];
      if (!Array.isArray(rawMembers) || rawMembers.length > DIAGNOSTIC_LIMITS.links)
        return refuse('invalid');
      if (kind === 'coalesce') {
        if (value === null || value < 1) return refuse('invalid');
        if (code === 'exact' ? rawMembers.length !== value : rawMembers.length !== 0)
          return refuse('invalid');
      } else if (rawMembers.length !== 0) return refuse('invalid');
      const ids = subjects(input);
      if (ids === 'invalid' || ids === 'namespace-full') return refuse(ids);
      const members: number[] = [];
      for (const m of rawMembers) {
        const mapped = namespace.ordinal('request', m);
        if (!mapped.ok)
          return refuse(mapped.reason === 'namespace-full' ? 'namespace-full' : 'invalid');
        if (members.includes(mapped.ordinal)) return refuse('invalid');
        members.push(mapped.ordinal);
      }
      members.sort((a, b) => a - b);

      const clock = AUTHOR_CLOCK[input.author];
      const event: DiagnosticEvent = Object.freeze({
        seq,
        author: input.author,
        clock,
        at: read(clock, ids.worker),
        kind,
        code,
        ...ids,
        value,
        causes: Object.freeze(causes),
        members: Object.freeze(members),
      });
      seq += 1;
      const bytes = JSON.stringify(event).length;
      if (retained.length - head >= eventCapacity) {
        loss.events += 1;
        loss.bytes += bytes;
        return { ok: false, reason: 'dropped-events', seq: event.seq };
      }
      if (retainedBytes + bytes > byteCapacity) {
        loss.events += 1;
        loss.bytes += bytes;
        return { ok: false, reason: 'dropped-bytes', seq: event.seq };
      }
      retained.push({ event, bytes });
      retainedBytes += bytes;
      peakRetainedBytes = Math.max(peakRetainedBytes, retainedBytes);
      kept += 1;
      chargedBytes += bytes;
      links += causes.length + members.length;
      return { ok: true, seq: event.seq };
    },

    readPage(limit = DIAGNOSTIC_LIMITS.pageBytes) {
      if (
        !Number.isSafeInteger(limit) ||
        limit < MIN_PAGE_BYTES ||
        limit > DIAGNOSTIC_LIMITS.pageBytes
      )
        throw new TypeError('page size is outside the page limits');
      if (outstanding !== null) return outstanding.page;
      const events: DiagnosticEvent[] = [];
      let size = ENVELOPE_BYTES;
      let bytes = 0;
      for (let i = head; i < retained.length; i += 1) {
        const r = retained[i]!;
        // One separator for each record after the first.
        const cost = r.bytes + (events.length > 0 ? 1 : 0);
        if (size + cost > limit) break;
        size += cost;
        bytes += r.bytes;
        events.push(r.event);
      }
      const page: Page = Object.freeze({
        token: nextToken,
        events: Object.freeze(events),
        loss: marker(),
        next: seq,
        complete: loss.events === 0 && loss.refused === 0 && loss.unclocked === 0,
      });
      nextToken += 1;
      outstanding = { page, count: events.length, bytes };
      return page;
    },

    ack(token) {
      if (outstanding === null || token !== outstanding.page.token)
        return { ok: false, reason: 'stale-token' };
      const count = outstanding.count;
      outstanding = null;
      // Release each record, then subtract its charge.
      for (let i = 0; i < count; i += 1) {
        const entry = retained[head];
        retained[head] = undefined;
        head += 1;
        retainedBytes -= entry?.bytes ?? 0;
      }
      if (head === retained.length) {
        retained = [];
        head = 0;
      } else if (head > 1024 && head * 2 > retained.length) {
        retained = retained.slice(head);
        head = 0;
      }
      return { ok: true };
    },

    stats() {
      return Object.freeze({
        kept,
        retainedEvents: retained.length - head,
        retainedBytes,
        peakRetainedBytes,
        chargedBytes,
        links,
        loss: marker(),
        afterClose,
        next: seq,
        namespace: namespace.stats(),
        closed,
      });
    },

    close() {
      closed = true;
      retained = [];
      head = 0;
      retainedBytes = 0;
      outstanding = null;
      namespace.close();
    },
  };
}

/** Everything that a reader collected from one recorder, in sequence order. */
export interface Collected {
  readonly events: readonly DiagnosticEvent[];
  readonly loss: LossMarker;
  /** The sequence numbers issued, kept or dropped. */
  readonly next: number;
  readonly pages: number;
  readonly namespaceFull: number;
}

/**
 * Reads and acknowledges every retained page: the test-side reader. `maxPages` bounds the loop.
 * A recorder that keeps growing while it is read ends at the bound, and the collection says so
 * through `next`.
 *
 * A page that an earlier reader took and never acknowledged comes back first, with the loss
 * marker of its own read time. So an empty page ends the loop only when nothing stays retained,
 * and the loss and `next` come from the recorder after the last read, never from an old page.
 */
export function collect(recorder: Recorder, maxPages = 1024): Collected {
  const events: DiagnosticEvent[] = [];
  let pages = 0;
  while (pages < maxPages) {
    const page = recorder.readPage();
    pages += 1;
    events.push(...page.events);
    recorder.ack(page.token);
    if (page.events.length === 0 && recorder.stats().retainedEvents === 0) break;
  }
  const stats = recorder.stats();
  return Object.freeze({
    events: Object.freeze(events),
    loss: stats.loss,
    next: stats.next,
    pages,
    namespaceFull: stats.namespace.refusedFull,
  });
}
