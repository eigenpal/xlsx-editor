// The bounded, content-free calculation trace of one instrumented process
// (`openspec/changes/server-workbook-calculation/diagnostics.md`, "Correlation without
// authority" and "Explain invalidation and memory"; task 8.3). Test-side only.
//
// Rules, as the worker recorder (`../recorder.ts`):
// - Each call is synchronous, constant time and never throws. It returns a tagged result. A full
//   trace drops the record and counts it, so the trace can never delay cancellation, receipt
//   durability or reclaiming a worker. Nothing in production reads a trace.
// - A record holds a fixed kind and code (`vocabulary.ts`), run-local ordinals and bounded counts.
//   Actions, requests and revisions pass through the run namespace (`../namespace.ts`). A result
//   generation, as a wire key or a number, maps to a private ordinal and its raw form is never
//   kept in a record. A malformed input is refused and counted, and the refusal never echoes it.
// - Revision ordinals keep the order of the edit revisions: a revision lower than one already
//   seen is refused when it is new, so a check can compare two revision ordinals.
// - Bounds: at most `maxRecords` retained records and `maxBytes` retained serialized bytes. One
//   record slot and the bytes of the widest loss marker stay reserved. A dropped record takes a
//   sequence number, so a reader sees the gap. A record keeps at most `TRACE_LIMITS.links`
//   causes; a record with more counts the rest as `unlinked`, and the evidence is incomplete.
// - Reading: `page` returns the oldest retained records, at most `pageBytes` serialized bytes
//   with the envelope, and the same page until `ack` releases it.
//
// The kinds of record and the boundaries that write them:
// - `receipt`: the writer answer of one edit, at its edit revision.
// - `graph` and `invalidate`: the dependency index after a change: its route and work, then why
//   formulas lost their proof, with the counts of dirty and invalidated formulas.
// - `request` and `join`: who asked for results, and a request that joined a proven result or a
//   pending run instead of starting work.
// - `prepared` (observed): the counts of a run as the harness saw it inside the worker.
//   `reply` (prepared on the wire): the counts that the worker sent in its calculation reply,
//   decoded by `workbook-wire/calculation-reply.ts`. `reply-failure`: a decoded failure.
// - `publish`: the end of a prepared run. `read`: what a reader got from a published result.

import { createRunNamespace, isPositiveId, type RunNamespace } from '../namespace.ts';
import {
  CALCULATION_REPLY_MAX_WORK,
  decodeCalculationReply,
} from '../../../packages/server/src/workbook-wire/calculation-reply';
import {
  CALCULATION_TRACE_VERSION,
  KIND_RULES,
  TRACE_KINDS,
  TRACE_LIMITS,
  TRACE_SOURCES,
  TRACE_SUBJECTS,
  type TraceKind,
  type TraceSource,
  type TraceSubject,
} from './vocabulary.ts';

/** One kept record. Every field is an allowlisted code, an ordinal or a bounded count. */
export interface TraceRecord {
  readonly seq: number;
  readonly source: TraceSource;
  readonly kind: TraceKind;
  readonly code: string;
  /** Monotonic milliseconds on the trace clock, or null when the reading was unavailable. */
  readonly at: number | null;
  readonly action: number | null;
  readonly request: number | null;
  readonly revision: number | null;
  readonly generation: number | null;
  /** Exactly the count fields of the kind, each a bounded count. */
  readonly counts: Readonly<Record<string, number>>;
  /** Sequence numbers of earlier records that caused this one, ascending. */
  readonly causes: readonly number[];
  /** Causes past the link limit that the record could not name. */
  readonly unlinked: number;
}

/** What a boundary reports. Subjects hold raw identities; the trace maps them. */
export interface TraceInput {
  readonly source: TraceSource;
  readonly kind: TraceKind;
  readonly code: string;
  readonly action?: unknown;
  readonly request?: unknown;
  readonly revision?: unknown;
  /** A result identity. Synthetic records can use a distinct positive number or hex key. */
  readonly generation?: unknown;
  readonly counts?: Readonly<Record<string, number>>;
  readonly causes?: readonly number[];
}

export type TraceResult =
  | { readonly ok: true; readonly seq: number }
  | { readonly ok: false; readonly reason: 'dropped'; readonly seq: number }
  | {
      readonly ok: false;
      readonly reason: 'invalid' | 'namespace-full' | 'closed';
      readonly seq: null;
    };

/** The loss and refusal counts so far. They travel on every page. */
export interface TraceLoss {
  readonly records: number;
  readonly bytes: number;
  readonly refused: number;
  readonly unclocked: number;
  /** Records that kept fewer causes than they had. */
  readonly unlinked: number;
}

export interface TracePage {
  readonly version: typeof CALCULATION_TRACE_VERSION;
  readonly token: number;
  readonly records: readonly TraceRecord[];
  readonly loss: TraceLoss;
  readonly next: number;
  /** False once any record was dropped, refused, unclocked or unlinked. */
  readonly complete: boolean;
}

export interface TraceStats {
  readonly kept: number;
  readonly retainedRecords: number;
  readonly retainedBytes: number;
  readonly peakRetainedBytes: number;
  readonly loss: TraceLoss;
  readonly next: number;
  readonly generations: number;
  readonly closed: boolean;
}

/** The scope of a decoded reply: the request and the prepared record it answers. */
export interface ReplyScope {
  readonly request: unknown;
  readonly causes?: readonly number[];
}

export interface CalculationTrace {
  record(input: TraceInput): TraceResult;
  /** Decodes a calculation reply and records its counts or its failure. */
  reply(bytes: unknown, scope: ReplyScope): TraceResult;
  page(maxBytes?: number): TracePage;
  ack(token: number): boolean;
  stats(): TraceStats;
  close(): void;
}

export interface TraceOptions {
  /** One monotonic clock in milliseconds. Tests inject a manual clock. */
  readonly clock?: () => number;
  readonly maxRecords?: number;
  readonly maxBytes?: number;
  readonly namespace?: RunNamespace;
}

const WIDEST = -1.2345678901234567e-300;
const WIDEST_LOSS: TraceLoss = {
  records: WIDEST,
  bytes: WIDEST,
  refused: WIDEST,
  unclocked: WIDEST,
  unlinked: WIDEST,
};
const ENVELOPE_BYTES = JSON.stringify({
  version: CALCULATION_TRACE_VERSION,
  token: WIDEST,
  records: [],
  loss: WIDEST_LOSS,
  next: WIDEST,
  complete: false,
}).length;
/** The bytes that stay reserved for the loss marker. */
export const TRACE_MARKER_BYTES = JSON.stringify(WIDEST_LOSS).length;
/** The smallest page a reader can ask for. */
export const MIN_TRACE_PAGE_BYTES = 4096;

const isCount = (v: unknown): v is number =>
  typeof v === 'number' && Number.isSafeInteger(v) && v >= 0 && v <= CALCULATION_REPLY_MAX_WORK;

const GENERATION_PATTERN = /^[0-9a-f]{1,64}$/;

function option(value: number | undefined, cap: number, floor: number, what: string): number {
  if (value === undefined) return cap;
  if (!Number.isSafeInteger(value) || value < floor || value > cap)
    throw new TypeError(`${what} is outside ${floor} to ${cap}`);
  return value;
}

/** Reads `key` of `value` once; a getter that throws gives `undefined`. */
function field(value: unknown, key: string): unknown {
  try {
    return value !== null && typeof value === 'object'
      ? (value as Record<string, unknown>)[key]
      : undefined;
  } catch {
    return undefined;
  }
}

/** The writer can reuse its generation across publications and its sequence after recovery.
 * Keep the full identity private. Only its ordinal leaves this process. */
function publicationKey(raw: unknown): string | null {
  if (isPositiveId(raw)) return `n${raw}`;
  if (typeof raw === 'string' && GENERATION_PATTERN.test(raw)) return `h${raw}`;
  const generation = field(raw, 'generation');
  const writerToken = field(raw, 'writerToken');
  const revision = field(raw, 'revision');
  const resultSequence = field(raw, 'resultSequence');
  if (
    typeof generation !== 'string' ||
    !/^[0-9a-f]{32}$/.test(generation) ||
    !isPositiveId(writerToken) ||
    !isPositiveId(revision) ||
    !isPositiveId(resultSequence)
  )
    return null;
  return `p${generation}:${writerToken}:${revision}:${resultSequence}`;
}

/** A new calculation trace for one instrumented process. */
export function createCalculationTrace(options: TraceOptions = {}): CalculationTrace {
  const maxRecords = option(options.maxRecords, TRACE_LIMITS.records, 2, 'maxRecords');
  const maxBytes = option(
    options.maxBytes,
    TRACE_LIMITS.bytes,
    TRACE_MARKER_BYTES + MIN_TRACE_PAGE_BYTES,
    'maxBytes'
  );
  const recordCapacity = maxRecords - 1;
  const byteCapacity = maxBytes - TRACE_MARKER_BYTES;
  const namespace = options.namespace ?? createRunNamespace();
  const clock = options.clock;
  const generations = new Map<string, number>();
  let lastRevision = 0;
  let lastReading = 0;
  let closed = false;
  let seq = 0;
  let kept = 0;
  const loss = { records: 0, bytes: 0, refused: 0, unclocked: 0, unlinked: 0 };
  let retained: ({ record: TraceRecord; bytes: number } | undefined)[] = [];
  let head = 0;
  let retainedBytes = 0;
  let peakRetainedBytes = 0;
  let nextToken = 1;
  let outstanding: { page: TracePage; count: number } | null = null;

  const marker = (): TraceLoss => Object.freeze({ ...loss });
  const refuse = (reason: 'invalid' | 'namespace-full'): TraceResult => {
    loss.refused += 1;
    return { ok: false, reason, seq: null };
  };

  const read = (): number | null => {
    if (clock === undefined) return null;
    let reading: unknown;
    try {
      reading = clock();
    } catch {
      reading = undefined;
    }
    if (typeof reading !== 'number' || !Number.isFinite(reading) || reading < lastReading) {
      loss.unclocked += 1;
      return null;
    }
    lastReading = reading;
    return reading;
  };

  /** The ordinal of one subject, null when absent, or a refusal. */
  const ordinal = (
    subject: TraceSubject,
    raw: unknown
  ): number | null | 'invalid' | 'namespace-full' => {
    if (raw === undefined || raw === null) return null;
    if (subject === 'generation') {
      const key = publicationKey(raw);
      if (key === null) return 'invalid';
      const found = generations.get(key);
      if (found !== undefined) return found;
      if (generations.size >= TRACE_LIMITS.generations) return 'namespace-full';
      generations.set(key, generations.size + 1);
      return generations.size;
    }
    if (subject === 'revision') {
      if (!isPositiveId(raw)) return 'invalid';
      const known = namespace.peek('revision', raw);
      if (known !== null) return known;
      // A new revision below a known one would break the order of revision ordinals.
      if (raw < lastRevision) return 'invalid';
    }
    const mapped = namespace.ordinal(subject, raw);
    if (!mapped.ok) return mapped.reason === 'namespace-full' ? 'namespace-full' : 'invalid';
    if (subject === 'revision') lastRevision = raw as number;
    return mapped.ordinal;
  };

  function record(input: TraceInput): TraceResult {
    if (closed) return { ok: false, reason: 'closed', seq: null };
    const kind = field(input, 'kind');
    const source = field(input, 'source');
    const code = field(input, 'code');
    if (
      typeof kind !== 'string' ||
      !(TRACE_KINDS as readonly string[]).includes(kind) ||
      !(TRACE_SOURCES as readonly string[]).includes(source as string)
    )
      return refuse('invalid');
    const rule = KIND_RULES[kind as TraceKind];
    if (!rule.sources.includes(source as TraceSource)) return refuse('invalid');
    if (typeof code !== 'string' || !rule.codes.includes(code)) return refuse('invalid');
    // Counts: only the fields of the kind, each bounded; an absent field is 0.
    const rawCounts = field(input, 'counts') ?? {};
    if (rawCounts === null || typeof rawCounts !== 'object') return refuse('invalid');
    const counts = Object.create(null) as Record<string, number>;
    let given = 0;
    for (const name of rule.fields) {
      const n = field(rawCounts, name);
      if (n === undefined) {
        counts[name] = 0;
        continue;
      }
      if (!isCount(n)) return refuse('invalid');
      counts[name] = n;
      given += 1;
    }
    let keys: string[];
    try {
      keys = Object.keys(rawCounts);
    } catch {
      return refuse('invalid');
    }
    if (keys.length !== given) return refuse('invalid');
    // Causes: earlier sequence numbers, distinct; past the limit they only count.
    const rawCauses = field(input, 'causes') ?? [];
    if (!Array.isArray(rawCauses) || rawCauses.length > TRACE_LIMITS.records)
      return refuse('invalid');
    const causes = new Set<number>();
    for (const c of rawCauses) {
      if (!Number.isSafeInteger(c) || c < 0 || c >= seq || causes.has(c)) return refuse('invalid');
      causes.add(c);
    }
    const sorted = [...causes].sort((a, b) => a - b);
    const unlinked = Math.max(0, sorted.length - TRACE_LIMITS.links);
    const subjects = Object.create(null) as Record<TraceSubject, number | null>;
    for (const subject of TRACE_SUBJECTS) {
      const mapped = ordinal(subject, field(input, subject));
      if (mapped === 'invalid' || mapped === 'namespace-full') return refuse(mapped);
      if (mapped === null && rule.requires.includes(subject)) return refuse('invalid');
      subjects[subject] = mapped;
    }
    if (unlinked > 0) loss.unlinked += 1;
    const entry: TraceRecord = Object.freeze({
      seq,
      source: source as TraceSource,
      kind: kind as TraceKind,
      code,
      at: read(),
      ...subjects,
      counts: Object.freeze({ ...counts }),
      // The newest causes are kept: they are the nearest producers.
      causes: Object.freeze(sorted.slice(unlinked)),
      unlinked,
    });
    seq += 1;
    const bytes = JSON.stringify(entry).length;
    if (retained.length - head >= recordCapacity || retainedBytes + bytes > byteCapacity) {
      loss.records += 1;
      loss.bytes += bytes;
      return { ok: false, reason: 'dropped', seq: entry.seq };
    }
    retained.push({ record: entry, bytes });
    retainedBytes += bytes;
    peakRetainedBytes = Math.max(peakRetainedBytes, retainedBytes);
    kept += 1;
    return { ok: true, seq: entry.seq };
  }

  return {
    record,

    reply(bytes, scope) {
      if (closed) return { ok: false, reason: 'closed', seq: null };
      const decoded = decodeCalculationReply(bytes);
      if (decoded === null) return refuse('invalid');
      const request = field(scope, 'request');
      const causes = field(scope, 'causes') as readonly number[] | undefined;
      if (decoded.ok)
        return record({
          source: 'reply',
          kind: 'reply',
          code: decoded.run,
          request,
          revision: decoded.revision,
          generation: decoded,
          counts: decoded.counts as unknown as Record<string, number>,
          causes,
        });
      return record({
        source: 'reply',
        kind: 'reply-failure',
        code: decoded.code,
        request,
        revision: decoded.revision,
        causes,
      });
    },

    page(limit = TRACE_LIMITS.pageBytes) {
      if (
        !Number.isSafeInteger(limit) ||
        limit < MIN_TRACE_PAGE_BYTES ||
        limit > TRACE_LIMITS.pageBytes
      )
        throw new TypeError('page size is outside the page limits');
      if (outstanding !== null) return outstanding.page;
      const records: TraceRecord[] = [];
      let size = ENVELOPE_BYTES;
      for (let i = head; i < retained.length; i += 1) {
        const r = retained[i]!;
        const cost = r.bytes + (records.length > 0 ? 1 : 0);
        if (size + cost > limit) break;
        size += cost;
        records.push(r.record);
      }
      const page: TracePage = Object.freeze({
        version: CALCULATION_TRACE_VERSION,
        token: nextToken,
        records: Object.freeze(records),
        loss: marker(),
        next: seq,
        complete:
          loss.records === 0 && loss.refused === 0 && loss.unclocked === 0 && loss.unlinked === 0,
      });
      nextToken += 1;
      outstanding = { page, count: records.length };
      return page;
    },

    ack(token) {
      if (outstanding === null || token !== outstanding.page.token) return false;
      const count = outstanding.count;
      outstanding = null;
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
      return true;
    },

    stats() {
      return Object.freeze({
        kept,
        retainedRecords: retained.length - head,
        retainedBytes,
        peakRetainedBytes,
        loss: marker(),
        next: seq,
        generations: generations.size,
        closed,
      });
    },

    close() {
      closed = true;
      retained = [];
      head = 0;
      retainedBytes = 0;
      outstanding = null;
      generations.clear();
      namespace.close();
    },
  };
}

/** Every record that a reader collected from one trace, in sequence order. */
export interface CollectedTrace {
  readonly records: readonly TraceRecord[];
  readonly loss: TraceLoss;
  readonly next: number;
  readonly pages: number;
  readonly complete: boolean;
}

/** Reads and acknowledges every retained page. `maxPages` bounds the loop. */
export function collectTrace(trace: CalculationTrace, maxPages = 1024): CollectedTrace {
  const records: TraceRecord[] = [];
  let pages = 0;
  let received = true;
  while (pages < maxPages) {
    const page = trace.page();
    pages += 1;
    records.push(...page.records);
    if (!trace.ack(page.token)) {
      received = false;
      break;
    }
    if (page.records.length === 0 && trace.stats().retainedRecords === 0) break;
  }
  const stats = trace.stats();
  const { loss } = stats;
  return Object.freeze({
    records: Object.freeze(records),
    loss,
    next: stats.next,
    pages,
    complete:
      received &&
      !stats.closed &&
      records.length === stats.next &&
      records.every((record, i) => record.seq === i) &&
      loss.records === 0 &&
      loss.refused === 0 &&
      loss.unclocked === 0 &&
      loss.unlinked === 0 &&
      stats.retainedRecords === 0,
  });
}
