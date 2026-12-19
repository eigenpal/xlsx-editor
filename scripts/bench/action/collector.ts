// The bounded, test-side collector of action reports (`schema.ts`). A test wrapper or a probe
// (`probe.ts`) calls it; editor code never does. It records:
// - actions, with their parent, contributors, first correct response, next input and end;
// - spans of work inside an action, each with one owner, one caller and one phase, and their
//   lifecycle from `started` to one terminal state;
// - work records with a unit and a count, attributed to a span;
// - cache requests, builds, entries and charges, with a fixed summary for each read.
//
// Bounds (diagnostics.md, "Evidence boundaries"): the event lists stop at `maxEvents` records.
// `maxBytes` bounds the serialized bytes of every record of every list in the report: events,
// cases, memory, decisions, actions and cache summaries, each with its list separator. A record
// that changes after it is kept (an action, a summary) is charged its largest serialized size when
// it is admitted, so its later updates never pass the bound. Past a limit the collector drops the
// record, counts the loss and marks the report incomplete. Only the run record and the fixed
// envelope of the report are outside `maxBytes`. The kept cache summaries keep counting, so
// high-volume loops stay exact. A recorder never throws into the code that it measures, except for a programming
// error in the test itself: an identifier outside the contract.
//
// Identity: an action or a span is an ordinal of this run. An input identity is an ordinal from
// a `WeakMap`, so the collector never keeps the input alive. Times come from one monotonic clock,
// as milliseconds from the creation of the collector.

import {
  ACTION_REPORT_VERSION,
  CASE_ID_PATTERN,
  ID_PATTERN,
  LIFECYCLE_STATES,
  MISS_REASONS,
  REPORT_LIMITS,
  TERMINAL_STATES,
  type ActionRecord,
  type ActionReport,
  type CacheEventRecord,
  type CacheOutcome,
  type CacheSummaryRecord,
  type CaseRecord,
  type ChargeMethod,
  type DecisionRecord,
  type GapCode,
  type InvalidationReason,
  type LifecycleRecord,
  type LifecycleState,
  type MemoryRecord,
  type MissReason,
  type Mode,
  type Owner,
  type Phase,
  type RunRecord,
  type Unit,
  type WorkRecord,
} from './schema.ts';

/** The options of a collector. */
export interface CollectorOptions {
  readonly run: RunRecord;
  /** The records of each event list that the collector keeps. */
  readonly maxEvents?: number;
  /**
   * The serialized bytes of all records that the collector keeps in the lists of the report,
   * separators included. The run record and the report envelope are outside this bound.
   */
  readonly maxBytes?: number;
  /** A monotonic clock in milliseconds. Tests inject one. */
  readonly clock?: () => number;
  /** The actions that the collector keeps, at most `REPORT_LIMITS.records`. */
  readonly maxActions?: number;
  /** The spans that the collector keeps, at most `REPORT_LIMITS.events`. */
  readonly maxSpans?: number;
  /** The cacheable reads that get a summary, at most `REPORT_LIMITS.records`. */
  readonly maxReads?: number;
}

/**
 * The identifier of an action or a span that the collector did not keep, past its limit. Every
 * call with it is accepted and counted as a loss, so a full collector never stops the measured
 * code.
 */
export const DROPPED = -1;

/** What opens a span. */
export interface SpanInput {
  readonly owner: Owner;
  readonly caller: string;
  readonly phase: Phase;
  readonly read?: string | null;
  readonly mode?: Mode | null;
  readonly generation?: number;
  /** The spans that caused this span, for example the edit whose deferred layout it runs. */
  readonly causes?: readonly number[];
}

/** One request to a cacheable read. */
export interface CacheRequest {
  readonly owner: Owner;
  readonly read: string;
  /** The opaque ordinal of the input, from `inputId`. */
  readonly input: number;
  readonly generation?: number;
  readonly outcome: CacheOutcome;
  /** Required on a miss, refused on any other outcome. */
  readonly reason?: MissReason | null;
  readonly invalidation?: InvalidationReason | null;
  /** The items that the caller visited for this request, on a hit too. */
  readonly visits?: number;
  /** The split of `visits` into first and repeat visits of one item identity, when known. */
  readonly distinctVisits?: number;
  readonly repeatVisits?: number;
  readonly ageMs?: number | null;
  /** Attribution only. The ledger records the totals separately at admission and release. */
  readonly chargedBytes?: number;
  readonly releasedBytes?: number;
  readonly chargeMethod?: ChargeMethod;
}

/** A change to the retained entries and charges of a cacheable read. */
export interface CacheEntryChange {
  readonly owner: Owner;
  readonly read: string;
  readonly admitted?: number;
  readonly evicted?: number;
  readonly invalidated?: number;
  readonly chargedBytes?: number;
  readonly releasedBytes?: number;
  readonly chargeMethod?: ChargeMethod;
}

/** The collector of one run. Every method after `dispose` is ignored and counted as a gap. */
export interface ActionCollector {
  /** The opaque ordinal of an input identity. The collector holds no strong reference. */
  inputId(input: object): number;
  startAction(
    kind: string,
    options?: { parent?: number; contributors?: readonly number[] }
  ): number;
  /** Marks the first correct visible response or the arrival of the next input. */
  mark(action: number, point: 'firstResponse' | 'nextInput'): void;
  /** Ends an action. Spans may stay open: their later work still belongs to this action. */
  endAction(action: number, state: LifecycleState, cause?: number | null): void;
  /** A new span, or `DROPPED` past `maxSpans` or for a dropped action. */
  openSpan(action: number, input: SpanInput): number;
  /** A non-terminal transition of a span, for example `scheduled` or `resumed`. */
  transition(span: number, state: LifecycleState, cause?: number | null): void;
  closeSpan(span: number, state?: LifecycleState, cause?: number | null): void;
  work(
    span: number,
    counter: string,
    unit: Unit,
    count: number,
    options?: { read?: string | null; durationMs?: number | null }
  ): void;
  cacheRequest(span: number, request: CacheRequest): void;
  cacheBuild(
    owner: Owner,
    read: string,
    state: 'started' | 'retried' | 'completed' | 'abandoned'
  ): void;
  cacheEntries(change: CacheEntryChange): void;
  cacheLimits(
    owner: Owner,
    read: string,
    limits: { entries: number | null; bytes: number | null }
  ): void;
  addCase(record: CaseRecord): void;
  addMemory(record: MemoryRecord): void;
  addDecision(record: DecisionRecord): void;
  /** Marks the report incomplete for a reason outside the collector, for example a failed setup. */
  gap(code: GapCode): void;
  /** The spans that are open now, in opening order. */
  openSpans(): readonly number[];
  /** The action of a span, or `DROPPED` for a span that the collector did not keep. */
  actionOf(span: number): number;
  /** The report so far. It stays valid after later calls; it shares no mutable state. */
  report(): ActionReport;
  /** Drops every record. Later calls are ignored and later reports refuse. */
  dispose(): void;
  readonly disposed: boolean;
}

interface SpanState {
  readonly action: number;
  readonly input: Required<Omit<SpanInput, 'causes'>> & { readonly causes: readonly number[] };
  state: LifecycleState;
  closed: boolean;
}

interface ActionState {
  record: {
    -readonly [K in keyof ActionRecord]: ActionRecord[K];
  };
}

type MutableSummary = { -readonly [K in keyof CacheSummaryRecord]: CacheSummaryRecord[K] } & {
  missReasons: Partial<Record<MissReason, number>>;
};

const assertId = (value: string, what: string, pattern = ID_PATTERN): void => {
  if (value.length > REPORT_LIMITS.idLength || !pattern.test(value))
    throw new TypeError(`${what} is not an allowed identifier`);
};

const assertCount = (value: number, what: string): void => {
  if (!Number.isSafeInteger(value) || value < 0)
    throw new TypeError(`${what} is not a whole nonnegative number`);
};

const emptySummary = (owner: Owner, read: string): MutableSummary => ({
  owner,
  read,
  requests: 0,
  hits: 0,
  joins: 0,
  misses: 0,
  bypasses: 0,
  refusals: 0,
  missReasons: {},
  builds: 0,
  buildRetries: 0,
  buildsCompleted: 0,
  buildsAbandoned: 0,
  visits: 0,
  distinctVisits: 0,
  repeatVisits: 0,
  admitted: 0,
  evicted: 0,
  invalidated: 0,
  entries: 0,
  chargeMethod: null,
  chargedBytes: 0,
  releasedBytes: 0,
  retainedBytes: 0,
  limitEntries: null,
  limitBytes: null,
});

/**
 * A placeholder whose JSON text, 25 characters, is as long as the longest JSON text of a finite
 * number (a sign, `0.00000` and 17 digits). A record charged with it in each changeable field is
 * charged its largest size.
 */
const WIDEST_NUMBER = '0'.repeat(23);
/** The longest lifecycle state, the largest value of the changeable `state` of an action. */
const WIDEST_STATE = [...LIFECYCLE_STATES].sort((x, y) => y.length - x.length)[0]!;

/** The largest serialized size of a cache summary of `read`, as its counts grow. */
const widestSummaryBytes = (owner: Owner, read: string): number => {
  const widest: Record<string, unknown> = { ...emptySummary(owner, read) };
  for (const key of Object.keys(widest))
    if (typeof widest[key] === 'number' || widest[key] === null) widest[key] = WIDEST_NUMBER;
  widest.missReasons = Object.fromEntries(MISS_REASONS.map((r) => [r, WIDEST_NUMBER]));
  return JSON.stringify(widest).length;
};

/** The largest serialized size of `record`, an action, as its marks, end and state arrive. */
const widestActionBytes = (record: ActionRecord): number =>
  JSON.stringify({
    ...record,
    firstResponse: WIDEST_NUMBER,
    nextInput: WIDEST_NUMBER,
    end: WIDEST_NUMBER,
    state: WIDEST_STATE,
    outstanding: WIDEST_NUMBER,
  }).length;

/** `value`, a limit option, when it is a whole nonnegative number, or a programming error. */
const limitOption = (value: number | undefined, fallback: number, what: string): number => {
  if (value === undefined) return fallback;
  assertCount(value, what);
  return value;
};

const OUTCOME_FIELD: Readonly<
  Record<CacheOutcome, 'hits' | 'joins' | 'misses' | 'bypasses' | 'refusals'>
> = {
  hit: 'hits',
  join: 'joins',
  miss: 'misses',
  bypass: 'bypasses',
  refusal: 'refusals',
};

/** A new collector for one run. */
export function createActionCollector(options: CollectorOptions): ActionCollector {
  // A limit that is not a whole nonnegative number (NaN, Infinity, a fraction) would disable its
  // comparison, so it is a programming error, never an unbounded collector.
  const limit = (value: number | undefined, cap: number, what: string): number =>
    Math.min(limitOption(value, cap, what), cap);
  const maxEvents = limit(options.maxEvents, REPORT_LIMITS.events, 'maxEvents');
  const maxBytes = limitOption(options.maxBytes, REPORT_LIMITS.bytes, 'maxBytes');
  const maxActions = limit(options.maxActions, REPORT_LIMITS.records, 'maxActions');
  const maxSpans = limit(options.maxSpans, REPORT_LIMITS.events, 'maxSpans');
  const maxReads = limit(options.maxReads, REPORT_LIMITS.records, 'maxReads');
  const now = options.clock ?? (() => performance.now());
  const origin = now();
  const at = (): number => Math.max(0, now() - origin);
  assertId(options.run.fixture.id, 'run fixture', CASE_ID_PATTERN);

  let disposed = false;
  let seq = 0;
  let bytes = 0;
  const loss = { events: 0, bytes: 0 };
  const gaps = new Set<GapCode>();
  const inputs = new WeakMap<object, number>();
  let nextInput = 0;
  const actions: ActionState[] = [];
  const spans: SpanState[] = [];
  let work: WorkRecord[] = [];
  let cache: CacheEventRecord[] = [];
  let lifecycle: LifecycleRecord[] = [];
  let cases: CaseRecord[] = [];
  let memory: MemoryRecord[] = [];
  let decisions: DecisionRecord[] = [];
  let summaries = new Map<string, MutableSummary>();

  /**
   * Charges `size` serialized bytes and one list separator to the byte budget, or, when they do
   * not fit, counts one lost record of that size and charges nothing.
   */
  const charge = (size: number): boolean => {
    const cost = size + 1;
    if (bytes + cost > maxBytes) {
      loss.events += 1;
      loss.bytes += size;
      gaps.add('lost-event');
      return false;
    }
    bytes += cost;
    return true;
  };

  /** Keeps `record` in `list` when it fits, or counts it as lost. Takes one sequence number. */
  const keep = <T>(list: T[], record: T): void => {
    const size = JSON.stringify(record).length;
    if (list.length >= maxEvents) {
      loss.events += 1;
      loss.bytes += size;
      gaps.add('lost-event');
      return;
    }
    if (charge(size)) list.push(record);
  };

  /** Counts one record that the collector did not keep. */
  const lose = (): void => {
    loss.events += 1;
    gaps.add('lost-event');
  };

  /** Whether the collector still accepts calls. A call after `dispose` is a gap. */
  const live = (): boolean => {
    if (disposed) gaps.add('use-after-dispose');
    return !disposed;
  };

  /** The action of `id`, or undefined for `DROPPED`, which counts a loss. */
  const actionOf = (id: number): ActionState | undefined => {
    if (id === DROPPED) {
      lose();
      return undefined;
    }
    const a = actions[id];
    if (!a) throw new TypeError(`action ${id} does not exist`);
    return a;
  };

  /** The span of `id`, or undefined for `DROPPED`, which counts a loss. */
  const spanOf = (id: number): SpanState | undefined => {
    if (id === DROPPED) {
      lose();
      return undefined;
    }
    const s = spans[id];
    if (!s) throw new TypeError(`span ${id} does not exist`);
    return s;
  };

  /**
   * The first `REPORT_LIMITS.items` identifiers of `ids` that the collector kept, read one at a
   * time, so a long list allocates nothing. A longer list or a dropped identifier marks the
   * report incomplete.
   */
  const boundedIds = (
    ids: readonly number[] | undefined,
    exists: (id: number) => boolean
  ): number[] => {
    const out: number[] = [];
    if (!ids) return out;
    const n = ids.length;
    if (n > REPORT_LIMITS.items) gaps.add('truncated-list');
    // At most `REPORT_LIMITS.items` reads, also when every identifier is dropped.
    const reads = Math.min(n, REPORT_LIMITS.items);
    for (let i = 0; i < reads; i += 1) {
      const id = ids[i]!;
      if (id === DROPPED) gaps.add('lost-event');
      else if (exists(id)) out.push(id);
      else throw new TypeError(`identifier ${id} does not exist`);
    }
    return out;
  };

  /** The summary of a read, or undefined past `maxReads`, which counts a loss. */
  const summaryOf = (owner: Owner, read: string): MutableSummary | undefined => {
    assertId(read, 'cache read');
    const key = `${owner}|${read}`;
    let s = summaries.get(key);
    if (!s) {
      if (summaries.size >= maxReads) {
        lose();
        return undefined;
      }
      if (!charge(widestSummaryBytes(owner, read))) return undefined;
      summaries.set(key, (s = emptySummary(owner, read)));
    }
    return s;
  };

  const transitionRecord = (
    action: number,
    span: number | null,
    state: LifecycleState,
    cause: number | null,
    time: number = at()
  ): void => keep(lifecycle, { seq: seq++, action, span, state, cause, at: time });

  const collector: ActionCollector = {
    get disposed() {
      return disposed;
    },
    inputId(input) {
      let id = inputs.get(input);
      if (id === undefined) inputs.set(input, (id = nextInput++));
      return id;
    },
    startAction(kind, opts = {}) {
      assertId(kind, 'action kind');
      if (!live()) return DROPPED;
      if (actions.length >= maxActions) {
        lose();
        return DROPPED;
      }
      let parent: number | null = opts.parent ?? null;
      if (parent === DROPPED) {
        gaps.add('lost-event');
        parent = null;
      } else if (parent !== null) actionOf(parent);
      const contributors = boundedIds(opts.contributors, (c) => actions[c] !== undefined);
      const id = actions.length;
      const start = at();
      const record: ActionState['record'] = {
        id,
        parent,
        contributors,
        kind,
        start,
        firstResponse: null,
        nextInput: null,
        end: null,
        state: null,
        outstanding: 0,
      };
      if (!charge(widestActionBytes(record))) return DROPPED;
      actions.push({ record });
      transitionRecord(id, null, 'started', parent, start);
      return id;
    },
    mark(action, point) {
      if (!live()) return;
      const a = actionOf(action)?.record;
      if (!a) return;
      if (a[point] !== null) gaps.add('unpaired-event');
      else a[point] = at();
    },
    endAction(action, state, cause = null) {
      if (!TERMINAL_STATES.includes(state))
        throw new TypeError('an action ends in a terminal state');
      if (!live()) return;
      const a = actionOf(action)?.record;
      if (!a) return;
      if (a.state !== null) {
        gaps.add('unpaired-event');
        return;
      }
      a.state = state;
      a.end = at();
      transitionRecord(action, null, state, cause, a.end);
    },
    openSpan(action, input) {
      assertId(input.caller, 'span caller');
      if (input.read) assertId(input.read, 'span read');
      const generation = input.generation ?? 0;
      assertCount(generation, 'span generation');
      if (!live()) return DROPPED;
      if (!actionOf(action)) return DROPPED;
      if (spans.length >= maxSpans) {
        lose();
        return DROPPED;
      }
      const causes = boundedIds(input.causes, (c) => spans[c] !== undefined);
      const id = spans.length;
      spans.push({
        action,
        input: {
          owner: input.owner,
          caller: input.caller,
          phase: input.phase,
          read: input.read ?? null,
          mode: input.mode ?? null,
          generation,
          causes,
        },
        state: 'started',
        closed: false,
      });
      transitionRecord(action, id, 'started', causes[0] ?? null);
      return id;
    },
    transition(span, state, cause = null) {
      if (TERMINAL_STATES.includes(state))
        throw new TypeError('use closeSpan for a terminal state');
      if (!live()) return;
      const s = spanOf(span);
      if (!s) return;
      if (s.closed) gaps.add('unpaired-event');
      s.state = state;
      transitionRecord(s.action, span, state, cause);
    },
    closeSpan(span, state = 'completed', cause = null) {
      if (!TERMINAL_STATES.includes(state))
        throw new TypeError('a span closes in a terminal state');
      if (!live()) return;
      const s = spanOf(span);
      if (!s) return;
      if (s.closed) {
        gaps.add('unpaired-event');
        return;
      }
      s.closed = true;
      s.state = state;
      transitionRecord(s.action, span, state, cause);
    },
    work(span, counter, unit, count, opts = {}) {
      assertId(counter, 'work counter');
      assertCount(count, 'work count');
      if (opts.read) assertId(opts.read, 'work read');
      if (!live()) return;
      const s = spanOf(span);
      if (!s) return;
      const read = opts.read === undefined ? s.input.read : opts.read;
      if (s.closed) gaps.add('unpaired-event');
      keep(work, {
        seq: seq++,
        action: s.action,
        span,
        causes: s.input.causes,
        owner: s.input.owner,
        caller: s.input.caller,
        phase: s.input.phase,
        read,
        counter,
        mode: s.input.mode,
        generation: s.input.generation,
        unit,
        count,
        durationMs: opts.durationMs ?? null,
      });
    },
    cacheRequest(span, req) {
      const visits = req.visits ?? 0;
      const chargedBytes = req.chargedBytes ?? 0;
      const releasedBytes = req.releasedBytes ?? 0;
      assertCount(chargedBytes, 'charged bytes');
      assertCount(releasedBytes, 'released bytes');
      if ((chargedBytes || releasedBytes) && !req.chargeMethod)
        throw new TypeError('a request with a charge must name its method');
      assertId(req.read, 'cache read');
      assertCount(visits, 'cache visits');
      assertCount(req.input, 'cache input');
      if ((req.outcome === 'miss') !== (req.reason !== undefined && req.reason !== null))
        throw new TypeError('a miss, and only a miss, names its reason');
      if (req.distinctVisits !== undefined) assertCount(req.distinctVisits, 'distinct visits');
      if (req.repeatVisits !== undefined) assertCount(req.repeatVisits, 'repeat visits');
      if (!live()) return;
      const s = spanOf(span);
      if (!s) return;
      // With no summary, the event is dropped too: no event may lack its summary.
      const sum = summaryOf(req.owner, req.read);
      if (!sum) return;
      sum.requests += 1;
      sum[OUTCOME_FIELD[req.outcome]] += 1;
      if (req.reason) sum.missReasons[req.reason] = (sum.missReasons[req.reason] ?? 0) + 1;
      // Keep the split only if it accounts for every visit. Later samples cannot
      // reconstruct an identity the recorder already lost.
      const tracked = sum.distinctVisits + sum.repeatVisits === sum.visits;
      sum.visits += visits;
      if (tracked && (req.distinctVisits || req.repeatVisits)) {
        sum.distinctVisits += req.distinctVisits ?? 0;
        sum.repeatVisits += req.repeatVisits ?? 0;
      } else if (visits > 0) {
        sum.distinctVisits = 0;
        sum.repeatVisits = 0;
      }
      if (s.closed) gaps.add('unpaired-event');
      keep(cache, {
        seq: seq++,
        action: s.action,
        span,
        owner: req.owner,
        read: req.read,
        input: req.input,
        generation: req.generation ?? 0,
        outcome: req.outcome,
        reason: req.reason ?? null,
        invalidation: req.invalidation ?? null,
        visits,
        chargeMethod: req.chargeMethod ?? null,
        chargedBytes,
        releasedBytes,
        ageMs: req.ageMs ?? null,
      });
    },
    cacheBuild(owner, read, state) {
      if (!live()) return;
      const sum = summaryOf(owner, read);
      if (!sum) return;
      if (state === 'started' || state === 'retried') {
        sum.builds += 1;
        if (state === 'retried') sum.buildRetries += 1;
      } else if (state === 'completed') sum.buildsCompleted += 1;
      else sum.buildsAbandoned += 1;
    },
    cacheEntries(change) {
      const admitted = change.admitted ?? 0;
      const evicted = change.evicted ?? 0;
      const invalidated = change.invalidated ?? 0;
      const charged = change.chargedBytes ?? 0;
      const released = change.releasedBytes ?? 0;
      for (const [v, what] of [
        [admitted, 'admitted'],
        [evicted, 'evicted'],
        [invalidated, 'invalidated'],
        [charged, 'charged bytes'],
        [released, 'released bytes'],
      ] as const)
        assertCount(v, what);
      if (!live()) return;
      const sum = summaryOf(change.owner, change.read);
      if (!sum) return;
      if (change.chargeMethod !== undefined) sum.chargeMethod = change.chargeMethod;
      if ((charged || released) && sum.chargeMethod === null)
        throw new TypeError('a cache charge must name its method');
      sum.admitted += admitted;
      sum.evicted += evicted;
      sum.invalidated += invalidated;
      sum.entries += admitted - evicted - invalidated;
      sum.chargedBytes += charged;
      sum.releasedBytes += released;
      sum.retainedBytes += charged - released;
    },
    cacheLimits(owner, read, limits) {
      if (limits.entries !== null) assertCount(limits.entries, 'entry limit');
      if (limits.bytes !== null) assertCount(limits.bytes, 'byte limit');
      if (!live()) return;
      const sum = summaryOf(owner, read);
      if (!sum) return;
      sum.limitEntries = limits.entries;
      sum.limitBytes = limits.bytes;
    },
    addCase(record) {
      if (live()) keepRecord(cases, record);
    },
    addMemory(record) {
      if (live()) keepRecord(memory, record);
    },
    addDecision(record) {
      if (live()) keepRecord(decisions, record);
    },
    gap(code) {
      gaps.add(code);
    },
    actionOf(span) {
      return span === DROPPED ? DROPPED : (spans[span]?.action ?? DROPPED);
    },
    openSpans() {
      const out: number[] = [];
      spans.forEach((s, i) => {
        if (!s.closed) out.push(i);
      });
      return out;
    },
    report() {
      if (disposed) throw new Error('the collector was disposed');
      const open = collector.openSpans();
      const reportGaps = new Set(gaps);
      if (open.length > 0) reportGaps.add('open-span');
      const outstanding = new Map<number, number>();
      for (const i of open)
        outstanding.set(spans[i]!.action, (outstanding.get(spans[i]!.action) ?? 0) + 1);
      const actionRecords = actions.map(({ record }) => {
        if (record.state === null) reportGaps.add('open-action');
        return {
          ...record,
          contributors: [...record.contributors],
          outstanding: outstanding.get(record.id) ?? 0,
        };
      });
      return {
        version: ACTION_REPORT_VERSION,
        run: structuredClone(options.run),
        cases: cases.map((c) => structuredClone(c)),
        actions: actionRecords,
        work: work.map((w) => ({ ...w, causes: [...w.causes] })),
        cache: cache.map((c) => ({ ...c })),
        caches: [...summaries.values()].map((s) => ({ ...s, missReasons: { ...s.missReasons } })),
        lifecycle: lifecycle.map((l) => ({ ...l })),
        memory: memory.map((m) => ({ ...m })),
        decisions: decisions.map((d) => structuredClone(d)),
        loss: { ...loss },
        complete: reportGaps.size === 0,
        gaps: [...reportGaps].sort(),
      };
    },
    dispose() {
      // Release every list even when a later step throws: each assignment is independent.
      disposed = true;
      actions.length = 0;
      spans.length = 0;
      work = [];
      cache = [];
      lifecycle = [];
      cases = [];
      memory = [];
      decisions = [];
      summaries = new Map();
    },
  };

  /** Keeps a copy of a summary record within the record cap and the byte budget, or counts it lost. */
  function keepRecord<T>(list: T[], record: T): void {
    const size = JSON.stringify(record).length;
    if (list.length >= REPORT_LIMITS.records) {
      loss.events += 1;
      loss.bytes += size;
      gaps.add('lost-event');
      return;
    }
    if (charge(size)) list.push(structuredClone(record));
  }

  return collector;
}
