// The arithmetic check of an action report, after its shape check (`validate.ts`). It follows
// diagnostics.md, "Evidence a developer or agent can read": a contradictory report is refused
// even when every count stays below its limit. A reader runs `validateReport` and then
// `reconcile` before it compares, formats or publishes a report; `checkReport` runs both.
//
// The checks:
// - Sequence: the sequence numbers of `work`, `cache` and `lifecycle` are unique and increase
//   inside each list. With no loss, they are exactly 0 to n - 1, so a dropped record shows as a
//   gap. With a loss, no number reaches past the kept and the lost records together.
// - Identity: action IDs are unique and equal to their position; a parent or a contributor is
//   an earlier action; each record names an action that exists; a span starts once, belongs to
//   one action, and ends at most once; work and cache records name a started span of the same
//   action, between its start and its end. The work records of one span repeat the owner,
//   caller, phase, mode, generation and causes of the span, which the span start record and the
//   collector fix once (`collector.ts`), so work cannot move to an unrelated span.
// - Causes: a cause is a span of this producer that opened before the span that it causes, so
//   a cause never names itself, a later span or a span that does not exist. A cause can belong
//   to another action: shared and deferred work links to each contributor. Work in another
//   process links through its own send and receive spans (`../../../openspec/changes/
//   server-workbook-calculation/diagnostics.md`), never through an ordinal of this report. The
//   start record of a span names its first cause. A lifecycle cause names an action or a span
//   that started before the record.
// - Lifecycle: with no loss, each action has exactly one start record and, once it ends, exactly
//   one end record, in that order, whose time and state equal the action; a second start in
//   place of an end is refused. The start record of an action names its parent. A span starts
//   after its action starts. A span can stay open after its action ends, and its later work
//   still belongs to the action. A span that starts after its action ended is a continuation:
//   it names a cause span of the same action that started while the action was open, directly
//   or through other continuations. A first response comes at or before the end of its action.
//   Span identifiers are consecutive ordinals. Lifecycle times never go back.
// - Completeness: a loss, an open span or an open action makes the report incomplete, and an
//   incomplete report names its gaps. A report that says it is complete has none.
// - Cache totals: requests equal the sum of the outcomes; miss reasons add up to the misses; a
//   join needs a build; started builds equal completed plus abandoned builds when no work is
//   outstanding; an admitted entry comes from a completed build; visits equal distinct plus
//   repeat visits when the read splits them; entries equal admitted minus evicted minus
//   invalidated entries; retained bytes equal charged minus released bytes; entries and bytes
//   stay within their limits. A cache event with a charge names its charge method, and the
//   charges of the events of a read stay within its summary. With no loss, the cache events of
//   a read add up to its summary for each outcome and each miss reason, and a join shares the
//   build of an earlier miss of the same input and generation.
// - Units: one counter of one read always has one unit.
// - Totals: a sum that passes `Number.MAX_SAFE_INTEGER` is refused, so an overflow cannot make
//   two totals look equal.

import {
  CACHE_OUTCOMES,
  MISS_REASONS,
  TERMINAL_STATES,
  type ActionReport,
  type CacheOutcome,
  type MissReason,
  type WorkRecord,
} from './schema.ts';
import { validateReport, type CheckResult } from './validate.ts';

/** The errors that one check returns at most. */
const MAX_ERRORS = 50;

/** The fields that every work record of one span repeats from the span. */
interface SpanIdentity {
  readonly owner: string;
  readonly caller: string;
  readonly phase: string;
  readonly mode: string | null;
  readonly generation: number;
  readonly causes: readonly number[];
}

const sameIdentity = (a: SpanIdentity, w: WorkRecord): boolean =>
  a.owner === w.owner &&
  a.caller === w.caller &&
  a.phase === w.phase &&
  a.mode === w.mode &&
  a.generation === w.generation &&
  a.causes.length === w.causes.length &&
  a.causes.every((c, i) => c === w.causes[i]);

/** The arithmetic errors of a report whose shape passed `validateReport`. */
export function reconcile(report: ActionReport): CheckResult {
  const errors: string[] = [];
  const fail = (msg: string): void => {
    if (errors.length < MAX_ERRORS) errors.push(msg);
  };
  let overflow = false;
  /** `a + b`, or a refusal once the total passes the safe integers. */
  const add = (a: number, b: number): number => {
    const sum = a + b;
    if (!Number.isSafeInteger(sum) && !overflow) {
      overflow = true;
      fail('a total passes the safe integers');
    }
    return sum;
  };
  const complete = report.loss.events === 0;

  // Sequence.
  const lists = [
    ['work', report.work],
    ['cache', report.cache],
    ['lifecycle', report.lifecycle],
  ] as const;
  for (const [name, list] of lists)
    for (let i = 1; i < list.length; i += 1)
      if (list[i]!.seq <= list[i - 1]!.seq) {
        fail(`${name} ${list[i]!.seq}: its sequence number does not increase`);
        break;
      }
  const seqs = [
    ...report.work.map((r) => r.seq),
    ...report.cache.map((r) => r.seq),
    ...report.lifecycle.map((r) => r.seq),
  ];
  const seen = new Set<number>();
  for (const s of seqs) {
    if (seen.has(s)) fail(`duplicate sequence number ${s}`);
    seen.add(s);
  }
  if (complete) {
    for (let i = 0; i < seqs.length; i += 1)
      if (!seen.has(i)) {
        fail(`sequence gap at ${i} with no recorded loss`);
        break;
      }
  } else {
    // Each kept or lost record takes at most one number: none reaches past both together.
    const issued = add(seqs.length, report.loss.events);
    const past = seqs.find((s) => s >= issued);
    if (past !== undefined) fail(`sequence number ${past} past the kept and the lost records`);
  }

  // Actions. A parent or a contributor exists when the action starts, so it is earlier.
  report.actions.forEach((a, i) => {
    if (a.id !== i) fail(`actions[${i}]: id ${a.id} is not its position`);
    if (a.parent !== null && a.parent >= i) fail(`actions[${i}]: unknown parent`);
    for (const c of a.contributors) if (c >= i) fail(`actions[${i}]: unknown contributor`);
    if (a.state !== null && !TERMINAL_STATES.includes(a.state))
      fail(`actions[${i}]: ends in a state that is not terminal`);
    if ((a.state === null) !== (a.end === null)) fail(`actions[${i}]: end and state disagree`);
    for (const t of [a.firstResponse, a.nextInput, a.end])
      if (t !== null && t < a.start) fail(`actions[${i}]: a time before its start`);
    if (a.firstResponse !== null && a.end !== null && a.firstResponse > a.end)
      fail(`actions[${i}]: a first response after its end`);
  });
  const actionExists = (id: number): boolean => id < report.actions.length;

  // The identity and causes of each span, from its work records.
  const identity = new Map<number, SpanIdentity>();
  for (const w of report.work) {
    const known = identity.get(w.span);
    if (known === undefined) identity.set(w.span, w);
    else if (!sameIdentity(known, w))
      fail(`work ${w.seq}: span ${w.span} changes its owner, caller, phase, mode or causes`);
  }
  for (const [span, id] of identity)
    for (const c of id.causes)
      if (c >= span) fail(`span ${span}: cause ${c} did not open before it`);

  // Lifecycle of actions and spans, in sequence order, on one monotonic clock.
  const gaps = new Set(report.gaps);
  // The collector keeps a record that arrives after its span ended, and names the gap.
  const unpaired = gaps.has('unpaired-event');
  const actionStart = new Map<number, { seq: number; at: number }>();
  const actionEnd = new Map<number, { seq: number; at: number; state: string }>();
  const spanAction = new Map<number, number>();
  const spanStart = new Map<number, number>();
  const spanEnd = new Map<number, number>();
  // The spans that started while their action was open, or continue such a span.
  const attached = new Set<number>();
  /** Whether `cause` names an action or a span that started before `seq`. */
  const startedBefore = (cause: number, seq: number): boolean =>
    (actionStart.get(cause)?.seq ?? Infinity) < seq || (spanStart.get(cause) ?? Infinity) < seq;
  let lastAt = -Infinity;
  for (const l of [...report.lifecycle].sort((x, y) => x.seq - y.seq)) {
    if (l.at < lastAt) fail(`lifecycle ${l.seq}: its time goes back`);
    lastAt = Math.max(lastAt, l.at);
    if (!actionExists(l.action)) {
      fail(`lifecycle ${l.seq}: unknown action`);
      continue;
    }
    const terminal = TERMINAL_STATES.includes(l.state);
    if (l.span === null) {
      if (l.state === 'started') {
        if (l.cause !== report.actions[l.action]!.parent)
          fail(`lifecycle ${l.seq}: the start of an action names another parent`);
        if (actionStart.has(l.action)) fail(`lifecycle ${l.seq}: the action starts twice`);
        else if (actionEnd.has(l.action))
          fail(`lifecycle ${l.seq}: the action starts after it ends`);
        else actionStart.set(l.action, { seq: l.seq, at: l.at });
      } else if (terminal) {
        if (complete && l.cause !== null && !startedBefore(l.cause, l.seq))
          fail(`lifecycle ${l.seq}: cause ${l.cause} did not start before it`);
        if (actionEnd.has(l.action)) fail(`lifecycle ${l.seq}: the action ends twice`);
        else {
          if (complete && !actionStart.has(l.action))
            fail(`lifecycle ${l.seq}: the action ends before it starts`);
          actionEnd.set(l.action, { seq: l.seq, at: l.at, state: l.state });
        }
      } else fail(`lifecycle ${l.seq}: an action changes only by its start and its end`);
      continue;
    }
    const owner = spanAction.get(l.span);
    if (l.state === 'started') {
      if (owner !== undefined) {
        fail(`lifecycle ${l.seq}: span ${l.span} starts twice`);
        continue;
      }
      spanAction.set(l.span, l.action);
      spanStart.set(l.span, l.seq);
      const id = identity.get(l.span);
      if (id !== undefined && l.cause !== (id.causes[0] ?? null))
        fail(`lifecycle ${l.seq}: span ${l.span} starts with another cause than its work`);
      if (l.cause !== null && (l.cause >= l.span || (complete && !spanStart.has(l.cause))))
        fail(`lifecycle ${l.seq}: span ${l.span} names a cause that did not start before it`);
      if (complete && !actionStart.has(l.action))
        fail(`lifecycle ${l.seq}: span ${l.span} starts before its action`);
      const ended = actionEnd.get(l.action);
      if (ended === undefined) attached.add(l.span);
      else {
        // A continuation of deferred work: one of its causes is an attached span of the action.
        // With a loss, the start record of a cause can be the lost one: an unknown cause stays
        // possible, and the loss already makes the report incomplete.
        const causes = id?.causes ?? (l.cause === null ? [] : [l.cause]);
        const continues = causes.some(
          (c) =>
            (attached.has(c) && spanAction.get(c) === l.action) || (!complete && !spanStart.has(c))
        );
        if (continues) attached.add(l.span);
        else
          fail(
            `lifecycle ${l.seq}: span ${l.span} starts after its action ended, with no cause in it`
          );
      }
      continue;
    }
    if (owner === undefined) {
      fail(`lifecycle ${l.seq}: span ${l.span} changes before it starts`);
      continue;
    }
    if (owner !== l.action) fail(`lifecycle ${l.seq}: span ${l.span} changes action`);
    if (complete && l.cause !== null && !startedBefore(l.cause, l.seq))
      fail(`lifecycle ${l.seq}: cause ${l.cause} did not start before it`);
    if (spanEnd.has(l.span)) {
      if (!unpaired) fail(`lifecycle ${l.seq}: span ${l.span} changes after it ends`);
      continue;
    }
    if (terminal) spanEnd.set(l.span, l.seq);
  }
  if (complete) {
    report.actions.forEach((a, i) => {
      const start = actionStart.get(a.id);
      const end = actionEnd.get(a.id);
      if (!start) fail(`actions[${i}]: no start record`);
      else if (start.at !== a.start) fail(`actions[${i}]: its start differs from its start record`);
      if (a.state === null) {
        if (end) fail(`actions[${i}]: open, with an end record`);
      } else if (!end) fail(`actions[${i}]: ended, with no end record`);
      else if (end.state !== a.state || end.at !== a.end)
        fail(`actions[${i}]: its end differs from its end record`);
    });
    // Span identifiers are ordinals of the run: with no loss, exactly 0 to n - 1.
    const ids = [...spanAction.keys()].sort((x, y) => x - y);
    if (ids.some((id, i) => id !== i)) fail('span identifiers are not consecutive ordinals');
    for (const [span, id] of identity)
      for (const c of id.causes)
        if (!spanAction.has(c)) fail(`span ${span}: cause ${c} never started`);
  }
  const checkSpanRef = (where: string, seq: number, action: number, span: number): void => {
    if (!actionExists(action)) fail(`${where}: unknown action`);
    const owner = spanAction.get(span);
    if (owner === undefined) {
      if (complete) fail(`${where}: span ${span} never started`);
      return;
    }
    if (owner !== action) fail(`${where}: span ${span} belongs to another action`);
    if (seq < spanStart.get(span)!) fail(`${where}: recorded before its span started`);
    const end = spanEnd.get(span);
    if (end !== undefined && seq > end && !unpaired)
      fail(`${where}: recorded after its span ended`);
  };
  for (const w of report.work) checkSpanRef(`work ${w.seq}`, w.seq, w.action, w.span);
  for (const c of report.cache) checkSpanRef(`cache ${c.seq}`, c.seq, c.action, c.span);
  const spanEnded = new Set(spanEnd.keys());

  // Completeness and outstanding work.
  const openSpans = [...spanAction.keys()].filter((s) => !spanEnded.has(s));
  const outstanding = new Map<number, number>();
  for (const s of openSpans) {
    const a = spanAction.get(s)!;
    outstanding.set(a, (outstanding.get(a) ?? 0) + 1);
  }
  if (complete)
    report.actions.forEach((a, i) => {
      if (a.outstanding !== (outstanding.get(a.id) ?? 0))
        fail(
          `actions[${i}]: outstanding ${a.outstanding}, open spans ${outstanding.get(a.id) ?? 0}`
        );
    });
  if (report.complete && gaps.size > 0) fail('a complete report names gaps');
  if (report.loss.events > 0 && (report.complete || !gaps.has('lost-event')))
    fail('a report with a loss must be incomplete with the gap lost-event');
  if (report.loss.events === 0 && report.loss.bytes > 0) fail('lost bytes with no lost record');
  // With a loss, a dropped end record can make a closed span look open: the loss already
  // makes the report incomplete, so the open-span rule applies only with no loss.
  if (complete && openSpans.length > 0 && (report.complete || !gaps.has('open-span')))
    fail('a report with an open span must be incomplete with the gap open-span');
  if (report.actions.some((a) => a.state === null) && (report.complete || !gaps.has('open-action')))
    fail('a report with an open action must be incomplete with the gap open-action');

  // Cache totals.
  const anyOutstanding = openSpans.length > 0 || !complete;
  const summaries = new Set<string>();
  const eventsOf = new Map<string, ActionReport['cache'][number][]>();
  for (const c of report.cache) {
    const key = `${c.owner}|${c.read}`;
    const list = eventsOf.get(key);
    if (list) list.push(c);
    else eventsOf.set(key, [c]);
  }
  report.caches.forEach((s, i) => {
    const at = `caches[${i}] ${s.read}`;
    const key = `${s.owner}|${s.read}`;
    if (summaries.has(key)) fail(`${at}: duplicate summary`);
    summaries.add(key);
    const outcomes = [s.hits, s.joins, s.misses, s.bypasses, s.refusals].reduce(add, 0);
    if (outcomes !== s.requests) fail(`${at}: ${s.requests} requests, ${outcomes} outcomes`);
    const reasons = Object.values(s.missReasons).reduce((n, v) => add(n, v ?? 0), 0);
    if (reasons !== s.misses) fail(`${at}: ${s.misses} misses, ${reasons} miss reasons`);
    if (s.joins > 0 && s.builds === 0) fail(`${at}: a join with no build`);
    const firstAttempts = s.builds - s.buildRetries;
    if (firstAttempts < 0 || (s.buildRetries > 0 && firstAttempts === 0))
      fail(`${at}: a retry with no original attempt`);
    if (complete && firstAttempts > add(s.misses, s.bypasses))
      fail(`${at}: more initial builds than misses and bypasses`);
    const ended = add(s.buildsCompleted, s.buildsAbandoned);
    if (ended > s.builds) fail(`${at}: more builds ended than started`);
    if (ended < s.builds && !anyOutstanding) fail(`${at}: a build never ended`);
    if (s.admitted > s.buildsCompleted) fail(`${at}: more entries admitted than builds completed`);
    // At most one entry per original miss. Bypasses and retries cannot add slots.
    if (s.admitted > firstAttempts || (complete && s.admitted > s.misses))
      fail(`${at}: admission without a distinct miss`);
    if (s.admitted && (s.limitEntries === 0 || s.limitBytes === 0))
      fail(`${at}: admission with zero capacity`);
    const split = add(s.distinctVisits, s.repeatVisits);
    if (split > 0 && split !== s.visits)
      fail(`${at}: ${s.visits} visits, ${s.distinctVisits} distinct and ${s.repeatVisits} repeat`);
    if (s.entries !== s.admitted - s.evicted - s.invalidated)
      fail(`${at}: ${s.entries} entries do not equal admitted minus removed`);
    if (s.releasedBytes > s.chargedBytes) fail(`${at}: more bytes released than charged`);
    if (s.chargedBytes && s.chargeMethod === null) fail(`${at}: charge without a method`);
    if (s.retainedBytes !== s.chargedBytes - s.releasedBytes)
      fail(`${at}: retained bytes do not equal charged minus released`);
    if (s.admitted > s.chargedBytes || s.entries > s.retainedBytes)
      fail(`${at}: uncharged cache entry`);
    if (s.entries === 0 && s.retainedBytes > 0) fail(`${at}: retained bytes without an entry`);
    if (s.admitted === 0 && s.chargedBytes > 0) fail(`${at}: charge without admission`);
    if (s.releasedBytes < add(s.evicted, s.invalidated))
      fail(`${at}: removal without releasing the entry charge`);
    if (s.limitEntries !== null && s.entries > s.limitEntries) fail(`${at}: over its entry limit`);
    if (s.limitBytes !== null && s.retainedBytes > s.limitBytes) fail(`${at}: over its byte limit`);
    const events = eventsOf.get(key) ?? [];
    // Events can carry part of the charges; the summary carries them all, also with a loss.
    let charged = 0;
    let released = 0;
    for (const c of events) {
      if (c.chargeMethod !== null && c.chargeMethod !== s.chargeMethod)
        fail(`${at}: request and summary charge methods disagree`);
      charged = add(charged, c.chargedBytes);
      released = add(released, c.releasedBytes);
    }
    if (charged > s.chargedBytes || released > s.releasedBytes)
      fail(`${at}: the events charge or release more bytes than the summary`);
    if (!complete) return;
    if (events.length !== s.requests)
      fail(`${at}: ${events.length} events, ${s.requests} requests`);
    const outcomeCount = new Map<CacheOutcome, number>();
    const reasonCount = new Map<MissReason, number>();
    for (const c of events) {
      outcomeCount.set(c.outcome, (outcomeCount.get(c.outcome) ?? 0) + 1);
      if (c.reason !== null) reasonCount.set(c.reason, (reasonCount.get(c.reason) ?? 0) + 1);
    }
    const total: Readonly<Record<CacheOutcome, number>> = {
      hit: s.hits,
      join: s.joins,
      miss: s.misses,
      bypass: s.bypasses,
      refusal: s.refusals,
    };
    if (CACHE_OUTCOMES.some((o) => (outcomeCount.get(o) ?? 0) !== total[o]))
      fail(`${at}: the events disagree with the outcome totals`);
    if (MISS_REASONS.some((r) => (reasonCount.get(r) ?? 0) !== (s.missReasons[r] ?? 0)))
      fail(`${at}: the events disagree with the miss reasons`);
    const visits = events.reduce((n, c) => add(n, c.visits), 0);
    if (visits !== s.visits) fail(`${at}: the events visit ${visits}, the summary ${s.visits}`);
    // A join waits for the build of an earlier miss of the same input and generation.
    const building = new Set<string>();
    for (const c of events) {
      const input = `${c.input}|${c.generation}`;
      if (c.outcome === 'miss') building.add(input);
      else if (c.outcome === 'join' && !building.has(input))
        fail(`cache ${c.seq}: a join with no earlier miss of its input and generation`);
    }
  });
  for (const c of report.cache) {
    if (!summaries.has(`${c.owner}|${c.read}`)) fail(`cache ${c.seq}: no summary for its read`);
    if ((c.outcome === 'miss') !== (c.reason !== null))
      fail(`cache ${c.seq}: miss and reason disagree`);
    if ((c.chargedBytes > 0 || c.releasedBytes > 0) && c.chargeMethod === null)
      fail(`cache ${c.seq}: a charge with no charge method`);
  }

  // Units.
  const units = new Map<string, string>();
  for (const w of report.work) {
    const key = `${w.read ?? ''}|${w.counter}`;
    const unit = units.get(key);
    if (unit === undefined) units.set(key, w.unit);
    else if (unit !== w.unit) fail(`work ${w.seq}: counter ${w.counter} changes its unit`);
  }

  // Memory: a calibrated sample has an observation.
  report.memory.forEach((m, i) => {
    if (m.calibration === 'calibrated' && m.observedHeapBytes === null)
      fail(`memory[${i}]: calibrated with no observed heap`);
  });

  return { ok: errors.length === 0, errors };
}

/** The shape check, then the arithmetic check. The arithmetic runs only on a valid shape. */
export function checkReport(value: unknown): CheckResult {
  const shape = validateReport(value);
  if (!shape.ok) return shape;
  return reconcile(value as ActionReport);
}
