// The check of a calculation trace (`openspec/changes/server-workbook-calculation/
// diagnostics.md`, "Explain invalidation and memory" and "Local cases and expected diagnoses",
// cases 1 and 2; task 8.3). Test-side only.
//
// `checkCalculation` reads the collected records once, in sequence order. Each finding names a
// fixed code, the sequence number of the first record that shows it, and run-local ordinals only:
// - `evidence-incomplete`: the trace dropped, refused, unclocked or unlinked a record, or a page
//   stayed unread. Counts alone are then no evidence, and the check says so first.
// - `excess-evaluation`: a run evaluated formulas at a revision whose result was already
//   accepted, with no invalidation at that revision since. It names the request that produced
//   the accepted result (`first`), the request of the excess run (`excess`), the readers that
//   asked for, joined or read that result by the end of the trace (`readers`), the shared
//   revision and generation, and the first excess record. Later excess runs of the same revision only add to its count.
// - `evaluation-outside-scope`: a dirty run evaluated more formulas than the last invalidation of
//   its revision left dirty: work on unrelated formulas.
// - `rebuild-unexplained`: a rebuild of a warm graph with no fallback reason
//   (`FALLBACK_REASONS`) caused by it.
// - `publication-advanced-history`: an accepted edit receipt of an action that asked for or read
//   results. Result publication never advances edit history.
// - `stale-publication` and `publication-ahead`: an accepted publication of a revision older or
//   newer than the last edit revision.
// - `reply-mismatch`: a decoded reply whose revision or counts differ from the run that the
//   harness observed inside the worker. `field` names the first differing count.
// - `prepared-unresolved`: a prepared run with no publication, rejection or discard by the end
//   of the trace: work that the report cannot place.
// - `stale-read-current`: a reader got a value as `proven` from a generation that is not the
//   accepted result of the last edit revision.

import { missingHandoff } from './links.ts';
import type { CollectedTrace, TraceRecord } from './trace.ts';
import {
  FALLBACK_REASONS,
  READ_REQUESTS,
  RUN_FIELDS,
  TRACE_LIMITS,
  type CalculationFindingCode,
  type DirtyReason,
  type RequestCode,
} from './vocabulary.ts';

export interface CalculationFinding {
  readonly code: CalculationFindingCode;
  /** The first record that shows the finding, or null for a trace-wide finding. */
  readonly seq: number | null;
  /** The first differing count of a `reply-mismatch`. */
  readonly field: string | null;
  /** The request that produced the accepted result. */
  readonly first: number | null;
  /** The request of the excess or offending record. */
  readonly excess: number | null;
  /** Requests that joined or read the shared result, at most the link limit. */
  readonly readers: readonly number[];
  readonly revision: number | null;
  readonly generation: number | null;
  /** How many records show the finding. */
  readonly count: number;
}

export interface CalculationCheck {
  readonly findings: readonly CalculationFinding[];
  /** Findings past the finding limit. */
  readonly overflow: number;
  readonly ok: boolean;
}

interface Accepted {
  readonly seq: number;
  readonly request: number | null;
  readonly generation: number | null;
  readonly readers: number[];
  excess: CalculationFinding | null;
}

interface Run {
  readonly record: TraceRecord;
  resolved: boolean;
}

const ints = (r: TraceRecord, name: string) => r.counts[name] ?? 0;

/** The findings of one collected trace. */
export function checkCalculation(trace: CollectedTrace): CalculationCheck {
  const findings: CalculationFinding[] = [];
  let overflow = 0;
  const add = (finding: Omit<CalculationFinding, 'count'> & { count?: number }) => {
    const out = { count: 1, ...finding } as CalculationFinding;
    if (findings.length >= TRACE_LIMITS.findings) {
      overflow += 1;
      return out;
    }
    findings.push(out);
    return out;
  };
  const base = {
    field: null,
    first: null,
    excess: null,
    readers: [] as readonly number[],
    revision: null,
    generation: null,
  };
  const missing = missingHandoff(trace.records);
  if (!trace.complete || trace.next !== trace.records.length || missing !== null)
    add({ ...base, code: 'evidence-incomplete', seq: missing });

  let lastRevision = 0;
  let graphs = 0;
  const actionsAsking = new Map<number, number>(); // action -> first request record
  const receipts: TraceRecord[] = [];
  const scope = new Map<number, number>(); // revision -> dirty formulas
  const accepted = new Map<number, Accepted>(); // revision -> accepted result
  const runs = new Map<number, Run>(); // prepared seq -> run
  const replyOf = new Map<number, number>(); // reply seq -> prepared seq
  const rebuilds: TraceRecord[] = [];
  const explained = new Set<number>(); // graph seqs with a fallback reason
  let latest: { revision: number; generation: number | null } | null = null;

  const addReader = (entry: Accepted, request: number | null) => {
    if (request === null || entry.readers.includes(request)) return;
    if (entry.readers.length < TRACE_LIMITS.links) entry.readers.push(request);
  };
  const attach = (r: TraceRecord) => {
    for (const c of r.causes)
      for (const entry of accepted.values()) if (entry.seq === c) addReader(entry, r.request);
  };
  const acceptedOf = (generation: number | null) => {
    for (const entry of accepted.values()) if (entry.generation === generation) return entry;
    return undefined;
  };

  for (const r of trace.records) {
    switch (r.kind) {
      case 'receipt':
        if (r.code === 'accepted') {
          receipts.push(r);
          lastRevision = Math.max(lastRevision, r.revision!);
        }
        break;
      case 'graph':
        graphs += 1;
        lastRevision = Math.max(lastRevision, r.revision!);
        if (r.code === 'rebuild' && graphs > 1) rebuilds.push(r);
        break;
      case 'invalidate':
        scope.set(r.revision!, ints(r, 'dirty'));
        // A new loss of proof at a revision reopens its accepted result.
        if (ints(r, 'invalidated') > 0) accepted.delete(r.revision!);
        if (FALLBACK_REASONS.includes(r.code as DirtyReason))
          for (const c of r.causes) explained.add(c);
        break;
      case 'request':
        if (!actionsAsking.has(r.action!)) actionsAsking.set(r.action!, r.seq);
        // A reader that names an accepted result attaches to it, whatever it does next.
        if (READ_REQUESTS.includes(r.code as RequestCode)) attach(r);
        break;
      case 'join':
        if (r.code === 'proven-result') attach(r);
        break;
      case 'prepared': {
        runs.set(r.seq, { record: r, resolved: false });
        const evaluations = ints(r, 'evaluations');
        const done = accepted.get(r.revision!);
        if (done !== undefined && evaluations > 0) {
          if (done.excess === null)
            done.excess = add({
              ...base,
              code: 'excess-evaluation',
              seq: r.seq,
              first: done.request,
              excess: r.request,
              readers: done.readers,
              revision: r.revision,
              generation: done.generation,
            });
          else (done.excess as { count: number }).count += 1;
        } else if (r.code === 'dirty' && evaluations > (scope.get(r.revision!) ?? 0)) {
          add({
            ...base,
            code: 'evaluation-outside-scope',
            seq: r.seq,
            excess: r.request,
            revision: r.revision,
            count: evaluations - (scope.get(r.revision!) ?? 0),
          });
        }
        break;
      }
      case 'reply':
      case 'reply-failure': {
        const run = r.causes.map((c) => runs.get(c)).find((x) => x !== undefined);
        if (run === undefined) break;
        replyOf.set(r.seq, run.record.seq);
        if (r.kind === 'reply-failure') break;
        const differs =
          run.record.revision !== r.revision
            ? 'revision'
            : RUN_FIELDS.find((name) => ints(run.record, name) !== ints(r, name));
        if (differs !== undefined)
          add({
            ...base,
            code: 'reply-mismatch',
            seq: r.seq,
            field: differs,
            revision: r.revision,
          });
        break;
      }
      case 'publish': {
        for (const c of r.causes) {
          const run = runs.get(c) ?? runs.get(replyOf.get(c) ?? -1);
          if (run !== undefined) run.resolved = true;
        }
        if (r.code !== 'accepted') break;
        if (r.revision! < lastRevision)
          add({ ...base, code: 'stale-publication', seq: r.seq, revision: r.revision });
        else if (r.revision! > lastRevision)
          add({ ...base, code: 'publication-ahead', seq: r.seq, revision: r.revision });
        accepted.set(r.revision!, {
          seq: r.seq,
          request: r.request,
          generation: r.generation,
          readers: [],
          excess: null,
        });
        latest = { revision: r.revision!, generation: r.generation };
        break;
      }
      case 'read': {
        const entry = acceptedOf(r.generation);
        if (entry !== undefined) addReader(entry, r.request);
        if (
          r.code === 'proven' &&
          (latest === null ||
            entry === undefined ||
            entry !== accepted.get(latest.revision) ||
            latest.generation !== r.generation ||
            latest.revision < lastRevision)
        )
          add({
            ...base,
            code: 'stale-read-current',
            seq: r.seq,
            excess: r.request,
            generation: r.generation,
          });
        break;
      }
    }
  }

  for (const g of rebuilds)
    if (!explained.has(g.seq))
      add({ ...base, code: 'rebuild-unexplained', seq: g.seq, revision: g.revision });
  for (const r of receipts)
    if (actionsAsking.has(r.action!))
      add({ ...base, code: 'publication-advanced-history', seq: r.seq, revision: r.revision });
  for (const run of runs.values())
    if (!run.resolved)
      add({
        ...base,
        code: 'prepared-unresolved',
        seq: run.record.seq,
        excess: run.record.request,
        revision: run.record.revision,
      });

  const frozen = findings.map((f) =>
    Object.freeze({ ...f, readers: Object.freeze([...f.readers]) })
  );
  return Object.freeze({
    findings: Object.freeze(frozen),
    overflow,
    ok: frozen.length === 0 && overflow === 0,
  });
}
