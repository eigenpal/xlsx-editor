// The fixed vocabulary of the calculation trace (`openspec/changes/server-workbook-calculation/
// diagnostics.md`, "Account for each boundary", dependency index, evaluator and publication rows,
// "Explain invalidation and memory" and "Local cases and expected diagnoses", cases 1 and 2; task
// 8.3; work check `quantity.manual`). Test-side only: no package imports this folder.
//
// Every value that leaves the trace is a member of a list here, a run-local ordinal or a bounded
// count. No record holds a workbook address, a sheet name, a formula, a value, a result
// generation key, a digest or a writer token. ECMA-376 is silent on calculation diagnostics:
// design section 1 makes them project decisions.

import { DIAGNOSTIC_LIMITS } from '../catalog.ts';
import {
  CALCULATION_FAILURES,
  CALCULATION_RUN_KINDS,
  COUNT_FIELDS,
} from '../../../packages/server/src/workbook-wire/calculation-reply';

/** The version of the calculation trace export. A reader refuses another version. */
export const CALCULATION_TRACE_VERSION = 1 as const;

/** The limits of one trace: the limits of one instrumented process (`catalog.ts`). */
export const TRACE_LIMITS = Object.freeze({
  records: DIAGNOSTIC_LIMITS.events,
  bytes: DIAGNOSTIC_LIMITS.bytes,
  pageBytes: DIAGNOSTIC_LIMITS.pageBytes,
  /** The causes of one record. More causes keep a count and mark the links incomplete. */
  links: DIAGNOSTIC_LIMITS.links,
  /** The findings of one check. Later findings only add to a count. */
  findings: DIAGNOSTIC_LIMITS.findings,
  /** The result generations that one trace maps to ordinals. */
  generations: 256,
});

/** Who observed a record: the trusted in-process harness, the decoded worker reply, or the host. */
export const TRACE_SOURCES = ['harness', 'reply', 'host'] as const;
export type TraceSource = (typeof TRACE_SOURCES)[number];

/**
 * Why a formula lost its proof (diagnostics.md, "Explain invalidation and memory"). `cold` is the
 * first build of a graph, which has no earlier proof. The reasons of `FALLBACK_REASONS` explain a
 * whole-workbook rebuild.
 */
export const DIRTY_REASONS = [
  'cold',
  'value',
  'formula',
  'binding',
  'format',
  'visibility',
  'source-version',
  'setting',
  'volatile',
  'restored',
  'lost-proof',
  'eviction',
] as const;
export type DirtyReason = (typeof DIRTY_REASONS)[number];

/** The reasons that can explain a rebuild of the whole graph after the first build. */
export const FALLBACK_REASONS: readonly DirtyReason[] = Object.freeze([
  'formula',
  'binding',
  'source-version',
  'setting',
  'restored',
  'lost-proof',
  'eviction',
]);

/** How the dependency index followed a change (`workbook-calculation/revision.ts`, `route`). */
export const GRAPH_ROUTES = ['cold', 'patch', 'rebuild'] as const;
export type GraphRoute = (typeof GRAPH_ROUTES)[number];

/**
 * Who asked for results. `explicit` is a calculation request; `reader` and `viewport` only read a
 * published result and must never evaluate one that is already proven; `retry` repeats a request.
 */
export const REQUEST_CODES = ['explicit', 'reader', 'viewport', 'retry'] as const;
export type RequestCode = (typeof REQUEST_CODES)[number];

/** The requests that only read. */
export const READ_REQUESTS: readonly RequestCode[] = Object.freeze(['reader', 'viewport']);

/** What a request joined instead of starting work. */
export const JOIN_CODES = ['proven-result', 'pending-run'] as const;

/** The end of a prepared run. Only `accepted` publishes; the others keep their work as discarded. */
export const PUBLISH_CODES = [
  'accepted',
  'rejected-stale',
  'rejected-lease',
  'discarded',
  'cancelled',
] as const;
export type PublishCode = (typeof PUBLISH_CODES)[number];

/** What a reader got. `proven` claims a current value. */
export const READ_CODES = ['proven', 'stale', 'pending', 'unavailable'] as const;

/** The answer of one edit at the writer. */
export const RECEIPT_CODES = ['accepted', 'duplicate', 'refused'] as const;

/** The counts of a prepared run: the wire counts of `workbook-wire/calculation-reply.ts`. */
export const RUN_FIELDS = COUNT_FIELDS;
export type RunField = (typeof RUN_FIELDS)[number];

/** The counts of a graph record. */
export const GRAPH_FIELDS = ['visits', 'formulas', 'references', 'retired'] as const;
/** The counts of an invalidation record. */
export const DIRTY_FIELDS = ['dirty', 'invalidated'] as const;

/** The kinds of record. Each fixes its codes, its count fields and its required subjects. */
export const TRACE_KINDS = [
  'receipt',
  'graph',
  'invalidate',
  'request',
  'join',
  'prepared',
  'reply',
  'reply-failure',
  'publish',
  'read',
] as const;
export type TraceKind = (typeof TRACE_KINDS)[number];

/** The subjects that a record can name. Each maps to a run-local ordinal. */
export const TRACE_SUBJECTS = ['action', 'request', 'revision', 'generation'] as const;
export type TraceSubject = (typeof TRACE_SUBJECTS)[number];

interface KindRule {
  readonly codes: readonly string[];
  readonly fields: readonly string[];
  readonly requires: readonly TraceSubject[];
  readonly sources: readonly TraceSource[];
}

/** The rule of each kind. */
export const KIND_RULES: Readonly<Record<TraceKind, KindRule>> = Object.freeze({
  receipt: {
    codes: RECEIPT_CODES,
    fields: [],
    requires: ['action', 'revision'],
    sources: ['host', 'harness'],
  },
  graph: {
    codes: GRAPH_ROUTES,
    fields: GRAPH_FIELDS,
    requires: ['revision'],
    sources: ['harness'],
  },
  invalidate: {
    codes: DIRTY_REASONS,
    fields: DIRTY_FIELDS,
    requires: ['revision'],
    sources: ['harness'],
  },
  request: {
    codes: REQUEST_CODES,
    fields: ['invalidations'],
    requires: ['action', 'request'],
    sources: ['host', 'harness'],
  },
  join: { codes: JOIN_CODES, fields: [], requires: ['request'], sources: ['host', 'harness'] },
  prepared: {
    codes: CALCULATION_RUN_KINDS,
    fields: RUN_FIELDS,
    requires: ['request', 'revision'],
    sources: ['harness'],
  },
  reply: {
    codes: CALCULATION_RUN_KINDS,
    fields: RUN_FIELDS,
    requires: ['request', 'revision', 'generation'],
    sources: ['reply'],
  },
  'reply-failure': {
    codes: CALCULATION_FAILURES,
    fields: [],
    requires: ['request', 'revision'],
    sources: ['reply'],
  },
  publish: {
    codes: PUBLISH_CODES,
    fields: ['results'],
    requires: ['request', 'revision'],
    sources: ['host', 'harness'],
  },
  read: {
    codes: READ_CODES,
    fields: ['results'],
    requires: ['action', 'request'],
    sources: ['host', 'harness'],
  },
});

/** The codes of the findings of `checkCalculation`. */
export const FINDING_CODES = [
  'evidence-incomplete',
  'excess-evaluation',
  'evaluation-outside-scope',
  'rebuild-unexplained',
  'publication-advanced-history',
  'stale-publication',
  'publication-ahead',
  'reply-mismatch',
  'prepared-unresolved',
  'stale-read-current',
] as const;
export type CalculationFindingCode = (typeof FINDING_CODES)[number];
