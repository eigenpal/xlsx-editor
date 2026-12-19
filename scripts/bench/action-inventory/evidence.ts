// Parse evidence and exemption files. Both are untrusted: a probe, a test recorder or a
// contributor writes them. A parser accepts only known fields, allowlisted identifiers, known
// enumerations and hexadecimal digests, within fixed counts. An error names the record index and
// the field, never the rejected value, so a report cannot echo injected text.

import { safeDigest, safeId, safeLabel, safePath } from './redact.ts';
import {
  EVIDENCE_SCHEMA,
  type Adapter,
  type Exemption,
  type OutcomeEvidence,
  type SubjectKind,
  type SubjectState,
} from './types.ts';

export const MAX_RECORDS = 50_000;
export const MAX_EXEMPTIONS = 2_000;
const MAX_ERRORS = 50;

export type Parsed<T> =
  { readonly ok: true; readonly records: T[] } | { readonly ok: false; readonly errors: string[] };

const KINDS: ReadonlySet<SubjectKind> = new Set(['route', 'consumer', 'dynamic']);
const ADAPTERS: ReadonlySet<Adapter> = new Set(['react', 'vue', 'core', 'server', 'browser']);
const STATES: ReadonlySet<SubjectState> = new Set([
  'active',
  'inactive',
  'reopened',
  'disposed',
  'editable',
  'read-only',
  'protected',
  'disconnected',
  'missing-module',
]);
const ALLOWS: ReadonlySet<Exemption['allows']> = new Set([
  'missing-coverage',
  'changed-input',
  'changed-expectation',
  'dynamic-site',
]);
const OUTCOME = /^[a-z0-9][a-z0-9.\-]{0,63}$/;
const DATE = /^(\d{4})-(\d{2})-(\d{2})$/;

const ROUTE_PREFIX =
  /^(toolbar|menu|key|ref|editor-api|automation|pointer|clipboard|composition|lifecycle):[^/]/;

/**
 * True for an ID of the inventory's grammar for its kind: a route source prefix, or
 * `consumer:` and `dynamic:` followed by a safe repository-relative path and `#`.
 */
export function subjectIdOk(kind: SubjectKind, id: string): boolean {
  if (!safeId(id)) return false;
  if (kind === 'route') return ROUTE_PREFIX.test(id);
  const prefix = `${kind}:`;
  if (!id.startsWith(prefix)) return false;
  const hash = id.indexOf('#');
  return hash > prefix.length && safePath(id.slice(prefix.length, hash));
}

const isRecord = (v: unknown): v is Record<string, unknown> =>
  typeof v === 'object' && v !== null && !Array.isArray(v);

/** Only own keys of the allowed set. */
function keysOk(
  v: Record<string, unknown>,
  allowed: readonly string[],
  optional: readonly string[] = []
): boolean {
  const keys = Object.keys(v);
  return (
    keys.every((k) => allowed.includes(k) || optional.includes(k)) &&
    allowed.every((k) => Object.hasOwn(v, k))
  );
}

const str = (v: unknown): v is string => typeof v === 'string';

/** True for a valid calendar date in `YYYY-MM-DD`. */
export function validDate(text: string): boolean {
  const m = DATE.exec(text);
  if (!m) return false;
  const d = new Date(Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3])));
  return d.toISOString().slice(0, 10) === text;
}

function wrapper(input: unknown, listKey: string, max: number): unknown[] | string {
  if (!isRecord(input) || !keysOk(input, ['schema', listKey]))
    return 'file: expected schema and ' + listKey;
  if (input.schema !== EVIDENCE_SCHEMA) return 'file: unsupported schema';
  const list = input[listKey];
  if (!Array.isArray(list)) return `file: ${listKey} is not a list`;
  if (list.length > max) return `file: more than ${max} entries`;
  return list;
}

/** Parse an evidence file: `{ "schema": 1, "records": [...] }`. */
export function parseEvidence(input: unknown): Parsed<OutcomeEvidence> {
  const list = wrapper(input, 'records', MAX_RECORDS);
  if (typeof list === 'string') return { ok: false, errors: [list] };
  const errors: string[] = [];
  const records: OutcomeEvidence[] = [];
  const fail = (i: number, field: string): void => {
    if (errors.length < MAX_ERRORS) errors.push(`records[${i}].${field}: invalid`);
  };
  list.forEach((r, i) => {
    const fields = [
      'subject',
      'fingerprint',
      'check',
      'adapter',
      'state',
      'inputDigest',
      'expected',
      'actual',
    ];
    if (!isRecord(r) || !keysOk(r, fields)) return fail(i, 'fields');
    const s = r.subject;
    if (!isRecord(s) || !keysOk(s, ['kind', 'id'])) return fail(i, 'subject');
    if (!str(s.kind) || !KINDS.has(s.kind as SubjectKind)) return fail(i, 'subject.kind');
    if (!str(s.id) || !subjectIdOk(s.kind as SubjectKind, s.id)) return fail(i, 'subject.id');
    if (!str(r.fingerprint) || !safeDigest(r.fingerprint) || r.fingerprint.length !== 64)
      return fail(i, 'fingerprint');
    if (!str(r.check) || !safeId(r.check) || !/^[A-Za-z0-9][A-Za-z0-9_.-]{0,199}$/.test(r.check))
      return fail(i, 'check');
    if (!str(r.adapter) || !ADAPTERS.has(r.adapter as Adapter)) return fail(i, 'adapter');
    if (!str(r.state) || !STATES.has(r.state as SubjectState)) return fail(i, 'state');
    if (!str(r.inputDigest) || !safeDigest(r.inputDigest)) return fail(i, 'inputDigest');
    if (!str(r.expected) || !OUTCOME.test(r.expected)) return fail(i, 'expected');
    if (!str(r.actual) || !OUTCOME.test(r.actual)) return fail(i, 'actual');
    records.push({
      subject: { kind: s.kind as SubjectKind, id: s.id },
      fingerprint: r.fingerprint,
      check: r.check,
      adapter: r.adapter as Adapter,
      state: r.state as SubjectState,
      inputDigest: r.inputDigest,
      expected: r.expected,
      actual: r.actual,
    });
  });
  return errors.length > 0 ? { ok: false, errors } : { ok: true, records };
}

/** Parse an exemption file: `{ "schema": 1, "exemptions": [...] }`. */
export function parseExemptions(input: unknown): Parsed<Exemption> {
  const list = wrapper(input, 'exemptions', MAX_EXEMPTIONS);
  if (typeof list === 'string') return { ok: false, errors: [list] };
  const errors: string[] = [];
  const records: Exemption[] = [];
  const fail = (i: number, field: string): void => {
    if (errors.length < MAX_ERRORS) errors.push(`exemptions[${i}].${field}: invalid`);
  };
  list.forEach((r, i) => {
    if (
      !isRecord(r) ||
      !keysOk(r, ['scope', 'allows', 'reason', 'owner', 'reviewBy'], ['fingerprint'])
    )
      return fail(i, 'fields');
    if (!str(r.scope) || !safeId(r.scope)) return fail(i, 'scope');
    if (!ROUTE_PREFIX.test(r.scope) && !/^(?:consumer|dynamic):packages\//.test(r.scope))
      return fail(i, 'scope');
    // A prefix scope ends with one `*` after at least six characters: no catch-all exemption.
    const star = r.scope.indexOf('*');
    if (star !== -1 && (star !== r.scope.length - 1 || star < 6)) return fail(i, 'scope');
    if (!str(r.allows) || !ALLOWS.has(r.allows as Exemption['allows'])) return fail(i, 'allows');
    if (!str(r.reason) || !safeLabel(r.reason) || r.reason.length < 8) return fail(i, 'reason');
    if (!str(r.owner) || !safeLabel(r.owner)) return fail(i, 'owner');
    if (!str(r.reviewBy) || !validDate(r.reviewBy)) return fail(i, 'reviewBy');
    if (r.fingerprint !== undefined && (!str(r.fingerprint) || !safeDigest(r.fingerprint)))
      return fail(i, 'fingerprint');
    records.push({
      scope: r.scope,
      allows: r.allows as Exemption['allows'],
      reason: r.reason,
      owner: r.owner,
      reviewBy: r.reviewBy,
      ...(r.fingerprint === undefined ? {} : { fingerprint: r.fingerprint as string }),
    });
  });
  return errors.length > 0 ? { ok: false, errors } : { ok: true, records };
}
