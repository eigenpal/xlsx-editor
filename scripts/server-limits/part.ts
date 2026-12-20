// Evidence parts of the failure harness (server-workbook-calculation task 1.4).
//
// Each live study writes one part: a partial `server-limits-evidence/1` document with an `owner`,
// the profile and pins copied as the study configuration gives them, and only that owner's
// cases. It has no `runs`, so the full evidence check never accepts a part alone.
//
// `pinCheck` compares the operator pins with the pins that the producer read itself (file
// hashes, image, Node.js version, commit). `supervisorReap` is clean only when every executor
// close of the study reaped its namespace clean. `mergeParts` joins the parts with the reap report
// of the launcher for each part, and fails closed: an unreadable part or reap report, an unknown
// or repeated owner, a case of another owner, a repeated case, a different profile or pin set, a
// pin that does not match its reading, or a bad preflight refuses the whole merge. Only fixed
// codes and field names leave this module.
import {
  CASE_IDS,
  CASE_OWNERS,
  type CaseId,
  type CaseOwner,
  type Gap,
  PRODUCER_CASES,
} from './cases';
import {
  EVIDENCE_SCHEMA,
  PIN_FORMATS,
  caseRowGaps,
  pinGaps,
  preflightGaps,
  producerRowGaps,
  reapGaps,
  siblingGaps,
} from './case-check';
import { type JsonRead, type Rec, own, rec } from './json';
import type { ProducerResult } from './producer';
import { canonicalJson, PROFILE_ID, profileSha256 } from './profile';

export const MAX_PART_BYTES = 1024 * 1024;
export const MAX_REAP_BYTES = 64 * 1024;
const MAX_PARTS = 8;

type Json = Record<string, unknown>;

/** The operator header of a study: copied into the part as given. */
export interface PartHeader {
  readonly profile: unknown;
  readonly pins: unknown;
}

/** Each pin: `match` when the reading equals the operator pin, else `mismatch` or `unread`. */
export function pinCheck(operator: unknown, read: Rec): Record<string, string> {
  const op = rec(operator);
  const out: Record<string, string> = {};
  for (const name of Object.keys(PIN_FORMATS)) {
    const r = own(read, name);
    if (typeof r !== 'string') out[name] = 'unread';
    else out[name] = own(op, name) === r ? 'match' : 'mismatch';
  }
  return out;
}

/**
 * The part of `producer.ts`. The profile and pins are copied from the study header. Each case
 * outcome comes from the same checks that the evidence check runs, never from the producer:
 * `pass` only with zero gaps, diagnostics included.
 */
export function buildPart(result: ProducerResult, header: PartHeader): Json {
  return {
    schema: EVIDENCE_SCHEMA,
    owner: 'limits-producer',
    profile: header.profile,
    pins: header.pins,
    pinCheck: pinCheck(header.pins, result.pins),
    supervisorReap:
      result.reaps.length === 3 && result.reaps.every((r) => r === 'clean') ? 'clean' : 'unclean',
    preflight: result.preflight,
    cases: result.cases.map((c) => {
      const row: Json = { ...c };
      return { ...row, outcome: caseRowGaps(c.id, row).length === 0 ? 'pass' : 'fail' };
    }),
  };
}

/** The gaps of one part alone: header, pins, readings, reap, preflight and its cases. */
export function partGaps(part: Rec | null): Gap[] {
  const gaps: Gap[] = [];
  if (part === null || own(part, 'schema') !== EVIDENCE_SCHEMA || own(part, 'runs') !== undefined) {
    return [{ code: 'schema-mismatch', field: 'part.schema' }];
  }
  const profile = rec(own(part, 'profile'));
  if (own(profile, 'id') !== PROFILE_ID || own(profile, 'sha256') !== profileSha256()) {
    gaps.push({ code: 'profile-mismatch', field: 'profile' });
  }
  gaps.push(...pinGaps(rec(own(part, 'pins'))));
  const check = rec(own(part, 'pinCheck'));
  for (const name of Object.keys(PIN_FORMATS)) {
    if (own(check, name) !== 'match')
      gaps.push({ code: 'pins-mismatch', field: `pinCheck.${name}` });
  }
  if (own(part, 'supervisorReap') !== 'clean') {
    gaps.push({ code: 'reap-unclean', field: 'supervisorReap' });
  }
  // Each owner gives its preflight. The limits producer runs the design profile. The failure
  // producer runs lowered workers: its preflight, its readings of each worker group and its steps
  // must all agree with what it ran.
  const pre = rec(own(part, 'preflight'));
  const owner = own(part, 'owner');
  gaps.push(...preflightGaps(pre, owner === 'failure-producer'));
  if (owner === 'failure-producer') {
    const rows = own(part, 'cases');
    for (const row of Array.isArray(rows) ? rows.slice(0, CASE_IDS.length) : []) {
      const r = rec(row);
      const id = own(r, 'id');
      if (r !== null && typeof id === 'string' && CASE_OWNERS[id as CaseId] === owner) {
        gaps.push(...producerRowGaps(id as CaseId, r, pre));
      }
    }
  }
  return gaps;
}

/** The result rows of the study: exactly the requested cases, in order, `pass` from the part. */
export function resultRows(
  part: Json,
  requested: readonly string[]
): { case: string; pass: boolean }[] {
  const rows = Array.isArray(part.cases) ? part.cases : [];
  return requested.map((id) => {
    const row = rows.find((r) => own(rec(r), 'id') === id);
    return { case: id, pass: own(rec(row), 'outcome') === 'pass' && partGaps(part).length === 0 };
  });
}

/** True when the part is complete and every case of the producer passed. */
export function partPassed(part: Json): boolean {
  const cases = Array.isArray(part.cases) ? part.cases : [];
  return (
    partGaps(part).length === 0 &&
    cases.length === PRODUCER_CASES.length &&
    PRODUCER_CASES.every((id) =>
      cases.some((c) => own(rec(c), 'id') === id && own(rec(c), 'outcome') === 'pass')
    )
  );
}

export interface PartInput {
  readonly part: JsonRead;
  /** The reap report of the launcher for the namespace of this part, after the study ended. */
  readonly reap: JsonRead;
}

export type MergeResult =
  | { readonly ok: true; readonly evidence: Json }
  | { readonly ok: false; readonly gaps: readonly Gap[] };

/** Join the parts into one evidence object, or refuse with every gap found. */
export function mergeParts(inputs: readonly PartInput[]): MergeResult {
  const gaps: Gap[] = [];
  if (inputs.length === 0 || inputs.length > MAX_PARTS) {
    return { ok: false, gaps: [{ code: 'part-unreadable', field: 'count' }] };
  }
  const owners = new Set<string>(Object.values(CASE_OWNERS));
  const seenOwners = new Set<string>();
  const cases = new Map<CaseId, Rec>();
  const runs: Json[] = [];
  let profile: unknown = undefined;
  let pins: Rec | null = null;
  let preflight: Rec | null = null;
  for (const input of inputs) {
    if (!input.part.ok) {
      gaps.push({ code: 'part-unreadable', field: input.part.reason });
      continue;
    }
    const part = rec(input.part.value);
    const owner = own(part, 'owner');
    if (typeof owner !== 'string' || !owners.has(owner) || seenOwners.has(owner)) {
      gaps.push({ code: 'part-owner', field: 'owner' });
      continue;
    }
    seenOwners.add(owner);
    gaps.push(...partGaps(part));
    const p = rec(own(part, 'pins'));
    if (pins === null) {
      pins = p;
      profile = own(part, 'profile');
    } else if (p === null || canonicalJson(p) !== canonicalJson(pins)) {
      gaps.push({ code: 'part-conflict', field: `${owner}.pins` });
    }
    const pre = rec(own(part, 'preflight'));
    if (owner === 'limits-producer') preflight = pre;
    const rows = own(part, 'cases');
    if (!Array.isArray(rows) || rows.length > CASE_IDS.length) {
      gaps.push({ code: 'schema-mismatch', field: `${owner}.cases` });
      continue;
    }
    for (const row of rows) {
      const r = rec(row);
      const id = own(r, 'id');
      if (typeof id !== 'string' || !(CASE_IDS as readonly string[]).includes(id)) {
        gaps.push({ code: 'case-unknown' });
        continue;
      }
      if (CASE_OWNERS[id as CaseId] !== (owner as CaseOwner)) {
        gaps.push({ code: 'part-case-owner', case: id as CaseId });
        continue;
      }
      if (cases.has(id as CaseId)) {
        gaps.push({ code: 'case-repeated', case: id as CaseId });
        continue;
      }
      cases.set(id as CaseId, r as Rec);
    }
    // The launcher reap of the namespace: every clean field, never `clean` alone, and the sibling
    // reaps when it names them. `merge.ts --study` gives the full reap that `reportGaps` checked.
    const reapFound = input.reap.ok
      ? [
          ...reapGaps(rec(input.reap.value), `${owner}.reap`),
          ...siblingGaps(rec(input.reap.value), `${owner}.reap`, false),
        ]
      : [{ code: 'reap-unclean' as const, field: `${owner}.reap` }];
    gaps.push(...reapFound);
    const reapClean = reapFound.length === 0;
    runs.push({
      owner,
      reapClean,
      supervisorReap: own(part, 'supervisorReap'),
      ...(pre === null ? {} : { preflight: pre }),
    });
  }
  if (gaps.length > 0) return { ok: false, gaps };
  return {
    ok: true,
    evidence: {
      schema: EVIDENCE_SCHEMA,
      profile,
      pins,
      preflight,
      runs,
      cases: CASE_IDS.filter((id) => cases.has(id)).map((id) => cases.get(id)),
    },
  };
}
