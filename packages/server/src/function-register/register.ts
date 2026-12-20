/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The register of worksheet identifiers with statuses derived only from proof (server-workbook-
// calculation task 4.1; `functions.md`, "Coverage contract"). Pure: it reads no file and no clock.
// The check script (`scripts/function-register/check.ts`) verifies that each evidence record names
// an existing test whose file still has the reviewed digest; a stale record fails that check.
//
// Rules:
// - `Inert` entries are `prohibited`, whatever evidence exists. Evidence of preservation and of
//   zero external action proves the restriction; it never makes the entry callable.
// - `verified` needs at least one reviewed signature, and for every signature and mode each
//   required case kind passes or has a reviewed reason why it does not apply. A failed or skipped
//   record blocks `verified`.
// - `Snapshot`, `Context` and `Report` entries stay `input-required` until verified; their cases
//   include `input-absent`, the refusal without authorized input.
// - Otherwise a passing record makes the entry `partial`; with none it is `planned`.
// - A record with no reviewed signature counts toward `partial` only.
import { INVENTORY, INVENTORY_SHA256, REGISTER_VERSION } from './inventory';
import { ownerOf } from './owners';
import {
  BASE_CASE_KINDS,
  type CaseKind,
  type EvidenceRecord,
  RECHECKS,
  type Inapplicable,
  type InventoryRow,
  type ModeCoverage,
  type RegisterEntry,
  type Signature,
  type Status,
} from './types';

export interface RegisterInput {
  readonly inventory: readonly InventoryRow[];
  /** Reviewed signatures by the identifier as the register spells it. */
  readonly signatures: ReadonlyMap<string, readonly Signature[]>;
  readonly evidence: readonly EvidenceRecord[];
  readonly inapplicable: readonly Inapplicable[];
}

export interface Register {
  readonly version: number;
  readonly digest: string;
  /** Entries by the upper-case identifier. */
  readonly entries: ReadonlyMap<string, RegisterEntry>;
  /** Entries in register order. */
  readonly list: readonly RegisterEntry[];
}

const INPUT_TREATMENTS: ReadonlySet<string> = new Set(['Snapshot', 'Context', 'Report']);

/** Review records pin the argument rules and modes alongside the identifier.
 * A new spelling, signature, or mode invalidates the old records. */
export function signatureKey(sig: Signature): string {
  return JSON.stringify([
    sig.id,
    sig.source,
    sig.minArgs,
    sig.maxArgs,
    sig.optional,
    sig.modes,
    sig.review,
  ]);
}

/** The case kinds that one signature of `row` needs, in the order the next case is chosen. */
export function requiredKinds(row: InventoryRow, signature: Signature | null): CaseKind[] {
  if (row.treatment === 'Inert') return ['preserved', 'no-action'];
  const kinds: CaseKind[] = [...BASE_CASE_KINDS];
  for (const i of signature?.optional ?? [])
    kinds.push(`optional:${i}:omitted`, `optional:${i}:empty`);
  if (INPUT_TREATMENTS.has(row.treatment)) kinds.push('input-absent');
  return kinds;
}

function deriveEntry(
  row: InventoryRow,
  signatures: readonly Signature[],
  records: readonly EvidenceRecord[],
  inapplicable: readonly Inapplicable[]
): RegisterEntry {
  const passing = records.filter((r) => r.result === 'pass');
  const gaps = records.filter((r) => r.result !== 'pass');
  const ids = new Set(signatures.map((s) => s.id));
  const unbound = passing.filter((r) => r.signature === null || !ids.has(r.signature));
  const modes: ModeCoverage[] = [];
  for (const s of signatures)
    for (const mode of s.modes) {
      const required = requiredKinds(row, s);
      const passed = required.filter((k) =>
        passing.some((r) => r.signature === s.id && r.mode === mode && r.kind === k)
      );
      const skipped = required.filter(
        (k) =>
          !passed.includes(k) &&
          inapplicable.some((x) => x.signature === s.id && x.mode === mode && x.kind === k)
      );
      const missing = required.filter((k) => !passed.includes(k) && !skipped.includes(k));
      const failed = gaps.filter((r) => r.signature === s.id && r.mode === mode).length;
      modes.push({
        owner: s.review?.owners?.find(([key]) => key === mode)?.[1] ?? ownerOf(row),
        reviewed: !!s.review,
        signature: s.id,
        mode,
        passed,
        inapplicable: skipped,
        missing,
        gaps: failed,
      });
    }
  const complete =
    signatures.length > 0 &&
    modes.every((m) => m.reviewed && m.missing.length === 0) &&
    gaps.length === 0;
  let status: Status;
  if (row.treatment === 'Inert') status = 'prohibited';
  else if (complete) status = 'verified';
  else if (INPUT_TREATMENTS.has(row.treatment)) status = 'input-required';
  else if (passing.length > 0) status = 'partial';
  else status = 'planned';

  let next: string | null = null;
  const firstGap = gaps[0];
  const pending = firstGap
    ? modes.find((m) => m.signature === firstGap.signature && m.mode === firstGap.mode)
    : (modes.find((m) => !m.reviewed) ?? modes.find((m) => m.missing.length > 0));
  if (firstGap) next = `fix the ${firstGap.result} case "${firstGap.test.title}"`;
  else if (pending && !pending.reviewed) next = 'review the signature behavior and cost';
  else if (row.treatment === 'Inert') {
    const proven = new Set(unbound.map((r) => r.kind));
    const missing = requiredKinds(row, null).filter((k) => !proven.has(k));
    if (pending) next = `execution is prohibited; add ${pending.missing.join(' and ')} cases`;
    else if (!modes.length && missing.length)
      next = `execution is prohibited; add ${missing.join(' and ')} cases`;
  } else if (signatures.length === 0)
    next =
      row.definition === 'extension'
        ? 'review a signature from independent evidence'
        : `review a signature from ${row.definition}`;
  else if (pending)
    next = `${pending.signature}/${pending.mode}: add the ${pending.missing[0]} case`;
  return Object.freeze({
    ...row,
    key: row.name.toUpperCase(),
    status,
    owner: pending?.owner ?? ownerOf(row),
    signatures,
    modes,
    unbound,
    passes: passing.length,
    gaps,
    next,
  });
}

/** The problems of an input: every record and signature must name what the register holds. */
export function registerProblems(input: RegisterInput): string[] {
  const problems: string[] = [];
  const rows = new Map(input.inventory.map((r) => [r.name, r]));
  const keys = new Set<string>();
  for (const row of input.inventory) {
    const key = row.name.toUpperCase();
    if (keys.has(key)) problems.push(`duplicate identifier ${row.name}`);
    keys.add(key);
  }
  for (const [name, sigs] of input.signatures) {
    const row = rows.get(name);
    if (!row) {
      problems.push(`signatures for ${name}, which the register does not hold`);
      continue;
    }
    const ids = new Set<string>();
    for (const s of sigs) {
      if (ids.has(s.id)) problems.push(`${name}: duplicate signature ${s.id}`);
      ids.add(s.id);
      const max = s.maxArgs ?? Number.POSITIVE_INFINITY;
      if (!s.id.trim()) problems.push(`${name}: empty signature`);
      if (
        (s.maxArgs !== null && (!Number.isSafeInteger(s.maxArgs) || s.maxArgs < 0)) ||
        !Number.isSafeInteger(s.minArgs) ||
        s.minArgs < 0 ||
        s.minArgs > max
      )
        problems.push(`${name}/${s.id}: argument counts`);
      if (
        s.modes.length === 0 ||
        s.modes.some((m) => !m.trim()) ||
        new Set(s.modes).size !== s.modes.length
      )
        problems.push(`${name}/${s.id}: modes`);
      if (
        new Set(s.optional).size !== s.optional.length ||
        s.optional.some((i) => !Number.isSafeInteger(i) || i < 0 || i >= max)
      )
        problems.push(`${name}/${s.id}: optional positions`);
      if (s.source.trim() === '') problems.push(`${name}/${s.id}: no source`);
      if (row.definition !== 'extension' && s.source !== row.definition)
        problems.push(`${name}/${s.id}: wrong source for the function`);
      if (s.maxArgs !== null && s.minArgs + s.optional.length !== s.maxArgs)
        problems.push(`${name}/${s.id}: argument counts disagree with optional positions`);
      const review = s.review;
      if (review) {
        const {
          spelling,
          aliases,
          argumentKinds,
          evaluationOrder,
          resultShape,
          dependencies,
          volatility,
          cost,
          owners = [],
        } = review;
        const spellings = [spelling, ...aliases];
        if (
          new Set(spellings.map((t) => t.toUpperCase())).size !== spellings.length ||
          [...spellings, ...argumentKinds, evaluationOrder, resultShape, dependencies, cost].some(
            (t) => !t.trim()
          ) ||
          !RECHECKS.includes(volatility) ||
          (s.maxArgs === null
            ? argumentKinds.length < Math.max(1, s.minArgs)
            : argumentKinds.length !== s.maxArgs)
        )
          problems.push(`${name}/${s.id}: incomplete signature review`);
        if (
          new Set(owners.map(([mode]) => mode)).size !== owners.length ||
          owners.some(
            ([mode, task]) =>
              !s.modes.includes(mode) || !['4.2', '4.3', '4.4', '4.5', '4.6'].includes(task)
          )
        )
          problems.push(`${name}/${s.id}: mode owner`);
      }
    }
  }
  const seen = new Set<string>();
  for (const r of input.evidence) {
    const row = rows.get(r.name);
    const where = `${r.name} "${r.test.title}"`;
    if (!row) {
      problems.push(`evidence for ${where}: the register does not hold ${r.name}`);
      continue;
    }
    const key = JSON.stringify([r.name, r.signature, r.mode, r.kind, r.test.file, r.test.title]);
    if (seen.has(key)) problems.push(`duplicate evidence ${where}`);
    seen.add(key);
    if (!/^[0-9a-f]{64}$/.test(r.test.sha256)) problems.push(`${where}: digest`);
    if (r.signature === null) {
      if (r.signatureKey !== undefined) problems.push(`${where}: review without a signature`);
      if (r.mode !== null) problems.push(`${where}: a mode without a signature`);
      if (!requiredKinds(row, null).includes(r.kind) && !r.kind.startsWith('optional:'))
        problems.push(`${where}: kind ${r.kind} does not apply to ${row.treatment}`);
      continue;
    }
    const sig = input.signatures.get(r.name)?.find((s) => s.id === r.signature);
    if (!sig) problems.push(`${where}: unknown signature ${r.signature}`);
    else if (r.mode === null || !sig.modes.includes(r.mode))
      problems.push(`${where}: unknown mode`);
    else if (!requiredKinds(row, sig).includes(r.kind)) problems.push(`${where}: kind ${r.kind}`);
    if (sig && r.signatureKey !== signatureKey(sig))
      problems.push(`${where}: review the changed signature`);
  }
  const waived = new Set<string>();
  for (const x of input.inapplicable) {
    const row = rows.get(x.name);
    const sig = input.signatures.get(x.name)?.find((s) => s.id === x.signature);
    const where = `${x.name}/${x.signature}/${x.mode}/${x.kind}`;
    const key = JSON.stringify([x.name, x.signature, x.mode, x.kind]);
    if (waived.has(key)) problems.push(`inapplicable ${where}: duplicate`);
    waived.add(key);
    if (!['boundary', 'error', 'coercion', 'array-or-reference'].includes(x.kind))
      problems.push(`inapplicable ${where}: this case must run`);
    if (sig && x.signatureKey !== signatureKey(sig))
      problems.push(`inapplicable ${where}: review the changed signature`);
    if (!row || !sig || !sig.modes.includes(x.mode))
      problems.push(`inapplicable ${where}: unknown`);
    else if (!requiredKinds(row, sig).includes(x.kind))
      problems.push(`inapplicable ${where}: kind`);
    if (x.reason.trim().length < 12) problems.push(`inapplicable ${where}: no reviewed reason`);
    if (
      input.evidence.some(
        (r) =>
          r.name === x.name &&
          r.signature === x.signature &&
          r.mode === x.mode &&
          r.kind === x.kind &&
          r.result === 'pass'
      )
    )
      problems.push(`inapplicable ${where}: a passing case exists`);
  }
  return problems;
}

/** The register of `input`. Throws when `registerProblems` finds any. */
export function buildRegister(
  input: RegisterInput,
  meta: { readonly version: number; readonly digest: string } = {
    version: REGISTER_VERSION,
    digest: INVENTORY_SHA256,
  }
): Register {
  const problems = registerProblems(input);
  if (problems.length > 0) throw new Error(`function register: ${problems.join('; ')}`);
  const list = input.inventory.map((row) =>
    deriveEntry(
      row,
      input.signatures.get(row.name) ?? [],
      input.evidence.filter((r) => r.name === row.name),
      input.inapplicable.filter((x) => x.name === row.name)
    )
  );
  return Object.freeze({
    version: meta.version,
    digest: meta.digest,
    entries: new Map(list.map((e) => [e.key, e])),
    list: Object.freeze(list),
  });
}

export { INVENTORY };
