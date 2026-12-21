// The engine of the drawing checks. It builds and opens the workbooks of each case, runs the
// case with a call wrapper that counts each production call and records its arguments, and reads
// the work probe of the store (`store/work-probe.ts`) and the sheet index counters. The work of a
// preview cache is part of the result of its case. A record proves a site only when
// `actual === expected`; a site needs a positive case and a fault control with another expected
// outcome in each required state (`verifyChecks`).
//
// The input digest covers the check ID, the bytes of each generated workbook, and the transcript
// of the executed calls with their arguments as they were at the call. The outcome is the result
// and each pinned counter, as one string: the caller keeps it inside a digest, so no workbook
// value reaches the evidence.

import { createHash } from 'node:crypto';
import {
  readXlsx,
  type PackagePart,
  type XlsxPackage,
} from '../../../../packages/core/src/store/package/package.ts';
import {
  workCounterNames,
  workProbeTestRecorder,
} from '../../../../packages/core/src/store/work-probe.ts';
import { sheetIndexTestRecorder } from '../../../../packages/core/src/store/workbook/sheet-index.ts';
import { linkedRecordWork } from '../../../../packages/core/src/store/structure/sheet-verdicts.ts';
import { buildXlsx, CHECK_IDS, SITES, type Call, type OwnerCase } from './cases.ts';

/** One executed check of one site. */
export interface CheckRecord {
  /** The subject ID of the inventory. */
  readonly id: string;
  readonly check: string;
  readonly state: OwnerCase['state'];
  /** The outcome that the check requires, fixed before the run. */
  readonly expected: string;
  /** The outcome that the check observed, or `error`. */
  readonly actual: string;
  readonly inputDigest: string;
  /** The entry calls of the case, and every counter that is not zero. */
  readonly calls: Readonly<Record<string, number>>;
}

const isPlain = (v: object) => {
  const proto = Object.getPrototypeOf(v);
  return proto === Object.prototype || proto === null;
};

/**
 * An encoder of call arguments. A number, a string, a boolean, `null` and `undefined` stay, an
 * array and a plain object are encoded item by item. A package or a part of a generated workbook
 * becomes its origin; a package that a case composes becomes the origins of its parts. Any other
 * value has no stable encoding, so the check fails.
 */
function argumentEncoder(pkgs: readonly XlsxPackage[]): (value: unknown) => unknown {
  const origin = new Map<object, string>();
  pkgs.forEach((pkg, i) => {
    origin.set(pkg, `book${i}`);
    for (const [name, part] of pkg.parts) {
      origin.set(part, `book${i}:${name}`);
      if (part.kind === 'xml') origin.set(part.xml, `book${i}:${name}:xml`);
    }
  });
  const encode = (value: unknown, depth = 0): unknown => {
    if (depth > 8) throw new Error('an argument is too deep');
    if (value === undefined) return { undefined: true };
    if (value === null || typeof value !== 'object') {
      if (typeof value === 'function' || typeof value === 'symbol' || typeof value === 'bigint')
        throw new Error('an argument has no stable encoding');
      return value;
    }
    if (Array.isArray(value)) return value.map((v) => encode(v, depth + 1));
    const known = origin.get(value);
    if (known) return { from: known };
    const parts = (value as Partial<XlsxPackage>).parts;
    if (parts instanceof Map)
      return {
        package: [...parts]
          .map(([name, part]: [string, PackagePart]) => {
            const from = origin.get(part);
            if (!from) throw new Error('a part of an argument has no origin');
            return [name, from];
          })
          .sort((a, b) => (a[0]! < b[0]! ? -1 : a[0]! > b[0]! ? 1 : 0)),
      };
    if (isPlain(value))
      return Object.keys(value)
        .sort()
        .map((k) => [k, encode((value as Record<string, unknown>)[k], depth + 1)]);
    throw new Error('an argument has no stable encoding');
  };
  return encode;
}

/** The outcome: the result, then each pinned counter by name. */
export function outcome(result: unknown, work: Readonly<Record<string, number>>): string {
  const pins = Object.keys(work)
    .sort()
    .map((k) => `;${k}=${work[k]}`);
  return `result=${JSON.stringify(result ?? null)}${pins.join('')}`;
}

function open(bytes: Uint8Array): XlsxPackage {
  const read = readXlsx(bytes);
  if (!read.ok) throw new Error('the generated workbook does not open');
  return read.pkg;
}

/** Runs each case once and gives one record for each case and site. A throw gives `error`. */
export function runCases(cases: readonly OwnerCase[]): CheckRecord[] {
  const probe = workProbeTestRecorder();
  const index = sheetIndexTestRecorder();
  const out: CheckRecord[] = [];
  for (const k of cases) {
    const entries: Record<string, number> = {};
    const transcript: unknown[] = [];
    let observed: Record<string, number> = {};
    let actual: string;
    let bytes: Uint8Array[] = [];
    try {
      bytes = k.books.map(buildXlsx);
      const pkgs = bytes.map(open);
      const encode = argumentEncoder(pkgs);
      const call: Call =
        (name, fn) =>
        (...args) => {
          entries[name] = (entries[name] ?? 0) + 1;
          transcript.push([name, args.map((a) => encode(a))]);
          return fn(...args);
        };
      probe.reset();
      index.reset();
      linkedRecordWork.records = 0;
      linkedRecordWork.refs = 0;
      linkedRecordWork.lookups = 0;
      const result = k.run(pkgs, call);
      const work = probe.snapshot();
      observed = {
        sheetIndexBuilds: index.builds,
        sheetIndexCells: index.cells,
        structureLinkedRecords: linkedRecordWork.records,
        structureLinkedRefs: linkedRecordWork.refs,
        structureLinkedLookups: linkedRecordWork.lookups,
      };
      for (const name of workCounterNames()) observed[name] = work[name];
      const pinned: Record<string, number> = {};
      for (const name of Object.keys(k.expected.work)) pinned[name] = observed[name] ?? Number.NaN;
      actual = outcome(result, pinned);
    } catch {
      actual = 'error';
    }
    const calls: Record<string, number> = { ...entries };
    for (const [name, n] of Object.entries(observed)) if (n !== 0) calls[name] = n;
    const hash = createHash('sha256').update(k.check).update('\0').update('source').update('\0');
    for (const b of bytes) hash.update(createHash('sha256').update(b).digest('hex')).update('\0');
    const inputDigest = hash.update(JSON.stringify(transcript)).digest('hex');
    const expected = outcome(k.expected.result, k.expected.work);
    for (const id of k.ids)
      out.push({ id, check: k.check, state: k.state, expected, actual, inputDigest, calls });
  }
  return out;
}

/**
 * The problems of a set of records against the sites, empty when every site is verified. A site
 * fails without a record in each of its states, with a record whose outcome is not the expected
 * one, with a record that misses a required call, or with one expected outcome only in a state.
 * A problem names a check ID or a site label, never a path or a value.
 */
export function verifyChecks(
  records: readonly CheckRecord[],
  ids: readonly string[] = Object.keys(SITES)
): string[] {
  const problems: string[] = [];
  const seen = new Set<string>();
  const allowed = new Set(CHECK_IDS);
  const label = (id: string) => SITES[id]?.label ?? 'drawings.site.unknown';
  for (const r of records) {
    const key = `${label(r.id)} ${r.check}`;
    if (seen.has(`${r.id} ${r.check}`)) problems.push(`${key}: duplicate record`);
    seen.add(`${r.id} ${r.check}`);
    if (!allowed.has(r.check)) problems.push(`${label(r.id)}: check is not in the allowlist`);
    if (!/^[0-9a-f]{64}$/.test(r.inputDigest)) problems.push(`${key}: input digest is not SHA-256`);
    if (!SITES[r.id]) problems.push(`${key}: the record names no covered site`);
  }
  for (const id of ids) {
    const site = SITES[id];
    if (!site) {
      problems.push(`${label(id)}: no check covers the site`);
      continue;
    }
    const mine = records.filter((r) => r.id === id);
    for (const state of site.states) {
      const inState = mine.filter((r) => r.state === state);
      if (inState.length === 0) problems.push(`${site.label}: no record in state ${state}`);
      if (new Set(inState.map((r) => r.expected)).size < 2)
        problems.push(`${site.label}: no fault control in state ${state}`);
    }
    for (const r of mine) {
      if (r.actual !== r.expected)
        problems.push(`${site.label} ${r.check}: outcome is not verified`);
      for (const name of site.calls)
        if (!((r.calls[name] ?? 0) > 0))
          problems.push(`${site.label} ${r.check}: no call of ${name}`);
    }
  }
  return problems;
}
