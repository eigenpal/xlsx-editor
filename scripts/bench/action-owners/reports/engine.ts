// The engine of the report checks. It builds and opens the workbooks of each case, runs the case
// with a call wrapper that counts each production call and records its arguments, and reads the
// work counters of the report preview (`pivot-work.ts`) and of the sheet index. It never resets a
// counter: it reads each one before and after the case, so another reader of the counters in the
// same process sees the same totals.
//
// A record proves a site only when `actual === expected`. A site needs records with at least
// two expected outcomes, so a site that gives the same answer for every input does not pass, and
// every record must show the calls that the site requires (`verifyRecords`).
//
// The input digest covers the check ID, the mode (source or shipped), the bytes of each
// generated workbook, and the transcript of the executed calls with their arguments as they were
// at the call. The outcome is the result and each pinned counter, as one string; `index.ts` keeps
// it inside a digest, so no workbook value reaches the evidence. An error names a check ID or a
// site label, never a path, a name, or a value.

import { createHash } from 'node:crypto';
import { buildXlsx, type FixtureWorkbook } from '../../../fixtures/builder.ts';
import type {
  PackagePart,
  XlsxPackage,
} from '../../../../packages/core/src/store/package/package.ts';
import type { SubjectState } from '../../action-inventory/index.ts';
import { labelOf, OWNER, SITES } from './sites.ts';

/** A wrapped production call: the engine counts it by `name` and records its arguments. */
export type Call = <A extends unknown[], R>(
  name: string,
  fn: (...args: A) => R
) => (...args: A) => R;

/** A workbook of a case: a fixture to build, or bytes that a fixture script built. */
export type Book = FixtureWorkbook | (() => Uint8Array);

/** The production functions and counters that a case runs. Source or shipped. */
export interface Runtime {
  readonly mode: 'source' | 'shipped';
  readonly readXlsx: (bytes: Uint8Array) => { ok: true; pkg: XlsxPackage } | { ok: false };
  /** The counters of the run, read before and after each case. */
  readonly counters: () => Readonly<Record<string, number>>;
}

/** One check. */
export interface OwnerCase<R extends Runtime = Runtime> {
  /** A stable ID that starts with `reports.`. */
  readonly check: string;
  /** The site IDs that the case covers. */
  readonly ids: readonly string[];
  readonly books: readonly Book[];
  /** The result and the pinned counter deltas, fixed before the run. */
  readonly expected: { readonly result: unknown; readonly work: Readonly<Record<string, number>> };
  /** The state of the subject in this case. `active` when absent. */
  readonly state?: SubjectState;
  /** A case can wait: an editor load or a runtime run is a promise. */
  readonly run: (
    pkgs: readonly XlsxPackage[],
    call: Call,
    rt: R,
    bytes: readonly Uint8Array[]
  ) => unknown;
}

/** One executed check of one site. */
export interface CheckRecord {
  readonly id: string;
  readonly check: string;
  readonly state: SubjectState;
  /** The outcome that the check requires, fixed before the run. */
  readonly expected: string;
  /** The outcome that the check observed, or `error`. */
  readonly actual: string;
  readonly inputDigest: string;
  /** The entry calls of the case, and every counter delta that is not zero. */
  readonly calls: Readonly<Record<string, number>>;
}

const isPlain = (v: object) => {
  const proto = Object.getPrototypeOf(v);
  return proto === Object.prototype || proto === null;
};

/**
 * An encoder of call arguments. A number, a string, a boolean, `null` and `undefined` stay; an
 * array and a plain object are encoded item by item. A package, a part, the tree of a part, or a
 * shared string item of a generated workbook becomes its origin, and bytes their digest. A
 * package that a case derives, such as the package after an edit, becomes the origins of its
 * parts, and `derived` for a part that no generated workbook holds: the call that derived it is
 * in the transcript. Any other value has no stable encoding, so the check fails.
 */
function argumentEncoder(pkgs: readonly XlsxPackage[]): (value: unknown) => unknown {
  const origin = new Map<object, string>();
  pkgs.forEach((pkg, i) => {
    origin.set(pkg, `book${i}`);
    for (const [name, part] of pkg.parts) {
      origin.set(part, `book${i}:${name}`);
      if (part.kind !== 'xml') continue;
      origin.set(part.xml, `book${i}:${name}:xml`);
      if (part.xml.root.kind === 'sst')
        part.xml.root.children.forEach((item, k) => {
          if (item.type === 'element') origin.set(item, `book${i}:${name}:item${k}`);
        });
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
    const known = origin.get(value);
    if (known) return { from: known };
    // Bytes that a case passes on, such as a generated workbook to load, by their digest.
    if (value instanceof Uint8Array) return { bytes: sha256(value) };
    if (Array.isArray(value)) return value.map((v) => encode(v, depth + 1));
    const parts = (value as Partial<XlsxPackage>).parts;
    if (parts instanceof Map)
      return {
        package: [...parts]
          .map(([name, part]: [string, PackagePart]) => [name, origin.get(part) ?? 'derived'])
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

const sha256 = (data: string | Uint8Array) => createHash('sha256').update(data).digest('hex');

/**
 * Runs each case once and gives one record for each case and site. A case that throws, or whose
 * workbook does not open, gives `error`, never a pass. A preview call with an opened package
 * also counts the call `opened`.
 */
export async function runCases<R extends Runtime>(
  cases: readonly OwnerCase<R>[],
  rt: R
): Promise<CheckRecord[]> {
  const out: CheckRecord[] = [];
  for (const k of cases) {
    const entries: Record<string, number> = {};
    const transcript: unknown[] = [];
    const deltas: Record<string, number> = {};
    let bytes: Uint8Array[] = [];
    let actual: string;
    try {
      bytes = k.books.map((b) => (typeof b === 'function' ? b() : buildXlsx(b)));
      const pkgs = bytes.map((b) => {
        const read = rt.readXlsx(b);
        if (!read.ok) throw new Error('a generated workbook does not open');
        return read.pkg;
      });
      const encode = argumentEncoder(pkgs);
      const call: Call =
        (name, fn) =>
        (...args) => {
          entries[name] = (entries[name] ?? 0) + 1;
          if (name === 'previewWithBudget' && args[1] !== undefined)
            entries.opened = (entries.opened ?? 0) + 1;
          transcript.push([name, args.map((a) => encode(a))]);
          return fn(...args);
        };
      const before = rt.counters();
      const result = await k.run(pkgs, call, rt, bytes);
      const after = rt.counters();
      for (const name of Object.keys(after)) deltas[name] = after[name]! - (before[name] ?? 0);
      deltas.shipped = rt.mode === 'shipped' ? 1 : 0;
      const pinned: Record<string, number> = {};
      for (const name of Object.keys(k.expected.work)) pinned[name] = deltas[name] ?? Number.NaN;
      actual = outcome(result, pinned);
    } catch {
      actual = 'error';
    }
    const calls: Record<string, number> = { ...entries };
    for (const [name, n] of Object.entries(deltas)) if (n !== 0) calls[name] = n;
    const hash = createHash('sha256').update(k.check).update('\0').update(rt.mode).update('\0');
    for (const b of bytes) hash.update(sha256(b)).update('\0');
    const inputDigest = hash.update(JSON.stringify(transcript)).digest('hex');
    const expected = outcome(k.expected.result, k.expected.work);
    for (const id of k.ids)
      out.push({
        id,
        check: k.check,
        state: k.state ?? 'active',
        expected,
        actual,
        inputDigest,
        calls,
      });
  }
  return out;
}

const CHECK_ID = new RegExp(`^${OWNER}\\.[a-z0-9][a-z0-9.-]{0,120}$`);

/**
 * The problems of a set of records against the sites, empty when every site is verified. A site
 * fails without a record, with a record whose outcome is not the expected one, with a record that
 * misses a required call, or with one expected outcome only (no fault control). A check ID must
 * be in `allowed`.
 */
export function verifyRecords(
  records: readonly CheckRecord[],
  allowed: ReadonlySet<string>,
  ids: readonly string[] = Object.keys(SITES)
): string[] {
  const problems: string[] = [];
  const seen = new Set<string>();
  for (const r of records) {
    const label = labelOf(r.id);
    const key = `${r.id}\0${r.check}`;
    if (seen.has(key)) problems.push(`${label} ${r.check}: duplicate record`);
    seen.add(key);
    if (!allowed.has(r.check) || !CHECK_ID.test(r.check))
      problems.push(`${label}: a check is not in the list`);
    if (!/^[0-9a-f]{64}$/.test(r.inputDigest))
      problems.push(`${label} ${r.check}: the input digest is not SHA-256`);
    if (!SITES[r.id]) problems.push(`${label} ${r.check}: the record names no listed site`);
  }
  for (const id of ids) {
    const site = SITES[id];
    if (!site) {
      problems.push(`${labelOf(id)}: no check covers the site`);
      continue;
    }
    const mine = records.filter((r) => r.id === id);
    if (mine.length === 0) problems.push(`${site.label}: no record`);
    for (const state of site.states)
      if (mine.length > 0 && !mine.some((r) => r.state === state))
        problems.push(`${site.label}: no record in state ${state}`);
    if (mine.some((r) => !site.states.includes(r.state)))
      problems.push(`${site.label}: a record is in a state that the site does not need`);
    if (new Set(mine.map((r) => r.expected)).size < 2)
      problems.push(`${site.label}: no fault control with another outcome`);
    for (const r of mine) {
      if (r.actual !== r.expected)
        problems.push(`${site.label} ${r.check}: the outcome is not verified`);
      for (const name of site.calls)
        if (!((r.calls[name] ?? 0) > 0))
          problems.push(`${site.label} ${r.check}: no observed ${name}`);
    }
  }
  return problems;
}
