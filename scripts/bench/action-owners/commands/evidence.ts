// The fixtures, the outcome rule and the record binding of the command checks (`index.ts`).
//
// - Each case declares its expected outcome code and its expected observation before it runs.
//   The outcome is the expected code only when the run observed every declared field with the
//   declared value. A missing field gives `incomplete`, and another value gives
//   `mismatch.<field>`: a record then fails its subject (`verify`).
// - A record names the subject ID and its fingerprint in the head inventory, and an input
//   digest over the check ID, the adapter, the state, the generated workbook bytes and the case.
//   No record or error holds a path, a workbook value or other dynamic text.
//
// The workbooks are generated (`scripts/fixtures/builder.ts`): one worksheet with numbers in A1
// and B1 (ECMA-376 Part 1, 18.3.1.4, `CT_Cell`, in 18.3.1.73, `CT_Row`). `second` differs only in
// A1, `pair` has two worksheets (Part 1, 18.2.19, `CT_Sheet`), and `broken` is no package at all,
// for a failed open. `frozen` freezes row 1 and column A (Part 1, 18.3.1.66, `CT_Pane`), and holds
// content in A1:B1 and A2:C2, for the grid keys. `gated` hides row 2 (Part 1, 18.3.1.73, `@hidden`)
// and column B (Part 1, 18.3.1.13, `CT_Col`), and protects the sheet (Part 1, 18.3.1.85,
// `CT_SheetProtection`), so every cell is locked, for Enter, Tab and the selection. `redefined` also defines number format id 10, whose built-in code is
// `0.00%` (Part 1, 18.8.30, `numFmt`, `CT_NumFmt`, in 18.8.31, `numFmts`), with another code. A
// pick of Percent then writes the code, not the id: the run sees the read of the workbook's
// number formats in the cell format that it writes.

import { buildXlsx, c, row } from '../../../fixtures/builder.ts';
import {
  subjectsOf,
  type Adapter,
  type Inventory,
  type OutcomeEvidence,
  type SubjectState,
} from '../../action-inventory/index.ts';
import { sha256 } from '../../action-inventory/redact.ts';
import { S, type SubjectKey } from './subjects.ts';

const CELLS = row(1, [c('A1', 1), c('B1', 2)]);

/** The generated inputs. */
export const BOOKS = {
  first: () => buildXlsx({ sheets: [{ name: 'S', rows: CELLS }] }),
  second: () => buildXlsx({ sheets: [{ name: 'S', rows: row(1, [c('A1', 5), c('B1', 2)]) }] }),
  broken: () => new Uint8Array([0x50, 0x4b, 0x05, 0x06, 0x00, 0x00]),
  pair: () =>
    buildXlsx({
      sheets: [
        { name: 'S', rows: row(1, [c('A1', 1)]) },
        { name: 'T', rows: row(1, [c('A1', 3)]) },
      ],
    }),
  frozen: () =>
    buildXlsx({
      sheets: [
        {
          name: 'S',
          rows: CELLS + row(2, [c('A2', 3), c('B2', 4), c('C2', 5)]),
          viewChildren:
            '<pane xSplit="1" ySplit="1" topLeftCell="B2" activePane="bottomRight" state="frozen"/>',
        },
      ],
    }),
  gated: () =>
    buildXlsx({
      sheets: [
        {
          name: 'S',
          cols: '<cols><col min="2" max="2" width="10" hidden="1" customWidth="1"/></cols>',
          rows:
            row(1, [c('A1', 1), c('B1', 2), c('C1', 3), c('D1', 4)]) +
            row(2, [c('A2', 5), c('C2', 6)], 'hidden="1"') +
            row(3, [c('A3', 7), c('C3', 8), c('D3', 9)]) +
            row(4, [c('A4', 10), c('C4', 11), c('D4', 12)]),
          beforeMerges: '<sheetProtection sheet="1"/>',
        },
      ],
    }),
  redefined: () =>
    buildXlsx({
      sheets: [{ name: 'S', rows: CELLS }],
      styles: { numFmts: ['<numFmt numFmtId="10" formatCode="0.0%"/>'] },
    }),
} as const;
export type BookKey = keyof typeof BOOKS;

/** A value that a run observes: a count, a flag, or a fixed token. */
export type Observed = number | boolean | string | null;
export type Observation = Readonly<Record<string, Observed>>;

/** One check of one subject: its runtime and state, and what it must observe. */
export interface CaseSpec {
  /** Stable check ID, prefixed `commands.`. */
  readonly check: string;
  readonly subject: SubjectKey;
  readonly adapter: Adapter;
  readonly state: SubjectState;
  /** `positive` proves the path; `control` proves a refusal, a near miss or an isolation. */
  readonly role: 'positive' | 'control';
  readonly expected: string;
  readonly books: readonly BookKey[];
  /** The fixed setup of the case, digested with the bytes. Plain JSON. */
  readonly input: unknown;
  readonly want: Observation;
}

const OUTCOME = /^[a-z0-9][a-z0-9.\-]{0,63}$/;

/** The outcome code of one run. */
export function outcomeOf(spec: Pick<CaseSpec, 'want' | 'expected'>, seen: Observation | null) {
  if (!seen) return 'incomplete';
  for (const [key, value] of Object.entries(spec.want)) {
    if (!Object.hasOwn(seen, key)) return 'incomplete';
    if (seen[key] !== value) {
      const code = `mismatch.${key.toLowerCase()}`;
      return OUTCOME.test(code) ? code : 'mismatch';
    }
  }
  return spec.expected;
}

const digests = new Map<BookKey, string>();
function bookDigest(key: BookKey): string {
  let d = digests.get(key);
  if (!d) digests.set(key, (d = sha256(Buffer.from(BOOKS[key]()).toString('hex'))));
  return d;
}

/** The digest of the executed input: the check, runtime, state, bytes and case input. */
export function inputDigest(spec: CaseSpec): string {
  return sha256(
    JSON.stringify([
      spec.check,
      spec.adapter,
      spec.state,
      spec.books.map(bookDigest),
      spec.input,
      spec.want,
      spec.expected,
    ])
  );
}

/**
 * The records of executed cases, bound to the head inventory. A case whose subject is absent
 * from the head, or whose subject changed its adapters or states, gives an error and no record.
 */
export function bindRecords(
  head: Inventory,
  runs: readonly { readonly spec: CaseSpec; readonly seen: Observation | null }[]
): { records: OutcomeEvidence[]; errors: string[] } {
  const subjects = subjectsOf(head);
  const records: OutcomeEvidence[] = [];
  const errors: string[] = [];
  const same = (a: readonly string[], b: readonly string[]) =>
    a.length === b.length && a.every((x) => b.includes(x));
  for (const { spec, seen } of runs) {
    const declared = S[spec.subject];
    const current = subjects.get(declared.id);
    if (!current || current.kind !== declared.kind) {
      errors.push(`commands: ${spec.check} subject-missing`);
      continue;
    }
    if (!same(current.adapters, declared.adapters) || !same(current.states, declared.states)) {
      errors.push(`commands: ${spec.check} subject-changed`);
      continue;
    }
    const adapters: readonly Adapter[] = declared.adapters;
    const states: readonly SubjectState[] = declared.states;
    if (!adapters.includes(spec.adapter) || !states.includes(spec.state)) {
      errors.push(`commands: ${spec.check} not-required`);
      continue;
    }
    const actual = outcomeOf(spec, seen);
    if (actual !== spec.expected) errors.push(`commands: ${spec.check} ${actual}`);
    records.push({
      subject: { kind: declared.kind, id: declared.id },
      fingerprint: current.fingerprint,
      check: spec.check,
      adapter: spec.adapter,
      state: spec.state,
      inputDigest: inputDigest(spec),
      expected: spec.expected,
      actual,
    });
  }
  return { records, errors };
}
