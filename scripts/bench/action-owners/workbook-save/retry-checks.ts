// Executed checks of partial saves, limited retries and the write fallback of the save copy
// (server task 2.4; design section 5, "Save and recovery", of the change
// `server-workbook-calculation`). Each check uses the result ledger test host of the server
// (`workbook-results/__tests__/results-fixtures.ts`): a real writer over a small synthetic
// workbook, a real ledger, and supplied results. No evaluator, worker or file is used. It then
// calls the production `saveWorkbookCopy`, and reopens the saved bytes.
//
// - A partial run writes the results it has: each other formula keeps its cache, and the saved
//   workbook records an incomplete calculation (`x:calcPr/@calcCompleted`, `CT_CalcPr`, ECMA-376
//   Part 1, 18.2.2).
// - A retry that ends without a publication is refused by a save after calculation; an explicit
//   stale save then keeps the earlier partial generation as incomplete. A retry that publishes
//   saves every result.
// - A cell that core refuses (`x:c/@vm`, `CT_Cell`, 18.3.1.4) leaves the write and keeps its
//   cached `x:v` (18.3.1.96): the save is incomplete. At most `MAX_WRITE_FALLBACKS` (16) refused
//   cells fall back; one more ends the save with the refusal of core.
// - A save with a plan on a workbook whose `x:calcPr` is not one direct child is refused, also
//   after an explicit run on an unchanged revision: the checkpoint bytes do not hold the values.
//
// A save after an edit of a workbook with a wrapped `x:calcPr` cannot be checked: the live store
// refuses that edit (`invalid-part`) before any save.
import {
  attr,
  cellKey,
  child,
  sheetIndex,
  workbookIndex,
  xmlPartOf,
  type XlsxPackage,
} from '../../../../packages/core/src/store/index.ts';
import { readXlsx } from '../../../../packages/core/src/store/package/package.ts';
import {
  calculate,
  edit,
  ledgerOf,
  quantityBook,
  totals,
  writerOf,
} from '../../../../packages/server/src/workbook-results/__tests__/results-fixtures.ts';
import type { ResultLedger } from '../../../../packages/server/src/workbook-results/ledger.ts';
import type { SuppliedResult } from '../../../../packages/server/src/workbook-results/types.ts';
import { MAX_WRITE_FALLBACKS } from '../../../../packages/server/src/workbook-save/cache-write-fallback.ts';
import {
  saveWorkbookCopy,
  type SaveCopyResult,
} from '../../../../packages/server/src/workbook-save/save-copy.ts';
import { buildXlsx, row } from '../../../fixtures/builder.ts';
import { code, runCase, type Observation } from '../supervisor/observe.ts';
import { loadedIdentity } from './harness.ts';
import { A3, SUM } from './save-checks.ts';
import { RESULTS_OF, SAVE_COPY, SAVE_SERIALIZE } from './subjects.ts';
import { withWrappedCalc } from './write-checks.ts';

/** The harness identity of this family, taken when the module loads: the code that runs. */
export const RETRY_IDENTITY = loadedIdentity('retry');

const PLAIN = { kind: 'plain', unattended: false } as const;
const STALE = { kind: 'stale-save', unattended: false } as const;
const AFTER = { kind: 'after-calculation', unattended: false } as const;

/** The cached `x:v` of `sheet` at row 0 and `col`, as a small count, or `none`. */
function cached(pkg: XlsxPackage, sheet: string, col: number): number | string {
  const entry = workbookIndex(pkg)!.sheets.find((s) => s.name === sheet)!;
  const el = sheetIndex(xmlPartOf(pkg, entry.partName)!).cells.get(cellKey(0, col))?.el;
  const text = el && child(el, 'x:v')?.children.find((n) => n.type === 'text');
  const n = text && 'value' in text ? Number(text.value) : Number.NaN;
  return Number.isSafeInteger(n) && n >= 0 && n <= 9999 ? n : 'none';
}

/** `set` when the saved workbook records a completed calculation (the default), else `none`. */
function completed(pkg: XlsxPackage): string {
  const calcPr = child(xmlPartOf(pkg, workbookIndex(pkg)!.mainPart)!.root, 'x:calcPr');
  return calcPr && attr(calcPr, 'calcCompleted') === '0' ? 'none' : 'set';
}

/** Fixed short tokens of refusal codes longer than a code facet can hold. */
const SHORT: Readonly<Record<string, string>> = Object.freeze({
  'ambiguous-calc-properties': 'ambiguous-calc',
});

/** The facts of a refused save, or undefined for a save that returned bytes. */
function refused(r: SaveCopyResult): string | undefined {
  if (r.ok) return undefined;
  return code([
    ['stage', r.stage],
    ['why', r.stage === 'decision' ? r.decision.action : (SHORT[r.code] ?? r.code)],
  ]);
}

/**
 * The reopened facts of a save of `sheet`: caches, refused cells, B1, C1 and the flag. A retry
 * names no refused cells: its code keeps 64 characters with the reason of the retry.
 */
function savedFacts(r: SaveCopyResult, sheet: string, first: [string, string | number]): string {
  const no = refused(r);
  if (no !== undefined || !r.ok) return no!;
  const read = readXlsx(r.bytes);
  if (!read.ok) return code([['reopen', 'refused']]);
  return code([
    first,
    ['written', r.written],
    ...(first[0] === 'retry' ? [] : [['refused', r.refused.length] as [string, number]]),
    ['b1', cached(read.pkg, sheet, 1)],
    ['c1', cached(read.pkg, sheet, 2)],
    ['done', completed(read.pkg)],
  ]);
}

/** A session of the quantity workbook after one accepted edit of `Inputs!A3`. */
function edited() {
  const w = writerOf(quantityBook());
  const ledger = ledgerOf(w);
  edit(w, 'A3', { type: 'number', value: A3 });
  ledger.observe(w.view()!);
  return { w, ledger };
}

/** The steps of a check. A fault control substitutes one with a harness-only defect. */
export interface RetrySteps {
  /** How a retry ends: `end` with a reason, or publish its results. */
  end(ledger: ResultLedger, ticket: Parameters<ResultLedger['end']>[0], how: RetryEnd): void;
  /** The number of refused cells of a fallback check: the cells of its book and of its run. */
  fallbackCount(count: number): number;
  /** The workbook of a fallback check: `count` formula cells, each with value metadata. */
  metadataBook(count: number): Uint8Array;
  /** The workbook of an unchanged check, with its `x:calcPr` wrapped. */
  wrappedBook(): Uint8Array;
}

export type RetryEnd = 'timeout' | 'cancelled' | 'published';

/**
 * `Inputs!A1` = 2, then `count` cells B1, C1, ... with `x:f` `A1*k` and the cache 0, each with
 * `@vm`: core refuses a result for them.
 */
function metadataBook(count: number): Uint8Array {
  const cells = ['<c r="A1"><v>2</v></c>'];
  for (let i = 0; i < count; i += 1)
    cells.push(`<c r="${String.fromCharCode(66 + i)}1" vm="1"><f>A1*${i + 2}</f><v>0</v></c>`);
  return buildXlsx({ sheets: [{ name: 'Inputs', rows: row(1, cells) }] });
}

/** `Inputs!A1` = 2 and `B1` = `A3+1` with cache 1, an incomplete calculation, `x:calcPr` wrapped. */
function wrappedBook(): Uint8Array {
  return withWrappedCalc(
    buildXlsx({
      calcPr: 'calcCompleted="0" fullCalcOnLoad="1"',
      sheets: [
        {
          name: 'Inputs',
          rows: row(1, ['<c r="A1"><v>2</v></c>', '<c r="B1"><f>A3+1</f><v>1</v></c>']),
        },
      ],
    })
  );
}

export const REAL_STEPS: RetrySteps = Object.freeze({
  end: (ledger: ResultLedger, ticket: Parameters<ResultLedger['end']>[0], how: RetryEnd) => {
    if (how !== 'published') return void ledger.end(ticket, how);
    if (!ledger.stage(ticket, totals(SUM)).ok) throw new Error('the retry does not stage');
    if (!ledger.publish(ticket).ok) throw new Error('the retry does not publish');
  },
  fallbackCount: (count: number) => count,
  metadataBook,
  wrappedBook,
});

/** A run of B1 only, then a plain save: one cache, five formulas keep theirs. */
function partialSave(): string {
  const { w, ledger } = edited();
  calculate(ledger, totals(SUM).slice(0, 1));
  return savedFacts(saveWorkbookCopy(w, ledger, PLAIN), 'Totals', ['caches', 'current']);
}

/**
 * A run of B1 only, then a retry that ends as `how`. A save after calculation either saves, or
 * is refused with a reason; after a refusal an explicit stale save follows.
 */
function retrySave(how: RetryEnd, steps: RetrySteps): string {
  const { w, ledger } = edited();
  calculate(ledger, totals(SUM).slice(0, 1));
  if (!ledger.request().ok) throw new Error('the retry is not requested');
  const run = ledger.begin();
  if (!run.ok) throw new Error('the retry does not begin');
  steps.end(ledger, run.ticket, how);
  const after = saveWorkbookCopy(w, ledger, AFTER);
  if (after.ok) return savedFacts(after, 'Totals', ['retry', 'none']);
  const reason =
    after.stage === 'decision'
      ? after.decision.action === 'refused'
        ? after.decision.reason
        : after.decision.action
      : after.code;
  return savedFacts(saveWorkbookCopy(w, ledger, STALE), 'Totals', ['retry', reason]);
}

/** `count` refused cells: an edit of `Inputs!A1` to 3, a run of every formula, a plain save. */
function fallbackSave(cells: number, steps: RetrySteps): string {
  const count = steps.fallbackCount(cells);
  const w = writerOf(steps.metadataBook(count));
  const ledger = ledgerOf(w);
  edit(w, 'A1', { type: 'number', value: 3 });
  ledger.observe(w.view()!);
  const results = Array.from({ length: count }, (_, i): SuppliedResult => ({
    sheet: 'Inputs',
    row: 0,
    col: i + 1,
    formula: `A1*${i + 2}`,
    result: { kind: 'number', value: 3 * (i + 2) },
  }));
  calculate(ledger, results);
  return savedFacts(saveWorkbookCopy(w, ledger, PLAIN), 'Inputs', ['caches', 'current']);
}

/** An unchanged session of the wrapped workbook with a run of B1, then a plain save. */
function unchangedSave(steps: RetrySteps): string {
  const w = writerOf(steps.wrappedBook());
  const ledger = ledgerOf(w);
  calculate(ledger, [
    { sheet: 'Inputs', row: 0, col: 1, formula: 'A3+1', result: { kind: 'number', value: 1 } },
  ]);
  const r = saveWorkbookCopy(w, ledger, PLAIN);
  const no = refused(r);
  if (no !== undefined || !r.ok) return no!;
  const image = w.checkpoint();
  const same =
    !!image &&
    image.bytes.byteLength === r.bytes.byteLength &&
    image.bytes.every((b, i) => b === r.bytes[i]);
  return code([
    ['caches', r.caches],
    ['written', r.written],
    ['bytes', same ? 'checkpoint' : 'new'],
  ]);
}

export interface RetryCase {
  readonly check: string;
  readonly ids: readonly string[];
  readonly role: Observation['role'];
  readonly expected: string;
  readonly body: (steps: RetrySteps) => string;
}

const R = 'workbook-save.retry';
const SAVED = [RESULTS_OF, SAVE_COPY, SAVE_SERIALIZE];

// Each outcome is counted by hand. The edit sets `Inputs!A3` to 4: B1 = SUM(Inputs!A1:A3) = 9,
// C1 = B1*2 = 18. The imported caches of B1 and C1 are 999 and 1998.
export const RETRY_CASES: readonly RetryCase[] = [
  {
    // B1 only: one cache; C1 keeps 1998; the workbook records an incomplete calculation.
    check: `${R}.partial-run`,
    ids: SAVED,
    role: 'positive',
    expected: `caches-current.written-1.refused-0.b1-${SUM}.c1-1998.done-none`,
    body: () => partialSave(),
  },
  {
    // The retry times out: the save after calculation is refused, the stale save keeps the
    // partial generation of B1.
    check: `${R}.failed-timeout`,
    ids: SAVED,
    role: 'positive',
    expected: `retry-calculation-failed.written-1.b1-${SUM}.c1-1998.done-none`,
    body: (steps) => retrySave('timeout', steps),
  },
  {
    check: `${R}.failed-cancelled`,
    ids: SAVED,
    role: 'positive',
    expected: `retry-calculation-failed.written-1.b1-${SUM}.c1-1998.done-none`,
    body: (steps) => retrySave('cancelled', steps),
  },
  {
    // The retry publishes all six: the save after calculation is current and complete.
    check: `${R}.published`,
    ids: SAVED,
    role: 'control',
    expected: `retry-none.written-6.b1-${SUM}.c1-${SUM * 2}.done-set`,
    body: (steps) => retrySave('published', steps),
  },
  {
    // Two refused cells fall back: no cache is written, B1 and C1 keep 0, incomplete.
    check: `${R}.fallback-two`,
    ids: SAVED,
    role: 'positive',
    expected: 'caches-current.written-0.refused-2.b1-0.c1-0.done-none',
    body: (steps) => fallbackSave(2, steps),
  },
  {
    // The limit: every one of the 16 refused cells falls back.
    check: `${R}.fallback-limit`,
    ids: SAVED,
    role: 'positive',
    expected: `caches-current.written-0.refused-${MAX_WRITE_FALLBACKS}.b1-0.c1-0.done-none`,
    body: (steps) => fallbackSave(MAX_WRITE_FALLBACKS, steps),
  },
  {
    // One more than the limit: the save ends with the refusal of core and is never serialized.
    check: `${R}.fallback-over-limit`,
    ids: [RESULTS_OF, SAVE_COPY],
    role: 'control',
    expected: 'stage-write.why-bad-reference',
    body: (steps) => fallbackSave(MAX_WRITE_FALLBACKS + 1, steps),
  },
  {
    // An explicit run on an unchanged revision with a wrapped `x:calcPr`: the plan has no
    // certain place for its flags, so the save is refused before the mapping.
    check: `${R}.unchanged-wrapped-calc`,
    ids: [SAVE_COPY],
    role: 'control',
    expected: 'stage-write.why-ambiguous-calc',
    body: (steps) => unchangedSave(steps),
  },
];

/** Runs the retry checks. A fault control passes other steps or a subset of the cases. */
export async function retryChecks(
  steps: RetrySteps = REAL_STEPS,
  cases: readonly RetryCase[] = RETRY_CASES
): Promise<Observation[]> {
  const out: Observation[] = [];
  for (const k of cases)
    for (const id of k.ids)
      out.push(
        await runCase({
          id,
          check: k.check,
          adapter: 'server',
          state: 'active',
          role: k.role,
          input: {
            harness: 'save-retry-ledger-host',
            source: RETRY_IDENTITY.digest,
            check: k.check,
          },
          expected: k.expected,
          run: async () => k.body(steps),
        })
      );
  return out;
}
