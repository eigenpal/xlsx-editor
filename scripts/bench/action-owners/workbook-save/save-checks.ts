// Executed checks of the save copy of a connected session (server task 2.4; design section 5,
// "Save and recovery", and validation case 8 of the change `server-workbook-calculation`). Each
// check uses the result ledger test host of the server
// (`workbook-results/__tests__/results-fixtures.ts`): a real writer over a small synthetic
// workbook, a real ledger, and supplied results. No evaluator, worker or file is used. It then
// calls the production `saveWorkbookCopy`. It reads the workbook index of the pinned package to
// find its `x:calcPr`, maps the plan to a typed write (`cachedResultsOf`, a workbook index read of
// the pinned package), writes it on a save-copy store, and serializes it (`saveXlsx`, a workbook
// index read through `applySaveRules`). Each case reaches all three reads.
//
// The checks reopen the saved bytes and read the cached `x:v` (18.3.1.96) of two formula cells of
// `Totals` and `x:calcPr/@calcCompleted` (`CT_CalcPr`, ECMA-376 Part 1, 18.2.2). A later save of
// the same session, after one more edit, writes the last verified value of each unchanged formula
// (18.3.1.40) as a previous value: a cache that is not current. No check runs a partial run.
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
import type { SaveRequest } from '../../../../packages/server/src/workbook-results/save-policy.ts';
import {
  saveWorkbookCopy,
  type SaveSource,
} from '../../../../packages/server/src/workbook-save/save-copy.ts';
import type { WorkbookWriter } from '../../../../packages/server/src/workbook-writer/writer.ts';
import { code, runCase, type Observation } from '../supervisor/observe.ts';
import { loadedIdentity } from './harness.ts';
import { RESULTS_OF, SAVE_COPY, SAVE_SERIALIZE } from './subjects.ts';

/** The harness identity of this family, taken when the module loads: the code that runs. */
export const SAVE_IDENTITY = loadedIdentity('save');

/** The value that the edit writes to `Inputs!A3`, and the sum of `Inputs!A1:A3` after it. */
export const A3 = 4;
export const SUM = 2 + 3 + A3;
/** The value of the second edit of `Inputs!A3`, before a later save. */
export const LATER_A3 = 5;

/** A session after one accepted edit of an input: revision 2, observed by the ledger. */
export function session(): { w: WorkbookWriter; ledger: ResultLedger } {
  const w = writerOf(quantityBook());
  const ledger = ledgerOf(w);
  edit(w, 'A3', { type: 'number', value: A3 });
  ledger.observe(w.view()!);
  return { w, ledger };
}

/** The steps of a check. A fault control substitutes one with a harness-only defect. */
export interface SaveSteps {
  /** What the save reads of the writer. */
  source(w: WorkbookWriter): SaveSource;
  /** The supplied run of the committed revision, before the save. */
  calculate(ledger: ResultLedger): void;
}
export const REAL_STEPS: SaveSteps = Object.freeze({
  source: (w: WorkbookWriter) => w,
  calculate: (ledger: ResultLedger) => void calculate(ledger, totals(SUM)),
});

/** The cached `x:v` of `Totals` at row 0 and `col`, as a small count, or `none`. */
function cached(pkg: XlsxPackage, col: number): number | string {
  const entry = workbookIndex(pkg)!.sheets.find((s) => s.name === 'Totals')!;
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

const yes = (v: boolean | null) => (v === null ? 'null' : v ? 'yes' : 'no');

/**
 * One save of a new session under `request`: the result, then the reopened caches and flag. A
 * `later` save follows a plain save of the run and one more edit; its code names the previous
 * values written in place of the incomplete flag, which `done` gives.
 */
export function saveOutcome(
  request: SaveRequest,
  calculated: boolean,
  steps: SaveSteps,
  later = false
): string {
  const { w, ledger } = session();
  if (calculated) steps.calculate(ledger);
  if (later) {
    saveWorkbookCopy(steps.source(w), ledger, { kind: 'plain', unattended: false });
    edit(w, 'A3', { type: 'number', value: LATER_A3 });
    ledger.observe(w.view()!);
  }
  const r = saveWorkbookCopy(steps.source(w), ledger, request);
  if (!r.ok) {
    const why = r.stage === 'decision' ? r.decision.action : r.code;
    return code([
      ['stage', r.stage],
      ['why', why],
    ]);
  }
  const read = readXlsx(r.bytes);
  if (!read.ok) return code([['reopen', 'refused']]);
  return code([
    ['caches', r.caches],
    ['written', r.written],
    later ? ['previous', r.previous] : ['incomplete', yes(r.incomplete)],
    ['b1', cached(read.pkg, 1)],
    ['c1', cached(read.pkg, 2)],
    ['done', completed(read.pkg)],
  ]);
}

export interface SaveCase {
  readonly check: string;
  readonly role: Observation['role'];
  readonly request: SaveRequest;
  readonly calculated: boolean;
  /** A later save: after a plain save of the run and one more edit. */
  readonly later?: boolean;
  readonly expected: string;
}

const S = 'workbook-save.save';

// Each outcome is counted by hand. The edit sets `Inputs!A3` to 4, so B1 = SUM(Inputs!A1:A3) = 9
// and C1 = B1*2 = 18. The supplied run gives all six formulas of `Totals`: six caches.
export const SAVE_CASES: readonly SaveCase[] = [
  {
    // A complete generation of the committed revision: a current save with six caches and a
    // completed calculation.
    check: `${S}.current`,
    role: 'positive',
    request: { kind: 'plain', unattended: false },
    calculated: true,
    expected: `caches-current.written-6.incomplete-no.b1-${SUM}.c1-${SUM * 2}.done-set`,
  },
  {
    // No run: an explicit stale save keeps the imported caches 999 and 1998 and records an
    // incomplete calculation. No cache is written.
    check: `${S}.stale`,
    role: 'control',
    request: { kind: 'stale-save', unattended: false },
    calculated: false,
    expected: 'caches-kept.written-0.incomplete-yes.b1-999.c1-1998.done-none',
  },
  {
    // A later save: the run of the first edit gave all six formulas of `Totals`, and the second
    // edit (A3 = 5) leaves them all unresolved with unchanged text. A stale save writes their six
    // verified values as previous values: B1 keeps 9 and C1 18, not the imported 999 and 1998,
    // and the workbook records an incomplete calculation.
    check: `${S}.later-previous`,
    role: 'positive',
    request: { kind: 'stale-save', unattended: false },
    calculated: true,
    later: true,
    expected: `caches-kept.written-6.previous-6.b1-${SUM}.c1-${SUM * 2}.done-none`,
  },
];

/** Runs the save checks. A fault control passes other steps or a subset of the cases. */
export async function saveChecks(
  steps: SaveSteps = REAL_STEPS,
  cases: readonly SaveCase[] = SAVE_CASES
): Promise<Observation[]> {
  const out: Observation[] = [];
  for (const k of cases)
    for (const id of [RESULTS_OF, SAVE_COPY, SAVE_SERIALIZE])
      out.push(
        await runCase({
          id,
          check: k.check,
          adapter: 'server',
          state: 'active',
          role: k.role,
          input: {
            harness: 'save-copy-ledger-host',
            source: SAVE_IDENTITY.digest,
            request: k.request,
            calculated: k.calculated,
            a3: A3,
            ...(k.later ? { later: LATER_A3 } : {}),
            check: k.check,
          },
          expected: k.expected,
          run: async () => saveOutcome(k.request, k.calculated, steps, k.later === true),
        })
      );
  return out;
}
