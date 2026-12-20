// Fault controls of the workbook save owner. Each control runs one fixed check against a
// harness-only step, workbook or result list that has one genuine defect: a seeded absence or a
// wrong destination. The check must observe another outcome than it expects, and the outcome must
// not be `error` or `timeout`: a check that only throws proves nothing. A control that the check
// does not detect fails the run, so a check that cannot see its defect never passes as evidence.
import type { CachedResults } from '../../../../packages/core/src/store/index.ts';
import { valuesBook } from '../../../../packages/server/src/workbook-results/__tests__/results-fixtures.ts';
import { buildXlsx, row } from '../../../fixtures/builder.ts';
import type { Observation } from '../supervisor/observe.ts';
import { loadedIdentity } from './harness.ts';
import { LEDGER_CASES, ledgerChecks, type DisposeStep } from './ledger-checks.ts';
import {
  COORDINATOR_CASES,
  coordinatorChecks,
  REAL_STEPS as COORDINATOR_STEPS,
  type CoordinatorSteps,
} from './coordinator-checks.ts';
import {
  FACADE_CASES,
  facadeChecks,
  REAL_STEPS as FACADE_STEPS,
  type FacadeSteps,
} from './facade-checks.ts';
import {
  REAL_STEPS as RETRY_STEPS,
  RETRY_CASES,
  retryChecks,
  type RetrySteps,
} from './retry-checks.ts';
import { REAL_STEPS, SAVE_CASES, saveChecks, type SaveSteps } from './save-checks.ts';
import {
  liveStore,
  RESULTS,
  saveBook,
  saveCopyStore,
  WRITE_CASES,
  writeChecks,
  type BookName,
  type WriteCase,
} from './write-checks.ts';

/** The harness identity of this family, taken when the module loads: the code that runs. */
export const FAULTS_IDENTITY = loadedIdentity('faults');

export interface FaultResult {
  /** The constant name of the control. */
  readonly control: string;
  /** True when every record observed another outcome than it expects, and none failed to run. */
  readonly detected: boolean;
}

const pick = <T extends { check: string }>(cases: readonly T[], suffix: string): T[] => {
  const found = cases.filter((k) => k.check.endsWith(suffix));
  if (found.length !== 1) throw new Error('fault control names no single check');
  return found;
};

const detected = (o: readonly Observation[]) =>
  o.length > 0 &&
  o.every((r) => r.actual !== r.expected && r.actual !== 'error' && r.actual !== 'timeout');

/** The real workbook of a case with another result list. */
const withResults =
  (results: CachedResults, book?: BookName) =>
  (k: WriteCase): { book: ReturnType<typeof saveBook>; results: CachedResults } => ({
    book: saveBook(book ?? k.book),
    results,
  });

/** The current results, sent to the sheet `Inputs`: a wrong destination. */
const toInputs: CachedResults = {
  ...RESULTS.current,
  sheets: RESULTS.current.sheets.map((s) => ({ ...s, sheet: 'Inputs' })),
};

/** The current results with C1 moved to Z9, a cell that the sheet does not hold: an absence. */
const cellAbsent: CachedResults = {
  ...RESULTS.current,
  sheets: RESULTS.current.sheets.map((s) => ({
    ...s,
    cells: s.cells.map((cell) => (cell.ref === 'C1' ? { ...cell, ref: 'Z9' } : cell)),
  })),
};

/** The shared book with the master range cut to B1: the child C1 is outside every group range. */
const outOfRange = (k: WriteCase) => {
  const book = saveBook(k.book);
  return {
    book: {
      ...book,
      sheets: book.sheets.map((s) => ({ ...s, rows: s.rows.replace('ref="B1:C1"', 'ref="B1"') })),
    },
    results: RESULTS[k.results],
  };
};

/** No supplied run before the save: the calculation is absent. */
const calculationSkipped: SaveSteps = { ...REAL_STEPS, calculate: () => undefined };

/**
 * A checkpoint of another workbook at the pinned revision, with the snapshot of the pinned view:
 * the save reads a wrong package.
 */
const otherCheckpoint: SaveSteps = {
  ...REAL_STEPS,
  source: (w) => ({
    view: () => w.view(),
    checkpoint: () => {
      const image = w.checkpoint();
      return image ? { ...image, bytes: valuesBook() } : null;
    },
  }),
};

/** A writer with no checkpoint image: the save has no bytes to copy. */
const checkpointAbsent: SaveSteps = {
  ...REAL_STEPS,
  source: (w) => ({ view: () => w.view(), checkpoint: () => null }),
};

/** A retry whose end never reaches the ledger: the retry stays running. */
const retryEndSkipped: RetrySteps = { ...RETRY_STEPS, end: () => undefined };

/** The fallback workbook without `@vm`: no cell is refused, so no fallback runs. */
const metadataAbsent: RetrySteps = {
  ...RETRY_STEPS,
  metadataBook: (count) => {
    const cells = ['<c r="A1"><v>2</v></c>'];
    for (let i = 0; i < count; i += 1)
      cells.push(`<c r="${String.fromCharCode(66 + i)}1"><f>A1*${i + 2}</f><v>0</v></c>`);
    return buildXlsx({ sheets: [{ name: 'Inputs', rows: row(1, cells) }] });
  },
};

/** One more refused cell than the case names: the limit is passed. */
const oneMoreRefused: RetrySteps = { ...RETRY_STEPS, fallbackCount: (count) => count + 1 };

/** The unchanged workbook with a direct `x:calcPr`: the save maps and writes its caches. */
const calcUnwrapped: RetrySteps = {
  ...RETRY_STEPS,
  wrappedBook: () =>
    buildXlsx({
      calcPr: 'calcCompleted="0" fullCalcOnLoad="1"',
      sheets: [
        {
          name: 'Inputs',
          rows: row(1, ['<c r="A1"><v>2</v></c>', '<c r="B1"><f>A3+1</f><v>1</v></c>']),
        },
      ],
    }),
};

/** A host abort that never happens: the save runs to its end. */
const coordinatorAbortSkipped: CoordinatorSteps = { ...COORDINATOR_STEPS, abort: () => undefined };

/** A session close that never happens: the copy stays in the slot until it is read. */
const coordinatorCloseSkipped: CoordinatorSteps = {
  ...COORDINATOR_STEPS,
  close: async () => undefined,
};

/** The close goes to the session that holds the slot, not to the one that waits. */
const coordinatorWrongClose: CoordinatorSteps = {
  ...COORDINATOR_STEPS,
  close: (host, session) => COORDINATOR_STEPS.close(host, session === 802 ? 701 : 802),
};

/** A host abort that never happens: the copy waits on. */
const facadeAbortSkipped: FacadeSteps = { ...FACADE_STEPS, abort: () => undefined };

/** The abort goes to another controller than the one of the save. */
const facadeWrongSignal: FacadeSteps = {
  ...FACADE_STEPS,
  abort: () => new AbortController().abort(),
};

/** A close that never happens: the copy waits on. */
const facadeCloseSkipped: FacadeSteps = { ...FACADE_STEPS, close: () => undefined };

/** A disposal that does nothing: the run stays live. */
const disposeSkipped: DisposeStep = () => undefined;

/** A new lease of this worker in place of the disposal: the run is fenced, the ledger stays open. */
const leaseInstead: DisposeStep = (ledger) => void ledger.lease(2, true);

/** Runs every control. */
export async function faultControls(): Promise<FaultResult[]> {
  const out: FaultResult[] = [];
  const add = (control: string, ok: boolean) => out.push({ control, detected: ok });
  const current = pick(WRITE_CASES, '.write.current');
  add('write-live-store', detected(await writeChecks(liveStore, current)));
  add(
    'write-flags-live-store',
    detected(await writeChecks(liveStore, pick(WRITE_CASES, '.write.flags-only')))
  );
  add(
    'write-unnamed-formula-sheet',
    detected(await writeChecks(saveCopyStore, current, withResults(RESULTS.current, 'more')))
  );
  add(
    'write-wrong-sheet',
    detected(await writeChecks(saveCopyStore, current, withResults(toInputs)))
  );
  add(
    'write-cell-absent',
    detected(await writeChecks(saveCopyStore, current, withResults(cellAbsent)))
  );
  add(
    'write-shared-out-of-range',
    detected(await writeChecks(saveCopyStore, pick(WRITE_CASES, '.write.shared-child'), outOfRange))
  );
  add(
    'write-sheet-flag-unwrapped',
    detected(
      await writeChecks(saveCopyStore, pick(WRITE_CASES, '.write.wrapped-sheet-flag'), (k) => ({
        book: saveBook('incomplete'),
        results: RESULTS[k.results],
      }))
    )
  );
  const saved = pick(SAVE_CASES, '.save.current');
  add('save-calculation-skipped', detected(await saveChecks(calculationSkipped, saved)));
  add('save-other-checkpoint', detected(await saveChecks(otherCheckpoint, saved)));
  add('save-checkpoint-absent', detected(await saveChecks(checkpointAbsent, saved)));
  add(
    'save-later-run-skipped',
    detected(await saveChecks(calculationSkipped, pick(SAVE_CASES, '.save.later-previous')))
  );
  add(
    'retry-end-skipped',
    detected(await retryChecks(retryEndSkipped, pick(RETRY_CASES, '.retry.failed-timeout')))
  );
  add(
    'retry-metadata-absent',
    detected(await retryChecks(metadataAbsent, pick(RETRY_CASES, '.retry.fallback-two')))
  );
  add(
    'retry-limit-passed',
    detected(await retryChecks(oneMoreRefused, pick(RETRY_CASES, '.retry.fallback-limit')))
  );
  add(
    'retry-calc-unwrapped',
    detected(await retryChecks(calcUnwrapped, pick(RETRY_CASES, '.retry.unchanged-wrapped-calc')))
  );
  add(
    'coordinator-abort-skipped',
    detected(
      await coordinatorChecks(coordinatorAbortSkipped, pick(COORDINATOR_CASES, '.abort-execution'))
    )
  );
  add(
    'coordinator-delivery-abort-skipped',
    detected(
      await coordinatorChecks(coordinatorAbortSkipped, pick(COORDINATOR_CASES, '.abort-delivery'))
    )
  );
  add(
    'coordinator-queue-abort-skipped',
    detected(
      await coordinatorChecks(coordinatorAbortSkipped, pick(COORDINATOR_CASES, '.abort-queued'))
    )
  );
  add(
    'coordinator-final-abort-skipped',
    detected(
      await coordinatorChecks(
        coordinatorAbortSkipped,
        pick(COORDINATOR_CASES, '.abort-final-check')
      )
    )
  );
  add(
    'coordinator-close-skipped',
    detected(
      await coordinatorChecks(coordinatorCloseSkipped, pick(COORDINATOR_CASES, '.close-delivery'))
    )
  );
  add(
    'coordinator-wrong-close',
    detected(
      await coordinatorChecks(coordinatorWrongClose, pick(COORDINATOR_CASES, '.close-queued'))
    )
  );
  add(
    'facade-abort-skipped',
    detected(await facadeChecks(facadeAbortSkipped, pick(FACADE_CASES, '.abort-delivery')))
  );
  add(
    'facade-wrong-signal',
    detected(await facadeChecks(facadeWrongSignal, pick(FACADE_CASES, '.reopened-abort')))
  );
  add(
    'facade-close-skipped',
    detected(await facadeChecks(facadeCloseSkipped, pick(FACADE_CASES, '.close-delivery')))
  );
  add(
    'dispose-skipped',
    detected(await ledgerChecks(disposeSkipped, pick(LEDGER_CASES, '.active.running')))
  );
  add(
    'dispose-save-skipped',
    detected(await ledgerChecks(disposeSkipped, pick(LEDGER_CASES, '.active.save-closed')))
  );
  add(
    'dispose-twice-skipped',
    detected(await ledgerChecks(disposeSkipped, pick(LEDGER_CASES, '.disposed.twice')))
  );
  add(
    'dispose-lease-instead',
    detected(await ledgerChecks(leaseInstead, pick(LEDGER_CASES, '.active.running')))
  );
  return out;
}
