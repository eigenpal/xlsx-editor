// The manual quantity case in process, as a control for the calculation trace
// (`openspec/changes/workbook-pro-modules/acceptance.md`, case `quantity.manual` and section 2,
// task 8.3; `openspec/changes/server-workbook-calculation/diagnostics.md`, "Local cases and
// expected diagnoses", cases 1 and 2). Test-side only: no worker, no transport.
//
// The case reads `fixtures/items/items-manual.xlsx` with a bounded read, opens it with the
// workbook source, and drives one `ConnectedCalculation` with every function of the first set:
// - warm: build the graph, then one explicit calculation: 10, 21 and 31;
// - edit: B2 changes from 2 to 4 through the store, with one edit receipt; the graph patches;
// - calculate: one explicit calculation; it evaluates D2 and D4, and carries D3;
// - readers: two readers attach to the accepted result and read it.
// Each step writes its records to the trace: ordinals and counts only. A run's counts reach the
// trace twice: as the harness observed them inside the worker (`prepared`), and through the wire
// encoder and decoder of the calculation reply (`reply`).
//
// The private observations (`ManualCasePrivate`) are for an oracle in the test: the addresses of
// the formulas that each run evaluated, the values that the readers read, and the store revision
// around each publication. They never enter the trace.
//
// Faults, each a genuine change of work, never a changed count:
// - `duplicate-reader`: the second reader forces an evaluation of D4 instead of joining the
//   accepted result. The results stay the same.
// - `repeat-unchanged`: the explicit calculation runs in full and evaluates D3 again.
// - `edit-twice`: a retried edit is applied twice, with two accepted receipts.

import { formatCellRef, type WorkbookOp } from '@xlsx-editor.dev/core/store';
import { FUNCTIONS } from '../../../packages/server/src/formula-engine/functions';
import { GraphBudget } from '../../../packages/server/src/workbook-calculation/budget';
import type { Released } from '../../../packages/server/src/workbook-calculation/committed-ops';
import {
  ConnectedCalculation,
  type Candidate,
} from '../../../packages/server/src/workbook-calculation/connected';
import type { RunScope } from '../../../packages/server/src/workbook-calculation/execute';
import type { CalculationRunKind } from '../../../packages/server/src/workbook-wire/calculation-reply';
import {
  captureSnapshot,
  openWorkbookSnapshot,
} from '../../../packages/server/src/workbook-source/snapshot';
import { readRegularFile } from '../../server-isolation/bounded-read';
import {
  encodeObservedReply,
  observeCandidate,
  observeFrame,
  traceFrame,
  tracePrepared,
} from './observe.ts';
import type { CalculationTrace } from './trace.ts';
import type { DirtyReason } from './vocabulary.ts';

/** The fixture of the case, relative to the repository root. */
export const MANUAL_FIXTURE = 'fixtures/items/items-manual.xlsx';
const SHEET = 'Items';
/** A bound well above the fixture size: a larger file is refused, never read in full. */
const FIXTURE_MAX_BYTES = 64 * 1024;

export type ManualFault = 'none' | 'duplicate-reader' | 'repeat-unchanged' | 'edit-twice';

/** Raw identities of the case. The trace maps them to ordinals and never exports them. */
export interface ManualIdentities {
  /** Actions: warm calculation, edit, explicit calculation, first reader, second reader. */
  readonly actions: readonly [number, number, number, number, number];
  /** Requests: warm calculation, explicit calculation, first reader, second reader. */
  readonly requests: readonly [number, number, number, number];
}

/** What only the test oracle sees. */
export interface ManualCasePrivate {
  /** The addresses evaluated by each run, in run order: warm, explicit, then any fault run. */
  readonly evaluated: readonly (readonly string[])[];
  /** D2, D3 and D4 as each reader read them. */
  readonly reads: readonly (readonly (number | null)[])[];
  /** D4 after the edit and before the explicit calculation: undefined while it is stale. */
  readonly staleBeforeCalculation: boolean;
  /** The store revision before and after each accepted commit. */
  readonly commitRevisions: readonly (readonly [number, number])[];
}

export interface ManualCaseResult {
  /** The first sequence number after warming. */
  readonly warmEnd: number;
  /** The first sequence number of the reader phase. */
  readonly readersFrom: number;
  readonly oracle: ManualCasePrivate;
}

function finish<T>(job: Generator<void, T>): T {
  let item = job.next();
  while (!item.done) item = job.next();
  return item.value;
}

const seqOf = (result: { seq: number | null }): number[] =>
  result.seq === null ? [] : [result.seq];

/** Runs the case and writes its records to `trace`. Throws when the fixture cannot open. */
export function runManualCase(
  trace: CalculationTrace,
  ids: ManualIdentities,
  fault: ManualFault = 'none'
): ManualCaseResult {
  const file = readRegularFile(MANUAL_FIXTURE, FIXTURE_MAX_BYTES);
  if (!file.ok) throw new Error('fixture');
  const opened = openWorkbookSnapshot(file.bytes);
  if (!opened.ok) throw new Error('open');
  const { store, snapshot } = opened;
  const engine = new ConnectedCalculation(FUNCTIONS);
  const released: Released[] = [];
  store.subscribe((change) =>
    released.push({
      fromRevision: change.fromRevision + 1,
      toRevision: change.toRevision + 1,
      change,
    })
  );
  const evaluated: string[][] = [];
  const reads: (number | null)[][] = [];
  const commitRevisions: [number, number][] = [];
  const generation = 'ab'.repeat(16);
  let sequence = 0;
  const publication = (revision: number) => ({
    generation,
    writerToken: 1,
    revision,
    resultSequence: sequence,
  });

  const capture = () => {
    const captured = captureSnapshot(store);
    if (!captured.ok) throw new Error('capture');
    return captured.snapshot;
  };
  const sync = (reason: DirtyReason, causes: number[], view = capture()) => {
    const budget = new GraphBudget();
    const frame = finish(
      engine.synchronize(
        { revision: store.revision + 1, storeRevision: store.revision, snapshot: view },
        released.splice(0),
        budget
      )
    );
    const records = traceFrame(trace, observeFrame(frame, budget), {
      revision: frame.revision,
      reason,
      causes,
    });
    return { frame, invalidate: seqOf(records.invalidate) };
  };

  /** Prepares, observes, replies, commits and publishes one run. Returns the publish record. */
  const calculate = (
    request: number,
    scope: RunScope,
    run: CalculationRunKind,
    causes: number[]
  ) => {
    const frame = engine.current!;
    const budget = new GraphBudget();
    const candidate: Candidate = finish(engine.prepare(frame, scope, budget));
    evaluated.push(
      [...candidate.results.keys()].map((id) => formatCellRef(frame.index.formula(id).ref)).sort()
    );
    const observation = observeCandidate(candidate, budget, run);
    const prepared = tracePrepared(trace, observation, {
      request,
      revision: frame.revision,
      causes,
    });
    sequence += 1;
    const bytes = encodeObservedReply(observation, {
      ...publication(frame.revision),
      contentDigest: 'cd'.repeat(32),
    });
    const reply = trace.reply(bytes, { request, causes: seqOf(prepared) });
    const before = store.revision;
    const published = finish(engine.commit(candidate, new GraphBudget(), () => true));
    commitRevisions.push([before, store.revision]);
    return trace.record({
      source: 'harness',
      kind: 'publish',
      code: published ? 'accepted' : 'discarded',
      request,
      revision: frame.revision,
      generation: published ? publication(frame.revision) : null,
      counts: { results: candidate.results.size },
      causes: seqOf(reply),
    });
  };
  const ask = (action: number, request: number, code: 'explicit' | 'reader', causes: number[]) =>
    seqOf(trace.record({ source: 'harness', kind: 'request', code, action, request, causes }));
  const value = (address: string) => {
    const [col, row] = [address.charCodeAt(0) - 65, Number(address.slice(1)) - 1];
    const result = engine.outcome({ sheet: SHEET, row, col });
    return result?.kind === 'number' ? result.value : null;
  };
  const read = (action: number, request: number, causes: number[]) => {
    reads.push(['D2', 'D3', 'D4'].map(value));
    return trace.record({
      source: 'harness',
      kind: 'read',
      code: reads.at(-1)!.every((v) => v !== null) ? 'proven' : 'stale',
      action,
      request,
      generation: publication(engine.current!.revision),
      counts: { results: reads.at(-1)!.filter((v) => v !== null).length },
      causes,
    });
  };

  const [warmAction, editAction, calcAction, reader1, reader2] = ids.actions;
  const [warmRequest, calcRequest, readRequest1, readRequest2] = ids.requests;

  // Warm: the first build and one explicit calculation.
  const cold = sync('cold', [], snapshot);
  calculate(warmRequest, {}, 'dirty', ask(warmAction, warmRequest, 'explicit', cold.invalidate));
  const warmEnd = trace.stats().next;

  // Edit: B2 from 2 to 4, one receipt; a retried edit applied twice is the `edit-twice` fault.
  const op: WorkbookOp = {
    op: 'setCellValue',
    sheet: SHEET,
    ref: 'B2',
    value: { type: 'number', value: 4 },
  };
  const receipts: number[] = [];
  for (let i = 0; i < (fault === 'edit-twice' ? 2 : 1); i += 1) {
    const result = store.transact([op]);
    receipts.push(
      ...seqOf(
        trace.record({
          source: 'harness',
          kind: 'receipt',
          code: result.ok ? 'accepted' : 'refused',
          action: editAction,
          revision: store.revision + 1,
        })
      )
    );
  }
  const edited = sync('value', receipts);
  const staleBeforeCalculation = value('D4') === null;

  // Calculate: D2 and D4, or every formula for the `repeat-unchanged` fault.
  const full = fault === 'repeat-unchanged';
  const accepted = calculate(
    calcRequest,
    full ? { full: true } : {},
    full ? 'full' : 'dirty',
    ask(calcAction, calcRequest, 'explicit', edited.invalidate)
  );
  const readersFrom = trace.stats().next;

  // Readers: each joins the accepted result; the `duplicate-reader` fault evaluates D4 again.
  const first = ask(reader1, readRequest1, 'reader', seqOf(accepted));
  const join1 = trace.record({
    source: 'harness',
    kind: 'join',
    code: 'proven-result',
    request: readRequest1,
    causes: seqOf(accepted),
  });
  read(reader1, readRequest1, [...first, ...seqOf(join1)]);
  const second = ask(reader2, readRequest2, 'reader', seqOf(accepted));
  if (fault === 'duplicate-reader') {
    const frame = engine.current!;
    const d4 = frame.index.at({ sheet: SHEET, row: 3, col: 3 })!;
    const again = calculate(
      readRequest2,
      { targets: new Set([d4]), forceTargets: true },
      'dirty',
      second
    );
    read(reader2, readRequest2, seqOf(again));
  } else {
    const join2 = trace.record({
      source: 'harness',
      kind: 'join',
      code: 'proven-result',
      request: readRequest2,
      causes: seqOf(accepted),
    });
    read(reader2, readRequest2, [...second, ...seqOf(join2)]);
  }

  return Object.freeze({
    warmEnd,
    readersFrom,
    oracle: Object.freeze({ evaluated, reads, staleBeforeCalculation, commitRevisions }),
  });
}
