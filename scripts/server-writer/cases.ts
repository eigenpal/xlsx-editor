// The fixed case catalog of the isolated writer study (server-workbook-calculation task 2.3:
// "Implement revision checks, durable edit receipts, checkpoint replay, undo and redo. Refuse
// invalid touched parts atomically."). Development-only. Each case runs with a new executor, an
// empty store and the production supervisor of editable sessions; `exercise.ts` drives it.
//
// The input is the committed manual-calculation fixture of the workbook study (`x:calcPr`,
// `CT_CalcPr`, ECMA-376 Part 1, 18.2.2, with `calcMode` `manual` of `ST_CalcMode`). A case never
// asks for an evaluation: an edit marks dependent formula cells (`x:f`, `CT_CellFormula`,
// 18.3.1.40) stale and keeps their stored values (`x:v`, `s:ST_Xstring`, 18.3.1.96). The step codes of each case are a
// proof of the run: a result that lacks a step, adds one or changes their order fails the
// evidence check. A change of the exercise steps needs the same change here.
import {
  STAGING_CHECKS,
  STEP_CODE,
  UPLOAD_BYTES,
  UPLOAD_CHUNKS,
} from '../server-calculation/cases';

export { STEP_CODE, UPLOAD_BYTES, UPLOAD_CHUNKS };

export const CASE_IDS = [
  'edit-receipts',
  'history',
  'owner-refusal',
  'revocation',
  'recover',
] as const;
export type WriterCaseId = (typeof CASE_IDS)[number];

export const isWriterCaseId = (v: unknown): v is WriterCaseId =>
  typeof v === 'string' && (CASE_IDS as readonly string[]).includes(v);

/**
 * The outcome codes of a step. A failed step names its first failed check, so a run that fails
 * shows the cause without any value: a refused access call, an answer or receipt that differs, a
 * page that differs, a counter that differs, a launch count that differs, an outside reading
 * that differs, or the case deadline.
 */
export const OUTCOME_CODES = [
  'ok',
  'access-refused',
  'answer-mismatch',
  'page-mismatch',
  'counter-mismatch',
  'launch-mismatch',
  'sample-mismatch',
  'aborted',
] as const;
export type OutcomeCode = (typeof OUTCOME_CODES)[number];

/** The fixed step codes of each case, in order. */
export const CASE_STEPS: Readonly<Record<WriterCaseId, readonly string[]>> = Object.freeze({
  'edit-receipts': Object.freeze([
    'open',
    'load',
    'edit',
    'duplicate',
    'request-reused',
    'stale-revision',
    'page-fresh',
    'page-stale-refused',
    'atomic-refused',
    'page-unchanged',
    'close',
  ]),
  history: Object.freeze([
    'open',
    'load',
    'edit',
    'undo',
    'page-undo',
    'redo',
    'page-redo',
    'close',
  ]),
  'owner-refusal': Object.freeze([
    'open',
    'load',
    'owner-refused',
    'grant-refused',
    'page-unchanged',
    'close',
  ]),
  revocation: Object.freeze([
    'open',
    'load',
    'edit',
    'revoked',
    'write-refused',
    'read-refused',
    'close',
  ]),
  recover: Object.freeze([
    'open',
    'load',
    'edit',
    'worker-lost',
    'recover',
    'retry',
    'page-recovered',
    'close',
  ]),
});

/**
 * The outside readings of each case, by step code. `true` marks the first reading of a new worker
 * (after the planned loss), where the CPU and peak memory counters of the new group start again.
 */
export const SAMPLE_PLAN: Readonly<Record<WriterCaseId, readonly (readonly [string, boolean])[]>> =
  Object.freeze({
    'edit-receipts': Object.freeze([
      ['load', false],
      ['before-close', false],
    ] as const),
    history: Object.freeze([
      ['load', false],
      ['before-close', false],
    ] as const),
    'owner-refusal': Object.freeze([
      ['load', false],
      ['before-close', false],
    ] as const),
    revocation: Object.freeze([
      ['load', false],
      ['before-close', false],
    ] as const),
    recover: Object.freeze([
      ['load', false],
      ['recover', true],
      ['before-close', false],
    ] as const),
  });

/**
 * The workload of each case, from the exercise.
 *
 * - `commits`: committed answers, each after one passing commit check and one `confirm`;
 * - `duplicates`: answers that replay a receipt of the receipt window;
 * - `refusedAnswers`: refused answers that the writer delivered (request reused, stale base
 *   revision, a store refusal);
 * - `writesRefused`: writes that the grant boundary refused at admission;
 * - `refusalChecks`: the admission checks of the calls refused there. A check confirms one
 *   decision; a refusal stops at the first decision that fails. A grant of another principal
 *   passes both decisions of a write and then fails the session owner (2); a grant without
 *   `workbook.edit` fails its first decision (1); a revoked grant fails its first decision (1).
 *   A read of a revision that the session does not hold fails before any decision (0);
 * - `pages`: pages delivered, each of the 13 cells of the input, `staleCells` of them stale;
 * - `readsRefused`: reads refused at admission (a revision that the session does not hold, or a
 *   revoked grant);
 * - `losses`: planned worker losses. Each costs one recovery open and no second upload.
 */
export interface CasePlan {
  readonly commits: number;
  readonly duplicates: number;
  readonly refusedAnswers: number;
  readonly writesRefused: number;
  readonly refusalChecks: number;
  readonly pages: number;
  readonly staleCells: number;
  readonly readsRefused: number;
  readonly losses: number;
}

const plan = (p: CasePlan): CasePlan => Object.freeze(p);

export const CASE_PLAN: Readonly<Record<WriterCaseId, CasePlan>> = Object.freeze({
  'edit-receipts': plan({
    commits: 1,
    duplicates: 1,
    refusedAnswers: 3,
    writesRefused: 0,
    refusalChecks: 0,
    pages: 2,
    staleCells: 6,
    readsRefused: 1,
    losses: 0,
  }),
  history: plan({
    commits: 3,
    duplicates: 0,
    refusedAnswers: 0,
    writesRefused: 0,
    refusalChecks: 0,
    pages: 2,
    staleCells: 6,
    readsRefused: 0,
    losses: 0,
  }),
  'owner-refusal': plan({
    commits: 0,
    duplicates: 0,
    refusedAnswers: 0,
    writesRefused: 2,
    refusalChecks: 3,
    pages: 1,
    staleCells: 0,
    readsRefused: 0,
    losses: 0,
  }),
  revocation: plan({
    commits: 1,
    duplicates: 0,
    refusedAnswers: 0,
    writesRefused: 1,
    refusalChecks: 2,
    pages: 0,
    staleCells: 0,
    readsRefused: 1,
    losses: 0,
  }),
  recover: plan({
    commits: 1,
    duplicates: 1,
    refusedAnswers: 0,
    writesRefused: 0,
    refusalChecks: 0,
    pages: 1,
    staleCells: 3,
    readsRefused: 0,
    losses: 1,
  }),
});

/** The typed cells of the input (`x:c`, `CT_Cell`, ECMA-376 Part 1, 18.3.1.4) that one page holds. */
export const PAGE_CELLS = 13;

/** The exact counts of the exercise result, in a fixed key order. */
export const COUNT_KEYS = [
  'evaluations',
  'cells',
  'staleCells',
  'committed',
  'duplicates',
  'answersRefused',
  'writes',
  'writesRefused',
  'writesDelivered',
  'writesUncertain',
  'writesAborted',
  'writesPending',
  'backendWrites',
  'commitChecks',
  'reads',
  'readsRefused',
  'pagesDelivered',
  'pagesDiscarded',
  'backendOpens',
  'backendReads',
  'backendCloses',
  'closeFailures',
  'uploadBytes',
  'uploadChunks',
  'sessionsOpen',
  'readsInFlight',
  'activeDecisions',
  'admission',
  'staging',
  'execution',
  'publication',
  'delivery',
] as const;
export type CountKey = (typeof COUNT_KEYS)[number];

/** The grant decisions of an editable open and of a write: `workbook.edit` and `workbook.read`. */
export const EDIT_DECISIONS = 2;

/**
 * The exact counts of each case. No case evaluates. Each stage check confirms every decision of
 * its call: two for the open and each write (`EDIT_DECISIONS`), one for a read. The open checks
 * at admission, at staging once per upload check (`STAGING_CHECKS`), twice at execution, and at
 * publication and delivery. A delivered write checks at admission and staging, twice at
 * execution (before the backend call and when the worker starts it), and at publication and
 * delivery; a commit adds one commit check, which is also a publication check. A delivered read
 * checks at admission, twice at execution, and at publication and delivery. A planned loss adds
 * the three execution checks of the restore: before the restore, at launch and before the write
 * is sent again. The upload happens once: a recovery replays the journal. A close leaves no
 * session, read, write or decision behind.
 */
export function expectedCounts(id: WriterCaseId): Readonly<Record<CountKey, number>> {
  const p = CASE_PLAN[id];
  const delivered = p.commits + p.duplicates + p.refusedAnswers;
  const writes = delivered + p.writesRefused;
  const reads = p.pages + p.readsRefused;
  return Object.freeze({
    evaluations: 0,
    cells: p.pages * PAGE_CELLS,
    staleCells: p.staleCells,
    committed: p.commits,
    duplicates: p.duplicates,
    answersRefused: p.refusedAnswers,
    writes,
    writesRefused: p.writesRefused,
    writesDelivered: delivered,
    writesUncertain: 0,
    writesAborted: 0,
    writesPending: 0,
    backendWrites: delivered,
    commitChecks: p.commits,
    reads,
    readsRefused: p.readsRefused,
    pagesDelivered: p.pages,
    pagesDiscarded: 0,
    backendOpens: 1,
    backendReads: p.pages,
    backendCloses: 1,
    closeFailures: 0,
    uploadBytes: UPLOAD_BYTES,
    uploadChunks: UPLOAD_CHUNKS,
    sessionsOpen: 0,
    readsInFlight: 0,
    activeDecisions: 0,
    admission: EDIT_DECISIONS * (1 + delivered) + p.pages + p.refusalChecks,
    staging: EDIT_DECISIONS * (STAGING_CHECKS + delivered),
    execution: EDIT_DECISIONS * (2 * (1 + delivered) + 3 * p.losses) + 2 * p.pages,
    publication: EDIT_DECISIONS * (1 + delivered + p.commits) + p.pages,
    delivery: EDIT_DECISIONS * (1 + delivered) + p.pages,
  });
}

/** Launches of a case: one, and one more after each planned loss. */
export const expectedLaunches = (id: WriterCaseId): number => 1 + CASE_PLAN[id].losses;

/**
 * The activations of each case, in order: the open mode, the outside sample (index into
 * `SAMPLE_PLAN`) that is the first reading of that worker after its open, and the completed
 * views and writes that the warm worker served before its end.
 */
export interface ActivationPlan {
  readonly mode: 'new' | 'recover';
  readonly sample: number;
  readonly views: number;
  readonly writes: number;
}

const one = (id: WriterCaseId): readonly ActivationPlan[] => {
  const p = CASE_PLAN[id];
  const writes = p.commits + p.duplicates + p.refusedAnswers;
  return Object.freeze([Object.freeze({ mode: 'new', sample: 0, views: p.pages, writes })]);
};

export const ACTIVATION_PLAN: Readonly<Record<WriterCaseId, readonly ActivationPlan[]>> =
  Object.freeze({
    'edit-receipts': one('edit-receipts'),
    history: one('history'),
    'owner-refusal': one('owner-refusal'),
    revocation: one('revocation'),
    // The edit commits on the first worker. After the loss, the retry is a duplicate of the
    // replayed journal on the recovered worker, and the page is read there.
    recover: Object.freeze([
      Object.freeze({ mode: 'new', sample: 0, views: 0, writes: 1 }),
      Object.freeze({ mode: 'recover', sample: 1, views: 1, writes: 1 }),
    ]),
  });

/**
 * The supervisor operations of each case, in order, after the cold open: a write that commits
 * (its `write` job, then its `confirm`), a write that the writer answers without a commit (a
 * duplicate or a refusal), a page (`view`), and the planned loss of the worker, after which the
 * next write restores the session on a new worker (a `recover` open). A call that the grant
 * boundary refuses never reaches the supervisor and has no entry. The session close retires the
 * last worker. `events.ts` builds the exact event sequence of each case from this list.
 */
export type PlannedOperation = 'commit' | 'write' | 'view' | 'loss';

export const OPERATION_PLAN: Readonly<Record<WriterCaseId, readonly PlannedOperation[]>> =
  Object.freeze({
    // Edit, duplicate, reused id, stale base revision, fresh page, atomic refusal, page.
    'edit-receipts': Object.freeze([
      'commit',
      'write',
      'write',
      'write',
      'view',
      'write',
      'view',
    ] as const),
    // Edit, undo, page, redo, page.
    history: Object.freeze(['commit', 'commit', 'view', 'commit', 'view'] as const),
    'owner-refusal': Object.freeze(['view'] as const),
    revocation: Object.freeze(['commit'] as const),
    // Edit, loss, the retry answered from the replayed journal, page.
    recover: Object.freeze(['commit', 'loss', 'write', 'view'] as const),
  });
