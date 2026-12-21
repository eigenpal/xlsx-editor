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
//
// The save cases (server task 2.4; design section 5, "Save and recovery") save through the same
// facade (`access.save`) and read each copy to its end. `calcOnSave` of `x:calcPr` is absent in
// the input, so it is true (18.2.2): a plain save after an edit needs a calculation, which only
// the caller can ask for, and an attended caller can ask for a stale save instead. A reopen
// uploads a delivered copy as the input of a second session, on a second worker, after the first
// session closed, and reads it there: the supervisor never opens the copy.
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
  'save-unchanged',
  'save-stale',
  'save-history',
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
  // A save copy whose header, length, digest, chunks or flags differ from the expectation.
  'copy-mismatch',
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
  // An unchanged round trip in the active session, twice, then a reopen of the copy.
  'save-unchanged': Object.freeze([
    'open',
    'load',
    'save',
    'save-again',
    'save-not-granted',
    'page-unchanged',
    'close-first',
    'reopen',
    'page-reopened',
    'close',
  ]),
  // A pending edit: the plain save is refused, an unattended stale save is refused, an attended
  // stale save keeps the prior caches, then a reopen of that copy.
  'save-stale': Object.freeze([
    'open',
    'load',
    'edit',
    'save-required',
    'unattended-refused',
    'stale-save',
    'page-edited',
    'close-first',
    'reopen',
    'page-reopened',
    'close',
  ]),
  // The receipts and the history after a save: the retry, an undo and a later save.
  'save-history': Object.freeze([
    'open',
    'load',
    'edit',
    'stale-save',
    'retry',
    'undo',
    'page-undo',
    'save-undo',
    'save-old-revision',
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
    'save-unchanged': Object.freeze([
      ['load', false],
      ['reopen', true],
      ['before-close', false],
    ] as const),
    'save-stale': Object.freeze([
      ['load', false],
      ['reopen', true],
      ['before-close', false],
    ] as const),
    'save-history': Object.freeze([
      ['load', false],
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
 * - `saves`: copies that the host read to their end, each of one chunk (`SAVE_MAX_OUTPUT_BYTES`);
 * - `saveRefusals`: saves that the worker refused (a calculation is required): the operation
 *   runs, nothing is published;
 * - `saveGrantRefusals`: saves that the grant boundary refused at admission for a missing
 *   `output.deliver`: the read decision passes and the delivery decision fails (two checks);
 * - `savesEarlyRefused`: saves refused before any decision (an unattended stale save, or a
 *   revision that the facade did not deliver last);
 * - `reopens`: the first session closes, and a second session opens a delivered copy on a new
 *   worker. Every delivered copy of such a case is a copy of the same file.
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
  readonly saves: number;
  readonly saveRefusals: number;
  readonly saveGrantRefusals: number;
  readonly savesEarlyRefused: number;
  readonly reopens: number;
}

const NO_SAVES = Object.freeze({
  saves: 0,
  saveRefusals: 0,
  saveGrantRefusals: 0,
  savesEarlyRefused: 0,
  reopens: 0,
});

const plan = (p: Omit<CasePlan, keyof typeof NO_SAVES> & Partial<CasePlan>): CasePlan =>
  Object.freeze({ ...NO_SAVES, ...p });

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
  // A page in the first session and one of the reopened copy, both unchanged and current.
  'save-unchanged': plan({
    commits: 0,
    duplicates: 0,
    refusedAnswers: 0,
    writesRefused: 0,
    refusalChecks: 0,
    pages: 2,
    staleCells: 0,
    readsRefused: 0,
    losses: 0,
    saves: 2,
    saveGrantRefusals: 1,
    reopens: 1,
  }),
  // Both pages show the edit, with the three formulas stale: in the session, and in the copy,
  // which records incomplete calculation.
  'save-stale': plan({
    commits: 1,
    duplicates: 0,
    refusedAnswers: 0,
    writesRefused: 0,
    refusalChecks: 0,
    pages: 2,
    staleCells: 6,
    readsRefused: 0,
    losses: 0,
    saves: 1,
    saveRefusals: 1,
    savesEarlyRefused: 1,
    reopens: 1,
  }),
  // The edit and its undo commit; the retry is a duplicate. One page after the undo.
  'save-history': plan({
    commits: 2,
    duplicates: 1,
    refusedAnswers: 0,
    writesRefused: 0,
    refusalChecks: 0,
    pages: 1,
    staleCells: 3,
    readsRefused: 0,
    losses: 0,
    saves: 2,
    savesEarlyRefused: 1,
  }),
});

/** The save cases. */
export const SAVE_CASES: readonly WriterCaseId[] = Object.freeze([
  'save-unchanged',
  'save-stale',
  'save-history',
]);

/**
 * The output bound of every save: one I/O chunk of the profile store, so each copy is read in
 * one chunk. It is far above the copies of the input (a few kilobytes) and far below the save
 * slot. A copy is never larger.
 */
export const SAVE_MAX_OUTPUT_BYTES = 64 * 1024;

/** The typed cells of the input (`x:c`, `CT_Cell`, ECMA-376 Part 1, 18.3.1.4) that one page holds. */
export const PAGE_CELLS = 13;

/**
 * The exact counts of the exercise result, in a fixed key order. The strict record reader of the
 * workbook study takes at most twice its own count keys (42), so the save counts that the close
 * step already holds to an invariant stay out: the copies in delivery (`savesActive`, 0) and the
 * chunks (`chunksDelivered`, one for each delivered copy).
 */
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
  'saves',
  'savesRefused',
  'backendSaves',
  'copiesDelivered',
  'copiesCompleted',
  'copiesStopped',
  'copiesReleased',
  'bytesDelivered',
  'copyBytes',
  'reopenBytes',
] as const;
export type CountKey = (typeof COUNT_KEYS)[number];

/** The grant decisions of an editable open and of a write: `workbook.edit` and `workbook.read`. */
export const EDIT_DECISIONS = 2;
/** The grant decisions of a save without a calculation: `workbook.read` and `output.deliver`. */
export const SAVE_DECISIONS = 2;
/**
 * The delivery checks of one copy of one chunk, each of every save decision: one when the copy
 * is handed to the host; four around the read of the chunk (the facade before and after, the
 * supervisor slot reader before and after); one more after the slot is released at the last
 * chunk; and two for the read that ends the iteration (the facade before and after).
 */
export const COPY_DELIVERY_CHECKS = 8;

/**
 * The byte counts of a run that no constant fixes: the bytes of the delivered copies, as the
 * exercise counted their chunks (`copyBytes`), and the bytes of the copy that a reopen uploaded
 * (`reopenBytes`). The checks compare them with the other observers: the facade counters, the
 * open of the reopened copy and the bounds (`savedBytesGaps` of `evidence.ts`).
 */
export interface CopyBytes {
  readonly copyBytes: number;
  readonly reopenBytes: number;
}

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
 *
 * A reopen adds the open of a second session with its own upload of two chunks, and its close.
 * A delivered save checks at admission, twice at execution (before the backend call and when the
 * worker starts it), twice at publication (by the supervisor before the copy leaves, and by the
 * facade after the backend call) and at delivery (`COPY_DELIVERY_CHECKS`). A save that the worker
 * refused checks at admission, twice at execution and once at publication. The byte counts are
 * those of the run (`CopyBytes`): zero in a case without saves.
 */
export function expectedCounts(
  id: WriterCaseId,
  bytes: CopyBytes = { copyBytes: 0, reopenBytes: 0 }
): Readonly<Record<CountKey, number>> {
  const p = CASE_PLAN[id];
  const delivered = p.commits + p.duplicates + p.refusedAnswers;
  const writes = delivered + p.writesRefused;
  const reads = p.pages + p.readsRefused;
  const opens = 1 + p.reopens;
  const ran = p.saves + p.saveRefusals;
  const refused = p.saveRefusals + p.saveGrantRefusals + p.savesEarlyRefused;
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
    backendOpens: opens,
    backendReads: p.pages,
    backendCloses: opens,
    closeFailures: 0,
    uploadBytes: UPLOAD_BYTES + bytes.reopenBytes,
    uploadChunks: UPLOAD_CHUNKS * opens,
    sessionsOpen: 0,
    readsInFlight: 0,
    activeDecisions: 0,
    admission:
      EDIT_DECISIONS * (opens + delivered) +
      p.pages +
      p.refusalChecks +
      SAVE_DECISIONS * (ran + p.saveGrantRefusals),
    staging: EDIT_DECISIONS * (STAGING_CHECKS * opens + delivered),
    execution:
      EDIT_DECISIONS * (2 * (opens + delivered) + 3 * p.losses) +
      2 * p.pages +
      SAVE_DECISIONS * 2 * ran,
    publication:
      EDIT_DECISIONS * (opens + delivered + p.commits) +
      p.pages +
      SAVE_DECISIONS * (2 * p.saves + p.saveRefusals),
    delivery:
      EDIT_DECISIONS * (opens + delivered) +
      p.pages +
      SAVE_DECISIONS * COPY_DELIVERY_CHECKS * p.saves,
    saves: p.saves + refused,
    savesRefused: refused,
    backendSaves: ran,
    copiesDelivered: p.saves,
    copiesCompleted: p.saves,
    copiesStopped: 0,
    copiesReleased: p.saves,
    bytesDelivered: bytes.copyBytes,
    copyBytes: bytes.copyBytes,
    reopenBytes: bytes.reopenBytes,
  });
}

/** Launches of a case: one, one more after each planned loss, and one for each reopen. */
export const expectedLaunches = (id: WriterCaseId): number =>
  1 + CASE_PLAN[id].losses + CASE_PLAN[id].reopens;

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
    // The first session reads one page, closes, and the reopened copy reads one page on a new
    // worker of a new session: a `new` open, read at the `reopen` reading.
    'save-unchanged': Object.freeze([
      Object.freeze({ mode: 'new', sample: 0, views: 1, writes: 0 }),
      Object.freeze({ mode: 'new', sample: 1, views: 1, writes: 0 }),
    ]),
    'save-stale': Object.freeze([
      Object.freeze({ mode: 'new', sample: 0, views: 1, writes: 1 }),
      Object.freeze({ mode: 'new', sample: 1, views: 1, writes: 0 }),
    ]),
    'save-history': one('save-history'),
  });

/**
 * The supervisor operations of each case, in order, after the cold open: a write that commits
 * (its `write` job, then its `confirm`), a write that the writer answers without a commit (a
 * duplicate or a refusal), a page (`view`), and the planned loss of the worker, after which the
 * next write restores the session on a new worker (a `recover` open). A call that the grant
 * boundary refuses never reaches the supervisor and has no entry. The session close retires the
 * last worker. `events.ts` builds the exact event sequence of each case from this list. A save
 * that reached the worker (`save`, delivered or refused by it) runs one client job. A save refused
 * at admission never reaches the supervisor. A reopen closes the session, which retires its
 * worker, and opens the copy on a new worker (a `new` open).
 */
export type PlannedOperation = 'commit' | 'write' | 'view' | 'loss' | 'save' | 'reopen';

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
    // Save, save again, page, reopen, page of the copy.
    'save-unchanged': Object.freeze(['save', 'save', 'view', 'reopen', 'view'] as const),
    // Edit, the refused plain save, the stale save, page, reopen, page of the copy.
    'save-stale': Object.freeze(['commit', 'save', 'save', 'view', 'reopen', 'view'] as const),
    // Edit, stale save, the retry, undo, page, stale save of the undo.
    'save-history': Object.freeze(['commit', 'save', 'write', 'commit', 'view', 'save'] as const),
  });
