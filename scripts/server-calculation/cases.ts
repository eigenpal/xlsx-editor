// The fixed case catalog of the workbook open and read study (server-workbook-calculation task
// 2.2: "Connect the read-only source to bounded workbook snapshots. Separate imported caches from
// proven results. Test open without evaluation."). Development-only. Each case runs with a new
// executor, an empty store and the production supervisor; `exercise.ts` drives it.
//
// The step codes of each case are a proof of the run: a result that lacks a step, adds one or
// changes their order fails the evidence check, so a shortened run can never pass. A change of the
// exercise steps needs the same change here.
export const CASE_IDS = [
  'stored-values',
  'read-pages',
  'owner-refusal',
  'recover',
  'revocation',
] as const;
export type WorkbookCaseId = (typeof CASE_IDS)[number];

export const isWorkbookCaseId = (v: unknown): v is WorkbookCaseId =>
  typeof v === 'string' && (CASE_IDS as readonly string[]).includes(v);

/** The outcome codes of a step. */
export const OUTCOME_CODES = ['ok', 'failed'] as const;

/** A step or outcome code: lowercase letters, digits and `-`. Never a value from a file. */
export const STEP_CODE = /^[a-z][a-z0-9-]{0,47}$/;

/** The fixed step codes of each case, in order. */
export const CASE_STEPS: Readonly<Record<WorkbookCaseId, readonly string[]>> = Object.freeze({
  'stored-values': Object.freeze(['open', 'load', 'summary', 'read', 'close']),
  'read-pages': Object.freeze([
    'open',
    'load',
    'page-first',
    'page-next',
    'page-cut',
    'stale-revision',
    'close',
  ]),
  'owner-refusal': Object.freeze(['open', 'load', 'owner-refused', 'close']),
  recover: Object.freeze(['open', 'load', 'read', 'worker-lost', 'recover', 'read-again', 'close']),
  revocation: Object.freeze(['open', 'load', 'revoked', 'read-refused', 'close']),
});

/**
 * The outside readings of each case, by step code. `true` marks the first reading of a new worker
 * (after the planned loss), where the CPU and peak memory counters of the new group start again.
 */
export const SAMPLE_PLAN: Readonly<
  Record<WorkbookCaseId, readonly (readonly [string, boolean])[]>
> = Object.freeze({
  'stored-values': Object.freeze([
    ['load', false],
    ['before-close', false],
  ] as const),
  'read-pages': Object.freeze([
    ['load', false],
    ['before-close', false],
  ] as const),
  'owner-refusal': Object.freeze([
    ['load', false],
    ['before-close', false],
  ] as const),
  recover: Object.freeze([
    ['load', false],
    ['recover', true],
    ['before-close', false],
  ] as const),
  revocation: Object.freeze([
    ['load', false],
    ['before-close', false],
  ] as const),
});

/**
 * The workload of each case, from the exercise: pages delivered, cells read, reads refused at
 * request validation (a stale revision) or grant admission (owner or grant), and planned worker losses.
 */
export interface CasePlan {
  readonly pages: number;
  readonly cells: number;
  readonly staleRefused: number;
  readonly adminRefused: number;
  readonly losses: number;
}

export const CASE_PLAN: Readonly<Record<WorkbookCaseId, CasePlan>> = Object.freeze({
  'stored-values': Object.freeze({
    pages: 1,
    cells: 13,
    staleRefused: 0,
    adminRefused: 0,
    losses: 0,
  }),
  'read-pages': Object.freeze({ pages: 3, cells: 13, staleRefused: 1, adminRefused: 0, losses: 0 }),
  'owner-refusal': Object.freeze({
    pages: 0,
    cells: 0,
    staleRefused: 0,
    adminRefused: 1,
    losses: 0,
  }),
  recover: Object.freeze({ pages: 2, cells: 13, staleRefused: 0, adminRefused: 0, losses: 1 }),
  revocation: Object.freeze({ pages: 0, cells: 0, staleRefused: 0, adminRefused: 1, losses: 0 }),
});

/** The committed input of every case (`fixtures/items/items-manual.xlsx`), in two chunks. */
export const UPLOAD_BYTES = 3439;
export const UPLOAD_CHUNKS = 2;
/** Formula cells (`x:f`) of the input: column D of rows 2 to 4. */
export const FORMULA_CELLS = 3;
/** Staging grant checks of one upload of two chunks. */
export const STAGING_CHECKS = 7;

/** The exact counts of the exercise result, in a fixed key order. */
export const COUNT_KEYS = [
  'evaluations',
  'cells',
  'formulaCells',
  'pages',
  'activeDecisions',
  'uploadBytes',
  'uploadChunks',
  'backendOpens',
  'backendReads',
  'backendCloses',
  'closeFailures',
  'sessionsOpen',
  'readsInFlight',
  'pagesDelivered',
  'pagesDiscarded',
  'readsRefused',
  'admission',
  'staging',
  'execution',
  'publication',
  'delivery',
] as const;
export type CountKey = (typeof COUNT_KEYS)[number];

/**
 * A stale revision fails before a grant check. Each valid request reaches admission. Each read that
 * passes admission reaches execution. Each open and read checks before submission and when
 * work starts. A planned loss adds checks before restore, at launch and before resubmission.
 * Each delivered page and open passes publication and delivery. A close leaves no
 * session, read or decision behind. Every count is exact.
 */
export function expectedCounts(id: WorkbookCaseId): Readonly<Record<CountKey, number>> {
  const p = CASE_PLAN[id];
  const reads = p.pages;
  return Object.freeze({
    evaluations: 0,
    cells: p.cells,
    formulaCells: p.pages > 0 ? FORMULA_CELLS : 0,
    pages: p.pages,
    activeDecisions: 0,
    uploadBytes: UPLOAD_BYTES,
    uploadChunks: UPLOAD_CHUNKS,
    backendOpens: 1,
    backendReads: reads,
    backendCloses: 1,
    closeFailures: 0,
    sessionsOpen: 0,
    readsInFlight: 0,
    pagesDelivered: p.pages,
    pagesDiscarded: 0,
    readsRefused: p.staleRefused + p.adminRefused,
    admission: 1 + reads + p.adminRefused,
    staging: STAGING_CHECKS,
    execution: 2 * (1 + reads) + 3 * p.losses,
    publication: 1 + p.pages,
    delivery: 1 + p.pages,
  });
}

/** Launches of a case: one, and one more after each planned loss. */
export const expectedLaunches = (id: WorkbookCaseId): number => 1 + CASE_PLAN[id].losses;

/** The modes of a worker open: a cold open, or a reload after an idle eviction or a lost process. */
export const OPEN_MODES = ['new', 'restore', 'recover'] as const;
export type OpenMode = (typeof OPEN_MODES)[number];

/** The most activations (worker opens) that one case record keeps. */
export const MAX_ACTIVATIONS = 4;

/** The work keys of one worker open: the package read counts and the temporary bytes. */
export const OPEN_WORK_KEYS = [
  'compressedBytes',
  'entries',
  'expandedBytes',
  'xmlParts',
  'parsedElements',
  'cells',
  'peakXmlDecodeBytes',
  'temporaryBytes',
] as const;
export type OpenWorkKey = (typeof OPEN_WORK_KEYS)[number];

/**
 * The bytes of the open frame header before the package (`OPEN_FRAME_BYTES` of
 * `packages/server/src/workbook/protocol.ts`). A test keeps the two equal.
 */
export const OPEN_FRAME_HEADER_BYTES = 52;

/**
 * The exact work of one open of the committed input (`fixtures/items/items-manual.xlsx`): 8 ZIP
 * items read as parts (ECMA-376 Part 2, 7.3.2), each an XML part that parses; 13 typed cells
 * (`x:c`, `CT_Cell`, Part 1, 18.3.1.4). A test reads the fixture with `readXlsxCounted` and
 * compares; a change of the fixture fails it and never rewrites these values. `temporaryBytes` is
 * an accounting sum, not a measured allocation: the collected frame (header and package), every
 * expanded item, and the largest decoded part.
 */
export const FIXTURE_OPEN_WORK: Readonly<Record<OpenWorkKey, number>> = Object.freeze({
  compressedBytes: UPLOAD_BYTES,
  entries: 8,
  expandedBytes: 6428,
  xmlParts: 8,
  parsedElements: 174,
  cells: 13,
  peakXmlDecodeBytes: 3808,
  temporaryBytes: OPEN_FRAME_HEADER_BYTES + UPLOAD_BYTES + 6428 + 3808,
});

/**
 * The activations of each case, in order: the open mode, the outside sample (index into
 * `SAMPLE_PLAN`) that is the first reading of that worker after its open, and the completed
 * views that the warm worker served before its end.
 */
export interface ActivationPlan {
  readonly mode: OpenMode;
  readonly sample: number;
  readonly views: number;
}

export const ACTIVATION_PLAN: Readonly<Record<WorkbookCaseId, readonly ActivationPlan[]>> =
  Object.freeze({
    'stored-values': Object.freeze([{ mode: 'new', sample: 0, views: 1 }] as const),
    'read-pages': Object.freeze([{ mode: 'new', sample: 0, views: 3 }] as const),
    'owner-refusal': Object.freeze([{ mode: 'new', sample: 0, views: 0 }] as const),
    recover: Object.freeze([
      { mode: 'new', sample: 0, views: 1 },
      { mode: 'recover', sample: 1, views: 1 },
    ] as const),
    revocation: Object.freeze([{ mode: 'new', sample: 0, views: 0 }] as const),
  });
