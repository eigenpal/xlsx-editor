// The typed fixture of the manual quantity study (`openspec/changes/workbook-pro-modules/
// acceptance.md`, case `quantity.manual`; server-workbook-calculation tasks 3.7 and 8.3).
// Development-only. Every expected value here is written from the acceptance plan, before any
// run: item A has quantity 2 and price 5, item B has quantity 3 and price 7, D2 is `=B2*C2`, D3 is
// `=B3*C3` and D4 is `=SUM(D2:D3)`. The input has manual calculation (`x:calcPr`, `CT_CalcPr`,
// ECMA-376 Part 1, 18.2.2; `calcMode` is `ST_CalcMode` `manual`, 18.18.4), so open evaluates
// nothing and an edit leaves the dependent totals stale until an explicit request.
import { createHash } from 'node:crypto';
import { readRegularFile } from '../server-isolation/bounded-read';

/** `fixtures/items/items-manual.xlsx`: sheet `Items`, the four quantity cells above. */
export const QUANTITY_INPUT = Object.freeze({
  path: 'fixtures/items/items-manual.xlsx',
  sha256: '34e9cf8b6d2172489b3b0d1a10e08b087bead8cabcfeb2bd4e875b34e946b8d3',
  maxBytes: 64 * 1024,
});

// The complete expected ZIP is constructed independently by expectedCopy in run.test.ts.
// The only cell differences are B2, D2 and D4. Every formula and all related parts are checked.
export const QUANTITY_COPY = Object.freeze({
  bytes: 3433,
  sha256: '68f4233225f39cb9f37fdc8a26fdcd930cfdd9e3eac14180f2e261731640eb93',
});

/** The edited cell and its new quantity. */
export const QUANTITY_EDIT = Object.freeze({ sheet: 'Items', ref: 'B2', from: 2, to: 4 });

/** The rows and columns (0-based) that a page must hold, as the view query names them. */
export const CELLS = Object.freeze({
  b2: [1, 1],
  d2: [1, 3],
  d3: [2, 3],
  d4: [3, 3],
} as const);

/** One page state that the study checks: B2, D2, D3 and D4, their origin and staleness. */
export interface PageExpectation {
  readonly b2: number;
  readonly d: readonly [number, number, number];
  readonly origin: 'stored' | 'proven';
  /** Only D2 and D4 must be stale after the edit. Every proven result must be current. */
  readonly stale: boolean;
}

/** The page states of the study, in step order. */
export const PAGES = Object.freeze({
  stored: { b2: 2, d: [10, 21, 31], origin: 'stored', stale: false },
  initial: { b2: 2, d: [10, 21, 31], origin: 'proven', stale: false },
  edited: { b2: 4, d: [10, 21, 31], origin: 'stored', stale: true },
  calculated: { b2: 4, d: [20, 21, 41], origin: 'proven', stale: false },
  undone: { b2: 2, d: [10, 21, 31], origin: 'proven', stale: false },
  reopened: { b2: 4, d: [20, 21, 41], origin: 'stored', stale: false },
} as const satisfies Record<string, PageExpectation>);

/**
 * The variants of the study. `normal` keeps one worker for the session. `recover` loses that worker
 * after the edit is durable, and makes the session resident again from its checkpoint and journal.
 */
export const QUANTITY_VARIANTS = ['normal', 'recover'] as const;
export type QuantityVariant = (typeof QUANTITY_VARIANTS)[number];

/** The fixed counts of one variant. */
export interface ExpectedCounts {
  /** Evaluations that the open reported. */
  readonly openEvaluations: number;
  readonly initialEvaluations: number;
  readonly initialReused: number;
  /** The explicit calculation after the edit: warm in `normal`, cold after the recovery. */
  readonly editEvaluations: number;
  readonly editReused: number;
  readonly editInvalidated: number;
  /** A second explicit calculation of the same settled revision. */
  readonly againEvaluations: number;
  readonly againReused: number;
  /** 1 when that calculation kept the result sequence and the writer generation. */
  readonly againSameSequence: number;
  readonly undoEvaluations: number;
  readonly undoReused: number;
  readonly redoEvaluations: number;
  readonly redoReused: number;
  /** Calculation operations that began during the second read. */
  readonly secondReadCalculations: number;
  /** Rebuild runs after the first calculation of a launch. */
  readonly warmRebuilds: number;
  readonly acceptedReceipts: number;
  readonly duplicateReceipts: number;
  /** Calculation operations that began on a worker. */
  readonly calculateOperations: number;
  readonly reopenEvaluations: number;
  /** Worker launches of the case, from `CaseParts.launches`. */
  readonly launches: number;
  /** Planned losses that the supervisor saw as a retired worker. */
  readonly workerLosses: number;
  /** Opens that answered `recover`. */
  readonly recoveries: number;
}

/**
 * The counts that the acceptance plan fixes, by variant. Open and reopen evaluate nothing. The first
 * explicit request after open has no proof yet, so it evaluates the three formulas. After the edit,
 * a warm calculation evaluates D2 and D4 and reuses D3. A recovered worker holds no proof, so its
 * first calculation is cold: all three formulas again. A second request of the same settled
 * revision evaluates nothing, reuses the three results and keeps the result sequence. A second read
 * joins the accepted result with zero calculations.
 */
export const EXPECTED_METRICS = Object.freeze({
  normal: Object.freeze({
    openEvaluations: 0,
    initialEvaluations: 3,
    initialReused: 0,
    editEvaluations: 2,
    editReused: 1,
    editInvalidated: 2,
    againEvaluations: 0,
    againReused: 3,
    againSameSequence: 1,
    undoEvaluations: 2,
    undoReused: 1,
    redoEvaluations: 2,
    redoReused: 1,
    secondReadCalculations: 0,
    warmRebuilds: 0,
    acceptedReceipts: 3,
    duplicateReceipts: 1,
    calculateOperations: 5,
    reopenEvaluations: 0,
    launches: 2,
    workerLosses: 0,
    recoveries: 0,
  }),
  recover: Object.freeze({
    openEvaluations: 0,
    initialEvaluations: 3,
    initialReused: 0,
    editEvaluations: 3,
    editReused: 0,
    editInvalidated: 3,
    againEvaluations: 0,
    againReused: 3,
    againSameSequence: 1,
    undoEvaluations: 2,
    undoReused: 1,
    redoEvaluations: 2,
    redoReused: 1,
    secondReadCalculations: 0,
    warmRebuilds: 0,
    acceptedReceipts: 3,
    duplicateReceipts: 1,
    calculateOperations: 5,
    reopenEvaluations: 0,
    launches: 3,
    workerLosses: 1,
    recoveries: 1,
  }),
} satisfies Record<QuantityVariant, ExpectedCounts>);

/**
 * The result sequences that the study accepts, in order. Each launch numbers its own publications
 * from 1, and a request with no work keeps the sequence of the result that it reuses.
 */
export const EXPECTED_SEQUENCES = Object.freeze({
  normal: Object.freeze([1, 2, 2, 3, 4]),
  recover: Object.freeze([1, 1, 1, 2, 3]),
} satisfies Record<QuantityVariant, readonly number[]>);

/** The bound of one saved copy, as the writer study bounds it. */
export const QUANTITY_MAX_OUTPUT_BYTES = 64 * 1024;

/** True when `bytes` are the fixture: a byte array within the bound, with the fixed digest. */
export function isQuantityInput(bytes: unknown): bytes is Uint8Array {
  if (!(bytes instanceof Uint8Array) || bytes.byteLength > QUANTITY_INPUT.maxBytes) return false;
  return createHash('sha256').update(bytes).digest('hex') === QUANTITY_INPUT.sha256;
}

/** The bytes of the input, or null when the file is not the fixture. */
export function readQuantityInput(path: string = QUANTITY_INPUT.path): Uint8Array | null {
  const read = readRegularFile(path, QUANTITY_INPUT.maxBytes);
  if (!read.ok) return null;
  const bytes = new Uint8Array(read.bytes);
  return isQuantityInput(bytes) ? bytes : null;
}
