// The versioned report contract of the action work checks
// (`openspec/changes/workbook-action-performance/diagnostics.md`, "Evidence a developer or agent
// can read" and "Evidence boundaries"). Every producer and reader of an action report uses these
// types, allowlists and limits: the collector (`collector.ts`), the read inventory (`reads.ts`),
// the cache ledger (`cache-ledger.ts`), route discovery, the decisions and comparisons of
// `../action-report/`, and the response observer. Test-side only: no package imports this folder, and the bundle check
// (`bundle-exclusion.test.ts`) keeps it out of the built packages.
//
// The rules of the contract:
// - A report holds only allowlisted identifiers, finite nonnegative numbers, booleans and null.
//   It holds no cell content, formula text, sheet name, document ID, path, stack trace or user
//   identity. An input identity is an opaque ordinal local to the run (`collector.ts`).
// - A field that the schema does not name refuses the report. So does a string outside its
//   pattern or allowlist, a number that is not finite or is negative, and an array over its cap.
// - An unknown measurement is `null` or absent, never 0. A decision of `../action-report/` turns
//   it into an `unavailable` outcome. A measured zero is a work record with a count of 0.
// - `validateReport` checks the shape. `reconcile` (`reconcile.ts`) checks the arithmetic. A
//   reader runs both before it compares, formats or publishes a report.
//
// To change the contract, raise `ACTION_REPORT_VERSION`, and add the new owner, phase, unit or
// reason to its allowlist here. A reader refuses a report of another version.

/** The version of the report contract. A reader refuses a report of another version. */
export const ACTION_REPORT_VERSION = 1 as const;

/** The caps of one report. An array over its cap refuses the report. */
export const REPORT_LIMITS = Object.freeze({
  /** The characters of one identifier. */
  idLength: 64,
  /** The records of each event list (`work`, `cache`, `lifecycle`). */
  events: 16_384,
  /** The records of each summary list (`cases`, `actions`, `caches`, `memory`, `decisions`). */
  records: 4096,
  /** The items of a small list inside a record (callers, causes, capabilities, arguments). */
  items: 64,
  /** The serialized bytes that a collector keeps by default (`collector.ts`). */
  bytes: 4 * 1024 * 1024,
});

/** The owners of work and retained state (design.md, "Ownership and measurement"). */
export const OWNERS = [
  'store',
  'cell-format',
  'layout',
  'editor',
  'adapter',
  'automation',
  'server',
  'formula-graph',
  'pivot-table',
  'diagram',
  'test',
] as const;
export type Owner = (typeof OWNERS)[number];

/** The phases of an action, from the input to the last dependent update. */
export const PHASES = [
  'input',
  'dispatch',
  'draft',
  'validate',
  'transact',
  'index',
  'facts',
  'snapshot',
  'notify',
  'layout',
  'paint',
  'deferred',
  'evaluate',
  'transfer',
  'save',
  'open',
  'cleanup',
] as const;
export type Phase = (typeof PHASES)[number];

/** The units of counted work. A count always names its unit. */
export const UNITS = [
  'call',
  'build',
  'cell',
  'row',
  'column',
  'key',
  'step',
  'search',
  'node',
  'item',
  'entry',
  'range',
  'rule',
  'drawing',
  'sheet',
  'part',
  'format',
  'formula',
  'listener',
  'notification',
  'job',
  'byte',
  'ms',
] as const;
export type Unit = (typeof UNITS)[number];

/** How one request to a cacheable read ended. Each request has exactly one outcome. */
export const CACHE_OUTCOMES = ['hit', 'join', 'miss', 'bypass', 'refusal'] as const;
export type CacheOutcome = (typeof CACHE_OUTCOMES)[number];

/** Why a request missed. Recorded only on a `miss`. */
export const MISS_REASONS = [
  'cold',
  'changed-input',
  'missing-proof',
  'evicted',
  'closed',
] as const;
export type MissReason = (typeof MISS_REASONS)[number];

/** Why an owner dropped retained state (design.md, "Ownership and measurement"). */
export const INVALIDATION_REASONS = [
  'row-change',
  'part-replace',
  'name-scope',
  'structure',
  'style',
  'theme',
  'width',
  'font',
  'zoom',
  'pane',
  'selection',
  'draft',
  'history',
  'permission',
  'revision',
  'source-version',
  'capacity',
  'close',
  'revocation',
  'cancellation',
  'unknown',
] as const;
export type InvalidationReason = (typeof INVALIDATION_REASONS)[number];

/**
 * The lifecycle states of an action, a span or a job (diagnostics.md: "Record cause and
 * completion for scheduled, started, resumed, cancelled, superseded, refused, failed and
 * published work"). `completed` closes work that publishes nothing. `transferred` closes work
 * whose responsibility moved to another span, named in its causes.
 */
export const LIFECYCLE_STATES = [
  'scheduled',
  'started',
  'resumed',
  'cancelled',
  'superseded',
  'refused',
  'failed',
  'published',
  'completed',
  'transferred',
] as const;
export type LifecycleState = (typeof LIFECYCLE_STATES)[number];

/** The states that end a span or an action. */
export const TERMINAL_STATES: readonly LifecycleState[] = [
  'cancelled',
  'superseded',
  'refused',
  'failed',
  'published',
  'completed',
  'transferred',
];

/** The runtime that produced a report. Compare only reports of one profile. */
export const PROFILES = ['bun', 'happy-dom', 'chromium', 'server'] as const;
export type Profile = (typeof PROFILES)[number];

/** How much the run recorded. `counters` keeps only the fixed counters. */
export const INSTRUMENTATION = ['counters', 'events'] as const;
export type Instrumentation = (typeof INSTRUMENTATION)[number];

/** The adapter or runtime that dispatched a case. */
export const ADAPTERS = ['core', 'react', 'vue', 'automation', 'server'] as const;
export type Adapter = (typeof ADAPTERS)[number];

/** The editor state of a case (diagnostics.md, "Discover actions and callers separately"). */
export const CASE_STATES = [
  'editable',
  'read-only',
  'protected',
  'disconnected',
  'missing-module',
] as const;
export type CaseState = (typeof CASE_STATES)[number];

/** The draft or committed mode of a result. Null when the work has no such mode. */
export const MODES = ['draft', 'committed'] as const;
export type Mode = (typeof MODES)[number];

/** The versions of the retained byte estimate (`cache-ledger.ts`). */
export const CHARGE_METHODS = ['structural-v1'] as const;
export type ChargeMethod = (typeof CHARGE_METHODS)[number];

/** The points of a memory sample (diagnostics.md, "Calibrate browser memory", step 4). */
export const MEMORY_POINTS = [
  'start',
  'cold-fill',
  'repeat',
  'edit',
  'eviction',
  'invalidation',
  'disposal',
  'reopen',
] as const;
export type MemoryPoint = (typeof MEMORY_POINTS)[number];

/** Whether the charges of a profile were calibrated against observed growth. */
export const CALIBRATION_STATES = ['calibrated', 'incomplete', 'not-run'] as const;
export type CalibrationState = (typeof CALIBRATION_STATES)[number];

/** How a decision compares the measured value with its limit. */
export const BOUNDS = ['max', 'under', 'exact'] as const;
export type Bound = (typeof BOUNDS)[number];

/** The outcome of a decision. `unavailable` is never a pass. */
export const DECISION_OUTCOMES = ['pass', 'warn', 'fail', 'unavailable'] as const;
export type DecisionOutcome = (typeof DECISION_OUTCOMES)[number];

/** Why a decision did not pass, or why a comparison is unavailable. */
export const DECISION_REASONS = [
  'over-limit',
  'under-limit',
  'over-target',
  'missing-counter',
  'missing-baseline',
  'changed-input',
  'incomplete-sample',
  'duplicate-build',
  'extra-traversal',
  'inconsistent-total',
  'retained-object',
  'lost-event',
  'unattributed-work',
  'insufficient-samples',
] as const;
export type DecisionReason = (typeof DECISION_REASONS)[number];

/** Why a report is incomplete. */
export const GAP_CODES = [
  'lost-event',
  'truncated-list',
  'overlapping-probe',
  'open-span',
  'open-action',
  'unpaired-event',
  'use-after-dispose',
  'unmeasured-read',
  'counter-reset',
  'failed-setup',
] as const;
export type GapCode = (typeof GAP_CODES)[number];

/** Whether a baseline value exists for a comparison. */
export const BASELINE_STATES = ['available', 'unavailable'] as const;
export type BaselineState = (typeof BASELINE_STATES)[number];

/**
 * An identifier: lowercase words with hyphens, joined by dots, for example `grid.commit`,
 * `store.sheet-index` or `editor.commit`. No path, space, colon or uppercase letter fits it.
 */
export const ID_PATTERN = /^[a-z][a-z0-9]*(?:-[a-z0-9]+)*(?:\.[a-z0-9]+(?:-[a-z0-9]+)*)*$/;
/** A case identifier: an identifier with at least two words, for example `grid.commit`. */
export const CASE_ID_PATTERN = /^[a-z][a-z0-9]*(?:-[a-z0-9]+)*(?:\.[a-z0-9]+(?:-[a-z0-9]+)*)+$/;
/** A source revision: a hexadecimal commit, or `worktree` for uncommitted work. */
export const REVISION_PATTERN = /^(?:[0-9a-f]{7,40}|worktree|unknown)$/;
/** A SHA-256 digest of a generated fixture. */
export const DIGEST_PATTERN = /^[0-9a-f]{64}$/;
/** One reproduction argument: a long flag, an identifier or a whole number. */
export const ARGUMENT_PATTERN = /^(?:--[a-z][a-z0-9-]*|[a-z][a-z0-9.-]*|[0-9]{1,9})$/;

/** The configuration of one run (diagnostics.md, record "Run"). */
export interface RunRecord {
  readonly revision: string;
  readonly profile: Profile;
  readonly instrumentation: Instrumentation;
  /** The enabled optional capabilities, as identifiers. */
  readonly capabilities: readonly string[];
  /** The generated fixture, by case-style identifier, and the SHA-256 of its bytes. */
  readonly fixture: { readonly id: string; readonly digest: string | null };
  readonly seed: number;
  /** The viewport in CSS pixels, or null with no view. */
  readonly viewport: { readonly width: number; readonly height: number } | null;
  readonly warmup: number;
  readonly samples: number;
}

/** One exercised case (diagnostics.md, record "Case"). */
export interface CaseRecord {
  readonly case: string;
  /** The discovered route, or null when route discovery did not link one. */
  readonly route: string | null;
  readonly callers: readonly string[];
  readonly checks: readonly string[];
  readonly adapter: Adapter;
  readonly state: CaseState;
  readonly variant: string;
  /** The outcome codes of the result, checked before the work counts count. */
  readonly expected: string;
  readonly actual: string | null;
  /** False when a sample is missing or the collector lost a record. */
  readonly complete: boolean;
}

/** One action, from its input to its final state (diagnostics.md, record "Action"). */
export interface ActionRecord {
  /** The ordinal of the action in its run. Never a persistent identity. */
  readonly id: number;
  readonly parent: number | null;
  /** Other actions whose work this action shares. */
  readonly contributors: readonly number[];
  readonly kind: string;
  /** Monotonic milliseconds from the start of the producer. */
  readonly start: number;
  readonly firstResponse: number | null;
  readonly nextInput: number | null;
  readonly end: number | null;
  /** The terminal state, or null while the action is open. */
  readonly state: LifecycleState | null;
  /** The spans and jobs still open when the report was made. */
  readonly outstanding: number;
}

/** One unit of counted work, attributed to a span (diagnostics.md, record "Work"). */
export interface WorkRecord {
  /** The local sequence number of the producer. Unique and increasing in one report. */
  readonly seq: number;
  readonly action: number;
  readonly span: number;
  /** The spans that caused this work. */
  readonly causes: readonly number[];
  readonly owner: Owner;
  readonly caller: string;
  readonly phase: Phase;
  /** The read of the inventory (`reads.ts`), or null for work outside a read. */
  readonly read: string | null;
  /** The counter of the read, for example `builds` or `cells`. */
  readonly counter: string;
  readonly mode: Mode | null;
  /** The generation of the input that the work read. */
  readonly generation: number;
  readonly unit: Unit;
  readonly count: number;
  /** The local duration in milliseconds, or null when not timed. */
  readonly durationMs: number | null;
}

/** One request to a cacheable read (diagnostics.md, record "Cache"). */
export interface CacheEventRecord {
  readonly seq: number;
  readonly action: number;
  readonly span: number;
  readonly owner: Owner;
  readonly read: string;
  /** The opaque ordinal of the input identity. */
  readonly input: number;
  readonly generation: number;
  readonly outcome: CacheOutcome;
  readonly reason: MissReason | null;
  /** The reason that dropped the earlier entry of this input, when the miss follows one. */
  readonly invalidation: InvalidationReason | null;
  readonly visits: number;
  readonly chargeMethod: ChargeMethod | null;
  readonly chargedBytes: number;
  readonly releasedBytes: number;
  readonly ageMs: number | null;
}

/** The totals of one cacheable read in a report. `reconcile` checks their arithmetic. */
export interface CacheSummaryRecord {
  readonly owner: Owner;
  readonly read: string;
  readonly requests: number;
  readonly hits: number;
  readonly joins: number;
  readonly misses: number;
  readonly bypasses: number;
  readonly refusals: number;
  /** The miss count of each reason. They add up to `misses`. */
  readonly missReasons: Readonly<Partial<Record<MissReason, number>>>;
  /** The physical builds started, and how they ended. */
  readonly builds: number;
  /** Attempts after the first build for the same miss or bypass. */
  readonly buildRetries: number;
  readonly buildsCompleted: number;
  readonly buildsAbandoned: number;
  /** The items that consumers visited, split into first and repeat visits of one identity. */
  readonly visits: number;
  readonly distinctVisits: number;
  readonly repeatVisits: number;
  readonly admitted: number;
  readonly evicted: number;
  readonly invalidated: number;
  readonly entries: number;
  readonly chargeMethod: ChargeMethod | null;
  readonly chargedBytes: number;
  readonly releasedBytes: number;
  readonly retainedBytes: number;
  readonly limitEntries: number | null;
  readonly limitBytes: number | null;
}

/** One lifecycle transition of an action or a span. */
export interface LifecycleRecord {
  readonly seq: number;
  readonly action: number;
  /** The span, or null for a transition of the action itself. */
  readonly span: number | null;
  readonly state: LifecycleState;
  /** The span or action that caused the transition, for example a newer edit that superseded. */
  readonly cause: number | null;
  readonly at: number;
}

/** One memory sample (diagnostics.md, record "Memory"). Estimates and observations stay apart. */
export interface MemoryRecord {
  readonly profile: Profile;
  readonly phase: Phase;
  readonly point: MemoryPoint;
  readonly chargedBytes: number;
  readonly chargeMethod: ChargeMethod | null;
  readonly observedHeapBytes: number | null;
  readonly observedBufferBytes: number | null;
  readonly peakProcessBytes: number | null;
  readonly uncertaintyBytes: number | null;
  readonly calibration: CalibrationState;
}

/** One verdict on one counter (diagnostics.md, record "Decision", and its example). */
export interface DecisionRecord {
  readonly case: string;
  readonly seed: number;
  readonly phase: Phase;
  readonly owner: Owner;
  /** The peak callers, highest work first. Never shortened past a peak contributor. */
  readonly callers: readonly string[];
  readonly counter: string;
  readonly unit: Unit;
  /** The measured value, or null when the counter is missing. */
  readonly actual: number | null;
  readonly target: number | null;
  readonly limit: number | null;
  readonly bound: Bound;
  readonly baseline: BaselineState;
  readonly delta: number | null;
  readonly outcome: DecisionOutcome;
  readonly reason: DecisionReason | null;
  /** The arguments that reproduce the case, as tokens. Never a shell string. */
  readonly reproduce: readonly string[];
}

/** The records that a collector lost to its limits. A loss makes the report incomplete. */
export interface LossRecord {
  readonly events: number;
  readonly bytes: number;
}

/** One action report. */
export interface ActionReport {
  readonly version: typeof ACTION_REPORT_VERSION;
  readonly run: RunRecord;
  readonly cases: readonly CaseRecord[];
  readonly actions: readonly ActionRecord[];
  readonly work: readonly WorkRecord[];
  readonly cache: readonly CacheEventRecord[];
  readonly caches: readonly CacheSummaryRecord[];
  readonly lifecycle: readonly LifecycleRecord[];
  readonly memory: readonly MemoryRecord[];
  readonly decisions: readonly DecisionRecord[];
  readonly loss: LossRecord;
  /**
   * False when a record was lost, a probe overlapped another probe, or a span stayed open
   * without being declared outstanding. An incomplete report never passes.
   */
  readonly complete: boolean;
  /** Why the report is incomplete, once each. Empty when complete. */
  readonly gaps: readonly GapCode[];
}
