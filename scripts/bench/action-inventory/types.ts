// The records of the action inventory: the routes that start an action, the sites that read
// workbook data, the sites that static analysis cannot resolve, and the coverage comparison over
// them. The inventory is a development check (workbook-action-performance, tasks 1.2, 1.3 and
// 5.3, and its diagnostic contract). It reads source text only and never runs the code that it
// reads.
//
// Every string in these records is either a repository-relative path, an allowlisted token, or
// a hexadecimal digest (see `redact.ts`). No record holds source text, a string literal that is
// not a safe token, an absolute path, or a line number.

/** The version of the `Inventory` shape. A comparison refuses another version. */
export const INVENTORY_SCHEMA = 1;
/** The version of the `OutcomeEvidence` and `Exemption` shapes. */
export const EVIDENCE_SCHEMA = 1;
/** The version of the `CoverageReport` shape. */
export const REPORT_SCHEMA = 1;

/**
 * Where a route comes from: a toolbar slot of `CHROME_GROUPS`, a menu row, a key binding of a
 * key handler, a member of the adapter ref (`scripts/parity/parity.contract.json`), a public
 * method of the editor instance, an automation member of the compatibility manifest, a pointer
 * gesture, a clipboard event, an input method composition event, or a close or dispose path
 * (`event-facts.ts`).
 */
export type RouteSource =
  | 'toolbar'
  | 'menu'
  | 'key'
  | 'ref'
  | 'editor-api'
  | 'automation'
  | 'pointer'
  | 'clipboard'
  | 'composition'
  | 'lifecycle';

/** The runtime that a check runs a subject in. */
export type Adapter = 'react' | 'vue' | 'core' | 'server' | 'browser';

/**
 * The state of a subject in one check. `active`, `inactive`, `reopened` and `disposed` are the
 * consumer lifecycle states. The other states are the editor states of the route cases.
 */
export type SubjectState =
  | 'active'
  | 'inactive'
  | 'reopened'
  | 'disposed'
  | 'editable'
  | 'read-only'
  | 'protected'
  | 'disconnected'
  | 'missing-module';

/** A repository-relative path and the symbol in it, as `path#symbol`. */
export type SourceSymbol = string;

/** One route: an input source and binding that starts an action. */
export interface RouteEntry {
  /** Stable ID, for example `toolbar:font.bold` or `key:core/handleGridKey:Mod+B>host.toggleFormat(bold)`. */
  readonly id: string;
  readonly source: RouteSource;
  /** The action that the route starts, for example `slot:font.bold` or `host.toggleFormat(bold)`. */
  readonly action: string;
  /** The binding inside its source: a slot ID, a menu path, a key chord or a member name. */
  readonly binding: string;
  /** The context that holds the binding, for example `menu/format` or `core/handleGridKey`. */
  readonly context: string;
  /** Guard tokens beyond the key and modifiers, for example `band`. Sorted. */
  readonly when: readonly string[];
  /** The file and symbol that declare the binding. */
  readonly owner: SourceSymbol;
  /** The files and symbols of the handler and of the helpers that it calls. Sorted. */
  readonly handlers: readonly SourceSymbol[];
  /** The adapters that must each verify the route. */
  readonly adapters: readonly Adapter[];
  /** The states that each adapter must verify. */
  readonly states: readonly SubjectState[];
  /** SHA-256 over the binding, the declaration and the handler and helper bodies. */
  readonly fingerprint: string;
}

/** How a consumer site reaches its reader. */
export type Resolution =
  /** A call of the imported or local reader by its own name. */
  | 'direct'
  /** A call through an import that renames the reader. */
  | 'import-alias'
  /** A call through a local constant that holds the reader. */
  | 'alias'
  /** A call through a namespace import, `ns.reader(...)`. */
  | 'namespace'
  /** A call through bracket access with a literal key, `ns['reader'](...)`. */
  | 'bracket'
  /** The reader passed or stored as a value, called later by another site. */
  | 'stored-callback'
  /** A call of a helper or a thin wrapper that calls the reader. */
  | 'helper'
  /** A call through a re-export of a barrel module. */
  | 're-export'
  /** A method call matched by member name only, for example `.subscribe(...)`. */
  | 'member-name';

/** A known reader of workbook or editor state, from the reader registry. */
export interface ReaderSpec {
  /** Stable ID, for example `store.sheetIndex`. */
  readonly id: string;
  /** `path#symbol` of a top-level function, or `.member` for a method matched by name. */
  readonly target: string;
  /** The lane that owns the reader. */
  readonly owner: 'store' | 'cascade' | 'layout' | 'editor' | 'adapter' | 'automation' | 'server';
  /** `read` for a query; `subscription` for a listener that must stop on close. */
  readonly kind: 'read' | 'subscription';
}

/** One site that reads through a registered reader. */
export interface ConsumerSite {
  /** Stable ID: `consumer:<path>#<symbol>:<readerId>:<ordinal>`. */
  readonly id: string;
  readonly reader: string;
  readonly kind: ReaderSpec['kind'];
  readonly site: SourceSymbol;
  readonly resolution: Resolution;
  /** The helpers between the site and the reader, nearest first. */
  readonly via: readonly SourceSymbol[];
  /** The lane of the reader. */
  readonly owner: ReaderSpec['owner'];
  readonly adapters: readonly Adapter[];
  readonly states: readonly SubjectState[];
  /** SHA-256 over the enclosing symbol body and the bodies of the helpers in `via`. */
  readonly fingerprint: string;
}

/** Why static analysis cannot resolve a site. */
export type DynamicForm =
  | 'computed-member-call'
  | 'reflective-call'
  | 'dynamic-import'
  | 'unresolved-key-binding'
  | 'unresolved-event-binding';

/** A site that needs an explicit runtime probe. */
export interface DynamicSite {
  /** Stable ID: `dynamic:<path>#<symbol>:<form>:<ordinal>`. */
  readonly id: string;
  readonly form: DynamicForm;
  readonly site: SourceSymbol;
  readonly adapters: readonly Adapter[];
  readonly fingerprint: string;
}

/** An advisory finding of the static check. It never establishes a regression alone. */
export interface InventoryWarning {
  /** Stable ID: `warning:<code>:<path>#<symbol>:<ordinal>`. */
  readonly id: string;
  readonly code: 'enumeration-in-frequent-handler';
  readonly site: SourceSymbol;
  readonly fingerprint: string;
}

/** A reader of the registry, with the number of sites that read through it. */
export interface ReaderSummary {
  readonly id: string;
  readonly owner: ReaderSpec['owner'];
  readonly kind: ReaderSpec['kind'];
  /** False when the registry target is absent from the tree. */
  readonly found: boolean;
  readonly sites: number;
  /** True when no consumer site reads through the reader. */
  readonly inactive: boolean;
}

/** The inventory of one source tree. */
export interface Inventory {
  readonly schema: typeof INVENTORY_SCHEMA;
  /** The tree label: `working`, `staged`, or the resolved commit of a revision. */
  readonly revision: string;
  /** SHA-256 over the paths and digests of every analyzed file. */
  readonly treeDigest: string;
  readonly files: number;
  /** False when the tree skipped any analyzed path: the inventory then proves no absence. */
  readonly complete: boolean;
  readonly routes: readonly RouteEntry[];
  readonly consumers: readonly ConsumerSite[];
  readonly dynamic: readonly DynamicSite[];
  readonly warnings: readonly InventoryWarning[];
  readonly readers: readonly ReaderSummary[];
  /** Files that the inventory skipped, with a reason code. Never silent. */
  readonly skipped: readonly { readonly path: string; readonly reason: SkipReason }[];
}

export type SkipReason =
  'too-large' | 'parse-limit' | 'syntax-error' | 'unsafe-path' | 'file-limit' | 'unreadable';

/** The kind of subject that a record names. */
export type SubjectKind = 'route' | 'consumer' | 'dynamic';

/**
 * One executed check of one subject, from a runtime probe or a test recorder. Imported as
 * untrusted data (`parseEvidence`). A record proves coverage only when the check verified the
 * outcome (`actual === expected`) against the current fingerprint of the subject.
 */
export interface OutcomeEvidence {
  readonly subject: { readonly kind: SubjectKind; readonly id: string };
  /** The subject fingerprint of the inventory that the check ran against. */
  readonly fingerprint: string;
  /** Stable check ID, for example `grid.commit.toolbar-bold`. */
  readonly check: string;
  readonly adapter: Adapter;
  readonly state: SubjectState;
  /** Digest of the fixture, variant and arguments of the check. */
  readonly inputDigest: string;
  /** The outcome code that the check requires, written before the run. */
  readonly expected: string;
  /** The outcome code that the check observed. */
  readonly actual: string;
}

/** A reviewed exception for one subject or one ID prefix. */
export interface Exemption {
  /** An exact subject ID, or a prefix that ends with `*`. */
  readonly scope: string;
  /** What the exemption allows. */
  readonly allows: 'missing-coverage' | 'changed-input' | 'changed-expectation' | 'dynamic-site';
  readonly reason: string;
  /** The person or team that reviews the exemption. */
  readonly owner: string;
  /** ISO date (`YYYY-MM-DD`). The exemption is stale on and after this date. */
  readonly reviewBy: string;
  /** Optional: the subject fingerprint that the review saw. A change makes the exemption stale. */
  readonly fingerprint?: string;
}

/** The file shape of evidence: `{ "schema": 1, "records": [...] }`. */
export interface EvidenceFile {
  readonly schema: typeof EVIDENCE_SCHEMA;
  readonly records: readonly OutcomeEvidence[];
}

/** The file shape of exemptions: `{ "schema": 1, "exemptions": [...] }`. */
export interface ExemptionFile {
  readonly schema: typeof EVIDENCE_SCHEMA;
  readonly exemptions: readonly Exemption[];
}

/** The coverage status of one subject on the head tree. */
export type SubjectStatus =
  /** Every required adapter and state has a passing record for the current fingerprint. */
  | 'verified'
  /** Some required adapter and state pairs pass and some are missing. */
  | 'incomplete'
  /** A record for the current fingerprint observed another outcome than it expected. */
  | 'failed'
  /** No current record, and the subject had none on the base either: a known gap. */
  | 'known-gap'
  /** No current record, and the subject is absent from the base. */
  | 'new-omission'
  /** Records exist only for an older fingerprint: the binding, symbol or helper changed. */
  | 'changed-unverified'
  /** Verified on the base, and not verified on the head. */
  | 'lost-coverage'
  /** A valid exemption covers the gap. */
  | 'exempt'
  /** No base comparison, and no current record. */
  | 'unverified';

export interface SubjectCoverage {
  readonly kind: SubjectKind;
  readonly id: string;
  readonly status: SubjectStatus;
  /** The adapter and state pairs that still need a passing record, as `adapter/state`. */
  readonly missing: readonly string[];
  /** The checks that pass for the current fingerprint. */
  readonly checks: readonly string[];
  readonly owner: SourceSymbol;
}

/** A finding of the comparison. `fail` findings make the verdict fail. */
export interface CoverageFinding {
  readonly code:
    | 'new-omission'
    | 'lost-coverage'
    | 'changed-unverified'
    | 'failed-outcome'
    | 'lost-check'
    | 'obsolete-evidence'
    | 'changed-input'
    | 'changed-expectation'
    | 'stale-exemption'
    | 'new-dynamic-site'
    | 'new-warning'
    | 'removed-subject'
    | 'duplicate-evidence'
    | 'incomplete-inventory';
  readonly severity: 'fail' | 'warn' | 'info';
  readonly subject: string;
  /** A check ID or an exemption scope, when the finding names one. */
  readonly detail?: string;
}

/** The result of `compareCoverage`. */
export interface CoverageReport {
  readonly schema: typeof REPORT_SCHEMA;
  readonly head: { readonly revision: string; readonly treeDigest: string };
  readonly base:
    | { readonly status: 'available'; readonly revision: string; readonly treeDigest: string }
    | { readonly status: 'unavailable'; readonly reason: string };
  /** Whether base evidence was given: without it, lost coverage and lost checks are unknown. */
  readonly baseEvidence: 'available' | 'unavailable';
  /** `fail` on any fail finding; else `incomplete` without a base or base evidence; else `pass`. */
  readonly verdict: 'pass' | 'fail' | 'incomplete';
  readonly subjects: readonly SubjectCoverage[];
  readonly findings: readonly CoverageFinding[];
  readonly totals: Readonly<Record<SubjectStatus, number>>;
}
