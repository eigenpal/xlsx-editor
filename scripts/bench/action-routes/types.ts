// The records of the route checks (change `workbook-action-performance`, tasks 1.3 and 5.3, and
// its diagnostic contract, "Discover actions and callers separately", item 1). A route check
// dispatches a generated input through a real toolbar slot or key binding of one adapter, in one
// editor state, and reads the outcome through independent evidence: the saved bytes, the slot's
// enabled state, and the content revision before and after the dispatch.
//
// The suite does no source discovery. `scripts/bench/action-inventory/` owns that. Each result
// names its route by `source`, `binding` and `action`, so a caller can match it to an inventory
// route and its fingerprint, and map `adapter`, `state`, `check`, `inputDigest`, `expected` and
// `actual` to `OutcomeEvidence` one to one.
//
// Every string in a result is an allowlisted token or a hexadecimal digest. No result holds
// workbook text, a path or a stack trace.

import type { Adapter, RouteSource, SubjectState } from '../action-inventory/types.ts';

/** The version of the `RouteRun` shape. */
export const ROUTE_SCHEMA = 1;

/** The adapters that the suite mounts. */
export type RouteAdapter = Extract<Adapter, 'react' | 'vue'>;

/** The editor states that the suite exercises. */
export type RouteState = Extract<
  SubjectState,
  'editable' | 'read-only' | 'protected' | 'disconnected' | 'missing-module'
>;

/** The input sources that the suite dispatches through. */
export type RouteSourceUsed = Extract<RouteSource, 'toolbar' | 'key'>;

/** A deliberate fault. Its row must show `actual !== expected`, or the run fails. */
export type ControlKind =
  | 'missing-shortcut'
  | 'stale-assertion'
  | 'duplicate-consumer'
  | 'absent-consumer'
  | 'hidden-consumer'
  | 'wrong-outcome';

/**
 * The outcome codes. Each one names the evidence that proves it (`verdict.ts`):
 * - `applied`: the revision moved by one, and the saved bytes show the change on the target.
 * - `reverted`, `reapplied`: an undo or a redo moved the revision by one, and the saved bytes
 *   of the target equal those before or after the setup edit.
 * - `saved`: the save route delivered bytes that open, at the current revision.
 * - `disabled`: the slot says `aria-disabled`, and the revision and the bytes stay.
 * - `refused:<code>`: the revision and the bytes stay, and the snapshot holds the refusal.
 * - `no-effect`: the revision and the bytes stay, with no refusal and an enabled control.
 * - `duplicate`: one input moved the revision more than once.
 * - `wrong-change`: the revision moved, and the bytes changed something else.
 * - `edit-opened`: the input opened a cell editor instead of running a command.
 * - `stale`: the evidence came from an older revision than the snapshot after the dispatch.
 * - `hidden`: the slot is in the document but no user can see or press it.
 * - `absent`: no slot or no binding exists.
 * - `slot-count:<n>`: the toolbar renders the slot `n` times, not once.
 * - `unexpected-requests`: the dispatch sent a network request in the disconnected state.
 */
export type OutcomeCode = string;

/** The state of the caller around one dispatch, read through the adapter ref and the DOM. */
export interface CallerState {
  readonly mode: 'edit' | 'view';
  readonly protectedSheet: boolean;
  /** The slot's enabled state before the dispatch; null for a key route or a missing slot. */
  readonly slotEnabled: boolean | null;
  /** The slot's `aria-pressed` before and after; null when the slot does not toggle. */
  readonly slotPressedBefore: boolean | null;
  readonly slotPressedAfter: boolean | null;
  readonly revisionBefore: number;
  readonly revisionAfter: number;
  readonly canUndoBefore: boolean;
  readonly canRedoBefore: boolean;
  readonly canUndoAfter: boolean;
  readonly canRedoAfter: boolean;
  /** The refusal code in the snapshot after the dispatch, or null. */
  readonly refusal: string | null;
  /** Whether the grid had the keyboard when a key route dispatched; null for the toolbar. */
  readonly gridFocused: boolean | null;
}

/** The listener work that one dispatch caused in the page. */
export interface ListenerWork {
  /** Notifications of `editor.subscribe`. */
  readonly subscribeCalls: number;
  /** `change` events: the content revision moved. */
  readonly changeEvents: number;
  /** `selectionChange` events. */
  readonly selectionEvents: number;
  /** `rejection` events: refused commands. */
  readonly rejectionEvents: number;
  /** Calls of the host `onSave` callback. */
  readonly saveCallbacks: number;
  /**
   * Network requests from dispatch to settle. Zero is required in every state: no route of the
   * suite fetches, and in the disconnected state a request is also the outcome
   * `unexpected-requests`.
   */
  readonly requests: number;
  /** Dispatch to the settled snapshot, in milliseconds. Advisory only. */
  readonly settleMs: number;
}

/** One executed route check. */
export interface RouteCheckResult {
  readonly adapter: RouteAdapter;
  readonly state: RouteState;
  /** Stable check ID, for example `route.bold.toolbar` or `control.duplicate-consumer`. */
  readonly check: string;
  /** The inventory action form, for example `slot:font.bold` or `host.toggleFormat(bold)`. */
  readonly action: string;
  readonly source: RouteSourceUsed;
  /** A slot ID (`font.bold`) or a key chord (`Mod+B`). */
  readonly binding: string;
  /** The outcome code that the check requires, written before the run. */
  readonly expected: OutcomeCode;
  /** The outcome code that the check observed. */
  readonly actual: OutcomeCode;
  /**
   * SHA-256 over the generated workbook bytes and the tokens of `routeInput` (`workbooks.ts`):
   * the state, the check, the source, the binding, the pressed chord, the action, the setup, the
   * fault, the control and the open mode.
   */
  readonly inputDigest: string;
  /** Set on a deliberate fault row. */
  readonly control: ControlKind | null;
  readonly caller: CallerState;
  readonly work: ListenerWork;
}

/** The document that `run.ts --json` writes to stdout. */
export interface RouteRun {
  readonly schema: typeof ROUTE_SCHEMA;
  /** The commit of the checkout, with `+dirty` when the working tree has changes. */
  readonly revision: string;
  readonly browser: string;
  readonly results: readonly RouteCheckResult[];
  /**
   * Required checks whose `actual` differs from `expected`, by `adapter/state/check`. A check
   * that did not run ends in `:error`; a row whose caller state or listener work disagrees with
   * its case and outcome (`consistency.ts`) ends in `:inconsistent`.
   */
  readonly failures: readonly string[];
  /** Controls whose row lacks the exact code of their fault (`detects`), by `adapter/check`. */
  readonly undetectedControls: readonly string[];
  /** Known gaps: exactly `ROUTE_GAPS` of `cases.ts`, the pairs the suite cannot exercise yet. */
  readonly gaps: readonly { readonly scope: string; readonly reason: string }[];
}
