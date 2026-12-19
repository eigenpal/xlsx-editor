// The shape and the consistency of one route result (change `workbook-action-performance`, its
// diagnostic contract, "Evidence a developer or agent can read" and "Check the arithmetic of each
// completed report"). The runner (`run.ts`) and the reader of a saved run
// (`scripts/bench/action-runner/browser-evidence.ts`) use the same rules, so a row that the
// runner calls consistent is the row that becomes evidence.
//
// An outcome code alone proves nothing: each row also carries the caller state and the listener
// work around its dispatch, and those must agree with the state of the case, the route source
// and the outcome. For example, an `applied` row must move the revision by one with one change
// event, a key row must have dispatched into the focused grid, and a `saved` row must call the
// host save callback exactly once. A disagreement is a fixed reason token, never a value.

import type { RouteCase } from './cases.ts';
import type { CallerState, ListenerWork, RouteState } from './types.ts';

/** The largest listener count that one dispatch may report. */
export const MAX_COUNT = 1_000;
/** The largest content revision that a result may carry. */
export const MAX_REVISION = 1_000_000;
/** The largest settle time, in milliseconds, that a result may carry. */
export const MAX_SETTLE_MS = 900_000;
/** The longest refusal code that a result may carry. */
const MAX_REFUSAL = 64;

const CALLER_FIELDS: readonly (keyof CallerState)[] = [
  'mode',
  'protectedSheet',
  'slotEnabled',
  'slotPressedBefore',
  'slotPressedAfter',
  'revisionBefore',
  'revisionAfter',
  'canUndoBefore',
  'canRedoBefore',
  'canUndoAfter',
  'canRedoAfter',
  'refusal',
  'gridFocused',
];
const WORK_FIELDS: readonly (keyof ListenerWork)[] = [
  'subscribeCalls',
  'changeEvents',
  'selectionEvents',
  'rejectionEvents',
  'saveCallbacks',
  'requests',
  'settleMs',
];

const isRecord = (v: unknown): v is Record<string, unknown> =>
  typeof v === 'object' && v !== null && !Array.isArray(v);
const exactKeys = (v: Record<string, unknown>, fields: readonly string[]): boolean => {
  const keys = Object.keys(v);
  return keys.length === fields.length && fields.every((k) => Object.hasOwn(v, k));
};
const count = (v: unknown, max: number): v is number =>
  typeof v === 'number' && Number.isSafeInteger(v) && v >= 0 && v <= max;
const bool = (v: unknown): v is boolean => typeof v === 'boolean';
const boolOrNull = (v: unknown): v is boolean | null => v === null || typeof v === 'boolean';
const REFUSAL = /^[a-z][a-z0-9-]{0,63}$/;

/** Reads a `CallerState` as untrusted data. Returns null on any other shape or value. */
export function readCaller(v: unknown): CallerState | null {
  if (!isRecord(v) || !exactKeys(v, CALLER_FIELDS)) return null;
  if (v.mode !== 'edit' && v.mode !== 'view') return null;
  if (!bool(v.protectedSheet)) return null;
  if (!boolOrNull(v.slotEnabled) || !boolOrNull(v.slotPressedBefore)) return null;
  if (!boolOrNull(v.slotPressedAfter) || !boolOrNull(v.gridFocused)) return null;
  if (!count(v.revisionBefore, MAX_REVISION) || !count(v.revisionAfter, MAX_REVISION)) return null;
  for (const k of ['canUndoBefore', 'canRedoBefore', 'canUndoAfter', 'canRedoAfter'] as const)
    if (!bool(v[k])) return null;
  if (
    v.refusal !== null &&
    !(typeof v.refusal === 'string' && v.refusal.length <= MAX_REFUSAL && REFUSAL.test(v.refusal))
  )
    return null;
  return v as unknown as CallerState;
}

/** Reads a `ListenerWork` as untrusted data. Returns null on any other shape or value. */
export function readWork(v: unknown): ListenerWork | null {
  if (!isRecord(v) || !exactKeys(v, WORK_FIELDS)) return null;
  for (const k of WORK_FIELDS) if (k !== 'settleMs' && !count(v[k], MAX_COUNT)) return null;
  if (
    typeof v.settleMs !== 'number' ||
    !Number.isFinite(v.settleMs) ||
    v.settleMs < 0 ||
    v.settleMs > MAX_SETTLE_MS
  )
    return null;
  return v as unknown as ListenerWork;
}

/** The outcomes after which the revision moved by exactly one. */
const MOVED = new Set(['applied', 'reverted', 'reapplied', 'stale']);
/** The outcomes after which the revision and the history stay. */
const STILL = new Set(['saved', 'disabled', 'no-effect', 'hidden', 'edit-opened']);

/**
 * The reasons why a result disagrees with its case, its state and its outcome code, as fixed
 * tokens. Empty when the row is consistent. `actual` is the row's observed outcome code.
 */
export function rowFaults(
  state: RouteState,
  c: RouteCase,
  actual: string,
  caller: CallerState,
  work: ListenerWork
): string[] {
  const faults: string[] = [];
  const fault = (reason: string): void => void faults.push(reason);

  // The state that the case set up.
  if (caller.mode !== (state === 'read-only' ? 'view' : 'edit')) fault('mode');
  if (caller.protectedSheet !== (state === 'protected')) fault('protection');
  // No route of the suite fetches: every request in any state is unexpected.
  if (work.requests !== 0) fault('requests');

  // The route source.
  const toggles = c.source === 'toolbar' && c.intent === 'toggle-bold';
  if (c.source === 'key') {
    if (caller.gridFocused !== true) fault('grid-unfocused');
    if (
      caller.slotEnabled !== null ||
      caller.slotPressedBefore !== null ||
      caller.slotPressedAfter !== null
    )
      fault('slot-on-key');
  } else {
    if (caller.gridFocused !== null) fault('focus-on-toolbar');
    if (caller.slotEnabled === null) fault('slot-missing');
    // The formatting case always starts on the plain A1, even when the action is disabled.
    if (
      toggles
        ? caller.slotPressedBefore !== false || caller.slotPressedAfter === null
        : caller.slotPressedBefore !== null || caller.slotPressedAfter !== null
    )
      fault('slot-pressed');
  }

  // The history before the dispatch is the one that the setup left: a new workbook has no step;
  // an undo case has one setup edit to undo, at revision 1; a redo case has undone that edit, at
  // revision 2, with one step to redo and none to undo. Any other history is another input.
  const [undo, redo, revision] =
    c.intent === 'undo'
      ? [true, false, 1]
      : c.intent === 'redo'
        ? [false, true, 2]
        : [false, false, 0];
  if (caller.canUndoBefore !== undo || caller.canRedoBefore !== redo) {
    if (c.intent === 'undo' && !caller.canUndoBefore) fault('no-undo-before');
    else if (c.intent === 'redo' && !caller.canRedoBefore) fault('no-redo-before');
    else fault('history-before');
  }
  if (caller.revisionBefore !== revision) fault('revision-before');

  // The listener work agrees with the revision.
  const moved = caller.revisionAfter - caller.revisionBefore;
  if (moved < 0) fault('revision-back');
  else if (work.changeEvents !== moved) fault('change-events');
  if (work.changeEvents + work.rejectionEvents > 0 && work.subscribeCalls === 0)
    fault('no-notification');
  // One notification for each change and each rejection, and at most one more for the edit or
  // selection state. A real run shows 0 to 2 for each case.
  if (work.subscribeCalls > work.changeEvents + work.rejectionEvents + 1) fault('notifications');
  // A dispatch moves the selection at most once.
  if (work.selectionEvents > 1) fault('selection-events');
  if (work.saveCallbacks !== (actual === 'saved' ? 1 : 0)) fault('save-callbacks');

  // The outcome code agrees with the caller state.
  const refused = actual.startsWith('refused:') ? actual.slice('refused:'.length) : null;
  if (refused !== null) {
    if (caller.refusal !== refused) fault('refusal');
    if (work.rejectionEvents !== 1) fault('rejection-events');
  } else if (caller.refusal !== null || work.rejectionEvents !== 0) fault('refusal');

  if (MOVED.has(actual)) {
    if (moved !== 1) fault('revision');
    // One step moved from one side of the history to the other, and the history held one step.
    const [undoAfter, redoAfter] = actual === 'reverted' ? [false, true] : [true, false];
    if (caller.canUndoAfter !== undoAfter || caller.canRedoAfter !== redoAfter) fault('history');
    if (toggles && caller.slotPressedAfter === caller.slotPressedBefore) fault('slot-pressed');
  } else if (actual === 'duplicate') {
    if (moved < 2) fault('revision');
  } else if (STILL.has(actual) || refused !== null) {
    if (moved !== 0) fault('revision');
    if (
      caller.canUndoAfter !== caller.canUndoBefore ||
      caller.canRedoAfter !== caller.canRedoBefore
    )
      fault('history');
    if (toggles && caller.slotPressedAfter !== caller.slotPressedBefore) fault('slot-pressed');
  }
  if (c.source === 'toolbar' && caller.slotEnabled !== null)
    if (caller.slotEnabled !== (actual !== 'disabled')) fault('slot-enabled');
  return faults;
}
