// The route cases and their expected outcomes, written before any run. Each case presses one
// real binding: a toolbar slot of `CHROME_GROUPS` (`packages/core/src/editor/chrome-controls.ts`)
// or a key chord of a key handler. The action names follow the inventory forms
// (`scripts/bench/action-inventory/link.ts`): `slot:<id>` for a slot, and the handler call for a
// key, for example `host.toggleFormat(bold)` in `handleGridKey`.
//
// The expectations, by state:
// - `editable`, `disconnected` and `missing-module`: every route applies. A save delivers bytes
//   at the current revision; offline, it sends no request.
// - `read-only` (`mode` `view`): a slot of an edit command is disabled, and its key is refused
//   with `view-mode` (`XlsxEditorInstance.setMode`). Save stays available.
// - `protected`: `x:sheetProtection` (ECMA-376 Part 1, 18.3.1.85, `CT_SheetProtection`) with no
//   `@formatCells`, so its default `true` forbids formatting. The bold slot is disabled, and its
//   key is refused with `locked`. The history setup edits the unlocked cell B1
//   (`x:protection/@locked` 0, 18.8.33), so undo and redo apply.

import { SETUP_EDITS } from './inputs.ts';
import type { Fault, SetupEdit } from './page/probe.ts';
import type { Intent } from './verdict.ts';
import type { ControlKind, OutcomeCode, RouteRun, RouteSourceUsed, RouteState } from './types.ts';

export interface RouteCase {
  readonly check: string;
  readonly intent: Intent;
  readonly source: RouteSourceUsed;
  /** A slot ID or a chord in the inventory form (`Mod+b`). */
  readonly binding: string;
  readonly action: string;
  /**
   * The browser chord that the runner presses for a key route. It is always `pressOf(binding)`:
   * the case list derives it, and the runner refuses a case where the two differ.
   */
  readonly press?: string;
  readonly control: ControlKind | null;
  readonly fault?: Fault;
  /**
   * For a control row: the exact outcome code that shows its fault. Any other code, including
   * the correct route's outcome or an unrelated failure, leaves the control undetected.
   */
  readonly detects?: OutcomeCode;
}

/** The states of the suite, in run order. */
export const ROUTE_STATES: readonly RouteState[] = [
  'editable',
  'read-only',
  'protected',
  'disconnected',
  'missing-module',
];

/** The modifiers that a chord in the inventory form may hold, in this order. */
const MODIFIERS = ['Mod', 'Alt', 'Shift'] as const;

/**
 * The browser chord that an inventory chord names: `Mod` becomes `Control`, the platform
 * modifier of the headless browser that the suite runs, and every other part stays as written.
 * Throws on a chord with an unknown or repeated modifier, or a key that is not one lowercase
 * letter, so a case cannot name a chord that the runner presses differently.
 */
export function pressOf(binding: string): string {
  const parts = binding.split('+');
  const keyName = parts.pop()!;
  if (!/^[a-z]$/.test(keyName)) throw new Error(`unsupported key in chord ${binding}`);
  let at = -1;
  for (const part of parts) {
    const i = MODIFIERS.indexOf(part as (typeof MODIFIERS)[number]);
    if (i <= at) throw new Error(`unsupported modifiers in chord ${binding}`);
    at = i;
  }
  if (parts[0] !== 'Mod') throw new Error(`chord ${binding} has no Mod`);
  return ['Control', ...parts.slice(1), keyName].join('+');
}

const key = (check: string, intent: Intent, binding: string, action: string): RouteCase => ({
  check,
  intent,
  source: 'key',
  binding,
  press: pressOf(binding),
  action,
  control: null,
});

const slot = (check: string, intent: Intent, id: string): RouteCase => ({
  check,
  intent,
  source: 'toolbar',
  binding: id,
  action: `slot:${id}`,
  control: null,
});

/** The required route checks of every adapter and state. */
export const ROUTE_CASES: readonly RouteCase[] = [
  slot('route.bold.toolbar', 'toggle-bold', 'font.bold'),
  key('route.bold.key', 'toggle-bold', 'Mod+b', 'host.toggleFormat(bold)'),
  slot('route.undo.toolbar', 'undo', 'history.undo'),
  key('route.undo.key', 'undo', 'Mod+z', 'host.undo()'),
  slot('route.redo.toolbar', 'redo', 'history.redo'),
  key('route.redo.key', 'redo', 'Mod+y', 'host.redo()'),
  key('route.redo.key-alt', 'redo', 'Mod+Shift+z', 'host.redo()'),
  slot('route.save.toolbar', 'save', 'file.save'),
  key('route.save.key', 'save', 'Mod+s', 'listenSaveKey.save()'),
];

/**
 * The control rows, in the editable state only. Each states the outcome of the correct route,
 * and breaks the route or the assertion on purpose, so the observed outcome must differ.
 */
export const CONTROL_CASES: readonly RouteCase[] = [
  {
    // A chord that no handler binds: the claim of a shortcut that does not exist. No command
    // takes the chord, so it reaches the grid's typing path and opens a cell editor.
    ...key('control.missing-shortcut', 'toggle-bold', 'Mod+Alt+b', 'host.toggleFormat(bold)'),
    control: 'missing-shortcut',
    detects: 'edit-opened',
  },
  {
    // The assertion reads bytes saved before the dispatch.
    ...slot('control.stale-assertion', 'toggle-bold', 'font.bold'),
    control: 'stale-assertion',
    detects: 'stale',
  },
  {
    ...key('control.duplicate-consumer', 'toggle-bold', 'Mod+b', 'host.toggleFormat(bold)'),
    control: 'duplicate-consumer',
    fault: 'duplicate-consumer',
    detects: 'duplicate',
  },
  {
    ...slot('control.absent-consumer', 'toggle-bold', 'font.bold'),
    control: 'absent-consumer',
    fault: 'absent-consumer',
    detects: 'no-effect',
  },
  {
    ...slot('control.hidden-consumer', 'toggle-bold', 'font.bold'),
    control: 'hidden-consumer',
    fault: 'hidden-consumer',
    detects: 'hidden',
  },
  {
    ...key('control.wrong-outcome', 'toggle-bold', 'Mod+b', 'host.toggleFormat(bold)'),
    control: 'wrong-outcome',
    fault: 'wrong-outcome',
    detects: 'wrong-change',
  },
];

/** The outcome code that shows a control's fault, or null for a route case. */
export function detectedOutcome(c: RouteCase): OutcomeCode | null {
  return c.control ? (c.detects ?? null) : null;
}

/**
 * The known gaps of the suite, kept visible in every run. A run lists exactly these, and a
 * reader of a run accepts no other gap: a gap is a fixed token, never text from the run.
 */
export const ROUTE_GAPS: RouteRun['gaps'] = [
  { scope: '*/missing-module/*', reason: 'no-optional-module-exists' },
  { scope: '*/disconnected/*', reason: 'offline-only-no-session-transport' },
  { scope: 'menu/*', reason: 'menu-routes-not-exercised' },
];

/** The outcome that a case requires in a state. A control states the correct route's outcome. */
export function expectedOutcome(state: RouteState, c: RouteCase): OutcomeCode {
  if (c.intent === 'save') return 'saved';
  const success =
    c.intent === 'toggle-bold' ? 'applied' : c.intent === 'undo' ? 'reverted' : 'reapplied';
  if (state === 'read-only') return c.source === 'toolbar' ? 'disabled' : 'refused:view-mode';
  if (state === 'protected' && c.intent === 'toggle-bold')
    return c.source === 'toolbar' ? 'disabled' : 'refused:locked';
  return success;
}

/**
 * The setup edit of a case, and the cell that the outcome reads: the setup's own target, or A1
 * when the case has no setup.
 */
export function setupOf(
  state: RouteState,
  c: RouteCase
): { readonly setup: SetupEdit | null; readonly target: 'A1' | 'B1' } {
  if (c.intent === 'undo' || c.intent === 'redo') {
    const setup = SETUP_EDITS[state === 'protected' ? 'value-b1' : 'bold-a1'];
    return { setup, target: setup.target.ref };
  }
  return { setup: null, target: 'A1' };
}

/** The mode in which a case opens the workbook. A read-only history case opens to edit first. */
export function openModeOf(state: RouteState, c: RouteCase): 'edit' | 'view' {
  return state === 'read-only' && !setupOf(state, c).setup ? 'view' : 'edit';
}
