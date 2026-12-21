// The input identity of an action scenario (diagnostics.md, "Discover actions and callers
// separately", step 4, and "Review a regression"). A scenario is a frozen, ordered list of typed
// steps: each editor input that the case dispatches, setup included, with its arguments and its
// target cells. A builder resolves the list from the fixture spec and the seed before the run.
//
// The same list is the input of execution and of the digest. A case never passes an argument to
// the editor itself: `ScenarioPlayer` takes the next step, checks its label and operation, and
// dispatches exactly its arguments. So a changed value, target or setup step changes the digest,
// and a step that the case skips, reorders or adds fails the run. The digest covers data only:
// never source text, a function, a runtime identifier or a result.
//
// Checks read the editor through `h.contentAt`, `snapshot` and `save`, outside the list.

import { createHash } from 'node:crypto';
import type { ActionHarness } from './harness.ts';

type Editor = ActionHarness['editor'];

/** A cell, as 0-based row and column. */
export interface Cell {
  readonly row: number;
  readonly col: number;
}

/** The arguments of each operation, in the order of the editor call. */
export interface StepArgs {
  /** Opens the fixture bytes and paints. */
  open: [];
  /** Opens the bytes of the last save in a new editor. */
  'open-saved': [];
  /** Types the text into the cell through the keyboard and commits it with Enter. */
  commit: [Cell, string];
  'enter-value': [string, Cell];
  select: [Cell] | [Cell, Cell];
  undo: [];
  redo: [];
  paste: [{ readonly text: string }];
  'clear-values': [];
  'apply-format': [{ readonly fontSize: number }];
  'set-column-width': [number, number, number];
  'insert-rows': [];
  'delete-rows': [];
  'insert-columns': [];
  'delete-columns': [];
  'set-active-sheet': [number];
  'set-mode': ['view' | 'edit'];
  save: [];
  close: [];
  subscribe: ['change'];
  unsubscribe: [];
  /** Reads the snapshot this number of times. */
  'read-snapshots': [number];
}
export type Op = keyof StepArgs;

/** One input step: a label that is unique in its scenario, the operation and its arguments. */
export type ScenarioStep = { [K in Op]: { label: string; op: K; args: StepArgs[K] } }[Op];

/** The resolved inputs of one scenario. `spec` holds the fixture parameters that it depends on. */
export interface Scenario {
  readonly id: string;
  readonly spec: Readonly<Record<string, number | boolean | string>>;
  readonly steps: readonly Readonly<ScenarioStep>[];
}

export const SCENARIO_VERSION = 1;
const LABEL = /^[A-Za-z][A-Za-z0-9 .-]{0,63}$/;

function deepFreeze<T>(value: T): T {
  if (value && typeof value === 'object') {
    for (const item of Object.values(value)) deepFreeze(item);
    Object.freeze(value);
  }
  return value;
}

/** Checks that `value` is plain data: finite numbers, strings, booleans, arrays and records. */
function checkData(value: unknown, depth = 0): void {
  if (depth > 6) throw new Error('A scenario argument is nested too deeply.');
  if (typeof value === 'string' || typeof value === 'boolean') return;
  if (typeof value === 'number') {
    if (!Number.isFinite(value)) throw new Error('A scenario argument is not a finite number.');
    return;
  }
  if (Array.isArray(value)) {
    for (const item of value) checkData(item, depth + 1);
    return;
  }
  if (value && typeof value === 'object' && Object.getPrototypeOf(value) === Object.prototype) {
    for (const item of Object.values(value)) checkData(item, depth + 1);
    return;
  }
  throw new Error('A scenario argument is not plain data.');
}

/** A frozen scenario. Throws for a repeated or malformed label or an argument that is not data. */
export function defineScenario(
  id: string,
  spec: Scenario['spec'],
  steps: readonly ScenarioStep[]
): Scenario {
  const labels = new Set<string>();
  for (const step of steps) {
    if (!LABEL.test(step.label) || labels.has(step.label))
      throw new Error('A scenario step label is malformed or repeated.');
    labels.add(step.label);
    checkData(step.args);
  }
  checkData(spec);
  return deepFreeze({ id, spec: { ...spec }, steps: steps.map((s) => ({ ...s })) });
}

/** Canonical JSON: record keys in sorted order, so equal data gives equal text. */
function canonical(value: unknown): string {
  if (Array.isArray(value)) return '[' + value.map(canonical).join(',') + ']';
  if (value && typeof value === 'object') {
    const keys = Object.keys(value).sort();
    const record = value as Record<string, unknown>;
    return '{' + keys.map((k) => JSON.stringify(k) + ':' + canonical(record[k])).join(',') + '}';
  }
  return JSON.stringify(value);
}

/** The SHA-256 of the canonical data of the scenarios, in the given order. */
export function scenarioDigest(scenarios: readonly Scenario[]): string {
  const body = canonical([SCENARIO_VERSION, scenarios]);
  return createHash('sha256').update(body).digest('hex');
}

type EditResult = { ok: boolean; refusal?: { code: string } };
/** The result of each synchronous operation. */
interface StepResult {
  commit: void;
  'enter-value': EditResult;
  select: boolean;
  undo: EditResult;
  redo: EditResult;
  paste: EditResult;
  'clear-values': EditResult;
  'apply-format': EditResult;
  'set-column-width': EditResult;
  'insert-rows': EditResult;
  'delete-rows': EditResult;
  'insert-columns': EditResult;
  'delete-columns': EditResult;
  'set-active-sheet': boolean;
  'set-mode': boolean;
  save: Uint8Array | null;
  close: void;
}
type SyncOp = keyof StepResult;

/** The read-only editor view of a case. Every input goes through a {@link ScenarioPlayer}. */
export type EditorReads = Pick<Editor, 'snapshot' | 'save'>;

/**
 * Dispatches the steps of one scenario in order. A step is taken by its label and its operation,
 * so a case that skips, reorders or renames a step fails. {@link finish} fails when a step is
 * left. `withHarness` gives a player that shares the cursor but dispatches to another editor, for
 * a check in a new editor.
 */
export class ScenarioPlayer {
  private readonly cursor: { at: number };
  private unsubscribe: (() => void) | undefined;

  constructor(
    readonly scenario: Scenario,
    private readonly h: ActionHarness,
    private readonly bytes: Uint8Array,
    cursor?: { at: number }
  ) {
    this.cursor = cursor ?? { at: 0 };
  }

  withHarness(h: ActionHarness): ScenarioPlayer {
    return new ScenarioPlayer(this.scenario, h, this.bytes, this.cursor);
  }

  /** The arguments of the next step. Throws unless it has `label` and `op`. */
  take<K extends Op>(label: string, op: K): StepArgs[K] {
    const step = this.scenario.steps[this.cursor.at];
    if (!step || step.label !== label || step.op !== op)
      throw new Error(`The scenario ${this.scenario.id} has no step "${label}" (${op}) here.`);
    this.cursor.at += 1;
    return step.args as StepArgs[K];
  }

  /** The arguments of the step `label`, for a check before the step runs. Dispatches nothing. */
  peek<K extends Op>(label: string, op: K): StepArgs[K] {
    const step = this.scenario.steps.find((s) => s.label === label);
    if (!step || step.op !== op)
      throw new Error(`The scenario ${this.scenario.id} has no step "${label}" (${op}).`);
    return step.args as StepArgs[K];
  }

  /** Dispatches the next step, a synchronous operation, and gives its arguments and result. */
  play<K extends SyncOp>(label: string, op: K): { args: StepArgs[K]; result: StepResult[K] } {
    const args = this.take(label, op);
    return { args, result: this.dispatch(op, args) as StepResult[K] };
  }

  /**
   * Opens the fixture bytes and gives the work. `fault` replaces the bytes for a positive control
   * of an open check. Never set it outside a test.
   */
  async open(label: string, fault?: Uint8Array) {
    this.take(label, 'open');
    return this.h.open(fault ?? this.bytes);
  }

  /** Opens saved bytes, the result of an earlier step, and gives the work. */
  async openSaved(label: string, saved: Uint8Array) {
    this.take(label, 'open-saved');
    return this.h.open(saved);
  }

  /** Subscribes `handler` to the event of the step. */
  subscribe(label: string, handler: (event: { revision: number }) => void): void {
    const [event] = this.take(label, 'subscribe');
    if (this.unsubscribe) throw new Error('The scenario holds a subscription already.');
    this.unsubscribe = this.h.editor.on(event, handler);
  }

  /** Ends the subscription of the last `subscribe` step. */
  endSubscription(label: string): void {
    this.take(label, 'unsubscribe');
    const end = this.unsubscribe;
    this.unsubscribe = undefined;
    if (!end) throw new Error('The scenario holds no subscription.');
    end();
  }

  /** Cleanup outside the steps, for a failed run: ends a subscription that is still open. */
  release(): void {
    const end = this.unsubscribe;
    this.unsubscribe = undefined;
    end?.();
  }

  /** Reads the snapshot the number of times of the step. Stops at the first false visit. */
  readSnapshots(label: string, visit: (snap: ReturnType<Editor['snapshot']>) => boolean): boolean {
    const [count] = this.take(label, 'read-snapshots');
    for (let i = 0; i < count; i += 1) if (!visit(this.h.editor.snapshot())) return false;
    return true;
  }

  /** Throws unless every step ran. */
  finish(): void {
    if (this.cursor.at !== this.scenario.steps.length)
      throw new Error(`The scenario ${this.scenario.id} left a step that did not run.`);
  }

  private dispatch(op: SyncOp, args: readonly unknown[]): unknown {
    const { editor } = this.h;
    const a = args as never[];
    switch (op) {
      case 'commit':
        return this.h.commit(a[0], a[1]);
      case 'enter-value':
        return editor.enterValue(a[0], a[1]);
      case 'select':
        return args.length === 2 ? editor.select(a[0], a[1]) : editor.select(a[0]);
      case 'undo':
        return editor.undo();
      case 'redo':
        return editor.redo();
      case 'paste':
        return editor.paste(a[0]);
      case 'clear-values':
        return editor.clearValues();
      case 'apply-format':
        return editor.applyFormat(a[0]);
      case 'set-column-width':
        return editor.setColumnWidth(a[0], a[1], a[2]);
      case 'insert-rows':
        return editor.insertRows();
      case 'delete-rows':
        return editor.deleteRows();
      case 'insert-columns':
        return editor.insertColumns();
      case 'delete-columns':
        return editor.deleteColumns();
      case 'set-active-sheet':
        return editor.setActiveSheet(a[0]);
      case 'set-mode':
        return editor.setMode(a[0]);
      case 'save':
        return editor.save();
      case 'close':
        return editor.close();
    }
  }
}
