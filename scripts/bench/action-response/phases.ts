// The page phases of an instrumented run and the overlap of a held pair (change
// `workbook-action-performance`, diagnostics.md, "Check visible work and the next input", items
// 1 and 3). Pure functions over the tracer record, so a test can feed each defect.
//
// An instrumented run passes only with complete phases: one traced action for each measured
// input, in order, of the kind that the input starts, each with a valid order of times and a
// settlement. A held pair (`heldPair`) passes only when the held input held at least one
// callback, every held callback still waited when the later input of the pair started and ran
// after it, under its own cause, and the held input settled after the last of them.
//
// No ECMA-376 subclause applies: this file checks a trace of browser callbacks.

import type { ResponseCase } from './cases.ts';
import type { TracedAction, TracedCallback, TraceState } from './page.ts';

/** The phases of one input on the page clock. */
export interface PagePhases {
  /** From the input's event time to its first handler. */
  readonly queueMs: number;
  /** From the event time to the first accepted draft, or null for an input with no draft. */
  readonly acceptedMs: number | null;
  /** From the event time to the end of the action's last work. */
  readonly settledMs: number;
  readonly callbacks: number;
}

/** Why the phases of a run cannot count. */
export const PHASE_GAPS = [
  'unpaired-actions',
  'phases-invalid',
  'phases-unsettled',
  'lost-records',
] as const;
export type PhaseGap = (typeof PHASE_GAPS)[number];

/** Why the overlap of a held pair cannot count. */
export const OVERLAP_GAPS = [
  'no-deferred-work',
  'callbacks-invalid',
  'no-held-work',
  'released-early',
  'held-unclosed',
  'unsettled',
  'unpaired-actions',
  'lost-records',
] as const;
export type OverlapGap = (typeof OVERLAP_GAPS)[number];

/** The overlap and attribution of a held pair. */
export interface OverlapResult {
  /** True when the second input started while the first had outstanding callbacks. */
  readonly observed: boolean;
  readonly heldCallbacks: number;
  /** `ok`, `misattributed` (a callback charged to another input), or `unavailable`. */
  readonly attribution: 'ok' | 'misattributed' | 'unavailable';
  readonly gap: OverlapGap | null;
}

/** Whether the editor is open before measured input `i`: the setup or the input before opened it. */
function editorOpenBefore(def: ResponseCase, i: number): boolean {
  if (i > 0) return def.inputs[i - 1]!.expect.kind === 'draft';
  return def.setup.some((s) => (s.kind === 'key' && s.key === 'F2') || s.kind === 'char');
}

/** Whether a composition is open before measured input `i`. */
function composingBefore(def: ResponseCase, i: number): boolean {
  const before = def.inputs[i - 1]?.expect;
  return before?.kind === 'draft' && before.compose !== undefined;
}

/** The tracer kinds that measured input `i` may start. */
export function acceptedKinds(def: ResponseCase, i: number): readonly string[] {
  const step = def.inputs[i]!.step;
  switch (step.kind) {
    case 'key':
    case 'char':
      return ['key'];
    case 'compose':
      return ['composition'];
    case 'zoom':
      return ['zoom'];
    case 'text':
      // A text input during a composition commits it through composition events.
      return composingBefore(def, i) ? ['composition'] : ['text'];
  }
}

/**
 * Whether measured input `i` must reach the draft through an input event. A key that opens the
 * editor sets the first character itself, with no input event, and a key with no text has none.
 */
export function requiresAccepted(def: ResponseCase, i: number): boolean {
  const kind = def.inputs[i]!.step.kind;
  return (kind === 'char' || kind === 'text' || kind === 'compose') && editorOpenBefore(def, i);
}

/**
 * The held pair of `def`: the input whose callbacks wait, and the input that must start while
 * they wait. Null for a case with no hold. Throws on a pair that cannot overlap: a definition
 * error, never a measurement.
 */
export function heldPair(
  def: ResponseCase
): { readonly input: number; readonly until: number } | null {
  if (def.hold === null) return null;
  const { input, until } = def.hold;
  if (
    !Number.isInteger(input) ||
    !Number.isInteger(until) ||
    input < 0 ||
    until <= input ||
    until >= def.inputs.length
  )
    throw new RangeError(`${def.id}: a held pair outside the inputs`);
  return def.hold;
}

/**
 * Whether a traced callback is consistent: a callback that ran has an owner and ran after it was
 * scheduled, and a cancelled callback never ran.
 */
export function callbackValid(c: TracedCallback): boolean {
  if (!Number.isFinite(c.scheduledAt) || c.scheduledAt < 0) return false;
  if (c.ranAt === null) return c.ranAs === null;
  return !c.cancelled && c.ranAs !== null && Number.isFinite(c.ranAt) && c.ranAt >= c.scheduledAt;
}

/** The phases of each input, or the reason they cannot count. */
export function phasesOf(
  def: ResponseCase,
  actions: readonly TracedAction[],
  trace: Pick<TraceState, 'callbacks' | 'lost'>
): { readonly phases: readonly PagePhases[] | null; readonly gap: PhaseGap | null } {
  if (trace.lost > 0) return { phases: null, gap: 'lost-records' };
  if (actions.length !== def.inputs.length) return { phases: null, gap: 'unpaired-actions' };
  for (let i = 0; i < actions.length; i += 1) {
    if (!acceptedKinds(def, i).includes(actions[i]!.kind))
      return { phases: null, gap: 'unpaired-actions' };
    if (i > 0 && actions[i]!.eventAt < actions[i - 1]!.eventAt)
      return { phases: null, gap: 'unpaired-actions' };
  }
  const phases: PagePhases[] = [];
  for (let i = 0; i < actions.length; i += 1) {
    const a = actions[i]!;
    const settled = a.settledAt;
    if (settled === null || a.outstanding !== 0) return { phases: null, gap: 'phases-unsettled' };
    const times = [a.eventAt, a.handlerAt, settled, a.acceptedAt ?? a.handlerAt];
    if (!times.every((t) => Number.isFinite(t) && t >= 0))
      return { phases: null, gap: 'phases-invalid' };
    if (a.handlerAt < a.eventAt) return { phases: null, gap: 'phases-invalid' };
    if (requiresAccepted(def, i) && a.acceptedAt === null)
      return { phases: null, gap: 'phases-invalid' };
    if (a.acceptedAt !== null && a.acceptedAt < a.handlerAt)
      return { phases: null, gap: 'phases-invalid' };
    if (settled < Math.max(a.handlerAt, a.acceptedAt ?? 0))
      return { phases: null, gap: 'phases-invalid' };
    const own = trace.callbacks.filter((c) => c.cause === a.id);
    if (!own.every(callbackValid)) return { phases: null, gap: 'phases-invalid' };
    // Every callback of the action has run or was cancelled, and none ran after the settlement.
    if (
      own.some((c) => (c.ranAt === null && !c.cancelled) || (c.ranAt !== null && c.ranAt > settled))
    )
      return { phases: null, gap: 'phases-unsettled' };
    phases.push({
      queueMs: a.handlerAt - a.eventAt,
      acceptedMs: a.acceptedAt === null ? null : a.acceptedAt - a.eventAt,
      settledMs: settled - a.eventAt,
      callbacks: own.length,
    });
  }
  return { phases, gap: null };
}

const unavailable = (observed: boolean, heldCallbacks: number, gap: OverlapGap): OverlapResult => ({
  observed,
  heldCallbacks,
  attribution: 'unavailable',
  gap,
});

/**
 * The overlap of a held pair. Independent of the tracer's own charge: every callback that the
 * first action scheduled before the second action started must run charged to the first.
 */
export function overlapOf(
  first: TracedAction,
  second: TracedAction,
  trace: Pick<TraceState, 'callbacks' | 'lost' | 'heldNow'>
): OverlapResult {
  if (trace.lost > 0) return unavailable(false, 0, 'lost-records');
  const own: TracedCallback[] = trace.callbacks.filter(
    (c) => c.cause === first.id && c.scheduledAt < second.handlerAt
  );
  const held = own.filter((c) => c.held);
  const observed = (second.overlapping[String(first.id)] ?? 0) > 0;
  if (own.length === 0) return unavailable(observed, 0, 'no-deferred-work');
  if (!own.every(callbackValid)) return unavailable(observed, held.length, 'callbacks-invalid');
  // A held callback that was cancelled proves nothing: at least one must have run.
  if (held.length === 0 || held.every((c) => c.cancelled))
    return unavailable(observed, 0, 'no-held-work');
  if (trace.heldNow > 0 || held.some((c) => c.ranAt === null && !c.cancelled))
    return unavailable(observed, held.length, 'held-unclosed');
  if (held.some((c) => c.ranAt !== null && c.ranAt < second.handlerAt))
    return unavailable(observed, held.length, 'released-early');
  const lastRun = Math.max(...held.map((c) => c.ranAt ?? 0));
  if (first.settledAt === null || first.outstanding !== 0 || first.settledAt < lastRun)
    return unavailable(observed, held.length, 'unsettled');
  const misattributed = own.some((c) => c.ranAs !== null && c.ranAs !== first.id);
  return {
    observed,
    heldCallbacks: held.length,
    attribution: misattributed ? 'misattributed' : 'ok',
    gap: null,
  };
}
