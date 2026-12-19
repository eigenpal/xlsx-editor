// The response observer of one case run (change `workbook-action-performance`, diagnostics.md,
// "Check visible work and the next input"). It runs outside the page:
// 1. It sends the setup inputs and waits for them, untimed.
// 2. It schedules each measured input on its own clock: at a fixed time, or as soon as it has
//    judged the first correct frame of an earlier input. It never waits for an acknowledgement
//    before it sends the next input, so a busy page shows as queue time.
// 3. It judges every frame that arrives after the first dispatch against the expected view of the
//    newest input and the input before it. Only a frame that matches a fresh view is correct.
// 4. In the instrumented profile, it holds the deferred callbacks of one input until a later
//    input of the case (`heldPair`) has started and painted, then releases them and checks that
//    the newer state stays painted and that each released callback stays charged to its own input.
// 5. It reads the final DOM state as a separate check. A state check never makes a case pass.
//
// The run keeps verdicts and times, never the frames, so its memory stays bounded. It keeps the
// PNG of at most one frame for each input, for local evidence.
//
// No ECMA-376 subclause applies: this file observes the browser.

import type { ResponseCase, ViewSpec } from './cases.ts';
import { decodePng } from './pixels.ts';
import { draftValue, shownMatches } from './reference.ts';
import {
  FrameStream,
  goTo,
  readFacts,
  send,
  sendAndSettle,
  type RawFrame,
  type Session,
} from './session.ts';
import { analyzeInputs, type FrameTimes, type InputResult, type InputTimes } from './timeline.ts';
import type { TraceState } from './page.ts';
import {
  heldPair,
  overlapOf,
  phasesOf,
  type OverlapResult,
  type PagePhases,
  type PhaseGap,
} from './phases.ts';

export { overlapOf };
import { judgeFrame, type ExpectedView, type FrameVerdict } from './verdict.ts';

/** The most frames that one case run judges. Past it, the run is incomplete. */
export const MAX_FRAMES = 600;

/** The time an input may wait for the earlier frame that it is scheduled after. */
const WAIT_FRAME_MS = 3000;

/** The time after the last input for its first correct frame and later frames. */
const FINAL_MS = 3000;

/** The quiet time after the last correct frame: covers one caret blink. */
const SETTLE_MS = 700;

/** The quiet time after the setup, so its deferred work ends before the first input. */
const SETUP_QUIET_MS = 700;

/** The result of one case run. */
export interface CaseRun {
  readonly inputs: readonly InputResult[];
  /** The final DOM state matches the last input's view: a separate check, never a pass alone. */
  readonly state: 'match' | 'mismatch';
  readonly framesJudged: number;
  readonly framesLost: number;
  /** The longest time from a frame's receipt to its verdict: the observer's own delay. */
  readonly observerLagMs: number;
  /** The page phases of each input in the instrumented profile, or null. */
  readonly phases: readonly PagePhases[] | null;
  /** Why the instrumented phases cannot count, or null. Always null in production. */
  readonly phaseGap: PhaseGap | null;
  readonly overlap: OverlapResult | null;
  readonly pageErrors: number;
  /** The PNG of the first correct frame, or of the last frame, of each input. */
  readonly evidence: readonly (Uint8Array | null)[];
}

const sleep = (ms: number) => new Promise<void>((resolve) => setTimeout(resolve, Math.max(0, ms)));

/** Whether the DOM state after the run matches `spec`. */
async function stateMatches(session: Session, spec: ViewSpec): Promise<boolean> {
  const facts = await readFacts(session);
  if (spec.kind === 'grid')
    return facts.editor === null && facts.nameValue === spec.active && facts.gridFocused;
  const { value, caret } = draftValue(spec);
  const [from, to] = spec.select ?? [caret, caret];
  return (
    facts.editor !== null &&
    facts.nameValue === spec.cell &&
    facts.editor.value === value &&
    facts.editor.selection[0] === from &&
    facts.editor.selection[1] === to
  );
}

const traceState = (session: Session): Promise<TraceState | null> =>
  session.page.evaluate(() => {
    const t = (window as unknown as { __responseTrace?: { state(): unknown } }).__responseTrace;
    return t ? (t.state() as TraceState) : null;
  });

const traceCall = (session: Session, call: 'hold' | 'release'): Promise<number> =>
  session.page.evaluate((c) => {
    const t = (window as unknown as { __responseTrace: Record<string, () => number> })
      .__responseTrace;
    return t[c]!();
  }, call);

/** Runs `def` once on `session`. `views` holds the fresh view of each measured input. */
export async function runCase(
  session: Session,
  def: ResponseCase,
  views: readonly ExpectedView[],
  options: { readonly instrumented: boolean; readonly limitMs: number }
): Promise<CaseRun> {
  const pointer = await goTo(session, def.goTo);
  for (const step of def.setup) await sendAndSettle(session, step, pointer);
  await sleep(SETUP_QUIET_MS);
  const before = options.instrumented ? await traceState(session) : null;
  const baseAction = before?.actions.length ?? 0;
  const pair = heldPair(def);
  const holding = options.instrumented && pair !== null;
  let holdArmFailed = false;
  if (holding && pair.input === 0)
    await traceCall(session, 'hold').catch(() => void (holdArmFailed = true));

  const stream = new FrameStream(session);
  await stream.start();
  // Let frames of the setup drain before the clock starts.
  await sleep(100);

  const inputs: { scheduledAt: number; dispatchedAt: number | null; ackedAt: number | null }[] = [];
  const frames: FrameTimes[] = [];
  const firstCorrect: (number | null)[] = views.map(() => null);
  const evidence: (Uint8Array | null)[] = views.map(() => null);
  const waiters: ((index: number) => void)[] = [];
  let latestDispatched = -1;
  let lost = 0;
  let lag = 0;
  const queue: RawFrame[] = [];
  let processing = false;

  const judge = async () => {
    if (processing) return;
    processing = true;
    try {
      while (queue.length > 0) {
        const raw = queue.shift()!;
        if (frames.length >= MAX_FRAMES) {
          lost += 1;
          continue;
        }
        const image = decodePng(raw.png);
        const verdicts = new Map<number, FrameVerdict>();
        const newest = latestDispatched;
        for (let i = Math.max(0, newest - 1); i <= newest; i += 1) {
          const v = judgeFrame(image, views[i]!);
          verdicts.set(i, v);
          if (
            v.correct &&
            firstCorrect[i] === null &&
            raw.receivedAt > (inputs[i]?.dispatchedAt ?? Infinity)
          ) {
            firstCorrect[i] = raw.receivedAt;
            evidence[i] = raw.png;
            for (const w of waiters.splice(0)) w(i);
          } else if (firstCorrect[i] === null && i === newest) evidence[i] = raw.png;
        }
        frames.push({ receivedAt: raw.receivedAt, verdicts });
        lag = Math.max(lag, performance.now() - raw.receivedAt);
        // Yield, so the next frame's receipt time is read when it arrives.
        await new Promise<void>((resolve) => setImmediate(resolve));
      }
    } finally {
      processing = false;
    }
  };
  stream.listen((frame) => {
    if (latestDispatched < 0) return;
    queue.push(frame);
    void judge();
  });

  const waitCorrect = (index: number, ms: number) =>
    new Promise<boolean>((resolve) => {
      if (firstCorrect[index] !== null) return resolve(true);
      const timer = setTimeout(() => resolve(false), ms);
      const check = () => {
        if (firstCorrect[index] !== null) {
          clearTimeout(timer);
          resolve(true);
        } else waiters.push(check);
      };
      waiters.push(check);
    });

  const t0 = performance.now();
  const acks: Promise<void>[] = [];
  let released = false;
  let releasing: Promise<void> | null = null;
  // A failed hold or release leaves the pair unproven: never a silent pass.
  let holdFailed = holdArmFailed;
  const release = async () => {
    released = true;
    const count = await traceCall(session, 'release').catch(() => null);
    if (count === null) holdFailed = true;
  };
  for (let i = 0; i < def.inputs.length; i += 1) {
    const { schedule, step } = def.inputs[i]!;
    let scheduledAt: number;
    if ('at' in schedule) scheduledAt = t0 + schedule.at;
    else {
      const seen = await waitCorrect(schedule.afterFrameOf, WAIT_FRAME_MS);
      if (!seen) {
        // The earlier input never painted correctly: this input has no defined arrival.
        for (let j = i; j < def.inputs.length; j += 1)
          inputs.push({ scheduledAt: performance.now(), dispatchedAt: null, ackedAt: null });
        break;
      }
      scheduledAt = performance.now() + schedule.delayMs;
    }
    await sleep(scheduledAt - performance.now());
    if (holding && pair.input === i && i > 0)
      await traceCall(session, 'hold').catch(() => void (holdFailed = true));
    const record: (typeof inputs)[number] = { scheduledAt, dispatchedAt: null, ackedAt: null };
    inputs.push(record);
    latestDispatched = i;
    const sent = send(session, step, pointer);
    record.dispatchedAt = sent.dispatchedAt;
    acks.push(sent.acked.then((at) => void (record.ackedAt = at)));
    // Release the held callbacks after the later input of the pair has painted.
    if (holding && pair.until === i && !released) {
      releasing = waitCorrect(i, WAIT_FRAME_MS).then(() => release());
    }
  }
  const last = def.inputs.length - 1;
  await Promise.all(acks);
  if (inputs[last]?.dispatchedAt != null) await waitCorrect(last, FINAL_MS);
  if (releasing) await releasing;
  if (holding && !released) await release();
  await sleep(SETTLE_MS);
  await stream.stop();
  while (processing || queue.length > 0) await sleep(10);

  const results = analyzeInputs(inputs as InputTimes[], frames, options.limitMs);
  const finalSpec = def.inputs[last]!.expect;
  let state: 'match' | 'mismatch' = (await stateMatches(session, finalSpec)) ? 'match' : 'mismatch';

  let phases: readonly PagePhases[] | null = null;
  let phaseGap: PhaseGap | null = null;
  let overlap: OverlapResult | null = null;
  if (options.instrumented) {
    const trace = await traceState(session);
    if (!trace) phaseGap = 'unpaired-actions';
    else {
      const actions = trace.actions.slice(baseAction);
      ({ phases, gap: phaseGap } = phasesOf(def, actions, trace));
      if (pair !== null)
        overlap = holdFailed
          ? { observed: false, heldCallbacks: 0, attribution: 'unavailable', gap: 'held-unclosed' }
          : phaseGap === null
            ? overlapOf(actions[pair.input]!, actions[pair.until]!, trace)
            : {
                observed: false,
                heldCallbacks: 0,
                attribution: 'unavailable',
                gap: phaseGap === 'lost-records' ? 'lost-records' : 'unpaired-actions',
              };
    }
  }
  // The committed cells show their formatted text. This moves the active cell with the name box,
  // so it runs after the state check and after the trace read: its keys are no measured input.
  if (
    state === 'match' &&
    finalSpec.kind === 'grid' &&
    !(await shownMatches(session, finalSpec.cells))
  )
    state = 'mismatch';
  return {
    inputs: results,
    state,
    framesJudged: frames.length,
    framesLost: lost,
    observerLagMs: lag,
    phases,
    phaseGap,
    overlap,
    pageErrors: session.errors(),
    evidence,
  };
}
