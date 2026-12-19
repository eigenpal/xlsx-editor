// The cleanup of the response checks (change `workbook-action-performance`, diagnostics.md,
// "Evidence boundaries": verify disposal after failed setup, listener errors and cancellation,
// and release every owner even if another cleanup fails). Each owner registers its release when
// it starts. Release runs every registered step in reverse order, also after a step throws, and
// reports each failure. A release that hangs past its limit counts as a failure, and the next
// step still runs.
//
// No ECMA-376 subclause applies: this file releases processes, servers and folders.

/** One failed release, by the owner name that its registration gave. */
export interface ReleaseFailure {
  readonly owner: string;
  readonly reason: 'threw' | 'timed-out';
}

/** The time one release step may take before the next step runs. */
export const RELEASE_STEP_MS = 15_000;

export class Resources {
  readonly #steps: { owner: string; release: () => unknown }[] = [];
  readonly #recorded: ReleaseFailure[] = [];
  #released = false;
  /** The owners registered and not yet released. */
  get open(): readonly string[] {
    return this.#steps.map((s) => s.owner);
  }

  /** Registers the release of `owner`. Refused after `releaseAll`. */
  add(owner: string, release: () => unknown): void {
    if (this.#released) throw new Error(`release already ran; ${owner} would leak`);
    this.#steps.push({ owner, release });
  }

  /**
   * Records the failed release of an owner that was released early, before `releaseAll`: a page
   * closed after its run. `releaseAll` returns it with the other failures.
   */
  record(failure: ReleaseFailure): void {
    this.#recorded.push(failure);
  }

  /** Releases every owner, newest first. Never throws: it returns each failure. */
  async releaseAll(stepMs = RELEASE_STEP_MS): Promise<ReleaseFailure[]> {
    this.#released = true;
    const failures: ReleaseFailure[] = this.#recorded.splice(0);
    while (this.#steps.length > 0) {
      const step = this.#steps.pop()!;
      let timer: ReturnType<typeof setTimeout> | undefined;
      try {
        const outcome = await Promise.race([
          Promise.resolve()
            .then(step.release)
            .then(() => 'done' as const),
          new Promise<'timed-out'>(
            (resolve) => (timer = setTimeout(() => resolve('timed-out'), stepMs))
          ),
        ]);
        if (outcome === 'timed-out') failures.push({ owner: step.owner, reason: 'timed-out' });
      } catch {
        failures.push({ owner: step.owner, reason: 'threw' });
      } finally {
        clearTimeout(timer);
      }
    }
    return failures;
  }
}

/**
 * The bounded reasons that stop a run. An error message never carries tool output, a path or a
 * stack: those can hold private data.
 */
export const STOP_REASONS = [
  'build-failed',
  'serve-failed',
  'browser-launch-failed',
  'page-open-failed',
  'measure-failed',
  'evidence-write-failed',
  'reference-failed',
  'unexpected-error',
] as const;
export type StopReason = (typeof STOP_REASONS)[number];

/** A failed step, with its bounded reason. */
export class StepError extends Error {
  constructor(readonly reason: StopReason) {
    super(reason);
  }
}

/** Runs `work` and turns any failure into a `StepError` with `reason`. */
export async function step<T>(reason: StopReason, work: () => Promise<T> | T): Promise<T> {
  try {
    return await work();
  } catch (error) {
    // A nested scope that stopped keeps its own reason and its release failures.
    throw error instanceof StepError || error instanceof RunStopped ? error : new StepError(reason);
  }
}

/** The bounded reason of `error`. */
export const reasonOf = (error: unknown): StopReason =>
  error instanceof StepError || error instanceof RunStopped ? error.reason : 'unexpected-error';

/** A run that stopped, after every owner was released. */
export class RunStopped extends Error {
  constructor(
    readonly reason: StopReason,
    readonly failures: readonly ReleaseFailure[]
  ) {
    super(`${reason}; ${failures.length} release failures`);
  }
}

/**
 * Runs `work` with a new resource stack and releases every owner in all paths. A failure of
 * `work` becomes a `RunStopped` that keeps its reason and also counts the release failures, so a
 * cleanup failure never hides the first failure.
 */
export async function withResources<T>(
  work: (resources: Resources) => Promise<T>,
  stepMs = RELEASE_STEP_MS
): Promise<{ readonly value: T; readonly failures: readonly ReleaseFailure[] }> {
  const resources = new Resources();
  let value: T;
  try {
    value = await work(resources);
  } catch (error) {
    // A nested scope that stopped has released its own owners: its failures count here too.
    const inner = error instanceof RunStopped ? error.failures : [];
    const failures = await resources.releaseAll(stepMs);
    throw new RunStopped(reasonOf(error), [...inner, ...failures]);
  }
  return { value, failures: await resources.releaseAll(stepMs) };
}
