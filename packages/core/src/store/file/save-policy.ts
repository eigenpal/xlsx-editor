// The options of the save session, read once: the recovery and autosave policies, copied and
// checked when a session starts, and a destination, whose functions are taken when a request is
// made. A host that changes its objects later changes nothing that a session already took.
// It also holds the check of a work report (`saveWorkProblems`).

import type {
  AutosavePolicy,
  RecoveryPolicy,
  WorkbookDestination,
  WorkbookSaveWork,
} from './save-session.ts';

/** The most recovery copies of one session. @public */
export const MAX_RECOVERY_COPIES = 50;

/**
 * The most save requests of one session that wait with their pinned bytes, besides the running
 * save. A later request gives `save-busy`, so the session holds at most this many copies more.
 *
 * @public
 */
export const MAX_WAITING_SAVES = 4;

/** Separate the host's callback from the session. A host that retains its callback after
 * cancellation cannot keep the workbook alive, even if it throws on setup or cleanup. */
export function hostListener(
  subscribe: (run: () => void) => () => void,
  run: (() => void) | null
): () => void {
  const notify = () => run?.();
  try {
    const stop = subscribe(notify);
    return () => {
      run = null;
      stop?.();
    };
  } catch (error) {
    run = null;
    throw error;
  }
}

/** A positive safe integer. */
const isCount = (v: unknown): v is number =>
  typeof v === 'number' && Number.isSafeInteger(v) && v > 0;

/**
 * Throw a `TypeError` on a bad recovery or autosave policy. A host session checks its policies
 * with it before it changes anything. @internal
 */
export function checkSavePolicy(
  recovery: RecoveryPolicy | undefined,
  autosave: AutosavePolicy | undefined
): void {
  if (recovery && (!isCount(recovery.maxCopies) || recovery.maxCopies > MAX_RECOVERY_COPIES))
    throw new TypeError(`maxCopies is a whole number from 1 to ${MAX_RECOVERY_COPIES}`);
  if (recovery && !isCount(recovery.maxBytes))
    throw new TypeError('maxBytes is a positive whole number');
  if (
    recovery &&
    (recovery.store === null ||
      typeof recovery.store !== 'object' ||
      typeof recovery.store.put !== 'function' ||
      typeof recovery.store.list !== 'function' ||
      typeof recovery.store.get !== 'function' ||
      typeof recovery.store.remove !== 'function')
  )
    throw new TypeError('recovery needs a store with put, list, get, and remove');
  if (autosave && !recovery) throw new TypeError('autosave needs a recovery policy');
  if (autosave && autosave.mode !== 'recovery' && autosave.mode !== 'destination')
    throw new TypeError('autosave mode is recovery or destination');
  if (autosave && (!isCount(autosave.delayMs) || typeof autosave.schedule !== 'function'))
    throw new TypeError('autosave needs a positive delay and a schedule function');
}

/**
 * Call a host function and turn a synchronous throw into a rejection. The promise has a handler,
 * so a rejection that nobody awaits is never unhandled; its awaiter still sees it.
 */
export function guarded<T>(call: () => Promise<T>): Promise<T> {
  let p: Promise<T>;
  try {
    p = Promise.resolve(call());
  } catch (cause) {
    p = Promise.reject(cause);
  }
  p.catch(() => undefined);
  return p;
}

/**
 * Copy a recovery and an autosave policy, so that a later change of the host's objects changes
 * nothing, and check the copies. Throws a `TypeError` on a bad policy. @internal
 */
export function copySavePolicy(
  recovery: RecoveryPolicy | undefined,
  autosave: AutosavePolicy | undefined
): { readonly recovery?: RecoveryPolicy; readonly autosave?: AutosavePolicy } {
  const r = recovery
    ? { store: recovery.store, maxCopies: recovery.maxCopies, maxBytes: recovery.maxBytes }
    : undefined;
  const a = autosave
    ? { mode: autosave.mode, delayMs: autosave.delayMs, schedule: autosave.schedule }
    : undefined;
  checkSavePolicy(r, a);
  return { ...(r ? { recovery: r } : {}), ...(a ? { autosave: a } : {}) };
}

/**
 * The functions of a destination, taken now and called on the object that was given. Null when
 * the value has no `version` and `write` functions. @internal
 */
export function destinationOf(given: unknown): WorkbookDestination | null {
  if (given === null || typeof given !== 'object') return null;
  const { version, write } = given as Partial<WorkbookDestination>;
  if (typeof version !== 'function' || typeof write !== 'function') return null;
  return {
    version: () => version.call(given),
    write: (bytes, expected) => write.call(given, bytes, expected),
  };
}

/**
 * The problems that a work report shows for a session with no running save: a staged buffer
 * that the session still holds, or a write of bytes that were not read again. Empty when the
 * work is as expected. The buffers of recovery copies that run (`recoveryHandles`, bounded by
 * `MAX_WAITING_SAVES`) are no problem: they belong to no save. @internal
 */
export function saveWorkProblems(work: WorkbookSaveWork, saving: boolean): string[] {
  const problems: string[] = [];
  if (!saving && work.openHandles > work.recoveryHandles) problems.push('abandoned-save-buffer');
  if (work.recoveryHandles > MAX_WAITING_SAVES) problems.push('unbounded-recovery');
  if (work.writes > 0 && work.validatedParts === 0) problems.push('unvalidated-write');
  if (work.writes > work.staged) problems.push('write-without-stage');
  return problems;
}
