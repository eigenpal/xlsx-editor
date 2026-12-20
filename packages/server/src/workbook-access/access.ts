/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The trusted host facade for workbook read sessions: open, read and close (task 2.2).
 *
 * The host chooses the grant token, tenant, principal, document and the explicit upload. The
 * facade checks them with the real authority gate (`createHostAuthority`):
 *
 * - admission: `gate.admit` for `workbook.read` on the document, and the grant's tenant,
 *   principal and document must equal the host's choice (open) or the session owner (read);
 * - staging: before and after each upload pull;
 * - execution: before each backend call;
 * - publication and delivery: after each backend await, before any data leaves the facade.
 *
 * After each await and each host callback it also checks that the session is still in the same
 * phase, that the facade is not disposed, and that the backend reports the epoch and revision of
 * the open. A refused page goes to `backend.discard`.
 *
 * Every open and read is recorded before any backend call or host callback, so a close or a
 * dispose from inside that call waits for it. The decision, the in-flight slot and the backend
 * session are released on every exit, and no exit rejects: a fault is a typed refusal.
 *
 * One facade owns one backend, so the backend keys of the facade are unique for that backend.
 * The only module state is a weak set of owned backends: identity only, no document or session
 * state.
 *
 * An editable facade (`createWorkbookEditAccess`, task 2.3) also writes (`writes.ts`). Its open
 * needs `workbook.edit` and `workbook.read`, its handle generation is the writer generation of the
 * backend open, and a read is refused while a write of its session is queued or uncertain. A
 * read-only facade is unchanged.
 */

import type { DocumentId } from '../authority/identity.ts';
import type { AccessDecision } from '../authority/records.ts';
import type { AuthorityStage, DocumentOperation } from '../authority/types.ts';
import { CLOSED, nextTurn, readReply, tracker, writerGeneration } from './checks.ts';
import type {
  DisposeReport,
  WorkbookEditAccess,
  WorkbookEditAccessOptions,
  WorkbookReadAccess,
  WorkbookReadAccessOptions,
  WorkbookSaveAccess,
  WorkbookSaveAccessOptions,
} from './access-types.ts';
import {
  emptyAccessCounters,
  emptyEditCounters,
  emptySaveCounters,
  resolveAccessLimits,
  resolveEditLimits,
  resolveSaveLimits,
  type WorkbookAccessCounters,
  type WorkbookEditLimits,
  type WorkbookSaveLimits,
} from './limits.ts';
import { Ordinals, OwnerTable, type OwnerKey } from './ordinals.ts';
import { guardUpload, type UploadRefusal } from './upload.ts';
import { createSavePath, type SaveSession } from './saves.ts';
import { createCalculationPath } from './calculations.ts';
import { ReadSlots } from './read-slots.ts';
import { WRITE_OPERATIONS, createWritePath, type Grant } from './writes.ts';
import type {
  AccessFailure,
  AccessResult,
  BackendKey,
  DeliveredPage,
  OpenReadInput,
  OpenedSession,
  ReadSessionHandle,
  WorkbookEditBackend,
  WorkbookSaveBackend,
} from './types.ts';

export type * from './access-types.ts';

/**
 * `close-failed`: the backend refused the close handoff. The session keeps its document lock and
 * its slot until a later close or dispose succeeds, or until the backend confirms the release.
 */
type Phase = 'opening' | 'open' | 'closing' | 'close-failed' | 'closed';

/**
 * One close attempt. It never rejects. It gives `true` when the session is gone, and `false` when
 * the backend refused the handoff.
 */
type CloseAttempt = Promise<boolean>;

interface SessionState extends SaveSession {
  readonly id: string;
  phase: Phase;
  epoch: number;
  /** Set when the handle is issued. */
  generation: string;
  backendStarted: boolean;
  backendClosed: boolean;
  /** The close attempt in flight, or `null`. */
  attempt: CloseAttempt | null;
  /**
   * The backend released the session on its own (expiry or loss), before a facade close reached
   * it. Seen by a sweep or by the check before a close.
   */
  released: boolean;
  /** The host got the handle. A session without one can be closed only by the facade. */
  issued: boolean;
}

/** Backends that have a facade. Weak identity only: no document or session state. */
const ownedBackends = new WeakSet<object>();

/** The longest generation text that the facade accepts from the host source. */
const MAX_GENERATION_TEXT = 128;

const READ_OPERATIONS: readonly DocumentOperation[] = Object.freeze(['workbook.read']);

interface ParsedOpen {
  readonly token: string;
  readonly tenant: string;
  readonly principal: string;
  readonly document: DocumentId;
  readonly declaredBytes: number;
  readonly chunks: AsyncIterable<Uint8Array>;
}

/**
 * Copies the host input before the first await. Each field is read exactly once, so an accessor
 * that changes its value cannot give one value to a check and another to a later use.
 */
function parseOpen(input: unknown): ParsedOpen | null {
  if (typeof input !== 'object' || input === null) return null;
  const { token, tenant, principal, document, upload } = input as Partial<
    Record<keyof OpenReadInput, unknown>
  >;
  if (
    typeof token !== 'string' ||
    typeof tenant !== 'string' ||
    typeof principal !== 'string' ||
    typeof document !== 'string' ||
    typeof upload !== 'object' ||
    upload === null
  ) {
    return null;
  }
  const { declaredBytes, chunks } = upload as Partial<Record<'declaredBytes' | 'chunks', unknown>>;
  if (
    typeof declaredBytes !== 'number' ||
    !Number.isSafeInteger(declaredBytes) ||
    declaredBytes < 0
  ) {
    return null;
  }
  if (typeof chunks !== 'object' || chunks === null) return null;
  const iterate: unknown = (chunks as Partial<AsyncIterable<Uint8Array>>)[Symbol.asyncIterator];
  if (typeof iterate !== 'function') return null;
  // The factory that passed the check is the one the upload calls.
  const source: AsyncIterable<Uint8Array> = Object.freeze({
    [Symbol.asyncIterator]: (): AsyncIterator<Uint8Array> =>
      // Through the intrinsic, so a host `call` property on the factory changes nothing.
      Reflect.apply(iterate as () => unknown, chunks, []) as AsyncIterator<Uint8Array>,
  });
  return Object.freeze({
    token,
    tenant,
    principal,
    document: document as DocumentId,
    declaredBytes,
    chunks: source,
  });
}

export { createReadOnlyAccess as createWorkbookReadAccess };

function createReadOnlyAccess<Summary, Request, Page>(
  options: WorkbookReadAccessOptions<Summary, Request, Page>
): WorkbookReadAccess<Summary, Page> {
  const { write: _write, ...access } = createWorkbookReadAccess<Summary, Request, Page, never>(
    options,
    null
  );
  return Object.freeze(access);
}

/** The editable facade with saves, for the supervised attachment (`supervised-edits.ts`). */
export function createWorkbookSaveAccess<Summary, Request, Page, Answer>(
  options: WorkbookSaveAccessOptions<Summary, Request, Page, Answer>
): WorkbookSaveAccess<Summary, Page, Answer> {
  const editLimits = resolveEditLimits(options.editLimits);
  const saveLimits = resolveSaveLimits(options.saveLimits);
  if (typeof options.backend?.write !== 'function' || typeof options.backend.save !== 'function') {
    throw new TypeError('A workbook save backend needs a write and a save method.');
  }
  const access = createWorkbookReadAccess(options, editLimits, saveLimits);
  if (access.save === undefined) throw new TypeError('A workbook save backend is required.');
  return access as WorkbookSaveAccess<Summary, Page, Answer>;
}

export function createWorkbookEditAccess<Summary, Request, Page, Answer>(
  options: WorkbookEditAccessOptions<Summary, Request, Page, Answer>
): WorkbookEditAccess<Summary, Page, Answer> {
  const editLimits = resolveEditLimits(options.editLimits);
  if (typeof options.backend?.write !== 'function') {
    throw new TypeError('A workbook edit backend needs a write method.');
  }
  return createWorkbookReadAccess(options, editLimits);
}

/**
 * Both host adapters use the same read session. Only the editable adapter supplies write limits,
 * and only the supervised editable adapter supplies save limits.
 */
function createWorkbookReadAccess<Summary, Request, Page, Answer>(
  options: WorkbookReadAccessOptions<Summary, Request, Page>,
  editLimits: WorkbookEditLimits | null,
  saveLimits: WorkbookSaveLimits | null = null
): WorkbookEditAccess<Summary, Page, Answer> &
  Partial<Pick<WorkbookSaveAccess<Summary, Page, Answer>, 'save' | 'calculate'>> {
  const { backend } = options;
  const gate = options.host.gate;
  const limits = resolveAccessLimits(options.limits);
  if (typeof backend !== 'object' || backend === null) {
    throw new TypeError('A workbook read backend is required.');
  }
  const editable = editLimits !== null;
  if (ownedBackends.has(backend)) {
    throw new TypeError('This backend already has a read access facade. A backend has one owner.');
  }
  // Never removed, also after dispose: a new facade on the same backend could reuse its keys.
  ownedBackends.add(backend);
  const random = options.random ?? (() => globalThis.crypto.randomUUID());
  const counters = emptyAccessCounters();
  const sessions = new Map<string, SessionState>();
  const byDocument = new Map<DocumentId, SessionState>();
  const handles = new WeakMap<ReadSessionHandle, SessionState>();
  // Separate counters: session numbers stay dense for the backend, owner numbers are their own.
  const sessionOrdinals = new Ordinals();
  /**
   * A backend check (`isReleased`, `ownerForgotten`, or the getter of either) is running. A sweep
   * from inside it does nothing, so a host callback cannot remove sessions under its caller or
   * start more backend checks.
   */
  let inBackendCheck = false;
  /** Runs a backend check. A throw gives `fallback`. */
  const contained = <T>(fallback: T, run: () => T): T => {
    const outer = inBackendCheck;
    inBackendCheck = true;
    try {
      return run();
    } catch {
      return fallback;
    } finally {
      inBackendCheck = outer;
    }
  };
  /** An owner check is running. An open from inside it is refused before any record changes. */
  let checkingOwner = false;
  /** Only a synchronous confirmation lets this facade forget the owner. */
  const ownerForgotten = (owner: OwnerKey): boolean => {
    checkingOwner = true;
    try {
      return contained(false, () => {
        const check: unknown = backend.ownerForgotten;
        if (typeof check !== 'function') return false;
        return Reflect.apply(check, backend, [Object.freeze({ ...owner })]) === true;
      });
    } finally {
      checkingOwner = false;
    }
  };
  const owners = new OwnerTable(
    {
      tenants: limits.maxOwnerTenants,
      documents: limits.maxOwnerDocuments,
      documentsPerTenant: limits.maxOwnerDocumentsPerTenant,
    },
    new Ordinals(),
    ownerForgotten
  );
  // The `maxReadsTotal` slots that reads and calculations share (`read-slots.ts`).
  const slots = new ReadSlots(limits.maxReadsTotal);
  let disposed = false;

  const refused = <T>(failure: AccessFailure, stage: AuthorityStage): AccessResult<T> => {
    counters.refusals[failure] += 1;
    return { ok: false, failure, stage };
  };

  /**
   * One stage check of each decision against the live grant, in order. A throwing gate or host
   * callback is `host-failed`.
   */
  const confirm = (grant: Grant, stage: AuthorityStage): UploadRefusal | null => {
    for (const decision of grant) {
      counters.stageChecks[stage] += 1;
      try {
        const result = gate.confirm(decision, stage);
        if (!result.ok) return { failure: result.refusal.code, stage };
      } catch {
        return { failure: 'host-failed', stage };
      }
    }
    return null;
  };

  const release = (grant: Grant): void => {
    for (const decision of grant) {
      try {
        gate.release(decision);
      } catch {
        // The decision is no longer used either way.
      }
    }
  };

  /**
   * Admission of each operation under one token. A throwing gate or host callback is
   * `host-failed`, never a rejection. On a refusal the earlier decisions are released.
   */
  const admit = (
    token: string,
    document: DocumentId,
    operations: readonly DocumentOperation[]
  ): Grant | UploadRefusal => {
    const grant: AccessDecision[] = [];
    for (const operation of operations) {
      counters.stageChecks.admission += 1;
      let refusal: UploadRefusal;
      try {
        const result = gate.admit(token, { document, operation });
        if (result.ok) {
          grant.push(result.value);
          continue;
        }
        refusal = { failure: result.refusal.code, stage: result.refusal.stage };
      } catch {
        refusal = { failure: 'host-failed', stage: 'admission' };
      }
      release(grant);
      return refusal;
    }
    return Object.freeze(grant);
  };

  /** One token gives one grant record, so every decision of a call has the same owner. */
  const ownerMismatch = (
    grant: Grant,
    owner: { tenant: string; principal: string; document: DocumentId }
  ): AccessFailure | null => {
    const decision = grant[0]!;
    if (decision.tenant !== owner.tenant) return 'tenant-mismatch';
    if (decision.principal !== owner.principal) return 'wrong-principal';
    if (decision.document !== owner.document) return 'document-mismatch';
    return null;
  };

  const live = (state: SessionState, phase: Phase): boolean => state.phase === phase && !disposed;

  /**
   * A stage check, with the session liveness before and after it: the gate runs host callbacks,
   * such as the clock, and a close or dispose inside them must be seen before any further work.
   */
  const checkpoint = (
    state: SessionState,
    decision: Grant,
    stage: AuthorityStage,
    phase: Phase
  ): UploadRefusal | null => {
    if (!live(state, phase)) return { failure: 'session-closed', stage };
    const denied = confirm(decision, stage);
    if (denied !== null) return denied;
    return live(state, phase) ? null : { failure: 'session-closed', stage };
  };

  /**
   * Whether the backend definitively released the session of `key`. A trusted synchronous
   * callback; a throw or any other answer than `true` is "not released".
   */
  const releasedByBackend = (key: BackendKey): boolean => {
    const check = releaseCheck();
    return check !== null && askReleased(check, key);
  };

  /**
   * Reads `backend.isReleased` once. The property read is a backend check too: a throwing getter,
   * or a value that is not a function, means "no release check".
   */
  const releaseCheck = (): ((key: BackendKey) => unknown) | null =>
    contained(null, () => {
      const check: unknown = backend.isReleased;
      return typeof check === 'function' ? (check as (key: BackendKey) => unknown) : null;
    });

  /** Calls the release check that `releaseCheck` read. Only an answer of `true` is a release. */
  const askReleased = (check: (key: BackendKey) => unknown, key: BackendKey): boolean =>
    contained(false, () => Reflect.apply(check, backend, [key]) === true);

  /**
   * Closes the backend session. Gives `true` when
   * the backend session is gone: closed now, closed before, never started, or released by the
   * backend. Gives `false` when the backend refused the handoff and still holds it.
   */
  const closeBackend = async (state: SessionState): Promise<boolean> => {
    if (!state.backendStarted || state.backendClosed) return true;
    if (releasedByBackend(state.key)) {
      // Released before this close reached it: the same outcome as a sweep.
      state.released = true;
      state.backendClosed = true;
      counters.releasesConfirmed += 1;
      return true;
    }
    counters.backendCloses += 1;
    let closing: Promise<unknown>;
    try {
      closing = Promise.resolve(backend.close(state.key));
    } catch (error) {
      closing = Promise.reject(error);
    }
    try {
      await closing;
      state.backendClosed = true;
      return true;
    } catch {
      counters.backendCloseFailures += 1;
      // A refused handoff still frees the session when the backend confirms the release.
      if (!releasedByBackend(state.key)) return false;
      state.backendClosed = true;
      counters.releasesConfirmed += 1;
      return true;
    }
  };

  const remove = (state: SessionState): void => {
    if (state.phase === 'closed') return;
    state.phase = 'closed';
    if (sessions.get(state.id) === state) sessions.delete(state.id);
    if (byDocument.get(state.document) === state) byDocument.delete(state.document);
    // The owner keeps its ordinals: the backend may still remember its budgets.
    owners.release(state.tenant, state.document);
  };

  /**
   * Starts one close attempt, or gives the one in flight. The attempt is published before the
   * abort, so a dispose from an abort listener joins it. It waits for the open and the reads, then
   * closes the backend session. On success it removes every record. On a refused handoff the
   * session stays as `close-failed`, with its document lock and slot, until a later attempt.
   */
  const teardown = (state: SessionState): CloseAttempt => {
    if (state.attempt !== null) return state.attempt;
    if (state.phase === 'closed') return CLOSED;
    if (state.phase === 'close-failed') counters.closeRetries += 1;
    state.phase = 'closing';
    let finish!: (gone: boolean) => void;
    const attempt: CloseAttempt = new Promise<boolean>((settle) => {
      finish = settle;
    });
    state.attempt = attempt;
    try {
      state.controller.abort();
    } catch {
      // A listener fault. The session closes either way.
    }
    void (async () => {
      let gone = false;
      try {
        await Promise.allSettled([...state.work]);
        gone = await closeBackend(state);
      } finally {
        state.attempt = null;
        if (gone) remove(state);
        else state.phase = 'close-failed';
        finish(gone);
      }
    })();
    return attempt;
  };

  let sweeping = false;
  /**
   * Removes the sessions that the backend released on its own, such as an expired or lost
   * session, so they no longer hold a document lock or a slot. It checks at most `maxSessions`
   * sessions. It skips a session with an open, a read or a close underway, and acts on an answer
   * only when the session did not change during the callback. A sweep from inside the callback,
   * or from inside the getter of `isReleased`, does nothing. It reads the getter once.
   */
  const sweep = (): void => {
    if (sweeping || inBackendCheck) return;
    sweeping = true;
    try {
      const check = releaseCheck();
      if (check === null) return;
      for (const state of [...sessions.values()]) {
        const phase = state.phase;
        if (phase !== 'open' && phase !== 'close-failed') continue;
        if (state.work.size > 0 || state.attempt !== null || !state.backendStarted) continue;
        if (!askReleased(check, state.key)) continue;
        if (state.phase !== phase || state.work.size > 0 || state.attempt !== null) continue;
        state.released = true;
        state.backendClosed = true;
        counters.releasesConfirmed += 1;
        try {
          state.controller.abort();
        } catch {
          // No work is underway. The session is gone either way.
        }
        remove(state);
      }
    } finally {
      sweeping = false;
    }
  };

  /**
   * A session whose open failed and whose cleanup handoff the backend refused. The host never got
   * its handle, so only the facade can retry its close.
   */
  const unissued = (state: SessionState | undefined): state is SessionState =>
    // A `close-failed` session has no attempt in flight: a retry moves it to `closing`.
    state !== undefined && !state.issued && state.phase === 'close-failed';

  // Session ordinals increase in insertion order. Rotate unrelated retries so one
  // backend refusal cannot hide a released slot. A direct retry keeps priority.
  let lastCapacityRetry = 0;
  const unissuedFor = ({ tenant, document }: ParsedOpen): SessionState | undefined => {
    const holder = byDocument.get(document);
    if (holder !== undefined) return unissued(holder) ? holder : undefined;
    const scope = owners.cleanupScope(tenant, document);
    if (scope === null && sessions.size < limits.maxSessions) return undefined;
    let first: SessionState | undefined;
    for (const state of sessions.values()) {
      if (!unissued(state) || (scope === 'tenant' && state.tenant !== tenant)) continue;
      if (state.key.session > lastCapacityRetry) return state;
      first ??= state;
    }
    return first;
  };

  /** The refusal for an open of `document` that no cleanup retry can lift, or `null`. */
  const holdsBack = (parsed: ParsedOpen): AccessFailure | null => {
    const { document } = parsed;
    if (unissuedFor(parsed) !== undefined) return null;
    if (sessions.size >= limits.maxSessions) return 'limit-exceeded';
    if (byDocument.has(document)) return 'document-busy';
    return null;
  };

  const discard = (page: Page): void => {
    counters.pagesDiscarded += 1;
    try {
      backend.discard?.(page);
    } catch {
      // The page is dropped either way. A throwing discard changes no outcome.
    }
  };

  const lookup = (handle: unknown): SessionState | AccessFailure => {
    const state =
      typeof handle === 'object' && handle !== null
        ? handles.get(handle as ReadSessionHandle)
        : undefined;
    if (state === undefined) return 'unknown-session';
    if (state.released) return 'session-released';
    if (!live(state, 'open')) return 'session-closed';
    return state;
  };

  /** A generation for a new handle, or `null` if the host source fails. */
  const generation = (state: SessionState): string | null => {
    try {
      const text: unknown = random();
      if (typeof text !== 'string' || text.length === 0 || text.length > MAX_GENERATION_TEXT) {
        return null;
      }
      return `gen_${state.key.session.toString(36)}_${text}`;
    } catch {
      return null;
    }
  };

  async function openSession(
    parsed: ParsedOpen,
    decision: Grant,
    state: SessionState
  ): Promise<AccessResult<OpenedSession<Summary>>> {
    const guarded = guardUpload(
      parsed.chunks,
      parsed.declaredBytes,
      limits.maxUploadChunkBytes,
      () => checkpoint(state, decision, 'staging', 'opening'),
      (bytes) => {
        counters.uploadChunks += 1;
        counters.uploadBytes += bytes;
      },
      state.controller.signal
    );
    // The backend calls this right before each step of execution work, such as a launch or a
    // retry after a recovery. It is valid only while the backend open runs. The first refusal
    // wins: after an upload stop it records nothing, and after its own refusal it checks no more.
    let inFlight = true;
    let executionRefusal: UploadRefusal | null = null;
    const checkExecution = (): boolean => {
      if (!inFlight || executionRefusal !== null || guarded.refusal() !== null) return false;
      executionRefusal = checkpoint(state, decision, 'execution', 'opening');
      return executionRefusal === null;
    };
    let reply: unknown;
    try {
      const execution = checkpoint(state, decision, 'execution', 'opening');
      if (execution !== null) return refused(execution.failure, execution.stage);
      state.backendStarted = true;
      counters.backendOpens += 1;
      try {
        reply = await backend.open(
          state.key,
          guarded.upload,
          state.controller.signal,
          checkExecution
        );
      } catch {
        reply = undefined;
      } finally {
        inFlight = false;
      }
    } finally {
      guarded.finish();
    }
    const stopped = (executionRefusal as UploadRefusal | null) ?? guarded.refusal();
    if (stopped !== null) return refused(stopped.failure, stopped.stage);
    if (!live(state, 'opening')) return refused('session-closed', 'publication');
    const result = readReply<Summary>(reply, 'summary');
    if (!result.ok) return refused(result.failure, 'execution');
    // A backend that reports success before the end of the upload opened something else.
    if (!guarded.complete()) return refused('upload-incomplete', 'staging');
    // An editable handle carries the writer generation exactly. A read-only one is new text from
    // the host source, which runs before the final checks, so a close from inside it is seen.
    const text = editable ? writerGeneration(reply) : generation(state);
    if (text === null) return refused(editable ? 'backend-failed' : 'host-failed', 'publication');
    // Each checkpoint also sees a close from inside the generation source or the gate.
    for (const stage of ['publication', 'delivery'] as const) {
      const denied = checkpoint(state, decision, stage, 'opening');
      if (denied !== null) return refused(denied.failure, denied.stage);
    }
    state.epoch = result.epoch;
    state.revision = result.revision;
    state.generation = text;
    state.phase = 'open';
    const handle: ReadSessionHandle = Object.freeze({ session: state.id, generation: text });
    handles.set(handle, state);
    state.issued = true;
    return {
      ok: true,
      value: Object.freeze({ handle, revision: result.revision, summary: result.value }),
    };
  }

  async function open(input: OpenReadInput): Promise<AccessResult<OpenedSession<Summary>>> {
    counters.opens += 1;
    const result = await openChecked(input);
    if (!result.ok) counters.opensRefused += 1;
    return result;
  }

  async function openChecked(input: unknown): Promise<AccessResult<OpenedSession<Summary>>> {
    // An open from inside the owner check of another open would take a slot that the outer open
    // already counted. The outer open checks its limits again after the check.
    if (checkingOwner) return refused('busy', 'admission');
    sweep();
    if (disposed) return refused('session-closed', 'admission');
    let parsed: ParsedOpen | null;
    try {
      parsed = parseOpen(input);
    } catch {
      parsed = null;
    }
    if (parsed === null) return refused('invalid-request', 'admission');
    // A host accessor can dispose the facade while the input is read.
    if (disposed) return refused('session-closed', 'admission');
    if (parsed.declaredBytes > limits.maxUploadBytes) {
      return refused('upload-too-large', 'admission');
    }
    const held = holdsBack(parsed);
    if (held !== null) return refused(held, 'admission');
    const admitted = admit(
      parsed.token,
      parsed.document,
      editable ? WRITE_OPERATIONS : READ_OPERATIONS
    );
    if ('failure' in admitted) return refused(admitted.failure, admitted.stage);
    const decision = admitted;
    try {
      // Admission ran host callbacks, such as the clock. A nested open or a dispose inside them
      // is seen here, before the session is recorded.
      if (disposed) return refused('session-closed', 'admission');
      const mismatch = ownerMismatch(decision, parsed);
      if (mismatch !== null) return refused(mismatch, 'admission');
      // An admitted open retries the cleanup of one failed open that keeps the lock or the slot
      // that this open needs. One retry per open, and the open waits for at most one turn of the
      // event loop. The retry keeps the lock until the backend takes the handoff.
      const stale = unissuedFor(parsed);
      if (stale !== undefined) {
        if (stale.document !== parsed.document) lastCapacityRetry = stale.key.session;
        await Promise.race([teardown(stale), nextTurn()]);
        if (disposed) return refused('session-closed', 'admission');
      }
      if (sessions.size >= limits.maxSessions) return refused('limit-exceeded', 'admission');
      if (byDocument.has(parsed.document)) return refused('document-busy', 'admission');
      // The owner ordinals are stable across reopens. Only the session ordinal is fresh.
      const owner = owners.acquire(parsed.tenant, parsed.document);
      if (owner === null) {
        counters.ownerRefusals += 1;
        return refused('limit-exceeded', 'admission');
      }
      // The owner check is a host callback. An open inside it is refused, so no slot or document
      // lock can appear; a dispose inside it is seen here, before the session is recorded.
      if (disposed) {
        owners.release(parsed.tenant, parsed.document);
        return refused('session-closed', 'admission');
      }
      const session = sessionOrdinals.next();
      const state: SessionState = {
        id: `rs_${session.toString(36)}`,
        key: Object.freeze({ tenant: owner.tenant, workbook: owner.workbook, session }),
        tenant: parsed.tenant,
        principal: parsed.principal,
        document: parsed.document,
        controller: new AbortController(),
        work: new Set(),
        phase: 'opening',
        epoch: 0,
        revision: 0,
        generation: '',
        pending: 0,
        uncertain: false,
        saving: false,
        backendStarted: false,
        backendClosed: false,
        attempt: null,
        released: false,
        issued: false,
      };
      sessions.set(state.id, state);
      byDocument.set(state.document, state);
      // Recorded before the backend call: a close from inside the call waits for the open.
      const opening = tracker();
      state.work.add(opening.promise);
      let result: AccessResult<OpenedSession<Summary>>;
      try {
        result = await openSession(parsed, decision, state);
      } catch {
        result = refused('host-failed', 'execution');
      } finally {
        state.work.delete(opening.promise);
        opening.settle();
      }
      // On refusal the backend session is closed. No work is left, so the backend close is called
      // before this turn of the event loop ends. The open waits for at most that one turn: a
      // prompt close frees the document before the open returns, and a close that does not answer
      // keeps the lock and never holds the open.
      if (!result.ok) await Promise.race([teardown(state), nextTurn()]);
      return result;
    } finally {
      release(decision);
    }
  }

  async function readChecked(
    state: SessionState,
    token: string,
    request: unknown
  ): Promise<AccessResult<DeliveredPage<Page>>> {
    let parsed: Request | null;
    try {
      parsed = backend.parseRead(request, state.key, state.revision);
    } catch {
      parsed = null;
    }
    if (parsed === null) return refused('invalid-request', 'admission');
    // Parsing runs host accessors of the request. A close from inside them stops the read.
    if (!live(state, 'open')) return refused('session-closed', 'admission');
    const admitted = admit(token, state.document, READ_OPERATIONS);
    if ('failure' in admitted) return refused(admitted.failure, admitted.stage);
    const decision = admitted;
    try {
      // Admission ran host callbacks. A close inside them stops the read before backend work.
      if (!live(state, 'open')) return refused('session-closed', 'admission');
      const mismatch = ownerMismatch(decision, state);
      if (mismatch !== null) return refused(mismatch, 'admission');
      const execution = checkpoint(state, decision, 'execution', 'open');
      if (execution !== null) return refused(execution.failure, execution.stage);
      // A calculation can change the visible result without changing the edit revision.
      // Compare the publication again after the last delivery check, even for the first run.
      const publication = calculations?.publication(state);
      counters.backendReads += 1;
      // The backend calls this right before each retry after a recovery. It is valid only while
      // this read is in flight. The first refusal it sees is the one the host gets.
      let inFlight = true;
      let retryRefusal: UploadRefusal | null = null;
      const checkExecution = (): boolean => {
        if (!inFlight || retryRefusal !== null) return false;
        retryRefusal = checkpoint(state, decision, 'execution', 'open');
        return retryRefusal === null;
      };
      let reply: unknown;
      try {
        reply = await backend.read(state.key, parsed, state.controller.signal, checkExecution);
      } catch {
        reply = undefined;
      } finally {
        inFlight = false;
      }
      const result = readReply<Page>(reply, 'page');
      if (!live(state, 'open')) {
        counters.readsAborted += 1;
        if (result.ok) discard(result.value);
        return refused('session-closed', 'publication');
      }
      const stoppedRetry = retryRefusal as UploadRefusal | null;
      if (stoppedRetry !== null) {
        if (result.ok) discard(result.value);
        return refused(stoppedRetry.failure, stoppedRetry.stage);
      }
      if (!result.ok) return refused(result.failure, 'execution');
      if (result.epoch !== state.epoch || result.revision !== state.revision) {
        discard(result.value);
        return refused('session-reloaded', 'publication');
      }
      for (const stage of ['publication', 'delivery'] as const) {
        const denied = checkpoint(state, decision, stage, 'open');
        if (denied !== null) {
          discard(result.value);
          return refused(denied.failure, denied.stage);
        }
      }
      let current = false;
      try {
        current = backend.pageCurrent?.(state.key, result.value) ?? true;
      } catch {
        discard(result.value);
        return refused('backend-failed', 'publication');
      }
      if (!current || publication !== calculations?.publication(state)) {
        discard(result.value);
        return refused('stale-revision', 'publication');
      }
      counters.pagesDelivered += 1;
      return { ok: true, value: Object.freeze({ revision: result.revision, page: result.value }) };
    } finally {
      release(decision);
    }
  }

  async function read(
    handle: ReadSessionHandle,
    token: string,
    request: unknown
  ): Promise<AccessResult<DeliveredPage<Page>>> {
    counters.reads += 1;
    sweep();
    const state = lookup(handle);
    if (typeof state === 'string') {
      counters.readsRefused += 1;
      return refused(state, 'admission');
    }
    // An editable session reads only between writes, and only a revision that it knows.
    if (state.uncertain) {
      counters.readsRefused += 1;
      return refused('uncertain', 'admission');
    }
    if (state.pending > 0 || state.work.size >= limits.maxReadsPerSession || !slots.take()) {
      counters.readsRefused += 1;
      return refused('busy', 'admission');
    }
    // Recorded before any callback: a nested read sees the slot taken, and a close waits.
    const work = tracker();
    state.work.add(work.promise);
    let result: AccessResult<DeliveredPage<Page>>;
    try {
      result = await readChecked(state, token, request);
    } catch {
      result = refused('host-failed', 'execution');
    } finally {
      state.work.delete(work.promise);
      slots.give();
      work.settle();
    }
    if (!result.ok) counters.readsRefused += 1;
    return result;
  }

  /**
   * Closes a session. A session whose close handoff the backend refused before can be closed
   * again. A refused handoff gives `close-failed` and keeps the document lock.
   */
  async function close(handle: ReadSessionHandle): Promise<AccessResult<void>> {
    const state = typeof handle === 'object' && handle !== null ? handles.get(handle) : undefined;
    if (state === undefined) return refused('unknown-session', 'admission');
    if (state.released) return refused('session-released', 'admission');
    if (state.phase !== 'open' && state.phase !== 'close-failed') {
      return refused('session-closed', 'admission');
    }
    counters.closes += 1;
    const gone = await teardown(state);
    // The backend released the session before this close reached it: the same result as after a
    // sweep, whether or not the host called anything else first.
    if (state.released) return refused('session-released', 'admission');
    return gone ? { ok: true, value: undefined } : refused('close-failed', 'execution');
  }

  /** Closes every session, and retries each refused close handoff once. */
  async function dispose(): Promise<DisposeReport> {
    disposed = true;
    const results = await Promise.all([...sessions.values()].map((state) => teardown(state)));
    return Object.freeze({ retained: results.filter((gone) => !gone).length });
  }

  /** The members that the write, save and calculation paths share with the reads. */
  const kernel = {
    sweep,
    lookup,
    live: (state: SessionState) => live(state, 'open'),
    admit,
    release,
    ownerMismatch,
    checkpoint: (state: SessionState, grant: Grant, stage: AuthorityStage) =>
      checkpoint(state, grant, stage, 'open'),
    refused,
    // A write does not wait for a calculation: the backend preempts it.
    preempted: (work: Promise<void>): boolean => calculations?.isCalculation(work) === true,
  };
  const editCounters = emptyEditCounters();
  const writes = createWritePath<SessionState, Summary, Answer>({
    limits: editLimits ?? resolveEditLimits(undefined),
    counters: editCounters,
    backend: backend as unknown as WorkbookEditBackend<Summary, unknown, unknown, Answer>,
    ...kernel,
  });

  const saveCounters = emptySaveCounters();
  const supervised = editLimits !== null && saveLimits !== null;
  const saves = !supervised
    ? null
    : createSavePath<SessionState, Summary, Answer>({
        limits: saveLimits,
        counters: saveCounters,
        backend: backend as unknown as WorkbookSaveBackend<Summary, unknown, unknown, Answer>,
        ...kernel,
      });
  const calculations = !supervised
    ? null
    : createCalculationPath<SessionState>({
        limits,
        slots,
        backend: backend as unknown as WorkbookSaveBackend<unknown, unknown, unknown, unknown>,
        ...kernel,
      });

  return Object.freeze({
    open,
    read,
    close,
    dispose,
    write: writes.write,
    ...(saves === null ? {} : { save: saves.save }),
    ...(calculations === null ? {} : { calculate: calculations.calculate }),
    counters(): WorkbookAccessCounters {
      sweep();
      let retained = 0;
      for (const state of sessions.values()) if (state.phase === 'close-failed') retained += 1;
      return Object.freeze({
        ...counters,
        stageChecks: Object.freeze({ ...counters.stageChecks }),
        // A null-prototype copy, as the live record: refusal codes are never looked up on a prototype.
        refusals: Object.freeze(Object.assign(Object.create(null), counters.refusals)),
        sessionsOpen: sessions.size,
        sessionsRetained: retained,
        ownerTenants: owners.tenantCount,
        ownerDocuments: owners.documentTotal,
        ownersForgotten: owners.forgotten,
        ownerChecks: owners.checks,
        ownerDocumentsIdle: owners.idleTotal,
        readsInFlight: slots.used,
        ...(editable
          ? { edits: Object.freeze({ ...editCounters, writesPending: writes.pending() }) }
          : {}),
        ...(saves === null
          ? {}
          : { saves: Object.freeze({ ...saveCounters, savesActive: saves.active() }) }),
      });
    },
  });
}
