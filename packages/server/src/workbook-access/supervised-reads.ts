/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Server design sections 2 and 6. Only a trusted host attaches this grant boundary to a
 * dedicated workbook supervisor. The attachment lives as long as that supervisor. The
 * supervisor owns admission, paging, worker lifetimes and durable recovery. This adapter
 * receives fixed summaries and checked pages only. It never opens a package.
 *
 * `supervisedPort` is the session part that the read-only and the editable attachments share
 * (`supervised-edits.ts`, task 2.3). An editable port reads at the revision that the facade
 * delivered last, keeps the writer generation of each of its sessions, and restores only the
 * session with that generation. A restore that finds another generation stops the session: it
 * takes no later read, write or restore until its close.
 */
import type { HostAuthority } from '../authority/authority';
import type { WorkbookSupervisor } from '../supervisor/supervisor';
import type { SupervisorRefusal } from '../supervisor/codes';
import type { CommandSink, OpenedSession, SessionResult } from '../supervisor/supervisor-types';
import {
  OPEN_REVISION,
  isViewQuery,
  type CellArea,
  type OpenSummary,
  type ViewPage,
  type ViewQuery,
} from '../workbook/protocol';
import { createWorkbookReadAccess, type WorkbookReadAccess } from './access';
import { isResourceFailure } from './types';
import type { BackendFailure, BackendKey, BackendReadResult, WorkbookReadBackend } from './types';

type WorkbookReads = WorkbookReadAccess<OpenSummary, ViewPage>;
type ReadResult = BackendReadResult<ViewPage>;

// Prevent two host facades allocating the same session ordinals on one supervisor. Weak
// keys mark only the attachment. No session key, handle or workbook data lives here.
export const attached = new WeakSet<WorkbookSupervisor>();

function activationFailure(result: Extract<SessionResult<unknown>, { ok: false }>): BackendFailure {
  switch (result.residency) {
    case 'quarantined':
      return 'quarantined';
    case 'capacity':
    case 'active-storage-capacity':
    case 'idle-storage-capacity':
    case 'region-full':
      return 'capacity';
    case 'session-busy':
      return 'busy';
    default:
      return failure(result.reason);
  }
}

export function failure(reason: SupervisorRefusal): BackendFailure {
  switch (reason) {
    case 'aborted':
      return 'cancelled';
    case 'input-quarantined':
      return 'quarantined';
    case 'maintenance-budget':
      return reason;
    case 'work-limit':
    case 'input-too-large':
    case 'body-too-large':
      return 'limits';
    case 'input-incomplete':
      return 'package';
    case 'input-storage':
      return 'storage';
    case 'session-busy':
    case 'admission':
      return 'busy';
    case 'residency':
    case 'not-resident':
      return 'worker';
    default:
      return 'refused';
  }
}

function areaOf({ r0, c0, r1, c1 }: CellArea): CellArea {
  return Object.freeze({ r0, c0, r1, c1 });
}

/** Read each field once. Validate the owned copy before it enters the asynchronous queue. */
function parseRead(
  input: unknown,
  key: BackendKey,
  owners: WeakMap<object, number>,
  current: number
): ViewQuery | null {
  if (input === null || typeof input !== 'object') return null;
  const { revision, generation, writerToken, sheet, area, maxCells, after } = input as ViewQuery;
  // A read-only session can contain only the imported revision, an editable one only the
  // revision that the facade delivered last. Reject a different revision before the first
  // submit so an obsolete request cannot start a recovery.
  if (revision !== current) return null;
  // A continuation is an opaque in-process capability, like the handle. Only its issuing
  // session can use it. A later transport must keep the original cursor on the host.
  if (after !== null && owners.get(after) !== key.session) return null;
  const query = {
    revision,
    generation,
    ...(writerToken === undefined ? {} : { writerToken }),
    sheet,
    area: areaOf(area),
    maxCells,
    after:
      after === null
        ? null
        : Object.freeze({
            revision: after.revision,
            generation: after.generation,
            ...(after.writerToken === undefined ? {} : { writerToken: after.writerToken }),
            sheet: after.sheet,
            area: areaOf(after.area),
            row: after.row,
            col: after.col,
            sequence: after.sequence,
          }),
  };
  return isViewQuery(query) ? Object.freeze(query) : null;
}

type ViewOutcome = ReadResult | 'not-resident';
export const cancelled = { ok: false, failure: 'cancelled' } as const;

function submitView(
  supervisor: WorkbookSupervisor,
  key: BackendKey,
  request: number,
  query: ViewQuery,
  signal: AbortSignal,
  checkExecution: () => boolean
): Promise<ViewOutcome> {
  if (signal.aborted) return Promise.resolve(cancelled);
  return new Promise((resolve) => {
    let page: ViewPage | undefined;
    let ended = false;
    const abort = () => supervisor.cancel(key.session, request);
    const sink: CommandSink = {
      view(value) {
        page = value;
      },
      ended({ cause, cancelReason }) {
        ended = true;
        signal.removeEventListener('abort', abort);
        if (signal.aborted) resolve(cancelled);
        else if (isResourceFailure(cancelReason)) resolve({ ok: false, failure: cancelReason });
        else if (cause === 'cancelled') resolve(cancelled);
        else if (isResourceFailure(cause)) resolve({ ok: false, failure: cause });
        else if (cause !== 'completed' || !page) resolve({ ok: false, failure: 'worker' });
        else resolve({ ok: true, epoch: key.session, revision: page.revision, page });
      },
    };
    const accepted = supervisor.submit({
      ...key,
      kind: 'view',
      request,
      revision: query.revision,
      query,
      sink,
      checkExecution,
    });
    if (!accepted.ok) {
      resolve(
        accepted.reason === 'not-resident'
          ? 'not-resident'
          : {
              ok: false,
              failure: isResourceFailure(accepted.admission)
                ? accepted.admission
                : failure(accepted.reason),
            }
      );
    } else if (!ended) {
      if (signal.aborted) abort();
      else signal.addEventListener('abort', abort, { once: true });
    }
  });
}

/** The supervisor side of one attachment. */
export interface SupervisedPort {
  readonly backend: WorkbookReadBackend<OpenSummary, ViewQuery, ViewPage>;
  /**
   * The next transport request ordinal of the attachment, for a view or a write, or `null` when
   * none is left. Never reused, so a late reply cannot reach another request.
   */
  nextRequest(): number | null;
  /**
   * Whether the session of `key` can still take a read or a write: false after a restore gave
   * another writer generation (editable), until its close or release.
   */
  usable(key: BackendKey): boolean;
  /**
   * Restores the session of `key` without input, at most once per call of the caller. Gives the
   * restored session only when its writer generation is the one of the open (editable), or a
   * failure. A missing session has no input and can never turn into a fresh workbook. A restore
   * that gives another generation stops the session (`usable`): the resident session is not the
   * one of the open, so no later read, write or restore reaches it.
   */
  restore(
    key: BackendKey,
    signal: AbortSignal,
    checkExecution: () => boolean
  ): Promise<OpenedSession | BackendFailure>;
}

/**
 * Use the durable session as the epoch. Eviction or a worker restart preserves the same
 * checkpoint. Closing and reopening a document always allocates a different session.
 */
export function supervisedPort(supervisor: WorkbookSupervisor, editable: boolean): SupervisedPort {
  const owners = new WeakMap<object, number>();
  // Editable only: the writer generation of each started session, removed at its close or
  // release. At most one entry per facade session, so the facade's session limit bounds it.
  const generations = new Map<number, string>();
  // Editable only: the sessions whose restore gave another writer generation. Each refuses every
  // later read, write and restore until its close or release. At most one entry per facade
  // session, as for `generations`.
  const stopped = new Set<number>();
  const usable = (key: BackendKey): boolean => !stopped.has(key.session);
  // A read can wait for its last delivery callback after the worker sent the page.
  // Capture the interval before dispatch, including on the retry after restoration.
  const epochs = new WeakMap<object, object>();
  function delivered(key: BackendKey, result: ReadResult, epoch: object | null): ReadResult {
    if (epoch && result.ok) epochs.set(result.page, epoch);
    if (result.ok && result.page.ok && result.page.next) {
      const cursor = result.page.next;
      Object.freeze(cursor.area);
      Object.freeze(cursor);
      owners.set(cursor, key.session);
    }
    return result;
  }
  // Admission may have fewer ledger slots than we have idle identities. Release a
  // completed document's ledger as soon as the supervisor confirms no pending work or
  // outstanding charge. The access table retains its stable ordinals until reclamation.
  function releaseLedger(key: BackendKey) {
    generations.delete(key.session);
    stopped.delete(key.session);
    supervisor.ownerForgotten({ tenant: key.tenant, workbook: key.workbook });
  }
  let lastRequest = 0;
  function nextRequest(): number | null {
    if (lastRequest >= Number.MAX_SAFE_INTEGER) return null;
    return ++lastRequest;
  }
  async function restore(
    key: BackendKey,
    signal: AbortSignal,
    checkExecution: () => boolean
  ): Promise<OpenedSession | BackendFailure> {
    if (!usable(key)) return 'refused';
    const activated = await supervisor.open({ ...key, signal, checkExecution });
    if (!activated.ok) return activationFailure(activated);
    if (editable && activated.value.writerGeneration !== generations.get(key.session)) {
      stopped.add(key.session);
      return 'refused';
    }
    // Another restore of the session can have stopped it during this one.
    if (!usable(key)) return 'refused';
    return activated.value;
  }
  const backend: WorkbookReadBackend<OpenSummary, ViewQuery, ViewPage> = {
    parseRead: (input, key, revision) =>
      parseRead(input, key, owners, editable ? revision : OPEN_REVISION),
    async open(key, input, signal, checkExecution) {
      if (signal.aborted || !checkExecution) return cancelled;
      // The upload can outlive the grant. Check again at the actual launch boundary.
      const result = await supervisor.open({ ...key, input, signal, checkExecution });
      if (!result.ok) return { ok: false, failure: activationFailure(result) };
      const summary = result.value.workbook;
      if (result.value.mode !== 'new' || !summary) return { ok: false, failure: 'worker' };
      if (!editable) return { ok: true, epoch: key.session, revision: summary.revision, summary };
      // The facade checks the form of the generation and closes the session on a refusal.
      const generation = result.value.writerGeneration;
      if (typeof generation !== 'string') return { ok: false, failure: 'worker' };
      generations.set(key.session, generation);
      return { ok: true, epoch: key.session, revision: summary.revision, summary, generation };
    },
    pageCurrent(key, page) {
      if (!editable) return true;
      const epoch = epochs.get(page);
      epochs.delete(page);
      if (epoch === undefined) return false;
      if (supervisor.viewEpoch(key.session) === epoch) return true;
      // A settled retry can prove the exact same result again. Stored values and refusals
      // have no such proof. Neither does a run whose reply might have been lost.
      return (
        page.ok &&
        page.generation > 0 &&
        supervisor.servesResult(key.session, page.revision, page.generation, page.writerToken)
      );
    },
    async read(key, query, signal, checkExecution) {
      if (!checkExecution) return cancelled;
      if (!usable(key)) return { ok: false, failure: 'refused' };
      const request = nextRequest();
      if (request === null) return { ok: false, failure: 'limits' };
      const epoch = editable ? supervisor.viewEpoch(key.session) : null;
      const outcome = await submitView(supervisor, key, request, query, signal, checkExecution);
      if (outcome !== 'not-resident') return delivered(key, outcome, epoch);
      if (signal.aborted || !checkExecution()) return cancelled;
      // The first submit never reached admission. Restore the original checkpoint at most
      // once, at the exact revision of the read.
      const activated = await restore(key, signal, checkExecution);
      if (typeof activated === 'string') return { ok: false, failure: activated };
      if (activated.workbook?.revision !== query.revision) return { ok: false, failure: 'refused' };
      if (signal.aborted || !checkExecution()) return cancelled;
      if (!usable(key)) return { ok: false, failure: 'refused' };
      const restoredEpoch = editable ? supervisor.viewEpoch(key.session) : null;
      const page = await submitView(supervisor, key, request, query, signal, checkExecution);
      return page === 'not-resident'
        ? { ok: false, failure: 'worker' }
        : delivered(key, page, restoredEpoch);
    },
    ownerForgotten: (owner) => supervisor.ownerForgotten(owner),
    isReleased(key) {
      if (!supervisor.isReleased(key.session)) return false;
      releaseLedger(key);
      return true;
    },
    async close(key) {
      const result = await supervisor.closeSession(key.session);
      // A refused upload may have released its region before a session existed.
      if (
        !result.ok &&
        result.residency !== 'unknown-session' &&
        result.reason !== 'session-unknown'
      )
        throw new Error('workbook close failed');
      releaseLedger(key);
    },
  };
  return Object.freeze({ backend, nextRequest, usable, restore });
}

/** Attaches the read-only facade. A supervisor has at most one attachment. */
export function attachWorkbookReads(
  host: HostAuthority,
  supervisor: WorkbookSupervisor
): WorkbookReads {
  if (attached.has(supervisor)) throw new Error('workbook supervisor already attached');
  const access = createWorkbookReadAccess({
    host,
    backend: supervisedPort(supervisor, false).backend,
  });
  attached.add(supervisor);
  return access;
}
