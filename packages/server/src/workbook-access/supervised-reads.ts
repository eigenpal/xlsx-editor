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
 */
import type { HostAuthority } from '../authority/authority';
import type { WorkbookSupervisor } from '../supervisor/supervisor';
import type { SupervisorRefusal } from '../supervisor/codes';
import type { CommandSink, SessionResult } from '../supervisor/supervisor-types';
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
const attached = new WeakSet<WorkbookSupervisor>();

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

function failure(reason: SupervisorRefusal): BackendFailure {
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
  owners: WeakMap<object, number>
): ViewQuery | null {
  if (input === null || typeof input !== 'object') return null;
  const { revision, generation, sheet, area, maxCells, after } = input as ViewQuery;
  // This read-only session can contain only the imported revision. Reject a different
  // revision before the first submit so an obsolete request cannot start a recovery.
  if (revision !== OPEN_REVISION) return null;
  // A continuation is an opaque in-process capability, like the handle. Only its issuing
  // session can use it. A later transport must keep the original cursor on the host.
  if (after !== null && owners.get(after) !== key.session) return null;
  const query = {
    revision,
    generation,
    sheet,
    area: areaOf(area),
    maxCells,
    after:
      after === null
        ? null
        : Object.freeze({
            revision: after.revision,
            generation: after.generation,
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
const cancelled = { ok: false, failure: 'cancelled' } as const;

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

/**
 * Use the durable session as the epoch. Eviction or a worker restart preserves the same
 * checkpoint. Closing and reopening a document always allocates a different session.
 */
export function attachWorkbookReads(
  host: HostAuthority,
  supervisor: WorkbookSupervisor
): WorkbookReads {
  if (attached.has(supervisor)) throw new Error('workbook supervisor already attached');
  const owners = new WeakMap<object, number>();
  function delivered(key: BackendKey, result: ReadResult): ReadResult {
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
    supervisor.ownerForgotten({ tenant: key.tenant, workbook: key.workbook });
  }
  let nextRequest = 0;
  const backend: WorkbookReadBackend<OpenSummary, ViewQuery, ViewPage> = {
    parseRead: (input, key) => parseRead(input, key, owners),
    async open(key, input, signal, checkExecution) {
      if (signal.aborted || !checkExecution) return cancelled;
      // The upload can outlive the grant. Check again at the actual launch boundary.
      const result = await supervisor.open({ ...key, input, signal, checkExecution });
      if (!result.ok) return { ok: false, failure: activationFailure(result) };
      const summary = result.value.workbook;
      if (result.value.mode !== 'new' || !summary) return { ok: false, failure: 'worker' };
      return { ok: true, epoch: key.session, revision: summary.revision, summary };
    },
    async read(key, query, signal, checkExecution) {
      if (!checkExecution) return cancelled;
      if (nextRequest >= Number.MAX_SAFE_INTEGER) return { ok: false, failure: 'limits' };
      const request = ++nextRequest;
      const outcome = await submitView(supervisor, key, request, query, signal, checkExecution);
      if (outcome !== 'not-resident') return delivered(key, outcome);
      if (signal.aborted || !checkExecution()) return cancelled;
      // The first submit never reached admission. Restore the original checkpoint at most
      // once. A missing session has no input and can never turn into a fresh workbook.
      const activated = await supervisor.open({ ...key, signal, checkExecution });
      if (!activated.ok) return { ok: false, failure: activationFailure(activated) };
      if (activated.value.workbook?.revision !== query.revision)
        return { ok: false, failure: 'refused' };
      if (signal.aborted || !checkExecution()) return cancelled;
      const page = await submitView(supervisor, key, request, query, signal, checkExecution);
      return page === 'not-resident' ? { ok: false, failure: 'worker' } : delivered(key, page);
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
  const access = createWorkbookReadAccess({ host, backend });
  attached.add(supervisor);
  return access;
}
