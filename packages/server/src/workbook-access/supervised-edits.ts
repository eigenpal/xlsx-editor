/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Server design sections 2 and 6, task 2.3. A trusted host attaches this grant boundary to a
 * dedicated supervisor of editable sessions. It reads as `supervised-reads.ts` does, and it also
 * sends raw commands to `supervisor.write`. The supervisor owns the writer workers, the journal,
 * the receipt window and recovery. This adapter never parses a command and never asks for a
 * calculation. It sees only typed answers, fixed codes and summaries.
 *
 * Transport request ordinals of views and writes come from one counter of the attachment. A
 * write that finds no resident session restores it once, without input, and only when the
 * restored writer generation is the one of the open. The restored revision can be later than
 * the one the host knows after an `uncertain` write: the command's base revision then decides.
 *
 * A save (task 2.4) goes to `supervisor.save` with the revision and the writer generation that the
 * facade delivered last, the caller's kind, attendance and output bound, and the three stage
 * checks. It carries no token, grant or handle. A save that finds no resident session restores it
 * once, as a write does, and only at the revision of the save. The copy reaches the facade as the
 * supervisor lends it; the facade checks its header and every read (`saves.ts`).
 *
 * A calculation (task 3.7) goes to `supervisor.calculate` with the writer generation and the
 * validated request, which pins the revision that the facade delivered last. The supervisor joins
 * identical requests in flight, and a write preempts the run (`calculations.ts`). A calculation
 * that finds no resident session restores it once, as a save does, at the revision of the request.
 */
import type { HostAuthority } from '../authority/authority';
import type { CalculateResult } from '../supervisor/calculation-types';
import type { SaveResult } from '../supervisor/save-types';
import type { WorkbookSupervisor } from '../supervisor/supervisor';
import type { WriteResult, WriterAnswer } from '../supervisor/writer-types';
import type { OpenSummary, ViewPage, ViewQuery } from '../workbook/protocol';
import { createWorkbookSaveAccess, type WorkbookSaveAccess } from './access';
import type { WorkbookSaveLimits } from './limits';
import { attached, cancelled, failure, supervisedPort } from './supervised-reads';
import { isResourceFailure } from './types';
import { SAVE_FAILURES } from './types';
import type {
  BackendCalculateRequest,
  BackendCalculateResult,
  BackendKey,
  BackendSaveRequest,
  BackendSaveResult,
  BackendWriteRequest,
  BackendWriteResult,
  EditBackendFailure,
  SaveBackendFailure,
  SaveChecks,
  WorkbookSaveBackend,
} from './types';

export type WorkbookEdits = WorkbookSaveAccess<OpenSummary, ViewPage, WriterAnswer>;

/** What a trusted host can set on the attachment. */
export interface WorkbookEditsOptions {
  /** Each limit can only be lowered from its design value. */
  readonly saveLimits?: Partial<WorkbookSaveLimits>;
}
type WriteOutcome = BackendWriteResult<WriterAnswer, OpenSummary>;

function writeFailure(result: Extract<WriteResult, { ok: false }>): EditBackendFailure {
  switch (result.reason) {
    case 'uncertain':
    case 'write-capacity':
    case 'cpu-budget':
    case 'elapsed-budget':
    case 'cpu-limit':
    case 'memory-limit':
      return result.reason;
    case 'write-failed':
      return 'refused';
    default:
      return isResourceFailure(result.admission) ? result.admission : failure(result.reason);
  }
}

/** The save codes pass through, a stale revision included; others map as for a write. */
function saveFailure(result: Extract<SaveResult, { ok: false }>): SaveBackendFailure {
  const reason = result.reason;
  if (SAVE_FAILURES.some((code) => code === reason)) return reason as SaveBackendFailure;
  switch (reason) {
    case 'busy':
      return 'busy';
    case 'revision-mismatch':
      return 'stale-revision';
    case 'cpu-budget':
    case 'elapsed-budget':
    case 'cpu-limit':
    case 'memory-limit':
      return reason;
    default:
      return isResourceFailure(result.admission)
        ? result.admission
        : failure(reason as Parameters<typeof failure>[0]);
  }
}

/** The calculation codes pass through; the others map as for a write. */
function calculateFailure(
  result: Extract<CalculateResult, { ok: false }>
): Extract<BackendCalculateResult, { ok: false }> {
  const code = result.calculation;
  const out = (failure: Extract<BackendCalculateResult, { ok: false }>['failure']) =>
    code === undefined
      ? { ok: false as const, failure }
      : { ok: false as const, failure, calculation: code };
  switch (result.reason) {
    case 'revision-mismatch':
      return out('stale-revision');
    case 'calculation-failed':
      return out(code === 'unavailable' ? 'calculation-unavailable' : 'calculation-failed');
    case 'lease-lost':
    case 'preempted':
    case 'calculation-refused':
    case 'cpu-budget':
    case 'elapsed-budget':
    case 'cpu-limit':
    case 'memory-limit':
      return out(result.reason);
    default:
      return out(isResourceFailure(result.admission) ? result.admission : failure(result.reason));
  }
}

/** A processor that gave one of these codes is closed, and its revision is not current. */
const CLOSED_PROCESSOR: ReadonlySet<string> = new Set(['closed', 'disposed', 'diverged']);

/**
 * The revision that a refusal vouches for: the committed one, when the processor still holds the
 * session and the summary agrees. A closed or diverged processor vouches for none.
 */
function refusalRevision(answer: Extract<WriterAnswer, { kind: 'refused' }>, summary: OpenSummary) {
  if (CLOSED_PROCESSOR.has(answer.code)) return null;
  return answer.revision === summary.revision ? summary.revision : null;
}

/**
 * Checks the answer against the summary. A committed answer needs a passing commit check of
 * this call. An answer that does not agree with its summary can hide a durable edit, so it is
 * `uncertain`: the host retries, and the receipt window answers.
 */
function outcome(
  key: BackendKey,
  result: Extract<WriteResult, { ok: true }>,
  commitChecked: boolean
): WriteOutcome {
  const { answer, summary } = result;
  const unsure = { ok: false, failure: 'uncertain' } as const;
  let revision: number | null;
  switch (answer.kind) {
    case 'committed':
      if (!commitChecked || answer.receipt.revision !== summary.revision) return unsure;
      revision = summary.revision;
      break;
    case 'duplicate':
      if (answer.receipt.revision > summary.revision) return unsure;
      revision = summary.revision;
      break;
    case 'refused':
      revision = refusalRevision(answer, summary);
      break;
    default:
      return unsure;
  }
  return { ok: true, epoch: key.session, revision, answer, summary };
}

/** Attaches the editable facade. A supervisor has at most one attachment. */
export function attachWorkbookEdits(
  host: HostAuthority,
  supervisor: WorkbookSupervisor,
  options: WorkbookEditsOptions = {}
): WorkbookEdits {
  if (attached.has(supervisor)) throw new Error('workbook supervisor already attached');
  const port = supervisedPort(supervisor, true);

  async function write(
    key: BackendKey,
    request: BackendWriteRequest,
    signal: AbortSignal,
    checkExecution: () => boolean,
    checkCommit: () => boolean
  ): Promise<WriteOutcome> {
    // The facade checks the session at execution right before this call: a close shows there.
    // A session that a restore found with another writer generation takes no write.
    if (!port.usable(key)) return { ok: false, failure: 'refused' };
    const transport = port.nextRequest();
    if (transport === null) return { ok: false, failure: 'limits' };
    // Only a commit check that this call passed lets a committed answer through.
    let commitChecked = false;
    const commit = (): boolean => {
      const passed = checkCommit();
      if (passed) commitChecked = true;
      return passed;
    };
    const send = () =>
      supervisor.write({
        ...key,
        request: transport,
        generation: request.generation,
        bytes: request.bytes,
        signal,
        checkExecution,
        checkCommit: commit,
      });
    let result = await send();
    if (!result.ok && result.reason === 'not-resident') {
      // A close aborts the signal and fails this check.
      if (!checkExecution()) return cancelled;
      // The first send never reached admission. Restore at most once. The durable revision can
      // be later than the host's after an uncertain write, never earlier.
      const restored = await port.restore(key, signal, checkExecution);
      if (typeof restored === 'string') return { ok: false, failure: restored };
      const revision = restored.workbook?.revision;
      if (revision === undefined || revision < request.revision) {
        return { ok: false, failure: 'refused' };
      }
      if (!checkExecution()) return cancelled;
      if (!port.usable(key)) return { ok: false, failure: 'refused' };
      result = await send();
      if (!result.ok && result.reason === 'not-resident') return { ok: false, failure: 'worker' };
    }
    if (result.ok) return outcome(key, result, commitChecked);
    if (result.reason === 'write-capacity')
      return { ok: false, failure: 'write-capacity', revision: result.revision };
    return { ok: false, failure: writeFailure(result) };
  }

  async function save(
    key: BackendKey,
    request: BackendSaveRequest,
    signal: AbortSignal,
    checks: SaveChecks
  ): Promise<BackendSaveResult> {
    // As for a write: a session that a restore found with another writer generation takes none.
    if (!port.usable(key)) return { ok: false, failure: 'refused' };
    const transport = port.nextRequest();
    if (transport === null) return { ok: false, failure: 'limits' };
    const send = () =>
      supervisor.save({
        tenant: key.tenant,
        workbook: key.workbook,
        session: key.session,
        request: transport,
        revision: request.revision,
        generation: request.generation,
        kind: request.kind,
        unattended: request.unattended,
        maxOutputBytes: request.maxOutputBytes,
        signal,
        checkExecution: checks.execution,
        checkPublication: checks.publication,
        checkDelivery: checks.delivery,
      });
    let result = await send();
    if (!result.ok && result.reason === 'not-resident') {
      if (signal.aborted || !checks.execution() || signal.aborted) return cancelled;
      // Restore at most once, and only at the revision of the save: a save never names a revision
      // that the host did not see.
      // Cancelling activation closes a newly resident writer. Only ending the
      // session can do that. A cancelled save can retry with the same handle.
      const restored = await port.restore(key, checks.session, checks.execution);
      if (signal.aborted) return cancelled;
      if (typeof restored === 'string') return { ok: false, failure: restored };
      if (restored.workbook?.revision !== request.revision)
        return { ok: false, failure: 'refused' };
      if (!checks.execution() || signal.aborted) return cancelled;
      if (!port.usable(key)) return { ok: false, failure: 'refused' };
      result = await send();
      if (!result.ok && result.reason === 'not-resident') return { ok: false, failure: 'worker' };
    }
    if (!result.ok) {
      const offers = result.offers;
      return {
        ok: false,
        failure: saveFailure(result),
        ...(offers === undefined ? {} : { offers }),
      };
    }
    return { ok: true, epoch: key.session, header: result.header, delivery: result.delivery };
  }

  async function calculate(
    key: BackendKey,
    request: BackendCalculateRequest,
    signal: AbortSignal,
    checkExecution: () => boolean,
    session: AbortSignal
  ): Promise<BackendCalculateResult> {
    // As for a write: a session that a restore found with another writer generation takes none.
    if (!port.usable(key)) return { ok: false, failure: 'refused' };
    const transport = port.nextRequest();
    if (transport === null) return { ok: false, failure: 'limits' };
    const send = () =>
      supervisor.calculate({
        tenant: key.tenant,
        workbook: key.workbook,
        session: key.session,
        request: transport,
        generation: request.generation,
        calculation: request.calculation,
        signal,
        checkExecution,
      });
    let result = await send();
    if (!result.ok && result.reason === 'not-resident') {
      if (signal.aborted || !checkExecution()) return cancelled;
      // Restore at most once, and only at the revision of the request. As for a save, only the
      // session close cancels the activation: a cancelled calculation can retry with the handle.
      const restored = await port.restore(key, session, checkExecution);
      if (typeof restored === 'string') return { ok: false, failure: restored };
      if (restored.workbook?.revision !== request.revision)
        return { ok: false, failure: 'refused' };
      if (signal.aborted || !checkExecution()) return cancelled;
      if (!port.usable(key)) return { ok: false, failure: 'refused' };
      result = await send();
      if (!result.ok && result.reason === 'not-resident') return { ok: false, failure: 'worker' };
    }
    if (!result.ok) return calculateFailure(result);
    return { ok: true, epoch: key.session, reply: result.reply, joined: result.joined };
  }

  const backend: WorkbookSaveBackend<OpenSummary, ViewQuery, ViewPage, WriterAnswer> = {
    ...port.backend,
    calculationCurrent: (key, answer) =>
      supervisor.servesResult(
        key.session,
        answer.revision,
        answer.resultSequence,
        answer.writerToken
      ),
    write,
    save,
    calculate,
  };
  const access = createWorkbookSaveAccess({ host, backend, saveLimits: options.saveLimits });
  attached.add(supervisor);
  return access;
}
