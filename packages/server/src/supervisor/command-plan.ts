/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The body and memory claim for one request (server design, section 6). A view
 * sends a fixed query. A writer can return a record larger than its input.
 * A queued preparation has no durable effects. Only the coordinator can ask
 * for one, and it reserves the session through the separate commit.
 */
import type { AdmissionRequest } from '../admission/controller-types';
import { WRITE_REPLY_MAX_BYTES } from '../workbook-wire/write';
import { isPositiveId } from './codes';
import type { SupervisorLimits } from './limits';
import { REQUEST_METADATA_BYTES } from './metadata';
import { SCOPE, declaredBytes, type Resident, type ScheduledCommand } from './supervisor-types';
import type { WorkbookSessions } from './workbook-sessions';

export function commandPlan(
  command: ScheduledCommand | null,
  workbooks: WorkbookSessions,
  limits: SupervisorLimits,
  writeContent?: string
) {
  const write = writeContent !== undefined;
  if (
    !command ||
    (write
      ? command.kind !== 'write'
      : command.kind !== 'echo' && command.kind !== 'compute' && command.kind !== 'view') ||
    typeof command.sink?.ended !== 'function' ||
    ![command.tenant, command.workbook, command.session, command.request, command.revision].every(
      isPositiveId
    )
  ) {
    return { ok: false, reason: 'invalid-command' } as const;
  }
  const view = command.kind === 'view' ? workbooks.view(command) : null;
  if (view && !view.ok) return view;
  const body = view?.body ?? command.body;
  const declared = declaredBytes(body);
  const compute = command.kind === 'compute';
  if (compute ? body !== undefined : declared === undefined)
    return { ok: false, reason: 'invalid-command' } as const;
  const maxBytes = limits.transport.channels.edit.maxBodyBytes;
  if (
    (declared !== undefined && (!isPositiveId(declared) || declared > maxBytes)) ||
    (write && WRITE_REPLY_MAX_BYTES > maxBytes)
  )
    return { ok: false, reason: 'body-too-large' } as const;
  const bodyBytes = declared ?? 0;
  const replyMaxBytes = write ? WRITE_REPLY_MAX_BYTES : view ? workbooks.viewReplyBytes : bodyBytes;
  const claim = (resident: Resident): AdmissionRequest => ({
    queue: compute ? 'calculation' : 'edit',
    trust: 'untrusted',
    tenant: command.tenant,
    workbook: command.workbook,
    session: command.session,
    revision: command.revision,
    request: command.request,
    worker: resident.worker,
    metadataBytes: REQUEST_METADATA_BYTES,
    bodyBytes,
    memoryBytes: compute
      ? limits.own.computeBytes
      : bodyBytes + replyMaxBytes + limits.own.echoOverheadBytes,
    scope: SCOPE[command.kind],
    content: writeContent ?? view?.content,
    readOnly: view !== null || write,
    inputTag: resident.inputTag ?? resident.snapshot?.sha256,
  });
  return { ok: true, command, view, body, replyMaxBytes, claim } as const;
}
