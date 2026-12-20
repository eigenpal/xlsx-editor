/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The body and memory claim for one request (server design, section 6). A view
 * sends a fixed query. A writer can return a record larger than its input.
 * A queued preparation has no durable effects. Only the coordinator can ask
 * for one, and it reserves the session through the separate commit. A save
 * is private to its coordinator too (`savePlan`), and so is a calculation (`calculatePlan`).
 */
import { type AdmissionRequest, MAX_CONTENT_CHARS } from '../admission/controller-types';
import { CALCULATION_REPLY_BYTES } from '../workbook-wire/calculation-reply';
import { SAVE_COMMAND_BYTES } from '../workbook-wire/save';
import { WRITE_REPLY_MAX_BYTES } from '../workbook-wire/write';
import { isPositiveId } from './codes';
import type { SupervisorLimits } from './limits';
import { REQUEST_METADATA_BYTES } from './metadata';
import type { CalculateIntent } from './calculation-types';
import type { SaveIntent } from './save-types';
import { SCOPE, declaredBytes, type Resident, type ScheduledCommand } from './supervisor-types';
import type { WorkbookSessions } from './workbook-sessions';

/** What a coordinator adds to a command: a write content, a save or a calculation. */
export type PlanIntent = string | SaveIntent | CalculateIntent;

export function commandPlan(
  command: ScheduledCommand | null,
  workbooks: WorkbookSessions,
  limits: SupervisorLimits,
  intent?: PlanIntent
) {
  // A public submit has no intent: it can name only echo, compute or view.
  const calculate = isCalculateIntent(intent);
  const save = !calculate && intent !== undefined && typeof intent === 'object';
  const writeContent = typeof intent === 'string' ? intent : undefined;
  const write = writeContent !== undefined;
  if (
    !command ||
    (calculate
      ? command.kind !== 'calculate'
      : save
        ? command.kind !== 'save'
        : write
          ? command.kind !== 'write'
          : command.kind !== 'echo' && command.kind !== 'compute' && command.kind !== 'view') ||
    typeof command.sink?.ended !== 'function' ||
    ![command.tenant, command.workbook, command.session, command.request, command.revision].every(
      isPositiveId
    )
  ) {
    return { ok: false, reason: 'invalid-command' } as const;
  }
  if (calculate) return calculatePlan(command, intent, limits);
  if (save) return savePlan(command, intent as SaveIntent, limits);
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
  return { ok: true, command, view, body, replyMaxBytes, claim, stream: undefined } as const;
}

/**
 * The plan of one save. The body is the fixed save command (`SAVE_COMMAND_BYTES`), copied, so a
 * later change by the caller cannot reach the worker. The command and the reply both ride the job
 * channel (`COMMAND_CHANNEL.save`), so its `maxBodyBytes` bounds each of them. A save is read-only
 * work in the calculation queue: admission requires a calculation to declare no body, so the
 * command bytes count as request metadata. The scope is the save scope, and the content is the
 * unique content of the save, so it never joins another workload class or request identity.
 *
 * Memory is charged on the safe side: the command, the serialized output up to the reply bound,
 * one transient copy of the output (the page and frame buffers between the serializer, the
 * transport and the slot), and the fixed buffer overhead of a request with a body.
 */
function savePlan(
  command: NonNullable<ScheduledCommand>,
  intent: SaveIntent,
  limits: SupervisorLimits
) {
  const invalid = { ok: false, reason: 'invalid-command' } as const;
  let content: unknown;
  let replyMaxBytes: unknown;
  let stream: unknown;
  try {
    ({ content, replyMaxBytes, stream } = intent);
  } catch {
    return invalid;
  }
  const source = command.body;
  if (
    !(source instanceof Uint8Array) ||
    source.length !== SAVE_COMMAND_BYTES ||
    typeof content !== 'string' ||
    content.length === 0 ||
    content.length > MAX_CONTENT_CHARS ||
    typeof stream !== 'function' ||
    !isPositiveId(replyMaxBytes)
  )
    return invalid;
  const maxBytes = limits.transport.channels.job.maxBodyBytes;
  const memoryBytes = SAVE_COMMAND_BYTES + 2 * replyMaxBytes + limits.own.echoOverheadBytes;
  if (
    SAVE_COMMAND_BYTES > maxBytes ||
    replyMaxBytes > maxBytes ||
    !Number.isSafeInteger(memoryBytes)
  )
    return { ok: false, reason: 'body-too-large' } as const;
  const body = source.slice();
  const claim = (resident: Resident): AdmissionRequest => ({
    queue: 'calculation',
    trust: 'untrusted',
    tenant: command.tenant,
    workbook: command.workbook,
    session: command.session,
    revision: command.revision,
    request: command.request,
    worker: resident.worker,
    metadataBytes: REQUEST_METADATA_BYTES + SAVE_COMMAND_BYTES,
    bodyBytes: 0,
    memoryBytes,
    scope: SCOPE.save,
    content,
    readOnly: true,
    inputTag: resident.inputTag ?? resident.snapshot?.sha256,
  });
  return {
    ok: true,
    command,
    view: null,
    body,
    replyMaxBytes,
    claim,
    stream: stream as SaveIntent['stream'],
  } as const;
}

function isCalculateIntent(intent: unknown): intent is CalculateIntent {
  try {
    return (
      typeof intent === 'object' &&
      intent !== null &&
      (intent as { calculate?: unknown }).calculate === true
    );
  } catch {
    return false;
  }
}

/**
 * The plan of one calculation (server task 3.7). The body is the calculation command
 * (`workbook-wire/calculate.ts`), copied, and the reply is one fixed calculation reply: both ride
 * the job channel (`COMMAND_CHANNEL.calculate`). Admission requires a calculation to declare no
 * body, so the command bytes count as request metadata, as for a save. The scope is the
 * calculation scope, so a run never joins a save or a compute run, and the content names the
 * request content digest, so a request identity never names two requests.
 *
 * Memory is charged on the safe side: the calculation budget of the worker, the command, the
 * reply and the fixed buffer overhead of a request with a body.
 */
function calculatePlan(
  command: NonNullable<ScheduledCommand>,
  intent: CalculateIntent,
  limits: SupervisorLimits
) {
  const invalid = { ok: false, reason: 'invalid-command' } as const;
  let content: unknown;
  try {
    ({ content } = intent);
  } catch {
    return invalid;
  }
  const source = command.body;
  if (
    !(source instanceof Uint8Array) ||
    source.length === 0 ||
    typeof content !== 'string' ||
    content.length === 0 ||
    content.length > MAX_CONTENT_CHARS
  )
    return invalid;
  const maxBytes = limits.transport.channels.job.maxBodyBytes;
  if (source.length > maxBytes || CALCULATION_REPLY_BYTES > maxBytes)
    return { ok: false, reason: 'body-too-large' } as const;
  const body = source.slice();
  const claim = (resident: Resident): AdmissionRequest => ({
    queue: 'calculation',
    trust: 'untrusted',
    tenant: command.tenant,
    workbook: command.workbook,
    session: command.session,
    revision: command.revision,
    request: command.request,
    worker: resident.worker,
    metadataBytes: REQUEST_METADATA_BYTES + body.length,
    bodyBytes: 0,
    memoryBytes:
      limits.own.computeBytes +
      body.length +
      CALCULATION_REPLY_BYTES +
      limits.own.echoOverheadBytes,
    scope: SCOPE.calculate,
    content,
    readOnly: true,
    inputTag: resident.inputTag ?? resident.snapshot?.sha256,
  });
  return {
    ok: true,
    command,
    view: null,
    body,
    replyMaxBytes: CALCULATION_REPLY_BYTES,
    claim,
    stream: undefined,
  } as const;
}
