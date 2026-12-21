/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
import { replayBody } from '../../supervisor/replay-body';
import { OPEN_SUMMARY_BYTES, decodeOpenSummary } from '../../workbook/protocol';
import { writerHandlers, type WriterHandlerHooks } from '../handlers';
import { LIMITS, type Supervisor } from './harness';

/** Replay the durable journal into a worker with supplied calculation results. */
export async function openForSave(s: Supervisor, hooks: WriterHandlerHooks) {
  s.worker?.close();
  s.worker = writerHandlers(LIMITS, hooks);
  const reply = await s.worker.open({
    revision: s.journal.state.revision,
    body: replayBody('job', new Uint8Array(28), await s.frames()),
    signal: new AbortController().signal,
    limitBytes: OPEN_SUMMARY_BYTES,
  });
  const summary = reply.ok && decodeOpenSummary(reply.bytes);
  if (!summary) throw new Error('save worker open');
  s.revision = summary.revision;
  return summary;
}
