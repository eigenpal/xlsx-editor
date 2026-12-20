// The fixture has one worker, serial jobs and exactly one durable confirmation per edit.
// Check the complete event stream, including maintenance operations without an admission job.
import { strict as assert } from 'node:assert';
import type { JobRecord } from '../../../packages/server/src/admission/controller-types';
import type { SupervisorEvent } from '../../../packages/server/src/supervisor/telemetry';
import type { Attempt } from './trace';

// Admission and runner queues have different endpoints. A runner records its start only
// after the executor accepts the request, so do not reconstruct enqueue time from it.
export function admission(row: JobRecord) {
  const {
    job,
    enqueuedAtMs: queueIn,
    startedAtMs: queueOut,
    endedAtMs: done,
    queueWaitMs: waitMs,
    runMs,
  } = row;
  assert(
    row.cause === 'completed' &&
      row.attempt === 1 &&
      !row.retryOf &&
      !row.cancelReason &&
      row.contributors === 1,
    'job outcome'
  );
  assert(
    queueOut !== undefined &&
      queueIn >= 0 &&
      queueIn <= queueOut &&
      queueOut <= done &&
      waitMs === queueOut - queueIn &&
      runMs === done - queueOut,
    'job time'
  );
  return { job, queueIn, queueOut, waitMs, done, runMs };
}

export function linkJobs(
  events: readonly SupervisorEvent[],
  jobs: readonly JobRecord[],
  attempts: readonly Attempt[]
) {
  let index = 0,
    previous = 0,
    ordinal = 0;
  function take<K extends SupervisorEvent['kind']>(kind: K) {
    const event = events[index++];
    assert(
      event && event.kind === kind && Number.isFinite(event.atMs) && event.atMs >= previous,
      'unexpected supervisor event'
    );
    if (kind !== 'job-ended') assert('worker' in event && event.worker === 1, 'different worker');
    if (
      kind === 'workbook-opened' ||
      kind === 'writer-attempt' ||
      kind === 'journal-appended' ||
      kind === 'writer-answered'
    ) {
      assert('writer' in event && event.writer === 1, 'different writer');
    }
    previous = event.atMs;
    return event as Extract<SupervisorEvent, { kind: K }>;
  }
  function operation(command: string, job: number) {
    const begin = take('operation-began'),
      end = take('operation-ended');
    assert(
      begin.op === ++ordinal &&
        end.op === ordinal &&
        begin.attempt === 1 &&
        begin.job === job &&
        end.job === job &&
        begin.command === command &&
        end.command === command &&
        end.end === 'completed',
      'operation identity'
    );
    assert(begin.waitMs === 0 && end.elapsedMs === end.atMs - begin.atMs, 'serial operation');
    return { begin, end };
  }
  assert.equal(jobs.length, attempts.length);
  operation('open', 0);
  const opened = take('workbook-opened');
  assert(opened.mode === 'new' && opened.revision === 1, 'open');
  take('worker-ready');
  const operations = attempts.map((row, i) => {
    const record = jobs[i]!;
    const job = admission(record);
    // No earlier job for the same input overlaps this serial case.
    assert.equal(record.elapsedJobMs, job.done - job.queueIn, 'serial input time');
    assert(
      job.job === i + 1 &&
        row.attempt === record.attempt &&
        record.queue === (row.kind === 'calculate' ? 'calculation' : 'edit'),
      'job identity'
    );
    if (row.kind === 'write') assert.equal(take('writer-attempt').action, row.id, 'write identity');
    const { begin, end } = operation(row.kind, job.job);
    const complete = take('job-ended');
    assert(
      row.op === begin.op &&
        complete.cause === 'completed' &&
        complete.contributors === 1 &&
        !complete.shutdown &&
        job.job === complete.job &&
        complete.atMs === job.done &&
        job.queueOut <= begin.atMs &&
        end.atMs <= job.done,
      'unmatched attempt'
    );
    assert.equal(row.replyBytes, end.replyBytes, 'worker reply');
    let receipt = null;
    if (row.kind === 'write') {
      const durable = take('journal-appended');
      operation('confirm', 0);
      const answer = take('writer-answered');
      for (const e of [durable, answer]) {
        assert(
          e.command === 'edit' &&
            e.job === job.job &&
            e.action === row.id &&
            e.origin === row.id &&
            e.history === 'added' &&
            e.revision === row.revision + 1 &&
            e.outcome === 'accepted',
          'write outcome'
        );
      }
      assert(
        answer.answer === 'committed' && answer.code === 'none' && durable.sequence === row.id + 3,
        'unconfirmed write'
      );
      receipt = { revision: durable.revision, sequence: durable.sequence, write: durable.action };
    }
    return {
      ...row,
      ...job,
      worker: begin.worker,
      runnerWaitMs: begin.waitMs,
      began: begin.atMs,
      ended: end.atMs,
      elapsedMs: end.elapsedMs,
      receipt,
    };
  });
  const retired = take('worker-retired');
  assert(
    retired.cause === 'close' &&
      retired.attribution === 'closed' &&
      retired.cleanup === 'verified' &&
      retired.limit === 'none',
    'worker cleanup'
  );
  assert.equal(events.length, index, 'trailing supervisor event');
  return operations;
}
