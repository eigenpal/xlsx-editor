/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Calculation runs of editable sessions through the whole supervisor (server task 3.7): the real
// admission, residency, journal, runner, transport and writer, and a synthetic `calculate`
// handler in the normal capsule of the fake executor (`calculation-host.ts`). No engine runs.
import { describe, expect, test } from 'bun:test';
import { calculationIdentity, encodeCalculationContent } from '../../workbook-wire/calculate';
import type { CalculateRequest } from '../calculation-types';
import type { ResidentRecord } from '../executor-port';
import type { SaveRequest } from '../save-types';
import { progressPhase } from '../supervisor-types';
import { calculationWorker, manual, sha256, success } from './calculation-host';
import { WRITER_KEY, editCommand, writerBook } from './writer-host';
import { calculationWriterHost } from './calculation-writer-host';

async function session(options: { handler?: boolean } = {}) {
  const worker = calculationWorker();
  const host = calculationWriterHost(
    options.handler === false ? {} : { extra: () => worker.handlers() }
  );
  const opened = await host.open(writerBook());
  if (!opened.ok || !opened.value.writerGeneration) throw new Error(JSON.stringify(opened));
  const generation = opened.value.writerGeneration;
  const request = (extra: Partial<CalculateRequest> = {}): CalculateRequest => ({
    ...WRITER_KEY,
    request: host.nextRequest(),
    generation,
    calculation: manual(1),
    signal: new AbortController().signal,
    checkExecution: () => true,
    ...extra,
  });
  return {
    host,
    worker,
    generation,
    request,
    calculate: (extra: Partial<CalculateRequest> = {}) =>
      host.settle(host.supervisor.calculate(request(extra))),
    edit: (requestId: number, baseRevision: number, value: number) =>
      host.write(
        editCommand({ generation, requestId, baseRevision, cells: [['A1', value]] }),
        generation
      ),
    save: (revision: number) => {
      const save: SaveRequest = {
        ...WRITER_KEY,
        generation,
        request: host.nextRequest(),
        revision,
        signal: new AbortController().signal,
        kind: 'plain',
        unattended: false,
        maxOutputBytes: 4096,
        checkExecution: () => true,
        checkPublication: () => true,
        checkDelivery: () => true,
      };
      return host.settle(host.supervisor.save(save));
    },
  };
}

const digestOf = async (revision: number) => {
  const content = encodeCalculationContent(manual(revision));
  if (content === null) throw new Error('content');
  return (await calculationIdentity(content, sha256))?.contentDigest;
};

describe('supervised calculation', () => {
  test('a manual run sends the writer command and returns the exact answer', async () => {
    const s = await session();
    const first = await s.calculate();
    if (!first.ok) throw new Error(JSON.stringify(first));
    expect(first.joined).toBe(false);
    expect(first.writerToken).toBe(first.reply.writerToken);
    expect(first.writerToken).toBeGreaterThan(0);
    expect(first.reply).toMatchObject({
      revision: 1,
      resultSequence: 1,
      generation: s.generation,
      run: 'dirty',
      diagnostic: null,
    });
    expect(first.reply.counts).toMatchObject({ current: 2, errors: 1, unsupported: 0 });
    expect(s.worker.seen).toEqual([
      {
        revision: 1,
        writerToken: first.reply.writerToken,
        generation: s.generation,
        contentDigest: (await digestOf(1)) as string,
        scope: 'workbook',
      },
    ]);
    // Each explicit request runs: a second one evaluates again with the next sequence.
    const second = await s.calculate();
    expect(second).toMatchObject({ ok: true, reply: { resultSequence: 2 } });
    expect(s.worker.started).toBe(2);
    await s.host.settle(s.host.supervisor.close());
  });

  test('a run after an edit pins the new revision, and an older revision is refused', async () => {
    const s = await session();
    expect(await s.edit(1, 1, 5)).toMatchObject({ ok: true, answer: { kind: 'committed' } });
    expect(await s.calculate()).toMatchObject({ ok: false, reason: 'revision-mismatch' });
    const run = await s.calculate({ calculation: manual(2) });
    expect(run).toMatchObject({ ok: true, reply: { revision: 2, resultSequence: 1 } });
    expect(s.worker.seen.map((c) => c.revision)).toEqual([2]);
    await s.host.settle(s.host.supervisor.close());
  });

  test('identical requests in flight share one evaluation; another request is refused', async () => {
    const s = await session();
    const release = s.worker.hold();
    const lead = s.host.supervisor.calculate(s.request());
    await s.host.advance(200);
    const join = s.host.supervisor.calculate(s.request());
    const other = await s.host.supervisor.calculate(
      s.request({ calculation: manual(1, { kind: 'full' }) })
    );
    expect(other).toMatchObject({ ok: false, reason: 'session-busy' });
    await s.host.advance(100);
    release();
    const [a, b] = await Promise.all([s.host.settle(lead), s.host.settle(join)]);
    expect(a).toMatchObject({ ok: true, joined: false, reply: { resultSequence: 1 } });
    expect(b).toMatchObject({ ok: true, joined: true, reply: { resultSequence: 1 } });
    if (!a.ok || !b.ok) throw new Error('answers');
    expect(b.reply).toEqual(a.reply);
    expect(s.worker.started).toBe(1);
    await s.host.settle(s.host.supervisor.close());
  });

  test('a caller that aborts leaves alone; the last one cancels the job', async () => {
    const s = await session();
    const release = s.worker.hold();
    const first = new AbortController();
    const second = new AbortController();
    const lead = s.host.supervisor.calculate(s.request({ signal: first.signal }));
    await s.host.advance(200);
    const join = s.host.supervisor.calculate(s.request({ signal: second.signal }));
    await s.host.advance(50);
    first.abort();
    expect(await lead).toMatchObject({ ok: false, reason: 'aborted' });
    expect(s.worker.aborted).toBe(0);
    second.abort();
    expect(await join).toMatchObject({ ok: false, reason: 'aborted' });
    await s.host.advance(500);
    expect(s.worker.aborted).toBe(1);
    release();
    // The session takes the next run.
    expect(await s.calculate()).toMatchObject({ ok: true, reply: { resultSequence: 1 } });
    await s.host.settle(s.host.supervisor.close());
  });

  test('a write preempts a running calculation, then the session calculates its revision', async () => {
    const s = await session();
    const release = s.worker.hold();
    const run = s.host.supervisor.calculate(s.request());
    await s.host.advance(200);
    expect(s.worker.started).toBe(1);
    const write = s.edit(1, 1, 9);
    expect(await s.host.settle(run)).toMatchObject({ ok: false, reason: 'preempted' });
    expect(await write).toMatchObject({ ok: true, answer: { kind: 'committed' } });
    expect(s.worker.aborted).toBe(1);
    expect(s.host.supervisor.counters()).toMatchObject({
      admission: { cancels: { preempted: 1 } },
    });
    release();
    expect(await s.calculate({ calculation: manual(2) })).toMatchObject({
      ok: true,
      reply: { revision: 2, resultSequence: 1 },
    });
    await s.host.settle(s.host.supervisor.close());
  });

  test('repeated reads cannot interrupt the run of the caller that stays', async () => {
    const s = await session();
    const release = s.worker.hold();
    const leader = new AbortController();
    const lead = s.host.supervisor.calculate(s.request({ signal: leader.signal }));
    await s.host.advance(200);
    const join = s.host.supervisor.calculate(s.request());
    await s.host.advance(50);
    leader.abort();
    expect(await lead).toMatchObject({ ok: false, reason: 'aborted' });
    for (let i = 0; i < 3; i++) {
      const read = await s.host.view(1);
      expect(read.sent).toMatchObject({ ok: false, reason: 'session-busy' });
    }
    await s.host.advance(200);
    expect(s.worker.started).toBe(1);
    release();
    expect(await s.host.settle(join)).toMatchObject({
      ok: true,
      joined: true,
      reply: { resultSequence: 1 },
    });
    await s.host.settle(s.host.supervisor.close());
  });

  test('automatic work has no approval and a save calculation stays on the save path', async () => {
    const s = await session();
    expect(
      await s.calculate({ calculation: manual(1, { kind: 'workbook' }, 'automatic') })
    ).toEqual({ ok: false, reason: 'calculation-refused', calculation: 'automatic-not-approved' });
    expect(await s.calculate({ calculation: manual(1, { kind: 'workbook' }, 'save') })).toEqual({
      ok: false,
      reason: 'invalid-command',
    });
    expect(
      await s.calculate({ calculation: { revision: 1, job: 'explicit' } as never })
    ).toMatchObject({ ok: false, reason: 'invalid-command' });
    expect(await s.calculate({ generation: 'ab'.repeat(16) })).toMatchObject({
      ok: false,
      reason: 'key-mismatch',
    });
    expect(s.worker.started).toBe(0);
    await s.host.settle(s.host.supervisor.close());
  });

  test('a caller whose gate fails at the begin gets no run', async () => {
    const s = await session();
    expect(await s.calculate({ checkExecution: () => false })).toMatchObject({
      ok: false,
      reason: 'aborted',
    });
    expect(s.worker.started).toBe(0);
    let allowed = true;
    const revoked = await s.calculate({
      checkExecution: () => {
        const was = allowed;
        allowed = false;
        return was;
      },
    });
    // The gate passed at the begin, and the grant was revoked before delivery.
    expect(revoked).toMatchObject({ ok: false, reason: 'aborted' });
    expect(s.worker.started).toBe(1);
    await s.host.settle(s.host.supervisor.close());
  });

  test('a reply that does not match the command, the writer or the sequence is refused', async () => {
    const s = await session();
    s.worker.shape((f) => ({ ...success(f), writerToken: f.writerToken + 1 }));
    expect(await s.calculate()).toEqual({ ok: false, reason: 'calculation-failed' });
    s.worker.shape((f) => ({ ...success(f), contentDigest: 'cd'.repeat(32) }));
    expect(await s.calculate()).toEqual({ ok: false, reason: 'calculation-failed' });
    s.worker.shape((f) => ({ ...success(f), generation: '0f'.repeat(16) }));
    expect(await s.calculate()).toEqual({ ok: false, reason: 'calculation-failed' });
    s.worker.shape(() => 'raw-invalid');
    expect(await s.calculate()).toEqual({ ok: false, reason: 'calculation-failed' });
    // The handler counted the three refused successes: the fourth one is accepted.
    s.worker.shape(success);
    expect(await s.calculate()).toMatchObject({ ok: true, reply: { resultSequence: 4 } });
    // A sequence that does not grow is not a new publication.
    s.worker.shape((f) => ({ ...success(f), resultSequence: 4 }));
    expect(await s.calculate()).toEqual({ ok: false, reason: 'calculation-failed' });
    await s.host.settle(s.host.supervisor.close());
  });

  test('worker refusals keep their exact code', async () => {
    const s = await session();
    const refuse = (code: 'mode-changed' | 'generation-mismatch' | 'work-limit') =>
      s.worker.shape((f) => ({
        ok: false,
        code,
        revision: f.revision,
        resultSequence: 0,
        writerToken: f.writerToken,
        contentDigest: f.contentDigest,
      }));
    refuse('mode-changed');
    expect(await s.calculate()).toEqual({
      ok: false,
      reason: 'calculation-refused',
      calculation: 'mode-changed',
    });
    refuse('generation-mismatch');
    expect(await s.calculate()).toEqual({
      ok: false,
      reason: 'lease-lost',
      calculation: 'generation-mismatch',
    });
    refuse('work-limit');
    expect(await s.calculate()).toEqual({
      ok: false,
      reason: 'calculation-failed',
      calculation: 'work-limit',
    });
    await s.host.settle(s.host.supervisor.close());
  });

  test('a worker without a calculation handler is unavailable', async () => {
    const s = await session({ handler: false });
    expect(await s.calculate()).toEqual({
      ok: false,
      reason: 'calculation-failed',
      calculation: 'unavailable',
    });
    await s.host.settle(s.host.supervisor.close());
  });

  test('a save waits for a run, and saves the calculated revision after it', async () => {
    const s = await session();
    const release = s.worker.hold();
    const run = s.host.supervisor.calculate(s.request());
    await s.host.advance(200);
    expect(await s.save(1)).toMatchObject({ ok: false, reason: 'session-busy' });
    release();
    expect(await s.host.settle(run)).toMatchObject({ ok: true });
    const saved = await s.save(1);
    if (!saved.ok) throw new Error(JSON.stringify(saved));
    expect(saved.header.revision).toBe(1);
    await saved.delivery.release();
    await s.host.settle(s.host.supervisor.close());
  });

  test('a close stops a run in flight', async () => {
    const s = await session();
    s.worker.hold();
    const run = s.host.supervisor.calculate(s.request());
    await s.host.advance(200);
    const closed = s.host.settle(s.host.supervisor.closeSession(WRITER_KEY.session));
    expect(await s.host.settle(run)).toMatchObject({ ok: false });
    expect(await closed).toMatchObject({ ok: true });
    await s.host.settle(s.host.supervisor.close());
  });

  test('a calculation reports the calculating phase', () => {
    const working = { operationPhase: 'working' } as ResidentRecord;
    expect(progressPhase(working, 'calculate')).toBe('calculating');
    expect(progressPhase(working, 'write')).toBe('validating');
  });
});
