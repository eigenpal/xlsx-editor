/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Supervised calculations end to end (server task 3.7): the access facade (`attachWorkbookEdits`)
// over the real supervisor of `writer-host.ts`, the real host authority of the test fixture, and
// a synthetic `calculate` handler that evaluates nothing (`calculation-host.ts`). Only the small
// synthetic workbook of the writer host. No worker process and no engine.
import { describe, expect, test } from 'bun:test';
import { fixture } from '../../authority/__tests__/support';
import type { DocumentOperation } from '../../authority/types';
import { attachWorkbookEdits } from '../../workbook-access/supervised-edits';
import type { ReadSessionHandle } from '../../workbook-access/types';
import type { CalculateRequest, CalculateResult } from '../calculation-types';
import type { WorkbookSupervisor } from '../supervisor';
import { calculationWorker, success } from './calculation-host';
import { editCommand, input, writerBook } from './writer-host';
import { calculationWriterHost } from './calculation-writer-host';

const CALC_OPS: readonly DocumentOperation[] = [
  'workbook.read',
  'workbook.edit',
  'workbook.calculate',
  'output.deliver',
];

function start() {
  const worker = calculationWorker();
  const host = calculationWriterHost({ extra: () => worker.handlers() });
  const f = fixture();
  let alter: ((result: CalculateResult) => CalculateResult) | null = null;
  const calls: CalculateRequest[] = [];
  const supervisor = new Proxy(host.supervisor, {
    get(target, member) {
      if (member === 'calculate') {
        return async (request: CalculateRequest) => {
          calls.push(request);
          const result = await target.calculate(request);
          return alter === null ? result : alter(result);
        };
      }
      const value = Reflect.get(target, member, target) as unknown;
      return typeof value === 'function' ? value.bind(target) : value;
    },
  }) as WorkbookSupervisor;
  const access = attachWorkbookEdits(f.authority, supervisor);
  const token = f.grant(f.a, { operations: [...CALC_OPS] });

  async function open(): Promise<{ handle: ReadSessionHandle; generation: string }> {
    const opened = await host.settle(
      access.open({
        token,
        tenant: f.a.tenant,
        principal: 'user-1',
        document: f.a.document,
        upload: input(writerBook()),
      })
    );
    if (!opened.ok) throw new Error(`open: ${opened.failure}`);
    return { handle: opened.value.handle, generation: opened.value.handle.generation };
  }
  const request = (revision: number, fields: Record<string, unknown> = {}) => ({
    revision,
    job: 'explicit',
    mode: 'manual',
    scope: { kind: 'workbook' },
    ...fields,
  });
  return {
    host,
    worker,
    f,
    access,
    token,
    calls,
    open,
    request,
    alter(next: ((result: CalculateResult) => CalculateResult) | null) {
      alter = next;
    },
    calculate: (handle: ReadSessionHandle, revision: number, extra = {}, use = token) =>
      host.settle(access.calculate(handle, use, request(revision, extra))),
    edit: (handle: ReadSessionHandle, generation: string, base: number, value: number) =>
      host.settle(
        access.write(
          handle,
          token,
          editCommand({ generation, requestId: base, baseRevision: base, cells: [['A1', value]] })
        )
      ),
    async end() {
      expect(f.authority.counters().activeDecisions).toBe(0);
      await host.settle(access.dispose());
      await host.settle(host.supervisor.close());
    },
  };
}

describe('attachWorkbookEdits: calculate', () => {
  test('a granted run gives the current revision, sequence, generation and counts only', async () => {
    const s = start();
    const { handle, generation } = await s.open();
    const first = await s.calculate(handle, 1);
    if (!first.ok) throw new Error(JSON.stringify(first));
    expect(first.value).toEqual({
      writerToken: 1,
      revision: 1,
      resultSequence: 1,
      generation,
      run: 'dirty',
      counts: {
        current: 2,
        errors: 1,
        unsupported: 0,
        missing: 0,
        participants: 0,
        evaluations: 2,
        passes: 1,
        steps: 6,
        visits: 9,
        invalidated: 2,
        reused: 0,
        held: 0,
      },
      diagnostic: null,
      joined: false,
    });
    expect(s.calls[0]).toMatchObject({ generation, calculation: { revision: 1, job: 'explicit' } });
    // An edit moves the session: the old revision is refused before any backend call.
    expect(await s.edit(handle, generation, 1, 7)).toMatchObject({
      ok: true,
      value: { revision: 2 },
    });
    expect(await s.calculate(handle, 1)).toMatchObject({ ok: false, failure: 'stale-revision' });
    expect(s.calls).toHaveLength(1);
    expect(await s.calculate(handle, 2)).toMatchObject({
      ok: true,
      value: { revision: 2, resultSequence: 2 },
    });
    // A save at the calculated revision still runs.
    const saved = await s.host.settle(
      s.access.save(handle, s.token, {
        kind: 'plain',
        unattended: false,
        revision: 2,
        maxOutputBytes: 4096,
        signal: new AbortController().signal,
      })
    );
    if (!saved.ok) throw new Error(JSON.stringify(saved));
    for await (const _chunk of saved.value.chunks);
    await s.end();
  });

  test('a run needs workbook.calculate, and automatic work has no approval', async () => {
    const s = start();
    const { handle } = await s.open();
    const readOnly = s.f.grant(s.f.a, { operations: ['workbook.read', 'workbook.edit'] });
    const denied = await s.calculate(handle, 1, {}, readOnly);
    expect(denied).toMatchObject({ ok: false, stage: 'admission' });
    expect(await s.calculate(handle, 1, { job: 'automatic' })).toEqual({
      ok: false,
      failure: 'calculation-refused',
      stage: 'admission',
      calculation: 'automatic-not-approved',
    });
    expect(await s.calculate(handle, 1, { job: 'save' })).toMatchObject({
      ok: false,
      failure: 'invalid-request',
    });
    expect(await s.calculate(handle, 1, { scope: { kind: 'sheet' } })).toMatchObject({
      ok: false,
      failure: 'invalid-request',
    });
    expect(s.calls).toHaveLength(0);
    expect(s.worker.started).toBe(0);
    await s.end();
  });

  test('identical runs in flight share one evaluation', async () => {
    const s = start();
    const { handle } = await s.open();
    const release = s.worker.hold();
    const a = s.access.calculate(handle, s.token, s.request(1));
    await s.host.advance(200);
    const b = s.access.calculate(handle, s.token, s.request(1));
    await s.host.advance(100);
    release();
    const [first, second] = await Promise.all([s.host.settle(a), s.host.settle(b)]);
    expect(first).toMatchObject({ ok: true, value: { joined: false, resultSequence: 1 } });
    expect(second).toMatchObject({ ok: true, value: { joined: true, resultSequence: 1 } });
    expect(s.worker.started).toBe(1);
    await s.end();
  });

  test('a write does not wait for a run: it preempts it', async () => {
    const s = start();
    const { handle, generation } = await s.open();
    const release = s.worker.hold();
    const run = s.access.calculate(handle, s.token, s.request(1));
    await s.host.advance(200);
    expect(s.worker.started).toBe(1);
    const written = await s.edit(handle, generation, 1, 3);
    expect(written).toMatchObject({ ok: true, value: { revision: 2 } });
    expect(await s.host.settle(run)).toMatchObject({ ok: false, failure: 'preempted' });
    release();
    expect(await s.calculate(handle, 2)).toMatchObject({ ok: true, value: { revision: 2 } });
    await s.end();
  });

  test('a grant revoked during the run delivers nothing', async () => {
    const s = start();
    const { handle } = await s.open();
    const own = s.f.grant(s.f.a, { operations: [...CALC_OPS] });
    const release = s.worker.hold();
    const run = s.access.calculate(handle, own, s.request(1));
    await s.host.advance(200);
    s.f.authority.revokeGrant(own);
    release();
    const result = await s.host.settle(run);
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.stage).not.toBe('admission');
    await s.end();
  });

  test('worker codes pass through, and an answer of another writer is not delivered', async () => {
    const s = start();
    const { handle } = await s.open();
    s.worker.shape((facts) => ({
      ok: false,
      code: 'mode-changed',
      revision: facts.revision,
      resultSequence: 0,
      writerToken: facts.writerToken,
      contentDigest: facts.contentDigest,
    }));
    expect(await s.calculate(handle, 1)).toEqual({
      ok: false,
      failure: 'calculation-refused',
      stage: 'execution',
      calculation: 'mode-changed',
    });
    s.worker.shape(success);
    s.alter((result) =>
      result.ok ? { ...result, reply: { ...result.reply, generation: '0f'.repeat(16) } } : result
    );
    expect(await s.calculate(handle, 1)).toMatchObject({
      ok: false,
      failure: 'session-reloaded',
    });
    s.alter((result) =>
      result.ok
        ? { ...result, reply: { ...result.reply, counts: { ...result.reply.counts, errors: 99 } } }
        : result
    );
    expect(await s.calculate(handle, 1)).toMatchObject({ ok: false, failure: 'backend-failed' });
    s.alter(() => ({ ok: false, reason: 'calculation-failed', calculation: 'unavailable' }));
    expect(await s.calculate(handle, 1)).toEqual({
      ok: false,
      failure: 'calculation-unavailable',
      stage: 'execution',
      calculation: 'unavailable',
    });
    await s.end();
  });
});
