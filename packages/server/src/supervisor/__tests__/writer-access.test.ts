/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// End-to-end through the host adapter, authority, supervisor, real codecs and an in-process
// worker. The writer must remain usable after a cancelled edit and an uncertain response.
// Cell B2 is a numeric x:c (CT_Cell, ECMA-376 Part 1, 18.3.1.4).
import { expect, test } from 'bun:test';
import { fixture } from '../../authority/__tests__/support';
import { attachWorkbookEdits } from '../../workbook-access/supervised-edits';
import {
  WRITER_LIMITS,
  AREA_ALL,
  cellsOf,
  editCommand,
  input,
  writerBook,
  writerHost,
} from './writer-host';

async function start(limits = WRITER_LIMITS) {
  const handed: number[] = [];
  const host = writerHost({
    limits,
    handoff: async ({ checkpoint }) => {
      if (checkpoint) handed.push(checkpoint.revision);
      return { kind: 'handed-off' };
    },
  });
  const f = fixture();
  const access = attachWorkbookEdits(f.authority, host.supervisor);
  const token = f.grant(f.a, { operations: ['workbook.read', 'workbook.edit'] });
  const opened = await host.settle(
    access.open({
      token,
      tenant: f.a.tenant,
      principal: 'user-1',
      document: f.a.document,
      upload: input(writerBook()),
    })
  );
  if (!opened.ok) throw new Error(opened.failure);
  const { handle } = opened.value;
  return {
    host,
    access,
    async verify(revision: number, value: number) {
      const read = await host.settle(
        access.read(handle, token, {
          revision,
          generation: 0,
          sheet: 0,
          area: AREA_ALL,
          maxCells: 32,
          after: null,
        })
      );
      expect(read).toMatchObject({ ok: true, value: { revision } });
      if (read.ok) expect(cellsOf(read.value.page)).toEqual({ A1: 1, B2: value });
    },
    write(requestId: number, baseRevision: number, value: number) {
      return access.write(
        handle,
        token,
        editCommand({
          requestId,
          generation: handle.generation,
          baseRevision,
          cells: [['B2', value]],
        })
      );
    },
    async stop() {
      await host.settle(access.close(handle));
      await host.settle(host.supervisor.close());
      expect(f.authority.counters().activeDecisions).toBe(0);
      return handed;
    },
  };
}

for (const mode of ['storage', 'record'] as const) {
  test(`a ${mode} refusal never starts a commit or blocks the next read`, async () => {
    const limits = {
      ...WRITER_LIMITS,
      residency: {
        ...WRITER_LIMITS.residency,
        ...(mode === 'storage' ? { idleStorageBytes: 3805 } : { ioChunkBytes: 465 }),
      },
    };
    const { host, access, verify, write, stop } = await start(limits);
    try {
      expect(await host.settle(write(1, 1, 31))).toMatchObject({
        ok: true,
        value: { revision: 2 },
      });
      const checks = access.counters().edits!.commitChecks;
      for (let i = 0; i < 3; i++) {
        const result = await host.settle(write(2, 2, 9999));
        expect(result).toEqual({ ok: false, failure: 'write-capacity', stage: 'execution' });
        expect(access.counters().edits!.commitChecks).toBe(checks);
        await verify(2, 31);
      }
      expect(await host.settle(write(1, 1, 31))).toMatchObject({
        ok: true,
        value: { answer: { kind: 'duplicate' } },
      });
      expect(host.supervisor.counters().residency.workerLosses).toBe(0);
    } finally {
      await stop();
    }
  });
}

for (const phase of ['cancel', 'sync', 'confirm'] as const) {
  test(`an immediate retry waits for the worker after a ${phase} interruption`, async () => {
    const { host, verify, write, stop } = await start();
    try {
      expect(await host.settle(write(1, 1, 7))).toMatchObject({ ok: true, value: { revision: 2 } });
      const worker = host.exec.workers.at(-1)!;
      const close = worker.close.bind(worker);
      worker.close = async () => {
        await new Promise<void>((resolve) => host.clock.schedule(100, resolve));
        return close();
      };
      if (phase === 'cancel') worker.pair.hold('b', true);
      if (phase === 'sync') host.store.failNextSync = true;
      if (phase === 'confirm') {
        let calls = 0;
        const begin = worker.begin.bind(worker);
        worker.begin = async (request) =>
          ++calls === 2 ? { ok: false, reason: 'not-idle' } : begin(request);
      }
      const pending = write(2, 2, phase === 'cancel' ? 8 : 11);
      if (phase === 'cancel') {
        await host.advance(50);
        expect(worker.pair.queuedBytes('b')).toBeGreaterThan(0);
      }
      const next = write(2, 2, 11);
      if (phase === 'cancel') {
        expect(host.supervisor.cancel(1, 2)).toBe(true);
        worker.pair.hold('b', false);
      }
      expect(await host.settle(pending)).toMatchObject({
        ok: false,
        failure: phase === 'cancel' ? 'cancelled' : 'uncertain',
      });
      expect(await host.settle(next)).toMatchObject({
        ok: true,
        value: { revision: 3, answer: { kind: phase === 'confirm' ? 'duplicate' : 'committed' } },
      });
      await verify(3, 11);
      expect(await host.settle(write(2, 2, 11))).toMatchObject({
        ok: true,
        value: { answer: { kind: 'duplicate' } },
      });
      expect(host.supervisor.counters().residency.workerLosses).toBe(phase === 'cancel' ? 0 : 1);
    } finally {
      await stop();
    }
  });
}

for (const held of ['a', 'b'] as const) {
  test(`cancel before delivery on link ${held} twice, then read the last commit and write again`, async () => {
    const { host, verify, write, stop } = await start();
    try {
      expect(await host.settle(write(1, 1, 7))).toMatchObject({ ok: true, value: { revision: 2 } });
      for (let i = 0; i < 2; i++) {
        const worker = host.exec.workers.at(-1)!;
        worker.pair.hold(held, true);
        const pending = write(2, 2, 8 + i);
        await host.advance(50);
        expect(worker.pair.queuedBytes(held)).toBeGreaterThan(0);
        // Request 1 edited the file. Each iteration sends a write and then a read.
        expect(host.supervisor.cancel(1, 2 + 2 * i)).toBe(true);
        worker.pair.hold(held, false);
        expect(await host.settle(pending)).toMatchObject({ ok: false, failure: 'cancelled' });
        await host.advance(100);
        await verify(2, 7);
      }
      expect(host.supervisor.counters().residency.workerLosses).toBe(0);
      expect(await host.settle(write(2, 2, 17))).toMatchObject({
        ok: true,
        value: { revision: 3 },
      });
      await verify(3, 17);
    } finally {
      await stop();
    }
  });
}

for (const priorLoss of [false, true]) {
  test(`the worker exits during a successful sync, prior loss ${priorLoss}`, async () => {
    const { host, verify, write, stop } = await start();
    let handoff: number[];
    try {
      if (priorLoss) {
        host.exec.workers[0]!.crash();
        await host.advance(100);
        await verify(1, 2);
      }
      const worker = host.exec.workers.at(-1)!;
      const sync = host.store.sync.bind(host.store);
      let first = true;
      host.store.sync = async () => {
        await sync();
        if (first) {
          first = false;
          worker.crash();
        }
      };
      const pending = write(1, 1, 7);
      const retry = write(1, 1, 7);
      expect(await host.settle(pending)).toMatchObject({ ok: false, failure: 'uncertain' });
      expect(await host.settle(retry)).toMatchObject({
        ok: true,
        value: { revision: 2, answer: { kind: 'duplicate', receipt: { revision: 2 } } },
      });
      await verify(2, 7);
      expect(host.supervisor.counters().residency.workerLosses).toBe(priorLoss ? 2 : 1);
    } finally {
      handoff = await stop();
    }
    expect(handoff).toEqual([2]);
  });
}
