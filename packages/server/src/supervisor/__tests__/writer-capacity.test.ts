/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The last durable cell and receipt must survive a full journal, even when
// the worker has to restart or retains more receipts than the journal.
// B2 is a numeric x:c (CT_Cell, ECMA-376 Part 1, 18.3.1.4).
import { expect, test } from 'bun:test';
import { journalLimits } from '../../journal/limits';
import {
  writerHost,
  writerBook,
  cellsOf,
  WRITER_LIMITS,
  WRITER_KEY,
  editCommand,
} from './writer-host';

const limits = (idleStorageBytes: number, ioChunkBytes: number) => ({
  ...WRITER_LIMITS,
  residency: {
    ...WRITER_LIMITS.residency,
    activeStorageBytes: 10240,
    idleStorageBytes,
    ioChunkBytes,
  },
});

type Host = ReturnType<typeof writerHost>;

async function start(host: Host) {
  const first = await host.open(writerBook());
  if (!first.ok || !first.value.writerGeneration) throw new Error('open');
  const generation = first.value.writerGeneration;
  return (id: number) =>
    host.write(
      editCommand({
        generation,
        requestId: id,
        baseRevision: id,
        cells: [['B2', 30 + id]],
      }),
      generation
    );
}

for (const chunk of [512, 1024]) {
  test(`retry request 1 after nine edits with ${chunk}-byte journal reads`, async () => {
    const host = writerHost({ limits: limits(10240, chunk) });
    try {
      const write = await start(host);
      expect(journalLimits(chunk)?.receiptLimit).toBe(chunk === 512 ? 8 : 19);
      for (let i = 1; i <= 9; i++) {
        expect(await write(i)).toMatchObject({
          ok: true,
          answer: { kind: 'committed', receipt: { revision: i + 1 } },
        });
      }
      for (let i = 0; i < 3; i++) {
        const expected =
          chunk === 512
            ? { kind: 'refused', code: 'request-expired', revision: 10 }
            : { kind: 'duplicate', receipt: { revision: 2, requestId: 1 } };
        expect(await write(1)).toMatchObject({
          ok: true,
          answer: expected,
          summary: { revision: 10 },
        });
        expect(await write(2)).toMatchObject({
          ok: true,
          answer: { kind: 'duplicate', receipt: { revision: 3 } },
        });
        expect(cellsOf((await host.view(10)).page)).toEqual({ A1: 1, B2: 39 });
      }
      expect(host.supervisor.counters().residency.workerLosses).toBe(0);
    } finally {
      await host.settle(host.supervisor.close());
    }
  });
}

for (const phase of ['denied', 'discard'] as const) {
  test(`a full journal still serves the durable edit and receipt after repeated ${phase} attempts`, async () => {
    // The test workbook and edit occupy 3693 bytes, leaving room for two
    // 48-byte fences but no new edit. The generation does not change.
    const host = writerHost({ limits: limits(3805, 1024) });
    try {
      const write = await start(host);
      expect(await write(1)).toMatchObject({
        ok: true,
        answer: { kind: 'committed', receipt: { revision: 2 } },
      });
      if (phase === 'denied') {
        host.exec.workers.at(-1)!.crash();
        await host.advance(100);
      }
      for (let i = 0; i < 6; i++) {
        if (phase === 'denied') {
          const denied = await host.settle(
            host.supervisor.open({ ...WRITER_KEY, checkExecution: () => false })
          );
          expect(denied.ok).toBe(false);
          continue;
        }
        expect(await write(2)).toEqual({ ok: false, reason: 'write-capacity', revision: 2 });
        await host.advance(100);
        expect(await host.open()).toMatchObject({ ok: true, value: { workbook: { revision: 2 } } });
        expect(await write(1)).toMatchObject({
          ok: true,
          answer: { kind: 'duplicate', receipt: { revision: 2 } },
        });
      }
      expect(await host.open()).toMatchObject({ ok: true, value: { workbook: { revision: 2 } } });
      expect(cellsOf((await host.view(2)).page)).toEqual({ A1: 1, B2: 31 });
      expect(await write(1)).toMatchObject({
        ok: true,
        answer: { kind: 'duplicate', receipt: { revision: 2 } },
      });
      expect(host.supervisor.counters().residency.workerLosses).toBe(phase === 'denied' ? 1 : 0);
    } finally {
      await host.settle(host.supervisor.close());
    }
  });
}
