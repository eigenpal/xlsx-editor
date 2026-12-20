/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// One expiry rule for a request id (server task 2.3; design section 2, "Durable edits", retry).
// The worker keeps the receipt window of the durable journal, which the open header states, so a
// request id that the journal dropped is `request-expired` for an exact retry and for a changed
// one alike: in the live worker, after a worker loss (journal replay) and after an eviction
// (checkpoint snapshot and restore). Two journal widths: 8 receipts (512-byte chunks), and more
// than the nine requests (1,024-byte chunks), where request 1 keeps its receipt. The attached
// host over the fake executor with the production writer handlers. Synthetic workbook only.
import { describe, expect, test } from 'bun:test';
import { fixture } from '../../authority/__tests__/support';
import { MAX_RECEIPTS } from '../../journal/frame';
import { journalLimits } from '../../journal/limits';
import { attachWorkbookEdits } from '../../workbook-access/supervised-edits';
import { OPEN_MAX_RECEIPT_WINDOW } from '../../workbook-wire/open-frame';
import {
  AREA_ALL,
  WRITER_LIMITS,
  cellsOf,
  editCommand,
  input,
  redoCommand,
  undoCommand,
  writerBook,
  writerHost,
} from './writer-host';

async function attached(ioChunkBytes: number) {
  const limits = {
    ...WRITER_LIMITS,
    residency: {
      ...WRITER_LIMITS.residency!,
      activeStorageBytes: 10_240,
      idleStorageBytes: 10_240,
      ioChunkBytes,
    },
  };
  const h = writerHost({ limits });
  const f = fixture();
  const access = attachWorkbookEdits(f.authority, h.supervisor);
  const token = f.grant(f.a, { operations: ['workbook.read', 'workbook.edit'] as const });
  const opened = await h.settle(
    access.open({
      token,
      tenant: f.a.tenant,
      principal: 'user-1',
      document: f.a.document,
      upload: input(writerBook()),
    })
  );
  if (!opened.ok) throw new Error(`open: ${opened.failure}`);
  const { handle } = opened.value;
  const generation = handle.generation;
  const send = async (bytes: Uint8Array) => {
    const r = await h.settle(access.write(handle, token, bytes));
    if (!r.ok) throw new Error(`write: ${r.failure}`);
    return r.value.answer;
  };
  const edit = (requestId: number, baseRevision: number, n: number) =>
    editCommand({ generation, requestId, baseRevision, cells: [['B2', n]] });
  const read = async (revision: number) => {
    const r = await h.settle(
      access.read(handle, token, {
        revision,
        generation: 0,
        sheet: 0,
        area: AREA_ALL,
        maxCells: 32,
        after: null,
      })
    );
    if (!r.ok) throw new Error(`read: ${r.failure}`);
    return cellsOf(r.value.page);
  };
  const close = async () => {
    await h.settle(access.close(handle));
    await h.settle(h.supervisor.close());
    expect(f.authority.counters().activeDecisions).toBe(0);
  };
  return { h, send, edit, read, generation, close };
}

/** The code of a refused answer, or the answer kind. */
const kindOf = (a: { kind: string; code?: string }) => (a.kind === 'refused' ? a.code : a.kind);

describe('the receipt window of an editable worker', () => {
  test('is the receipt bound of the journal, within the bound of the open header', () => {
    expect(OPEN_MAX_RECEIPT_WINDOW).toBe(MAX_RECEIPTS);
    expect(journalLimits(512)?.receiptLimit).toBe(8);
    expect(journalLimits(1024)?.receiptLimit).toBeGreaterThan(9);
  });

  for (const [ioChunkBytes, expired] of [
    [512, true],
    [1024, false],
  ] as const)
    test(`gives one answer for request 1 after nine edits, ${ioChunkBytes}-byte chunks`, async () => {
      const s = await attached(ioChunkBytes);
      try {
        for (let id = 1; id <= 9; id++)
          expect(await s.send(s.edit(id, id, 30 + id))).toMatchObject({
            kind: 'committed',
            receipt: { revision: id + 1 },
          });
        const seen: Record<string, [string | undefined, string | undefined]> = {};
        for (const stage of ['live', 'recover', 'restore'] as const) {
          if (stage === 'recover') s.h.exec.workers.at(-1)!.crash();
          if (stage === 'restore') s.h.exec.workers.at(-1)!.pressure = 'recycle-soon';
          await s.h.advance(200);
          const same = await s.send(s.edit(1, 1, 31));
          const changed = await s.send(s.edit(1, 1, 77));
          seen[stage] = [kindOf(same), kindOf(changed)];
          // Request 2 keeps its receipt in both widths: the control.
          expect(await s.send(s.edit(2, 2, 32))).toMatchObject({
            kind: 'duplicate',
            receipt: { revision: 3 },
          });
          expect(await s.send(s.edit(2, 2, 77))).toMatchObject({
            kind: 'refused',
            code: 'request-reused',
            revision: 10,
          });
          // Nothing applied: B2 holds the ninth edit.
          expect(await s.read(10)).toEqual({ A1: 1, B2: 39 });
        }
        const want: [string, string] = expired
          ? ['request-expired', 'request-expired']
          : ['duplicate', 'request-reused'];
        expect(seen).toEqual({ live: want, recover: want, restore: want });
        // The session goes on: an edit, its undo and its redo.
        expect(await s.send(s.edit(10, 10, 40))).toMatchObject({
          kind: 'committed',
          receipt: { revision: 11 },
        });
        expect(
          await s.send(undoCommand({ generation: s.generation, requestId: 11, baseRevision: 11 }))
        ).toMatchObject({ kind: 'committed', receipt: { revision: 12 } });
        expect(
          await s.send(redoCommand({ generation: s.generation, requestId: 12, baseRevision: 12 }))
        ).toMatchObject({ kind: 'committed', receipt: { revision: 13 } });
        expect(await s.read(13)).toEqual({ A1: 1, B2: 40 });
        expect(s.h.supervisor.counters().residency.workerLosses).toBe(1);
      } finally {
        await s.close();
      }
    });
});
