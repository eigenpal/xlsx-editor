/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Server task 2.3: the generation bound of the command limits, and receipt snapshots whose revision
// no sequence of requests can reach. Synthetic workbooks from the fixture builder, in process.
import { describe, expect, test } from 'bun:test';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { openWriter, type WorkbookWriter } from '../../workbook-writer/writer';
import { commandLimits } from '../limits';
import { decodeSnapshot, encodeSnapshot, reachable } from '../record';
import type { EditReceipt, LogicalRevision, ReceiptSnapshot, RequestId } from '../types';
import { ReceiptWindow } from '../window';
import { commandProcessor, type CommandProcessor, type PrepareOutcome } from '../worker';
import { bytes, edit, GEN, nodeDigest, number, setValue } from './support';

const book = (): Uint8Array =>
  buildXlsx({ sheets: [{ name: 'Sheet1', rows: row(1, [c('A1', 1)]) }] });

function writerOf(data = book(), revision = 1): WorkbookWriter {
  const r = openWriter(data, revision);
  if (!r.ok) throw new Error(r.refusal);
  return r.writer;
}

const set = (id: number, base: number, n: number) =>
  bytes(edit(id, base, [setValue('A1', number(n))]));

function prepared(out: PrepareOutcome) {
  if (out.kind !== 'prepared') throw new Error(`expected prepared, got ${JSON.stringify(out)}`);
  return out;
}

/** Commits `n` edits in order and returns the processor and each receipt. */
async function run(n: number, receiptWindow = 1024) {
  const limits = commandLimits({ receiptWindow })!;
  const p = commandProcessor(writerOf(), GEN, { digest: nodeDigest, limits });
  if (p === null) throw new Error('no processor');
  const receipts: EditReceipt[] = [];
  for (let id = 1; id <= n; id += 1) {
    const out = prepared(await p.prepare(set(id, id, id * 10)));
    expect(p.confirm(id)).toBe(true);
    receipts.push(out.receipt);
  }
  return { p, receipts, limits };
}

function snapshot(revision: number, lastRequestId: number, receipts: EditReceipt[] = []) {
  return { revision: revision as LogicalRevision, lastRequestId, receipts } as ReceiptSnapshot;
}

describe('commandProcessor: generation bound', () => {
  test('refuses limits that cannot decode a command of its own generation', () => {
    expect(GEN.length).toBe(32);
    for (const max of [1, 16, 31]) {
      const limits = commandLimits({ maxGenerationLength: max });
      expect(limits).not.toBeNull();
      expect(commandProcessor(writerOf(), GEN, { limits: limits! })).toBeNull();
    }
  });

  test('admits a valid command at the exact bound and at the default bound', async () => {
    for (const limits of [commandLimits({ maxGenerationLength: 32 })!, commandLimits()!]) {
      const p: CommandProcessor | null = commandProcessor(writerOf(), GEN, {
        digest: nodeDigest,
        limits,
      });
      expect(p).not.toBeNull();
      const out = prepared(await p!.prepare(set(1, 1, 3)));
      expect(out.receipt).toMatchObject({ requestId: 1, baseRevision: 1, revision: 2 });
      expect(p!.confirm(1)).toBe(true);
      expect(p!.revision).toBe(2);
    }
  });
});

describe('receipt snapshots: reachable revisions', () => {
  test('reachable: the revision is at most one more than the number of requests', async () => {
    const { receipts } = await run(2);
    expect(reachable(1, 0, [])).toBe(true);
    expect(reachable(2, 1, [])).toBe(true);
    expect(reachable(4, 9, [])).toBe(true);
    expect(reachable(3, 1, [])).toBe(false);
    expect(reachable(2, 0, [])).toBe(false);
    expect(reachable(3, 2, receipts)).toBe(true);
    expect(reachable(3, 2, [receipts[1]!])).toBe(true);
    expect(reachable(3, 1, [{ ...receipts[1]!, requestId: 1 as RequestId }])).toBe(false);
  });

  test('refuses a checkpoint snapshot whose first receipt starts above its request', async () => {
    const { p, receipts } = await run(2);
    // The control: the true snapshot restores a processor at revision 3.
    const good = p.snapshot()!;
    expect(decodeSnapshot(good).ok).toBe(true);
    expect(commandProcessor(writerOf(book(), 3), GEN, { snapshot: good })).not.toBeNull();
    // Request 1 cannot start at revision 2: only one request can come before it, and none did.
    const bad = encodeSnapshot(snapshot(3, 1, [{ ...receipts[1]!, requestId: 1 as RequestId }]));
    expect(decodeSnapshot(bad)).toEqual({ ok: false, fault: 'sequence' });
    expect(commandProcessor(writerOf(book(), 3), GEN, { snapshot: bad })).toBeNull();
  });

  test('refuses an empty window whose revision is above its request count', () => {
    const bad = encodeSnapshot(snapshot(3, 1));
    expect(decodeSnapshot(bad)).toEqual({ ok: false, fault: 'sequence' });
    expect(commandProcessor(writerOf(book(), 3), GEN, { snapshot: bad })).toBeNull();
    const ok = encodeSnapshot(snapshot(2, 1));
    expect(decodeSnapshot(ok).ok).toBe(true);
    const p = commandProcessor(writerOf(book(), 2), GEN, { digest: nodeDigest, snapshot: ok });
    expect(p).not.toBeNull();
    expect(p!.lastRequestId).toBe(1);
  });

  test('a window with expired receipts still restores and accepts the next request', async () => {
    const { p, limits } = await run(3, 2);
    const snap = p.snapshot()!;
    const decoded = decodeSnapshot(snap, limits);
    if (!decoded.ok) throw new Error(decoded.fault);
    expect(decoded.snapshot.receipts.map((r) => r.requestId as number)).toEqual([2, 3]);
    const q = commandProcessor(writerOf(book(), 4), GEN, {
      digest: nodeDigest,
      limits,
      snapshot: snap,
    });
    expect(q).not.toBeNull();
    expect(q!.snapshot()).toEqual(snap);
    const next = prepared(await q!.prepare(set(4, 4, 7)));
    expect(next.receipt).toMatchObject({ requestId: 4, baseRevision: 4, revision: 5 });
  });

  test('ReceiptWindow.restore refuses an unreachable snapshot without the decoder', async () => {
    const { receipts } = await run(2);
    expect(ReceiptWindow.restore(GEN, snapshot(3, 1))).toEqual({ ok: false, fault: 'sequence' });
    expect(
      ReceiptWindow.restore(GEN, snapshot(3, 1, [{ ...receipts[1]!, requestId: 1 as RequestId }]))
    ).toEqual({ ok: false, fault: 'sequence' });
    const ok = ReceiptWindow.restore(GEN, snapshot(3, 2, receipts));
    expect(ok.ok && ok.window.revision).toBe(3 as LogicalRevision);
  });
});
