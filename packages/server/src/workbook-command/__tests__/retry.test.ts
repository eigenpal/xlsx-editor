/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Work check `edit.retry`: apply a retry twice in a test store. The test plays the worker side of
 * the integration with a real `WorkbookDocumentStore` and an in-memory journal. The store calls
 * stay in the test: the command boundary itself has no store effect.
 */
import { describe, expect, test } from 'bun:test';
import {
  blankWorkbook,
  readXlsx,
  saveXlsx,
  WorkbookDocumentStore,
  type XlsxPackage,
} from '@xlsx-editor.dev/core/store';
import { decodeCommand } from '../decode';
import { contentDigest } from '../digest';
import { storeOps } from '../operations';
import { decodeRecord, decodeSnapshot, encodeRecord, encodeSnapshot } from '../record';
import type { ClientCommand, EditReceipt, SessionGeneration } from '../types';
import { ReceiptWindow } from '../window';
import { bytes, edit, GEN, history, nodeDigest, number, oneCell, setValue } from './support';

function openPackage(): XlsxPackage {
  const blank = blankWorkbook('Sheet1');
  if (!blank.ok) throw new Error('no blank workbook');
  const pkg = readXlsx(blank.bytes);
  if (!pkg.ok) throw new Error('no package');
  return pkg.pkg;
}

type Reply =
  | { readonly kind: 'receipt'; readonly receipt: EditReceipt; readonly replay: boolean }
  | { readonly kind: 'refused'; readonly code: string };

/** Applies one command to the store. `changed` is whether the store revision moved. */
function apply(store: WorkbookDocumentStore, command: ClientCommand) {
  const before = store.revision;
  const result =
    command.kind === 'edit'
      ? store.transact(storeOps(command), {
          sheet: command.ops[0]!.sheet,
          ...(command.selectionBefore ? { selectionBefore: command.selectionBefore } : {}),
          ...(command.selectionAfter ? { selectionAfter: command.selectionAfter } : {}),
        })
      : command.kind === 'undo'
        ? store.undo()
        : store.redo();
  if (!result.ok) return { ok: false as const, code: result.rejection.code };
  return { ok: true as const, changed: store.revision !== before };
}

/** The worker side, as in the integration brief. */
function session(gen: SessionGeneration = GEN) {
  const store = new WorkbookDocumentStore(openPackage());
  let transactions = 0;
  store.subscribe(() => {
    transactions += 1;
  });
  const window = ReceiptWindow.open(gen);
  const journal: Uint8Array[] = [];
  async function submit(input: unknown): Promise<Reply> {
    const decoded = decodeCommand(bytes(input));
    if (!decoded.ok) return { kind: 'refused', code: decoded.code };
    const env = decoded.envelope;
    const digest = await contentDigest(env.canonical, nodeDigest);
    if (!digest.ok) return { kind: 'refused', code: digest.code };
    const pre = window.preflight(env, digest.digest);
    if (!pre.ok) return { kind: 'refused', code: pre.code };
    if (pre.kind === 'duplicate') return { kind: 'receipt', receipt: pre.receipt, replay: true };
    const applied = apply(store, env.command);
    if (!applied.ok) {
      window.release(pre.ticket);
      return { kind: 'refused', code: `store:${applied.code}` };
    }
    const receipt = window.receiptFor(pre.ticket, applied.changed);
    const record = encodeRecord(receipt, env);
    if (!record.ok) throw new Error('too large');
    journal.push(record.bytes);
    window.commit(pre.ticket, receipt);
    return { kind: 'receipt', receipt, replay: false };
  }
  return { store, window, journal, submit, transactions: () => transactions };
}

describe('edit.retry', () => {
  test('a retry of an accepted request after a later edit returns its receipt and applies once', async () => {
    const s = session();
    const x = edit(1, 1, [setValue('B2', number(41))]);
    const first = await s.submit(x);
    expect(first).toMatchObject({
      kind: 'receipt',
      replay: false,
      receipt: { revision: 2, outcome: 'accepted' },
    });
    await s.submit(edit(2, 2, [setValue('B2', number(50))]));
    const storeRevision = s.store.revision;
    const retry = await s.submit(x);
    expect(retry).toEqual({
      kind: 'receipt',
      receipt: (first as { receipt: EditReceipt }).receipt,
      replay: true,
    });
    // Twice: still one transaction for x.
    expect(await s.submit(x)).toMatchObject({ replay: true });
    expect(s.transactions()).toBe(2);
    expect(s.window.counters().receiptHits).toBe(2);
    expect(s.store.revision).toBe(storeRevision);
    expect(s.journal.length).toBe(2);
  });

  test('a value that the cell already holds is a journaled no-op', async () => {
    const s = session();
    await s.submit(edit(1, 1, [setValue('B2', number(41))]));
    const before = s.store.revision;
    const same = await s.submit(edit(2, 2, [setValue('B2', number(41))]));
    expect(s.store.revision).toBe(before);
    expect(same).toMatchObject({
      kind: 'receipt',
      receipt: { revision: 2, baseRevision: 2, outcome: 'no-op' },
    });
    expect(s.journal.length).toBe(2);
    expect(s.window.revision).toBe(2 as never);
  });

  test('a store refusal uses no id and no revision', async () => {
    const s = session();
    const missing = await s.submit(edit(1, 1, [setValue('A1', number(1), 'Nope')]));
    expect(missing).toEqual({ kind: 'refused', code: 'store:unknown-sheet' });
    expect(s.window.lastRequestId).toBe(0);
    expect(await s.submit(edit(1, 1, [setValue('A1', number(1))]))).toMatchObject({
      kind: 'receipt',
      receipt: { requestId: 1 },
    });
  });

  test('undo and redo are journaled commands; replay rebuilds content, history and receipts', async () => {
    const s = session();
    const start = encodeSnapshot(s.window.snapshot());
    const sel = oneCell(1, 1);
    await s.submit(
      edit(1, 1, [setValue('B2', number(41))], { selectionBefore: sel, selectionAfter: sel })
    );
    await s.submit(edit(2, 2, [setValue('B2', { type: 'string', value: '\uFEFF41' })]));
    await s.submit(edit(3, 3, [setValue('C3', { type: 'date', iso: '2024-03-01' })]));
    expect(await s.submit(history('undo', 4, 4))).toMatchObject({
      receipt: { kind: 'undo', revision: 5 },
    });
    expect(await s.submit(history('undo', 5, 5))).toMatchObject({
      receipt: { kind: 'undo', revision: 6 },
    });
    expect(await s.submit(history('redo', 6, 6))).toMatchObject({
      receipt: { kind: 'redo', revision: 7 },
    });
    await s.submit(edit(7, 7, [setValue('C3', { type: 'date', iso: '2024-03-01' })]));

    // Recovery: a fresh store from the same checkpoint, the snapshot, then the journal in order.
    const store = new WorkbookDocumentStore(openPackage());
    const snap = decodeSnapshot(start);
    if (!snap.ok) throw new Error(snap.fault);
    const restored = ReceiptWindow.restore(GEN, snap.snapshot);
    if (!restored.ok) throw new Error(restored.fault);
    for (const bytesOfRecord of s.journal) {
      const rec = await decodeRecord(bytesOfRecord, nodeDigest);
      if (!rec.ok) throw new Error(rec.fault);
      const applied = apply(store, rec.record.command);
      if (!applied.ok) throw new Error(applied.code);
      expect(applied.changed ? 'accepted' : 'no-op').toBe(rec.record.receipt.outcome);
      const done = restored.window.replay(rec.record);
      if (!done.ok) throw new Error(done.fault);
    }
    expect(saveXlsx(store.package)).toEqual(saveXlsx(s.store.package));
    expect(store.canUndo).toBe(s.store.canUndo);
    expect(store.canRedo).toBe(s.store.canRedo);
    expect(store.selectionForUndo()).toEqual(s.store.selectionForUndo());
    expect(restored.window.revision).toBe(s.window.revision);
    expect(encodeSnapshot(restored.window.snapshot())).toEqual(encodeSnapshot(s.window.snapshot()));
    // The undo of the first edit is still possible after recovery, as before.
    store.undo();
    s.store.undo();
    expect(saveXlsx(store.package)).toEqual(saveXlsx(s.store.package));
  });

  test('internal operations never reach the store', async () => {
    const s = session();
    for (const op of [
      { op: 'setFullCalcOnLoad' },
      { op: 'dropCalcChain' },
      { op: 'restoreRow', sheet: 'Sheet1', row: 0, node: null },
    ])
      expect(await s.submit(edit(1, 1, [op]))).toEqual({
        kind: 'refused',
        code: 'internal-operation',
      });
    expect(s.transactions()).toBe(0);
    expect(s.window.lastRequestId).toBe(0);
  });
});
