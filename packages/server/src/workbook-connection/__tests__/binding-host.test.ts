/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The bound bridge end to end (server task 5.1): client messages through `bindWorkbookConnection`
// into the supervised edit facade (`attachWorkbookEdits`), the real host authority of the test
// fixture, and the real supervisor of `writer-host.ts` with the production writer handlers,
// `calculate` included, in-process (no worker process). The input is the repository fixture
// `fixtures/items/items-manual.xlsx`: B2 2 → 4 in manual mode gives D2 20 and D4 41 after one
// explicit calculation; D3 stays 21. Values of `x:c` (`CT_Cell`, ECMA-376 Part 1, 18.3.1.4) and
// the cached `x:v` of each formula (18.3.1.96).
import { describe, expect, test } from 'bun:test';
import { createHash } from 'node:crypto';
import { readFileSync, statSync } from 'node:fs';
import { join } from 'node:path';
import { fixture } from '../../authority/__tests__/support';
import type { DocumentOperation } from '../../authority/types';
import { input } from '../../supervisor/__tests__/writer-host';
import { calculationWriterHost } from '../../supervisor/__tests__/calculation-writer-host';
import { attachWorkbookEdits } from '../../workbook-access/supervised-edits';
import { bindWorkbookConnection, type BindingFacade } from '../binding/binding';
import type { BridgeCell, BridgeHostMessage } from '../contract';
import { ManualScheduler } from './harness';

const PATH = join(import.meta.dir, '../../../../../fixtures/items/items-manual.xlsx');
/** The digest of the committed fixture: a changed input is a different case. */
const DIGEST = '34e9cf8b6d2172489b3b0d1a10e08b087bead8cabcfeb2bd4e875b34e946b8d3';
const AREA = { top: 0, left: 0, bottom: 3, right: 3 };
const OPS: readonly DocumentOperation[] = ['workbook.read', 'workbook.edit', 'workbook.calculate'];

function itemsBytes(): Uint8Array {
  // A bounded read of one small committed file.
  if (statSync(PATH).size > 16 * 1024) throw new Error('fixture size');
  const bytes = new Uint8Array(readFileSync(PATH));
  if (createHash('sha256').update(bytes).digest('hex') !== DIGEST) throw new Error('fixture');
  return bytes;
}

async function start(operations: readonly DocumentOperation[] = OPS) {
  const host = calculationWriterHost({ extra: (w) => ({ calculate: w.calculate }) });
  const f = fixture();
  const edits = attachWorkbookEdits(f.authority, host.supervisor);
  const token = f.grant(f.a, { operations: [...operations] });
  const opened = await host.settle(
    edits.open({
      token,
      tenant: f.a.tenant,
      principal: 'user-1',
      document: f.a.document,
      upload: input(itemsBytes()),
    })
  );
  if (!opened.ok) throw new Error(`open: ${opened.failure}`);
  const { handle, revision, summary } = opened.value;
  const sent: BridgeHostMessage[] = [];
  const facade: BindingFacade & { calls: Record<string, number> } = {
    calls: { read: 0, write: 0, calculate: 0 },
    read: (...a) => ((facade.calls.read += 1), edits.read(...a)),
    write: (...a) => ((facade.calls.write += 1), edits.write(...a)),
    calculate: (...a) => ((facade.calls.calculate += 1), edits.calculate(...a)),
  };
  const grants: string[] = [];
  const connection = bindWorkbookConnection({
    edits: facade,
    handle,
    generation: handle.generation,
    revision,
    summary,
    sheets: ['Items'],
    mode: 'manual',
    grant: () => (grants.push('grant'), token),
    send: (m) => sent.push(structuredClone(m)),
    scheduler: new ManualScheduler(),
  });
  const gen = handle.generation;
  const bridge = connection.bridge;
  async function send(m: object) {
    bridge.receive(m);
    await host.settle(bridge.settled());
  }
  /** Reads one whole view: acknowledges each page until the last. */
  async function view(viewId: number, rev: number): Promise<BridgeCell[]> {
    await send({
      kind: 'view',
      generation: gen,
      revision: rev,
      viewId,
      sheet: 'Items',
      range: AREA,
      credit: 4,
    });
    const cells: BridgeCell[] = [];
    for (let next = 0; next < 16;) {
      const page = sent.find(
        (m) => m.kind === 'page' && m.viewId === viewId && m.sequence === next
      );
      if (!page || page.kind !== 'page') throw new Error(`no page ${viewId}:${next}`);
      cells.push(...page.cells);
      if (page.last) return cells;
      await send({ kind: 'page-ack', generation: gen, viewId, runId: page.runId, sequence: next });
      next += 1;
    }
    throw new Error('no last page');
  }
  const edit = (requestId: number, baseRevision: number, value: number) => ({
    kind: 'command',
    generation: gen,
    requestId,
    baseRevision,
    command: {
      kind: 'edit',
      ops: [{ op: 'setCellValue', sheet: 'Items', ref: 'B2', value: { type: 'number', value } }],
      selectionBefore: null,
      selectionAfter: null,
    },
  });
  const step = (kind: 'undo' | 'redo', requestId: number, baseRevision: number) => ({
    kind: 'command',
    generation: gen,
    requestId,
    baseRevision,
    command: { kind },
  });
  return {
    host,
    f,
    edits,
    facade,
    connection,
    bridge,
    sent,
    gen,
    token,
    grants,
    send,
    view,
    edit,
    step,
    last: () => sent.at(-1),
    async stop() {
      connection.dispose();
      await host.settle(edits.close(handle));
      await host.settle(host.supervisor.close());
      expect(f.authority.counters().activeDecisions).toBe(0);
    },
  };
}

/** B2 and the totals D2:D4, as text and state. */
const show = (cells: readonly BridgeCell[]) => {
  const at = (row: number, col: number) => cells.find((c) => c.row === row && c.col === col);
  return {
    B2: at(1, 1)?.text,
    D: [1, 2, 3].map((row) => [at(row, 3)?.text, at(row, 3)?.state]),
  };
};

describe('the bound bridge over the supervised facade', () => {
  test('read, edit, duplicate, explicit calculation, undo and redo of the quantity case', async () => {
    const s = await start();
    await s.send({ kind: 'hello', generation: null, lastRequestId: 0 });
    expect(s.last()).toEqual({
      kind: 'opened',
      generation: s.gen,
      revision: 1,
      lastRequestId: 0,
      oldestRequestId: 0,
      receipts: [],
      calculation: 'stored',
    });
    expect(show(await s.view(1, 1))).toEqual({
      B2: '2',
      D: [
        ['10', 'stored'],
        ['21', 'stored'],
        ['31', 'stored'],
      ],
    });

    // B2 2 → 4: a receipt; the retry is the writer's duplicate, applied once.
    await s.send(s.edit(1, 1, 4));
    expect(s.last()).toMatchObject({
      kind: 'receipt',
      duplicate: false,
      receipt: { requestId: 1, baseRevision: 1, revision: 2, outcome: 'accepted' },
    });
    await s.send(s.edit(1, 1, 4));
    expect(s.last()).toMatchObject({ kind: 'receipt', duplicate: true, receipt: { revision: 2 } });
    await s.send({ kind: 'hello', generation: s.gen, lastRequestId: 1 });
    expect(s.last()).toMatchObject({
      kind: 'opened',
      revision: 2,
      lastRequestId: 1,
      calculation: 'stale',
    });
    // Manual mode: the stored totals of revision 2, stale. No calculation ran.
    expect(show(await s.view(2, 2))).toEqual({
      B2: '4',
      D: [
        ['10', 'stale'],
        ['21', 'stale'],
        ['31', 'stale'],
      ],
    });
    expect(s.facade.calls.calculate).toBe(0);

    // One explicit calculation of revision 2: queued, calculating, current; then proven totals.
    await s.send({
      kind: 'calculate',
      generation: s.gen,
      revision: 2,
      scope: { kind: 'workbook' },
    });
    expect(s.sent.filter((m) => m.kind === 'calculation')).toEqual([
      { kind: 'calculation', generation: s.gen, revision: 2, runId: 1, state: 'queued' },
      { kind: 'calculation', generation: s.gen, revision: 2, runId: 1, state: 'calculating' },
      { kind: 'calculation', generation: s.gen, revision: 2, runId: 1, state: 'current' },
    ]);
    expect(show(await s.view(3, 2))).toEqual({
      B2: '4',
      D: [
        ['20', 'current'],
        ['21', 'current'],
        ['41', 'current'],
      ],
    });
    expect(s.facade.calls.calculate).toBe(1);

    // Undo: revision 3, B2 back to 2, the totals the file's stored values again, stale.
    await s.send(s.step('undo', 2, 2));
    expect(s.last()).toMatchObject({ kind: 'receipt', receipt: { requestId: 2, revision: 3 } });
    await s.send({ kind: 'hello', generation: s.gen, lastRequestId: 2 });
    expect(show(await s.view(4, 3))).toEqual({
      B2: '2',
      D: [
        ['10', 'stale'],
        ['21', 'stale'],
        ['31', 'stale'],
      ],
    });
    // Redo: revision 4, B2 = 4 again; a retry of the undo is its duplicate, not a second undo.
    await s.send(s.step('redo', 3, 3));
    expect(s.last()).toMatchObject({ kind: 'receipt', receipt: { requestId: 3, revision: 4 } });
    await s.send(s.step('undo', 2, 2));
    expect(s.last()).toMatchObject({
      kind: 'receipt',
      duplicate: true,
      receipt: { requestId: 2, revision: 3 },
    });
    await s.send({ kind: 'hello', generation: s.gen, lastRequestId: 3 });
    expect(s.last()).toMatchObject({
      kind: 'opened',
      revision: 4,
      lastRequestId: 3,
      oldestRequestId: 1,
    });
    expect(show(await s.view(5, 4)).B2).toBe('4');

    // No client message holds the grant or the writer token; counters hold counts only.
    const wire = JSON.stringify(s.sent);
    expect(wire.includes(s.token)).toBe(false);
    expect(wire.includes('writerToken')).toBe(false);
    expect(Object.values(s.bridge.counters()).every(Number.isSafeInteger)).toBe(true);
    expect(s.connection.counters()).toEqual({
      calculations: 1,
      calculationRetries: 0,
      calculationRefusals: 0,
      unpublished: 0,
    });
    await s.stop();
  });

  test('a calculation without the calculate operation is refused as forbidden', async () => {
    const s = await start(['workbook.read', 'workbook.edit']);
    await s.send({
      kind: 'calculate',
      generation: s.gen,
      revision: 1,
      scope: { kind: 'workbook' },
    });
    expect(s.last()).toEqual({
      kind: 'calculation',
      generation: s.gen,
      revision: 1,
      runId: 1,
      state: 'failed',
      reason: 'forbidden',
    });
    // The view still shows the stored values.
    expect(show(await s.view(1, 1)).D[2]).toEqual(['31', 'stored']);
    await s.stop();
  });

  test('a sheet scope names the ordinal of the caller map; an unknown sheet runs nothing', async () => {
    const s = await start();
    await s.send({
      kind: 'calculate',
      generation: s.gen,
      revision: 1,
      scope: { kind: 'sheet', sheet: 'Nope' },
    });
    expect(s.last()).toMatchObject({ kind: 'calculation', state: 'failed', reason: 'unavailable' });
    expect(s.facade.calls.calculate).toBe(0);
    await s.send({
      kind: 'view',
      generation: s.gen,
      revision: 1,
      viewId: 1,
      sheet: 'Nope',
      range: AREA,
      credit: 4,
    });
    expect(s.last()).toMatchObject({ kind: 'view-refused', code: 'unknown-sheet' });
    expect(s.facade.calls.read).toBe(0);
    await s.stop();
  });

  test('a lost grant at use time is a denial; nothing reaches the facade after it', async () => {
    const s = await start();
    const calls = { ...s.facade.calls };
    (s.connection as unknown as { bridge: { revoke(c: string): void } }).bridge.revoke('revoked');
    await s.send(s.edit(1, 1, 4));
    expect(s.sent).toEqual([{ kind: 'denied', code: 'revoked' }]);
    expect(s.facade.calls).toEqual(calls);
    await s.stop();
  });
});
