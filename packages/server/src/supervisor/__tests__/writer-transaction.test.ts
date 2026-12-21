/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Editable sessions through the whole supervisor (server task 2.3): open from a guarded upload
// into a durable journal, reads of committed revisions, durable writes with exactly-once retries,
// eviction, worker loss, restore and recovery from the journal. The production writer handlers
// run in the normal capsule of the fake executor; storage is a memory region store. Small
// synthetic workbooks only (`writer-host.ts`).
import { describe, expect, test } from 'bun:test';
import {
  type WriterHost,
  cellsOf,
  editCommand,
  rawCommand,
  redoCommand,
  undoCommand,
  writerBook,
  writerHost,
} from './writer-host';

describe('editable sessions: open and read', () => {
  test('a new session opens from its upload with a writer generation and reads revision 1', async () => {
    const host = writerHost();
    const opened = await host.open(writerBook());
    if (!opened.ok) throw new Error(JSON.stringify(opened));
    expect(opened.value.mode).toBe('new');
    expect(opened.value.workbook).toMatchObject({ revision: 1, evaluations: 0, sheets: 1 });
    expect(opened.value.writerGeneration).toMatch(/^[0-9a-f]{32}$/);
    const read = await host.view(1);
    expect(read.sent).toMatchObject({ ok: true });
    expect(read.ended?.cause).toBe('completed');
    expect(cellsOf(read.page)).toEqual({ A1: 1, B2: 2 });
    // The worker opened through the journal stream and published one writer.
    expect(host.workers[0]!.counters()).toMatchObject({ opens: 1, openRefusals: 0 });
    await host.settle(host.supervisor.close());
  });

  test('two sessions get distinct generations; a read of another revision is refused', async () => {
    const host = writerHost();
    const a = await host.open(writerBook());
    const b = await host.open(writerBook(), { tenant: 7, workbook: 71, session: 702 });
    if (!a.ok || !b.ok) throw new Error('open');
    expect(a.value.writerGeneration).not.toBe(b.value.writerGeneration);
    const stale = await host.view(2);
    expect(stale.sent).toMatchObject({ ok: false, reason: 'revision-mismatch' });
    expect(stale.page).toBeUndefined();
    await host.settle(host.supervisor.close());
  });
});

/** A host with one open session: its generation and helpers bound to it. */
async function opened() {
  const host = writerHost();
  const out = await host.open(writerBook());
  if (!out.ok || out.value.writerGeneration === undefined) throw new Error(JSON.stringify(out));
  const generation = out.value.writerGeneration;
  return {
    host,
    generation,
    edit: (requestId: number, baseRevision: number, cells: [string, number | null][]) =>
      host.write(editCommand({ generation, requestId, baseRevision, cells }), generation),
    undo: (requestId: number, baseRevision: number) =>
      host.write(undoCommand({ generation, requestId, baseRevision }), generation),
    redo: (requestId: number, baseRevision: number) =>
      host.write(redoCommand({ generation, requestId, baseRevision }), generation),
  };
}

/** The answer kind, receipt numbers and summary revision of a write result. */
function short(result: Awaited<ReturnType<WriterHost['write']>>) {
  if (!result.ok) return { ok: false, reason: result.reason };
  const a = result.answer;
  return a.kind === 'refused'
    ? { kind: a.kind, code: a.code, revision: a.revision, summary: result.summary.revision }
    : {
        kind: a.kind,
        requestId: a.receipt.requestId,
        base: a.receipt.baseRevision,
        revision: a.receipt.revision,
        outcome: a.receipt.outcome,
        summary: result.summary.revision,
      };
}

describe('editable sessions: durable writes', () => {
  test('an edit commits once; a retry is a duplicate; a conflicting request is refused', async () => {
    const s = await opened();
    expect(short(await s.edit(1, 1, [['B2', 4]]))).toEqual({
      kind: 'committed',
      requestId: 1,
      base: 1,
      revision: 2,
      outcome: 'accepted',
      summary: 2,
    });
    expect(cellsOf((await s.host.view(2)).page)).toEqual({ A1: 1, B2: 4 });
    expect((await s.host.view(1)).sent).toMatchObject({ reason: 'revision-mismatch' });
    // The same command again: the stored receipt, no second effect.
    expect(short(await s.edit(1, 1, [['B2', 4]]))).toEqual({
      kind: 'duplicate',
      requestId: 1,
      base: 1,
      revision: 2,
      outcome: 'accepted',
      summary: 2,
    });
    // The same request id with other content.
    expect(short(await s.edit(1, 1, [['B2', 5]]))).toEqual({
      kind: 'refused',
      code: 'request-reused',
      revision: 2,
      summary: 2,
    });
    expect(cellsOf((await s.host.view(2)).page)).toEqual({ A1: 1, B2: 4 });
    expect(s.host.workers[0]!.counters()).toMatchObject({
      prepared: 1,
      confirms: 1,
      duplicates: 1,
      refused: 1,
      disposals: 0,
    });
    expect(s.host.workers.length).toBe(1);
    await s.host.settle(s.host.supervisor.close());
  });

  test('undo, redo, a no-op and stale or gapped requests', async () => {
    const s = await opened();
    await s.edit(1, 1, [['B2', 4]]);
    expect(short(await s.undo(2, 2))).toMatchObject({ kind: 'committed', revision: 3 });
    expect(cellsOf((await s.host.view(3)).page)).toEqual({ A1: 1, B2: 2 });
    expect(short(await s.redo(3, 3))).toMatchObject({ kind: 'committed', revision: 4 });
    expect(cellsOf((await s.host.view(4)).page)).toEqual({ A1: 1, B2: 4 });
    // The same value again: journaled, but the revision stays.
    expect(short(await s.edit(4, 4, [['B2', 4]]))).toEqual({
      kind: 'committed',
      requestId: 4,
      base: 4,
      revision: 4,
      outcome: 'no-op',
      summary: 4,
    });
    expect(short(await s.edit(5, 1, [['B2', 7]]))).toMatchObject({
      kind: 'refused',
      code: 'stale-revision',
      revision: 4,
    });
    expect(short(await s.edit(9, 4, [['B2', 7]]))).toMatchObject({
      kind: 'refused',
      code: 'request-gap',
      revision: 4,
    });
    // A refused request leaves its id free: id 5 at the current revision commits.
    expect(short(await s.edit(5, 4, [['B2', 7]]))).toMatchObject({
      kind: 'committed',
      revision: 5,
    });
    expect(cellsOf((await s.host.view(5)).page)).toEqual({ A1: 1, B2: 7 });
    expect(s.host.workers.length).toBe(1);
    await s.host.settle(s.host.supervisor.close());
  });
});

describe('editable sessions: one logical store across workers', () => {
  test('eviction, then restore: the same generation, revision and receipts', async () => {
    const s = await opened();
    expect(short(await s.edit(1, 1, [['B2', 4]]))).toMatchObject({
      kind: 'committed',
      revision: 2,
    });
    const first = s.host.exec.workers[0]!;
    first.pressure = 'recycle-soon';
    await s.host.advance(200);
    expect(first.state).toBe('ended');
    expect(s.host.supervisor.counters().residency.evictionsCompleted).toBe(1);
    const back = await s.host.open();
    expect(back).toMatchObject({
      ok: true,
      value: { mode: 'restore', writerGeneration: s.generation, workbook: { revision: 2 } },
    });
    expect(cellsOf((await s.host.view(2)).page)).toEqual({ A1: 1, B2: 4 });
    // The old command is still a duplicate in the new worker: no second effect.
    expect(short(await s.edit(1, 1, [['B2', 4]]))).toMatchObject({
      kind: 'duplicate',
      revision: 2,
    });
    expect(short(await s.edit(2, 2, [['A1', 9]]))).toMatchObject({
      kind: 'committed',
      revision: 3,
    });
    expect(short(await s.undo(3, 3))).toMatchObject({ kind: 'committed', revision: 4 });
    expect(cellsOf((await s.host.view(4)).page)).toEqual({ A1: 1, B2: 4 });
    expect(s.host.exec.workers.length).toBe(2);
    await s.host.settle(s.host.supervisor.close());
  });

  test('worker death, then recovery: the same revision and exactly-once retries', async () => {
    const s = await opened();
    await s.edit(1, 1, [['B2', 4]]);
    await s.edit(2, 2, [['A1', 5]]);
    s.host.exec.workers[0]!.crash('worker-lost');
    await s.host.advance(100);
    const lost = await s.host.write(
      editCommand({ generation: s.generation, requestId: 3, baseRevision: 3, cells: [['A1', 6]] }),
      s.generation
    );
    expect(lost).toMatchObject({ ok: false, reason: 'not-resident' });
    const back = await s.host.open();
    expect(back).toMatchObject({
      ok: true,
      value: { mode: 'recover', writerGeneration: s.generation, workbook: { revision: 3 } },
    });
    expect(cellsOf((await s.host.view(3)).page)).toEqual({ A1: 5, B2: 4 });
    expect(short(await s.edit(2, 2, [['A1', 5]]))).toMatchObject({
      kind: 'duplicate',
      revision: 3,
    });
    expect(short(await s.edit(1, 1, [['B2', 4]]))).toMatchObject({
      kind: 'duplicate',
      revision: 2,
    });
    expect(short(await s.edit(3, 3, [['A1', 6]]))).toMatchObject({
      kind: 'committed',
      revision: 4,
    });
    expect(cellsOf((await s.host.view(4)).page)).toEqual({ A1: 6, B2: 4 });
    await s.host.settle(s.host.supervisor.close());
  });
});

describe('editable sessions: host checks and protocol refusals', () => {
  test('host fields are checked before the worker; protocol refusals keep the revision', async () => {
    const s = await opened();
    const good = editCommand({
      generation: s.generation,
      requestId: 1,
      baseRevision: 1,
      cells: [['B2', 4]],
    });
    const other = 'f'.repeat(32);
    expect(await s.host.write(good, other)).toEqual({ ok: false, reason: 'key-mismatch' });
    expect(await s.host.write(good, 'NOT-HEX')).toEqual({ ok: false, reason: 'invalid-command' });
    expect(await s.host.write(new Uint8Array(0), s.generation)).toEqual({
      ok: false,
      reason: 'invalid-command',
    });
    expect(await s.host.write(new Uint8Array(256 * 1024 + 1), s.generation)).toEqual({
      ok: false,
      reason: 'body-too-large',
    });
    const stopped = new AbortController();
    stopped.abort();
    expect(await s.host.write(good, s.generation, { signal: stopped.signal })).toEqual({
      ok: false,
      reason: 'aborted',
    });
    expect(await s.host.write(good, s.generation, { workbook: 71, session: 702 })).toEqual({
      ok: false,
      reason: 'not-resident',
    });
    // Decoded by the worker: definite refusals, the same revision, the same worker.
    expect(short(await s.host.write(rawCommand({ protocol: 1 }), s.generation))).toMatchObject({
      kind: 'refused',
      code: 'malformed',
      summary: 1,
    });
    const foreign = editCommand({
      generation: other,
      requestId: 1,
      baseRevision: 1,
      cells: [['B2', 5]],
    });
    expect(short(await s.host.write(foreign, s.generation))).toMatchObject({
      kind: 'refused',
      code: 'stale-generation',
      summary: 1,
    });
    expect(s.host.exec.workers.length).toBe(1);
    expect(s.host.exec.workers[0]!.state).not.toBe('ended');
    // None of the refusals used the request id.
    expect(short(await s.host.write(good, s.generation))).toMatchObject({
      kind: 'committed',
      revision: 2,
    });
    await s.host.settle(s.host.supervisor.close());
  });

  test('a second write of a session while one runs is refused as busy', async () => {
    const s = await opened();
    const one = s.edit(1, 1, [['B2', 4]]);
    const two = s.edit(2, 2, [['A1', 3]]);
    expect(await two).toEqual({ ok: false, reason: 'session-busy' });
    expect(short(await one)).toMatchObject({ kind: 'committed', revision: 2 });
    expect(short(await s.edit(2, 2, [['A1', 3]]))).toMatchObject({
      kind: 'committed',
      revision: 3,
    });
    await s.host.settle(s.host.supervisor.close());
  });

  test('a commit check that says no stores nothing; the retry commits once', async () => {
    const s = await opened();
    const cmd = editCommand({
      generation: s.generation,
      requestId: 1,
      baseRevision: 1,
      cells: [['B2', 4]],
    });
    const syncs = s.host.store.syncs;
    expect(await s.host.write(cmd, s.generation, { checkCommit: () => false })).toEqual({
      ok: false,
      reason: 'aborted',
    });
    expect(s.host.store.syncs).toBe(syncs);
    // The worker held a prepared edit: it is retired, and the journal still says revision 1.
    await s.host.advance(100);
    expect(await s.host.write(cmd, s.generation)).toMatchObject({ ok: false });
    const back = await s.host.open();
    expect(back).toMatchObject({ ok: true, value: { workbook: { revision: 1 } } });
    expect(cellsOf((await s.host.view(1)).page)).toEqual({ A1: 1, B2: 2 });
    expect(short(await s.host.write(cmd, s.generation))).toMatchObject({
      kind: 'committed',
      revision: 2,
    });
    expect(short(await s.host.write(cmd, s.generation))).toMatchObject({
      kind: 'duplicate',
      revision: 2,
    });
    await s.host.settle(s.host.supervisor.close());
  });

  test('a failed journal sync is uncertain; after recovery the retry has one effect', async () => {
    const s = await opened();
    const cmd = editCommand({
      generation: s.generation,
      requestId: 1,
      baseRevision: 1,
      cells: [['B2', 4]],
    });
    s.host.store.failNextSync = true;
    expect(await s.host.write(cmd, s.generation)).toEqual({ ok: false, reason: 'uncertain' });
    expect(s.host.store.failNextSync).toBe(false);
    await s.host.advance(100);
    expect(s.host.exec.workers[0]!.state).toBe('ended');
    const back = await s.host.open();
    expect(back).toMatchObject({
      ok: true,
      value: { mode: 'recover', writerGeneration: s.generation },
    });
    if (!back.ok) return;
    const recovered = back.value.workbook!.revision;
    // The record either became durable or did not: never two effects.
    expect([1, 2]).toContain(recovered);
    const retry = short(await s.host.write(cmd, s.generation));
    expect(retry).toMatchObject({
      kind: recovered === 1 ? 'committed' : 'duplicate',
      revision: 2,
      summary: 2,
    });
    expect(cellsOf((await s.host.view(2)).page)).toEqual({ A1: 1, B2: 4 });
    expect(short(await s.edit(2, 2, [['A1', 8]]))).toMatchObject({
      kind: 'committed',
      revision: 3,
    });
    await s.host.settle(s.host.supervisor.close());
  });
});
