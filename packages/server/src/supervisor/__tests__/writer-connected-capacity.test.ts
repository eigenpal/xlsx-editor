/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The client, the bridge, the access facade and the supervisor together, with an in-process
// worker. One edit has a record that the journal cannot hold. The client keeps it, reads the
// confirmed cells and sends a smaller edit. The control stops the server clock: the worker cannot
// restart, so the outcome of the next edit stays unknown until the clock moves again.
// A failed synchronization also leaves an edit unknown. The retry finds no receipt and no room:
// that refusal is definite, so the session reads, calculates, saves and edits again.
// A refusal ends the worker that held the calculated results: the client says so at once, before
// a save asks for a calculation.
// A1, B2 and C2 are x:c (CT_Cell, ECMA-376 Part 1, 18.3.1.4), and C2 holds an x:f (18.3.1.40).
import { expect, test } from 'bun:test';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { ConnectionController } from '../../../../core/src/editor/connection/controller.ts';
import type { ConnectionCommand } from '../../../../core/src/editor/connection/types.ts';
import { fixture } from '../../authority/__tests__/support';
import { attachWorkbookEdits } from '../../workbook-access/supervised-edits';
import { ManualScheduler } from '../../workbook-connection/__tests__/harness';
import { bindWorkbookConnection } from '../../workbook-connection/binding/binding';
import { readStoredPage } from '../../workbook-source/read-pages';
import { openWorkbookSnapshot } from '../../workbook-source/snapshot';
import { calculationWriterHost } from './calculation-writer-host';
import { input, writerBook, WRITER_LIMITS } from './writer-host';

const AREA = { top: 0, left: 0, bottom: 3, right: 3 };
const edit = (value: string | number): ConnectionCommand => ({
  kind: 'edit',
  ops: [
    {
      op: 'setCellValue',
      sheet: 'S',
      ref: 'B2',
      value: typeof value === 'number' ? { type: 'number', value } : { type: 'string', value },
    },
  ],
  selectionBefore: null,
  selectionAfter: null,
});

/** C2 is B2 * 2, with the stored value of the first revision. */
const formulaBook = (): Uint8Array =>
  buildXlsx({
    sheets: [{ name: 'S', rows: row(2, [c('B2', 2), c('C2', 4, { f: 'B2*2' })]) }],
    calcPr: 'calcMode="manual"',
  });

/** A cell of row 2 in a saved copy, read from its bytes. */
function savedCell(bytes: Uint8Array, col: number): unknown {
  const opened = openWorkbookSnapshot(bytes);
  if (!opened.ok) throw new Error(opened.refusal);
  const { snapshot } = opened;
  const area = { r0: 1, r1: 1, c0: col, c1: col };
  const query = { revision: snapshot.revision, generation: 0, sheet: 0, ...area };
  const read = readStoredPage(snapshot, null, query);
  const value = read.ok ? read.page.cells[0]?.value : undefined;
  return value && 'value' in value ? value.value : value;
}

/** `idleStorageBytes` bounds the journal of the session. */
async function start(
  idleStorageBytes = WRITER_LIMITS.residency!.idleStorageBytes!,
  book: Uint8Array = writerBook()
) {
  const host = calculationWriterHost({
    limits: {
      ...WRITER_LIMITS,
      residency: { ...WRITER_LIMITS.residency, activeStorageBytes: 10_240, idleStorageBytes },
    },
    extra: (worker) => ({ calculate: worker.calculate }),
  });
  const f = fixture();
  const edits = attachWorkbookEdits(f.authority, host.supervisor);
  const token = f.grant(f.a, {
    operations: ['workbook.read', 'workbook.edit', 'workbook.calculate', 'output.deliver'],
  });
  const opened = await host.settle(
    edits.open({
      token,
      tenant: f.a.tenant,
      principal: 'user-1',
      document: f.a.document,
      upload: input(book),
    })
  );
  if (!opened.ok) throw new Error(opened.failure);
  const { handle, revision, summary } = opened.value;
  const scheduler = new ManualScheduler();
  const log: string[] = [];
  const { bridge, dispose } = bindWorkbookConnection({
    edits: {
      read: edits.read,
      calculate: edits.calculate,
      write: async (...args) => {
        const at = log.push('running') - 1;
        const result = await edits.write(...args);
        log[at] = result.ok ? 'delivered' : result.failure;
        return result;
      },
    },
    handle,
    generation: handle.generation,
    revision,
    summary,
    sheets: ['S'],
    mode: 'manual',
    grant: () => token,
    scheduler,
    send: (m) => client.receive(structuredClone(m)),
  });
  const client: ConnectionController = new ConnectionController({
    transport: { send: (m) => bridge.receive(structuredClone(m)) },
    scheduler,
  });
  client.setView('S', AREA);
  client.connect();
  await host.settle(bridge.settled());
  return {
    host,
    client,
    scheduler,
    log,
    settle: () => host.settle(bridge.settled()),
    /** B2 in a saved copy of `revision`, read to its end, or the refusal code. */
    async save(revision: number, total = false) {
      const bytes = await this.copy(revision);
      if (typeof bytes === 'string') return bytes;
      return { b2: savedCell(bytes, 1), ...(total ? { c2: savedCell(bytes, 2) } : {}) };
    },
    /** The bytes of a saved copy of `revision`, or the refusal code. */
    async copy(revision: number) {
      const result = await host.settle(
        edits.save(handle, token, {
          revision,
          kind: 'plain',
          unattended: false,
          maxOutputBytes: 4096,
          signal: new AbortController().signal,
        })
      );
      if (!result.ok) return result.failure;
      const chunks: Uint8Array[] = [];
      const read = async () => {
        for await (const chunk of result.value.chunks) chunks.push(chunk);
      };
      await host.settle(read());
      const bytes = new Uint8Array(Buffer.concat(chunks));
      expect(bytes.byteLength).toBe(result.value.status.bytes);
      return bytes;
    },
    b2: () => client.view()?.cells.find((c) => c.row === 1 && c.col === 1)?.text,
    c2: () => client.view()?.cells.find((c) => c.row === 1 && c.col === 2),
    async stop() {
      client.dispose();
      dispose();
      await host.settle(edits.close(handle));
      await host.settle(host.supervisor.close());
      expect(f.authority.counters().activeDecisions).toBe(0);
    },
  };
}

test('an edit without room is kept, confirmed cells stay readable, and a smaller edit applies', async () => {
  const s = await start();
  try {
    s.client.submit(edit('x'.repeat(800)));
    await s.settle();
    s.scheduler.advance(120_000);
    await s.settle();
    expect(s.log).toEqual(['write-capacity']);
    expect(s.client.status()).toMatchObject({ phase: 'online', revision: 1, pending: 0 });
    expect(s.client.unconfirmed()).toMatchObject([
      { command: edit('x'.repeat(800)), reason: 'write-capacity' },
    ]);
    // A new view reads the last confirmed revision from the restarted worker.
    s.client.setView('S', AREA);
    await s.settle();
    expect(s.client.status().view).toBe('current');
    expect(s.b2()).toBe('2');
    s.client.submit(edit('short'));
    await s.settle();
    expect(s.client.status()).toMatchObject({ phase: 'online', revision: 2, pending: 0 });
    expect(s.b2()).toBe('short');
  } finally {
    await s.stop();
  }
});

test('the control: a stopped server leaves the next edit unknown, then its receipt settles it', async () => {
  const s = await start();
  try {
    s.client.submit(edit('x'.repeat(800)));
    await s.settle();
    s.client.submit(edit('short'));
    for (let i = 0; i < 8; i++) {
      s.scheduler.advance(8_000);
      await s.host.exec.flush();
    }
    expect(s.log).toEqual(['write-capacity', 'running']);
    expect(s.client.status()).toMatchObject({
      phase: 'failed',
      error: 'retry-exhausted',
      pending: 1,
    });
    expect(s.client.unconfirmed()).toHaveLength(1);
    s.client.resync();
    await s.host.exec.flush();
    expect(s.client.status()).toMatchObject({ phase: 'connecting', pending: 1 });
    await s.settle();
    expect(s.client.status()).toMatchObject({ phase: 'online', revision: 2, pending: 0 });
    expect(s.client.unconfirmed()).toHaveLength(1);
    expect(s.b2()).toBe('short');
  } finally {
    await s.stop();
  }
});

test('a refusal for room settles an earlier unknown write, then the session continues', async () => {
  // The first try fits. The record of a retry carries more, and it has no room by a few bytes.
  const s = await start(4128);
  try {
    s.host.store.failNextSync = true;
    s.client.submit(edit('y'.repeat(300)));
    await s.settle();
    expect(s.log).toEqual(['uncertain']);
    // The outcome is unknown until the writer looks for the receipt.
    expect(await s.save(1)).toBe('uncertain');
    expect(s.client.status().pending).toBe(1);
    expect(s.client.unconfirmed()).toEqual([]);
    await s.host.advance(200);
    s.scheduler.advance(2_000);
    await s.settle();
    expect(s.log).toEqual(['uncertain', 'write-capacity']);
    expect(s.client.status()).toMatchObject({ phase: 'online', revision: 1, pending: 0 });
    expect(s.client.unconfirmed()).toMatchObject([{ reason: 'write-capacity' }]);
    s.client.setView('S', AREA);
    await s.settle();
    expect(s.client.status().view).toBe('current');
    expect(s.b2()).toBe('2');
    expect(await s.save(1)).toEqual({ b2: 2 });
    expect(s.client.calculate().ok).toBe(true);
    await s.settle();
    expect(s.client.status().calculationReason).not.toBe('uncertain');
    s.client.submit(edit('x'));
    await s.settle();
    s.scheduler.advance(120_000);
    await s.settle();
    expect(s.log).toEqual(['uncertain', 'write-capacity', 'delivered']);
    expect(s.client.status()).toMatchObject({ phase: 'online', revision: 2, pending: 0 });
    expect(s.b2()).toBe('x');
  } finally {
    await s.stop();
  }
});

test('a full journal refuses an undo and one cell, and saves the confirmed copy each time', async () => {
  const s = await start(3972);
  try {
    s.client.submit(edit('x'));
    await s.settle();
    s.client.submit({ kind: 'undo' });
    await s.settle();
    s.client.submit(edit('4'));
    await s.settle();
    expect(s.log).toEqual(['delivered', 'write-capacity', 'write-capacity']);
    expect(s.client.unconfirmed()).toMatchObject([
      { command: { kind: 'undo' }, reason: 'write-capacity' },
      { command: edit('4'), reason: 'write-capacity' },
    ]);
    expect(s.client.status()).toMatchObject({ phase: 'online', revision: 2, pending: 0 });
    expect(s.b2()).toBe('x');
    expect(await s.save(2)).toEqual({ b2: 'x' });
    // Each refusal ends the worker, and the restart uses journal space until none is left.
    for (let n = 0; n < 10; n++) {
      s.client.submit(edit('n' + n));
      await s.settle();
      expect(s.log.at(-1)).toBe('write-capacity');
      expect(s.client.status()).toMatchObject({ phase: 'online', revision: 2, pending: 0 });
      expect(await s.save(2)).toEqual({ b2: 'x' });
    }
    expect(s.log.filter((entry) => entry === 'delivered')).toHaveLength(1);
    s.client.setView('S', AREA);
    await s.settle();
    expect(s.b2()).toBe('x');
  } finally {
    await s.stop();
  }
});

// The notice of a refusal gives two ways on: shorten a long text, or save a copy and start a new
// session. The edits of a session fill its storage, and a saved copy holds none of that history.
// A clear of a range (ST_Ref, ECMA-376 Part 1, 18.18.62) has no text to shorten.
test('a new session with the saved copy takes the clear and the entry that did not fit', async () => {
  const clear: ConnectionCommand = {
    kind: 'edit',
    ops: [{ op: 'clearValues', sheet: 'S', ref: 'B2:C2' }],
    selectionBefore: null,
    selectionAfter: null,
  };
  const send = async (s: Awaited<ReturnType<typeof start>>, step: ConnectionCommand) => {
    s.client.submit(step);
    await s.settle();
    return s.log.at(-1);
  };
  const full = await start();
  let copy: Uint8Array | string;
  try {
    let sent = 0;
    while (sent < 40 && (await send(full, edit(100 + sent))) === 'delivered') sent++;
    expect(sent).toBeGreaterThan(1);
    expect(sent).toBeLessThan(40);
    expect(await send(full, clear)).toBe('write-capacity');
    expect(await send(full, edit(9))).toBe('write-capacity');
    expect(full.b2()).toBe(String(99 + sent));
    copy = await full.copy(1 + sent);
  } finally {
    await full.stop();
  }
  if (typeof copy === 'string') throw new Error(copy);
  const next = await start(undefined, copy);
  try {
    expect(await send(next, clear)).toBe('delivered');
    expect(next.b2()).toBeUndefined();
    expect(await send(next, edit(9))).toBe('delivered');
    expect(next.b2()).toBe('9');
    // A text can be too long for a session with room. Then a shorter one fits.
    expect(await send(next, edit('y'.repeat(2000)))).toBe('write-capacity');
    expect(await send(next, edit('y'))).toBe('delivered');
    expect(next.b2()).toBe('y');
  } finally {
    await next.stop();
  }
});

// Each refusal uses journal space, so the later rounds run in a fuller journal.
for (const idleStorageBytes of [4060, 4200])
  test(`a refusal retires the calculated results before the next save (${idleStorageBytes})`, async () => {
    const s = await start(idleStorageBytes, formulaBook());
    const calculate = async () => {
      expect(s.client.calculate().ok).toBe(true);
      for (let i = 0; i < 4; i++) {
        await s.host.advance(200);
        await s.settle();
      }
      expect(s.client.status()).toMatchObject({ calculation: 'current', view: 'current' });
      expect(s.c2()).toMatchObject({ text: '8', state: 'current' });
      expect(await s.save(2, true)).toEqual({ b2: 4, c2: 8 });
    };
    try {
      s.client.submit(edit(4));
      await s.settle();
      expect(s.client.status()).toMatchObject({ revision: 2, calculation: 'stale' });
      await calculate();
      for (let n = 0; n < 6; n++) {
        s.client.submit(edit(n % 2 ? 'n' + n : 'x'.repeat(900)));
        await s.settle();
        expect(s.log.at(-1)).toBe('write-capacity');
        expect(s.client.unconfirmed()).toHaveLength(n + 1);
        // No new view was asked for: the refusal alone reports the lost results.
        expect(s.client.status()).toMatchObject({
          phase: 'online',
          revision: 2,
          pending: 0,
          calculation: 'stale',
          view: 'current',
        });
        expect(s.b2()).toBe('4');
        expect(s.c2()?.state).toBe('stale');
        expect(await s.save(2)).toBe('calculation-required');
        await calculate();
      }
    } finally {
      await s.stop();
    }
  });

test('a calculation that the refusal interrupts runs again on the next worker', async () => {
  const s = await start(4060, formulaBook());
  try {
    s.client.submit(edit(4));
    await s.settle();
    expect(s.client.calculate().ok).toBe(true);
    await s.settle();
    expect(s.client.status().calculation).toBe('current');
    expect(s.client.calculate().ok).toBe(true);
    s.client.submit(edit('x'.repeat(900)));
    await s.settle();
    expect(s.log.at(-1)).toBe('write-capacity');
    expect(s.client.status().calculation).not.toBe('current');
    expect(await s.save(2)).toBe('calculation-required');
    for (let i = 0; i < 10; i++) {
      s.scheduler.advance(200);
      await s.host.advance(200);
      await s.settle();
    }
    expect(s.client.status()).toMatchObject({ calculation: 'current', view: 'current' });
    expect(s.c2()).toMatchObject({ text: '8', state: 'current' });
    expect(await s.save(2, true)).toEqual({ b2: 4, c2: 8 });
  } finally {
    await s.stop();
  }
});
