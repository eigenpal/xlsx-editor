/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Workbook open and bounded reads through the supervisor (server task 2.2), in process over the
// fake executor and the real admission, residency, transport and capsule code. The reader is
// the synthetic double behind the injected seam, one per worker. Inputs are tiny and generated.
import { describe, expect, test } from 'bun:test';
import { collectBody } from '../../transport/incoming';
import {
  VIEW_QUERY_BYTES,
  type ViewQuery,
  type WorkbookInput,
  decodeViewQuery,
} from '../../workbook/protocol';
import { PageWriter } from '../../workbook/view-page';
import { type SyntheticBook, encodeBook } from '../../workbook/__tests__/test-reader';
import { type WorkerScript, harness, recordingSink } from './fakes';
import {
  AREA,
  BYTES,
  type Host,
  KEY,
  SUMMARY,
  holdsNothing,
  input,
  open,
  query,
  read,
  settle,
  stalledInput,
  workbookHost,
} from './workbook-host';

describe('open', () => {
  test('opens a new session from its input and reads stored values page by page', async () => {
    const { h, readers } = workbookHost();
    const opened = await open(h, { ...KEY, input: input(BYTES) });
    expect(opened).toEqual({ ok: true, value: { mode: 'new', workbook: SUMMARY } });
    const seen: [number, number, string][] = [];
    let after: ViewQuery['after'] = null;
    for (let request = 1; request <= 10; request++) {
      const { page, out } = await read(h, request, query(2, after));
      expect(out.ended[0]?.cause).toBe('completed');
      if (page?.ok !== true) throw new Error('page');
      for (const c of page.cells) seen.push([c.row, c.col, c.stale ? 'stale' : c.value.kind]);
      after = page.next;
      if (after === null) break;
    }
    expect(seen).toEqual([
      [0, 0, 'number'],
      [0, 1, 'stale'],
      [2, 0, 'string'],
      [7, 3, 'unknown'],
      [900, 9, 'boolean'],
    ]);
    const events = h.supervisor.counters().supervisor.events;
    expect(events).toMatchObject({ inputBytes: BYTES.length, opens: 1, views: 3, viewCells: 5 });
    expect(events.repliesInvalid).toBe(0);
    // One open in one worker: the reader ran once, and no read opened it again.
    expect(readers.map((r) => r.opens)).toEqual([1]);
  });

  test('refuses a missing, unexpected or oversized input before a worker starts', async () => {
    const { h } = workbookHost();
    expect(await open(h, KEY)).toMatchObject({ ok: false, reason: 'input-required' });
    expect(await open(h, { ...KEY, input: input(BYTES, 5000) })).toMatchObject({
      ok: false,
      reason: 'input-too-large',
    });
    expect(
      await open(h, { ...KEY, input: { declaredBytes: 4, chunks: [] as never } })
    ).toMatchObject({
      ok: false,
      reason: 'invalid-command',
    });
    expect(h.exec.workers).toHaveLength(0);
    const opaque = harness();
    expect(
      await settle(opaque, opaque.supervisor.open({ ...KEY, input: input(BYTES) }))
    ).toMatchObject({
      ok: false,
      reason: 'input-not-allowed',
    });
    expect((await open(h, { ...KEY, input: input(BYTES) })).ok).toBe(true);
    expect(await open(h, { ...KEY, input: input(BYTES) })).toMatchObject({
      ok: false,
      reason: 'input-not-allowed',
    });
    expect((await open(h, KEY)).ok).toBe(true);
  });

  test('a source that gives fewer, more or no bytes fails the open and keeps no session', async () => {
    const { h } = workbookHost();
    expect(await open(h, { ...KEY, input: input(BYTES, BYTES.length + 1) })).toMatchObject({
      ok: false,
      reason: 'input-incomplete',
    });
    expect(await open(h, { ...KEY, input: input(BYTES, BYTES.length - 1) })).toMatchObject({
      ok: false,
      reason: 'input-too-large',
    });
    const stalled: WorkbookInput = {
      declaredBytes: 10,
      chunks: { [Symbol.asyncIterator]: () => ({ next: () => new Promise(() => undefined) }) },
    };
    const pending = h.supervisor.open({ ...KEY, input: stalled });
    await h.advance(30_000);
    expect(await pending).toMatchObject({ ok: false, reason: 'input-incomplete' });
    expect(h.exec.workers).toHaveLength(0);
    const phases = Object.values(h.supervisor.counters().residency.sessions);
    expect(phases.reduce((n, v) => n + v, 0)).toBe(0);
    expect(h.supervisor.counters().residency.storage.chargedBytes).toBe(0);
  });

  test('a reader that evaluates on open fails the open', async () => {
    const { h } = workbookHost({ evaluates: true });
    expect(await open(h, { ...KEY, input: input(BYTES) })).toMatchObject({
      ok: false,
      reason: 'residency',
    });
    expect(h.supervisor.counters().supervisor.events.opensFailed).toBe(1);
  });
});

describe('view', () => {
  test('names the open revision and a checked query only', async () => {
    const { h } = workbookHost();
    await open(h, { ...KEY, input: input(BYTES) });
    expect((await read(h, 1, query(2, null, 2))).sent).toMatchObject({
      ok: false,
      reason: 'revision-mismatch',
    });
    expect((await read(h, 2, query(2), { revision: 2 })).sent).toMatchObject({
      ok: false,
      reason: 'revision-mismatch',
    });
    expect((await read(h, 3, { ...query(2), maxCells: 0 })).sent).toMatchObject({
      ok: false,
      reason: 'invalid-command',
    });
    expect((await read(h, 4, query(2), { body: new Uint8Array(52) })).sent).toMatchObject({
      ok: false,
      reason: 'invalid-command',
    });
    const opaque = harness();
    await settle(opaque, opaque.supervisor.open(KEY));
    const refused = opaque.supervisor.submit({
      kind: 'view',
      ...KEY,
      request: 1,
      revision: 1,
      query: query(2),
      sink: recordingSink().sink,
    });
    expect(refused).toMatchObject({ ok: false, reason: 'invalid-command' });
  });

  test('a page that fails its check is withheld and the job fails', async () => {
    const { h } = workbookHost({}, (handlers) => ({
      view: async (context) => {
        const reply = await handlers.view(context);
        if (!reply.ok) return reply;
        const bytes = reply.bytes.slice();
        bytes[16 + 3] = 9; // another sheet
        return { ok: true, bytes };
      },
    }));
    await open(h, { ...KEY, input: input(BYTES) });
    const { page, out } = await read(h, 1, query(2));
    expect(page).toBeUndefined();
    expect(out.ended[0]?.cause).toBe('failed');
    expect(h.supervisor.counters().supervisor.events.repliesInvalid).toBe(1);
  });
});

describe('recovery', () => {
  test('a lost worker reopens the stored input and the cursor continues exactly', async () => {
    const { h, readers } = workbookHost();
    await open(h, { ...KEY, input: input(BYTES) });
    const first = await read(h, 1, query(2));
    if (first.page?.ok !== true) throw new Error('page');
    h.exec.workers[0]?.crash();
    await h.advance(100);
    expect(await open(h, KEY)).toEqual({ ok: true, value: { mode: 'recover', workbook: SUMMARY } });
    const next = await read(h, 2, query(2, first.page.next));
    if (next.page?.ok !== true) throw new Error('page');
    expect(next.page.cells.map((c) => [c.row, c.col])).toEqual([
      [2, 0],
      [7, 3],
    ]);
    expect(readers.map((r) => r.opens)).toEqual([1, 1]);
  });

  test('a changed stored extent fails the reopen', async () => {
    const { h } = workbookHost();
    await open(h, { ...KEY, input: input(BYTES) });
    h.exec.workers[0]?.crash();
    await h.advance(100);
    const marker = new TextEncoder().encode('marker-text');
    const store = h.store.bytes;
    const at = store.findIndex((_, i) => marker.every((b, j) => store[i + j] === b));
    expect(at).toBeGreaterThanOrEqual(0);
    store[at] ^= 1;
    expect(await open(h, KEY)).toMatchObject({ ok: false, reason: 'residency' });
    expect(h.supervisor.counters().supervisor.events.opensFailed).toBe(1);
  });

  test('eviction keeps the stored extent without a worker trip, and restore reopens it', async () => {
    const { h, readers } = workbookHost();
    await open(h, { ...KEY, input: input(BYTES) });
    const worker = h.exec.workers[0];
    if (worker === undefined) throw new Error('worker');
    const begins = worker.begins.length;
    worker.pressure = 'recycle-soon';
    await h.advance(200);
    expect(h.supervisor.counters().residency.evictionsCompleted).toBe(1);
    // The checkpoint is the stored input itself: no operation ran for it.
    expect(worker.begins.length).toBe(begins);
    expect(await open(h, KEY)).toEqual({ ok: true, value: { mode: 'restore', workbook: SUMMARY } });
    const { page } = await read(h, 1, query(10));
    expect(page).toMatchObject({ ok: true, next: null });
    expect(readers.map((r) => r.opens)).toEqual([1, 1]);
  });
});

describe('input safety', () => {
  test('a locked stream is refused before a slot is taken, and a retry opens', async () => {
    const { h } = workbookHost();
    const stream = new ReadableStream<Uint8Array>();
    stream.getReader();
    const locked = { declaredBytes: 4, chunks: stream as unknown as AsyncIterable<Uint8Array> };
    expect(await open(h, { ...KEY, input: locked })).toMatchObject({
      ok: false,
      reason: 'invalid-command',
    });
    expect(h.exec.workers).toHaveLength(0);
    holdsNothing(h);
    expect(await open(h, { ...KEY, input: input(BYTES) })).toMatchObject({
      ok: true,
      value: { mode: 'new' },
    });
  });

  test('a source or a getter that throws fails cleanly, and a retry opens', async () => {
    const { h } = workbookHost();
    const throwing: WorkbookInput = {
      declaredBytes: 4,
      chunks: {
        [Symbol.asyncIterator]: () => ({
          next: () => {
            throw new Error('pull');
          },
        }),
      },
    };
    expect(await open(h, { ...KEY, input: throwing })).toMatchObject({
      ok: false,
      reason: 'input-incomplete',
    });
    const getter = {
      get declaredBytes(): number {
        throw new Error('getter');
      },
      chunks: input(BYTES).chunks,
    };
    expect(await open(h, { ...KEY, input: getter })).toMatchObject({
      ok: false,
      reason: 'invalid-command',
    });
    const request = {
      ...KEY,
      get input(): WorkbookInput {
        throw new Error('getter');
      },
    };
    expect(await open(h, request)).toMatchObject({ ok: false, reason: 'invalid-command' });
    expect(h.exec.workers).toHaveLength(0);
    holdsNothing(h);
    expect((await open(h, { ...KEY, input: input(BYTES) })).ok).toBe(true);
  });

  test('a swap of the source after open returned does not change the workbook', async () => {
    const { h } = workbookHost();
    const other = encodeBook({ stale: false, sheets: [[], []] });
    const request = { declaredBytes: BYTES.length, chunks: input(BYTES).chunks };
    const pending = h.supervisor.open({ ...KEY, input: request });
    request.chunks = input(other).chunks;
    request.declaredBytes = other.length;
    expect(await settle(h, pending)).toEqual({
      ok: true,
      value: { mode: 'new', workbook: SUMMARY },
    });
  });

  test('closeSession and close stop a stalled upload at once and release the source', async () => {
    const { h } = workbookHost();
    const first = stalledInput();
    const pending = h.supervisor.open({ ...KEY, input: first.input });
    await h.exec.flush();
    const closing = h.supervisor.closeSession(KEY.session);
    expect(await settle(h, pending)).toMatchObject({ ok: false, reason: 'closed' });
    await settle(h, closing);
    expect(first.released()).toBe(1);
    expect(h.exec.workers).toHaveLength(0);
    holdsNothing(h);
    const second = stalledInput();
    const again = h.supervisor.open({ ...KEY, input: second.input });
    await h.exec.flush();
    const report = h.supervisor.close();
    expect(await settle(h, again)).toMatchObject({ ok: false, reason: 'closed' });
    await settle(h, report);
    expect(second.released()).toBe(1);
    expect(h.exec.workers).toHaveLength(0);
  });

  test('the input must fit the idle region, which a host may size for a small workbook', async () => {
    const { h } = workbookHost();
    expect(await open(h, { ...KEY, input: input(new Uint8Array(1025)) })).toMatchObject({
      ok: false,
      reason: 'input-too-large',
    });
    // A 3439-byte input fits a 4 KiB idle region: it is evicted and restored as stored.
    const padded = (value: string) =>
      encodeBook({ stale: true, sheets: [[{ r: 0, c: 0, v: { kind: 'string', value } }]] });
    const book = padded('x'.repeat(3439 - padded('').length));
    expect(book.length).toBe(3439);
    const big = workbookHost({}, (x) => x, { idleStorageBytes: 4096 }).h;
    expect((await open(big, { ...KEY, input: input(book, book.length, 512) })).ok).toBe(true);
    const worker = big.exec.workers[0];
    if (worker === undefined) throw new Error('worker');
    worker.pressure = 'recycle-soon';
    await big.advance(200);
    expect(big.supervisor.counters().residency.evictionsCompleted).toBe(1);
    expect(await open(big, KEY)).toMatchObject({ ok: true, value: { mode: 'restore' } });
  });

  test('two losses of the opened revision quarantine the session', async () => {
    const { h } = workbookHost();
    await open(h, { ...KEY, input: input(BYTES) });
    h.exec.workers[0]?.crash();
    await h.advance(100);
    expect((await open(h, KEY)).ok).toBe(true);
    expect((await read(h, 1, query(2))).page?.ok).toBe(true);
    h.exec.workers[1]?.crash();
    await h.advance(100);
    expect(await open(h, KEY)).toMatchObject({
      ok: false,
      reason: 'residency',
      residency: 'quarantined',
    });
  });
});

describe('open and read consistency', () => {
  test('the memory reading after the load decides the first read', async () => {
    const script: WorkerScript = { sampledMemoryBytes: 10 * 1024 * 1024 };
    const { h } = workbookHost({}, (handlers) => ({
      open: async (context) => {
        const reply = await handlers.open(context);
        script.sampledMemoryBytes = 770 * 1024 * 1024; // the load allocated
        return reply;
      },
    }));
    h.exec.scripts.push(script);
    expect((await open(h, { ...KEY, input: input(BYTES) })).ok).toBe(true);
    const sent = h.supervisor.submit({
      kind: 'view',
      ...KEY,
      request: 1,
      revision: 1,
      query: query(2),
      sink: recordingSink().sink,
    });
    expect(sent).toMatchObject({ ok: false, reason: 'admission', admission: 'memory-soft-limit' });
  });

  test('an open never reports success without the summary of a live worker', async () => {
    const { h } = workbookHost();
    await open(h, { ...KEY, input: input(BYTES) });
    const again = h.supervisor.open(KEY);
    h.exec.workers[0]?.crash();
    const result = await settle(h, again);
    if (result.ok) expect(result.value.workbook).toEqual(SUMMARY);
    else expect(result).toMatchObject({ reason: 'residency', residency: 'not-resident' });
  });

  test('a live request with the same identity and another query is refused', async () => {
    const { h } = workbookHost();
    await open(h, { ...KEY, input: input(BYTES) });
    const submit = (q: ViewQuery) =>
      h.supervisor.submit({
        kind: 'view',
        ...KEY,
        request: 1,
        revision: 1,
        query: q,
        sink: recordingSink().sink,
      });
    expect(submit(query(2))).toMatchObject({ ok: true, outcome: 'queued' });
    expect(submit({ ...query(2), sheet: 1 })).toMatchObject({
      ok: false,
      reason: 'admission',
      admission: 'request-reused',
    });
    expect(submit(query(2))).toMatchObject({ ok: true, outcome: 'duplicate' });
  });

  test('a fresh formula in a stale workbook is withheld and the read fails', async () => {
    const { h } = workbookHost({}, () => ({
      view: async (context) => {
        const got = await collectBody(context.body, VIEW_QUERY_BYTES);
        const q = got.ok ? decodeViewQuery(got.bytes) : undefined;
        if (q === undefined) throw new Error('query');
        const writer = new PageWriter(q, 4096);
        const fresh = { kind: 'number', value: 5 } as const;
        writer.add({ row: 0, col: 1, value: fresh, formula: true, stale: false, origin: 'stored' });
        return { ok: true, bytes: writer.finish(null) };
      },
    }));
    await open(h, { ...KEY, input: input(BYTES) });
    const { page, out } = await read(h, 1, query(2));
    expect(page).toBeUndefined();
    expect(out.ended[0]?.cause).toBe('failed');
    expect(h.supervisor.counters().supervisor.events.repliesInvalid).toBe(1);
  });

  test('a retry after a failed read must name the same query, its continuation included', async () => {
    let fail = false;
    const { h } = workbookHost({}, (handlers) => ({
      view: async (context) => {
        const reply = await handlers.view(context);
        if (!fail || !reply.ok) return reply;
        const bytes = reply.bytes.slice();
        bytes[16 + 3] = 9; // another sheet: the check fails the read
        return { ok: true, bytes };
      },
    }));
    await open(h, { ...KEY, input: input(BYTES) });
    const first = await read(h, 1, query(2));
    if (first.page?.ok !== true || first.page.next === null) throw new Error('page');
    const cursor = first.page.next;
    fail = true;
    expect((await read(h, 2, query(2, cursor))).out.ended[0]?.cause).toBe('failed');
    fail = false;
    const changed: ViewQuery[] = [
      query(2),
      query(3, cursor),
      // A cursor carries its area, so an area change goes without one.
      { ...query(2), area: { ...AREA, c1: 100 } },
    ];
    for (const q of changed)
      expect((await read(h, 2, q)).sent).toMatchObject({
        ok: false,
        reason: 'admission',
        admission: 'request-reused',
      });
    const retry = await read(h, 2, query(2, cursor));
    expect(retry.sent).toMatchObject({ ok: true });
    expect(retry.page).toMatchObject({ ok: true });
  });

  test('a cell above the reply budget reaches the caller as a typed refusal', async () => {
    const wide: SyntheticBook = {
      stale: false,
      sheets: [[{ r: 0, c: 0, v: { kind: 'string', value: 'w'.repeat(600) } }]],
    };
    const { h } = workbookHost();
    await open(h, { ...KEY, input: input(encodeBook(wide)) });
    const { page, out } = await read(h, 1, query(2));
    expect(page).toEqual({ ok: false, refusal: 'page-too-small', revision: 1 });
    expect(out.ended[0]?.cause).toBe('completed');
  });
});

describe('open signal', () => {
  const total = (h: Host) =>
    Object.values(h.supervisor.counters().residency.sessions).reduce((n, v) => n + v, 0);

  test('an aborted signal or a value that is not a signal refuses before a slot', async () => {
    const { h } = workbookHost();
    const gone = new AbortController();
    gone.abort();
    expect(await open(h, { ...KEY, input: input(BYTES), signal: gone.signal })).toMatchObject({
      ok: false,
      reason: 'aborted',
    });
    const fake = { aborted: false, addEventListener: () => undefined } as unknown as AbortSignal;
    expect(await open(h, { ...KEY, input: input(BYTES), signal: fake })).toMatchObject({
      ok: false,
      reason: 'invalid-command',
    });
    expect(h.exec.workers).toHaveLength(0);
    holdsNothing(h);
  });

  test('an abort during the upload stops it before a worker starts', async () => {
    const { h } = workbookHost();
    const stalled = stalledInput();
    const host = new AbortController();
    const pending = h.supervisor.open({ ...KEY, input: stalled.input, signal: host.signal });
    await h.exec.flush();
    host.abort();
    expect(await settle(h, pending)).toMatchObject({ ok: false, reason: 'aborted' });
    expect(stalled.released()).toBe(1);
    expect(h.exec.workers).toHaveLength(0);
    holdsNothing(h);
    expect((await open(h, { ...KEY, input: input(BYTES) })).ok).toBe(true);
  });

  test('an abort after the worker started closes the session before open answers', async () => {
    const handed: number[] = [];
    const host = new AbortController();
    const { h } = workbookHost(
      {},
      (handlers) => ({
        open: async (context) => {
          const reply = await handlers.open(context);
          host.abort();
          return reply;
        },
      }),
      {},
      {
        handoff: async (context) => {
          handed.push(context.session);
          return { kind: 'handed-off' };
        },
      }
    );
    const opened = await open(h, { ...KEY, input: input(BYTES), signal: host.signal });
    expect(opened).toEqual({ ok: false, reason: 'aborted', residency: 'none' });
    expect(handed).toEqual([KEY.session]);
    expect(total(h)).toBe(0);
  });

  test('a refused close after an abort is named in the answer', async () => {
    const host = new AbortController();
    const { h } = workbookHost({}, (handlers) => ({
      open: async (context) => {
        const reply = await handlers.open(context);
        host.abort();
        return reply;
      },
    }));
    const opened = await open(h, { ...KEY, input: input(BYTES), signal: host.signal });
    expect(opened).toMatchObject({ ok: false, reason: 'aborted' });
    if (!opened.ok) expect(opened.residency).not.toBe('none');
  });

  test('an abort of an open that found the session resident, or after open answered, keeps it', async () => {
    const { h } = workbookHost();
    const host = new AbortController();
    expect((await open(h, { ...KEY, input: input(BYTES), signal: host.signal })).ok).toBe(true);
    host.abort();
    const again = new AbortController();
    const second = h.supervisor.open({ ...KEY, signal: again.signal });
    again.abort();
    expect(await settle(h, second)).toEqual({ ok: false, reason: 'aborted', residency: 'none' });
    const { page } = await read(h, 1, query(2));
    expect(page).toMatchObject({ ok: true });
  });
});
