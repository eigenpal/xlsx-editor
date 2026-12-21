/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Workbook open and read through the supervisor (server task 2.2): host signals during setup,
// reentry from caller code, readings during a load, loss revisions, summary checks, host sinks
// and release. In process over the fake executor. Inputs are tiny and generated.
import { describe, expect, test } from 'bun:test';
import { collectBody } from '../../transport/incoming';
import {
  encodeOpenSummary,
  decodeOpenSummary,
  VIEW_QUERY_BYTES,
  decodeViewQuery,
} from '../../workbook/protocol';
import { PageWriter } from '../../workbook/view-page';
import type { ViewCell } from '../../workbook/protocol';
import { type SyntheticBook, encodeBook } from '../../workbook/__tests__/test-reader';
import type { WorkbookHandlers } from '../../workbook/handlers';
import { type WorkerScript, bytes, recordingSink } from './fakes';
import {
  BOOK,
  BYTES,
  type Host,
  KEY,
  holdsNothing,
  input,
  open,
  query,
  read,
  settle,
  stalledInput,
  workbookHost,
} from './workbook-host';

const MIB = 1024 * 1024;
const OTHER = encodeBook({
  ...BOOK,
  sheets: [
    BOOK.sheets[0]?.map((c, i) => (i === 0 ? { ...c, v: { kind: 'number', value: 8 } } : c)) ?? [],
  ],
} as SyntheticBook);

/** A view handler that answers one successful page with the given cells. */
function craftedView(cells: readonly ViewCell[]): Partial<WorkbookHandlers> {
  return {
    view: async (context) => {
      const got = await collectBody(context.body, VIEW_QUERY_BYTES);
      const q = got.ok ? decodeViewQuery(got.bytes) : undefined;
      if (q === undefined) throw new Error('query');
      const writer = new PageWriter(q, 4096);
      for (const cell of cells) writer.add(cell);
      return { ok: true, bytes: writer.finish(null) };
    },
  };
}

const cell = (formula: boolean, stale: boolean): ViewCell => ({
  row: 0,
  col: 1,
  value: { kind: 'number', value: 5 },
  formula,
  stale,
  origin: 'stored',
});

describe('host signal during setup', () => {
  test('an abort inside the caller code of the input releases it without a pull', async () => {
    for (const timing of ['input-chunks', 'iterator-get', 'factory', 'next-get'] as const) {
      const { h } = workbookHost();
      const host = new AbortController();
      const events: string[] = [];
      const at = (point: string) => {
        if (point === timing) host.abort();
      };
      const chunks = {
        get [Symbol.asyncIterator]() {
          at('iterator-get');
          return () => {
            at('factory');
            return {
              get next() {
                at('next-get');
                return async () => {
                  events.push('next');
                  return { done: true as const, value: undefined };
                };
              },
              return: async () => {
                events.push('return');
                return { done: true as const, value: undefined };
              },
            };
          };
        },
      };
      const request = {
        declaredBytes: BYTES.length,
        get chunks() {
          at('input-chunks');
          return chunks;
        },
      };
      const opened = await open(h, { ...KEY, input: request, signal: host.signal });
      expect([timing, opened]).toMatchObject([timing, { ok: false, reason: 'aborted' }]);
      expect([timing, events]).toEqual([timing, ['return']]);
      expect(h.exec.workers).toHaveLength(0);
      holdsNothing(h);
    }
  });

  test('a host listener that stops the abort event does not hide the abort', async () => {
    const { h } = workbookHost();
    const host = new AbortController();
    host.signal.addEventListener('abort', (event) => event.stopImmediatePropagation());
    let pulls = 0;
    const chunks = {
      [Symbol.asyncIterator]: () => ({
        next: async () => {
          pulls++;
          if (pulls === 1) host.abort();
          return pulls === 1
            ? { done: false as const, value: BYTES }
            : { done: true as const, value: undefined };
        },
      }),
    };
    const opened = await open(h, {
      ...KEY,
      input: { declaredBytes: BYTES.length, chunks },
      signal: host.signal,
    });
    expect(opened).toMatchObject({ ok: false, reason: 'aborted' });
    expect(pulls).toBe(1);
    expect(h.exec.workers).toHaveLength(0);
    holdsNothing(h);
  });
});

describe('reentry from caller code', () => {
  test('an open of the same session from the iterator factory is busy', async () => {
    const { h } = workbookHost();
    let inner: Promise<unknown> | undefined;
    const source = input(BYTES);
    const chunks = {
      [Symbol.asyncIterator]: () => {
        inner = h.supervisor.open({ ...KEY, input: input(OTHER) });
        return (source.chunks as AsyncIterable<Uint8Array>)[Symbol.asyncIterator]();
      },
    };
    const opened = await open(h, { ...KEY, input: { declaredBytes: BYTES.length, chunks } });
    expect(opened).toMatchObject({ ok: true, value: { mode: 'new' } });
    expect(await settle(h, inner as Promise<unknown>)).toMatchObject({
      ok: false,
      reason: 'session-busy',
    });
    const { page } = await read(h, 1, query(1));
    expect(page?.ok === true && page.cells[0]?.value).toEqual({ kind: 'number', value: 3 });
  });

  test('a close of the same session from the iterator factory fails the open', async () => {
    const { h } = workbookHost();
    let inner: Promise<unknown> | undefined;
    let returns = 0;
    const chunks = {
      [Symbol.asyncIterator]: () => {
        inner = h.supervisor.closeSession(KEY.session);
        return {
          next: async () => ({ done: true as const, value: undefined }),
          return: async () => {
            returns++;
            return { done: true as const, value: undefined };
          },
        };
      },
    };
    const opened = await open(h, { ...KEY, input: { declaredBytes: BYTES.length, chunks } });
    expect(opened).toMatchObject({ ok: false, reason: 'closed' });
    await settle(h, inner as Promise<unknown>);
    expect(returns).toBe(1);
    expect(h.exec.workers).toHaveLength(0);
    holdsNothing(h);
  });
});

describe('readings and revisions', () => {
  test('a reading taken during the load does not confirm the reservation', async () => {
    const script: WorkerScript = { sampledMemoryBytes: 10 * MIB };
    const ref: { host?: Host } = {};
    const { h } = workbookHost({}, (handlers) => ({
      open: async (context) => {
        // A reading during the load, before the parse allocates.
        ref.host?.clock.advance(1);
        void ref.host?.exec.workers.at(-1)?.record;
        const reply = await handlers.open(context);
        script.sampledMemoryBytes = 770 * MIB;
        return reply;
      },
    }));
    ref.host = h;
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

  test('a command at another revision does not reset the losses of the opened revision', async () => {
    const { h } = workbookHost();
    await open(h, { ...KEY, input: input(BYTES) });
    h.exec.workers[0]?.crash();
    await h.advance(100);
    expect((await open(h, KEY)).ok).toBe(true);
    h.supervisor.submit({
      kind: 'echo',
      ...KEY,
      request: 7,
      revision: 2,
      body: bytes(4),
      sink: recordingSink().sink,
    });
    await h.advance(100);
    h.exec.workers[1]?.crash();
    await h.advance(100);
    expect(await open(h, KEY)).toMatchObject({ ok: false, residency: 'quarantined' });
  });
});

describe('summary checks', () => {
  test('a page that contradicts the summary is withheld', async () => {
    const rewrite =
      (patch: object, shown = cell(true, false)) =>
      (handlers: WorkbookHandlers) => ({
        open: async (context: Parameters<WorkbookHandlers['open']>[0]) => {
          const reply = await handlers.open(context);
          const summary = reply.ok ? decodeOpenSummary(reply.bytes) : undefined;
          const bytes = summary && encodeOpenSummary({ ...summary, ...patch });
          return bytes === undefined ? reply : { ok: true as const, bytes };
        },
        ...craftedView([shown]),
      });
    const constant = cell(false, false);
    const cases: [string, object, ViewCell?][] = [
      ['every sheet stale', { workbookStale: false, staleSheets: 1 }],
      ['no formula', { workbookStale: false, staleSheets: 0, formulaCells: 0 }],
      // A constant cell: only the sheet count refuses it.
      ['no sheet', { workbookStale: false, staleSheets: 0, sheets: 0 }, constant],
    ];
    for (const [name, patch, shown] of cases) {
      const { h } = workbookHost({}, rewrite(patch, shown));
      await open(h, { ...KEY, input: input(BYTES) });
      const { page, out } = await read(h, 1, query(2));
      expect([name, page === undefined, out.ended[0]?.cause]).toEqual([name, true, 'failed']);
    }
    // Control: a fresh formula in a workbook that is not stale is delivered.
    const { h } = workbookHost({}, rewrite({ workbookStale: false, staleSheets: 0 }));
    await open(h, { ...KEY, input: input(BYTES) });
    expect((await read(h, 1, query(2))).page).toMatchObject({ ok: true });
  });
});

describe('host sinks', () => {
  test('a sink that rejects counts once and never escapes', async () => {
    const escaped: unknown[] = [];
    const onUnhandled = (reason: unknown) => escaped.push(reason);
    process.on('unhandledRejection', onUnhandled);
    try {
      const { h } = workbookHost();
      await open(h, { ...KEY, input: input(BYTES) });
      h.supervisor.submit({
        kind: 'view',
        ...KEY,
        request: 1,
        revision: 1,
        query: query(2),
        sink: {
          ended: () => Promise.reject(new Error('ended')),
          view: async () => {
            throw new Error('view');
          },
        },
      });
      await h.advance(100);
      await new Promise((resolve) => setTimeout(resolve, 10));
      expect(h.supervisor.counters().supervisor.events.sinkFailures).toBe(2);
      expect(escaped).toEqual([]);
    } finally {
      process.off('unhandledRejection', onUnhandled);
    }
  });
});

describe('release', () => {
  test('a session is released only when nothing of it stays', async () => {
    const handed: number[] = [];
    const { h } = workbookHost(
      {},
      (x) => x,
      {},
      {
        handoff: async (context) => {
          handed.push(context.session);
          return { kind: 'handed-off' };
        },
      }
    );
    expect(h.supervisor.isReleased(KEY.session)).toBe(true);
    let during: boolean | undefined;
    const stalled = stalledInput();
    const request = {
      ...KEY,
      get input() {
        during = h.supervisor.isReleased(KEY.session);
        return stalled.input;
      },
    };
    const pending = h.supervisor.open(request);
    expect(during).toBe(false);
    expect(h.supervisor.isReleased(KEY.session)).toBe(false);
    await settle(h, h.supervisor.closeSession(KEY.session));
    await settle(h, pending);
    expect(h.supervisor.isReleased(KEY.session)).toBe(true);
    await open(h, { ...KEY, input: input(BYTES) });
    expect(h.supervisor.isReleased(KEY.session)).toBe(false);
    expect((await settle(h, h.supervisor.closeSession(KEY.session))).ok).toBe(true);
    expect(handed).toEqual([KEY.session]);
    expect(h.supervisor.isReleased(KEY.session)).toBe(true);
    expect(h.supervisor.isReleased(0)).toBe(false);
  });
});
