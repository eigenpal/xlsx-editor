/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// A save after the worker that calculated is gone (server task 2.4; design section 5, "Save and
// recovery"). The results of a run live in its worker only. An idle eviction or a worker loss
// drops them, and the restored worker holds the committed revision with no result. A save must
// then ask for a new calculation: never a file without the results that the host confirmed.
// The manual clock passes the idle limit. No worker process runs, and no test waits.
//
// The formulas (`x:f`, `CT_CellFormula`, ECMA-376 Part 1, 18.3.1.40) have no cached value (`x:v`,
// 18.3.1.96) in the input.
import { describe, expect, test } from 'bun:test';
import { ConnectionController } from '../../../../core/src/editor/connection/controller.ts';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { readZip } from '@eigenpal/ooxml-core';
import { fixture } from '../../authority/__tests__/support';
import { attachWorkbookEdits } from '../../workbook-access/supervised-edits';
import { bindWorkbookConnection } from '../../workbook-connection/binding/binding';
import { ManualScheduler } from '../../workbook-connection/__tests__/harness';
import { calculationWriterHost } from './calculation-writer-host';
import { AREA_ALL, editCommand, input } from './writer-host';

/** Past the idle limit of the test profile (60 s), and before its retention limit (120 s). */
const IDLE_MS = 65_000;

const book = (calcPr = 'calcMode="manual"', last = 'B1+B2', b1?: number) =>
  buildXlsx({
    calcPr,
    sheets: [
      {
        name: 'S',
        rows:
          row(1, [c('A1', 1), c('B1', b1, { f: 'A1*2' })]) +
          row(2, [c('A2', 2), c('B2', undefined, { f: 'A2*2' })]) +
          row(4, [c('D4', undefined, { f: last })]),
      },
    ],
  });

const twoSheets = () =>
  buildXlsx({
    calcPr: 'calcMode="manual"',
    sheets: ['S', 'T'].map((name) => ({
      name,
      rows: row(1, [c('A1', 1), c('B1', undefined, { f: 'A1*2' })]),
    })),
  });

const numbers = () =>
  buildXlsx({ calcPr: 'calcMode="manual"', sheets: [{ name: 'S', rows: row(1, [c('A1', 1)]) }] });

async function start(bytes: Uint8Array = book()) {
  let holdReply = false;
  const host = calculationWriterHost({
    extra: (w) => ({
      calculate: async (context) => {
        const reply = await w.calculate(context);
        if (holdReply) host.exec.workers.at(-1)!.pair.hold('a', true);
        return reply;
      },
    }),
  });
  const f = fixture();
  const edits = attachWorkbookEdits(f.authority, host.supervisor);
  const token = f.grant(f.a, {
    operations: ['workbook.edit', 'workbook.read', 'workbook.calculate', 'output.deliver'],
  });
  const opened = await host.settle(
    edits.open({
      token,
      tenant: f.a.tenant,
      principal: 'user-1',
      document: f.a.document,
      upload: input(bytes),
    })
  );
  if (!opened.ok) throw new Error(`open: ${opened.failure}`);
  const { handle, revision, summary } = opened.value;
  const calculate = (at: number, sheet?: number) =>
    host.settle(
      edits.calculate(handle, token, {
        revision: at,
        job: 'explicit',
        mode: 'manual',
        scope:
          sheet === undefined ? { kind: 'workbook' } : { kind: 'sheet', sheet, allFormulas: false },
      })
    );
  /** A save. A delivered copy gives its status and its cached values by reference. */
  async function save(
    at: number,
    kind: 'plain' | 'stale-save' = 'plain',
    unattended = false
  ): Promise<object> {
    const signal = new AbortController().signal;
    const result = await host.settle(
      edits.save(handle, token, { kind, unattended, revision: at, maxOutputBytes: 4096, signal })
    );
    if (!result.ok) return { failure: result.failure, offers: result.offers };
    const parts: Uint8Array[] = [];
    const chunks = result.value.chunks[Symbol.asyncIterator]();
    for (;;) {
      const step = await host.settle(chunks.next());
      if (step.done) break;
      parts.push(step.value);
    }
    const file = new Uint8Array(Buffer.concat(parts));
    const zip = readZip(file);
    if (!zip.ok) throw new Error(zip.reason);
    const text = (path: string) => new TextDecoder().decode(zip.entries.get(path));
    const cached = Object.fromEntries(
      Array.from(
        text('/xl/worksheets/sheet1.xml').matchAll(
          /<c r="([A-Z]+\d+)"[^>]*><f>[^<]*<\/f><v>([^<]*)<\/v>/g
        ),
        (m) => [m[1]!, Number(m[2])]
      )
    );
    const { caches, incomplete } = result.value.status;
    const reload = /<calcPr[^>]*fullCalcOnLoad="1"/.test(text('/xl/workbook.xml'));
    return { caches, incomplete, cached, reload, sha256: result.value.status.sha256 };
  }
  const read = (at: number, generation = 0, writerToken?: number) =>
    host.settle(
      edits.read(handle, token, {
        revision: at,
        generation,
        ...(writerToken === undefined ? {} : { writerToken }),
        sheet: 0,
        area: AREA_ALL,
        maxCells: 16,
        after: null,
      })
    );
  return {
    host,
    edits,
    handle,
    token,
    revision,
    summary,
    calculate,
    save,
    read,
    edit: (base: number, value: number) =>
      host.settle(
        edits.write(
          handle,
          token,
          editCommand({
            generation: handle.generation,
            requestId: base,
            baseRevision: base,
            cells: [['A1', value]],
          })
        )
      ),
    /** A run that publishes in the worker, but whose reply never reaches the caller. */
    async cancelledReply() {
      const controller = new AbortController();
      const { pair } = host.exec.workers.at(-1)!;
      holdReply = true;
      const pending = edits.calculate(handle, token, {
        revision: 1,
        job: 'explicit',
        mode: 'manual',
        scope: { kind: 'workbook' },
        signal: controller.signal,
      });
      await host.advance(250);
      controller.abort();
      await host.advance(50);
      pair.hold('a', false);
      holdReply = false;
      const result = await host.settle(pending);
      await host.advance(150);
      return result;
    },
    /** The worker goes: idle for longer than its limit, or lost. */
    async retire(how: 'idle' | 'lost' = 'idle') {
      const before = host.supervisor.counters().residency;
      if (how === 'lost') {
        host.exec.workers.at(-1)!.crash();
        await host.advance(100);
      } else await host.advance(IDLE_MS);
      const after = host.supervisor.counters().residency;
      expect(after.evictionsCompleted - before.evictionsCompleted).toBe(how === 'idle' ? 1 : 0);
      expect(after.workerLosses - before.workerLosses).toBe(how === 'idle' ? 0 : 1);
    },
    async end() {
      await host.settle(edits.dispose());
      await host.settle(host.supervisor.close());
      expect(f.authority.counters().activeDecisions).toBe(0);
    },
  };
}

const REQUIRED = {
  failure: 'calculation-required',
  offers: ['calculate-and-save', 'stale-save'],
};
const COMPLETE = { caches: 'current', incomplete: false, reload: false };

describe('a save after the worker that calculated is gone', () => {
  for (const how of ['idle', 'lost'] as const)
    for (const edited of [false, true])
      test(`${edited ? 'edited' : 'unedited'}, ${how}: calculate again, then save`, async () => {
        const s = await start();
        try {
          if (edited) expect(await s.edit(1, 3)).toMatchObject({ ok: true });
          const at = edited ? 2 : 1;
          const cached = edited ? { B1: 6, B2: 4, D4: 10 } : { B1: 2, B2: 4, D4: 6 };
          expect(await s.calculate(at)).toMatchObject({ ok: true });
          // The control: the worker that calculated saves every result.
          expect(await s.save(at)).toMatchObject({ ...COMPLETE, cached });
          await s.retire(how);
          expect(await s.save(at)).toEqual(REQUIRED);
          // A refusal repeats, and it starts no run.
          expect(await s.save(at)).toEqual(REQUIRED);
          expect(await s.save(at, 'plain', true)).toEqual({
            failure: 'calculation-required',
            offers: ['calculate-and-save'],
          });
          expect(await s.calculate(at)).toMatchObject({
            ok: true,
            value: { counts: { evaluations: 3 } },
          });
          expect(await s.save(at)).toMatchObject({ ...COMPLETE, cached });
        } finally {
          await s.end();
        }
      });

  test('the first save after the idle time is refused too', async () => {
    const s = await start();
    try {
      expect(await s.calculate(1)).toMatchObject({ ok: true });
      await s.retire();
      expect(await s.save(1)).toEqual(REQUIRED);
    } finally {
      await s.end();
    }
  });
});

describe('the other saves around a lost result', () => {
  test('a read that restores the worker does not hide the loss', async () => {
    const s = await start();
    try {
      const run = await s.calculate(1);
      if (!run.ok) throw new Error(run.failure);
      await s.retire();
      // The old result is refused, and the restored worker has no result.
      expect(await s.read(1, run.value.resultSequence, run.value.writerToken)).toMatchObject({
        ok: true,
        value: { page: { ok: false, refusal: 'stale-generation', generation: 0 } },
      });
      expect(await s.read(1)).toMatchObject({ ok: true, value: { page: { ok: true } } });
      expect(await s.save(1)).toEqual(REQUIRED);
    } finally {
      await s.end();
    }
  });

  for (const seen of ['read', 'save'] as const)
    test(`a result that only a ${seen} showed is not dropped`, async () => {
      const s = await start();
      try {
        expect(await s.cancelledReply()).toMatchObject({ ok: false, failure: 'cancelled' });
        if (seen === 'read') {
          const moved = await s.read(1);
          if (!moved.ok || moved.value.page.ok) throw new Error('expected a new result');
          const { generation, writerToken } = moved.value.page;
          expect(await s.read(1, generation, writerToken)).toMatchObject({
            ok: true,
            value: { page: { ok: true, generation: 1 } },
          });
        } else expect(await s.save(1)).toMatchObject(COMPLETE);
        await s.retire();
        expect(await s.save(1)).toEqual(REQUIRED);
      } finally {
        await s.end();
      }
    });

  test('an explicit stale save keeps the stored values and records incomplete calculation', async () => {
    // B1 has an old cached value. The run replaces it with 2.
    const s = await start(book('calcMode="manual"', 'B1+B2', 99));
    try {
      expect(await s.calculate(1)).toMatchObject({ ok: true });
      await s.retire();
      expect(await s.save(1)).toEqual(REQUIRED);
      expect(await s.save(1, 'stale-save')).toMatchObject({
        caches: 'kept',
        incomplete: true,
        cached: { B1: 99 },
        reload: true,
      });
    } finally {
      await s.end();
    }
  });

  test('an incomplete result saves with its flags, and its loss is refused', async () => {
    const s = await start(book('calcMode="manual"', 'NOSUCH(B1)'));
    const partial = { caches: 'current', incomplete: true, cached: { B1: 2, B2: 4 }, reload: true };
    try {
      expect(await s.calculate(1)).toMatchObject({ ok: true, value: { counts: { current: 2 } } });
      expect(await s.save(1)).toMatchObject(partial);
      await s.retire();
      expect(await s.save(1)).toEqual(REQUIRED);
      expect(await s.calculate(1)).toMatchObject({ ok: true });
      expect(await s.save(1)).toMatchObject(partial);
    } finally {
      await s.end();
    }
  });

  test('one sheet calculated after a loss saves as incomplete; the workbook saves complete', async () => {
    const s = await start(twoSheets());
    try {
      expect(await s.calculate(1)).toMatchObject({ ok: true });
      expect(await s.save(1)).toMatchObject(COMPLETE);
      await s.retire();
      expect(await s.save(1)).toEqual(REQUIRED);
      expect(await s.calculate(1, 0)).toMatchObject({ ok: true });
      expect(await s.save(1)).toMatchObject({ incomplete: true, cached: { B1: 2 }, reload: true });
      expect(await s.calculate(1)).toMatchObject({ ok: true });
      expect(await s.save(1)).toMatchObject(COMPLETE);
    } finally {
      await s.end();
    }
  });

  test('calcOnSave="0" does not drop a confirmed result', async () => {
    const s = await start(book('calcMode="manual" calcOnSave="0"'));
    try {
      expect(await s.calculate(1)).toMatchObject({ ok: true });
      await s.retire();
      expect(await s.save(1)).toEqual(REQUIRED);
      // A later edit has no confirmed result: the setting saves it with incomplete flags.
      expect(await s.edit(1, 3)).toMatchObject({ ok: true });
      expect(await s.save(2)).toMatchObject({ caches: 'kept', incomplete: true, reload: true });
    } finally {
      await s.end();
    }
  });
});

describe('a save that lost no confirmed result', () => {
  for (const how of ['idle', 'lost'] as const)
    test(`never calculated, ${how}: the unchanged file saves as it is`, async () => {
      const s = await start();
      try {
        const before = await s.save(1);
        expect(before).toMatchObject({ caches: 'none', incomplete: null, cached: {} });
        await s.retire(how);
        expect(await s.save(1)).toEqual(before);
      } finally {
        await s.end();
      }
    });

  test('a calculated workbook with no formula stays an unchanged file', async () => {
    const s = await start(numbers());
    try {
      expect(await s.calculate(1)).toMatchObject({ ok: true });
      await s.retire();
      expect(await s.save(1)).toMatchObject({ caches: 'none', incomplete: null });
    } finally {
      await s.end();
    }
  });
});

describe('the client after a refused save', () => {
  /** A session with its bridge and a client that shows the sheet. */
  async function connected() {
    const s = await start();
    const messages: string[] = [];
    const connection = bindWorkbookConnection({
      edits: s.edits,
      handle: s.handle,
      generation: s.handle.generation,
      revision: s.revision,
      summary: s.summary,
      sheets: ['S'],
      mode: 'manual',
      grant: () => s.token,
      send: (m) => messages.push(JSON.stringify(m)),
      scheduler: new ManualScheduler(),
    });
    const { bridge } = connection;
    const client = new ConnectionController({
      transport: { send: (m) => bridge.receive(JSON.parse(JSON.stringify(m))) },
      scheduler: new ManualScheduler(),
    });
    const flush = async () => {
      for (let round = 0; round < 32; round++) {
        await s.host.settle(bridge.settled());
        if (messages.length === 0) return;
        for (const m of messages.splice(0)) client.receive(JSON.parse(m));
      }
      throw new Error('the wire never went quiet');
    };
    const total = () => client.view()?.cells.find((c) => c.row === 3 && c.col === 3);
    client.setView('S', { top: 0, left: 0, bottom: 3, right: 3 });
    client.connect();
    await flush();
    return {
      s,
      bridge,
      client,
      flush,
      total,
      async calculate() {
        client.calculate();
        await flush();
      },
      expectCurrent() {
        expect(client.status()).toMatchObject({ calculation: 'current', view: 'current' });
        expect(total()).toMatchObject({ text: '6', state: 'current' });
      },
      async end() {
        client.dispose();
        connection.dispose();
        await s.end();
      },
    };
  }
  const SAVED = { ...COMPLETE, cached: { B1: 2, B2: 4, D4: 6 } };

  /** `reports`: the host tells the bridge of the refusal. The client recovers in both cases. */
  for (const reports of [true, false])
    test(`shows no current result (${reports ? 'host report' : 'client only'})`, async () => {
      const { s, bridge, client, flush, total, calculate, expectCurrent, end } = await connected();
      try {
        await calculate();
        expectCurrent();
        await s.retire();
        const results = client.results;
        expect(await s.save(1)).toEqual(REQUIRED);
        if (reports) bridge.observe({ revision: 1, generation: 0 });
        else client.withdrawResults(results);
        await flush();
        expect(client.status()).toMatchObject({ calculation: 'stale', view: 'current' });
        expect(total()?.state).not.toBe('current');
        // A reconnect does not bring the lost result back.
        client.channelDown();
        bridge.channelDown();
        bridge.channelUp();
        client.channelUp();
        await flush();
        expect(client.status().calculation).toBe('stale');
        await calculate();
        expectCurrent();
        expect(await s.save(1)).toMatchObject(SAVED);
      } finally {
        await end();
      }
    });

  test('a host report after a newer calculation: one calculation recovers', async () => {
    const { s, bridge, client, flush, calculate, expectCurrent, end } = await connected();
    try {
      await calculate();
      await s.retire();
      expect(await s.save(1)).toEqual(REQUIRED);
      // The host has the refusal, and the client calculates before the host reports it.
      await calculate();
      expectCurrent();
      bridge.observe({ revision: 1, generation: 0 });
      await flush();
      // No read restores the result: the client shows none as current until a new run.
      expect(client.status()).toMatchObject({ calculation: 'stale', view: 'failed' });
      await calculate();
      expectCurrent();
      expect(await s.save(1)).toMatchObject(SAVED);
    } finally {
      await end();
    }
  });

  test('a late refusal in the client keeps a newer result, and reads it again', async () => {
    const { s, client, flush, calculate, expectCurrent, end } = await connected();
    try {
      await calculate();
      await s.retire();
      const results = client.results;
      expect(await s.save(1)).toEqual(REQUIRED);
      await calculate();
      client.withdrawResults(results);
      expect(client.status()).toMatchObject({ calculation: 'current' });
      await flush();
      expectCurrent();
      // The newer result is lost too: the same late refusal still finds the loss.
      await s.retire();
      client.withdrawResults(results);
      await flush();
      expect(client.status().calculation).toBe('stale');
    } finally {
      await end();
    }
  });
});
