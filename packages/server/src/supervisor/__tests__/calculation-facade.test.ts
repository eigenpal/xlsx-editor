/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// A manual calculation end to end (server task 3.7): the access facade (`attachWorkbookEdits`),
// the real host authority of the test fixture, the real supervisor of `writer-host.ts` and the
// real `calculate` handler of the workbook writer, in process. The committed synthetic workbook
// `fixtures/items/items-manual.xlsx` keeps manual calculation mode. No worker process runs.
import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { fixture } from '../../authority/__tests__/support';
import { attachWorkbookEdits } from '../../workbook-access/supervised-edits';
import { editCommand, input } from './writer-host';
import { calculationWriterHost } from './calculation-writer-host';

const BOOK = new Uint8Array(
  readFileSync(join(import.meta.dir, '../../../../../fixtures/items/items-manual.xlsx'))
);

async function start() {
  let holdReply = false;
  const host = calculationWriterHost({
    extra: (w) => ({
      calculate: async (ctx) => {
        const reply = await w.calculate(ctx);
        if (holdReply) host.exec.workers.at(-1)!.pair.hold('a', true);
        return reply;
      },
    }),
  });
  const f = fixture();
  const access = attachWorkbookEdits(f.authority, host.supervisor);
  const token = f.grant(f.a, {
    operations: ['workbook.edit', 'workbook.read', 'workbook.calculate'],
  });
  const opened = await host.settle(
    access.open({
      token,
      tenant: f.a.tenant,
      principal: 'user-1',
      document: f.a.document,
      upload: input(BOOK),
    })
  );
  if (!opened.ok) throw new Error(`open: ${opened.failure}`);
  const { handle } = opened.value;
  const calculate = (revision: number, kind: 'workbook' | 'full' | 'rebuild' = 'workbook') =>
    host.settle(
      access.calculate(handle, token, {
        revision,
        job: 'explicit',
        mode: 'manual',
        scope: { kind },
      })
    );
  const read = (revision: number, generation: number, writerToken?: number) =>
    host.settle(
      access.read(handle, token, {
        revision,
        generation,
        ...(writerToken === undefined ? {} : { writerToken }),
        sheet: 0,
        area: { r0: 1, c0: 1, r1: 3, c1: 3 },
        maxCells: 16,
        after: null,
      })
    );
  return {
    host,
    f,
    access,
    handle,
    token,
    calculate,
    read,
    holdNextReply() {
      holdReply = true;
    },
    edit: (requestId: number, baseRevision: number, cells: [string, number][]) =>
      host.settle(
        access.write(
          handle,
          token,
          editCommand({
            generation: handle.generation,
            requestId,
            baseRevision,
            sheet: 'Items',
            cells,
          })
        )
      ),
    async end() {
      await host.settle(access.dispose());
      await host.settle(host.supervisor.close());
      expect(f.authority.counters().activeDecisions).toBe(0);
    },
  };
}

type Started = Awaited<ReturnType<typeof start>>;

/** The cells of a delivered page as `row,col` to `[value, origin]`, or the page refusal. */
async function cells(s: Started, revision: number, generation: number, writerToken?: number) {
  const out = await s.read(revision, generation, writerToken);
  if (!out.ok) throw new Error(JSON.stringify(out));
  const page = out.value.page;
  if (!page.ok) return page;
  return Object.fromEntries(
    page.cells.map(
      (c) => [`${c.row},${c.col}`, ['value' in c.value ? c.value.value : null, c.origin]] as const
    )
  );
}

const STORED = { '1,3': [10, 'stored'], '2,3': [21, 'stored'], '3,3': [31, 'stored'] };

describe('manual calculation through the access facade', () => {
  test('a run calculates, and a read with its sequence and writer token sees it', async () => {
    const s = await start();
    expect(await cells(s, 1, 0)).toMatchObject({ ...STORED, '1,1': [2, 'stored'] });
    const first = await s.calculate(1);
    if (!first.ok) throw new Error(JSON.stringify(first));
    expect(first.value).toMatchObject({
      revision: 1,
      resultSequence: 1,
      run: 'dirty',
      joined: false,
      diagnostic: null,
      counts: { current: 3, evaluations: 3, reused: 0, errors: 0 },
    });
    expect(first.value.writerToken).toBeGreaterThan(0);
    expect(await cells(s, 1, 1, first.value.writerToken)).toEqual({
      '1,1': [2, 'stored'],
      '1,2': [5, 'stored'],
      '1,3': [10, 'proven'],
      '2,1': [3, 'stored'],
      '2,2': [7, 'stored'],
      '2,3': [21, 'proven'],
      '3,3': [31, 'proven'],
    });
    // A stored cursor cannot page across a publication.
    expect(await cells(s, 1, 0)).toMatchObject({
      ok: false,
      refusal: 'stale-generation',
      generation: 1,
      writerToken: first.value.writerToken,
    });
    await s.end();
  });

  test('a repeated run reuses the publication with the same sequence and token', async () => {
    const s = await start();
    const first = await s.calculate(1);
    if (!first.ok) throw new Error(JSON.stringify(first));
    for (let i = 0; i < 2; i++) {
      const again = await s.calculate(1);
      if (!again.ok) throw new Error(JSON.stringify(again));
      expect(again.value).toMatchObject({
        revision: 1,
        resultSequence: 1,
        writerToken: first.value.writerToken,
        generation: first.value.generation,
        run: 'dirty',
        counts: { current: 3, evaluations: 0, passes: 0, steps: 0, invalidated: 0, reused: 3 },
      });
      expect(await cells(s, 1, 1, first.value.writerToken)).toMatchObject({
        '1,3': [10, 'proven'],
        '3,3': [31, 'proven'],
      });
    }
    await s.end();
  });

  test('after an edit, a run of the new revision publishes the next sequence', async () => {
    const s = await start();
    const first = await s.calculate(1);
    if (!first.ok) throw new Error(JSON.stringify(first));
    expect(await s.edit(1, 1, [['B2', 4]])).toMatchObject({ ok: true, value: { revision: 2 } });
    // The edit does not make the stored result current, and the old revision cannot run.
    expect(await cells(s, 2, 0)).toMatchObject({ ...STORED, '1,1': [4, 'stored'] });
    expect(await s.calculate(1)).toMatchObject({ ok: false, failure: 'stale-revision' });
    const second = await s.calculate(2);
    if (!second.ok) throw new Error(JSON.stringify(second));
    expect(second.value).toMatchObject({
      revision: 2,
      resultSequence: 2,
      writerToken: first.value.writerToken,
      counts: { current: 3, evaluations: 2, reused: 1 },
    });
    expect(await cells(s, 2, 2, second.value.writerToken)).toMatchObject({
      '1,1': [4, 'stored'],
      '1,3': [20, 'proven'],
      '2,3': [21, 'proven'],
      '3,3': [41, 'proven'],
    });
    // The publication of revision 1 does not serve revision 2.
    expect(await cells(s, 2, 1, first.value.writerToken)).toMatchObject({
      ok: false,
      refusal: 'stale-generation',
    });
    await s.end();
  });

  test('a read with a wrong sequence or writer token is refused', async () => {
    const s = await start();
    const first = await s.calculate(1);
    if (!first.ok) throw new Error(JSON.stringify(first));
    const { writerToken } = first.value;
    expect(await s.read(1, 1)).toEqual({
      ok: false,
      failure: 'invalid-request',
      stage: 'admission',
    });
    for (const [generation, token] of [
      [2, writerToken],
      [1, writerToken + 1],
    ]) {
      expect(await cells(s, 1, generation, token)).toMatchObject({
        ok: false,
        refusal: 'stale-generation',
        revision: 1,
        generation: 1,
        writerToken,
      });
    }
    // The control: the exact sequence and token still read.
    expect(await cells(s, 1, 1, writerToken)).toMatchObject({ '3,3': [31, 'proven'] });
    await s.end();
  });

  test('full and rebuild runs publish with their own run kind', async () => {
    const s = await start();
    const full = await s.calculate(1, 'full');
    expect(full).toMatchObject({ ok: true, value: { resultSequence: 1, run: 'full' } });
    const rebuild = await s.calculate(1, 'rebuild');
    if (!full.ok || !rebuild.ok) throw new Error(JSON.stringify(rebuild));
    expect(rebuild.value).toMatchObject({ resultSequence: 2, run: 'rebuild' });
    expect(await cells(s, 1, 2, rebuild.value.writerToken)).toMatchObject({
      '1,3': [10, 'proven'],
      '3,3': [31, 'proven'],
    });
    await s.end();
  });
});

// Hold only the delivery callback. The job and its worker have already finished the read.
async function delayedPage(s: Started, generation: number, writerToken?: number) {
  const supervisor = s.host.supervisor;
  const submit = supervisor.submit.bind(supervisor);
  const held: (() => void)[] = [];
  supervisor.submit = (input) => {
    if (input.kind !== 'view') return submit(input);
    supervisor.submit = submit;
    return submit({
      ...input,
      sink: {
        ...input.sink,
        ended: (end) => {
          held.push(() => input.sink.ended(end));
        },
      },
    });
  };
  const page = s.read(1, generation, writerToken);
  await s.host.advance(250);
  expect(held).toHaveLength(1);
  return async () => {
    held[0]!();
    return s.host.settle(page);
  };
}

describe('publishing a view after the worker finishes the read', () => {
  for (const action of ['repeat', 'full', 'recover'] as const)
    test(`old proof after ${action}`, async () => {
      const s = await start();
      try {
        const first = await s.calculate(1);
        if (!first.ok) throw new Error(first.failure);
        const release = await delayedPage(s, first.value.resultSequence, first.value.writerToken);
        if (action === 'recover') {
          s.host.exec.workers.at(-1)!.crash();
          await s.host.advance(100);
          expect(await cells(s, 1, 0)).toMatchObject(STORED);
          expect(s.host.exec.workers.length).toBe(2);
        } else {
          const next = await s.calculate(1, action === 'repeat' ? 'workbook' : 'full');
          expect(next).toMatchObject({
            ok: true,
            value: { resultSequence: action === 'repeat' ? 1 : 2 },
          });
        }
        const result = await release();
        expect(result).toMatchObject(
          action === 'repeat'
            ? { ok: true, value: { page: { ok: true, generation: 1 } } }
            : { ok: false, failure: 'stale-revision' }
        );
      } finally {
        await s.end();
      }
    });

  test('a cancelled acknowledgement retires old pages and the next query sees the worker publication', async () => {
    const s = await start();
    const pair = s.host.exec.workers[0]!.pair;
    try {
      const release = await delayedPage(s, 0);
      s.holdNextReply();
      const controller = new AbortController();
      const pending = s.access.calculate(s.handle, s.token, {
        revision: 1,
        job: 'explicit',
        mode: 'manual',
        scope: { kind: 'workbook' },
        signal: controller.signal,
      });
      await s.host.advance(250);
      controller.abort();
      await s.host.advance(50);
      pair.hold('a', false);
      expect(await s.host.settle(pending)).toMatchObject({ ok: false, failure: 'cancelled' });
      await s.host.advance(150);
      const read = await s.read(1, 0);
      if (!read.ok || read.value.page.ok) throw new Error('expected a generation change');
      const page = read.value.page;
      expect(page).toMatchObject({ refusal: 'stale-generation', generation: 1 });
      expect(await cells(s, 1, 1, page.writerToken)).toMatchObject({ '3,3': [31, 'proven'] });
      expect(await release()).toMatchObject({ ok: false, failure: 'stale-revision' });
    } finally {
      pair.hold('a', false);
      await s.end();
    }
  });
});
