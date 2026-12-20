/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// `WorkbookSupervisor.ownerForgotten`: true only when no resident, job, residency record or
// admission memory can affect the owner. Synthetic inputs, a manual clock and the fake executor.
import { describe, expect, test } from 'bun:test';
import {
  BYTES,
  type Host,
  KEY,
  input,
  open,
  query,
  read,
  settle,
  workbookHost,
} from './workbook-host';

const DOC = { tenant: KEY.tenant, workbook: KEY.workbook };
const TENANT = { tenant: KEY.tenant };
const forgot = (h: Host, owner: unknown) =>
  h.supervisor.ownerForgotten(owner as { tenant: number; workbook?: number });
const finish = (h: Host) => settle(h, h.supervisor.close());
/** A host whose close hands the session off, so a close releases it. */
const host = () =>
  workbookHost({}, (x) => x, {}, { handoff: async () => ({ kind: 'handed-off' }) });

describe('ownerForgotten', () => {
  test('keeps an open owner; forgets it after a completed read and a close', async () => {
    const { h } = host();
    expect([forgot(h, DOC), forgot(h, TENANT)]).toEqual([true, true]);
    await open(h, { ...KEY, input: input(BYTES) });
    expect([forgot(h, DOC), forgot(h, TENANT)]).toEqual([false, false]);
    // Another workbook of the same tenant holds nothing.
    expect(forgot(h, { ...DOC, workbook: 99 })).toBe(true);
    expect((await read(h, 1, query(1))).pages.length).toBe(1);
    expect(forgot(h, DOC)).toBe(false);
    expect((await settle(h, h.supervisor.closeSession(KEY.session))).ok).toBe(true);
    expect([forgot(h, { tenant: 2 }), forgot(h, { ...DOC, workbook: 99 })]).toEqual([true, true]);
    expect(forgot(h, DOC)).toBe(true);
    expect(forgot(h, TENANT)).toBe(true);
    await finish(h);
  });

  test('keeps a stored, a detached and a reading owner', async () => {
    for (const state of ['stored', 'detached', 'reading'] as const) {
      const { h } = host();
      await open(h, { ...KEY, input: input(BYTES) });
      const worker = h.exec.workers[0]!;
      let reading: Promise<unknown> | undefined;
      if (state === 'stored') worker.pressure = 'recycle-soon';
      if (state === 'detached') worker.crash();
      if (state === 'reading') {
        worker.pair.hold('b', true);
        reading = read(h, 1, query(1));
      }
      await h.advance(200);
      expect([state, forgot(h, DOC), forgot(h, TENANT)]).toEqual([state, false, false]);
      if (state === 'reading') {
        worker.pair.hold('b', false);
        await settle(h, reading!);
      }
      expect((await settle(h, h.supervisor.closeSession(KEY.session))).ok).toBe(true);
      expect([state, forgot(h, DOC)]).toEqual([state, true]);
      await finish(h);
    }
  });

  test('never forgets an owner with a charged budget, at any age', async () => {
    const { h } = host();
    await open(h, { ...KEY, input: input(BYTES) });
    const worker = h.exec.workers[0]!;
    worker.pair.hold('b', true);
    const reading = read(h, 1, query(1));
    await h.advance(100);
    h.supervisor.cancel(KEY.session, 1);
    worker.pair.hold('b', false);
    await settle(h, reading);
    await settle(h, h.supervisor.closeSession(KEY.session));
    for (let i = 0; i < 12; i++) await h.advance(60_000);
    expect([forgot(h, DOC), forgot(h, TENANT)]).toEqual([false, false]);
    expect(h.supervisor.records().at(-1)?.cause).toBe('cancelled');
    await finish(h);
  });

  test('distinct workbooks keep opening when each forgotten owner leaves', async () => {
    for (const forget of [true, false]) {
      const { h } = host();
      const failures: number[] = [];
      for (let n = 1; n <= 12; n++) {
        const key = { tenant: 1, workbook: 100 + n, session: 1000 + n };
        if (!(await open(h, { ...key, input: input(BYTES) })).ok) failures.push(n);
        const data = await read(h, 1, query(1), key);
        if (data.pages.length !== 1) failures.push(n);
        await settle(h, h.supervisor.closeSession(key.session));
        if (forget) expect(forgot(h, { tenant: 1, workbook: key.workbook })).toBe(true);
      }
      expect(failures).toEqual(forget ? [] : [9, 10, 11, 12]);
      await finish(h);
    }
  });

  test('keeps an owner whose close failed its handoff: residency still holds the session', async () => {
    const { h } = workbookHost();
    await open(h, { ...KEY, input: input(BYTES) });
    const closed = await settle(h, h.supervisor.closeSession(KEY.session));
    expect(closed).toMatchObject({ ok: false, residency: 'handoff-failed' });
    expect([forgot(h, DOC), forgot(h, TENANT)]).toEqual([false, false]);
    await finish(h);
  });

  test('a bad owner answers false and changes nothing', async () => {
    const { h } = host();
    const throwing = Object.defineProperty({}, 'tenant', {
      get: () => {
        throw new Error('owner');
      },
    });
    const bad = [null, 7, {}, { tenant: 0 }, { tenant: 1.5 }, { ...DOC, workbook: -1 }, throwing];
    for (const owner of bad) expect(forgot(h, owner)).toBe(false);
    expect(forgot(h, DOC)).toBe(true);
    await finish(h);
  });
});
