/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Regression cases for caller code in workbook commands, the host execution gate, the launch
// wait, quarantine during a reopen, the formula count bound and late reads. Synthetic inputs, a
// manual clock and the fake executor only. Each case has a control.
import { describe, expect, test } from 'bun:test';
import type { WorkbookInput } from '../../workbook/protocol';
import { encodeBook } from '../../workbook/__tests__/test-reader';
import type { SupervisorEvent } from '../telemetry';
import {
  BYTES,
  type Host,
  KEY,
  holdsNothing,
  input,
  open,
  query,
  read,
  settle,
  workbookHost,
} from './workbook-host';

const ALT = { ...KEY, workbook: 12, session: 102 };
const finish = (h: Host) => settle(h, h.supervisor.close());

/** A one-chunk source that counts pulls and releases. */
function counted(): { source: WorkbookInput; pulls: () => number } {
  let pulls = 0;
  const iterator = {
    next: async () => (pulls++ ? { done: true as const, value: undefined } : { value: BYTES }),
    return: async () => ({ done: true as const, value: undefined }),
  };
  const chunks = { [Symbol.asyncIterator]: () => iterator };
  return { source: { declaredBytes: BYTES.length, chunks }, pulls: () => pulls };
}

describe('caller code in commands', () => {
  test('a getter that throws refuses the command; nothing runs and nothing escapes', async () => {
    for (const where of ['none', 'view', 'ended', 'query', 'session'] as const) {
      const { h } = workbookHost();
      await open(h, { ...KEY, input: input(BYTES) });
      const calls: string[] = [];
      const sink = { view: () => calls.push('view'), ended: () => calls.push('ended') };
      const q = query(1);
      const cmd = { kind: 'view' as const, ...KEY, request: 1, revision: 1, query: q, sink };
      const fail = {
        get: () => {
          throw new Error('caller');
        },
      };
      if (where === 'view' || where === 'ended') Object.defineProperty(sink, where, fail);
      if (where === 'query') Object.defineProperty(q, 'maxCells', fail);
      if (where === 'session') Object.defineProperty(cmd, 'session', fail);
      const sent = h.supervisor.submit(cmd);
      await h.advance(200);
      expect(sent).toMatchObject(where === 'none' ? { ok: true } : { reason: 'invalid-command' });
      expect(calls).toEqual(where === 'none' ? ['view', 'ended'] : []);
      expect(h.supervisor.counters().supervisor.events.sinkFailures).toBe(0);
      await finish(h);
    }
  });

  test('the query is read once, and a close inside a query getter refuses the read', async () => {
    const { h } = workbookHost();
    await open(h, { ...KEY, input: input(BYTES) });
    let gets = 0;
    const q = query(1);
    Object.defineProperty(q, 'sheet', { get: () => (++gets > 1 ? 1 : 0) });
    const steady = await read(h, 1, q);
    expect([gets, steady.page?.ok && steady.page.sheet]).toEqual([1, 0]);
    let closing: Promise<unknown> | undefined;
    const late = query(1);
    Object.defineProperty(late, 'sheet', { get: () => ((closing ??= h.supervisor.close()), 0) });
    const refused = await read(h, 2, late);
    expect(refused.sent).toMatchObject({ reason: 'closed' });
    expect(refused.out.ended).toEqual([]);
    await settle(h, closing!);
  });

  test('a close or an open from the input getter of an open is honored', async () => {
    for (const nested of ['close', 'open'] as const) {
      const { h } = workbookHost();
      const { source, pulls } = counted();
      let other: Promise<unknown> | undefined;
      const request = { ...KEY };
      Object.defineProperty(request, 'input', {
        get: () => {
          other ??=
            nested === 'close'
              ? h.supervisor.closeSession(KEY.session)
              : h.supervisor.open({ ...KEY, input: input(BYTES) });
          return source;
        },
      });
      const opened = await open(h, request as typeof request & { input: WorkbookInput });
      const second = await settle(h, other!);
      if (nested === 'close') {
        expect(opened).toMatchObject({ ok: false, reason: 'closed' });
        expect(pulls()).toBe(0);
        holdsNothing(h);
      } else {
        expect(opened.ok).toBe(true);
        expect(second).toMatchObject({ ok: false, reason: 'session-busy' });
      }
      await finish(h);
    }
  });
});

describe('input adoption and the launch wait', () => {
  test('an abort or the upload deadline stops the adoption reads', async () => {
    for (const cause of ['none', 'abort', 'deadline'] as const) {
      const { h } = workbookHost();
      const control = new AbortController();
      const reads: number[] = [];
      const saved = h.store.read.bind(h.store);
      h.store.read = async (region, offset, into) => {
        reads.push(offset);
        if (reads.length === 1 && cause === 'abort') control.abort();
        if (reads.length === 1 && cause === 'deadline') h.clock.advance(20_001);
        await saved(region, offset, into);
      };
      const padded = new Uint8Array(900).fill(32);
      padded.set(BYTES);
      const opened = await open(h, { ...KEY, input: input(padded), signal: control.signal });
      if (cause === 'none') expect(opened.ok).toBe(true);
      else {
        expect(opened).toMatchObject({ ok: false, residency: 'launch-failed' });
        expect([reads, h.exec.workers.length]).toEqual([[0], 0]);
        holdsNothing(h);
        expect((await open(h, { ...KEY, input: input(BYTES) })).ok).toBe(true);
      }
      await finish(h);
    }
  });

  test('an abort, a close or the deadline during the cleanup wait starts no worker', async () => {
    for (const cause of ['abort', 'close', 'deadline'] as const) {
      const { h } = workbookHost();
      h.exec.scripts.push({ cleanup: 'group-remains' });
      expect((await open(h, { ...KEY, input: input(BYTES) })).ok).toBe(true);
      let release!: (code: 'clean') => void;
      h.exec.reap = () => new Promise((resolve) => (release = resolve));
      h.exec.workers[0]!.crash();
      await h.advance(1_100);
      const control = new AbortController();
      const pending = h.supervisor.open({ ...ALT, input: input(BYTES), signal: control.signal });
      await h.advance(100);
      if (cause === 'abort') control.abort();
      if (cause === 'deadline') h.clock.advance(20_001);
      const closed = cause === 'close' ? h.supervisor.closeSession(ALT.session) : null;
      await h.advance(100);
      release('clean');
      expect(await settle(h, pending)).toMatchObject({ ok: false, residency: 'launch-failed' });
      await closed;
      expect(h.exec.workers.length).toBe(1);
      expect(h.supervisor.isReleased(ALT.session)).toBe(true);
      expect((await open(h, { ...ALT, input: input(BYTES) })).ok).toBe(true);
      await finish(h);
    }
  });

  test('an abort during the cleanup wait of a restore starts no worker', async () => {
    const { h } = workbookHost();
    await open(h, { ...ALT, input: input(BYTES) });
    h.exec.workers[0]!.pressure = 'recycle-soon';
    await h.advance(200);
    h.exec.scripts.push({ cleanup: 'group-remains' });
    await open(h, { ...KEY, input: input(BYTES) });
    let release!: (code: 'clean') => void;
    h.exec.reap = () => new Promise((resolve) => (release = resolve));
    h.exec.workers.at(-1)!.crash();
    await h.advance(1_100);
    const workers = h.exec.workers.length;
    const control = new AbortController();
    const pending = h.supervisor.open({ ...ALT, signal: control.signal });
    await h.advance(100);
    control.abort();
    await h.advance(100);
    release('clean');
    expect(await settle(h, pending)).toMatchObject({ ok: false, reason: 'aborted' });
    expect(h.exec.workers.length).toBe(workers);
    expect((await open(h, ALT)).ok).toBe(true);
    await finish(h);
  });
});

describe('host execution gate', () => {
  test('an open runs only when the gate answers true', async () => {
    for (const answer of [true, false, 'throw'] as const) {
      const { h } = workbookHost();
      let calls = 0;
      const checkExecution = () => {
        calls++;
        if (answer === 'throw') throw new Error('host');
        return answer;
      };
      const opened = await open(h, { ...KEY, input: input(BYTES), checkExecution });
      expect(calls).toBe(1);
      if (answer === true) expect(opened.ok).toBe(true);
      else {
        expect(opened).toMatchObject({ ok: false, reason: 'execution-denied' });
        expect(h.exec.workers.length).toBe(0);
        holdsNothing(h);
      }
      await finish(h);
    }
  });

  test('a restore runs only when the gate answers true', async () => {
    const { h } = workbookHost();
    await open(h, { ...KEY, input: input(BYTES) });
    h.exec.workers[0]!.pressure = 'recycle-soon';
    await h.advance(200);
    const denied = await open(h, { ...KEY, checkExecution: () => false });
    expect(denied).toMatchObject({ ok: false, reason: 'execution-denied' });
    expect(h.exec.workers.length).toBe(1);
    expect(await open(h, { ...KEY, checkExecution: () => true })).toMatchObject({ ok: true });
    await finish(h);
  });

  test('a queued read starts only when the gate answers true and the job is still wanted', async () => {
    for (const gate of ['allow', 'deny', 'throw', 'cancel', 'close'] as const) {
      const { h } = workbookHost();
      await open(h, { ...KEY, input: input(BYTES) });
      const checkExecution = () => {
        if (gate === 'throw') throw new Error('host');
        if (gate === 'cancel') h.supervisor.cancel(KEY.session, 1);
        if (gate === 'close') void h.supervisor.closeSession(KEY.session);
        return gate !== 'deny';
      };
      const begins = h.exec.workers[0]!.begins.length;
      const data = await read(h, 1, query(1), { checkExecution });
      expect(data.sent).toMatchObject({ ok: true });
      expect(h.exec.workers[0]!.begins.length - begins).toBe(gate === 'allow' ? 1 : 0);
      expect(data.pages.length).toBe(gate === 'allow' ? 1 : 0);
      expect(data.out.ended[0]?.cause).toBe(gate === 'allow' ? 'completed' : 'cancelled');
      await finish(h);
    }
  });
});

describe('quarantine, formula count and late reads', () => {
  test('worker losses while a stored workbook reopens reach quarantine', async () => {
    for (const mode of ['recover', 'restore'] as const) {
      let fail = false;
      const { h } = workbookHost({}, (handlers) => ({
        open: async (context) => {
          const reply = await handlers.open(context);
          if (fail) h.exec.workers.at(-1)!.crash();
          return reply;
        },
      }));
      await open(h, { ...KEY, input: input(BYTES) });
      if (mode === 'restore') h.exec.workers[0]!.pressure = 'recycle-soon';
      else h.exec.workers[0]!.crash();
      await h.advance(200);
      fail = true;
      const answers: unknown[] = [];
      for (let i = 0; i < 3; i++) answers.push((await open(h, KEY)) as unknown);
      expect(answers.at(-1)).toMatchObject({ ok: false, residency: 'quarantined' });
      expect(h.supervisor.counters().residency.workerLosses).toBe(2);
      await finish(h);
    }
  });

  test('a page with more formula cells than the summary declares is withheld', async () => {
    for (const formulas of [2, 1]) {
      const { h } = workbookHost();
      const cells = [0, 1].map((c) => ({ r: 0, c, f: true, v: { kind: 'number', value: 4 } }));
      const bytes = encodeBook({ formulas, sheets: [cells] } as Parameters<typeof encodeBook>[0]);
      await open(h, { ...KEY, input: input(bytes) });
      const data = await read(h, 1, query(4));
      expect(data.pages.length).toBe(formulas === 2 ? 1 : 0);
      expect(data.out.ended[0]?.cause).toBe(formulas === 2 ? 'completed' : 'failed');
      await finish(h);
    }
  });

  test('a read stopped while its page is in flight ends cancelled, and its retry runs', async () => {
    for (const stop of ['none', 'elapsed', 'cancel'] as const) {
      const holder: { h?: Host } = {};
      const onEvent = (event: SupervisorEvent) => {
        const h = holder.h!;
        if (event.kind !== 'operation-ended' || event.job !== 1) return;
        if (stop === 'elapsed') h.clock.advance(60_001);
        if (stop === 'cancel') h.supervisor.cancel(KEY.session, 1);
      };
      const { h } = workbookHost({}, undefined, {}, { onEvent });
      holder.h = h;
      await open(h, { ...KEY, input: input(BYTES) });
      const first = await read(h, 1, query(1));
      expect(first.pages.length).toBe(stop === 'none' ? 1 : 0);
      expect(first.out.ended[0]?.cause).toBe(stop === 'none' ? 'completed' : 'cancelled');
      // A completed read is a duplicate. An elapsed breach keeps its own budget refusal.
      const again = await read(h, 1, query(1));
      const expected = { none: 'duplicate-request', elapsed: 'elapsed-budget', cancel: null }[stop];
      if (expected === null) expect(again.pages.length).toBe(1);
      else expect(again.sent).toMatchObject({ admission: expected });
      await finish(h);
    }
  });
});
