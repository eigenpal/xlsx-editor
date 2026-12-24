/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Recovery and order of a connected session in the bridge (server task 5.1): a flood keeps the
// bridge's own steps, results keep the facade order, the steps of an ended channel start no view,
// a denial reaches the next channel once, and page credit belongs to one run. In-process, with the
// fake facade and timers of `harness.ts`.
import { describe, expect, test } from 'bun:test';
import type { BridgeCalculationResult } from '../ports';
import { ack, calculate, edit, GEN, hello, setup, view, type Setup } from './harness';

/** A calculation port whose runs end only when the test says so. */
function runs() {
  const ends: ((result: BridgeCalculationResult) => void)[] = [];
  return {
    ends,
    port: () => new Promise<BridgeCalculationResult>((resolve) => ends.push(resolve)),
  };
}

const ok = (generation: number, writerToken: number): BridgeCalculationResult => ({
  ok: true,
  revision: 1,
  generation,
  writerToken,
});

const states = (h: Setup) => h.of('calculation').map((m) => [m.runId, m.state]);

/** Holds the queue inside a facade read until the returned function runs. */
async function holdQueue(h: Setup): Promise<() => void> {
  let open!: () => void;
  h.access.gate = new Promise<void>((resolve) => (open = resolve));
  h.bridge.receive(view(1, 1));
  for (let i = 0; i < 8; i += 1) await null;
  expect(h.access.inflight).toBe(1);
  return () => {
    h.access.gate = null;
    open();
  };
}

describe('host observations during a slow read', () => {
  test('one invalidation covers all revisions that cannot fit', async () => {
    const h = setup({ limits: { maxQueue: 2 } });
    const release = await holdQueue(h);
    for (let revision = 2; revision <= 65; revision++) h.bridge.observe({ revision });
    h.bridge.observe({ revision: 8 });
    release();
    await h.bridge.settled();
    expect(h.of('invalidated').map((m) => m.revision)).toEqual([2, 65]);
    expect(h.calls.disconnect).toBe(0);
    expect(h.bridge.counters().floods).toBe(0);
  });
  test('a loss rejects older publications even after the queue fills', async () => {
    const h = setup({ limits: { maxQueue: 1 } });
    const release = await holdQueue(h);
    for (let generation = 1; generation <= 64; generation++)
      h.bridge.observe({ revision: 1, generation, writerToken: 7 });
    h.bridge.observe({ revision: 1, generation: 0 });
    h.bridge.observe({ revision: 1, generation: 63, writerToken: 7 });
    release();
    await h.bridge.settled();
    expect(h.of('invalidated')).toHaveLength(1);
    const count = states(h).length;
    expect(count).toBeLessThanOrEqual(1);
    h.bridge.observe({ revision: 1, generation: 64, writerToken: 7 });
    await h.bridge.settled();
    expect(states(h)).toHaveLength(count);
    h.bridge.observe({ revision: 1, generation: 1, writerToken: 8 });
    await h.bridge.settled();
    expect(states(h)).toHaveLength(count + 1);
  });
});

describe('a flood', () => {
  test('keeps the completion of a running calculation', async () => {
    const r = runs();
    const h = setup({ calculate: r.port, limits: { maxQueue: 2 } });
    await h.send(hello());
    await h.send(calculate(1));
    const release = await holdQueue(h);
    r.ends[0]!(ok(1, 1));
    for (let i = 0; i < 4; i += 1) await null;
    // Three client messages behind the read pass the bound of two.
    for (const m of [edit(1, 1), hello(), hello()]) h.bridge.receive(m);
    expect(h.bridge.counters().floods).toBe(1);
    expect(h.calls.disconnect).toBe(1);
    release();
    await h.bridge.settled();
    // The flooded client messages did not run; the completion did.
    expect(h.access.writes.length).toBe(0);
    h.bridge.channelUp();
    h.clear();
    await h.send(hello());
    expect(h.of('opened')[0]?.calculation).toBe('current');
    await h.send(calculate(1));
    expect(h.calls.calculate).toBe(2);
    expect(states(h)).toEqual([[2, 'queued']]);
  });

  test('counts client messages only: the bridge steps that wait take no place', async () => {
    const r = runs();
    const h = setup({ calculate: r.port, limits: { maxQueue: 1 } });
    await h.send(calculate(1));
    const release = await holdQueue(h);
    r.ends[0]!(ok(1, 1));
    for (let i = 0; i < 4; i += 1) await null;
    h.bridge.receive(hello());
    expect(h.bridge.counters().floods).toBe(0);
    release();
    await h.bridge.settled();
    expect(h.of('opened')[0]?.calculation).toBe('current');
  });
});

describe('result order', () => {
  test('a late observation of an older writer or generation is ignored', async () => {
    const h = setup();
    h.bridge.observe({ revision: 1, generation: 4, writerToken: 10 });
    await h.bridge.settled();
    expect(states(h)).toEqual([[1, 'current']]);
    for (const [generation, writerToken] of [
      [3, 10],
      [4, 10],
      [9, 9],
    ])
      h.bridge.observe({ revision: 1, generation, writerToken });
    await h.bridge.settled();
    expect(states(h)).toEqual([[1, 'current']]);
    expect(h.bridge.counters().lateMessages).toBe(2);
    // The controls: a later generation of the same writer, then a later writer, are newer.
    h.bridge.observe({ revision: 1, generation: 5, writerToken: 10 });
    h.bridge.observe({ revision: 1, generation: 1, writerToken: 11 });
    await h.bridge.settled();
    expect(states(h)).toEqual([
      [1, 'current'],
      [2, 'current'],
      [3, 'current'],
    ]);
    // A view reads the newest result.
    await h.send(view(1, 1));
    expect(h.access.reads.at(-1)).toMatchObject({ generation: 1, writerToken: 11 });
  });

  test('a delayed completion after a newer observation is not delivered', async () => {
    const r = runs();
    const h = setup({ calculate: r.port });
    await h.send(calculate(1));
    h.bridge.observe({ revision: 1, generation: 8, writerToken: 10 });
    await h.bridge.settled();
    h.clear();
    r.ends[0]!(ok(7, 10));
    await h.bridge.settled();
    expect(h.sent).toEqual([]);
    await h.send(view(1, 1));
    expect(h.access.reads.at(-1)).toMatchObject({ generation: 8, writerToken: 10 });
  });

  test('a repeated publication stays current, and a gone one does not return', async () => {
    const r = runs();
    const h = setup({ calculate: r.port });
    await h.send(calculate(1));
    r.ends[0]!(ok(5, 10));
    await h.bridge.settled();
    // The writer answers a repeated request with the same publication: still current.
    await h.send(calculate(1));
    r.ends[1]!(ok(5, 10));
    await h.bridge.settled();
    expect(states(h).slice(-1)).toEqual([[2, 'current']]);
    // The publication is gone (generation 0): a late answer that names it again is stale.
    await h.send(calculate(1));
    h.bridge.observe({ revision: 1, generation: 0 });
    await h.bridge.settled();
    r.ends[2]!(ok(5, 10));
    await h.bridge.settled();
    expect(states(h).slice(-1)).toEqual([[3, 'stale']]);
    h.clear();
    await h.send(hello());
    expect(h.of('opened')[0]?.calculation).toBe('stale');
  });

  /** A current result, then a loss report that names no result: the host can send it late. */
  async function reported() {
    const r = runs();
    const h = setup({ calculate: r.port });
    await h.send(calculate(1));
    r.ends[0]!(ok(5, 10));
    await h.bridge.settled();
    h.bridge.observe({ revision: 1, generation: 0 });
    await h.bridge.settled();
    await h.send(hello());
    expect(h.of('opened').at(-1)?.calculation).toBe('stale');
    return { h, r };
  }

  test('after a late loss report, one new run restores the result that the writer holds', async () => {
    const { h, r } = await reported();
    // An observation or a read does not restore it: each can be older than the report.
    h.bridge.observe({ revision: 1, generation: 5, writerToken: 10 });
    h.access.served.set(1, { generation: 5, writerToken: 10 });
    await h.send(view(1, 1));
    expect(h.of('view-refused')).toHaveLength(1);
    h.clear();
    await h.send(calculate(1));
    r.ends[1]!(ok(5, 10));
    await h.bridge.settled();
    expect(states(h).map(([, state]) => state)).toEqual(['queued', 'current']);
    await h.send(view(2, 1));
    expect(h.access.reads.at(-1)).toMatchObject({ generation: 5, writerToken: 10 });
    expect(h.of('page')).toHaveLength(1);
  });

  test('a run that a second loss report overtakes does not restore the result', async () => {
    const { h, r } = await reported();
    await h.send(calculate(1));
    h.bridge.observe({ revision: 1, generation: 0 });
    await h.bridge.settled();
    r.ends[1]!(ok(5, 10));
    await h.bridge.settled();
    expect(states(h).at(-1)?.[1]).toBe('stale');
    // The next run started after the last report.
    await h.send(calculate(1));
    r.ends[2]!(ok(5, 10));
    await h.bridge.settled();
    expect(states(h).at(-1)?.[1]).toBe('current');
  });

  test('a new run does not restore a result older than the lost one', async () => {
    const { h, r } = await reported();
    for (const [run, older] of [ok(4, 10), ok(9, 9)].entries()) {
      await h.send(calculate(1));
      r.ends[run + 1]!(older);
      await h.bridge.settled();
      expect(states(h).at(-1)?.[1]).toBe('stale');
    }
  });

  test('a run of an earlier revision restores nothing', async () => {
    const { h, r } = await reported();
    await h.send(calculate(1));
    await h.send(edit(1, 1));
    h.clear();
    r.ends[1]!(ok(5, 10));
    await h.bridge.settled();
    // A late report of the earlier revision does not touch the later one either.
    h.bridge.observe({ revision: 1, generation: 0 });
    await h.bridge.settled();
    expect(h.sent).toEqual([]);
    await h.send(view(1, 2));
    expect(h.access.reads.at(-1)).toMatchObject({ revision: 2, generation: 0 });
  });
});

describe('the reason of a partial result', () => {
  const limited = { ...ok(5, 10), code: 'work-limit' };
  const reasons = (h: Setup) => h.of('calculation').map((m) => [m.state, m.reason]);

  test('it returns with the next hello and ends with the next edit', async () => {
    const h = setup({ calculate: async () => limited });
    await h.send(calculate(1));
    expect(reasons(h).at(-1)).toEqual(['current', 'limits']);
    h.bridge.channelDown();
    h.bridge.channelUp();
    await h.send(hello());
    expect(h.of('opened').at(-1)).toMatchObject({
      calculation: 'current',
      calculationReason: 'limits',
    });
    await h.send(edit(1, 1));
    await h.send(hello());
    const last = h.of('opened').at(-1)!;
    expect(last.calculation).toBe('stale');
    expect('calculationReason' in last).toBe(false);
  });

  test('a read that reveals the result first does not lose the reason', async () => {
    const r = runs();
    const h = setup({ calculate: r.port });
    await h.send(calculate(1));
    h.bridge.observe({ revision: 1, generation: 5, writerToken: 10 });
    await h.bridge.settled();
    expect(reasons(h).at(-1)).toEqual(['current', undefined]);
    r.ends[0]!(limited);
    await h.bridge.settled();
    expect(reasons(h).at(-1)).toEqual(['current', 'limits']);
    const count = h.of('calculation').length;
    h.bridge.observe({ revision: 1, generation: 5, writerToken: 10 });
    await h.bridge.settled();
    expect(h.of('calculation')).toHaveLength(count);
  });

  test('a run that restores a lost result keeps its reason, also on the next channel', async () => {
    const h = setup({ calculate: async () => limited });
    await h.send(calculate(1));
    h.bridge.observe({ revision: 1, generation: 0 });
    await h.bridge.settled();
    await h.send(hello());
    const lost = h.of('opened').at(-1)!;
    expect(lost.calculation).toBe('stale');
    expect('calculationReason' in lost).toBe(false);
    h.clear();
    // The writer still holds the result: the new run names the same one.
    await h.send(calculate(1));
    expect(reasons(h)).toEqual([
      ['queued', undefined],
      ['current', 'limits'],
    ]);
    h.bridge.channelDown();
    h.bridge.channelUp();
    await h.send(hello());
    expect(h.of('opened').at(-1)).toMatchObject({
      calculation: 'current',
      calculationReason: 'limits',
    });
    await h.send(view(1, 1));
    expect(h.access.reads.at(-1)).toMatchObject({ generation: 5, writerToken: 10 });
  });

  for (const known of ['an earlier run', 'an observation', 'a run lost before'])
    test(`a loss during the run gives no current result and no reason, known from ${known}`, async () => {
      const r = runs();
      const h = setup({ calculate: r.port });
      if (known !== 'an observation') {
        await h.send(calculate(1));
        r.ends.shift()!(limited);
        await h.bridge.settled();
      }
      if (known === 'a run lost before') h.bridge.observe({ revision: 1, generation: 0 });
      await h.send(calculate(1));
      if (known === 'an observation') {
        h.bridge.observe({ revision: 1, generation: 5, writerToken: 10 });
        await h.bridge.settled();
      }
      h.bridge.observe({ revision: 1, generation: 0 });
      await h.bridge.settled();
      h.clear();
      r.ends.shift()!(limited);
      await h.bridge.settled();
      expect(reasons(h)).not.toContainEqual(['current', 'limits']);
      await h.send(hello());
      const last = h.of('opened').at(-1)!;
      expect(last.calculation).toBe('stale');
      expect('calculationReason' in last).toBe(false);
      // A run that starts after the loss gives the result and its reason again.
      await h.send(calculate(1));
      r.ends.shift()!(limited);
      await h.bridge.settled();
      expect(reasons(h).at(-1)).toEqual(['current', 'limits']);
    });

  test('an unknown code adds no reason', async () => {
    for (const code of ['other', '__proto__', '']) {
      const h = setup({ calculate: async () => ({ ...ok(5, 10), code }) });
      await h.send(calculate(1));
      expect(reasons(h).at(-1)).toEqual(['current', undefined]);
    }
  });
});

describe('an ended channel', () => {
  for (const reopened of [false, true])
    test(`a view sent before it ended starts no read and no timer (reopened: ${reopened})`, async () => {
      const h = setup();
      h.access.readScript = [{ ok: false, failure: 'busy' }];
      h.bridge.receive(view(1, 1));
      h.bridge.channelDown();
      if (reopened) h.bridge.channelUp();
      await h.bridge.settled();
      expect(h.access.reads.length).toBe(0);
      expect(h.scheduler.pending).toBe(0);
      expect(h.bridge.counters()).toMatchObject({ views: 0, lateMessages: 1 });
    });

  test('a command sent before it ended still writes, and the next hello reports it', async () => {
    const h = setup();
    h.bridge.receive(edit(1, 1));
    h.bridge.channelDown();
    await h.bridge.settled();
    expect(h.access.writes.length).toBe(1);
    expect(h.sent).toEqual([]);
    h.bridge.channelUp();
    await h.send(hello());
    expect(h.of('opened')[0]).toMatchObject({ revision: 2, lastRequestId: 1 });
  });

  test('the control: a view of the open channel reads', async () => {
    const h = setup();
    await h.send(view(1, 1));
    expect(h.access.reads.length).toBeGreaterThan(0);
    expect(h.of('page').length).toBeGreaterThan(0);
  });
});

describe('a denial', () => {
  test('that a channel did not carry goes once to each later channel', async () => {
    const h = setup();
    h.bridge.channelDown();
    h.bridge.revoke('expired');
    await h.bridge.settled();
    expect(h.sent).toEqual([]);
    h.bridge.channelUp();
    await h.send(hello());
    await h.send(view(1, 1));
    expect(h.sent).toEqual([{ kind: 'denied', code: 'expired' }]);
    h.bridge.channelDown();
    h.bridge.channelUp();
    await h.send(hello());
    expect(h.of('denied').length).toBe(2);
    expect(h.access.reads.length).toBe(0);
  });

  test('on the channel that carried it, nothing more follows', async () => {
    const h = setup();
    h.bridge.revoke('revoked');
    await h.send(hello());
    await h.send(calculate(1));
    expect(h.sent).toEqual([{ kind: 'denied', code: 'revoked' }]);
  });
});

describe('page credit of one run', () => {
  test('an acknowledgement of an older run releases no credit of the restarted view', async () => {
    const r = runs();
    const h = setup({ calculate: r.port, limits: { pageCells: 1, readCells: 1 } });
    await h.send(view(1, 1, 2));
    expect(h.of('page').map((p) => [p.runId, p.sequence])).toEqual([
      [0, 0],
      [0, 1],
    ]);
    await h.send(calculate(1));
    const current = () => h.of('page').filter((p) => p.runId === 1);
    expect(current().map((p) => p.sequence)).toEqual([0, 1]);
    const bad = h.bridge.counters().badAcks;
    await h.send(ack(1, 0, 0));
    await h.send(ack(1, 1, 0));
    expect(current().length).toBe(2);
    expect(h.bridge.counters().badAcks).toBe(bad + 2);
    await h.send(ack(1, 0, 1));
    expect(current().map((p) => p.sequence)).toEqual([0, 1, 2]);
  });

  test('a new run restarts a done view whose last page has no acknowledgement', async () => {
    const r = runs();
    const h = setup({ calculate: r.port });
    await h.send(view(1, 1));
    const first = h.of('page');
    expect(first.map((p) => [p.runId, p.last])).toEqual([[0, true]]);
    h.clear();
    await h.send(calculate(1));
    expect(h.of('page').map((p) => [p.viewId, p.runId, p.sequence, p.last])).toEqual([
      [1, 1, 0, true],
    ]);
    expect(h.of('page')[0]?.cells).toEqual(first[0]?.cells);
  });

  test('the control: a run does not restart a view whose last page has its acknowledgement', async () => {
    const r = runs();
    const h = setup({ calculate: r.port });
    await h.send(view(1, 1));
    await h.send(ack(1, 0, 0));
    h.clear();
    await h.send(calculate(1));
    expect(h.of('page')).toEqual([]);
    expect(h.bridge.counters().viewRestarts).toBe(0);
  });

  test('a client message keeps its generation check', async () => {
    const h = setup();
    await h.send(view(1, 1, 1));
    await h.send({ ...ack(1, 0, 0), generation: GEN.replace('a', 'f') });
    expect(h.bridge.counters().lateMessages).toBe(1);
  });
});
