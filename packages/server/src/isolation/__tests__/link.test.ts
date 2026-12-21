/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The payload link after release (server-workbook-calculation, task 1.3, design section 6,
// "Transport"): data records carry opaque transport bytes both ways only after the supervisor
// starts the link. Control records, the watchdog and exit attribution stay with the executor.
import { describe, expect, test } from 'bun:test';
import type { ByteLinkHandlers } from '../byte-link';
import { MUX_DATA, muxControl, muxRecord } from '../mux';
import { TEST_MODE_AWAIT_CANCEL, TEST_MODE_ECHO } from '../test-payload';
import { FakeWorld, makeExecutor, sleep } from './fake-host';

async function released(world: FakeWorld, mode: number) {
  const ex = makeExecutor(world);
  const opened = await ex.open();
  if (!opened.ok) throw new Error(opened.reason);
  const r = ex.launch({ job: 9, attempt: 1, mode });
  if (!r.ok) throw new Error(r.reason);
  expect(r.value.openTransportLink()).toBeNull();
  for (let i = 0; i < 200 && r.value.record.phase !== 'working'; i++) await sleep(5);
  expect(r.value.record.phase).toBe('working');
  return { ex, run: r.value };
}

function collector() {
  const got: number[] = [];
  const events: string[] = [];
  const handlers: ByteLinkHandlers = {
    data: (c) => got.push(...c),
    drain: () => events.push('drain'),
    end: () => events.push('end'),
    error: () => events.push('error'),
  };
  return { got, events, handlers };
}

describe('the payload link', () => {
  test('echoes bytes through the worker and ends cleanly', async () => {
    const world = new FakeWorld();
    const { run } = await released(world, TEST_MODE_ECHO);
    const link = run.openTransportLink();
    expect(link).not.toBeNull();
    expect(run.openTransportLink()).toBeNull();
    if (link === null) return;
    const c = collector();
    link.start(c.handlers);
    const sent = new Uint8Array(70_000).map((_, i) => i % 251);
    let written = 0;
    link.write([sent.subarray(0, 1000), sent.subarray(1000)], () => written++);
    for (let i = 0; i < 200 && c.got.length < sent.length; i++) await sleep(5);
    expect(written).toBe(1);
    expect(c.got.length).toBe(sent.length);
    expect(new Uint8Array(c.got)).toEqual(sent);
    link.end();
    const o = await run.outcome;
    expect(o.kind === 'exited' && o.attribution).toBe('completed');
    expect(o.kind === 'exited' && o.result).toBe(sent.length);
    // The worker saw the end (it resolved with the count). After its own end, the supervisor link
    // fires no more events, as the transport link contract requires.
    expect(c.events).toEqual([]);
  });

  test('cancellation still works while the link is open', async () => {
    const world = new FakeWorld();
    const { run } = await released(world, TEST_MODE_ECHO);
    const link = run.openTransportLink();
    if (link === null) throw new Error('link');
    const c = collector();
    link.start(c.handlers);
    expect(run.cancel()).toBe(true);
    // The echo payload ignores the abort signal; its link stays open, so only the elapsed
    // budget or a close ends it. The acknowledgement still arrives from the gate.
    for (let i = 0; i < 100 && run.record.cancelAckMs === null; i++) await sleep(5);
    expect(run.record.cancelAckMs).not.toBeNull();
    const o = await run.close();
    expect(o.kind === 'exited' && o.attribution).toBe('closed');
    expect(c.events).toContain('error');
  });

  test('the transport sees an error when the worker is lost', async () => {
    const world = new FakeWorld();
    const { run } = await released(world, TEST_MODE_ECHO);
    const link = run.openTransportLink();
    if (link === null) throw new Error('link');
    const c = collector();
    link.start(c.handlers);
    [...world.containers.values()][0].kill?.();
    const o = await run.outcome;
    expect(o.kind === 'exited' && o.attribution).toBe('worker-lost');
    expect(c.events).toEqual(['error']);
    expect(link.write([new Uint8Array(1)], () => undefined)).toBe(false);
  });

  test('negative control: worker data before the link starts is a protocol violation', async () => {
    const world = new FakeWorld();
    world.faults.stdoutAfterRelease = new TextDecoder('latin1').decode(
      muxRecord(MUX_DATA, new Uint8Array([1, 2, 3]))
    );
    const ex = makeExecutor(world);
    await ex.open();
    const r = ex.launch({ job: 1, attempt: 1, mode: TEST_MODE_AWAIT_CANCEL });
    if (!r.ok) throw new Error(r.reason);
    const o = await r.value.outcome;
    expect(o.kind === 'exited' && o.attribution).toBe('protocol-violation');
  });

  test('negative control: a ready line after release is a protocol violation', async () => {
    const world = new FakeWorld();
    world.faults.stdoutAfterRelease = new TextDecoder('latin1').decode(muxControl('R1'));
    const ex = makeExecutor(world);
    await ex.open();
    const r = ex.launch({ job: 1, attempt: 1, mode: TEST_MODE_AWAIT_CANCEL });
    if (!r.ok) throw new Error(r.reason);
    const o = await r.value.outcome;
    expect(o.kind === 'exited' && o.attribution).toBe('protocol-violation');
  });

  test('negative control: a control record flood is a protocol violation', async () => {
    const world = new FakeWorld();
    world.faults.stdoutAfterRelease = new TextDecoder('latin1')
      .decode(muxControl('P4'))
      .repeat(9000);
    const ex = makeExecutor(world);
    await ex.open();
    const r = ex.launch({ job: 1, attempt: 1, mode: TEST_MODE_AWAIT_CANCEL });
    if (!r.ok) throw new Error(r.reason);
    const o = await r.value.outcome;
    expect(o.kind === 'exited' && o.attribution).toBe('protocol-violation');
  });
});
