/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The test-only worker meter (server-workbook-calculation, diagnostics.md, "Correlation without
// authority"; task 8.1). Unit controls for the gate meter, the receiver and the side budget, then
// the same fake host compiled twice: with the switch on, records flow; with it off, the payload
// has no hook and a meter line is a protocol violation.
import { afterAll, beforeAll, describe, expect, test } from 'bun:test';
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import {
  MAX_METER_BYTES,
  MAX_METER_PER_OPERATION,
  MAX_METER_PER_WORKER,
  createGateMeter,
} from '../gate-meter';
import { MeterReceiver, type WorkerMeterRecord, WorkerMeterSink } from '../meter-receiver';
import { MAX_MUX_CONTROL, MuxDecoder, muxControl } from '../mux';
import type { PayloadControl, PayloadModule } from '../gate';

type Entry = typeof import('./meter-entry');

/** A gate meter over a manual clock. */
function gateMeter(start = 0.5) {
  let now = start;
  const lines: string[] = [];
  const meter = createGateMeter({ now: () => now, send: (l) => lines.push(l) });
  return {
    meter,
    lines,
    at(ms: number) {
      now = ms;
    },
  };
}

describe('the gate meter', () => {
  test('stamps worker-local microseconds, non-decreasing and clamped', () => {
    const g = gateMeter(0.5);
    expect(g.meter.record(1, 0)).toBe(false);
    expect(g.lines).toEqual([]);
    g.meter.begin();
    g.at(0.75);
    expect(g.meter.record(1, 0)).toBe(true);
    g.at(1.5);
    expect(g.meter.record(2, 7)).toBe(true);
    g.at(1.0);
    expect(g.meter.record(2, 1)).toBe(true);
    g.at(Number.NaN);
    expect(g.meter.record(2, 2)).toBe(true);
    g.at(1e300);
    expect(g.meter.record(3, 0)).toBe(true);
    g.meter.end();
    expect(g.lines).toEqual([
      'W1:250:0',
      'W2:1000:7',
      'W2:1000:1',
      'W2:1000:2',
      `W3:${Number.MAX_SAFE_INTEGER}:0`,
    ]);
    expect(g.meter.record(2, 1)).toBe(false);
  });

  test('sends a measured zero, and reports invalid input as dropped, never as zero', () => {
    const g = gateMeter();
    g.meter.begin();
    expect(g.meter.record(2, 0)).toBe(true);
    const invalid: [unknown, unknown][] = [
      [0, 0],
      [7, 1],
      [1.5, 0],
      ['2', 1],
      [2, -1],
      [2, 1.5],
      [2, 2 ** 53],
      [1, 3],
      [2, Number.NaN],
    ];
    for (const [k, v] of invalid) expect(g.meter.record(k, v)).toBe(false);
    g.meter.end();
    expect(g.lines).toEqual(['W2:0:0', `W7:0:${invalid.length}`]);
    g.meter.begin();
    g.meter.end();
    expect(g.lines).toHaveLength(2);
  });

  test('caps one operation at 63 records and reports the rest in the reserved slot', () => {
    const g = gateMeter();
    g.meter.begin();
    const results = [g.meter.record(1, 0)];
    for (let i = 0; i < 100; i++) results.push(g.meter.record(2, i));
    results.push(g.meter.record(3, 0));
    g.meter.end();
    expect(results.filter(Boolean)).toHaveLength(MAX_METER_PER_OPERATION - 1);
    expect(g.lines).toHaveLength(MAX_METER_PER_OPERATION);
    expect(g.lines.at(-1)).toBe('W7:0:39');
  });

  test('caps a worker life at 4096 records, and an operation that sent keeps its slot', () => {
    const g = gateMeter();
    let sentOps = 0;
    for (let op = 0; op < 70; op++) {
      const before = g.lines.length;
      g.meter.begin();
      for (let i = 0; i < MAX_METER_PER_OPERATION; i++) g.meter.record(i === 0 ? 1 : 2, 0);
      g.meter.end();
      const sent = g.lines.slice(before);
      if (sent.length > 0) {
        sentOps++;
        expect(sent[0].startsWith('W1:')).toBe(true);
        // Every operation here had at least one drop: its report is its last record.
        expect(sent.at(-1)?.startsWith('W7:')).toBe(true);
      }
    }
    expect(g.lines.length).toBeLessThanOrEqual(MAX_METER_PER_WORKER);
    expect(g.lines.length).toBeGreaterThan(MAX_METER_PER_WORKER - MAX_METER_PER_OPERATION);
    expect(sentOps).toBeLessThan(70);
  });

  test('caps the meter bytes of a worker at 64 KiB, with room for each report', () => {
    const g = gateMeter(0);
    g.at(1e9);
    for (let op = 0; op < 60; op++) {
      g.meter.begin();
      for (let i = 0; i < 40; i++) g.meter.record(2, Number.MAX_SAFE_INTEGER);
      g.meter.end();
    }
    const bytes = g.lines.reduce((n, l) => n + l.length, 0);
    expect(bytes).toBeLessThanOrEqual(MAX_METER_BYTES);
    expect(bytes).toBeGreaterThan(MAX_METER_BYTES - 2 * 40);
    expect(g.lines.length).toBeLessThan(MAX_METER_PER_WORKER);
    expect(g.lines.some((l) => l.startsWith('W7:'))).toBe(true);
  });

  test('costs little per record', () => {
    const g = gateMeter();
    let ops = 0;
    const calls = 200_000;
    const t0 = performance.now();
    for (let i = 0; i < calls; i++) {
      if (i % 63 === 0) {
        g.meter.end();
        g.meter.begin();
        ops++;
      }
      g.meter.record(2, i);
    }
    const perCallMicros = ((performance.now() - t0) * 1000) / calls;
    expect(ops).toBeGreaterThan(0);
    // A loose bound for a busy host. The measured value is a few hundred nanoseconds.
    expect(perCallMicros).toBeLessThan(20);
  });
});

describe('the meter receiver', () => {
  function receiver(callback: (r: WorkerMeterRecord) => void = () => undefined) {
    const sink = new WorkerMeterSink(callback);
    return { sink, r: new MeterReceiver(3, sink) };
  }

  test('attaches its own operation and validates every field', () => {
    const got: WorkerMeterRecord[] = [];
    const { sink, r } = receiver((x) => got.push(x));
    r.line('W1:5:0');
    expect(got).toEqual([]);
    r.begin(9, 2);
    r.line('W1:5:0');
    r.line('W2:5:0');
    r.line(`W2:${Number.MAX_SAFE_INTEGER}:${Number.MAX_SAFE_INTEGER}`);
    r.end();
    expect(got).toEqual([
      { worker: 3, op: 9, attempt: 2, kind: 1, tMicros: 5, value: 0 },
      { worker: 3, op: 9, attempt: 2, kind: 2, tMicros: 5, value: 0 },
      {
        worker: 3,
        op: 9,
        attempt: 2,
        kind: 2,
        tMicros: Number.MAX_SAFE_INTEGER,
        value: Number.MAX_SAFE_INTEGER,
      },
    ]);
    expect(Object.isFrozen(got[0])).toBe(true);
    expect(sink.counts()).toEqual({ accepted: 3, dropped: 1, callbackErrors: 0 });
  });

  test('drops the rest of an operation after an invalid line, never more', () => {
    const bad = [
      'W8:1:0',
      'W1:01:0',
      'W1:1:0x',
      'W1:-1:0',
      'W2:1',
      'W2:1:2:3',
      ' W1:1:0',
      `W1:${2 ** 53}:0`,
      'W1:1:5',
      'W2:1:1',
      'W7:1:0',
    ];
    for (const line of bad) {
      const got: WorkerMeterRecord[] = [];
      const { sink, r } = receiver((x) => got.push(x));
      r.begin(1, 1);
      r.line(line);
      r.line('W1:2:0');
      r.line('W3:3:0');
      expect(got).toEqual([]);
      expect(sink.counts().dropped).toBe(3);
      r.begin(2, 1);
      r.line('W1:4:0');
      expect(got).toHaveLength(1);
    }
  });

  test('requires start first, one report last and non-decreasing time per worker', () => {
    const got: WorkerMeterRecord[] = [];
    const { r } = receiver((x) => got.push(x));
    r.begin(1, 1);
    r.line('W1:10:0');
    r.line('W1:11:0');
    r.line('W3:12:0');
    r.begin(2, 1);
    r.line('W7:12:4');
    r.line('W1:13:0');
    r.begin(3, 1);
    r.line('W1:12:0');
    r.line('W4:12:0');
    r.line('W2:11:0');
    r.begin(4, 1);
    r.line('W1:12:0');
    expect(got.map((x) => [x.op, x.kind, x.tMicros])).toEqual([
      [1, 1, 10],
      [2, 7, 12],
      [3, 1, 12],
      [3, 4, 12],
      [4, 1, 12],
    ]);
  });

  test('caps records per operation and per worker', () => {
    const { sink, r } = receiver();
    r.begin(1, 1);
    r.line('W1:0:0');
    for (let i = 0; i < 70; i++) r.line('W2:0:1');
    expect(sink.counts().accepted).toBe(MAX_METER_PER_OPERATION);
    let op = 2;
    while (sink.counts().accepted < MAX_METER_PER_WORKER) {
      r.begin(op++, 1);
      r.line('W1:0:0');
      for (let i = 0; i < 50; i++) r.line('W2:0:1');
    }
    r.begin(op, 1);
    r.line('W1:0:0');
    expect(sink.counts().accepted).toBe(MAX_METER_PER_WORKER);
  });

  test('counts and ignores a throwing callback', () => {
    let calls = 0;
    const { sink, r } = receiver(() => {
      calls++;
      throw new Error('consumer');
    });
    r.begin(1, 1);
    r.line('W1:0:0');
    r.line('W2:1:1');
    expect(calls).toBe(2);
    expect(sink.counts()).toEqual({ accepted: 2, dropped: 0, callbackErrors: 2 });
  });
});

describe('the multiplex side budget', () => {
  const sink = (lines: string[]) => ({
    control: (l: string) => (lines.push(l), true),
    data: () => true,
    end: () => true,
  });
  const many = (line: string, n: number): Uint8Array => {
    const one = muxControl(line);
    const out = new Uint8Array(one.length * n);
    for (let i = 0; i < n; i++) out.set(one, i * one.length);
    return out;
  };

  test('without it, every control line uses the control budget', () => {
    const lines: string[] = [];
    const d = new MuxDecoder(sink(lines), 20);
    d.push(many('W1:0:0', 4));
    expect(d.violation).toBe('control-output-too-large');
    expect(lines).toHaveLength(3);
  });

  test('with it, meter lines use their own budget and other lines the control budget', () => {
    const lines: string[] = [];
    const d = new MuxDecoder(sink(lines), 20, { lead: 0x57, maxTotal: 30 });
    d.push(many('W1:0:0', 5));
    d.push(many('P4', 10));
    expect(d.violation).toBeNull();
    expect(lines).toHaveLength(15);
    d.push(many('W1:0:0', 1));
    expect(d.violation).toBe('control-output-too-large');
    const e = new MuxDecoder(sink([]), 20, { lead: 0x57, maxTotal: 30 });
    e.push(many('P4', 11));
    expect(e.violation).toBe('control-output-too-large');
    const f = new MuxDecoder(sink([]), 20, { lead: 0x57, maxTotal: 1000 });
    const big = new Uint8Array(5);
    big[0] = 1;
    new DataView(big.buffer).setUint32(1, MAX_MUX_CONTROL + 1, false);
    f.push(big);
    expect(f.violation).toBe('record-too-large');
  });
});

describe('compiled builds of the meter switch', () => {
  let dir = '';
  const built: { on?: Entry; off?: Entry } = {};

  beforeAll(async () => {
    dir = mkdtempSync(join(tmpdir(), 'isolation-meter-'));
    for (const on of [true, false]) {
      const out = join(dir, on ? 'on' : 'off');
      const r = await Bun.build({
        entrypoints: [join(import.meta.dir, 'meter-entry.ts')],
        target: 'bun',
        format: 'esm',
        minify: { syntax: true, whitespace: false, identifiers: false },
        define: { __XLSX_TEST_METER__: on ? 'true' : 'false' },
        outdir: out,
      });
      if (!r.success) throw new Error('meter entry build failed');
      const file = join(out, 'meter-entry.js');
      const text = await Bun.file(file).text();
      expect(text.includes('createGateMeter')).toBe(on);
      expect(text.includes('class MeterReceiver')).toBe(on);
      expect(text.includes('__XLSX_TEST_METER__')).toBe(false);
      built[on ? 'on' : 'off'] = (await import(file)) as Entry;
    }
  });
  afterAll(() => {
    rmSync(dir, { recursive: true, force: true });
  });

  /** A resident payload that meters its operations. Job modulo 10 selects the behavior. */
  function meteredPayload(seen: { outside?: boolean; member?: boolean }): PayloadModule {
    return {
      async run(control: PayloadControl) {
        seen.member = typeof control.meter === 'function';
        seen.outside = control.meter?.(1, 0);
        control.operations(async (op) => {
          const m = control.meter;
          m?.(1, 0);
          if (op.job % 10 === 1) {
            m?.(2, 0);
            m?.(2, 5);
            m?.(2, 10_000);
          } else if (op.job % 10 === 2) {
            for (let i = 0; i < 100; i++) m?.(2, 1);
          }
          m?.(3, 0);
          return typeof m === 'function' ? 2 : 1;
        });
        await new Promise<void>((resolve) => {
          if (control.signal.aborted) return resolve();
          control.signal.addEventListener('abort', () => resolve());
        });
        return 0;
      },
    };
  }

  async function open(e: Entry, onWorkerMeter?: (r: WorkerMeterRecord) => void, forged = '') {
    const world = new e.FakeWorld();
    const seen: { outside?: boolean; member?: boolean } = {};
    world.faults.payload = meteredPayload(seen);
    if (forged) world.faults.stdoutAfterRelease = forged;
    const ex = e.meteredExecutor(world, onWorkerMeter);
    const r = await ex.open();
    if (!r.ok) throw new Error(r.reason);
    const w = ex.startResident({ mode: e.TEST_MODE_RESIDENT });
    if (!w.ok) throw new Error(w.reason);
    return { world, ex, w: w.value, seen };
  }

  test('switch on: records carry the operation, and drops arrive as kind 7', async () => {
    const e = built.on as Entry;
    const got: WorkerMeterRecord[] = [];
    const { ex, w, seen } = await open(e, (r) => got.push(r));
    expect((await w.ready).ok).toBe(true);
    const a = await w.begin({ job: 11, attempt: 2 });
    if (!a.ok) throw new Error(a.reason);
    expect((await a.value.settled).result).toBe(2);
    const b = await w.begin({ job: 12, attempt: 1 });
    if (!b.ok) throw new Error(b.reason);
    expect((await b.value.settled).status).toBe('completed');
    expect(seen).toEqual({ member: true, outside: false });

    const first = got.filter((r) => r.op === 11);
    expect(first.map((r) => [r.kind, r.value])).toEqual([
      [1, 0],
      [2, 0],
      [2, 5],
      [2, 10_000],
      [3, 0],
    ]);
    expect(first.every((r) => r.attempt === 2 && r.worker === 1)).toBe(true);
    const second = got.filter((r) => r.op === 12);
    expect(second).toHaveLength(MAX_METER_PER_OPERATION);
    expect(second.at(-1)).toMatchObject({ kind: 7, value: 102 - (MAX_METER_PER_OPERATION - 1) });
    const times = got.map((r) => r.tMicros);
    expect(times).toEqual([...times].sort((x, y) => x - y));
    expect(ex.workerMeterCounts()).toEqual({
      accepted: got.length,
      dropped: 0,
      callbackErrors: 0,
    });
    await ex.close();
  });

  test('switch on: a throwing consumer and a meter line outside an operation change nothing', async () => {
    const e = built.on as Entry;
    const { ex, w } = await open(
      e,
      () => {
        throw new Error('consumer');
      },
      '\x01\x00\x00\x00\x06W1:0:0'
    );
    expect((await w.ready).ok).toBe(true);
    const a = await w.begin({ job: 11, attempt: 1 });
    if (!a.ok) throw new Error(a.reason);
    expect((await a.value.settled).status).toBe('completed');
    const counts = ex.workerMeterCounts();
    expect(counts?.dropped).toBe(1);
    expect(counts?.callbackErrors).toBe(counts?.accepted);
    expect(w.state).toBe('idle');
    await ex.close();
  });

  test('switch on without a consumer: a meter line is a protocol violation', async () => {
    const e = built.on as Entry;
    const { ex, w } = await open(e, undefined, '\x01\x00\x00\x00\x06W1:0:0');
    expect((await w.ready).ok).toBe(false);
    expect((await w.outcome).record.attribution).toBe('protocol-violation');
    expect(ex.workerMeterCounts()).toBeNull();
    await ex.close();
  });

  test('switch off: no hook, no receiver, and a meter line is a protocol violation', async () => {
    const e = built.off as Entry;
    const quiet = await open(e, () => undefined);
    expect((await quiet.w.ready).ok).toBe(true);
    const a = await quiet.w.begin({ job: 11, attempt: 1 });
    if (!a.ok) throw new Error(a.reason);
    expect((await a.value.settled).result).toBe(1);
    expect(quiet.seen).toEqual({ member: false, outside: undefined });
    expect(quiet.ex.workerMeterCounts()).toBeNull();
    await quiet.ex.close();

    const forged = await open(e, () => undefined, '\x01\x00\x00\x00\x06W1:0:0');
    expect((await forged.w.ready).ok).toBe(false);
    expect((await forged.w.outcome).record.attribution).toBe('protocol-violation');
    await forged.ex.close();
  });
});
