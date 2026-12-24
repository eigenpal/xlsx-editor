/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Server tasks 2.4 and 2.5. Run the wired save and writer through the same
 * transport, admission and single file slot. Only the executor and clock are
 * in memory. A stored x:v (ST_Xstring, ECMA-376 Part 1, 18.3.1.96) must stay
 * separate from its x:f (CT_CellFormula, 18.3.1.40) when the input changes.
 */
import { expect, test } from 'bun:test';
import { createHash } from 'node:crypto';
import { readZip } from '@eigenpal/ooxml-core';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { openWriter } from '../../workbook-writer/writer';
import type { SaveRequest, SaveResult } from '../save-types';
import {
  WRITER_KEY,
  WRITER_LIMITS,
  type WriterHost,
  type WriterKey,
  writerHost,
  writerBook,
  cellsOf,
  editCommand,
  undoCommand,
  redoCommand,
} from './writer-host';

const second = { tenant: 8, workbook: 80, session: 802 };

async function open(host: WriterHost, bytes = writerBook(), key: WriterKey = WRITER_KEY) {
  const started = await host.open(bytes, key);
  if (!started.ok || !started.value.writerGeneration) throw new Error(JSON.stringify(started));
  const generation = started.value.writerGeneration;
  function request(extra: Partial<SaveRequest> = {}): SaveRequest {
    return {
      ...key,
      generation,
      request: host.nextRequest(),
      revision: 1,
      signal: new AbortController().signal,
      kind: 'plain',
      unattended: false,
      maxOutputBytes: 4096,
      checkExecution: () => true,
      checkPublication: () => true,
      checkDelivery: () => true,
      ...extra,
    };
  }
  return {
    generation,
    request,
    save: (extra: Partial<SaveRequest> = {}) => host.settle(host.supervisor.save(request(extra))),
    write: (value: number, requestId = 1, baseRevision = 1) =>
      host.write(
        editCommand({
          generation,
          requestId,
          baseRevision,
          cells: [['A1', value]],
        }),
        generation,
        key
      ),
  };
}

function successful(result: SaveResult) {
  if (!result.ok) throw new Error(JSON.stringify(result));
  return result;
}

async function download(result: SaveResult): Promise<Uint8Array> {
  const { header, delivery } = successful(result);
  const chunks: Uint8Array[] = [];
  for await (const chunk of delivery.chunks) {
    expect(chunk.byteLength).toBeLessThanOrEqual(1024);
    chunks.push(chunk);
  }
  const bytes = new Uint8Array(Buffer.concat(chunks));
  expect(bytes.byteLength).toBe(header.bytes);
  expect(createHash('sha256').update(bytes).digest('hex')).toBe(header.sha256);
  return bytes;
}

function xml(bytes: Uint8Array, path = '/xl/worksheets/sheet1.xml') {
  const zip = readZip(bytes);
  if (!zip.ok) throw new Error(zip.reason);
  const part = zip.entries.get(path);
  if (!part) throw new Error('part absent');
  return new TextDecoder().decode(part);
}

async function closed(host: WriterHost) {
  const report = await host.settle(host.supervisor.close());
  expect(report).toMatchObject({ sessionsRetained: 0, retainedStorageBytes: 0, heldSlots: 0 });
  const counters = host.supervisor.counters().residency;
  expect(host.supervisor.counters().admission.gauges).toMatchObject({
    pinnedLayers: 0,
    reservedBytes: 0,
  });
  expect(counters.savesReleased).toBe(counters.savesGranted);
}

function unchanged(bytes: Uint8Array) {
  const baseline = openWriter(bytes, 1);
  if (!baseline.ok) throw new Error(baseline.refusal);
  const image = baseline.writer.checkpoint()!;
  expect(image.bytes.byteLength).toBeGreaterThan(0);
  return image.bytes;
}

test('the first save preserves the input checkpoint and an edited copy pins the selected revision through delivery', async () => {
  const host = writerHost();
  const original = writerBook();
  const w = await open(host, original);
  expect(await download(await w.save())).toEqual(unchanged(original));
  expect((await w.write(17)).ok).toBe(true);
  expect(await w.save()).toMatchObject({ ok: false, reason: 'stale-revision' });
  const copy = successful(await w.save({ revision: 2 }));
  expect(copy.header).toMatchObject({ revision: 2, caches: 'none' });
  expect((await w.write(29, 2, 2)).ok).toBe(true);
  expect(xml(await download(copy))).toContain('<v>17</v>');
  expect(xml(await download(await w.save({ revision: 3 })))).toContain('<v>29</v>');
  const generation = w.generation;
  expect(
    (await host.write(undoCommand({ generation, requestId: 3, baseRevision: 3 }), generation)).ok
  ).toBe(true);
  expect(xml(await download(await w.save({ revision: 4 })))).toContain('<v>17</v>');
  expect(
    (await host.write(redoCommand({ generation, requestId: 4, baseRevision: 4 }), generation)).ok
  ).toBe(true);
  expect(cellsOf((await host.view(5)).page)).toMatchObject({ A1: 29 });
  await closed(host);
});

test('manual calculation needs an explicit choice and keeps the previous cache', async () => {
  const host = writerHost();
  const original = buildXlsx({
    sheets: [{ name: 'S', rows: row(1, [c('A1', 1), c('B1', 2, { f: 'A1*2' })]) }],
    calcPr: 'calcMode="manual" calcOnSave="1"',
  });
  const w = await open(host, original);
  expect(await download(await w.save())).toEqual(unchanged(original));
  expect((await w.write(17)).ok).toBe(true);
  expect(await w.save({ revision: 2 })).toMatchObject({
    ok: false,
    reason: 'calculation-required',
    offers: ['calculate-and-save', 'stale-save'],
  });
  expect(await w.save({ revision: 2, kind: 'stale-save', unattended: true })).toEqual({
    ok: false,
    reason: 'unattended-stale',
  });
  const out = successful(await w.save({ revision: 2, kind: 'stale-save' }));
  expect(out.header).toMatchObject({ revision: 2, caches: 'kept', incomplete: true });
  const bytes = await download(out);
  const sheet = xml(bytes);
  expect(sheet).toContain('<v>17</v>');
  expect(sheet).toContain('<f>A1*2</f><v>2</v>');
  expect(xml(bytes, '/xl/workbook.xml')).toContain('fullCalcOnLoad="1"');
  await closed(host);
});

test('a late abort cannot deliver the final chunk after the file slot is released', async () => {
  const host = writerHost();
  const w = await open(host);
  const controller = new AbortController();
  const copy = successful(
    await w.save({
      signal: controller.signal,
      checkDelivery: () => {
        if (host.supervisor.counters().residency.savesReleased === 1) controller.abort();
        return true;
      },
    })
  );
  let delivered = 0;
  let error: unknown;
  try {
    for await (const part of copy.delivery.chunks) delivered += part.byteLength;
  } catch (e) {
    error = e;
  }
  expect(controller.signal.aborted).toBe(true);
  expect(delivered).toBeLessThan(copy.header.bytes);
  expect(error).toEqual(new Error('aborted'));
  await closed(host);
});

test('one slot queues another session, cancels and times out without releasing the first copy', async () => {
  const host = writerHost();
  const a = await open(host);
  const b = await open(host, writerBook(), second);
  const first = successful(await a.save());
  expect(await a.save()).toEqual({ ok: false, reason: 'session-busy' });
  const controller = new AbortController();
  const waiting = host.supervisor.save(b.request({ signal: controller.signal }));
  await host.advance(100);
  expect(host.supervisor.counters().residency.savesGranted).toBe(1);
  controller.abort();
  expect(await host.settle(waiting)).toEqual({ ok: false, reason: 'aborted' });
  const timeout = host.supervisor.save(b.request());
  await host.advance(10_500);
  expect(await timeout).toEqual({ ok: false, reason: 'save-capacity' });
  expect(host.supervisor.counters().residency.savesReleased).toBe(0);
  expect(await download(first)).toEqual(unchanged(writerBook()));
  expect(await download(await b.save())).toEqual(unchanged(writerBook()));
  await closed(host);
});

test('closing with a delivery and a queued request finishes both sessions without waiting on the reader', async () => {
  const host = writerHost();
  const a = await open(host);
  const b = await open(host, writerBook(), second);
  const first = successful(await a.save());
  const waiting = host.supervisor.save(b.request());
  await host.advance(100);
  await closed(host);
  expect(await waiting).toEqual({ ok: false, reason: 'aborted' });
  await expect(download(first)).rejects.toThrow('aborted');
});

test('a failed sync does not publish bytes or retire a receipt, and the same revision can be saved again', async () => {
  const host = writerHost();
  const w = await open(host);
  const receipt = await w.write(23);
  expect(receipt.ok).toBe(true);
  host.store.failNextSync = true;
  const refused = await w.save({ revision: 2 });
  expect(host.store.failNextSync).toBe(false);
  expect(refused).toEqual({ ok: false, reason: 'save-failed' });
  expect(await w.write(23)).toMatchObject({ ok: true });
  expect(xml(await download(await w.save({ revision: 2 })))).toContain('<v>23</v>');
  await closed(host);
});

test('size limits and refusals hold before, during and after the write of the save slot', async () => {
  const host = writerHost();
  const w = await open(host);
  const denied = () => {
    throw new Error('owner unavailable');
  };
  expect(await w.save({ maxOutputBytes: 4097 })).toEqual({ ok: false, reason: 'too-large' });
  expect(await w.save({ generation: 'f'.repeat(32) })).toEqual({
    ok: false,
    reason: 'key-mismatch',
  });
  expect(await w.save({ tenant: 8 })).toEqual({ ok: false, reason: 'key-mismatch' });
  const controller = new AbortController();
  controller.abort();
  expect(await w.save({ signal: controller.signal })).toEqual({ ok: false, reason: 'aborted' });
  expect(host.supervisor.counters().residency.savesGranted).toBe(0);
  expect(await w.save({ checkExecution: denied })).toEqual({
    ok: false,
    reason: 'execution-denied',
  });
  expect(await w.save({ checkPublication: denied })).toEqual({ ok: false, reason: 'aborted' });
  await expect(download(await w.save({ checkDelivery: denied }))).rejects.toThrow('revoked');
  expect(await w.save({ maxOutputBytes: 1 })).toMatchObject({ ok: false, reason: 'too-large' });
  expect(await download(await w.save())).toEqual(unchanged(writerBook()));
  await closed(host);
});

test('a stalled reader releases its copy at expiry and cannot read the next copy', async () => {
  const host = writerHost();
  const w = await open(host);
  const copy = successful(await w.save());
  const iter = copy.delivery.chunks[Symbol.asyncIterator]();
  expect((await iter.next()).done).toBe(false);
  await host.advance(60_050);
  expect(host.supervisor.counters().residency.savesReleased).toBe(1);
  await expect(iter.next()).rejects.toThrow('timeout');
  await closed(host);
});

test('a late budget refusal withholds a complete slot even when the file sync succeeded', async () => {
  for (const [reading, reason] of [
    [{ cpuMicros: 30_000_000 }, 'cpu-budget'],
    [{ elapsedMs: 60_000 }, 'elapsed-budget'],
  ] as const) {
    const script: { finalReading?: { cpuMicros?: number; elapsedMs?: number } } = {};
    const host = writerHost({ scripts: [script] });
    const w = await open(host);
    const before = host.store.syncs;
    script.finalReading = reading;
    const save = await w.save();
    expect(host.store.syncs).toBeGreaterThan(before);
    expect(save).toEqual({ ok: false, reason });
    expect(host.supervisor.counters().residency.savesReleased).toBe(1);
    await closed(host);
  }
});

test('loss of the writer during delivery revokes the copy, then recovery keeps edit, receipt and undo', async () => {
  const host = writerHost();
  const w = await open(host);
  expect((await w.write(37)).ok).toBe(true);
  const old = successful(await w.save({ revision: 2 }));
  const it = old.delivery.chunks[Symbol.asyncIterator]();
  expect((await it.next()).done).toBe(false);
  host.exec.workers[0]!.crash();
  await host.advance(100);
  await expect(it.next()).rejects.toThrow();
  expect(await host.open()).toMatchObject({
    ok: true,
    value: { mode: 'recover', writerGeneration: w.generation, workbook: { revision: 2 } },
  });
  expect(await w.write(37)).toMatchObject({ ok: true });
  expect(xml(await download(await w.save({ revision: 2 })))).toContain('<v>37</v>');
  const generation = w.generation;
  expect(
    (await host.write(undoCommand({ generation, requestId: 2, baseRevision: 2 }), generation)).ok
  ).toBe(true);
  expect(cellsOf((await host.view(3)).page)).toMatchObject({ A1: 1, B2: 2 });
  await closed(host);
});

test('aborting at the publication callback leaves no held slot or pin', async () => {
  const host = writerHost();
  const w = await open(host);
  const c = new AbortController();
  const stopped = await w.save({
    signal: c.signal,
    checkPublication: () => {
      c.abort();
      return true;
    },
  });
  expect(stopped).toEqual({ ok: false, reason: 'aborted' });
  expect(host.supervisor.counters().residency.savesReleased).toBe(1);
  expect(await download(await w.save())).toEqual(unchanged(writerBook()));
  await closed(host);
});

for (const stop of ['normal', 'return', 'release', 'timeout'] as const) {
  test('the last chunk waits through slot release: ' + stop, async () => {
    const host = writerHost();
    const writer = await open(host);
    const copy = successful(await writer.save());
    const iterator = copy.delivery.chunks[Symbol.asyncIterator]();
    let received = 0;
    while (received + 1024 < copy.header.bytes) {
      const step = await iterator.next();
      if (step.done) throw new Error('incomplete');
      received += step.value.byteLength;
    }
    const zero = host.store.zero.bind(host.store);
    let begun = 0;
    host.store.zero = async (...args) => {
      begun++;
      await new Promise<void>((resolve) => {
        host.clock.schedule(175, resolve);
      });
      return zero(...args);
    };
    if (stop === 'timeout') await host.advance(59_900);
    const last = iterator
      .next()
      .catch((e: unknown) => (e instanceof Error ? e.message : 'unexpected'));
    for (let i = 0; i < 5 && !begun; i++) await host.advance(5);
    expect(begun).toBe(1);
    const pending =
      stop === 'release' ? copy.delivery.release() : stop === 'return' ? iterator.return!() : null;
    const final = await host.settle(last);
    if (pending) await pending;
    if (typeof final !== 'string' && !final.done) received += final.value.byteLength;
    if (stop === 'normal') expect(received).toBe(copy.header.bytes);
    else expect(received).toBeLessThan(copy.header.bytes);
    await closed(host);
  });
}

/**
 * A session with one durable edit (A1 = 17) and no room for a command. The restart after a
 * refusal makes its journal replay-only: it accepts no write and gets no fence of the new launch.
 */
async function full(bytes = writerBook()) {
  const host = writerHost({
    limits: {
      ...WRITER_LIMITS,
      residency: { ...WRITER_LIMITS.residency, activeStorageBytes: 10_240, idleStorageBytes: 3850 },
    },
  });
  const w = await open(host, bytes);
  expect((await w.write(17)).ok).toBe(true);
  const refuse = async () => {
    expect(await w.write(99, 2, 2)).toEqual({ ok: false, reason: 'write-capacity', revision: 2 });
    await host.advance(100);
    expect(await host.open()).toMatchObject({ ok: true, value: { workbook: { revision: 2 } } });
  };
  // A refusal ends the worker, and the restart needs room for its fence and one more command.
  await refuse();
  return { host, w, refuse };
}

test('a full journal gives the same confirmed copy after each refusal and writes nothing', async () => {
  const { host, w, refuse } = await full();
  const stored = () => host.supervisor.counters().residency;
  const first = await download(await w.save({ revision: 2 }));
  expect(xml(first)).toContain('<v>17</v>');
  expect(xml(first)).not.toContain('99');
  for (let i = 0; i < 6; i++) {
    await refuse();
    expect(await download(await w.save({ revision: 2 }))).toEqual(first);
  }
  expect(stored().savesReleased).toBe(stored().savesGranted);
  // The receipt of the durable edit still answers, and the copy opens as a workbook.
  expect(await w.write(17)).toMatchObject({ ok: true, answer: { kind: 'duplicate' } });
  expect(cellsOf((await host.view(2)).page)).toEqual({ A1: 17, B2: 2 });
  await closed(host);
  const again = writerHost();
  await open(again, first);
  expect(cellsOf((await again.view(1)).page)).toEqual({ A1: 17, B2: 2 });
  await closed(again);
});

test('a full journal keeps every check of a save', async () => {
  const { host, w } = await full();
  const denied = () => false;
  expect(await w.save({ revision: 1 })).toEqual({ ok: false, reason: 'stale-revision' });
  expect(await w.save({ revision: 3 })).toEqual({ ok: false, reason: 'stale-revision' });
  for (const wrong of [{ generation: 'f'.repeat(32) }, { tenant: 8 }, { workbook: 71 }])
    expect(await w.save({ revision: 2, ...wrong })).toEqual({ ok: false, reason: 'key-mismatch' });
  expect(await w.save({ revision: 2, maxOutputBytes: 4097 })).toEqual({
    ok: false,
    reason: 'too-large',
  });
  expect(host.supervisor.counters().residency.savesGranted).toBe(0);
  expect(await w.save({ revision: 2, checkExecution: denied })).toEqual({
    ok: false,
    reason: 'execution-denied',
  });
  expect(await w.save({ revision: 2, checkPublication: denied })).toEqual({
    ok: false,
    reason: 'aborted',
  });
  await expect(download(await w.save({ revision: 2, checkDelivery: denied }))).rejects.toThrow(
    'revoked'
  );
  expect(await w.save({ revision: 2, maxOutputBytes: 1 })).toMatchObject({
    ok: false,
    reason: 'too-large',
  });
  expect(xml(await download(await w.save({ revision: 2 })))).toContain('<v>17</v>');
  await closed(host);
});

for (const fault of ['sync', 'loss'] as const)
  test(
    'a full journal reports a failed save and saves again after a storage ' + fault,
    async () => {
      const { host, w } = await full();
      if (fault === 'sync') host.store.failNextSync = true;
      else {
        const sync = host.store.sync.bind(host.store);
        host.store.sync = async () => {
          host.store.sync = sync;
          await sync();
          host.exec.workers.at(-1)!.crash();
        };
      }
      const refused = await w.save({ revision: 2 });
      expect(refused.ok).toBe(false);
      expect(refused).not.toMatchObject({ reason: 'save-capacity' });
      expect(host.supervisor.counters().residency.savesReleased).toBe(1);
      if (fault === 'loss') expect(await host.open()).toMatchObject({ ok: true });
      const bytes = await download(await w.save({ revision: 2 }));
      expect(xml(bytes)).toContain('<v>17</v>');
      await closed(host);
    }
  );

test('a full journal still asks before it saves old results', async () => {
  const { host, w } = await full(
    buildXlsx({
      sheets: [{ name: 'S', rows: row(1, [c('A1', 1), c('B1', 2, { f: 'A1*2' })]) }],
      calcPr: 'calcMode="manual" calcOnSave="1"',
    })
  );
  expect(await w.save({ revision: 2 })).toMatchObject({
    ok: false,
    reason: 'calculation-required',
    offers: ['calculate-and-save', 'stale-save'],
  });
  expect(await w.save({ revision: 2, kind: 'stale-save', unattended: true })).toEqual({
    ok: false,
    reason: 'unattended-stale',
  });
  expect(await w.save({ revision: 2, kind: 'calculate-and-save' })).toMatchObject({
    ok: false,
    reason: 'calculation-unavailable',
  });
  const copy = successful(await w.save({ revision: 2, kind: 'stale-save' }));
  expect(copy.header).toMatchObject({ revision: 2, caches: 'kept', incomplete: true });
  const bytes = await download(copy);
  expect(xml(bytes)).toContain('<v>17</v>');
  expect(xml(bytes)).toContain('<f>A1*2</f><v>2</v>');
  expect(xml(bytes, '/xl/workbook.xml')).toContain('fullCalcOnLoad="1"');
  await closed(host);
});
