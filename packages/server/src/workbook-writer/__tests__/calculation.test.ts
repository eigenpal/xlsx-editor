/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The manual quantity case uses the real open, command, result and save
// codecs. The independent expected values come from the two input rows,
// not from the formula engine or the x:v cache (ST_Xstring, 18.3.1.96).
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { expect, spyOn, test } from 'bun:test';
import { readZip, writeZip } from '@eigenpal/ooxml-core';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { replayBody } from '../../supervisor/replay-body';
import { encodeViewQuery } from '../../workbook/protocol';
import { decodeViewPage } from '../../workbook/view-page';
import { manual, f } from '../../workbook-calculation/__tests__/writer-functions';
import { validateCalculationRequest } from '../../workbook-calculation/request/validate';
import { encodeCalculationCommand } from '../../workbook-wire/calculate';
import { decodeCalculationReply } from '../../workbook-wire/calculation-reply';
import { encodeSaveCommand, decodeSaveHeader, SAVE_HEADER_BYTES } from '../../workbook-wire/save';
import { Supervisor, command, step, GEN_HEX, concat } from './harness';

const items = readFileSync(
  join(import.meta.dir, '../../../../../fixtures/items/items-manual.xlsx')
);
const edit = command(1, 1, {
  kind: 'edit',
  ops: [{ op: 'setCellValue', sheet: 'Items', ref: 'B2', value: { type: 'number', value: 4 } }],
});
const context = (
  revision: number,
  bytes: Uint8Array,
  limitBytes = 4096,
  signal = new AbortController().signal
) => ({
  revision,
  body: replayBody('job', new Uint8Array(), [bytes]),
  limitBytes,
  signal,
});
async function open(bytes: Uint8Array = items) {
  const s = await Supervisor.create(bytes);
  expect((await s.boot()).summary).toMatchObject({ revision: 1, generation: 0, evaluations: 0 });
  return s;
}
async function calculate(
  s: Supervisor,
  options: {
    writerToken?: number;
    generation?: string;
    revision?: number;
    scope?: unknown;
    job?: string;
    signal?: AbortSignal;
  } = {}
) {
  const r = validateCalculationRequest({
    revision: options.revision ?? s.revision,
    job: options.job ?? 'explicit',
    mode: 'manual',
    scope: options.scope ?? { kind: 'workbook' },
  });
  if (!r.ok) throw Error(r.code);
  const bytes = encodeCalculationCommand({
    request: r.request,
    writerToken: options.writerToken ?? 1,
    generation: options.generation ?? GEN_HEX,
  });
  if (!bytes) throw Error('command');
  const raw = await s.worker!.calculate(context(s.revision, bytes, 4096, options.signal));
  if (!raw.ok) throw Error(raw.reason);
  const reply = decodeCalculationReply(raw.bytes);
  if (!reply) throw Error('reply');
  return reply;
}
async function page(s: Supervisor, generation: number) {
  const q = {
    revision: s.revision,
    generation,
    ...(generation ? { writerToken: 1 } : {}),
    sheet: 0,
    area: { r0: 1, c0: 1, r1: 3, c1: 3 },
    maxCells: 16,
    after: null,
  };
  const raw = await s.worker!.view(context(s.revision, encodeViewQuery(q)!));
  if (!raw.ok) throw Error(raw.reason);
  return decodeViewPage(raw.bytes, q);
}
async function totals(
  s: Supervisor,
  generation: number,
  input: number,
  values: number[],
  stale = false
) {
  const p = await page(s, generation);
  if (!p?.ok) throw Error('page');
  expect(p.cells.find((c) => c.row === 1 && c.col === 1)?.value).toEqual({
    kind: 'number',
    value: input,
  });
  for (const [i, value] of values.entries())
    expect(p.cells.find((c) => c.row === 1 + i && c.col === 3)).toMatchObject({
      origin: generation ? 'proven' : 'stored',
      stale,
      formula: true,
      value: { kind: 'number', value },
    });
}
async function save(s: Supervisor, incomplete = false) {
  const bytes = encodeSaveCommand({
    revision: s.revision,
    generation: GEN_HEX,
    writerToken: 1,
    maxOutputBytes: 1024 * 1024,
    kind: 'after-calculation',
    unattended: false,
    calculated: false,
  });
  const raw = await s.worker!.save(context(s.revision, bytes!, 2 * 1024 * 1024));
  if (!raw.ok) throw Error(raw.reason);
  const pieces: Uint8Array[] = [];
  if (raw.body instanceof Uint8Array) pieces.push(raw.body);
  else for await (const part of raw.body.chunks) pieces.push(part);
  const all = concat(pieces);
  expect(decodeSaveHeader(all.subarray(0, SAVE_HEADER_BYTES))).toMatchObject({
    ok: true,
    revision: s.revision,
    incomplete,
  });
  return all.subarray(SAVE_HEADER_BYTES);
}
test('only an explicit worker run samples values, and save reuses the last draws', async () => {
  const s = await open(
    manual([
      {
        name: 'Result',
        rows: row(2, [
          f('B2', 'RAND()'),
          f('C2', 'RANDBETWEEN(-3,3)'),
          f('D2', 'SUM(_xlfn.RANDARRAY(3,4,0,1,TRUE))'),
        ]),
      },
    ])
  );
  async function samples(source: Supervisor, generation: number) {
    const view = await page(source, generation);
    if (!view?.ok) throw Error('page');
    return [1, 2, 3].map((col) => {
      const cell = view.cells.find((cell) => cell.row === 1 && cell.col === col);
      if (cell?.value.kind !== 'number') throw Error('missing value');
      expect(cell.origin).toBe(generation ? 'proven' : 'stored');
      return cell.value.value;
    });
  }
  expect(await samples(s, 0)).toEqual([987654, 987654, 987654]);
  for (const generation of [1, 2]) {
    expect(await calculate(s)).toMatchObject({
      ok: true,
      resultSequence: generation,
      counts: { current: 3, evaluations: 3 },
    });
    const values = await samples(s, generation);
    expect(values[0]).toBeGreaterThanOrEqual(0);
    expect(values[0]).toBeLessThan(1);
    expect(Number.isInteger(values[1])).toBe(true);
    expect(Math.abs(values[1]!)).toBeLessThanOrEqual(3);
    expect(Number.isInteger(values[2])).toBe(true);
    expect(values[2]).toBeGreaterThanOrEqual(0);
    expect(values[2]).toBeLessThanOrEqual(12);
    const copy = await open(await save(s));
    expect(await samples(copy, 0)).toEqual(values);
    expect(await samples(s, generation)).toEqual(values);
  }
});

test('a manual edit publishes two new totals, retains one, and saves the published generation', async () => {
  const s = await open();
  await totals(s, 0, 2, [10, 21, 31]);
  expect(await calculate(s)).toMatchObject({
    ok: true,
    resultSequence: 1,
    counts: { current: 3, evaluations: 3, reused: 0 },
  });
  await totals(s, 1, 2, [10, 21, 31]);
  expect((await s.write(edit)).confirm).toMatchObject({
    kind: 'confirmed',
    summary: { revision: 2, evaluations: 0 },
  });
  expect(await s.prepare(edit)).toMatchObject({ kind: 'duplicate' });
  await totals(s, 0, 4, [10, 21, 31], true);
  expect(await page(s, 1)).toMatchObject({ ok: false, refusal: 'stale-generation' });
  expect(await calculate(s)).toMatchObject({
    ok: true,
    resultSequence: 2,
    run: 'dirty',
    counts: { current: 3, invalidated: 2, evaluations: 2, passes: 1, reused: 1 },
  });
  await totals(s, 2, 4, [20, 21, 41]);
  expect(await calculate(s)).toMatchObject({
    ok: true,
    resultSequence: 2,
    counts: { evaluations: 0, reused: 3, passes: 0 },
  });
  const reopened = await open(await save(s));
  await totals(reopened, 0, 4, [20, 21, 41]);
  expect((await s.write(step('undo', 2, 2))).confirm).toMatchObject({ kind: 'confirmed' });
  expect(await calculate(s)).toMatchObject({ ok: true, resultSequence: 3 });
  await totals(s, 3, 2, [10, 21, 31]);
  expect((await s.write(step('redo', 3, 3))).confirm).toMatchObject({ kind: 'confirmed' });
  expect(await calculate(s)).toMatchObject({ ok: true, resultSequence: 4 });
  await totals(s, 4, 4, [20, 21, 41]);
  reopened.worker!.close();
  s.worker!.close();
});
test('durable acceptance before worker loss replays the edit once, without the old proof', async () => {
  const s = await open();
  await calculate(s);
  const prepared = await s.prepare(edit);
  if (prepared.kind !== 'prepared') throw Error('prepared');
  expect(await s.journalCommit(prepared)).toMatchObject({ kind: 'durable' });
  await s.crash();
  expect((await s.boot()).summary).toMatchObject({ revision: 2, generation: 0, evaluations: 0 });
  expect(await s.prepare(edit)).toEqual({ kind: 'duplicate', receipt: prepared.receipt });
  await totals(s, 0, 4, [10, 21, 31], true);
  expect(await calculate(s)).toMatchObject({
    ok: true,
    resultSequence: 1,
    counts: { evaluations: 3 },
  });
  await totals(s, 1, 4, [20, 21, 41]);
  for (const [id, kind, input] of [
    [2, 'undo', 2],
    [3, 'redo', 4],
  ] as const) {
    expect((await s.write(step(kind, id, id))).confirm).toMatchObject({ kind: 'confirmed' });
    await calculate(s);
    await totals(s, id, input, [input * 5, 21, input * 5 + 21]);
  }
  s.worker!.close();
});
test('a cursor cannot cross a writer replacement even if both workers publish sequence one', async () => {
  const zip = readZip(items);
  if (!zip.ok) throw Error('zip');
  const files = new Map(zip.entries);
  const key = '/xl/worksheets/sheet1.xml';
  const xml = new TextDecoder().decode(files.get(key));
  expect(xml).toContain('<f>B3*C3</f><v>21</v>');
  files.set(
    key,
    new TextEncoder().encode(xml.replace('<f>B3*C3</f><v>21</v>', '<f>B3*C3</f><v>9</v>'))
  );
  const s = await open(writeZip(files));
  expect(await calculate(s)).toMatchObject({ ok: true, resultSequence: 1 });
  await totals(s, 1, 2, [10, 21, 31]);
  const first = {
    revision: 1,
    generation: 1,
    writerToken: 1,
    sheet: 0,
    area: { r0: 1, c0: 3, r1: 3, c1: 3 },
    maxCells: 1,
    after: null,
  };
  const page = await s.worker!.view(context(s.revision, encodeViewQuery(first)!));
  if (!page.ok) throw Error(page.reason);
  const old = decodeViewPage(page.bytes, first);
  if (!old?.ok || !old.next) throw Error('cursor');
  expect(decodeViewPage(page.bytes, { ...first, writerToken: 2 })).toBeUndefined();
  const next = { ...first, after: old.next };
  expect(encodeViewQuery({ ...next, writerToken: 2 })).toBeUndefined();
  await s.crash();
  await s.boot();
  expect(
    await calculate(s, { writerToken: 2, scope: { kind: 'cell', sheet: 0, row: 1, col: 3 } })
  ).toMatchObject({ ok: true, resultSequence: 1, run: 'dirty' });
  const later = await s.worker!.view(context(s.revision, encodeViewQuery(next)!));
  if (!later.ok) throw Error(later.reason);
  expect(decodeViewPage(later.bytes, next)).toEqual({
    ok: false,
    refusal: 'stale-generation',
    revision: 1,
    generation: 1,
    writerToken: 2,
  });
  s.worker!.close();
});
test('wrong revision, lease, mode and generation cannot replace the last publication', async () => {
  const s = await open();
  await calculate(s);
  for (const [options, code] of [
    [{ revision: 2 }, 'revision-mismatch'],
    [{ writerToken: 2 }, 'writer-token-mismatch'],
    [{ generation: '1'.repeat(32) }, 'generation-mismatch'],
    [{ job: 'automatic' }, 'manual-mode'],
  ] as const) {
    expect(await calculate(s, options)).toMatchObject({ ok: false, code, resultSequence: 1 });
  }
  await totals(s, 1, 2, [10, 21, 31]);
  expect(await calculate(s, { scope: { kind: 'full' } })).toMatchObject({
    ok: true,
    run: 'full',
    resultSequence: 2,
    counts: { evaluations: 3 },
  });
  expect(await calculate(s, { scope: { kind: 'rebuild' } })).toMatchObject({
    ok: true,
    run: 'rebuild',
    resultSequence: 3,
    counts: { evaluations: 3 },
  });
  s.worker!.close();
});
// TODAY (ECMA-376 Part 1, 18.17.7.326). The clock moves to the next date each time that it is read,
// so a second read in one request, or a result of an earlier request, gives a different value.
test('one request reads the clock once, and withdraws the results of an earlier date', async () => {
  const today = (ref: string, text: string) => c(ref, 9, { f: text });
  const s = await open(
    buildXlsx({
      calcPr: 'calcMode="manual"',
      sheets: [
        {
          name: 'Items',
          rows:
            row(2, [c('B2', 2), today('D2', 'TODAY()+B2')]) +
            row(3, [today('D3', 'Dates!A1+B2')]) +
            row(4, [today('D4', 'B2*5')]),
        },
        { name: 'Dates', rows: row(1, [today('A1', 'TODAY()')]) },
      ],
    })
  );
  let day = 45_657;
  const clock = spyOn(Date, 'now').mockImplementation(() => (++day - 25_569) * 86_400_000);
  const column = async (generation: number) => {
    const p = await page(s, generation);
    if (!p?.ok) throw Error('page');
    return p.cells
      .filter(({ col }) => col === 3)
      .map(({ origin, stale, value }) => [
        origin,
        stale,
        value?.kind === 'number' ? value.value : value,
      ]);
  };
  try {
    expect(await calculate(s)).toMatchObject({ ok: true, counts: { current: 4 } });
    expect(clock).toHaveBeenCalledTimes(1);
    expect(await column(1)).toEqual([
      ['proven', false, 45_660],
      ['proven', false, 45_660],
      ['proven', false, 10],
    ]);
    await save(s);
    clock.mockClear();
    const scope = { kind: 'cell', sheet: 0, row: 1, col: 3 };
    expect(await calculate(s, { scope })).toMatchObject({
      ok: true,
      diagnostic: 'excluded-by-mode',
      counts: { current: 2, missing: 2, held: 2, evaluations: 1 },
    });
    expect(clock).toHaveBeenCalledTimes(1);
    const cells = await column(2);
    expect(cells[0]).toEqual(['proven', false, 45_661]);
    expect(cells[1]!.slice(0, 2)).toEqual(['stored', true]);
    expect(cells[2]).toEqual(['proven', false, 10]);
    await save(s, true);
  } finally {
    clock.mockRestore();
    s.worker!.close();
  }
});
