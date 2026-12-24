/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The worker handlers of open and read, called directly over in-memory bodies with the
// synthetic reader. Each rule has a fault control: a broken frame, digest, reader or bound.
import { describe, expect, test } from 'bun:test';
import { createHash } from 'node:crypto';
import { replayBody } from '../../supervisor/replay-body';
import { type WorkbookHandlers, workbookHandlers } from '../handlers';
import {
  OPEN_SUMMARY_BYTES,
  type ViewQuery,
  decodeOpenSummary,
  encodeOpenFrame,
  encodeViewQuery,
} from '../protocol';
import { decodeViewPage, VIEW_PAGE_HEADER_BYTES } from '../view-page';
import { type ReaderFaults, type SyntheticBook, SyntheticReader, encodeBook } from './test-reader';

const BOOK: SyntheticBook = {
  stale: true,
  sheets: [
    [
      { r: 0, c: 0, v: { kind: 'number', value: 3 } },
      { r: 0, c: 1, v: { kind: 'number', value: 5 }, f: true },
      { r: 0, c: 2, v: { kind: 'none' }, f: true },
      { r: 1, c: 0, v: { kind: 'string', value: 'text' } },
      { r: 1, c: 1 },
      { r: 1, c: 2 },
      { r: 4, c: 2, v: { kind: 'unknown' } },
      { r: 5, c: 0, v: { kind: 'date', value: '2026-01-02' } },
      { r: 5, c: 1, v: { kind: 'too-large', codeUnits: 70_000 } },
      { r: 100_000, c: 16_000, v: { kind: 'boolean', value: true } },
    ],
  ],
};
const AREA = { r0: 0, c0: 0, r1: 1_048_575, c1: 16_383 };
const signal = new AbortController().signal;
const body = (bytes: Uint8Array) => replayBody('job', new Uint8Array(28), [bytes]);
const LIMITS = { maxInputBytes: 4096, maxPageBytes: 4096 };

function frame(
  pkg: Uint8Array,
  revision = 1,
  sha: Uint8Array = createHash('sha256').update(pkg).digest()
) {
  const head = encodeOpenFrame({ revision, length: pkg.length, sha256: new Uint8Array(sha) });
  const out = new Uint8Array((head as Uint8Array).length + pkg.length);
  out.set(head as Uint8Array);
  out.set(pkg, (head as Uint8Array).length);
  return out;
}

async function opened(faults: ReaderFaults = {}, budget = 1000, book = BOOK) {
  const reader = new SyntheticReader(faults, budget);
  const h = workbookHandlers(reader, LIMITS);
  const reply = await h.open({
    revision: 1,
    body: body(frame(encodeBook(book))),
    signal,
    limitBytes: OPEN_SUMMARY_BYTES,
  });
  return { reader, h, reply };
}

async function view(h: WorkbookHandlers, query: ViewQuery, limitBytes = 4096) {
  const bytes = encodeViewQuery(query) as Uint8Array;
  const reply = await h.view({ revision: query.revision, body: body(bytes), signal, limitBytes });
  return { reply, page: reply.ok ? decodeViewPage(reply.bytes, query) : undefined };
}

const query = (maxCells: number, after: ViewQuery['after'] = null): ViewQuery => ({
  revision: 1,
  generation: 0,
  sheet: 0,
  area: AREA,
  maxCells,
  after,
});

async function readAll(h: WorkbookHandlers, maxCells: number, limitBytes = 4096) {
  const seen: unknown[] = [];
  let after: ViewQuery['after'] = null;
  let pages = 0;
  for (; pages < 50; pages++) {
    const { page } = await view(h, query(maxCells, after), limitBytes);
    if (page?.ok !== true) throw new Error('page');
    for (const c of page.cells) seen.push([c.row, c.col, c.value.kind, c.stale, c.formula]);
    after = page.next;
    if (after === null) break;
  }
  return { seen, pages: pages + 1 };
}

const ALL = [
  [0, 0, 'number', false, false],
  [0, 1, 'number', true, true],
  [0, 2, 'none', true, true],
  [1, 0, 'string', false, false],
  [4, 2, 'unknown', false, false],
  [5, 0, 'date', false, false],
  [5, 1, 'too-large', false, false],
  [100_000, 16_000, 'boolean', false, false],
];

describe('open', () => {
  test('opens the framed input and reports facts without evaluation or a scan', async () => {
    const { reply, reader } = await opened();
    expect(reply.ok).toBe(true);
    if (!reply.ok) return;
    const length = encodeBook(BOOK).length;
    expect(decodeOpenSummary(reply.bytes)).toEqual({
      work: {
        compressedBytes: length,
        entries: 1,
        expandedBytes: length,
        xmlParts: 1,
        parsedElements: 11,
        cells: 10,
        peakXmlDecodeBytes: length * 2,
      },
      revision: 1,
      generation: 0,
      sheets: 1,
      formulaCells: null,
      workbookStale: true,
      staleSheets: 1,
      calcMode: 'auto',
      evaluations: 0,
    });
    expect(reader.opens).toBe(1);
    expect(reader.visits).toBe(0);
  });

  test('refuses a frame with another digest, revision or length before the reader runs', async () => {
    const reader = new SyntheticReader();
    const h = workbookHandlers(reader, LIMITS);
    const pkg = encodeBook(BOOK);
    const cases = [frame(pkg, 1, new Uint8Array(32)), frame(pkg, 2), frame(pkg).subarray(0, 60)];
    for (const bytes of cases) {
      const reply = await h.open({
        revision: 1,
        body: body(bytes),
        signal,
        limitBytes: OPEN_SUMMARY_BYTES,
      });
      expect(reply).toEqual({ ok: false, reason: 'invalid' });
    }
    expect(reader.opens).toBe(0);
    expect(h.counters().framesRejected).toBe(3);
  });

  test('a reader refusal or an evaluation leaves no workbook', async () => {
    const { h, reply } = await opened({ evaluates: true });
    expect(reply).toEqual({ ok: false, reason: 'invalid' });
    expect((await view(h, query(10))).page).toEqual({
      ok: false,
      refusal: 'no-workbook',
      revision: 1,
    });
    const h2 = workbookHandlers(new SyntheticReader(), LIMITS);
    const junk = new TextEncoder().encode('not json');
    const refused = await h2.open({
      revision: 1,
      body: body(frame(junk)),
      signal,
      limitBytes: OPEN_SUMMARY_BYTES,
    });
    expect(refused).toEqual({ ok: false, reason: 'invalid' });
  });

  test('an open refused early leaves no workbook to read', async () => {
    const { h } = await opened();
    const whole = frame(encodeBook(BOOK));
    const cut = whole.subarray(0, whole.length - 1);
    expect(
      await h.open({ revision: 1, body: body(cut), signal, limitBytes: OPEN_SUMMARY_BYTES })
    ).toEqual({
      ok: false,
      reason: 'invalid',
    });
    expect((await view(h, query(2))).page).toEqual({
      ok: false,
      refusal: 'no-workbook',
      revision: 1,
    });
  });

  test('refuses an input above the bound', async () => {
    const h = workbookHandlers(new SyntheticReader(), { maxInputBytes: 8, maxPageBytes: 4096 });
    const reply = await h.open({
      revision: 1,
      body: body(frame(encodeBook(BOOK))),
      signal,
      limitBytes: OPEN_SUMMARY_BYTES,
    });
    expect(reply).toEqual({ ok: false, reason: 'too-large' });
  });
});

describe('view', () => {
  test('every stored kind and stale flag reaches the page, in pages of any size', async () => {
    for (const maxCells of [1, 2, 3, 4096]) {
      const { h } = await opened();
      expect((await readAll(h, maxCells)).seen).toEqual(ALL);
    }
  });

  test('a visit budget ends pages without cells, and the cursor still advances', async () => {
    const { h, reader } = await opened({}, 1);
    const { seen, pages } = await readAll(h, 4096);
    expect(seen).toEqual(ALL);
    // One key per page: eight listed keys and two unlisted ones.
    expect(pages).toBe(10);
    expect(reader.visits).toBe(10);
    expect(h.counters().emptyPages).toBe(2);
  });

  test('refuses another revision and an unknown sheet with typed pages', async () => {
    const { h } = await opened();
    const other = { ...query(2), revision: 2 };
    const bytes = encodeViewQuery(other) as Uint8Array;
    const stale = await h.view({ revision: 2, body: body(bytes), signal, limitBytes: 4096 });
    expect(stale.ok && decodeViewPage(stale.bytes, other)).toEqual({
      ok: false,
      refusal: 'stale-revision',
      revision: 1,
    });
    expect((await view(h, { ...query(2), sheet: 3 })).page).toEqual({
      ok: false,
      refusal: 'unknown-sheet',
      revision: 1,
    });
    // The metadata revision and the body revision must agree.
    expect(await h.view({ revision: 1, body: body(bytes), signal, limitBytes: 4096 })).toEqual({
      ok: false,
      reason: 'invalid',
    });
  });

  test('a small reply bound pages through everything, and a bound that holds no cell refuses', async () => {
    const { h } = await opened();
    expect((await readAll(h, 4096, VIEW_PAGE_HEADER_BYTES + 24 + 24 + 24)).seen).toEqual(ALL);
    // The refusal is typed, so the caller can tell it from other refusals and retry with more.
    expect((await view(h, query(100), VIEW_PAGE_HEADER_BYTES + 10)).page).toEqual({
      ok: false,
      refusal: 'page-too-small',
      revision: 1,
    });
    // A bound below the page header cannot carry a typed page: the transport refuses.
    expect((await view(h, query(100), VIEW_PAGE_HEADER_BYTES - 1)).reply).toEqual({
      ok: false,
      reason: 'too-large',
    });
  });

  test('a reader page past the exact bound is cut after the last cell that fits', async () => {
    const { h } = await opened({ overfill: true });
    const { page } = await view(h, query(4096), VIEW_PAGE_HEADER_BYTES + 20 + 20);
    expect(page).toMatchObject({ ok: true, next: { row: 0, col: 2 } });
    if (page?.ok === true) expect(page.cells).toHaveLength(2);
    expect(h.counters().pagesCut).toBe(1);
    const all = await opened({ overfill: true });
    expect((await readAll(all.h, 4096, VIEW_PAGE_HEADER_BYTES + 20 + 20)).seen).toEqual(ALL);
  });

  test('a reader that breaks its contract fails the read', async () => {
    for (const fault of ['reverse', 'outside', 'stuck', 'noneOnValue', 'freshFormula'] as const) {
      const { h } = await opened({ [fault]: true });
      await expect(view(h, query(10))).rejects.toThrow();
    }
  });
});
