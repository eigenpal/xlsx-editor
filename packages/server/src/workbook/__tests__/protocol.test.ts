/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The workbook protocol codecs: exact round trips and a refusal for each broken rule.
import { describe, expect, test } from 'bun:test';
import {
  OPEN_FRAME_BYTES,
  OPEN_SUMMARY_BYTES,
  VIEW_QUERY_BYTES,
  type ViewCell,
  type ViewQuery,
  decodeOpenFrame,
  decodeOpenSummary,
  decodeViewQuery,
  encodeOpenFrame,
  encodeOpenSummary,
  encodeViewQuery,
} from '../protocol';
import { CALC_MODES } from '../../workbook-calculation/request/types';
import {
  PageWriter,
  decodeViewPage,
  encodeViewRefusal,
  VIEW_PAGE_HEADER_BYTES,
} from '../view-page';

const AREA = { r0: 0, c0: 0, r1: 9, c1: 3 };
const QUERY: ViewQuery = {
  revision: 1,
  generation: 0,
  sheet: 0,
  area: AREA,
  maxCells: 3,
  after: null,
};
const SUMMARY = {
  revision: 1,
  generation: 0 as const,
  sheets: 2,
  formulaCells: 5,
  workbookStale: true,
  staleSheets: 2,
  calcMode: 'manual' as const,
  evaluations: 0 as const,
  work: {
    compressedBytes: 145,
    entries: 9,
    expandedBytes: 410,
    xmlParts: 7,
    parsedElements: 19,
    cells: 8,
    peakXmlDecodeBytes: 334,
  },
};

const num = (row: number, col: number, value: number, formula = false): ViewCell => ({
  row,
  col,
  value: { kind: 'number', value },
  formula,
  stale: false,
  origin: 'stored',
});
const cell = (
  row: number,
  col: number,
  value: ViewCell['value'],
  formula = false,
  stale = false
): ViewCell => ({
  row,
  col,
  value,
  formula,
  stale,
  origin: 'stored',
});

function flip(bytes: Uint8Array, at: number, value: number): Uint8Array {
  const out = bytes.slice();
  out[at] = value;
  return out;
}

describe('open frame and summary', () => {
  test('the summary carries the calculation mode in one byte, as an ST_CalcMode or as unknown', () => {
    // The wire order is fixed: 0 for no supported mode, then the order of the request codec.
    const modes = [null, ...CALC_MODES];
    expect(modes).toEqual([null, 'manual', 'auto', 'autoNoTable']);
    modes.forEach((calcMode, code) => {
      const bytes = encodeOpenSummary({ ...SUMMARY, calcMode })!;
      expect([...bytes.subarray(4, 8)]).toEqual([4, 1, code, 0]);
      expect(decodeOpenSummary(bytes)).toEqual({ ...SUMMARY, calcMode });
    });
    for (const calcMode of ['Manual', 'automatic', '', undefined, 1])
      expect(encodeOpenSummary({ ...SUMMARY, calcMode: calcMode as never })).toBeUndefined();
  });

  test('a summary with an unknown mode code, a reserved bit or the previous version is refused', () => {
    const bytes = encodeOpenSummary(SUMMARY)!;
    for (const code of [4, 0x81, 0xff])
      expect(decodeOpenSummary(flip(bytes, 6, code))).toBeUndefined();
    expect(decodeOpenSummary(flip(bytes, 7, 1))).toBeUndefined();
    // Version 3 has no mode: its zero byte must not read as one.
    expect(decodeOpenSummary(flip(flip(bytes, 4, 3), 6, 0))).toBeUndefined();
  });

  test('round trip exactly, with an unknown formula count', () => {
    const unknown = { ...SUMMARY, formulaCells: null };
    expect(decodeOpenSummary(encodeOpenSummary(unknown) as Uint8Array)).toEqual(unknown);
    const sha256 = new Uint8Array(32).fill(7);
    const frame = encodeOpenFrame({ revision: 1, length: 1234, sha256 });
    expect(frame?.length).toBe(OPEN_FRAME_BYTES);
    expect(decodeOpenFrame(frame as Uint8Array)).toEqual({ revision: 1, length: 1234, sha256 });
    const summary = encodeOpenSummary(SUMMARY);
    expect(summary?.length).toBe(OPEN_SUMMARY_BYTES);
    expect(decodeOpenSummary(summary as Uint8Array)).toEqual(SUMMARY);
  });

  test('refuse a broken frame or summary', () => {
    const frame = encodeOpenFrame({
      revision: 1,
      length: 5,
      sha256: new Uint8Array(32),
    }) as Uint8Array;
    expect(decodeOpenFrame(flip(frame, 0, 0))).toBeUndefined();
    expect(decodeOpenFrame(flip(frame, 5, 1))).toBeUndefined();
    expect(decodeOpenFrame(frame.subarray(1))).toBeUndefined();
    expect(encodeOpenFrame({ revision: 0, length: 5, sha256: new Uint8Array(32) })).toBeUndefined();
    expect(encodeOpenFrame({ revision: 1, length: 0, sha256: new Uint8Array(32) })).toBeUndefined();
    // Open never evaluates, and a stale sheet count cannot pass the sheet count.
    expect(encodeOpenSummary({ ...SUMMARY, evaluations: 1 as 0 })).toBeUndefined();
    const summary = encodeOpenSummary(SUMMARY) as Uint8Array;
    expect(decodeOpenSummary(flip(summary, 31, 1))).toBeUndefined();
    expect(decodeOpenSummary(flip(summary, 27, 9))).toBeUndefined();
    expect(decodeOpenSummary(flip(summary, 27, 1))).toBeUndefined();
    expect(decodeOpenSummary(flip(summary, 23, 9))).toBeUndefined();
    expect(encodeOpenSummary({ ...SUMMARY, formulaCells: 9 })).toBeUndefined();
    expect(encodeOpenSummary({ ...SUMMARY, staleSheets: 1 })).toBeUndefined();
    const local = { ...SUMMARY, workbookStale: false, staleSheets: 1, formulaCells: 8 };
    expect(decodeOpenSummary(encodeOpenSummary(local)!)).toEqual(local);
    expect(decodeOpenSummary(flip(summary, 5, 2))).toBeUndefined();
    expect(decodeOpenSummary(flip(summary, 4, 1))).toBeUndefined();
    expect(decodeOpenSummary(summary.subarray(0, 32))).toBeUndefined();
    expect(decodeOpenSummary(flip(summary, 55, 20))).toBeUndefined();
    expect(decodeOpenSummary(flip(summary, 59, 1))).toBeUndefined();
    for (const patch of [
      { compressedBytes: 0 },
      { entries: 6 },
      { xmlParts: 0 },
      { parsedElements: 6 },
      { cells: 20 },
      { expandedBytes: 18 },
      { peakXmlDecodeBytes: 3 },
      { peakXmlDecodeBytes: 822 },
      { entries: 2 ** 32 },
      { cells: -1 },
      { expandedBytes: 56.75 },
    ])
      expect(
        encodeOpenSummary({ ...SUMMARY, work: { ...SUMMARY.work, ...patch } })
      ).toBeUndefined();
  });
});

describe('view query', () => {
  test('round trips with and without a cursor', () => {
    const bytes = encodeViewQuery(QUERY) as Uint8Array;
    expect(bytes.length).toBe(VIEW_QUERY_BYTES);
    expect(decodeViewQuery(bytes)).toEqual(QUERY);
    const next = {
      ...QUERY,
      after: {
        revision: 1,
        generation: 0 as const,
        sheet: 0,
        area: AREA,
        row: 2,
        col: 1,
        sequence: 1,
      },
    };
    expect(decodeViewQuery(encodeViewQuery(next) as Uint8Array)).toEqual(next);
  });

  test('refuses a cursor that does not belong to the query', () => {
    const cursor = {
      revision: 1,
      generation: 0 as const,
      sheet: 0,
      area: AREA,
      row: 2,
      col: 1,
      sequence: 1,
    };
    expect(encodeViewQuery({ ...QUERY, after: { ...cursor, revision: 2 } })).toBeUndefined();
    expect(encodeViewQuery({ ...QUERY, after: { ...cursor, sheet: 1 } })).toBeUndefined();
    expect(
      encodeViewQuery({ ...QUERY, after: { ...cursor, area: { ...AREA, r1: 8 } } })
    ).toBeUndefined();
    expect(encodeViewQuery({ ...QUERY, after: { ...cursor, row: 10 } })).toBeUndefined();
    expect(encodeViewQuery({ ...QUERY, after: { ...cursor, sequence: 0 } })).toBeUndefined();
  });

  test('refuses areas, counts and generations out of bounds', () => {
    expect(encodeViewQuery({ ...QUERY, area: { r0: 2, c0: 0, r1: 1, c1: 0 } })).toBeUndefined();
    expect(
      encodeViewQuery({ ...QUERY, area: { r0: 0, c0: 0, r1: 1_048_576, c1: 0 } })
    ).toBeUndefined();
    expect(
      encodeViewQuery({ ...QUERY, area: { r0: 0, c0: 0, r1: 0, c1: 16_384 } })
    ).toBeUndefined();
    expect(encodeViewQuery({ ...QUERY, maxCells: 0 })).toBeUndefined();
    expect(encodeViewQuery({ ...QUERY, maxCells: 4097 })).toBeUndefined();
    // A generation is a u32: 0 for none, or a published result generation.
    expect(encodeViewQuery({ ...QUERY, generation: -1 })).toBeUndefined();
    expect(encodeViewQuery({ ...QUERY, generation: 0x1_0000_0000 })).toBeUndefined();
    expect(encodeViewQuery({ ...QUERY, generation: 1.5 })).toBeUndefined();
    const g7 = encodeViewQuery({ ...QUERY, writerToken: 1, generation: 7 }) as Uint8Array;
    expect(decodeViewQuery(g7)).toMatchObject({ writerToken: 1, generation: 7 });
    // A cursor of another generation than its query is refused.
    const cursor = {
      revision: 1,
      generation: 6,
      sheet: 0,
      area: QUERY.area,
      row: 0,
      col: 1,
      sequence: 1,
    };
    expect(
      encodeViewQuery({ ...QUERY, writerToken: 1, generation: 7, after: cursor })
    ).toBeUndefined();
    const bytes = encodeViewQuery(QUERY) as Uint8Array;
    // Cursor fields without the cursor flag.
    expect(decodeViewQuery(flip(bytes, 43, 1))).toBeUndefined();
    expect(decodeViewQuery(flip(bytes, 6, 1))).toBeUndefined();
  });
});

describe('view page', () => {
  function page(
    cells: ViewCell[],
    next: { row: number; col: number } | null,
    query = QUERY,
    maxBytes = 4096
  ): Uint8Array {
    const w = new PageWriter(query, maxBytes);
    for (const c of cells) expect(w.add(c)).toBe(true);
    return w.finish(next);
  }

  test('round trips every value kind, the flags and the cursor', () => {
    const q = { ...QUERY, maxCells: 10 };
    const cells: ViewCell[] = [
      num(0, 1, 2.5, true),
      cell(0, 2, { kind: 'string', value: 'é€x' }),
      cell(0, 3, { kind: 'error', value: '#N/A' }, true, true),
      cell(1, 0, { kind: 'date', value: '2026-12-20T00:00:00Z' }),
      cell(1, 1, { kind: 'none' }, true, true),
      cell(1, 2, { kind: 'unknown' }),
      cell(1, 3, { kind: 'too-large', codeUnits: 70_000 }),
      cell(2, 0, { kind: 'boolean', value: false }),
    ];
    const decoded = decodeViewPage(page(cells, { row: 3, col: 2 }, q), q);
    expect(decoded).toEqual({
      ok: true,
      revision: 1,
      generation: 0,
      sheet: 0,
      sequence: 0,
      cells,
      next: { revision: 1, generation: 0, sheet: 0, area: AREA, row: 3, col: 2, sequence: 1 },
    });
  });

  test('output ownership survives the wire and the two owners cannot overlap', () => {
    const cells: ViewCell[] = [
      { ...num(0, 0, 1), derived: 'array' },
      { ...num(0, 1, 2), derived: 'report' },
    ];
    const bytes = page(cells, null);
    expect(decodeViewPage(bytes, QUERY)).toMatchObject({ ok: true, cells });
    for (const flags of [5, 12, 15, 16, 255]) {
      const wrong = bytes.slice();
      wrong[VIEW_PAGE_HEADER_BYTES + 9] = flags;
      expect(decodeViewPage(wrong, QUERY)).toBeUndefined();
    }
    expect(() => page([{ ...cells[0]!, formula: true }], null)).toThrow();
  });

  test('an empty page advances only past its start', () => {
    const after = {
      revision: 1,
      generation: 0 as const,
      sheet: 0,
      area: AREA,
      row: 4,
      col: 0,
      sequence: 2,
    };
    const q = { ...QUERY, after };
    expect(decodeViewPage(page([], { row: 6, col: 1 }, q), q)).toMatchObject({
      ok: true,
      cells: [],
      sequence: 2,
      next: { row: 6, col: 1, sequence: 3 },
    });
    expect(() => page([], { row: 4, col: 0 }, q)).toThrow();
    expect(() => page([], { row: 3, col: 3 }, q)).toThrow();
    expect(() => page([num(5, 0, 1)], { row: 5, col: 0 }, q)).toThrow();
    expect(() => page([], { row: 10, col: 0 }, q)).toThrow();
  });

  test('refuses a page against another query or with broken order', () => {
    const bytes = page([num(0, 0, 1), num(0, 2, 2)], null);
    expect(decodeViewPage(bytes, QUERY)).toMatchObject({ ok: true, next: null });
    expect(decodeViewPage(bytes, { ...QUERY, revision: 2 })).toBeUndefined();
    expect(decodeViewPage(bytes, { ...QUERY, sheet: 1 })).toBeUndefined();
    expect(decodeViewPage(bytes, { ...QUERY, maxCells: 1 })).toBeUndefined();
    expect(decodeViewPage(bytes, { ...QUERY, area: { ...AREA, c1: 1 } })).toBeUndefined();
    expect(decodeViewPage(bytes.subarray(0, bytes.length - 1), QUERY)).toBeUndefined();
    // Swap the two columns: the order breaks.
    const swapped = bytes.slice();
    new DataView(swapped.buffer).setUint32(VIEW_PAGE_HEADER_BYTES + 4, 2);
    new DataView(swapped.buffer).setUint32(VIEW_PAGE_HEADER_BYTES + 20 + 4, 0);
    expect(decodeViewPage(swapped, QUERY)).toBeUndefined();
    // A cursor at or before the last cell.
    const cursor = page([num(0, 0, 1)], { row: 0, col: 2 });
    new DataView(cursor.buffer).setUint32(32, 0);
    expect(decodeViewPage(cursor, QUERY)).toBeUndefined();
  });

  test('refuses a cell before the cursor, a bad kind, a proven origin and invalid text', () => {
    const after = {
      revision: 1,
      generation: 0 as const,
      sheet: 0,
      area: AREA,
      row: 1,
      col: 0,
      sequence: 1,
    };
    expect(() => page([num(0, 3, 1)], null, { ...QUERY, after })).toThrow();
    const writer = new PageWriter(QUERY, 4096);
    expect(() => writer.add(cell(0, 0, { kind: 'none' }))).toThrow();
    expect(() => writer.add(cell(0, 0, { kind: 'none' }, true, false))).toThrow();
    const missing = page([cell(0, 0, { kind: 'none' }, true, true)], null);
    expect(decodeViewPage(flip(missing, VIEW_PAGE_HEADER_BYTES + 9, 1), QUERY)).toBeUndefined();
    expect(() => writer.add(num(0, 0, Number.NaN))).toThrow();
    expect(() => writer.add(cell(0, 0, { kind: 'too-large', codeUnits: 10 }))).toThrow();
    expect(() => writer.add(cell(0, 0, { kind: 'string', value: 'a\uD800b' }))).toThrow();
    expect(() => writer.add({ ...num(0, 0, 1), origin: 'proven' as 'stored' })).toThrow();
    const text = page([cell(0, 0, { kind: 'string', value: 'ab' })], null);
    expect(decodeViewPage(flip(text, VIEW_PAGE_HEADER_BYTES + 16, 0xff), QUERY)).toBeUndefined();
    // A page of generation 0 carries no origin 2 (proven); kind 9 does not exist.
    const plain = page([num(0, 0, 1)], null);
    expect(decodeViewPage(flip(plain, VIEW_PAGE_HEADER_BYTES + 10, 2), QUERY)).toBeUndefined();
    expect(decodeViewPage(flip(plain, VIEW_PAGE_HEADER_BYTES + 8, 9), QUERY)).toBeUndefined();
    expect(decodeViewPage(flip(plain, VIEW_PAGE_HEADER_BYTES + 9, 16), QUERY)).toBeUndefined();
  });

  test('a proven cell rides only a page of a result generation', () => {
    const q = { ...QUERY, writerToken: 1, generation: 7, maxCells: 10 };
    const proven: ViewCell = { ...num(1, 3, 20, true), origin: 'proven' };
    const cells: ViewCell[] = [
      num(1, 1, 4),
      proven,
      cell(2, 3, { kind: 'number', value: 21 }, true, true),
    ];
    const bytes = page(cells, { row: 3, col: 0 }, q);
    expect(bytes[VIEW_PAGE_HEADER_BYTES + 20 + 10]).toBe(2);
    expect(decodeViewPage(bytes, q)).toEqual({
      ok: true,
      revision: 1,
      writerToken: 1,
      generation: 7,
      sheet: 0,
      sequence: 0,
      cells,
      next: {
        revision: 1,
        writerToken: 1,
        generation: 7,
        sheet: 0,
        area: AREA,
        row: 3,
        col: 0,
        sequence: 1,
      },
    });
    // The page answers only its own generation.
    expect(decodeViewPage(bytes, { ...q, generation: 8 })).toBeUndefined();
    expect(decodeViewPage(bytes, { ...q, generation: 0 })).toBeUndefined();
    // A proven value is a current formula result: never stale, never a stored blank or date,
    // never part of an array or report output that the proof layer does not own.
    const writer = new PageWriter(q, 4096);
    expect(() => writer.add({ ...proven, stale: true })).toThrow();
    expect(() => writer.add({ ...proven, formula: false })).toThrow();
    expect(() => writer.add({ ...proven, derived: 'array' })).toThrow();
    expect(() =>
      writer.add({ ...proven, value: { kind: 'date', value: '2026-12-20T00:00:00Z' } })
    ).toThrow();
    expect(() => writer.add({ ...proven, value: { kind: 'none' } })).toThrow();
    // A generation-0 header over the same proven cell is refused.
    const zero = bytes.slice();
    new DataView(zero.buffer).setUint32(12, 0);
    expect(decodeViewPage(zero, { ...q, generation: 0 })).toBeUndefined();
  });

  test('a stale generation names the generation that the worker serves', () => {
    const q = { ...QUERY, writerToken: 1, generation: 7 };
    expect(decodeViewPage(encodeViewRefusal('stale-generation', 1, 0, 9, 1), q)).toEqual({
      ok: false,
      refusal: 'stale-generation',
      revision: 1,
      writerToken: 1,
      generation: 9,
    });
    // It never repeats the query's generation, nor names another revision.
    expect(decodeViewPage(encodeViewRefusal('stale-generation', 1, 0, 7, 1), q)).toBeUndefined();
    expect(decodeViewPage(encodeViewRefusal('stale-generation', 2, 0, 9, 1), q)).toBeUndefined();
    // A stale revision may name both; every other refusal repeats the query's generation.
    expect(decodeViewPage(encodeViewRefusal('stale-revision', 4, 0, 0), q)).toEqual({
      ok: false,
      refusal: 'stale-revision',
      revision: 4,
    });
    expect(decodeViewPage(encodeViewRefusal('unknown-sheet', 1, 0, 0), q)).toBeUndefined();
    expect(decodeViewPage(encodeViewRefusal('unknown-sheet', 1, 0, 7, 1), q)).toEqual({
      ok: false,
      refusal: 'unknown-sheet',
      revision: 1,
    });
  });

  test('a writer charges the exact size and stops at the bound', () => {
    const w = new PageWriter({ ...QUERY, maxCells: 4096 }, VIEW_PAGE_HEADER_BYTES + 20 + 20);
    expect(w.add(num(0, 0, 1))).toBe(true);
    expect(w.add(num(0, 1, 1))).toBe(true);
    expect(w.add(num(0, 2, 1))).toBe(false);
    expect(w.finish({ row: 0, col: 2 }).length).toBe(VIEW_PAGE_HEADER_BYTES + 2 * 20);
    const capped = new PageWriter({ ...QUERY, maxCells: 1 }, 4096);
    expect(capped.add(num(0, 0, 1))).toBe(true);
    expect(capped.add(num(0, 1, 1))).toBe(false);
  });

  test('a refusal page is typed and names only its own fields', () => {
    const stale = encodeViewRefusal('stale-revision', 3, 0);
    expect(decodeViewPage(stale, QUERY)).toEqual({
      ok: false,
      refusal: 'stale-revision',
      revision: 3,
    });
    // Only a stale revision may name another revision.
    expect(decodeViewPage(encodeViewRefusal('unknown-sheet', 3, 0), QUERY)).toBeUndefined();
    expect(decodeViewPage(encodeViewRefusal('no-workbook', 1, 1), QUERY)).toBeUndefined();
    expect(decodeViewPage(flip(stale, 5, 9), QUERY)).toBeUndefined();
  });
});
