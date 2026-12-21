/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Bounded pages of stored values (server task 2.2): the stored `x:v` (ECMA-376 Part 1,
// 18.3.1.96) as an imported value, the stale state of the file flags (18.2.2, 18.3.1.79), exact
// cursors, the cell and byte bounds, visits of existing cells only, and the refusals.
import { describe, expect, test } from 'bun:test';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { proofLayer } from '../proven-source';
import {
  CELL_BYTES,
  MIN_PAGE_BYTES,
  PAGE_HEADER_BYTES,
  READ_MAX_BYTES,
  READ_MAX_CELLS,
  READ_MAX_VALUE_BYTES,
  readStoredPage,
  type ReadCell,
  type ReadPage,
  type ReadRequest,
} from '../read-pages';
import type { WorkbookSnapshot } from '../snapshot';
import { gridBook, open, quantityBook } from './fixtures';

function page(s: WorkbookSnapshot, request: Partial<ReadRequest>, proof = null as never): ReadPage {
  const r = readStoredPage(s, proof, {
    revision: s.revision,
    generation: 0,
    sheet: 0,
    r0: 0,
    c0: 0,
    r1: 99,
    c1: 99,
    ...request,
  });
  if (!r.ok) throw new Error(r.refusal);
  return r.page;
}

const at = (cell: ReadCell) => `${cell.row}:${cell.col}`;

/** Read every page of a request, and the cells in order. */
function readAll(s: WorkbookSnapshot, request: Partial<ReadRequest>) {
  const cells: ReadCell[] = [];
  let next: ReadPage['next'] = null;
  let pages = 0;
  do {
    const p = page(s, { ...request, ...(next ? { after: next } : {}) });
    cells.push(...p.cells);
    next = p.next;
    pages += 1;
    expect(p.complete).toBe(next === null);
  } while (next && pages < 1000);
  return { cells, pages };
}

describe('stored values', () => {
  test('imported caches, a formula with no cache, and other kinds, in sheet order', () => {
    const { snapshot } = open(quantityBook());
    expect(page(snapshot, {}).cells).toEqual([
      {
        row: 0,
        col: 0,
        value: { kind: 'number', value: 2 },
        formula: false,
        origin: 'stored',
        stale: false,
        derived: null,
      },
      {
        row: 0,
        col: 1,
        value: { kind: 'number', value: 999 },
        formula: true,
        origin: 'stored',
        stale: false,
        derived: null,
      },
      {
        row: 0,
        col: 2,
        value: { kind: 'number', value: 1000 },
        formula: true,
        origin: 'stored',
        stale: false,
        derived: null,
      },
      {
        row: 0,
        col: 3,
        value: { kind: 'none' },
        formula: true,
        origin: 'stored',
        stale: true,
        derived: null,
      },
    ]);
    expect(page(snapshot, { sheet: 1 }).cells.map((cell) => cell.value)).toEqual([
      { kind: 'string', value: 'text' },
      { kind: 'boolean', value: true },
      { kind: 'error', value: '#N/A' },
      { kind: 'date', value: '2024-01-02T00:00:00' },
      { kind: 'number', value: 1.5 },
    ]);
  });

  test('a flag marks the stored formula results stale; values stay as stored', () => {
    const { snapshot } = open(quantityBook('calcId="191029" fullCalcOnLoad="1"'));
    const cells = page(snapshot, {}).cells;
    expect(cells.map((cell) => [cell.value, cell.origin, cell.stale])).toEqual([
      [{ kind: 'number', value: 2 }, 'stored', false],
      [{ kind: 'number', value: 999 }, 'stored', true],
      [{ kind: 'number', value: 1000 }, 'stored', true],
      [{ kind: 'none' }, 'stored', true],
    ]);
  });

  test('a proof of the same snapshot gives a proven value; a flag never does', () => {
    const { snapshot } = open(quantityBook('calcId="191029" fullCalcOnLoad="0" calcCompleted="1"'));
    const made = proofLayer(snapshot, 3, [
      { sheet: 'Calc', row: 0, col: 1, value: { kind: 'number', value: 4 } },
    ]);
    if (!made.ok) throw new Error(made.refusal);
    const p = page(snapshot, { generation: 3 }, made.layer as never);
    expect(p.generation).toBe(3);
    expect(p.cells.map((cell) => [at(cell), cell.value, cell.origin, cell.stale])).toEqual([
      ['0:0', { kind: 'number', value: 2 }, 'stored', false],
      ['0:1', { kind: 'number', value: 4 }, 'proven', false],
      ['0:2', { kind: 'number', value: 1000 }, 'stored', false],
      ['0:3', { kind: 'none' }, 'stored', true],
    ]);
  });

  test('a text longer than the value bound is too-large, never cut', () => {
    const long = 'x'.repeat(READ_MAX_VALUE_BYTES + 1);
    const { snapshot } = open(
      buildXlsx({ sheets: [{ name: 'S', rows: row(1, [c('A1', long, { t: 'str' })]) }] })
    );
    expect(page(snapshot, {}).cells[0]!.value).toEqual({
      kind: 'too-large',
      codeUnits: READ_MAX_VALUE_BYTES + 1,
    });
  });
});

describe('pages and cursors', () => {
  test('pages of any size give the cells of one read, in order, once each', () => {
    const { snapshot } = open(gridBook(40));
    const request = { r0: 2, c0: 1, r1: 30, c1: 4 };
    const whole = page(snapshot, request);
    expect(whole.complete).toBe(true);
    // Columns C and E of rows 3 to 31: never A, never a column past E.
    expect(whole.cells.length).toBe(29 * 2);
    for (const maxCells of [1, 2, 3, 7, 58]) {
      const { cells, pages } = readAll(snapshot, { ...request, maxCells });
      expect(cells.map(at)).toEqual(whole.cells.map(at));
      // The last page ends at the end of the area, so it is complete with no empty page.
      expect(pages).toBe(Math.ceil(58 / maxCells));
    }
  });

  test('the byte bound cuts a page before the cell that does not fit', () => {
    const { snapshot } = open(gridBook(10));
    const p = page(snapshot, { maxBytes: PAGE_HEADER_BYTES + 3 * CELL_BYTES });
    expect(p.cells.length).toBe(3);
    expect(p.work.bytes).toBe(PAGE_HEADER_BYTES + 3 * CELL_BYTES);
    expect(p.next).toMatchObject({ row: 1, col: 0 });
    const rest = readAll(snapshot, { maxBytes: PAGE_HEADER_BYTES + 3 * CELL_BYTES });
    expect(rest.cells.length).toBe(30);
  });

  test('a bound below one cell is refused, also for an empty area', () => {
    const { snapshot } = open(gridBook(1));
    const request = (maxBytes: number, r0 = 0) =>
      readStoredPage(snapshot, null, {
        revision: snapshot.revision,
        generation: 0,
        sheet: 0,
        r0,
        c0: 0,
        r1: r0,
        c1: 0,
        maxBytes,
      });
    for (const r0 of [0, 5]) {
      expect(request(1, r0)).toEqual({ ok: false, refusal: 'bad-limit' });
      expect(request(PAGE_HEADER_BYTES + CELL_BYTES - 1, r0)).toEqual({
        ok: false,
        refusal: 'bad-limit',
      });
    }
    // The smallest bound holds one cell, and an empty page is within it.
    const one = request(MIN_PAGE_BYTES);
    expect(one.ok && one.page.cells.length).toBe(1);
    const empty = request(MIN_PAGE_BYTES, 5);
    expect(empty.ok && empty.page.work.bytes).toBe(PAGE_HEADER_BYTES);
  });

  test('a text cell larger than the page bound is refused, not skipped', () => {
    const { snapshot } = open(
      buildXlsx({ sheets: [{ name: 'S', rows: row(1, [c('A1', 'abc', { t: 'str' })]) }] })
    );
    expect(
      readStoredPage(snapshot, null, {
        revision: snapshot.revision,
        generation: 0,
        sheet: 0,
        r0: 0,
        c0: 0,
        r1: 0,
        c1: 0,
        maxBytes: MIN_PAGE_BYTES + 2,
      })
    ).toEqual({ ok: false, refusal: 'page-too-small' });
  });

  test('a read visits existing cells only, never the grid', () => {
    const { snapshot } = open(gridBook(50));
    // A full column: 50 cells of column C, a search for each row's start and end.
    const p = page(snapshot, { r0: 0, c0: 2, r1: 1048575, c1: 2 });
    expect(p.cells.length).toBe(50);
    expect(p.work.keysVisited).toBeLessThanOrEqual(50 * 3 + 1);
    // A column with no cell: one visit for each row, none for empty positions.
    const empty = page(snapshot, { r0: 0, c0: 1, r1: 1048575, c1: 1 });
    expect(empty.cells).toEqual([]);
    expect(empty.work.keysVisited).toBeLessThanOrEqual(50 * 2 + 1);
  });

  test('the limits of a request are bounded', () => {
    expect(READ_MAX_BYTES).toBe(256 * 1024);
    const { snapshot } = open(gridBook(1));
    const base = {
      revision: snapshot.revision,
      generation: 0,
      sheet: 0,
      r0: 0,
      c0: 0,
      r1: 0,
      c1: 0,
    };
    for (const limit of [
      { maxCells: 0 },
      { maxCells: READ_MAX_CELLS + 1 },
      { maxBytes: READ_MAX_BYTES + 1 },
      { maxCells: 1.5 },
    ])
      expect(readStoredPage(snapshot, null, { ...base, ...limit })).toEqual({
        ok: false,
        refusal: 'bad-limit',
      });
  });
});

describe('refusals', () => {
  const { snapshot } = open(gridBook(5));
  const base: ReadRequest = {
    revision: snapshot.revision,
    generation: 0,
    sheet: 0,
    r0: 0,
    c0: 0,
    r1: 4,
    c1: 4,
  };
  const refusal = (request: ReadRequest) => {
    const r = readStoredPage(snapshot, null, request);
    return r.ok ? 'ok' : r.refusal;
  };

  test('revision, generation, sheet, and area', () => {
    expect(refusal({ ...base, revision: snapshot.revision + 1 })).toBe('stale-revision');
    expect(refusal({ ...base, generation: 1 })).toBe('stale-generation');
    expect(refusal({ ...base, sheet: 1 })).toBe('unknown-sheet');
    expect(refusal({ ...base, sheet: -1 })).toBe('unknown-sheet');
    expect(refusal({ ...base, r0: 3, r1: 2 })).toBe('bad-area');
    expect(refusal({ ...base, c1: 16384 })).toBe('bad-area');
    expect(refusal({ ...base, r0: Number.NaN })).toBe('bad-area');
  });

  test('a cursor of another read, or outside its area, is refused', () => {
    const first = page(snapshot, { ...base, maxCells: 2 });
    const next = first.next!;
    expect(refusal({ ...base, after: next })).toBe('ok');
    expect(refusal({ ...base, r1: 3, after: next })).toBe('cursor-mismatch');
    expect(refusal({ ...base, after: { ...next, revision: next.revision + 1 } })).toBe(
      'cursor-mismatch'
    );
    expect(refusal({ ...base, after: { ...next, row: 5 } })).toBe('cursor-mismatch');
    expect(refusal({ ...base, after: { ...next, col: -1 } })).toBe('cursor-mismatch');
  });
});
