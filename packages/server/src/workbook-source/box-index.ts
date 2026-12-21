/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// A bounded index of the ranges of one sheet that own cells: the ranges of array formulas and
// data tables (`x:f/@ref`, `ST_Ref`, ECMA-376 Part 1, 18.18.62) and the output ranges of pivot
// tables (`x:location/@ref`, `CT_Location`, 18.10.1.49). A check of one cell costs the ranges of
// its tile and the wide ranges, never every range of the sheet, and a check of an area costs at
// most the ranges of the sheet. A sheet holds at most `MAX_SHEET_BOXES` ranges; a caller refuses
// a sheet with more. Each range examined counts in `visits`, so a test can compare the work with
// the cells read.
import type { CellArea } from '../formula-engine/source';

/** The most owning ranges of one sheet that an index takes. */
export const MAX_SHEET_BOXES = 256;
/** The rows and the columns of one tile. */
export const TILE_SIZE = 8;
/** A range that covers more tiles than this is wide: every check reads it. */
export const MAX_BOX_TILES = 64;
/** An area that covers more tiles than this reads every range. */
export const MAX_AREA_TILES = 256;

const tileOf = (n: number) => Math.floor(n / TILE_SIZE);
// Columns have at most 2,048 tiles (16,384 / 8), so a row tile and a column tile make one key.
const tileKey = (rowTile: number, colTile: number) => rowTile * 2048 + colTile;
const tilesOf = (a: CellArea) =>
  (tileOf(a.bottom) - tileOf(a.top) + 1) * (tileOf(a.right) - tileOf(a.left) + 1);

const meets = (a: CellArea, b: CellArea) =>
  a.top <= b.bottom && b.top <= a.bottom && a.left <= b.right && b.left <= a.right;

/** An array formula or data table range, and the cell of its `x:f`. */
export interface Block extends CellArea {
  readonly row: number;
  readonly col: number;
}

/** The counter that an index charges. */
export interface BoxVisits {
  visits: number;
}

export interface BoxIndex<T extends CellArea> {
  readonly size: number;
  /** Keep immutable geometry but count reads in a separate snapshot. */
  countWith(counter: BoxVisits): BoxIndex<T>;
  /** The first range in index order that holds the cell and that `accept` takes. */
  at(row: number, col: number, accept?: (box: T) => boolean): T | undefined;
  /** The ranges that meet an area, each once, in index order. */
  meeting(area: CellArea): readonly T[];
}

/** An index of at most `MAX_SHEET_BOXES` ranges, or undefined for more. */
export function boxIndex<T extends CellArea>(
  boxes: readonly T[],
  counter: BoxVisits
): BoxIndex<T> | undefined {
  if (boxes.length > MAX_SHEET_BOXES) return undefined;
  const tiles = new Map<number, number[]>();
  const wide: number[] = [];
  boxes.forEach((box, i) => {
    if (tilesOf(box) > MAX_BOX_TILES) {
      wide.push(i);
      return;
    }
    for (let r = tileOf(box.top); r <= tileOf(box.bottom); r += 1)
      for (let c = tileOf(box.left); c <= tileOf(box.right); c += 1) {
        const key = tileKey(r, c);
        let list = tiles.get(key);
        if (!list) tiles.set(key, (list = []));
        list.push(i);
      }
  });
  const holds = (box: T, row: number, col: number) =>
    row >= box.top && row <= box.bottom && col >= box.left && col <= box.right;
  return countWith(counter);
  function countWith(counter: BoxVisits): BoxIndex<T> {
    return {
      countWith,
      size: boxes.length,
      at(row, col, accept) {
        let found: number | undefined;
        const check = (i: number) => {
          counter.visits += 1;
          const box = boxes[i]!;
          if (
            holds(box, row, col) &&
            (!accept || accept(box)) &&
            (found === undefined || i < found)
          )
            found = i;
        };
        for (const i of tiles.get(tileKey(tileOf(row), tileOf(col))) ?? []) check(i);
        for (const i of wide) check(i);
        return found === undefined ? undefined : boxes[found];
      },
      meeting(area) {
        const picked = new Set<number>();
        const take = (i: number) => {
          counter.visits += 1;
          if (meets(boxes[i]!, area)) picked.add(i);
        };
        // The lists of the tiles, when they hold fewer ranges than the sheet; otherwise every range.
        const lists: number[][] = [];
        let listed = wide.length;
        if (tilesOf(area) <= MAX_AREA_TILES)
          for (let r = tileOf(area.top); r <= tileOf(area.bottom) && listed < boxes.length; r += 1)
            for (let c = tileOf(area.left); c <= tileOf(area.right); c += 1) {
              const list = tiles.get(tileKey(r, c));
              if (list) (lists.push(list), (listed += list.length));
            }
        if (tilesOf(area) > MAX_AREA_TILES || listed >= boxes.length)
          for (let i = 0; i < boxes.length; i += 1) take(i);
        else {
          for (const list of lists) for (const i of list) take(i);
          for (const i of wide) take(i);
        }
        return [...picked].sort((a, b) => a - b).map((i) => boxes[i]!);
      },
    };
  }
}
