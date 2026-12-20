// A synthetic, lazy cell source for the formula engine bench (design D6 of the change
// `workbook-formulas`, task 7.1). One worksheet of rectangular blocks. A block gives each of its
// cells from its row and column when the engine asks, so a source of 10,000,000 value cells
// holds no cell in memory. The engine never sees a file: no parse, no zip, no external input.
//
// The source follows the contract of `CellSource` (`packages/server/src/formula-engine/source.ts`):
// `cells` gives the existing cells of an area in sheet order (row, then column) and never
// iterates the grid, and `formulas` gives each formula cell in sheet order. Blocks do not
// overlap, so each cell has one owner.
//
// A block of a fixed text (`text`) or of fixed texts for each row (`texts`) makes its cells once,
// when the source is made: a read of such a cell returns the same object, and builds no string,
// so a timed pass measures the engine only. A `formula` function makes the cell on each read;
// only tests and changed sources use it.
import { sheetNameKey } from '@xlsx-editor.dev/core/store';
import type { CalculatedValue } from '../../../packages/server/src/formula/formula-values.ts';
import type {
  CellArea,
  CellSource,
  FormulaCell,
  SheetLookup,
  SourceCell,
} from '../../../packages/server/src/formula-engine/source.ts';

/** The one sheet of a synthetic source. Its id is also its name. */
export const SHEET = 'S';

/** A rectangle of cells, 0-based, that gives each cell from its position. */
export interface Block {
  readonly top: number;
  readonly left: number;
  readonly rows: number;
  readonly cols: number;
  /** The formula text without `=`, made on each read. For tests and changed sources. */
  readonly formula?: (row: number, col: number) => string;
  /** One fixed formula text without `=` for every cell, made once. */
  readonly text?: string;
  /** One fixed formula text without `=` for each row of a block of one column, made once. */
  readonly texts?: readonly string[];
  /** The value of each cell of a value block: one value, so a block costs no memory per cell. */
  readonly value?: CalculatedValue;
}

/** A block and the read of its cells. */
interface Part {
  readonly block: Block;
  readonly at: (row: number, col: number) => SourceCell;
}

const formulaCell = (text: string): SourceCell =>
  Object.freeze({ kind: 'formula', text, type: 'normal', stored: null });

/** The read of the cells of a block. Fixed texts make their cells here, once. */
function partOf(block: Block): Part {
  const kinds = [block.formula, block.text, block.texts, block.value].filter(
    (k) => k !== undefined
  ).length;
  if (!(block.rows >= 1 && block.cols >= 1) || kinds !== 1)
    throw new Error('a block has at least one cell, and a formula or a value');
  if (block.value !== undefined) {
    const value = block.value;
    return { block, at: () => value };
  }
  if (block.text !== undefined) {
    const cell = formulaCell(block.text);
    return { block, at: () => cell };
  }
  if (block.texts !== undefined) {
    if (block.cols !== 1 || block.texts.length !== block.rows)
      throw new Error('fixed texts need one column and one text for each row');
    const cells = block.texts.map(formulaCell);
    return { block, at: (row) => cells[row - block.top]! };
  }
  const formula = block.formula!;
  return {
    block,
    at: (row, col) => ({ kind: 'formula', text: formula(row, col), type: 'normal', stored: null }),
  };
}

/** Whether a block holds formulas. */
export const isFormulaBlock = (b: Block): boolean => b.value === undefined;

/** The formula text of a cell of a formula block. */
export function blockText(b: Block, row: number, col: number): string {
  if (b.text !== undefined) return b.text;
  if (b.texts !== undefined) return b.texts[row - b.top]!;
  if (b.formula !== undefined) return b.formula(row, col);
  throw new Error('a value block has no formula text');
}

const EMPTY: SourceCell = { kind: 'empty' };

/** Whether two blocks share a cell. */
const overlaps = (a: Block, b: Block): boolean =>
  a.top < b.top + b.rows &&
  b.top < a.top + a.rows &&
  a.left < b.left + b.cols &&
  b.left < a.left + a.cols;

/** A lazy source of one sheet, `S`, made of `blocks`. */
export function syntheticSource(blocks: readonly Block[]): CellSource {
  const parts = blocks.map(partOf);
  for (const block of blocks)
    for (const other of blocks)
      if (other !== block && overlaps(block, other)) throw new Error('blocks overlap');
  const byLeft = [...parts].sort((a, b) => a.block.left - b.block.left);
  const owner = (row: number, col: number): Part | undefined =>
    parts.find(
      ({ block: b }) =>
        row >= b.top && row < b.top + b.rows && col >= b.left && col < b.left + b.cols
    );

  /** The cells of `area` that `only` holds (all blocks when absent), in sheet order. */
  function* walk(area: CellArea, only?: (b: Block) => boolean) {
    const chosen = byLeft.filter((p) => !only || only(p.block));
    if (chosen.length === 0) return;
    const top = Math.max(area.top, Math.min(...chosen.map((p) => p.block.top)));
    const bottom = Math.min(
      area.bottom,
      Math.max(...chosen.map((p) => p.block.top + p.block.rows - 1))
    );
    for (let row = top; row <= bottom; row += 1)
      for (const part of chosen) {
        const block = part.block;
        if (row < block.top || row >= block.top + block.rows) continue;
        const left = Math.max(area.left, block.left);
        const right = Math.min(area.right, block.left + block.cols - 1);
        for (let col = left; col <= right; col += 1) yield { part, row, col };
      }
  }

  return {
    sheet(key: string): SheetLookup {
      return key === sheetNameKey(SHEET) ? { id: SHEET } : undefined;
    },
    cell(sheet, row, col) {
      if (sheet !== SHEET) return EMPTY;
      const part = owner(row, col);
      return part ? part.at(row, col) : EMPTY;
    },
    *cells(sheet, area) {
      if (sheet !== SHEET) return;
      for (const { part, row, col } of walk(area))
        yield {
          row,
          col,
          // The read waits until the caller reads `input`, so the caller counts a step first.
          get input() {
            return part.at(row, col);
          },
        };
    },
    name() {
      return undefined;
    },
    *formulas(): Iterable<FormulaCell> {
      const all = {
        top: 0,
        left: 0,
        bottom: Number.MAX_SAFE_INTEGER,
        right: Number.MAX_SAFE_INTEGER,
      };
      for (const { row, col } of walk(all, isFormulaBlock))
        yield { sheet: SHEET, row, col, available: true };
    },
  };
}

/** The A1 column letters of a 0-based column. */
export function columnName(col: number): string {
  let name = '';
  for (let c = col + 1; c > 0; c = Math.floor((c - 1) / 26))
    name = String.fromCharCode(65 + ((c - 1) % 26)) + name;
  return name;
}

/** The A1 text of a 0-based cell. */
export const cellName = (row: number, col: number): string => `${columnName(col)}${row + 1}`;
