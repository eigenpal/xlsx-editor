/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// A test double of the `CellSource` of design D1: small sheets of cells in memory, defined names
// by scope, and table names. It keeps the contract of `source.ts`: sheet and name keys by
// `sheetNameKey`, `cells` lazily in sheet order over the existing cells only, and `formulas` in
// sheet order. It also counts the calls that a test checks.
import { formatCellRef, parseCellRef, sheetNameKey } from '@xlsx-editor.dev/core/store';
import type { CalculatedValue, FormulaError } from '../../formula/formula-values';
import type { CellArea, CellSource, FormulaType, NameInput, SheetId, SourceCell } from '../source';

/**
 * A cell as a test writes it: a number, a text, a logical, an error, a formula (`=text`, with an
 * optional stored value), or `unknown`.
 */
export type MemoryCell =
  | number
  | string
  | boolean
  | { readonly error: FormulaError }
  | {
      readonly f: string;
      readonly stored?: CalculatedValue | null;
      readonly type?: FormulaType;
    }
  | 'unknown';

export interface MemorySheet {
  readonly name: string;
  readonly cells: Readonly<Record<string, MemoryCell>>;
  /** False for a sheet that the source cannot give. */
  readonly available?: boolean;
}

export interface MemoryName {
  readonly name: string;
  readonly text: string;
  /** The sheet of the scope, or none for the workbook scope. */
  readonly scope?: string;
}

/** The calls to a memory source. */
export interface SourceCalls {
  cell: number;
  cells: number;
  positions: number;
  name: number;
  sheet: number;
  formulas: number;
}

export interface MemorySource extends CellSource {
  readonly calls: SourceCalls;
  /** A copy with other cells of one sheet: a change for an incremental run. */
  with(sheet: string, cells: Readonly<Record<string, MemoryCell>>): MemorySource;
}

/** A cell as the source gives it. */
function sourceCell(cell: MemoryCell): SourceCell {
  if (cell === 'unknown') return { kind: 'unknown' };
  if (typeof cell === 'number') return { kind: 'number', value: cell };
  if (typeof cell === 'string') return { kind: 'string', text: cell };
  if (typeof cell === 'boolean') return { kind: 'boolean', value: cell };
  if ('error' in cell) return { kind: 'error', code: cell.error };
  return {
    kind: 'formula',
    text: cell.f,
    type: cell.type ?? 'normal',
    stored: cell.stored ?? null,
  };
}

const COLUMNS = 16384;

/** A memory source over sheets, names, and table names. */
export function memorySource(
  sheets: readonly MemorySheet[],
  names: readonly MemoryName[] = [],
  tables: readonly string[] = []
): MemorySource {
  const calls: SourceCalls = { cell: 0, cells: 0, positions: 0, name: 0, sheet: 0, formulas: 0 };
  const ids = new Map<string, SheetId>();
  const data = new Map<
    SheetId,
    { available: boolean; cells: Map<number, SourceCell>; keys: number[] }
  >();
  for (const sheet of sheets) {
    const key = sheetNameKey(sheet.name);
    if (ids.has(key)) throw new Error(`two sheets of key ${key}`);
    ids.set(key, sheet.name);
    const cells = new Map<number, SourceCell>();
    for (const [ref, cell] of Object.entries(sheet.cells)) {
      const at = parseCellRef(ref);
      if (!at) throw new Error(`cell ${ref}`);
      cells.set(at.row * COLUMNS + at.col, sourceCell(cell));
    }
    const keys = [...cells.keys()].sort((a, b) => a - b);
    data.set(sheet.name, { available: sheet.available !== false, cells, keys });
  }
  const scoped = new Map<string, NameInput>();
  const add = (key: string, input: NameInput) =>
    scoped.set(key, scoped.has(key) ? { kind: 'ambiguous' } : input);
  for (const n of names)
    add(`${n.scope ?? ''}\u0000${sheetNameKey(n.name)}`, { kind: 'defined', text: n.text });
  for (const t of tables) add(`\u0000${sheetNameKey(t)}`, { kind: 'table' });

  const source: MemorySource = {
    calls,
    sheet(key) {
      calls.sheet += 1;
      const id = ids.get(key);
      if (id === undefined) return undefined;
      return data.get(id)!.available ? { id } : { unavailable: true };
    },
    cell(sheet, row, col) {
      calls.cell += 1;
      return data.get(sheet)?.cells.get(row * COLUMNS + col) ?? { kind: 'empty' };
    },
    *cells(sheet, area: CellArea) {
      calls.cells += 1;
      const found = data.get(sheet);
      if (!found) return;
      for (const key of found.keys) {
        const row = Math.floor(key / COLUMNS);
        const col = key % COLUMNS;
        if (row < area.top || row > area.bottom || col < area.left || col > area.right) continue;
        calls.positions += 1;
        yield { row, col, input: found.cells.get(key)! };
      }
    },
    name(key, scope) {
      calls.name += 1;
      return scoped.get(`${scope ?? ''}\u0000${key}`);
    },
    *formulas() {
      calls.formulas += 1;
      for (const [sheet, found] of data)
        for (const key of found.keys) {
          if (found.cells.get(key)!.kind !== 'formula') continue;
          yield {
            sheet,
            row: Math.floor(key / COLUMNS),
            col: key % COLUMNS,
            available: found.available,
          };
        }
    },
    with(sheet, cells) {
      return memorySource(
        sheets.map((s) => (s.name === sheet ? { ...s, cells } : s)),
        names,
        tables
      );
    },
  };
  return source;
}

/** The A1 text of a cell on its sheet, such as `S!B1`. */
export const at = (sheet: SheetId, row: number, col: number): string =>
  `${sheet}!${formatCellRef({ row, col })}`;
