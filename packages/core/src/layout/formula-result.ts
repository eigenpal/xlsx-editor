// The file keeps the authored x:f (CT_CellFormula) and cached x:v
// (ST_Xstring), ECMA-376 Part 1, 18.3.1.40 and 18.3.1.96. A connected
// result changes the value used for display only.
import type { CellValue, ResolvedValue } from '../cascade/index.ts';

/** The rows, 0-based and inclusive, whose cells a set of results can hold. */
export interface ResultRows {
  readonly top: number;
  readonly bottom: number;
}

/**
 * Null withholds a stale result. Undefined leaves an authored literal alone.
 *
 * A reader can also name the rows that its results cover (`rows`) and an object for its set of
 * results (`view`): the same results give the same object, and other results another one. With
 * both, layout sets the automatic height of each of those rows from the results of its wrapped
 * cells (`row-results.ts`). Without them, the row heights come from the stored values.
 */
export type FormulaResultReader = ((
  row: number,
  col: number,
  formula: boolean
) => CellValue | null | undefined) & {
  readonly rows?: ResultRows;
  readonly view?: object;
};

/** Apply the result before number formatting, rule checks and text fitting. */
export function shownFormula(
  stored: ResolvedValue,
  read: FormulaResultReader | undefined,
  row: number,
  col: number
): ResolvedValue {
  if (!read) return stored;
  const value = read(row, col, stored.formula);
  if (value === undefined) return stored;
  return value === null
    ? { formula: true, stale: true, value: { kind: 'empty' } }
    : { formula: true, stale: false, value };
}
