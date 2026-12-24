/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// GROUPBY and PIVOTBY are local array producers. ECMA-376 Part 1,
// 18.17.2.4 and 18.17.2.7 define the argument and array boundaries.
// The extension examples are in writer-groups.test.ts. A single cell
// cannot publish the top left corner as the result of a whole table.
import { errorValue, toLogical, type Stop } from '../../../formula/formula-values';
import type { EvalContext, StackValue } from '../../evaluate';
import type { FunctionContext } from '../../functions';
import type { ParameterKind } from '../../range-reads';
import { single } from '../extra-text/args';
import { numberOf } from '../text/args';
import { gridOf, newBlock, arrayOf, notCalculated, type Grid } from '../rearrange/grid';
import { compact, materialize } from './source';
import { axis, blank, order } from './axis';
import { aggregate, type Callback } from './metric';
export { reduced } from './metric';

export function grouped(
  pivot: boolean,
  args: readonly (number | null)[],
  read: (at: number) => StackValue,
  ctx: EvalContext,
  kind: ParameterKind,
  callback: Callback
): StackValue {
  const name = pivot ? 'PIVOTBY' : 'GROUPBY';
  const fail = () => notCalculated(name);
  const invalid = () => errorValue('#VALUE!');
  if (kind !== 'many') return fail();
  const { counter } = ctx;
  const fc: FunctionContext = { counter, kind, values: (v, f) => ctx.references.values(v, f) };
  function field(index: number): Grid | Stop {
    const at = args[index];
    return at == null ? invalid() : gridOf(read(at), name);
  }
  function option(index: number, fallback: number): number | Stop {
    const at = args[index];
    if (at == null) return fallback;
    const n = numberOf(single(read(at), fc, name), counter);
    if (typeof n !== 'number') return n;
    return Number.isInteger(n) ? n : invalid();
  }
  const key = field(0);
  if (!('rows' in key)) return key;
  const other = pivot ? field(1) : undefined;
  if (other && !('rows' in other)) return other;
  const amounts = field(pivot ? 2 : 1);
  if (!('rows' in amounts)) return amounts;
  if (amounts.rows !== key.rows || (other && other.rows !== key.rows)) return invalid();
  if (other && amounts.cols !== 1) return fail();
  const maskAt = pivot ? 9 : 6;
  const filter = args[maskAt] != null ? field(maskAt) : undefined;
  if (filter && !('rows' in filter)) return filter;
  const records = compact(filter, key.rows, fc, name);
  if (!('index' in records)) return records;
  const { index, mask } = records;
  const row = materialize(key, index, fc, name);
  if (!('items' in row)) return row;
  const col = other && materialize(other, index, fc, name);
  if (col && !('items' in col)) return col;
  const data = materialize(amounts, index, fc, name);
  if (!('items' in data)) return data;
  const start = pivot ? 4 : 3;
  const headers = option(start, -1);
  if (typeof headers !== 'number') return headers;
  if (headers > 3 || (headers < 0 && args[start] != null)) return invalid();
  const multiple = row.cols > 1 || (col?.cols ?? 0) > 1;
  const hasLabels =
    headers < 0
      ? data.items[0]?.kind === 'string' && data.items[data.cols]?.kind === 'number'
      : headers === 1 || headers === 3;
  const show = headers < 0 ? hasLabels && multiple : headers === 3;
  if (headers === 2 || (col && show)) return fail();

  const rowDepth = option(start + 1, 1);
  if (typeof rowDepth !== 'number') return rowDepth;
  const rowSort = option(start + 2, 1);
  if (typeof rowSort !== 'number') return rowSort;
  const colDepth = pivot ? option(7, 1) : 0;
  if (typeof colDepth !== 'number') return colDepth;
  const colSort = pivot ? option(8, 1) : 1;
  if (typeof colSort !== 'number') return colSort;
  const relative = pivot ? option(10, 0) : 2;
  if (typeof relative !== 'number') return relative;
  const relationship = pivot ? 0 : option(7, 0);
  if (typeof relationship !== 'number') return relationship;
  if (relationship !== 0 && relationship !== 1) return invalid();
  if (callback.pair && (relative < 0 || relative > 2)) return fail();
  if (Math.abs(rowDepth) > row.cols || (col && Math.abs(colDepth) > col.cols)) return invalid();
  if (Math.abs(rowSort) > row.cols + data.cols || (col && Math.abs(colSort) > col.cols + data.cols))
    return invalid();
  // Automatic subtotals need a separate row for each level.
  if (
    (row.cols > 1 && relationship === 0 && args[start + 1] == null) ||
    (col && col.cols > 1 && args[7] == null)
  )
    return fail();
  const selected: number[] = [];
  for (let i = hasLabels ? 1 : 0; i < row.rows; i++) {
    counter.step();
    if (mask) {
      if (mask.blank[i]) continue;
      const include = toLogical(mask.items[i]!);
      if (typeof include !== 'boolean') return include;
      if (!include) continue;
    }
    selected.push(i);
  }
  if (!selected.length) return fail();
  const rows = axis(row, selected, counter);
  if (!('entries' in rows)) return rows;
  const cols = col ? axis(col, selected, counter) : undefined;
  if (cols && !('entries' in cols)) return cols;
  const head = col?.cols ?? Number(show);
  const height = rows.entries.length + head + Number(rowDepth !== 0);
  const width = row.cols + (cols ? cols.entries.length + Number(colDepth !== 0) : data.cols);
  if (height > 1048576 || width > 16384 || height * width > 100000) return fail();
  const value = aggregate(rows, cols, data, relative, callback, ctx, name);
  const lines = order(rows, row.cols, rowSort, rowDepth, relationship === 0, counter, (r, index) =>
    value(r, cols?.total, index)
  );
  if (!Array.isArray(lines)) return lines;
  const fields =
    col && cols
      ? order(cols, col.cols, colSort, colDepth, true, counter, (c, index) =>
          value(rows.total, c, index)
        )
      : undefined;
  if (fields && !Array.isArray(fields)) return fields;

  const result = newBlock(height, width, fc);
  result.items.fill(blank);
  if (fields) {
    fields.forEach((f, i) =>
      f.labels.forEach((v, k) => {
        result.items[k * width + row.cols + i] = v;
      })
    );
  } else if (show) {
    result.items.splice(
      0,
      width,
      ...row.items.slice(0, row.cols),
      ...data.items.slice(0, data.cols)
    );
  }
  for (const [i, r] of lines.entries()) {
    const base = (head + i) * width;
    r.labels.forEach((v, j) => {
      result.items[base + j] = v;
    });
    for (let j = 0; j < width - row.cols; j++) {
      const amount = value(r, fields?.[j], fields ? 0 : j);
      if (amount.kind === 'unsupported') return amount;
      result.items[base + row.cols + j] = amount;
    }
  }
  return arrayOf(result);
}
