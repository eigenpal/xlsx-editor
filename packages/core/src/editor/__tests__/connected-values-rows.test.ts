// The rows and the view object of the result reader of a connected editor (`connected-values.ts`).
// Layout fits the automatic height of those rows to their wrapped results
// (`layout/row-results.ts`). A route test double publishes small synthetic views; no host, no
// window and no chrome.

import { describe, expect, test } from 'bun:test';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { readXlsx } from '../../store/package/package.ts';
import { workbookIndex } from '../../store/workbook/workbook-index.ts';
import { connectedValues } from '../connected-values.ts';
import type { ConnectedCellResults } from '../connected-editor.ts';
import type { EditRoute } from '../editing-host.ts';
import type { ConnectionCell } from '../connection/types.ts';

const read = readXlsx(
  buildXlsx({
    sheets: [{ name: 'Items', rows: row(1, [c('A1', 1, { f: 'B1' })]) }],
  })
);
if (!read.ok) throw new Error(JSON.stringify(read.error));
const pkg = read.pkg;
const entry = workbookIndex(pkg)!.sheets[0]!;

interface Published {
  sheet?: string;
  revision?: number;
  runId?: number;
  range?: ConnectedCellResults['range'];
  current?: boolean;
  cells?: readonly ConnectionCell[];
}

/** A route that publishes `state.view`, or waits for a receipt. */
function route(state: { view: Published; waiting?: boolean }): EditRoute {
  const results = (): ConnectedCellResults => {
    const v = state.view;
    const sheet = v.sheet ?? 'Items';
    return {
      identity: v,
      sheet,
      range: v.range ?? { top: 0, left: 0, bottom: 9, right: 4 },
      revision: v.revision ?? 2,
      runId: v.runId ?? 1,
      state: 'current',
      current: v.current ?? true,
      complete: true,
      unresolved: false,
      cell: (s, r, col) =>
        s === sheet ? (v.cells ?? []).find((x) => x.row === r && x.col === col) : undefined,
    };
  };
  return {
    waiting: () => !!state.waiting,
    useStoredValues: () => false,
    results,
  } as unknown as EditRoute;
}

const A1: ConnectionCell = { row: 0, col: 0, text: 'long', valueKind: 'string', state: 'current' };

describe('a current view names its rows and keeps one view object for the same results', () => {
  test('rows of the range, and the same object for the same run', () => {
    const state = { view: { cells: [A1] } as Published };
    const r = route(state);
    const first = connectedValues(r, { pkg }, entry)!;
    expect(first(0, 0, true)).toEqual({ kind: 'string', text: 'long' });
    expect(first.rows).toEqual({ top: 0, bottom: 9 });
    const second = connectedValues(r, { pkg }, entry)!;
    expect(second).not.toBe(first);
    expect(second.view).toBe(first.view);
  });

  test('a new publication can reuse all numbers after reconnect without reusing heights', () => {
    const state = { view: { cells: [A1] } as Published };
    const r = route(state);
    const before = connectedValues(r, { pkg }, entry)!;
    state.view = { cells: [{ ...A1, text: 'a different line\nwith a break' }] };
    const after = connectedValues(r, { pkg }, entry)!;
    expect(after.view).not.toBe(before.view);
    expect(after(0, 0, true)).toEqual({ kind: 'string', text: 'a different line\nwith a break' });
  });

  test('another run, revision or range gives another object', () => {
    const state = { view: { cells: [A1] } as Published };
    const r = route(state);
    const seen = new Set<object>([connectedValues(r, { pkg }, entry)!.view!]);
    for (const view of [
      { cells: [A1], runId: 2 },
      { cells: [A1], runId: 2, revision: 3 },
      { cells: [A1], runId: 2, revision: 3, range: { top: 0, left: 0, bottom: 20, right: 4 } },
    ]) {
      state.view = view;
      const next = connectedValues(r, { pkg }, entry)!.view!;
      expect(seen.has(next)).toBe(false);
      seen.add(next);
    }
  });

  test('each route keeps its own object', () => {
    const a = connectedValues(route({ view: { cells: [A1] } }), { pkg }, entry)!;
    const b = connectedValues(route({ view: { cells: [A1] } }), { pkg }, entry)!;
    expect(a.view).not.toBe(b.view);
  });
});

describe('no rows where no current result is shown', () => {
  test('a pending input, a view that is not current, and a view of another sheet', () => {
    const pending = connectedValues(
      route({ view: { cells: [A1] }, waiting: true }),
      { pkg },
      entry
    )!;
    expect(pending(0, 0, true)).toBeNull();
    expect(pending.rows).toBeUndefined();
    expect(pending.view).toBeUndefined();
    for (const view of [
      { cells: [A1], current: false },
      { cells: [A1], sheet: 'Other' },
    ]) {
      const reader = connectedValues(route({ view }), { pkg }, entry)!;
      expect(reader.rows).toBeUndefined();
      expect(reader.view).toBeUndefined();
    }
  });
});
