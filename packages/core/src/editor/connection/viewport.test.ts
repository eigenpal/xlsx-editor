import { test, expect } from 'bun:test';
import { viewportRange, ViewportFollower } from './viewport.ts';
import { MAX_VIEW_CELLS } from './views.ts';

const axis = (...indices: number[]) => indices.map((index) => ({ index }));
const far = [{ rows: axis(10000), columns: axis(7) }] as const;

test('a skipped paint can request its view again', async () => {
  let sent = 0,
    ready = false;
  const follow = new ViewportFollower(() => {
    sent++;
    return ready;
  });
  follow.paint('Items', far);
  follow.paint('Items', far);
  await Promise.resolve();
  expect(sent).toBe(1);
  ready = true;
  follow.paint('Items', far);
  await Promise.resolve();
  follow.paint('Items', far);
  await Promise.resolve();
  expect(sent).toBe(2);
});

test('one task requests only the latest visible pane', async () => {
  const seen: string[] = [];
  const follow = new ViewportFollower((sheet) => {
    seen.push(sheet);
    return true;
  });
  follow.paint('Items', far);
  follow.paint('Other', far);
  expect(seen).toEqual([]);
  await Promise.resolve();
  expect(seen).toEqual(['Other']);
});

test('a bounded view always includes the visible active cell across hidden intervals and frozen panes', () => {
  const first = { rows: axis(0, 1, 160, 801, 1048575), columns: axis(0, 1, 1024, 16383) };
  const second = { rows: axis(6400, 6401), columns: axis(5, 6) };
  for (const panes of [[first], [first, second], [second, first]]) {
    let prev: NonNullable<ReturnType<typeof viewportRange>> | undefined;
    for (const pane of panes)
      for (const { index: row } of pane.rows)
        for (const { index: col } of pane.columns) {
          const r = viewportRange(panes, prev, { row, col })!;
          expect(r.top <= row && r.left <= col && r.bottom >= row && r.right >= col).toBe(true);
          expect((r.bottom - r.top + 1) * (r.right - r.left + 1)).toBeLessThanOrEqual(
            MAX_VIEW_CELLS
          );
          prev = r;
        }
  }
});
test('a single row or column can use the full budget; empty panes cause no request', () => {
  expect(viewportRange([])).toBeNull();
  const r = viewportRange([{ columns: axis(1), rows: axis(0, 1048575) }], undefined, {
    row: 1048575,
    col: 1,
  })!;
  expect(r.bottom - r.top + 1).toBe(MAX_VIEW_CELLS);
  expect(r.bottom).toBe(1048575);
});
