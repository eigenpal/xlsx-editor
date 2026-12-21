import { afterEach, expect, test } from 'bun:test';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { connectEditor, type ClientMessage, type XlsxEditorInstance } from '../index.ts';
import type { SheetLayout } from '../../layout/index.ts';
import { GEN, ManualScheduler, opened, page } from '../connection/__tests__/harness.ts';
import { mountConnected } from './connected-mount.ts';
import { flushEditor } from './flush-editor.ts';

const viewers: XlsxEditorInstance[] = [];
afterEach(() => {
  for (const viewer of viewers.splice(0)) viewer.destroy();
});

const text = 'A long text that wraps inside its cell';
const far = { row: 9999, col: 7 };

async function wrapped(count: number, frozen = false) {
  const offset = Number(frozen);
  const items = Array.from({ length: count }, (_, i) => {
    const n = i + 1 + offset;
    return row(n, [
      '<c r="A' + n + '" s="1" t="str"><f>B' + n + '</f><v>x</v></c>',
      c('B' + n, text),
    ]);
  });
  const book = buildXlsx({
    sheets: [
      {
        name: 'Items',
        rows: items.join('') + row(10000, [c('H10000', 8, { f: 'B9999+8' })]),
        ...(frozen
          ? {
              viewChildren:
                '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>',
            }
          : {}),
      },
    ],
    styles: {
      cellXfs: [
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment wrapText="1"/></xf>',
      ],
    },
  });
  const { viewer, win, scroller } = await mountConnected(viewers, book);
  const requests: Extract<ClientMessage, { kind: 'view' }>[] = [];
  const connection = connectEditor(viewer, {
    transport: {
      send(m) {
        if (m.kind === 'view') requests.push(m);
      },
    },
    followViewport: true,
    scheduler: new ManualScheduler(),
  });
  if (!connection.ok) throw new Error(connection.code);
  const conn = connection.connection;
  const paint = async () => {
    for (let i = 0; i < 3; i++) {
      flushEditor(viewer);
      await Promise.resolve();
    }
  };
  conn.receive(opened(1));
  await paint();
  const view = () => requests.at(-1)!;
  const rows = () =>
    (viewer as unknown as { layout: SheetLayout }).layout.panes.flatMap((p) =>
      p.rows.map((r) => r.index)
    );
  const calculate = async (beforeResults?: () => Promise<void>) => {
    expect(conn.calculate().ok).toBe(true);
    conn.receive({ kind: 'calculation', generation: GEN, revision: 1, runId: 1, state: 'current' });
    await beforeResults?.();
    const { viewId, range } = view();
    const cells = items
      .map((_, i) => ({
        row: i + offset,
        col: 0,
        text,
        valueKind: 'string' as const,
        state: 'current' as const,
      }))
      .filter((c) => c.row >= range.top && c.row <= range.bottom);
    conn.receive(page(viewId, 1, 1, 0, true, cells, 20000));
    await paint();
  };
  return { viewer, conn, win, scroller, paint, view, rows, calculate };
}

for (const frozen of [false, true])
  test('a distant selection survives the release of tall results, frozen=' + frozen, async () => {
    const h = await wrapped(32, frozen);
    await h.calculate();
    expect(h.rows()).not.toContain(18);
    h.viewer.select(far);
    await h.paint();
    const { viewId, range } = h.view();
    expect(range.top).toBeLessThanOrEqual(far.row);
    expect(range.bottom).toBeGreaterThanOrEqual(far.row);
    h.conn.receive(
      page(viewId, 1, 1, 0, true, [{ ...far, text: '8', state: 'current', valueKind: 'number' }])
    );
    await h.paint();
    expect(h.rows()).toContain(far.row);
    if (frozen) expect(h.rows()).toContain(0);
    expect(h.view().viewId).toBe(viewId);
  });

test('one wrapped result keeps the visible focus in the window', async () => {
  const h = await wrapped(1);
  h.viewer.select({ row: 18, col: 0 });
  await h.paint();
  expect(h.rows()).toContain(18);
  await h.calculate();
  expect(h.rows()).toContain(18);
});

test('scrolling off the selection preserves the row and its partial offset', async () => {
  const h = await wrapped(8);
  h.scroller.scrollTop = 1007;
  h.scroller.dispatchEvent(new h.win.Event('scroll') as unknown as Event);
  await h.paint();
  expect(h.rows()[0]).toBe(50);
  await h.calculate();
  expect(h.rows()[0]).toBe(50);
  expect(h.scroller.scrollTop).toBeCloseTo(1007 + 8 * 80);
  expect(h.rows()).not.toContain(0);
});

for (const resize of ['before', 'during', 'after'])
  test('a status change ' + resize + ' the result keeps the last visible row', async () => {
    const h = await wrapped(32);
    let height = 583;
    Object.defineProperty(h.scroller, 'clientHeight', { get: () => height });
    h.viewer.select({ row: 28, col: 7 });
    await h.paint();
    expect(h.rows()).toContain(28);
    await h.calculate(async () => {
      if (resize !== 'after') height = 554;
      if (resize === 'before') await h.paint();
    });
    if (resize === 'after') {
      height = 554;
      h.win.dispatchEvent(new h.win.Event('resize'));
      await h.paint();
    }
    expect(h.rows()).toContain(28);
  });
