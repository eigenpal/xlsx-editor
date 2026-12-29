// The notice of a paste that leaves data below a table, in a connected editor: it comes from the
// workbook after the writer's receipt (`connected-editor.ts`), and a paste that does not land
// never gives one. The host is scripted. The workbook is the synthetic table fixture: `Fruit` at
// `A1:B3` on the sheet `S`.

import { afterEach, describe, expect, test } from 'bun:test';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { fruitWorkbook } from '../../store/__tests__/table-edit-helpers.ts';
import { GEN, ManualScheduler, opened, receipt } from '../connection/__tests__/harness.ts';
import { statusSlice, statusView } from '../chrome-status.ts';
import type { ClientMessage, ConnectionNotice } from '../connection/types.ts';
import { englishText } from '../english.ts';
import { connectEditor, type XlsxEditorInstance } from '../index.ts';
import { mountConnected } from './connected-mount.ts';

const viewers: XlsxEditorInstance[] = [];
afterEach(() => {
  for (const v of viewers.splice(0)) v.destroy();
});

const FRUIT = { table: 'Fruit', range: 'A1:B3', count: 1 };

/** `hidden` is a hidden row below the table, counted from 1, and `kept` is its text in column A. */
async function connect({ online = true, answer = false, hidden = 0, kept = '' } = {}) {
  const wb = fruitWorkbook();
  const [sheet, ...others] = wb.sheets;
  const cells = kept ? [c(`A${hidden}`, kept)] : [];
  const rows = sheet!.rows + (hidden ? row(hidden, cells, 'hidden="1"') : '');
  const book = { ...wb, sheets: [{ ...sheet!, rows }, ...others] };
  const { viewer } = await mountConnected(viewers, buildXlsx(book));
  const sent: ClientMessage[] = [];
  const r = connectEditor(viewer, {
    transport: {
      send: (m) => {
        sent.push(m);
        // A host can answer inside `send`.
        if (answer && m.kind === 'command' && r.ok)
          r.connection.receive(receipt(m.requestId, m.requestId));
      },
    },
    scheduler: new ManualScheduler(),
  });
  if (!r.ok) throw new Error(r.code);
  const { connection } = r;
  if (online) connection.receive(opened(1));
  const paste = (row: number, text: string) => {
    viewer.select({ row, col: 0 });
    expect(viewer.paste({ text })).toEqual({ ok: true });
  };
  const notice = () => viewer.snapshot().pasteBelowTable;
  const content = (row: number) => {
    viewer.select({ row, col: 0 });
    return viewer.snapshot().activeCell?.content;
  };
  const refuse = (requestId: number, revision: number) =>
    connection.receive({
      kind: 'refused',
      generation: GEN,
      requestId,
      code: 'store-refused',
      revision,
    });
  /** The request that the last sent command names, on its revision. */
  const land = () => {
    const last = sent.filter((m) => m.kind === 'command').at(-1);
    if (last?.kind !== 'command') throw new Error('no command');
    connection.receive(receipt(last.requestId, last.baseRevision));
  };
  return { viewer, connection, paste, notice, content, refuse, land };
}

describe('a connected paste below a table', () => {
  test('gives no notice while it waits, and gives it with the receipt', async () => {
    const { connection, paste, notice, content } = await connect();
    paste(3, 'Plums\t4\nFigs\t6');
    expect(notice()).toBeNull();
    expect(content(3)).toBe('');
    // Later messages of the same revision change no cell, so they give and end nothing.
    connection.receive(receipt(1, 1));
    expect(content(3)).toBe('Plums');
    expect(notice()).toEqual(FRUIT);
    expect(connection.calculate().ok).toBe(true);
    expect(notice()).toEqual(FRUIT);
  });

  test('gives the notice when the host answers inside the send', async () => {
    const { connection, paste, notice } = await connect({ answer: true });
    paste(3, 'Plums\t4');
    expect(connection.state().pending).toHaveLength(0);
    expect(notice()).toEqual(FRUIT);
  });

  test('gives none when the writer refuses it', async () => {
    const { connection, paste, notice, content, refuse } = await connect();
    paste(3, 'Plums\t4');
    refuse(1, 1);
    expect(connection.state().pending).toHaveLength(0);
    expect(connection.state().unconfirmed).toHaveLength(1);
    expect(content(3)).toBe('');
    expect(notice()).toBeNull();
  });

  test('gives none when the user cancels or discards it', async () => {
    const { connection, paste, notice } = await connect({ online: false });
    paste(3, 'Plums\t4');
    expect(connection.cancel(connection.state().pending[0]!.inputId)).toBe(true);
    expect(notice()).toBeNull();
    paste(3, 'Plums\t4');
    expect(connection.discardQueued()).toBe(1);
    expect(notice()).toBeNull();
  });

  test('gives none for a no-op receipt', async () => {
    const { connection, paste, notice } = await connect();
    paste(3, 'Plums\t4');
    connection.receive(receipt(1, 1, false, 'no-op'));
    expect(connection.state().pending).toHaveLength(0);
    expect(notice()).toBeNull();
  });

  test('gives none when the mirror diverges before the receipt', async () => {
    const { connection, paste, notice } = await connect();
    paste(3, 'Plums\t4');
    connection.receive({
      kind: 'invalidated',
      generation: GEN,
      revision: 3,
      invalidation: { scope: 'workbook' },
    });
    connection.receive(receipt(1, 1));
    expect(connection.state().mirror).toBe('diverged');
    expect(notice()).toBeNull();
  });

  test('gives none when the session ends first, also over data of the same cells', async () => {
    const { connection, viewer, paste, notice } = await connect();
    paste(3, 'Plums\t4');
    connection.disconnect();
    expect(notice()).toBeNull();
    // The editor is standalone again.
    viewer.select({ row: 3, col: 0 });
    viewer.paste({ text: 'Plums\t4' });
    expect(notice()).toEqual(FRUIT);
  });

  test('keeps the notice of an applied paste while a later one waits or is refused', async () => {
    const { paste, notice, content, refuse, land } = await connect();
    paste(3, 'Plums\t4');
    land();
    paste(4, 'Figs\t6');
    expect(notice()).toEqual(FRUIT);
    refuse(2, 2);
    expect(notice()).toEqual(FRUIT);
    paste(4, 'Figs\t6');
    land();
    expect(content(4)).toBe('Figs');
    // The second batch is under the first one.
    expect(notice()).toEqual(FRUIT);
  });

  test('ends with the receipt of a later edit, and not before it', async () => {
    const { connection, viewer, paste, notice } = await connect();
    paste(3, 'Plums\t4');
    viewer.enterValue('5', { row: 8, col: 3 });
    expect(notice()).toBeNull();
    connection.receive(receipt(1, 1));
    expect(notice()).toEqual(FRUIT);
    connection.receive(receipt(2, 2));
    expect(notice()).toBeNull();
  });

  test('follows an undo and a redo with their receipts', async () => {
    const { connection, viewer, paste, notice } = await connect();
    paste(3, 'Plums\t4');
    connection.receive(receipt(1, 1));
    viewer.undo();
    expect(notice()).toEqual(FRUIT);
    connection.receive(receipt(2, 2));
    expect(notice()).toBeNull();
    viewer.redo();
    expect(notice()).toBeNull();
    connection.receive(receipt(3, 3));
    expect(notice()).toEqual(FRUIT);
  });

  test('follows the shown rows of a block that a hidden row parts', async () => {
    const { connection, viewer, paste, notice, content, refuse, land } = await connect({
      hidden: 5,
    });
    paste(3, 'Plums\t4\nFigs\t6');
    refuse(1, 1);
    expect(notice()).toBeNull();
    paste(3, 'Plums\t4\nFigs\t6');
    const [waiting] = connection.state().pending;
    if (waiting?.command.kind !== 'edit') throw new Error('no edit');
    expect(waiting.command.ops.map((o) => o.ref)).toEqual(['A4', 'B4', 'A6', 'B6']);
    expect(notice()).toBeNull();
    land();
    expect([content(3), content(4), content(5)]).toEqual(['Plums', '', 'Figs']);
    expect(notice()).toEqual(FRUIT);
    viewer.undo();
    land();
    expect(notice()).toBeNull();
    viewer.redo();
    land();
    expect(notice()).toEqual(FRUIT);
  });

  test.each([
    ['an empty hidden row', ''],
    ['a hidden row with data', 'Plums'],
  ])('gives it for one paste from the table past %s', async (_, kept) => {
    const { connection, viewer, paste, notice, content, land } = await connect({ hidden: 4, kept });
    paste(2, 'Limes\t1\nFigs\t6');
    const [waiting] = connection.state().pending;
    if (waiting?.command.kind !== 'edit') throw new Error('no edit');
    expect(waiting.command.ops.map((o) => o.ref)).toEqual(['A3', 'B3', 'A5', 'B5']);
    expect(notice()).toBeNull();
    land();
    expect([content(2), content(3), content(4)]).toEqual(['Limes', kept, 'Figs']);
    expect(notice()).toEqual(FRUIT);
    viewer.undo();
    land();
    expect(notice()).toBeNull();
    viewer.redo();
    land();
    expect(notice()).toEqual(FRUIT);
    // A later batch joins the table through the hidden row only when that row has data.
    paste(5, 'Kiwis\t2');
    land();
    expect([content(3), content(5)]).toEqual([kept, 'Kiwis']);
    expect(notice()).toEqual(kept ? FRUIT : null);
  });

  test('gives it for a later batch when the earlier row is hidden', async () => {
    const { paste, notice, content, land } = await connect({ hidden: 4, kept: 'Plums' });
    paste(4, 'Figs\t6');
    expect(notice()).toBeNull();
    land();
    expect([content(3), content(4)]).toEqual(['Plums', 'Figs']);
    expect(notice()).toEqual(FRUIT);
  });

  test('gives none for a later batch under a hidden empty row', async () => {
    const { paste, notice, land } = await connect({ hidden: 4 });
    paste(4, 'Figs\t6');
    land();
    expect(notice()).toBeNull();
  });

  test('gives it again with the receipt of each redo of two batches', async () => {
    const { viewer, paste, notice, land } = await connect();
    paste(3, 'Plums\t4');
    land();
    paste(4, 'Figs\t6');
    land();
    for (let round = 0; round < 2; round += 1) {
      for (let step = 0; step < 2; step += 1) {
        viewer.undo();
        land();
        expect(notice()).toBeNull();
      }
      viewer.redo();
      expect(notice()).toBeNull();
      land();
      expect(notice()).toEqual(FRUIT);
      viewer.redo();
      land();
      expect(notice()).toEqual(FRUIT);
    }
  });

  test('gives it again after a later edit was undone, also for steps that wait together', async () => {
    const { viewer, paste, notice, land, connection } = await connect();
    paste(3, 'Plums\t4');
    land();
    viewer.enterValue('5', { row: 8, col: 3 });
    land();
    viewer.undo();
    viewer.undo();
    viewer.redo();
    land();
    land();
    expect(notice()).toBeNull();
    land();
    expect(connection.state().pending).toHaveLength(0);
    expect(notice()).toEqual(FRUIT);
    // The history stays when the session ends.
    connection.disconnect();
    viewer.undo();
    expect(notice()).toBeNull();
    viewer.redo();
    expect(notice()).toEqual(FRUIT);
  });

  test('gives none for a redo that is refused, or that a remote change overtakes', async () => {
    const { connection, viewer, paste, notice, content, refuse, land } = await connect();
    paste(3, 'Plums\t4');
    land();
    viewer.undo();
    land();
    viewer.redo();
    refuse(3, 3);
    expect(content(3)).toBe('');
    expect(notice()).toBeNull();
    viewer.redo();
    connection.receive({
      kind: 'invalidated',
      generation: GEN,
      revision: 5,
      invalidation: { scope: 'workbook' },
    });
    land();
    expect(connection.state().mirror).toBe('diverged');
    expect(content(3)).toBe('');
    expect(notice()).toBeNull();
  });
});

/** The notices that show, in order, each with the text that the strip draws. */
function drawn(slice: ReturnType<typeof statusSlice>, modeWaits = false) {
  const view = statusView(slice, modeWaits, englishText);
  if (view.kind !== 'strip') throw new Error(view.kind);
  return view.notices
    .filter((n) => n.on)
    .map((n) => ({ id: n.id, short: n.short, text: n.short ? n.brief : n.text }));
}

describe('the notice of a paste beside a connection notice', () => {
  const SHORT_PASTE = {
    id: 'pasteBelowTable' as const,
    short: true,
    text: 'Some pasted data is not in the table above it.',
  };
  const RECOVERY = {
    failed: 'Calculation failed. The editor cannot confirm the results.',
    limitReached:
      'Calculation reached a server limit and gave no results. Calculate again. If it stops again, use smaller ranges or fewer formulas.',
    offline: 'The editor is offline. Review unconfirmed edits when it reconnects.',
    retry: 'The editor cannot confirm the workbook revision. Reconnect before you save.',
    unauthorized: 'The session lost access to this workbook. Keep your unconfirmed edits.',
  } satisfies Partial<Record<ConnectionNotice, string>>;

  test('an offline or ended session shows its instructions in full after a paste', async () => {
    const { connection, viewer, paste, land, notice } = await connect();
    paste(3, 'Plums\t4');
    land();
    connection.channelDown();
    expect(notice()).toEqual(FRUIT);
    expect(drawn(statusSlice(viewer.snapshot()))).toEqual([
      { id: 'connection', short: false, text: RECOVERY.offline },
      SHORT_PASTE,
    ]);
    connection.receive({ kind: 'denied', code: 'revoked' });
    expect(notice()).toEqual(FRUIT);
    expect(drawn(statusSlice(viewer.snapshot()))).toEqual([
      { id: 'connection', short: false, text: RECOVERY.unauthorized },
      SHORT_PASTE,
    ]);
  });

  test('a session that must reconnect shows its instructions in full after a paste', async () => {
    const { connection, viewer, paste, land, notice } = await connect();
    paste(3, 'Plums\t4');
    land();
    paste(4, 'Figs\t6');
    connection.receive({
      kind: 'refused',
      generation: GEN,
      requestId: 2,
      code: 'closed',
      revision: 2,
    });
    expect(notice()).toEqual(FRUIT);
    expect(drawn(statusSlice(viewer.snapshot()))).toEqual([
      { id: 'connection', short: false, text: RECOVERY.retry },
      SHORT_PASTE,
    ]);
  });

  test('a calculation that reached its limit shows its instructions in full after a paste', async () => {
    const { connection, viewer, paste, land, notice } = await connect();
    paste(3, 'Plums\t4');
    land();
    connection.receive({
      kind: 'calculation',
      generation: GEN,
      revision: 2,
      runId: 1,
      state: 'failed',
      reason: 'limits',
    });
    expect(notice()).toEqual(FRUIT);
    expect(drawn(statusSlice(viewer.snapshot()))).toEqual([
      { id: 'connection', short: false, text: RECOVERY.limitReached },
      SHORT_PASTE,
    ]);
  });

  test('the instructions stay in full beside every other message, and only they do', async () => {
    const { viewer, paste, land } = await connect();
    paste(3, 'Plums\t4');
    land();
    const slice: ReturnType<typeof statusSlice> = {
      ...statusSlice(viewer.snapshot()),
      stale: true,
      resultsWithheld: false,
      protected: true,
      conditionalHidden: true,
      refusal: { code: 'bad-value' },
    };
    for (const [code, text] of Object.entries(RECOVERY)) {
      const all = drawn({ ...slice, connectionNotice: code as ConnectionNotice }, true);
      expect(all.map((n) => n.id)).toEqual([
        'connection',
        'pasteBelowTable',
        'stale',
        'protected',
        'conditionalHidden',
        'viewWaits',
      ]);
      expect(all[0]).toEqual({ id: 'connection', short: false, text });
      expect(all.slice(1).every((n) => n.short)).toBe(true);
    }
  });

  test('a notice of progress stays short, and the paste shows in full', async () => {
    const { viewer, paste, land } = await connect();
    paste(3, 'Plums\t4');
    land();
    const slice = { ...statusSlice(viewer.snapshot()), stale: true, resultsWithheld: false };
    for (const code of [
      'waiting',
      'stale',
      'calculating',
      'current',
      'incomplete',
      'limited',
    ] as const)
      expect(drawn({ ...slice, connectionNotice: code }).map((n) => [n.id, n.short])).toEqual([
        ['connection', true],
        ['pasteBelowTable', false],
        ['stale', true],
      ]);
  });
});
