// The notice of an edit that the server refused, or can have applied: it names the first cell and
// the number of cells, and it stays through later edits, receipts and calculations until each
// cell has a confirmed value or the host removes the edit. The host is scripted, so a refusal can
// arrive while a later edit waits.

import { afterEach, describe, expect, test } from 'bun:test';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { GEN, ManualScheduler, opened, receipt } from '../connection/__tests__/harness.ts';
import type { ClientMessage, ConnectionRefusalCode, HostMessage } from '../connection/types.ts';
import { statusSlice, statusView } from '../chrome-status.ts';
import { REANNOUNCE } from '../editing-checks.ts';
import { englishText } from '../english.ts';
import { connectEditor, type XlsxEditorInstance } from '../index.ts';
import { mountConnected } from './connected-mount.ts';

const editors: XlsxEditorInstance[] = [];
afterEach(() => {
  for (const editor of editors.splice(0)) editor.destroy();
});

const items = (formula: boolean, name = 'Items') =>
  buildXlsx({
    sheets: [
      { name, rows: row(1, [c('A1', 2), ...(formula ? [c('B1', 10, { f: 'A1*5' })] : [])]) },
      { name: 'Other', rows: row(1, [c('A1', 1)]) },
    ],
  });

async function session({ formula = false, name = 'Items', answer = false } = {}) {
  const { viewer } = await mountConnected(editors, items(formula, name));
  const sent: ClientMessage[] = [];
  const connect = () => {
    const r = connectEditor(viewer, {
      transport: {
        send: (m) => {
          sent.push(m);
          // A host can answer inside `send`.
          if (answer && m.kind === 'command' && r.ok) r.connection.receive(refusal(m));
        },
      },
      scheduler: new ManualScheduler(),
    });
    if (!r.ok) throw new Error(r.code);
    return r.connection;
  };
  const refusal = (
    m: { requestId: number; baseRevision: number },
    code: ConnectionRefusalCode = 'write-capacity'
  ): HostMessage => ({
    kind: 'refused',
    generation: GEN,
    requestId: m.requestId,
    code,
    revision: m.baseRevision,
  });
  const conn = connect();
  conn.receive(opened(1));
  const last = () => {
    const m = sent.filter((x) => x.kind === 'command').at(-1);
    if (m?.kind !== 'command') throw new Error('no command');
    return m;
  };
  const land = (outcome: 'accepted' | 'no-op' = 'accepted') =>
    conn.receive(receipt(last().requestId, last().baseRevision, false, outcome));
  const refuse = (code?: ConnectionRefusalCode) => conn.receive(refusal(last(), code));
  const at = (ref: string) => ({ row: Number(ref.slice(1)) - 1, col: ref.charCodeAt(0) - 65 });
  const enter = (ref: string, value = '4') =>
    expect(viewer.enterValue(value, at(ref))).toEqual({ ok: true });
  /** Paste one column: these texts, or the numbers from 1. */
  const paste = (ref: string, rows: number | readonly string[]) => {
    viewer.select(at(ref));
    const texts =
      typeof rows === 'number' ? Array.from({ length: rows }, (_, i) => String(i + 1)) : rows;
    expect(viewer.paste({ text: texts.join('\n') })).toEqual({ ok: true });
  };
  const clear = (from: string, to: string) => {
    viewer.select(at(from), at(to));
    expect(viewer.clearValues()).toEqual({ ok: true });
  };
  /** The notices that show, as `[id, drawn text]`. */
  const shown = () => {
    const view = statusView(statusSlice(viewer.snapshot()), false, englishText);
    if (view.kind !== 'strip') throw new Error('no strip');
    return view.notices.filter((n) => n.on).map((n) => [n.id, n.short ? n.brief : n.text]);
  };
  const live = (id = 'refused') => {
    const view = statusView(statusSlice(viewer.snapshot()), false, englishText);
    if (view.kind !== 'strip') throw new Error('no strip');
    return view.notices.find((n) => n.id === id)?.text;
  };
  const facts = () => {
    const { refused = null, unknown = null } = viewer.snapshot().editOutcomes ?? {};
    const brief = (o: typeof refused) => o && [o.first?.ref ?? null, o.cells, o.steps, o.advice];
    return { refused: brief(refused), unknown: brief(unknown) };
  };
  return { viewer, conn, connect, last, land, refuse, enter, paste, clear, shown, live, facts };
}

const A4 =
  'The server did not apply your edit to A4 on the sheet Items. The cell keeps its confirmed value. Check your changes and the workbook before you try again.';

describe('the notice of a refused edit', () => {
  test('stays when the refusal arrives while a later edit waits and the user types on', async () => {
    const { conn, enter, refuse, land, shown } = await session();
    enter('A4');
    enter('A5');
    refuse('store-refused');
    // The next edit waits, and it hides nothing.
    expect(shown()).toEqual([
      ['refused', A4],
      ['connection', 'Edits pending'],
    ]);
    enter('A6');
    expect(shown()[0]).toEqual(['refused', A4]);
    land();
    land();
    expect(conn.state().pending).toHaveLength(0);
    expect(shown()).toEqual([['refused', A4]]);
  });

  test('names the first cell and counts the cells of a refused paste that still wait', async () => {
    const { conn, enter, paste, refuse, land, shown, facts } = await session();
    paste('A4', 24);
    enter('A5');
    refuse();
    expect(shown()[0]).toEqual([
      'refused',
      'The server did not apply your edits to 24 cells. The first is A4 on the sheet Items. The cells keep their confirmed values. To keep your changes, enter them again with fewer cells at a time.',
    ]);
    // A5 is in the refused range. Its confirmed value ends its part of the notice only.
    land();
    expect(facts().refused).toEqual(['A4', 23, 0, 'fewer']);
    enter('C9');
    land();
    expect(facts().refused).toEqual(['A4', 23, 0, 'fewer']);
    // The user enters the rest in parts.
    paste('A4', 12);
    land();
    expect(facts().refused).toEqual(['A16', 12, 0, 'fewer']);
    paste('A16', 11);
    land();
    expect(facts().refused).toEqual(['A27', 1, 0, 'again']);
    // The refusal was for space, so the advice for the last cell names no other cause.
    expect(shown()).toEqual([['refused', A4.replace('A4', 'A27')]]);
    enter('A27');
    land();
    expect(facts().refused).toBeNull();
    expect(shown()).toEqual([]);
    // The host still has the refused input with its reason.
    expect(conn.state().unconfirmed).toMatchObject([{ reason: 'write-capacity' }]);
  });

  test('gives the same advice when the workbook changed before the edit', async () => {
    const { enter, refuse, shown } = await session();
    enter('A4');
    refuse('stale-revision');
    expect(shown()).toEqual([['refused', A4]]);
  });

  test('gives advice that fits several cells, which can be locked', async () => {
    const { conn, paste, refuse, shown } = await session();
    paste('A4', 3);
    refuse('store-refused');
    expect(shown()).toEqual([
      [
        'refused',
        'The server did not apply your edits to 3 cells. The first is A4 on the sheet Items. The cells keep their confirmed values. Check your changes and the workbook before you try again.',
      ],
    ]);
    // Beside a notice that shows in full, one short line names the cells.
    conn.channelDown();
    expect(shown()[0]).toEqual(['refused', 'Edits not applied: A4 and 2 more cells']);
  });

  test('stays beside the calculation and connection notices', async () => {
    const { conn, viewer, enter, refuse, land, shown } = await session({ formula: true });
    enter('A1');
    land();
    enter('A4');
    refuse('store-refused');
    const run = (state: 'calculating' | 'cancelled') =>
      conn.receive({ kind: 'calculation', generation: GEN, revision: 2, runId: 1, state });
    expect(shown()).toEqual([
      ['refused', A4],
      ['connection', 'Calculation needed'],
    ]);
    expect(viewer.snapshot()).toMatchObject({ stale: true, resultsWithheld: true });
    expect(conn.calculate().ok).toBe(true);
    run('calculating');
    expect(shown()).toEqual([
      ['refused', A4],
      ['connection', 'Calculating'],
    ]);
    run('cancelled');
    conn.channelDown();
    // A notice that tells how to recover shows in full. The short text still names the cell.
    expect(shown()).toEqual([
      ['refused', 'Edit not applied: A4'],
      ['connection', englishText('status.connection.offline.text')],
    ]);
    conn.channelUp();
    conn.receive(opened(2, 1, [{ requestId: 1, baseRevision: 1 }]));
    expect(shown()[0]).toEqual(['refused', A4]);
    viewer.setActiveSheet(1);
    expect(shown()).toEqual([['refused', A4]]);
  });

  test('announces a second refusal of the same edit, and nothing for other receipts', async () => {
    const { enter, refuse, land, live, viewer } = await session();
    enter('A4');
    refuse('store-refused');
    const first = viewer.snapshot().editOutcomes!.refused;
    expect(live()).toBe(A4);
    enter('A5');
    land();
    expect(viewer.snapshot().editOutcomes!.refused).toBe(first);
    enter('A4', '5');
    refuse('store-refused');
    expect(live()).toBe(A4 + REANNOUNCE);
    enter('A4', '6');
    refuse('store-refused');
    expect(live()).toBe(A4);
    enter('A4', '7');
    land();
    expect(live()).toBe('');
  });

  test('ends when the user enters the confirmed value again, which sends nothing', async () => {
    const { conn, enter, last, refuse, land, facts } = await session();
    enter('A4', '4');
    land();
    enter('A4', '5');
    refuse('store-refused');
    // The earlier receipt of A4 does not confirm the refused value.
    expect(facts().refused).toEqual(['A4', 1, 0, 'again']);
    const sent = last();
    enter('A5', '');
    expect(facts().refused).toEqual(['A4', 1, 0, 'again']);
    // Without a connection, the editor cannot know that the server still holds the value.
    conn.channelDown();
    enter('A4', '4');
    expect(facts().refused).toEqual(['A4', 1, 0, 'again']);
    conn.channelUp();
    conn.receive(opened(2, 1, [{ requestId: 1, baseRevision: 1 }]));
    enter('A4', '4');
    expect(last()).toBe(sent);
    expect(facts().refused).toBeNull();
  });

  test('ends with a receipt that changes nothing, because the cells hold the values', async () => {
    const { paste, refuse, land, facts } = await session();
    paste('A4', 3);
    refuse();
    paste('A4', 3);
    land('no-op');
    expect(facts().refused).toBeNull();
  });

  test('counts a cell of two refused edits once until the host removed both', async () => {
    const { conn, enter, paste, refuse, facts } = await session();
    paste('A4', 3);
    refuse();
    enter('A5');
    refuse('store-refused');
    enter('A9');
    refuse('store-refused');
    expect(facts().refused).toEqual(['A4', 4, 0, 'fewer']);
    const [block, one, other] = conn.state().unconfirmed;
    expect(conn.cancel(block!.inputId)).toBe(true);
    expect(facts().refused).toEqual(['A5', 2, 0, 'again']);
    conn.cancel(one!.inputId);
    expect(facts().refused).toEqual(['A9', 1, 0, 'again']);
    conn.cancel(other!.inputId);
    expect(facts().refused).toBeNull();
    expect(conn.state().unconfirmed).toEqual([]);
  });

  test('tells the user to start a new session when one cell does not fit', async () => {
    const { enter, facts, live, shown } = await session({ answer: true });
    enter('A4');
    expect(facts().refused).toEqual(['A4', 1, 0, 'full']);
    expect(live()).toContain('save a copy and start a new session');
    expect(shown()).toHaveLength(1);
  });

  test('gives advice that fits an entry and a clear when the session has no room', async () => {
    const { conn, enter, clear, refuse, live } = await session();
    const advice =
      'The session has no room for this edit. If you entered a long text or formula, shorten it. For other edits, calculate if needed. Then save a copy and start a new session.';
    enter('A4');
    refuse();
    expect(live()).toBe(
      'The server did not apply your edit to A4 on the sheet Items. The cell keeps its confirmed value. ' +
        advice
    );
    conn.cancel(conn.state().unconfirmed[0]!.inputId);
    // A clear holds no value that the user can shorten.
    clear('A1', 'C5');
    refuse();
    expect(live()).toBe(
      'The server did not apply your edit to A1 on the sheet Items. The cell keeps its confirmed value. ' +
        advice
    );
  });

  test('counts the cells of a refused clear that still hold content', async () => {
    const { conn, enter, paste, clear, refuse, land, facts } = await session();
    paste('B3', 3);
    land();
    // A1 and B3 to B5 hold values. An empty cell of the range misses nothing.
    clear('A1', 'C5');
    refuse('store-refused');
    expect(facts().refused).toEqual(['A1', 4, 0, 'again']);
    enter('B4');
    land();
    enter('C1');
    land();
    expect(facts().refused).toEqual(['A1', 3, 0, 'again']);
    clear('A1', 'C3');
    land();
    expect(facts().refused).toEqual(['B5', 1, 0, 'again']);
    clear('A1', 'C5');
    land();
    expect(facts().refused).toBeNull();
    clear('A10', 'C20');
    refuse('store-refused');
    expect(facts().refused).toBeNull();
    expect(conn.state().unconfirmed).toHaveLength(2);
  });

  test('shows the name of a sheet without control characters', async () => {
    const { enter, refuse, live } = await session({ name: 'It\u202eems' });
    enter('A4');
    refuse('store-refused');
    expect(live()).toBe(A4);
  });
});

describe('a cell that holds its entered value', () => {
  test('is not counted when a refused paste overlaps confirmed values', async () => {
    const { conn, enter, paste, refuse, land, live, facts } = await session();
    paste('A4', 24);
    refuse();
    // The paste gives 2 to A5 and 3 to A6.
    enter('A5', '2');
    land();
    enter('A6', '7');
    land();
    expect(facts().refused).toEqual(['A4', 22, 0, 'fewer']);
    // A retry of the first eight: A5 holds its value, and A6 holds another one.
    paste('A4', 8);
    refuse();
    expect(facts().refused).toEqual(['A4', 23, 0, 'fewer']);
    enter('A6', '3');
    land();
    const before = live();
    paste('A5', 1);
    refuse();
    // The retry of A5 alone gives 1, which differs from the confirmed 2.
    expect(facts().refused).toEqual(['A4', 23, 0, 'full']);
    enter('A5', '2');
    land();
    expect(facts().refused?.slice(0, 2)).toEqual(['A4', 22]);
    expect(before).toContain('22 cells');
    expect(conn.state().unconfirmed).toHaveLength(3);
  });

  test('gives no notice, and announces nothing, when each value of the retry is confirmed', async () => {
    const { conn, enter, paste, refuse, land, live, facts } = await session();
    enter('C9');
    refuse('store-refused');
    const before = live();
    enter('A4', 'TRUE');
    land();
    // Another spelling of the confirmed value: the paste sends it.
    paste('A4', ['true']);
    refuse('store-refused');
    expect(facts().refused).toEqual(['C9', 1, 0, 'again']);
    expect(live()).toBe(before);
    // The host still has the refused input.
    expect(conn.state().unconfirmed).toHaveLength(2);
  });

  test('is resolved by a paste of the confirmed values, which sends nothing', async () => {
    const { conn, last, paste, refuse, land, facts } = await session();
    paste('A4', 3);
    land();
    paste('A4', ['7', '8', '9', '10']);
    refuse();
    expect(facts().refused).toEqual(['A4', 4, 0, 'fewer']);
    const sent = last();
    paste('A4', 3);
    expect(last()).toBe(sent);
    expect(conn.state().pending).toEqual([]);
    expect(facts().refused).toEqual(['A7', 1, 0, 'again']);
  });

  test('settles an older refusal when the last entered value is the confirmed one', async () => {
    const { enter, refuse, land, facts } = await session();
    enter('A4', '4');
    land();
    enter('A4', '5');
    enter('A4', '4');
    refuse('store-refused');
    expect(facts().refused).toEqual(['A4', 1, 0, 'again']);
    refuse('store-refused');
    expect(facts().refused).toBeNull();
  });

  test('leaves when an undo brings the refused value back', async () => {
    const { viewer, enter, refuse, land, facts } = await session();
    enter('A4', '5');
    land();
    enter('A4', '4');
    land();
    enter('A4', '5');
    refuse('store-refused');
    expect(facts().refused).toEqual(['A4', 1, 0, 'again']);
    expect(viewer.undo()).toBeTruthy();
    land();
    expect(viewer.snapshot().canRedo).toBe(true);
    expect(facts().refused).toBeNull();
  });

  test('counts for an unknown edit until the editor holds the revision of the server', async () => {
    const { conn, enter, paste, refuse, land, facts } = await session();
    enter('A4', 'TRUE');
    land();
    paste('A4', ['true', 'false']);
    refuse('request-expired');
    // The server can hold a revision that the editor does not have.
    expect(facts().unknown).toEqual(['A4', 2, 0, 'again']);
    conn.resync();
    conn.receive(opened(2, 1, [{ requestId: 1, baseRevision: 1 }]));
    expect(facts().unknown).toEqual(['A5', 1, 0, 'again']);
  });

  test('is compared by its type and its content, never by its result or its text alone', async () => {
    const { enter, last, refuse, land, facts } = await session();
    const same = (ref: string, confirmed: string, entered: string) => {
      enter(ref, confirmed);
      land();
      // An edit of the cell that waits lets the editor send also the value that the cell holds.
      enter(ref, 'waits');
      enter(ref, entered);
      refuse('store-refused');
      expect(last().command).toMatchObject({ ops: [{ ref }] });
      refuse('store-refused');
      const counted = facts().refused !== null;
      enter(ref, 'end of ' + ref);
      land();
      expect(facts().refused).toBeNull();
      return !counted;
    };
    expect(same('A4', '12', '12')).toBe(true);
    expect(same('A5', '12', '13')).toBe(false);
    expect(same('A6', "'12", '12')).toBe(false);
    expect(same('A7', 'Oats', 'Oats')).toBe(true);
    expect(same('A8', 'Oats', 'oats')).toBe(false);
    expect(same('A9', 'TRUE', 'TRUE')).toBe(true);
    expect(same('A10', '=1+1', '=1+1')).toBe(true);
    expect(same('A11', '=1+1', '=1+2')).toBe(false);
    expect(same('A12', '=1+1', '2')).toBe(false);
  });

  test('never carries a format: a format is refused before it is sent, with its own message', async () => {
    const { viewer, conn, enter, land, facts } = await session();
    enter('A4', '0.12');
    land();
    viewer.select({ row: 3, col: 0 });
    // `12%` also sets a number format on a General cell.
    expect(viewer.enterValue('12%')).toMatchObject({
      ok: false,
      refusal: { detail: 'connected-unsupported' },
    });
    expect(facts().refused).toBeNull();
    expect(conn.state().unconfirmed).toEqual([]);
  });
});

test('a full queue of refused edits never tells the user to wait for a confirmation', async () => {
  const { conn, viewer, enter, refuse, shown } = await session();
  for (let i = 0; i < 64; i += 1) {
    enter('A4', String(i));
    refuse('store-refused');
  }
  expect(conn.state().pending).toEqual([]);
  expect(viewer.enterValue('99', { row: 3, col: 0 }).ok).toBe(false);
  const view = statusView(statusSlice(viewer.snapshot()), false, englishText);
  expect(view.kind === 'strip' && view.refusal).toBe(
    'The edit queue is full. Try again when no edits are pending. If it is still full, save a copy and start a new session.'
  );
  expect(shown()).toEqual([['refused', 'Edit not applied: A4']]);
});

describe('undo and redo', () => {
  test('a refused step names no cell and ends with a later confirmed step', async () => {
    const { viewer, enter, refuse, land, facts, shown } = await session();
    enter('A4');
    land();
    expect(viewer.undo()).toBeTruthy();
    refuse('store-refused');
    expect(shown()).toEqual([
      [
        'refused',
        'An undo or redo step was not applied. Check the cells before you undo or redo again.',
      ],
    ]);
    enter('A5');
    land();
    expect(facts().refused).toEqual([null, 0, 1, 'again']);
    expect(viewer.undo()).toBeTruthy();
    land();
    expect(facts().refused).toBeNull();
  });

  test('a confirmed step does not end the notice of a refused cell', async () => {
    const { viewer, enter, refuse, land, facts } = await session();
    enter('A4', '4');
    land();
    enter('A4', '5');
    refuse('store-refused');
    expect(viewer.undo()).toBeTruthy();
    land();
    expect(viewer.redo()).toBeTruthy();
    land();
    expect(facts().refused).toEqual(['A4', 1, 0, 'again']);
  });

  test('an undo that a refused edit held back is counted beside the cell', async () => {
    const { conn, viewer, enter, refuse, facts, shown } = await session();
    enter('A4');
    expect(viewer.undo()).toBeTruthy();
    refuse('store-refused');
    expect(conn.state().unconfirmed.map((u) => u.reason)).toEqual([
      'store-refused',
      'history-base-changed',
    ]);
    expect(facts().refused).toEqual(['A4', 1, 1, 'again']);
    expect(shown()[0]![1]).toContain('A4 on the sheet Items');
    expect(shown()[0]![1]).toContain('An undo or redo step was not applied.');
    conn.cancel(conn.state().unconfirmed[0]!.inputId);
    expect(facts().refused).toEqual([null, 0, 1, 'again']);
    conn.cancel(conn.state().unconfirmed[0]!.inputId);
    expect(facts().refused).toBeNull();
  });

  test('a receipt of an older step does not end a newer step that a cancel held back', async () => {
    const { conn, viewer, enter, land, facts } = await session();
    enter('A4');
    land();
    expect(viewer.undo()).toBeTruthy();
    enter('A5');
    expect(viewer.undo()).toBeTruthy();
    expect(conn.cancel(conn.state().pending[1]!.inputId)).toBe(true);
    expect(facts().refused).toEqual([null, 0, 1, 'again']);
    land();
    expect(facts().refused).toEqual([null, 0, 1, 'again']);
  });
});

describe('an edit that the server can have applied', () => {
  test('is never called refused, and both outcomes show', async () => {
    const { conn, enter, refuse, land, facts, shown } = await session();
    enter('A4');
    enter('A5');
    refuse('request-expired');
    conn.resync();
    conn.receive(opened(1));
    refuse('store-refused');
    expect(facts()).toEqual({ refused: ['A5', 1, 0, 'again'], unknown: ['A4', 1, 0, 'again'] });
    expect(shown()).toEqual([
      ['refused', A4.replace('A4', 'A5')],
      ['unknown', 'Edit not confirmed: A4'],
    ]);
    enter('A5');
    land();
    expect(shown()).toEqual([
      [
        'unknown',
        'The server might have applied your edit to A4 on the sheet Items. Check the cells before you repeat the change.',
      ],
    ]);
    enter('A4');
    land();
    expect(shown()).toEqual([]);
  });
});

describe('the end of a session', () => {
  test('gives no advice to enter the edit again when the session takes no edit', async () => {
    const { enter, refuse, live, shown } = await session();
    enter('A4');
    refuse('store-refused');
    enter('A5');
    refuse('closed');
    expect(live('connection')).toBe(englishText('status.connection.retry.text'));
    expect(live()).not.toContain('try again');
    expect(shown()[0]![1]).toMatch(/not applied: A4/);
  });

  test('ends the notice, and a new session starts with none', async () => {
    const { conn, viewer, connect, enter, refuse, shown } = await session();
    enter('A4');
    refuse('store-refused');
    conn.disconnect();
    expect(viewer.snapshot().editOutcomes).toBeUndefined();
    expect(shown()).toEqual([]);
    expect(conn.state().unconfirmed).toHaveLength(1);
    const next = connect();
    next.receive(opened(1));
    expect(viewer.snapshot().editOutcomes).toEqual({ refused: null, unknown: null });
  });

  test('ends the notice when another workbook opens', async () => {
    const { conn, viewer, enter, refuse, shown } = await session();
    enter('A4');
    refuse('store-refused');
    await viewer.load(items(false));
    expect(conn.state().ended).toBe('document-replaced');
    expect(shown()).toEqual([]);
  });
});
