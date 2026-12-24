// The connected editor (server task 5.1) in a happy-dom window of its own, on a small synthetic
// quantity workbook. The test host answers with typed messages. Each case checks what was sent,
// that the local store changes only on a verified receipt, and what the snapshot and the
// connection state say meanwhile.

import { afterEach, describe, expect, test } from 'bun:test';
import { FONTS, mountConnected } from './connected-mount.ts';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import {
  connectEditor,
  createXlsxEditor,
  type ClientMessage,
  type EditorConnection,
  type EditorConnectionOptions,
  type XlsxEditorInstance,
} from '../index.ts';
import { openPickedWorkbook } from '../file-open.ts';
import { refusalText } from '../cell-input.ts';
import { MAX_PENDING_INPUTS, MAX_COMMAND_BYTES } from '../connection/inputs.ts';
import { editingOf } from '../editing-registry.ts';
import { connectedResultsOf } from '../connected-editor.ts';
import { flushEditor } from './flush-editor.ts';
import {
  GEN,
  GEN2,
  ManualScheduler,
  opened,
  page,
  receipt,
} from '../connection/__tests__/harness.ts';

/** The manual quantity case: quantity times price, with the stored total. */
const QUANTITY = buildXlsx({
  sheets: [
    {
      name: 'Items',
      rows:
        row(1, [c('A1', 'Item'), c('B1', 'Quantity'), c('C1', 'Price'), c('D1', 'Total')]) +
        row(2, [c('A2', 'Pen'), c('B2', 2), c('C2', 5), c('D2', 10, { f: 'B2*C2' })]),
    },
  ],
});
const OTHER = buildXlsx({ sheets: [{ name: 'Other', rows: row(1, [c('A1', 1)]) }] });

let viewers: XlsxEditorInstance[] = [];
afterEach(() => {
  for (const v of viewers) v.destroy();
  viewers = [];
});

const mount = (bytes = QUANTITY) => mountConnected(viewers, bytes);

const B2 = { row: 1, col: 1 };
const content = (v: XlsxEditorInstance, at = B2) => {
  v.select(at);
  return v.snapshot().activeCell?.content;
};

/** An editor connected to the test host, with the writer at its open revision. */
async function connected(options: Partial<EditorConnectionOptions> = {}) {
  const m = await mount();
  const sent: ClientMessage[] = [];
  const scheduler = new ManualScheduler();
  const r = connectEditor(m.viewer, {
    transport: { send: (msg) => sent.push(msg) },
    scheduler,
    ...options,
  });
  if (!r.ok) throw new Error(r.code);
  const conn: EditorConnection = r.connection;
  conn.receive(opened(1));
  const of = <K extends ClientMessage['kind']>(kind: K) =>
    sent.filter((msg): msg is Extract<ClientMessage, { kind: K }> => msg.kind === kind);
  return { ...m, conn, sent, scheduler, of };
}

const refused = (requestId: number, code: string, revision = 1) => ({
  kind: 'refused',
  generation: GEN,
  requestId,
  code,
  revision,
});

describe('receipt and editor events', () => {
  for (const reason of ['connected-unsupported', 'queue-full', 'command-too-large'])
    test('subscribers and the grid explain ' + reason, async () => {
      const h = await connected(
        reason === 'command-too-large' ? { sizeOf: () => MAX_COMMAND_BYTES + 1 } : {}
      );
      h.viewer.select(B2);
      if (reason === 'queue-full')
        for (let i = 0; i < MAX_PENDING_INPUTS; i++)
          expect(h.viewer.enterValue(String(4 + i), B2).ok).toBe(true);
      const seen: (string | null)[] = [];
      const stop = h.conn.subscribe(() => seen.push(h.conn.state().refusal));
      const r =
        reason === 'connected-unsupported'
          ? h.viewer.applyFormat({ bold: true })
          : h.viewer.enterValue('17', B2);
      flushEditor(h.viewer);
      stop();
      expect(r.ok).toBe(false);
      expect(seen).toContain(reason);
      const refusal = h.viewer.snapshot().refusal!;
      expect(refusal.detail).toBe(reason);
      expect(refusalText(refusal, (key) => key)).toBe('editing.connectionRefused.' + reason);
      h.viewer.select({ row: 0, col: 0 });
      expect(h.viewer.snapshot().refusal).toBeNull();
    });
  for (const trigger of ['calculate', 'edit', 'offline', 'save'] as const) {
    test('a subscriber sees a single disconnect during ' + trigger, async () => {
      const { conn, viewer } = await connected({ save: async () => 'saved' });
      const seen: string[] = [];
      conn.subscribe(() => conn.disconnect());
      conn.subscribe(() => seen.push(conn.state().connection.phase));
      if (trigger === 'calculate') conn.calculate();
      if (trigger === 'edit') viewer.enterValue('4', B2);
      if (trigger === 'offline') conn.channelDown();
      if (trigger === 'save') await conn.save();
      expect(seen).toEqual(['disposed']);
    });
  }

  test('a connection listener opens the next draft after commit and it can be saved', async () => {
    const h = await connected();
    h.viewer.select(B2);
    let began = false;
    const stop = h.conn.subscribe(() => {
      if (!h.conn.state().pending.length) return;
      stop();
      began = h.viewer.setEditText('7').ok;
    });
    h.viewer.setEditText('4');
    expect(h.viewer.commitEdit().ok).toBe(true);
    h.conn.receive(receipt(1, 1));
    expect(began).toBe(true);
    expect(h.viewer.snapshot()).toMatchObject({
      editText: '7',
      editChanged: true,
      activeCell: { content: '4' },
    });
    expect(h.viewer.commitEdit().ok).toBe(true);
    h.conn.receive(receipt(2, 2));
    h.conn.disconnect();
    expect(content((await mount(h.viewer.save()!)).viewer)).toBe('7');
  });

  test('a broken listener is reported without locking later saves', async () => {
    const h = await connected({ save: async () => 'saved' });
    const host = globalThis as { reportError?: (error: unknown) => void };
    const before = host.reportError;
    const errors: unknown[] = [];
    const error = new Error('listener');
    host.reportError = (e) => errors.push(e);
    try {
      const stop = h.conn.subscribe(() => {
        if (h.conn.state().saving) throw error;
      });
      expect(await h.conn.save()).toMatchObject({ ok: true });
      stop();
      expect(await h.conn.save()).toMatchObject({ ok: true });
      expect(errors).toEqual([error]);
    } finally {
      host.reportError = before;
    }
  });

  test('receipt recovery keeps the current calculation state in the hello', async () => {
    const h = await connected();
    h.viewer.enterValue('4', B2);
    h.conn.channelDown();
    h.conn.channelUp();
    h.conn.receive({
      ...opened(2, 1, [{ requestId: 1, baseRevision: 1 }]),
      calculation: 'current',
    });
    expect(h.conn.state().connection).toMatchObject({
      revision: 2,
      calculation: 'current',
      pending: 0,
    });
    expect(content(h.viewer)).toBe('4');
  });

  test('a fresh channel may begin its view runs at zero for the same writer', async () => {
    const h = await connected();
    h.conn.setView('Items', { top: 0, left: 0, bottom: 3, right: 3 });
    h.conn.receive({
      kind: 'calculation',
      revision: 1,
      generation: GEN,
      runId: 4,
      state: 'current',
    });
    h.conn.channelDown();
    h.conn.channelUp();
    h.conn.receive(opened(1));
    h.conn.receive(page(3, 1, 0, 0, true));
    expect(h.conn.state().connection.view).toBe('current');
    expect(h.of('page-ack')).toMatchObject([{ viewId: 3 }]);
  });

  test('an editor change listener saves the newly applied revision', async () => {
    const requested: number[] = [];
    const h = await connected({
      save: async ({ revision }) => {
        requested.push(revision);
        return 'saved';
      },
    });
    const seen: unknown[] = [];
    let save: ReturnType<EditorConnection['save']> | undefined;
    h.viewer.on('change', ({ revision }) => {
      const snapshot = h.conn.state();
      seen.push([revision, snapshot.mirrorRevision, snapshot.connection.revision]);
      save = h.conn.save();
    });
    h.viewer.enterValue('4', B2);
    h.conn.receive(receipt(1, 1));
    expect(seen).toEqual([[1, 2, 2]]);
    expect(requested).toEqual([2]);
    expect(await save).toMatchObject({ ok: true, revision: 2 });
  });

  test('a change listener cannot send queued input against a missing revision', async () => {
    const h = await connected();
    h.viewer.on('change', () =>
      h.conn.receive({
        kind: 'invalidated',
        generation: GEN,
        revision: 3,
        invalidation: { scope: 'workbook' },
      })
    );
    h.viewer.enterValue('4', B2);
    h.viewer.enterValue('8', { row: 1, col: 2 });
    h.conn.receive(receipt(1, 1));
    expect(h.of('command').map((m) => m.baseRevision)).toEqual([1]);
    expect(h.conn.state()).toMatchObject({ mirror: 'diverged', unconfirmed: [{ inputId: 2 }] });
  });

  test('an unexpected transaction disables host saves and further commands', async () => {
    const writes: number[] = [];
    const h = await connected({
      save: async ({ revision }) => {
        writes.push(revision);
        return 'saved';
      },
    });
    const store = editingOf(h.viewer)!.target!.store;
    expect(
      store.transact(
        [{ op: 'setCellValue', sheet: 'Items', ref: 'C2', value: { type: 'number', value: 8 } }],
        { baseRevision: 0 }
      ).ok
    ).toBe(true);
    expect(await h.conn.save()).toMatchObject({ ok: false, code: 'mirror-diverged' });
    expect(h.viewer.enterValue('4', B2).ok).toBe(false);
    expect(h.conn.state().mirror).toBe('diverged');
    expect(writes).toEqual([]);
    expect(h.of('command')).toEqual([]);
  });

  for (const replace of [false, true]) {
    test(`a pick that ${replace ? 'succeeds' : 'fails'} keeps receipt order until release`, async () => {
      const h = await connected();
      h.viewer.enterValue('4', B2);
      const pick = openPickedWorkbook(h.viewer, replace ? QUANTITY : new Uint8Array([0]));
      expect(h.viewer.snapshot().status).toBe('loading');
      h.conn.receive(receipt(1, 1));
      await pick;
      expect(h.viewer.snapshot().status).toBe('ready');
      expect(h.conn.state()).toMatchObject({
        ended: replace ? 'document-replaced' : null,
        unconfirmed: [],
        mirrorRevision: 2,
      });
      expect(content(h.viewer)).toBe(replace ? '2' : '4');
    });
  }

  test('disconnect inside a send settles inputs before the final notification and clears timers', async () => {
    const m = await mount();
    const scheduler = new ManualScheduler();
    const r = connectEditor(m.viewer, {
      transport: {
        send(msg) {
          if (msg.kind === 'command') conn.disconnect();
        },
      },
      scheduler,
    });
    if (!r.ok) throw new Error(r.code);
    const conn: EditorConnection = r.connection;
    conn.receive(opened(1));
    const final: number[] = [];
    conn.subscribe(() => {
      const s = conn.state();
      if (s.ended) final.push(s.unconfirmed.length);
    });
    m.viewer.enterValue('4', B2);
    expect(final).toEqual([1]);
    expect(conn.state().unconfirmed).toHaveLength(1);
    expect(scheduler.timers.size).toBe(0);
    expect(m.viewer.snapshot().stale).toBe(false);
  });

  test('a send error keeps the same input for a new hello', async () => {
    const messages: ClientMessage[] = [];
    const h = await connected({
      transport: {
        send(msg) {
          messages.push(msg);
          if (messages.length === 2) throw new Error('channel closed');
        },
      },
    });
    expect(h.viewer.enterValue('4', B2).ok).toBe(true);
    expect(h.conn.state().connection.phase).toBe('offline');
    expect(h.scheduler.timers.size).toBe(0);
    h.conn.channelUp();
    h.conn.receive(opened(1));
    expect(messages.map((m) => m.kind)).toEqual(['hello', 'command', 'hello', 'command']);
    expect(messages[3]).toEqual(messages[1]);
    h.conn.receive(receipt(1, 1));
    expect(content(h.viewer)).toBe('4');
    expect(h.conn.state().pending).toHaveLength(0);
  });

  test('a save listener can invalidate the target before the host starts a save', async () => {
    const requests: number[] = [];
    const h = await connected({
      save: async ({ revision }) => {
        requests.push(revision);
        return 'saved';
      },
    });
    const stop = h.conn.subscribe(() => {
      if (h.conn.state().saving) {
        stop();
        h.viewer.enterValue('4', B2);
      }
    });
    expect(await h.conn.save()).toMatchObject({ ok: false, code: 'not-current' });
    expect(requests).toEqual([]);
  });
});

describe('connect', () => {
  test('nothing is sent before connect; connect sends one hello and binds the mirror', async () => {
    const h = await connected();
    expect(h.sent[0]).toEqual({
      kind: 'hello',
      textConversion: true,
      generation: null,
      lastRequestId: 0,
    });
    expect(h.conn.state()).toMatchObject({ mirror: 'in-step', mirrorRevision: 1, ended: null });
    expect(h.conn.state().connection.phase).toBe('online');
  });

  test('refuses an editor with edits or history, a second session and bad options', async () => {
    const m = await mount();
    const send = () => {};
    expect(connectEditor(m.viewer, {} as never)).toEqual({ ok: false, code: 'bad-options' });
    m.viewer.enterValue('3', B2);
    expect(connectEditor(m.viewer, { transport: { send } })).toEqual({
      ok: false,
      code: 'not-initial',
    });
    const h = await connected();
    expect(connectEditor(h.viewer, { transport: { send } })).toEqual({
      ok: false,
      code: 'already-connected',
    });
    const empty = createXlsxEditor({ fonts: FONTS });
    viewers.push(empty);
    expect(connectEditor(empty, { transport: { send } })).toEqual({ ok: false, code: 'not-ready' });
  });

  test('a writer that is not at the open revision makes the mirror diverge', async () => {
    const m = await mount();
    const r = connectEditor(m.viewer, {
      transport: { send: () => {} },
      scheduler: new ManualScheduler(),
    });
    if (!r.ok) throw new Error(r.code);
    r.connection.receive(opened(4, 3, [{ requestId: 3, baseRevision: 3 }]));
    expect(r.connection.state().mirror).toBe('diverged');
    expect(m.viewer.enterValue('3', B2).ok).toBe(false);
    expect(content(m.viewer)).toBe('2');
  });
});

describe('the mirror check', () => {
  test('a mismatched initial revision keeps the input before it can leave the editor', async () => {
    const m = await mount();
    let conn: EditorConnection | null = null;
    let commands = 0;
    const r = connectEditor(m.viewer, {
      scheduler: new ManualScheduler(),
      // The writer answers each command at once; it was at revision 4 when it opened.
      transport: {
        send: (msg) => {
          if (msg.kind === 'command') {
            commands++;
            conn?.receive(receipt(msg.requestId, 4));
          }
        },
      },
    });
    if (!r.ok) throw new Error(r.code);
    conn = r.connection;
    m.viewer.enterValue('3', B2);
    conn.receive(opened(4, 3, [{ requestId: 3, baseRevision: 3 }]));
    expect(conn.state().mirror).toBe('diverged');
    expect(commands).toBe(0);
    expect(conn.state().unconfirmed).toMatchObject([{ inputId: 1, reason: 'mirror-diverged' }]);
    expect(content(m.viewer)).toBe('2');
    expect(m.viewer.snapshot().revision).toBe(0);
  });

  for (const step of ['reconnect', 'refusal'] as const) {
    test(`a different revision on ${step} does not rebase waiting input`, async () => {
      const h = await connected();
      if (step === 'reconnect') h.conn.channelDown();
      else h.viewer.enterValue('3', B2);
      h.viewer.enterValue('4', B2);
      if (step === 'reconnect') {
        h.conn.channelUp();
        h.conn.receive(opened(2, 1, [{ requestId: 1, baseRevision: 1 }]));
      } else h.conn.receive(refused(1, 'stale-revision', 2));
      expect(h.conn.state().mirror).toBe('diverged');
      expect(h.conn.state().unconfirmed.at(-1)?.reason).toBe('mirror-diverged');
      expect(h.of('command').map((c) => c.baseRevision)).toEqual(step === 'reconnect' ? [] : [1]);
      expect(content(h.viewer)).toBe('2');
    });
  }

  test('a divergence keeps the queued inputs for the user and sends none of them', async () => {
    const h = await connected();
    h.viewer.enterValue('4', B2);
    h.viewer.enterValue('6', { row: 1, col: 2 });
    h.conn.receive({
      kind: 'invalidated',
      generation: GEN,
      revision: 3,
      invalidation: { scope: 'workbook' },
    });
    expect(h.conn.state().unconfirmed).toMatchObject([{ inputId: 2, reason: 'mirror-diverged' }]);
    expect(h.conn.state().pending).toMatchObject([{ inputId: 1, state: 'in-flight' }]);
    h.conn.receive(receipt(1, 1));
    expect(h.of('command').map((c) => c.requestId)).toEqual([1]);
    expect(h.conn.state().unconfirmed.map((u) => u.reason)).toEqual([
      'mirror-diverged',
      'not-mirrored',
    ]);
    expect(h.viewer.snapshot().revision).toBe(0);
  });
});

describe('the manual quantity case', () => {
  test('the formula bar sends the smallest op; the store takes it only with the receipt', async () => {
    const h = await connected();
    h.viewer.select(B2);
    expect(h.viewer.snapshot().stale).toBe(false);
    h.viewer.setEditText('4');
    expect(h.viewer.commitEdit().ok).toBe(true);
    expect(h.of('command')).toEqual([
      {
        kind: 'command',
        generation: GEN,
        requestId: 1,
        baseRevision: 1,
        command: expect.objectContaining({
          kind: 'edit',
          ops: [
            { op: 'setCellValue', sheet: 'Items', ref: 'B2', value: { type: 'number', value: 4 } },
          ],
        }),
      },
    ]);
    // Nothing local before the receipt, and the total is not shown as current. Undo shows as
    // available, as `undo` admits it: it goes after the waiting edit (`projectHistory`).
    expect(content(h.viewer)).toBe('2');
    expect(h.viewer.snapshot()).toMatchObject({ revision: 0, canUndo: true, stale: true });
    expect(h.conn.state().pending).toMatchObject([{ inputId: 1, state: 'in-flight' }]);
    h.conn.receive(receipt(1, 1));
    expect(content(h.viewer)).toBe('4');
    expect(h.viewer.snapshot()).toMatchObject({ revision: 1, canUndo: true, stale: true });
    expect(h.conn.state()).toMatchObject({ mirrorRevision: 2, pending: [], unconfirmed: [] });
  });

  for (const route of ['formula-bar', 'grid', 'command']) {
    for (const [at, restored] of [
      [B2, '2'],
      [{ row: 2, col: 1 }, ''],
    ] as const) {
      test(`${route} can restore "${restored}" before the first receipt`, async () => {
        const h = await connected();
        h.viewer.select(at);
        for (const text of ['4', restored]) {
          if (route === 'command') expect(h.viewer.enterValue(text, at).ok).toBe(true);
          else {
            if (route === 'formula-bar') h.viewer.setEditText(text);
            else h.viewer.beginEdit(text);
            expect(h.viewer.commitEdit().ok).toBe(true);
          }
        }
        expect(h.conn.state().pending).toHaveLength(2);
        h.conn.receive(receipt(1, 1));
        expect(h.of('command').at(-1)).toMatchObject({ requestId: 2, baseRevision: 2 });
        h.conn.receive(receipt(2, 2));
        expect(content(h.viewer, at)).toBe(restored);
        expect(h.conn.state()).toMatchObject({ pending: [], unconfirmed: [] });
      });
    }
  }

  test('an untouched draft cannot restore the old value after a receipt', async () => {
    const h = await connected();
    h.viewer.select(B2);
    h.viewer.enterValue('4', B2);
    h.viewer.beginEdit();
    h.conn.receive(receipt(1, 1));
    expect(h.viewer.commitEdit().ok).toBe(true);
    expect(h.of('command')).toHaveLength(1);
    expect(content(h.viewer)).toBe('4');
  });

  for (const close of ['save', 'slices', 'move', 'detach'] as const) {
    for (const changed of [false, true]) {
      test(`disconnect then ${close} with a ${changed ? 'changed' : 'pristine'} draft preserves the intended value`, async () => {
        const h = await connected();
        h.viewer.select(B2);
        h.viewer.enterValue('4', B2);
        h.viewer.beginEdit(changed ? '7' : undefined);
        h.conn.receive(receipt(1, 1));
        expect(h.viewer.snapshot().activeCell?.content).toBe('4');
        h.conn.disconnect();
        if (close === 'move') h.viewer.select({ row: 1, col: 2 });
        if (close === 'detach') h.viewer.detach();
        const bytes = close === 'slices' ? (await h.viewer.saveInTasks())?.bytes : h.viewer.save();
        expect(bytes).toBeInstanceOf(Uint8Array);
        expect(content((await mount(bytes!)).viewer)).toBe(changed ? '7' : '4');
      });
    }
  }

  test('the grid cell editor takes the same route', async () => {
    const h = await connected();
    h.viewer.select(B2);
    h.viewer.beginEdit('7');
    const Key = (h.win as unknown as { KeyboardEvent: typeof KeyboardEvent }).KeyboardEvent;
    h.input.dispatchEvent(new Key('keydown', { key: 'Enter', bubbles: true }));
    expect(h.of('command').length).toBe(1);
    expect(h.of('command')[0]!.command).toMatchObject({
      ops: [{ ref: 'B2', value: { type: 'number', value: 7 } }],
    });
    expect(content(h.viewer)).toBe('2');
    h.conn.receive(receipt(1, 1));
    expect(content(h.viewer)).toBe('7');
  });

  test('a refusal of the writer keeps the input for the user and the store unchanged', async () => {
    const h = await connected();
    h.viewer.enterValue('9', B2);
    h.conn.receive(refused(1, 'store-refused'));
    expect(content(h.viewer)).toBe('2');
    expect(h.viewer.snapshot()).toMatchObject({ revision: 0, stale: false });
    expect(h.conn.state().unconfirmed).toMatchObject([{ inputId: 1, reason: 'store-refused' }]);
    expect(h.conn.cancel(1)).toBe(true);
    expect(h.conn.state().unconfirmed).toEqual([]);
  });

  test('a duplicate or late receipt applies nothing twice', async () => {
    const h = await connected();
    h.viewer.enterValue('4', B2);
    h.conn.receive(receipt(1, 1));
    h.conn.receive(receipt(1, 1, true));
    h.conn.receive(receipt(1, 1));
    expect(h.viewer.snapshot().revision).toBe(1);
    expect(h.conn.state().mirrorRevision).toBe(2);
  });

  test('input while offline waits, and goes after the next open', async () => {
    const h = await connected();
    h.conn.channelDown();
    h.viewer.enterValue('5', B2);
    expect(h.of('command').length).toBe(0);
    expect(h.viewer.snapshot().stale).toBe(true);
    h.conn.channelUp();
    h.conn.receive(opened(1));
    expect(h.of('command').at(-1)).toMatchObject({ requestId: 1, baseRevision: 1 });
    h.conn.receive(receipt(1, 1));
    expect(content(h.viewer)).toBe('5');
  });

  test('a host that answers inside send applies each receipt once, in order', async () => {
    let conn: EditorConnection | null = null;
    let revision = 1;
    const m = await mount();
    const r = connectEditor(m.viewer, {
      scheduler: new ManualScheduler(),
      transport: {
        send: (msg) => {
          if (msg.kind === 'hello') conn?.receive(opened(revision));
          if (msg.kind === 'command') conn?.receive(receipt(msg.requestId, revision++));
        },
      },
    });
    if (!r.ok) throw new Error(r.code);
    conn = r.connection;
    conn.channelDown();
    conn.channelUp();
    m.viewer.enterValue('3', B2);
    m.viewer.enterValue('4', { row: 1, col: 2 });
    expect(content(m.viewer)).toBe('3');
    expect(content(m.viewer, { row: 1, col: 2 })).toBe('4');
    expect(m.viewer.snapshot().revision).toBe(2);
    expect(conn.state()).toMatchObject({ mirror: 'in-step', mirrorRevision: 3 });
  });
});

describe('undo and redo', () => {
  test('go to the writer, and step the store after their receipts', async () => {
    const h = await connected();
    h.viewer.enterValue('4', B2);
    h.conn.receive(receipt(1, 1));
    h.viewer.select(B2);
    expect(h.viewer.undo().ok).toBe(true);
    expect(h.of('command').at(-1)).toMatchObject({ requestId: 2, command: { kind: 'undo' } });
    expect(content(h.viewer)).toBe('4');
    h.conn.receive(receipt(2, 2));
    expect(content(h.viewer)).toBe('2');
    expect(h.viewer.snapshot()).toMatchObject({ canUndo: false, canRedo: true });
    expect(h.viewer.redo().ok).toBe(true);
    h.conn.receive(receipt(3, 3));
    expect(content(h.viewer)).toBe('4');
    expect(h.conn.state().mirrorRevision).toBe(4);
  });

  test('an undo of a waiting edit goes after it; with nothing to undo it is refused', async () => {
    const h = await connected();
    expect(h.viewer.undo().ok).toBe(false);
    h.viewer.enterValue('4', B2);
    expect(h.viewer.undo().ok).toBe(true);
    h.conn.receive(receipt(1, 1));
    h.conn.receive(receipt(2, 2));
    expect(content(h.viewer)).toBe('2');
    expect(h.viewer.snapshot().revision).toBe(2);
  });

  for (const outcome of ['cancel', 'refuse', 'unchanged']) {
    test(`${outcome} leaves the earlier edit in place and holds dependent history`, async () => {
      const h = await connected();
      h.viewer.enterValue('3', B2);
      h.conn.receive(receipt(1, 1));
      if (outcome === 'cancel') h.conn.channelDown();
      h.viewer.enterValue('4', B2);
      expect(h.viewer.undo().ok).toBe(true);
      expect(h.viewer.redo().ok).toBe(true);
      if (outcome === 'cancel') {
        expect(h.conn.cancel(2)).toBe(true);
        h.conn.channelUp();
        h.conn.receive(opened(2, 1, [{ requestId: 1, baseRevision: 1 }]));
      } else if (outcome === 'refuse') h.conn.receive(refused(2, 'store-refused', 2));
      else h.conn.receive(receipt(2, 2, false, 'no-op'));
      expect(content(h.viewer)).toBe('3');
      expect(h.of('command').every((c) => c.command.kind === 'edit')).toBe(true);
      expect(
        h.conn
          .state()
          .unconfirmed.slice(-2)
          .map((i) => i.reason)
      ).toEqual(['history-base-changed', 'history-base-changed']);
    });
  }

  test('restore the current value while the prior edit is being undone', async () => {
    const h = await connected();
    h.viewer.enterValue('4', B2);
    h.conn.receive(receipt(1, 1));
    expect(h.viewer.undo().ok).toBe(true);
    h.viewer.enterValue('4', B2);
    h.conn.receive(receipt(2, 2));
    expect(content(h.viewer)).toBe('2');
    h.conn.receive(receipt(3, 3));
    expect(content(h.viewer)).toBe('4');
  });

  test('a no-op undo on the writer leaves the store', async () => {
    const h = await connected();
    h.viewer.enterValue('4', B2);
    h.viewer.undo();
    h.conn.receive(receipt(1, 1));
    h.conn.receive(receipt(2, 2, false, 'no-op'));
    expect(content(h.viewer)).toBe('4');
    expect(h.conn.state().mirror).toBe('in-step');
  });
});

describe('clearing connected values', () => {
  test('the receipt clears only the selected cells and undo restores them', async () => {
    const h = await connected();
    h.viewer.select(B2, { row: 1, col: 2 });
    expect(h.viewer.clearValues().ok).toBe(true);
    expect(h.of('command')[0]).toMatchObject({
      command: { kind: 'edit', ops: [{ op: 'clearValues', sheet: 'Items', ref: 'B2:C2' }] },
    });
    expect(content(h.viewer)).toBe('2');
    h.conn.receive(receipt(1, 1));
    expect(content(h.viewer)).toBe('');
    expect(content(h.viewer, { row: 1, col: 2 })).toBe('');
    expect(content(h.viewer, { row: 1, col: 0 })).toBe('Pen');
    h.viewer.undo();
    expect(content(h.viewer)).toBe('');
    h.conn.receive(receipt(2, 2));
    expect(content(h.viewer)).toBe('2');
    expect(content(h.viewer, { row: 1, col: 2 })).toBe('5');
  });
  test('a refused clear preserves the input and the mirror', async () => {
    const h = await connected();
    h.viewer.select(B2);
    expect(h.viewer.clearValues().ok).toBe(true);
    h.conn.receive(refused(1, 'not-editable'));
    expect(content(h.viewer)).toBe('2');
    expect(h.viewer.snapshot().revision).toBe(0);
  });
});

describe('refused modes', () => {
  test('a typed form that adds a number format and a format are refused unsent', async () => {
    const h = await connected();
    h.viewer.select(B2);
    for (const r of [h.viewer.enterValue('12%', B2), h.viewer.applyFormat({ bold: true })]) {
      expect(r.ok).toBe(false);
      expect(!r.ok && r.refusal).toMatchObject({
        code: 'not-editable',
        detail: 'connected-unsupported',
      });
    }
    expect(h.of('command')).toEqual([]);
    expect(h.conn.state().refusal).toBe('connected-unsupported');
    expect(h.viewer.snapshot().revision).toBe(0);
  });

  test('a local save is refused while connected', async () => {
    const h = await connected();
    expect(h.viewer.save()).toBeNull();
    expect(h.viewer.snapshot().refusal).toMatchObject({ code: 'save-failed', detail: 'connected' });
    expect(await h.viewer.saveInTasks()).toBeNull();
  });

  test('another revision of the writer makes the mirror diverge; edits are refused', async () => {
    const h = await connected();
    h.conn.receive({
      kind: 'invalidated',
      generation: GEN,
      revision: 3,
      invalidation: { scope: 'workbook' },
    });
    expect(h.conn.state().mirror).toBe('diverged');
    const r = h.viewer.enterValue('4', B2);
    expect(!r.ok && r.refusal.detail).toBe('mirror-diverged');
    expect(connectedResultsOf(h.viewer)).toBeNull();
  });

  test('another open of the workbook keeps queued input for the user, unsent', async () => {
    const h = await connected();
    h.viewer.enterValue('4', B2);
    h.viewer.enterValue('6', { row: 1, col: 2 });
    h.conn.channelDown();
    h.conn.channelUp();
    h.conn.receive(opened(1, 0, [], GEN2));
    expect(h.conn.state().mirror).toBe('diverged');
    expect(h.conn.state().unconfirmed.map((u) => u.reason)).toEqual([
      'generation-changed',
      'generation-changed',
    ]);
    expect(h.viewer.snapshot().revision).toBe(0);
  });
});

describe('results', () => {
  test('a disconnect retires the last view and discards pages in flight', async () => {
    const h = await connected();
    h.conn.setView('Items', { top: 0, left: 0, bottom: 3, right: 3 });
    h.conn.receive({
      kind: 'calculation',
      generation: GEN,
      revision: 1,
      runId: 1,
      state: 'current',
    });
    const cell = { row: 1, col: 3, text: '10', state: 'current' as const };
    const first = h.of('view').at(-1)!.viewId;
    h.conn.receive(page(first, 1, 1, 0, true, [cell]));
    expect(connectedResultsOf(h.viewer)?.current).toBe(true);
    h.conn.channelDown();
    expect(connectedResultsOf(h.viewer)?.current).toBe(false);
    expect(h.conn.state().connection.view).toBe('stale');
    h.conn.channelUp();
    h.conn.receive({ ...opened(1), calculation: 'current' });
    expect(connectedResultsOf(h.viewer)?.current).toBe(false);
    h.conn.receive(page(first, 1, 1, 0, true, [cell]));
    expect(connectedResultsOf(h.viewer)?.current).toBe(false);
    h.conn.receive(page(h.of('view').at(-1)!.viewId, 1, 1, 0, true, [cell]));
    expect(connectedResultsOf(h.viewer)?.current).toBe(true);
  });

  test('manual calculation and save refuse a pending edit or draft', async () => {
    let calls = 0;
    const h = await connected({
      save: async () => {
        calls++;
        return 'saved';
      },
    });
    h.viewer.select(B2);
    h.viewer.setEditText('7');
    for (let i = 0; i < 2; i++) {
      expect(h.conn.calculate()).toEqual({ ok: false, code: 'pending-input' });
      expect(await h.conn.save()).toMatchObject({ ok: false, code: 'pending-input' });
      if (!i) expect(h.viewer.commitEdit().ok).toBe(true);
    }
    expect(calls).toBe(0);
    expect(h.of('calculate')).toHaveLength(0);
    h.conn.receive(receipt(1, 1));
    expect(h.conn.calculate()).toEqual({ ok: true });
    expect(h.of('calculate').at(-1)?.revision).toBe(2);
    expect(await h.conn.save()).toMatchObject({ ok: true, revision: 2 });
    expect(calls).toBe(1);
  });

  test('a new draft while saving makes the saved revision obsolete', async () => {
    const h = await connected({ save: async () => 'saved' });
    const saving = h.conn.save();
    h.viewer.select(B2);
    h.viewer.setEditText('7');
    expect(await saving).toMatchObject({ ok: false, code: 'not-current', revision: 1 });
  });
  test('a view of the mirror revision only; a late page never overwrites a newer result', async () => {
    const h = await connected();
    expect(h.conn.setView('Items', { top: 0, left: 0, bottom: 9, right: 4 })).toEqual({ ok: true });
    expect(h.of('view').at(-1)).toMatchObject({ revision: 1, viewId: 1, credit: 4 });
    h.conn.receive(page(1, 1, 0, 0, true, [{ row: 1, col: 3, text: '10', state: 'stored' }]));
    let results = connectedResultsOf(h.viewer)!;
    expect(results).toMatchObject({ revision: 1, state: 'stored', current: false });
    expect(results.cell('Items', 1, 3)?.text).toBe('10');
    expect(results.input?.('Items', 1, 1)).toBe(true);
    expect(results.input?.('Items', 1, 3)).toBe(false);
    expect(results.input?.('Items', 3, 6)).toBe(false);
    expect(results.input?.('Items', 6, 3)).toBe(true);
    expect(results.input?.('Other', 1, 1)).toBe(false);
    expect(results.input?.('Items', 19, 1)).toBe(false);
    h.viewer.enterValue('4', B2);
    expect(connectedResultsOf(h.viewer)?.current).toBe(false);
    h.conn.receive(receipt(1, 1));
    // The view of revision 1 is not a result of revision 2.
    expect(connectedResultsOf(h.viewer)).toBeNull();
    h.conn.receive(page(1, 1, 0, 0, true, [{ row: 1, col: 3, text: '10', state: 'stored' }]));
    expect(connectedResultsOf(h.viewer)).toBeNull();
    h.conn.receive({
      kind: 'calculation',
      generation: GEN,
      revision: 2,
      runId: 1,
      state: 'current',
    });
    const view = h.of('view').at(-1)!;
    expect(view.revision).toBe(2);
    h.conn.receive(
      page(view.viewId, 2, 1, 0, true, [{ row: 1, col: 3, text: '20', state: 'current' }])
    );
    results = connectedResultsOf(h.viewer)!;
    expect(results).toMatchObject({ revision: 2, runId: 1, state: 'current', current: true });
    expect(results.cell('Items', 1, 3)?.text).toBe('20');
    expect(results.cell('Other', 1, 3)).toBeUndefined();
    // The store never takes results: the stored total stays.
    expect(content(h.viewer, { row: 1, col: 3 })).toBe('=B2*C2');
  });

  test('a view past the bound, of no sheet or of a bad range is refused', async () => {
    const h = await connected();
    expect(h.conn.setView('Items', { top: 0, left: 0, bottom: 999, right: 999 }).ok).toBe(false);
    expect(h.conn.setView('Nope', { top: 0, left: 0, bottom: 1, right: 1 }).ok).toBe(false);
    expect(h.conn.setView('Items', { top: 2, left: 0, bottom: 1, right: 1 }).ok).toBe(false);
    expect(h.of('view')).toEqual([]);
  });

  test('a calculation is asked for explicitly, and refused offline', async () => {
    const h = await connected();
    expect(h.conn.calculate()).toEqual({ ok: true });
    expect(h.of('calculate')).toEqual([
      { kind: 'calculate', generation: GEN, revision: 1, scope: { kind: 'workbook' } },
    ]);
    h.conn.channelDown();
    expect(h.conn.calculate()).toEqual({ ok: false, code: 'offline' });
  });
});

describe('host save', () => {
  test('saves the mirror revision through the port; refuses without it or with waiting input', async () => {
    const plain = await connected();
    expect(await plain.conn.save()).toEqual({
      ok: false,
      code: 'save-unavailable',
      revision: null,
    });
    const asked: unknown[] = [];
    const h = await connected({ save: async (at) => (asked.push(at), 'saved') });
    h.viewer.enterValue('4', B2);
    expect(await h.conn.save()).toEqual({ ok: false, code: 'pending-input', revision: null });
    h.conn.receive(receipt(1, 1));
    expect(await h.conn.save()).toEqual({ ok: true, outcome: 'saved', revision: 2 });
    expect(asked).toEqual([{ generation: GEN, revision: 2 }]);
  });

  test('a second save while one runs, a thrown port and an odd answer are refused', async () => {
    let release: (v: 'saved') => void = () => {};
    const h = await connected({ save: () => new Promise((resolve) => (release = resolve)) });
    const first = h.conn.save();
    expect(h.conn.state().saving).toBe(true);
    expect(await h.conn.save()).toMatchObject({ ok: false, code: 'save-running' });
    release('saved');
    expect(await first).toMatchObject({ ok: true });
    const t = await connected({
      save: () => {
        throw new Error('down');
      },
    });
    expect(await t.conn.save()).toMatchObject({ ok: false, code: 'save-failed' });
    const odd = await connected({ save: async () => 'maybe' as never });
    expect(await odd.conn.save()).toMatchObject({ ok: false, code: 'save-failed' });
  });

  test('a save that ends after another workbook opened is not current', async () => {
    let release: (v: 'saved') => void = () => {};
    const h = await connected({ save: () => new Promise((resolve) => (release = resolve)) });
    const saving = h.conn.save();
    await h.viewer.load(OTHER);
    release('saved');
    expect(await saving).toEqual({ ok: false, code: 'not-current', revision: 1 });
    expect(h.conn.state().ended).toBe('document-replaced');
  });

  test('a save that ends after the mirror moved is not current', async () => {
    let release: (v: 'saved') => void = () => {};
    const h = await connected({ save: () => new Promise((resolve) => (release = resolve)) });
    const saving = h.conn.save();
    h.viewer.enterValue('4', B2);
    h.conn.receive(receipt(1, 1));
    release('saved');
    expect(await saving).toEqual({ ok: false, code: 'not-current', revision: 1 });
  });
});

describe('the end of a session', () => {
  test('another workbook ends it; waiting input stays for the user and later edits are local', async () => {
    const h = await connected();
    h.viewer.enterValue('4', B2);
    await h.viewer.load(OTHER);
    expect(h.conn.state()).toMatchObject({ ended: 'document-replaced' });
    expect(h.conn.state().unconfirmed).toMatchObject([{ inputId: 1, reason: 'document-replaced' }]);
    const sent = h.sent.length;
    h.conn.receive(receipt(1, 1));
    expect(h.viewer.enterValue('8', { row: 0, col: 0 }).ok).toBe(true);
    expect(h.viewer.snapshot().revision).toBe(1);
    expect(h.sent.length).toBe(sent);
  });

  test('disconnect makes the editor standalone again and sends no more', async () => {
    const h = await connected();
    h.viewer.enterValue('4', B2);
    h.conn.disconnect();
    expect(h.conn.state().ended).toBe('disconnected');
    expect(h.conn.state().unconfirmed).toMatchObject([{ inputId: 1, reason: 'disconnected' }]);
    const sent = h.sent.length;
    h.scheduler.advance(60_000);
    expect(h.sent.length).toBe(sent);
    expect(h.viewer.enterValue('6', B2).ok).toBe(true);
    expect(content(h.viewer)).toBe('6');
    expect(h.viewer.save()).not.toBeNull();
    expect(h.scheduler.timers.size).toBe(0);
  });

  test('a destroyed editor stops its timer without waiting for another call', async () => {
    const h = await connected();
    h.viewer.enterValue('4', B2);
    h.viewer.destroy();
    h.scheduler.advance(3000);
    expect(h.of('command')).toHaveLength(1);
    h.conn.receive(receipt(1, 1));
    expect(h.conn.state().ended).toBe('document-replaced');
  });
});
