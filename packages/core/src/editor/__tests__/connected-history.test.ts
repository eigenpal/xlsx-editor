// Connected undo and redo while commands wait (server task 5.1). The mirror store applies a
// command only on its receipt, so its history lags behind what the user sent. One projection
// of the waiting commands (`projectHistory`) admits a step and shows Undo and Redo, so the
// toolbar and the API agree. The cases: an undo after a waiting redo, a redo after a waiting
// edit, two undos of one edit, refusals that keep the history, a no-op receipt, a cancelled
// command in flight, and the limit of the undo stack. The unit cases compare the projection
// with a model that keeps the entries themselves, the fault control of a count that ignores the
// waiting commands. Synthetic workbook, in-memory transport, manual scheduler.

import { afterEach, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { Window } from 'happy-dom';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import {
  connectEditor,
  createXlsxEditor,
  type ClientMessage,
  type EditorConnection,
  type XlsxEditorInstance,
} from '../index.ts';
import { editingOf } from '../editing-registry.ts';
import { projectHistory, type HistoryCommand, type WaitingCommand } from '../connected-history.ts';
import { historyDepth } from '../../store/store/history-depth.ts';
import { toolbarCommandState } from '../toolbar-commands.ts';
import { flushEditor } from './flush-editor.ts';
import { GEN, ManualScheduler, opened, receipt } from '../connection/__tests__/harness.ts';
import type { FontSource } from '../../layout/index.ts';

const fontsDir = join(
  dirname(Bun.resolveSync('@docx-editor.dev/fonts/package.json', import.meta.dir)),
  'assets'
);
const FONTS: FontSource[] = [
  {
    family: 'Carlito',
    bold: false,
    italic: false,
    bytes: new Uint8Array(readFileSync(join(fontsDir, 'Carlito-Regular.ttf'))),
    origin: 'substitute',
  },
];

const QUANTITY = buildXlsx({
  sheets: [
    {
      name: 'Items',
      rows: row(1, [c('A1', 'Item'), c('B1', 'Quantity')]) + row(2, [c('A2', 'Pen'), c('B2', 2)]),
    },
  ],
});

let viewers: XlsxEditorInstance[] = [];
afterEach(() => {
  for (const v of viewers) v.destroy();
  viewers = [];
});

const B2 = { row: 1, col: 1 };

/** An editor connected to an in-memory host, with the writer at its open revision. */
async function connected() {
  const win = new Window();
  const doc = win.document as unknown as Document;
  const host = doc.createElement('div');
  doc.body.appendChild(host);
  const viewer = createXlsxEditor({ fonts: FONTS });
  viewers.push(viewer);
  viewer.attach(host);
  const scroller = host.querySelector('.xlsx-scroller') as HTMLElement;
  Object.defineProperty(scroller, 'clientWidth', { get: () => 800 });
  Object.defineProperty(scroller, 'clientHeight', { get: () => 400 });
  await viewer.load(QUANTITY);
  flushEditor(viewer);
  const sent: ClientMessage[] = [];
  const r = connectEditor(viewer, {
    transport: { send: (msg) => sent.push(msg) },
    scheduler: new ManualScheduler(),
  });
  if (!r.ok) throw new Error(r.code);
  const conn: EditorConnection = r.connection;
  conn.receive(opened(1));
  const commands = () =>
    sent.flatMap((m) => (m.kind === 'command' ? [m.command.kind as HistoryCommand] : []));
  const content = () => {
    viewer.select(B2);
    return viewer.snapshot().activeCell?.content;
  };
  const menu = () => {
    flushEditor(viewer);
    const s = viewer.snapshot();
    return [
      toolbarCommandState(s, 'history.undo').enabled,
      toolbarCommandState(s, 'history.redo').enabled,
    ];
  };
  const store = () => editingOf(viewer)!.target!.store;
  const pending = () => conn.state().pending.map((p) => p.command.kind);
  return { viewer, conn, commands, content, menu, store, pending };
}

type Session = Awaited<ReturnType<typeof connected>>;

/** B2 = 4 accepted, then its undo accepted: B2 shows 2, with one redo step. */
async function undone(): Promise<Session> {
  const h = await connected();
  expect(h.viewer.enterValue('4', B2).ok).toBe(true);
  h.conn.receive(receipt(1, 1));
  expect(h.viewer.undo().ok).toBe(true);
  h.conn.receive(receipt(2, 2));
  expect(h.content()).toBe('2');
  expect(historyDepth(h.store())).toMatchObject({ undo: 0, redo: 1 });
  return h;
}

const refused = (requestId: number, code: string, revision: number) => ({
  kind: 'refused',
  generation: GEN,
  requestId,
  code,
  revision,
});

describe('projectHistory', () => {
  const at = (undo: number, redo: number, limit = 200) => ({ undo, redo, limit });
  const w = (...kinds: HistoryCommand[]): WaitingCommand[] =>
    kinds.map((kind) => ({ kind, uncertain: false }));

  test('each waiting command moves the depths as the store would', () => {
    expect(projectHistory(at(0, 0), [])).toEqual({ undo: 0, redo: 0 });
    expect(projectHistory(at(0, 0), w('edit'))).toEqual({ undo: 1, redo: 0 });
    expect(projectHistory(at(0, 1), w('redo', 'undo'))).toEqual({ undo: 0, redo: 1 });
    expect(projectHistory(at(0, 1), w('edit'))).toEqual({ undo: 1, redo: 0 });
    expect(projectHistory(at(1, 0), w('undo', 'undo'))).toEqual({ undo: 0, redo: 1 });
    expect(projectHistory(at(0, 0), w('undo', 'redo'))).toEqual({ undo: 0, redo: 0 });
  });

  test('the undo stack keeps at most its limit of entries', () => {
    expect(projectHistory(at(3, 0, 3), w('edit', 'edit'))).toEqual({ undo: 3, redo: 0 });
    expect(projectHistory(at(3, 1, 3), w('redo'))).toEqual({ undo: 3, redo: 0 });
    expect(projectHistory(at(9, 0, 3), [])).toEqual({ undo: 3, redo: 0 });
  });

  test('depths that are not counts count as 0', () => {
    for (const bad of [-1, 0.5, Number.NaN, Number.POSITIVE_INFINITY])
      expect(projectHistory(at(bad, bad, 200), w('undo', 'redo'))).toEqual({ undo: 0, redo: 0 });
    expect(projectHistory(at(2, 2, Number.NaN), w('edit'))).toEqual({ undo: 0, redo: 0 });
  });

  test('a cancelled command in flight counts only for a step that holds both ways', () => {
    const cancelled = (kind: HistoryCommand) => [{ kind, uncertain: true }];
    // An edit that may not land: no undo of it, and the old redo may already be gone.
    expect(projectHistory(at(0, 1), cancelled('edit'))).toEqual({ undo: 0, redo: 0 });
    // An undo that may not land: no redo of it.
    expect(projectHistory(at(1, 0), cancelled('undo'))).toEqual({ undo: 0, redo: 0 });
    expect(projectHistory(at(2, 0), cancelled('undo'))).toEqual({ undo: 1, redo: 0 });
  });

  test('fault control: equal to a model that keeps the entries, unlike the store depths alone', () => {
    let seed = 7;
    const next = () => ((seed = (seed * 1103515245 + 12345) % 2 ** 31) / 2 ** 31) * 3;
    const kinds: HistoryCommand[] = ['edit', 'undo', 'redo'];
    let differs = 0;
    for (let round = 0; round < 500; round += 1) {
      const limit = 1 + Math.floor(next() * 2);
      const undo = Array.from({ length: Math.floor(next()) }, (_, i) => i);
      const redo = Array.from({ length: Math.floor(next()) }, (_, i) => 100 + i);
      const waiting = Array.from(
        { length: Math.floor(next() * 3) },
        () => kinds[Math.floor(next())]!
      );
      const u = undo.slice(-limit);
      const r = [...redo];
      for (const kind of waiting) {
        if (kind === 'edit') {
          u.push(round);
          r.length = 0;
        } else if (kind === 'undo' && u.length > 0) r.push(u.pop()!);
        else if (kind === 'redo' && r.length > 0) u.push(r.pop()!);
        if (u.length > limit) u.shift();
      }
      const depth = { undo: undo.length, redo: redo.length, limit };
      expect(projectHistory(depth, w(...waiting))).toEqual({ undo: u.length, redo: r.length });
      // The rule this replaces: the store's depths, with no waiting command.
      if (u.length > 0 !== undo.length > 0 || r.length > 0 !== redo.length > 0) differs += 1;
    }
    expect(differs).toBeGreaterThan(50);
  });
});

describe('connected undo and redo admit by the waiting commands', () => {
  test('an undo after a waiting redo reverses the restored edit', async () => {
    const h = await undone();
    expect(h.viewer.redo().ok).toBe(true);
    expect(h.viewer.undo().ok).toBe(true);
    expect(h.pending()).toEqual(['redo', 'undo']);
    h.conn.receive(receipt(3, 3));
    expect(h.content()).toBe('4');
    h.conn.receive(receipt(4, 4));
    expect(h.content()).toBe('2');
    expect(historyDepth(h.store())).toMatchObject({ undo: 0, redo: 1 });
  });

  test('a redo after a waiting edit is refused, sends nothing, and keeps the history', async () => {
    const h = await undone();
    expect(h.viewer.enterValue('7', B2).ok).toBe(true);
    expect(h.menu()).toEqual([true, false]);
    const sent = h.commands().length;
    expect(h.viewer.redo()).toEqual({ ok: false, refusal: { code: 'nothing-to-redo' } });
    expect(h.commands().length).toBe(sent);
    // The mirror keeps its redo step until the edit lands.
    expect(historyDepth(h.store())).toMatchObject({ undo: 0, redo: 1 });
    h.conn.receive(receipt(3, 3));
    expect(h.content()).toBe('7');
    expect(historyDepth(h.store())).toMatchObject({ undo: 1, redo: 0 });
    expect(h.menu()).toEqual([true, false]);
  });

  test('a second undo of one applied edit is refused and sends nothing', async () => {
    const h = await connected();
    expect(h.viewer.enterValue('4', B2).ok).toBe(true);
    h.conn.receive(receipt(1, 1));
    expect(h.viewer.undo().ok).toBe(true);
    expect(h.viewer.undo()).toEqual({ ok: false, refusal: { code: 'nothing-to-undo' } });
    expect(h.commands()).toEqual(['edit', 'undo']);
    expect(h.menu()).toEqual([false, true]);
  });

  test('the toolbar shows the steps that the API admits while commands wait', async () => {
    const h = await connected();
    expect(h.menu()).toEqual([false, false]);
    expect(h.viewer.enterValue('4', B2).ok).toBe(true);
    expect(h.menu()).toEqual([true, false]);
    expect(h.viewer.undo().ok).toBe(true);
    expect(h.menu()).toEqual([false, true]);
    expect(h.viewer.redo().ok).toBe(true);
    expect(h.menu()).toEqual([true, false]);
    expect(h.pending()).toEqual(['edit', 'undo', 'redo']);
    for (let i = 1; i <= 3; i += 1) h.conn.receive(receipt(i, i));
    expect(h.content()).toBe('4');
    expect(h.menu()).toEqual([true, false]);
    expect(h.pending()).toEqual([]);
  });

  test('a refused undo leaves the history as the mirror holds it', async () => {
    const h = await connected();
    expect(h.viewer.enterValue('4', B2).ok).toBe(true);
    h.conn.receive(receipt(1, 1));
    expect(h.viewer.undo().ok).toBe(true);
    expect(h.menu()).toEqual([false, true]);
    h.conn.receive(refused(2, 'store-refused', 2));
    expect(h.pending()).toEqual([]);
    expect(h.content()).toBe('4');
    expect(historyDepth(h.store())).toMatchObject({ undo: 1, redo: 0 });
    expect(h.menu()).toEqual([true, false]);
    expect(h.viewer.redo()).toEqual({ ok: false, refusal: { code: 'nothing-to-redo' } });
  });

  test('a no-op receipt of an undo changes no history', async () => {
    const h = await connected();
    expect(h.viewer.enterValue('4', B2).ok).toBe(true);
    h.conn.receive(receipt(1, 1));
    expect(h.viewer.undo().ok).toBe(true);
    h.conn.receive(receipt(2, 2, false, 'no-op'));
    expect(h.pending()).toEqual([]);
    expect(h.content()).toBe('4');
    expect(h.menu()).toEqual([true, false]);
  });

  test('a cancelled edit in flight admits no undo of it until its outcome is known', async () => {
    const h = await connected();
    expect(h.viewer.enterValue('4', B2).ok).toBe(true);
    const [input] = h.conn.state().pending;
    expect(input).toMatchObject({ state: 'in-flight' });
    h.conn.cancel(input!.inputId);
    expect(h.conn.state().pending).toMatchObject([{ cancelRequested: true }]);
    expect(h.menu()).toEqual([false, false]);
    expect(h.viewer.undo()).toEqual({ ok: false, refusal: { code: 'nothing-to-undo' } });
    // The edit landed after all: its undo is admitted now.
    h.conn.receive(receipt(1, 1));
    expect(h.content()).toBe('4');
    expect(h.menu()).toEqual([true, false]);
    expect(h.viewer.undo().ok).toBe(true);
  });
});
