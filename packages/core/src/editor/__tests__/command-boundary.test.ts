// The command boundary of the editor (`command-boundary.ts`): the listeners hear a change only
// after the command that made it returns, once for the settled state, and a command that a
// listener issues runs after that command, on the state that the listener heard. The cases here
// are a draft over the formula bar, a clear, an undo and a redo that close an unchanged edit, a
// key and a toolbar command that commit an open edit, a load, a destroy inside a command, a
// command that throws, a listener that throws, a listener that changes the editor each time it
// hears, and repeated undo and redo steps.

import { afterEach, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { Window } from 'happy-dom';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { createXlsxEditor, runToolbarCommand, type XlsxEditorInstance } from '../index.ts';
import { CommandBoundary, editorCommand, guardCommands } from '../command-boundary.ts';
import { flushEditor } from './flush-editor.ts';
import { gridClipboardHandled } from '../clipboard-events.ts';
import { CellEditing, type EditingHost } from '../cell-editing.ts';
import { FormulaCautions } from '../formula-caution.ts';
import type { FontSource } from '../../layout/index.ts';
import { EN_US } from '../../cascade/index.ts';
import { readXlsx, WorkbookDocumentStore, workbookIndex } from '../../store/index.ts';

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

/** First (A1 = 1, B1 = 11) and Second (A1 = 2, B1 = 22). */
const twoSheets = () =>
  buildXlsx({
    sheets: [
      { name: 'First', rows: row(1, [c('A1', 1), c('B1', 11)]) },
      { name: 'Second', rows: row(1, [c('A1', 2), c('B1', 22)]) },
    ],
  });

let editors: XlsxEditorInstance[] = [];
afterEach(() => {
  for (const e of editors) e.destroy();
  editors = [];
});

async function mounted(bytes = twoSheets()) {
  const win = new Window();
  const doc = win.document as unknown as Document;
  const host = doc.createElement('div');
  doc.body.appendChild(host);
  const editor = createXlsxEditor({ fonts: FONTS, translate: (k) => k });
  editors.push(editor);
  editor.attach(host);
  const scroller = host.querySelector('.xlsx-scroller') as HTMLElement;
  Object.defineProperty(scroller, 'clientWidth', { get: () => 800 });
  Object.defineProperty(scroller, 'clientHeight', { get: () => 400 });
  await editor.load(bytes);
  flushEditor(editor);
  return { editor, host, scroller, W: win as unknown as typeof globalThis };
}

/** What a listener hears: status, revision, sheet, selection, cell, editing and draft. */
const heardOf = (e: XlsxEditorInstance) => {
  const s = e.snapshot();
  return [s.status, s.revision, s.activeSheet, s.selectionRef, s.editing, s.editText] as const;
};

/** First!A1, First!B1, Second!A1 and Second!B1 of `bytes`, opened in a new editor. */
async function reopened(bytes: Uint8Array | null) {
  expect(bytes).not.toBeNull();
  const again = createXlsxEditor({ fonts: FONTS });
  editors.push(again);
  await again.load(bytes!);
  const found: (string | undefined)[] = [];
  for (const sheet of [0, 1]) {
    expect(again.setActiveSheet(sheet)).toBe(true);
    for (const col of [0, 1]) {
      expect(again.select({ row: 0, col })).toBe(true);
      found.push(again.snapshot().activeCell?.content);
    }
  }
  return found;
}

describe('the boundary', () => {
  test('a notification waits for the outermost command, and runs at once outside one', () => {
    const heard: string[] = [];
    const b = new CommandBoundary(() => heard.push('told'));
    b.notify(false);
    expect(heard).toEqual(['told']);
    b.run(() => {
      b.notify(false);
      b.run(() => b.notify(false));
      expect(heard).toEqual(['told']);
      expect(b.waiting).toBe(true);
    });
    // Two notifications in one command: one round.
    expect(heard).toEqual(['told', 'told']);
    expect(b.waiting).toBe(false);
  });

  test('a command of a listener is heard in the next round, never inside the round', () => {
    const order: string[] = [];
    let round = 0;
    const b = new CommandBoundary(() => {
      round++;
      order.push(`start ${round}`);
      if (round === 1) b.run(() => b.notify(false));
      order.push(`end ${round}`);
    });
    b.run(() => b.notify(false));
    expect(order).toEqual(['start 1', 'end 1', 'start 2', 'end 2']);
  });

  test('a command that throws is heard, and the throw reaches its caller', () => {
    const heard: number[] = [];
    const b = new CommandBoundary(() => heard.push(1));
    expect(() =>
      b.run(() => {
        b.notify(false);
        throw new Error('stop');
      })
    ).toThrow('stop');
    expect(heard).toEqual([1]);
    // The boundary is free again: the next notification is heard at once.
    b.notify(false);
    expect(heard).toEqual([1, 1]);
  });

  test('a listener that changes the state in each round stops after the round limit', () => {
    const reported: unknown[] = [];
    const host = globalThis as { reportError?: (e: unknown) => void };
    const before = host.reportError;
    host.reportError = (e) => reported.push(e);
    try {
      let rounds = 0;
      const b = new CommandBoundary(() => {
        rounds++;
        b.notify(false);
      });
      b.notify(false);
      expect(rounds).toBe(1000);
      expect(reported).toHaveLength(1);
      expect(b.waiting).toBe(false);
    } finally {
      host.reportError = before;
    }
  });

  test('a restoring notification marks its round; the idle call runs once after the last', () => {
    const rounds: boolean[] = [];
    let idle = 0;
    const b = new CommandBoundary((restore) => rounds.push(restore));
    b.around(
      (notify) => notify(),
      () => {
        idle++;
        // A command of the idle call is heard, and calls no idle again.
        b.run(() => b.notify(false));
      }
    );
    b.run(() => {
      b.notify(true);
      b.notify(false);
    });
    expect(rounds).toEqual([true, false]);
    expect(idle).toBe(1);
    expect(b.settling).toBe(false);
  });

  test('guardCommands guards the methods, and keeps fields and accessors', () => {
    const heard: number[] = [];
    const b = new CommandBoundary(() => heard.push(1));
    class Target {
      value = 0;
      readonly field = () => b.notify(false);
      get twice() {
        return this.value * 2;
      }
      step() {
        this.value++;
        b.notify(false);
        b.notify(false);
        // Inside the method, both notifications wait.
        expect(b.waiting).toBe(true);
        return this.value;
      }
    }
    const t = new Target();
    guardCommands(b, t);
    expect(t.step()).toBe(1);
    expect(heard).toEqual([1]);
    expect(t.twice).toBe(2);
    t.field();
    expect(heard).toEqual([1, 1]);
    expect(editorCommand(t, () => (t.step(), t.step()))).toBe(3);
    expect(heard).toEqual([1, 1, 1]);
    // An object with no boundary runs the command as it is.
    expect(editorCommand({}, () => 5)).toBe(5);
  });
});

describe('a listener that answers a command', () => {
  test('a draft over the formula bar is heard once settled; a new draft elsewhere stays', async () => {
    const { editor } = await mounted();
    const heard: unknown[] = [];
    const replies: unknown[] = [];
    editor.subscribe(() => {
      heard.push(heardOf(editor));
      if (replies.length > 0 || editor.snapshot().editText !== '41') return;
      replies.push(
        editor.setActiveSheet(1),
        editor.select({ row: 0, col: 1 }),
        editor.setEditText('99')
      );
    });
    expect(editor.setEditText('41')).toEqual({ ok: true });
    expect(replies).toEqual([true, true, { ok: true }]);
    expect(heard[0]).toEqual(['ready', 0, 0, 'A1', true, '41']);
    expect(editor.snapshot()).toMatchObject({ activeSheet: 1, editing: true, editText: '99' });
    expect(await reopened(editor.save())).toEqual(['41', '11', '2', '99']);
  });

  test('a clear acts on the selection it read; a listener selects after it', async () => {
    const { editor } = await mounted();
    expect(editor.setEditText('41').ok).toBe(true);
    const heard: unknown[] = [];
    editor.subscribe(() => {
      heard.push(heardOf(editor));
      if (heard.length === 1) expect(editor.select({ row: 0, col: 1 })).toBe(true);
    });
    expect(editor.clearValues()).toEqual({ ok: true });
    // The commit and the clear are one notification: no listener hears revision 1.
    expect(heard).toEqual([
      ['ready', 2, 0, 'A1', false, null],
      ['ready', 2, 0, 'B1', false, null],
    ]);
    expect(await reopened(editor.save())).toEqual(['', '11', '2', '22']);
  });

  for (const step of ['undo', 'redo'] as const) {
    test(`an ${step} closes an unchanged edit; a listener drafts on the sheet it shows`, async () => {
      const { editor } = await mounted();
      expect(editor.enterValue('41').ok).toBe(true);
      if (step === 'redo') expect(editor.undo().ok).toBe(true);
      expect(editor.setActiveSheet(1)).toBe(true);
      expect(editor.select({ row: 0, col: 1 })).toBe(true);
      expect(editor.beginEdit().ok).toBe(true);
      expect(editor.snapshot().editChanged).toBe(false);
      const heard: unknown[] = [];
      let reply: unknown = null;
      editor.subscribe(() => {
        heard.push(heardOf(editor));
        if (heard.length === 1) reply = editor.setEditText('99');
      });
      expect(editor[step]().ok).toBe(true);
      const revision = step === 'undo' ? 2 : 3;
      expect(heard[0]).toEqual(['ready', revision, 0, 'A1', false, null]);
      expect(reply).toEqual({ ok: true });
      expect(editor.snapshot()).toMatchObject({ activeSheet: 0, editText: '99', refusal: null });
      expect(await reopened(editor.save())).toEqual(['99', '11', '2', '22']);
    });
  }

  test('repeated undo and redo steps of a listener end, and the editor stays usable', async () => {
    const { editor } = await mounted();
    for (const value of ['5', '6', '7']) expect(editor.enterValue(value).ok).toBe(true);
    let steps = 0;
    editor.subscribe(() => {
      // Undo every step, then redo every step, one in each round.
      const s = editor.snapshot();
      if (steps < 3 && s.canUndo) steps += editor.undo().ok ? 1 : 0;
      else if (steps >= 3 && steps < 6 && s.canRedo) steps += editor.redo().ok ? 1 : 0;
    });
    expect(editor.select({ row: 2, col: 2 })).toBe(true);
    expect(steps).toBe(6);
    expect(editor.snapshot()).toMatchObject({ canUndo: true, canRedo: false, revision: 9 });
    expect(editor.snapshot().activeCell?.content).toBe('7');
    expect(editor.enterValue('8').ok).toBe(true);
    expect(editor.snapshot().activeCell?.content).toBe('8');
  });
});

describe('an event and a chrome command are one command', () => {
  test('an arrow key commits and moves, and a listener hears both at once', async () => {
    const { editor, host, scroller, W } = await mounted();
    scroller.dispatchEvent(new W.KeyboardEvent('keydown', { key: '4', bubbles: true }));
    const input = host.querySelector('.xlsx-cell-editor') as HTMLTextAreaElement;
    input.value = '41';
    input.dispatchEvent(new W.Event('input', { bubbles: true }));
    const heard: unknown[] = [];
    editor.subscribe(() => heard.push(heardOf(editor)));
    input.dispatchEvent(
      new W.KeyboardEvent('keydown', { key: 'ArrowDown', bubbles: true, cancelable: true })
    );
    expect(heard).toEqual([['ready', 1, 0, 'A2', false, null]]);
    expect(await reopened(editor.save())).toEqual(['41', '11', '2', '22']);
  });

  test('a toolbar command commits and formats, and a listener hears both at once', async () => {
    const { editor } = await mounted();
    expect(editor.setEditText('41').ok).toBe(true);
    const heard: unknown[] = [];
    editor.subscribe(() => heard.push(heardOf(editor)));
    expect(runToolbarCommand(editor, 'font.bold').ok).toBe(true);
    expect(heard).toEqual([['ready', 2, 0, 'A1', false, null]]);
    expect(editor.snapshot().activeFormat?.bold).toBe(true);
  });

  test('a copy event commits, and is heard after the grid wrote the clipboard data', async () => {
    const { editor, scroller, W } = await mounted();
    expect(editor.setEditText('41').ok).toBe(true);
    scroller.focus();
    const written: string[] = [];
    const heard: unknown[] = [];
    editor.subscribe(() => heard.push([gridClipboardHandled(scroller), written.length]));
    const copy = new W.Event('copy', { bubbles: true, cancelable: true });
    Object.defineProperty(copy, 'clipboardData', {
      value: { setData: (_type: string, text: string) => written.push(text) },
    });
    scroller.dispatchEvent(copy);
    expect(written).toHaveLength(2);
    expect(written[0]).toBe('41');
    expect(heard).toEqual([[1, 2]]);
  });

  test('a toolbar save is heard after it started; a listener that closes then', async () => {
    const { editor } = await mounted();
    expect(editor.setEditText('41').ok).toBe(true);
    let closed = false;
    editor.subscribe(() => {
      if (closed || editor.snapshot().revision !== 1) return;
      closed = true;
      editor.close();
    });
    let delivered: Uint8Array | null = null;
    let started: Promise<unknown> | null = null;
    const r = runToolbarCommand(editor, 'file.save', undefined, {
      save: (bytes) => (delivered = bytes),
      saveStart: (saving) => (started = saving),
    });
    // The save started on the open workbook, so the press reports it, and delivers its bytes.
    expect(r).toEqual({ ok: true });
    expect(closed).toBe(true);
    expect(editor.snapshot().status).toBe('empty');
    await started;
    expect(await reopened(delivered)).toEqual(['41', '11', '2', '22']);
  });

  test('a host function that runs several commands is one command', async () => {
    const { editor } = await mounted();
    const heard: unknown[] = [];
    editor.subscribe(() => heard.push(heardOf(editor)));
    editorCommand(editor, () => {
      expect(editor.enterValue('5').ok).toBe(true);
      expect(editor.setActiveSheet(1)).toBe(true);
    });
    expect(heard).toEqual([['ready', 1, 1, 'A1', false, null]]);
  });
});

describe('a load, a destroy and errors', () => {
  test('a load is heard when it starts and when the workbook shows, never between', async () => {
    const { editor } = await mounted();
    const heard: unknown[] = [];
    editor.subscribe(() => {
      const s = editor.snapshot();
      heard.push([s.status, s.sheets.map((x) => x.name), s.editing]);
    });
    expect(editor.setEditText('41').ok).toBe(true);
    heard.length = 0;
    await editor.load(buildXlsx({ sheets: [{ name: 'Only', rows: row(1, [c('A1', 3)]) }] }));
    expect(heard).toEqual([
      ['loading', ['First', 'Second'], false],
      ['ready', ['Only'], false],
    ]);
  });

  test('a direct load after destroy cannot publish a permanent loading state', async () => {
    const { editor } = await mounted();
    editor.destroy();
    const before = editor.snapshot();
    const next = await editor.load(
      buildXlsx({ sheets: [{ name: 'Other', rows: row(1, [c('A1', 3)]) }] })
    );
    expect(next).toBe(before);
    expect(editor.snapshot().status).not.toBe('loading');
    expect(editor.save()).toBeNull();
  });

  test('a destroy inside a command: the listeners hear the waiting change, then go', async () => {
    const { editor } = await mounted();
    const heard: unknown[] = [];
    editor.subscribe(() => heard.push(heardOf(editor)));
    editorCommand(editor, () => {
      expect(editor.setEditText('5').ok).toBe(true);
      editor.destroy();
    });
    expect(heard).toHaveLength(1);
    expect(editor.select({ row: 1, col: 1 })).toBe(false);
    expect(heard).toHaveLength(1);
  });

  test('a listener that destroys the editor stops the next listeners from hearing more', async () => {
    const { editor } = await mounted();
    const revisions: number[] = [];
    const second: unknown[] = [];
    editor.subscribe(() => {
      // The revision that the round carries, read before the destroy empties the snapshot.
      revisions.push(editor.snapshot().revision);
      editor.destroy();
    });
    editor.subscribe(() => second.push(heardOf(editor)));
    expect(editor.enterValue('5').ok).toBe(true);
    // The round that the destroy ended still reached every listener once, at revision 1.
    expect(revisions).toEqual([1]);
    expect(second).toHaveLength(1);
    // No later command is heard: the destroyed editor refuses it and notifies no one.
    expect(editor.enterValue('6').ok).toBe(false);
    expect(revisions).toEqual([1]);
    expect(second).toHaveLength(1);
    expect(editor.snapshot().status).toBe('empty');
  });

  test('a command that throws is heard, and the next command is heard at once', async () => {
    const { editor } = await mounted();
    const heard: unknown[] = [];
    editor.subscribe(() => heard.push(heardOf(editor)));
    expect(() =>
      editorCommand(editor, () => {
        editor.setEditText('5');
        throw new Error('host');
      })
    ).toThrow('host');
    expect(heard).toEqual([['ready', 0, 0, 'A1', true, '5']]);
    expect(editor.commitEdit().ok).toBe(true);
    expect(heard).toHaveLength(2);
    expect(heard[1]).toEqual(['ready', 1, 0, 'A1', false, null]);
  });

  test('a listener that throws stops no other listener and no command', async () => {
    const { editor } = await mounted();
    const reported: unknown[] = [];
    const host = globalThis as { reportError?: (e: unknown) => void };
    const before = host.reportError;
    host.reportError = (e) => reported.push(e);
    try {
      const heard: unknown[] = [];
      editor.subscribe(() => {
        throw new Error('listener');
      });
      editor.subscribe(() => heard.push(heardOf(editor)));
      expect(editor.enterValue('5').ok).toBe(true);
      expect(heard).toEqual([['ready', 1, 0, 'A1', false, null]]);
      expect(reported).toHaveLength(1);
      expect(editor.enterValue('6').ok).toBe(true);
      expect(heard).toHaveLength(2);
    } finally {
      host.reportError = before;
    }
  });
});

describe('an open edit commits only to its own sheet', () => {
  test('a commit while another sheet shows is refused, and the edit stays open', () => {
    const win = new Window();
    const stage = win.document.createElement('div') as unknown as HTMLElement;
    const read = readXlsx(twoSheets());
    if (!read.ok) throw new Error('read');
    const index = workbookIndex(read.pkg)!;
    const store = new WorkbookDocumentStore(read.pkg);
    const cautions = new FormulaCautions();
    let shown = 0;
    const cell = { row: 0, col: 0 };
    const host: EditingHost = {
      viewing: () => false,
      loading: () => false,
      target: () => ({
        cautions,
        store,
        pkg: read.pkg,
        index,
        sheet: shown,
        entry: index.sheets[shown]!,
        revision: store.revision,
        selection: {
          sheetIndex: shown,
          anchor: cell,
          active: cell,
          range: { start: cell, end: cell },
        },
        focus: cell,
      }),
      locale: () => EN_US,
      t: (k) => k,
      surface: () => null,
      say: () => {},
      silence: () => {},
      merges: () => [],
      cellFont: () => ({ family: 'sans-serif', sizePt: 11 }),
      publish: () => {},
      publishDraft: () => {},
      schedule: () => {},
      render: () => {},
      showSheet: () => {},
      reveal: () => {},
      moveFrom: () => {},
      restore: () => {},
    };
    const editing = new CellEditing(host);
    editing.attach(stage);
    expect(editing.begin('41').ok).toBe(true);
    shown = 1;
    // This host does not show the sheet of the edit again, so even the edit's own commit refuses.
    for (const commit of [() => editing.commitOpenEdit(), () => editing.commit()])
      expect(commit()).toMatchObject({ ok: false, refusal: { code: 'edit-pending' } });
    expect(editing.editing).toBe(true);
    expect(store.revision).toBe(0);
    shown = 0;
    expect(editing.commit()).toEqual({ ok: true });
    expect(store.revision).toBe(1);
  });
});
