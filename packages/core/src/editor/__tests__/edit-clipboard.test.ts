// Edit > Copy, Edit > Cut and Edit > Paste where the browser fires no clipboard event: the
// editor writes and reads the system clipboard itself (`menu-commands.ts`, `delayed-command.ts`).
// A write that fails is refused with `clipboard-write`: when the window has no `writeText`, when
// it throws, and when it rejects. A cut of the text of a cell edit removes the text only after
// the write ended, and only on the edit, text and range of the press: else the text stays, and
// the refusal says so. A delayed paste into a cell edit lands only on the edit and range of the
// press: a new edit with the same text, a moved range, or a composition refuses it.

import { afterEach, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { Window } from 'happy-dom';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import {
  createXlsxEditor,
  refusalText,
  runToolbarCommand,
  type EditRefusal,
  type XlsxEditorInstance,
} from '../index.ts';
import { clipboardOf, type PasteData } from '../clipboard.ts';
import { stampHolds, stampOf } from '../delayed-command.ts';
import type { FontSource } from '../../layout/index.ts';
import en from '../../../../i18n/en.json' with { type: 'json' };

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

/** First (A1 = 12345, B1 = 11) and Second (A1 = 2, B1 = 22). */
const workbook = () =>
  buildXlsx({
    sheets: [
      { name: 'First', rows: row(1, [c('A1', 12345), c('B1', 11)]) },
      { name: 'Second', rows: row(1, [c('A1', 2), c('B1', 22)]) },
    ],
  });
const other = () => buildXlsx({ sheets: [{ name: 'Other', rows: row(1, [c('A1', 7)]) }] });

let editors: XlsxEditorInstance[] = [];
afterEach(() => {
  for (const e of editors) e.destroy();
  editors = [];
});

const english = (key: string, params?: Readonly<Record<string, string | number>>) => {
  let text = key.split('.').reduce<unknown>((o, k) => (o as Record<string, unknown>)?.[k], en);
  for (const [name, value] of Object.entries(params ?? {}))
    text = String(text).replace(`{${name}}`, String(value));
  return String(text);
};

/** A mounted editor on its own window, with First!A1 active. */
async function mounted() {
  const win = new Window();
  const host = win.document.createElement('div') as unknown as HTMLElement;
  win.document.body.appendChild(host as never);
  const editor = createXlsxEditor({ fonts: FONTS, translate: (k) => k });
  editors.push(editor);
  editor.attach(host);
  await editor.load(workbook());
  return { editor, win };
}

type Write = 'deferred' | 'rejects' | 'missing' | 'throws';

/**
 * A system clipboard on `win` whose writes behave as `mode`. A deferred write ends when the
 * test calls `end`: written, or refused with `false`.
 */
function systemClipboard(win: Window, mode: Write) {
  const written: string[] = [];
  const ends: ((ok: boolean) => void)[] = [];
  const writeText = (text: string) => {
    if (mode === 'throws') throw new Error('no permission');
    if (mode === 'rejects') return Promise.reject(new Error('no permission'));
    return new Promise<void>((resolve, reject) =>
      ends.push((ok) => (ok ? (written.push(text), resolve()) : reject(new Error('refused'))))
    );
  };
  Object.defineProperty(win.navigator, 'clipboard', {
    configurable: true,
    value: mode === 'missing' ? undefined : { writeText },
  });
  return {
    written,
    end: async (ok = true, which = 0) => {
      ends[which]!(ok);
      await Bun.sleep(0);
    },
  };
}

/** Open a cell edit of First!A1 with `12345`, and select the text [start, end). */
function edit(editor: XlsxEditorInstance, win: Window, start = 0, end = 2) {
  expect(editor.beginEdit('12345').ok).toBe(true);
  const input = win.document.querySelector('.xlsx-cell-editor') as unknown as HTMLTextAreaElement;
  input.setSelectionRange(start, end);
  return input;
}

/** First!A1 after a save and a reopen in a new editor. */
async function savedA1(editor: XlsxEditorInstance) {
  const bytes = editor.save();
  expect(bytes).not.toBeNull();
  const again = createXlsxEditor({ fonts: FONTS });
  editors.push(again);
  await again.load(bytes!);
  return again.snapshot().activeCell?.content;
}

const event = (win: Window, type: string) => new win.Event(type, { bubbles: true }) as never;

/**
 * The formula bar starts and ends a composition that leaves the text as it was: a change of the
 * edit, as a composition in the cell editor is.
 */
const barComposition = (editor: XlsxEditorInstance) => {
  expect(editor.setEditText('12345', { composing: true }).ok).toBe(true);
  expect(editor.snapshot().composing).toBe(true);
  expect(editor.setEditText('12345', { composing: false }).ok).toBe(true);
  expect(editor.snapshot().composing).toBe(false);
};

describe('Edit > Cut of the text of a cell edit', () => {
  test('the formula bar giving the same text with no composition does not stop it', async () => {
    const { editor, win } = await mounted();
    const clip = systemClipboard(win, 'deferred');
    edit(editor, win);
    expect(runToolbarCommand(editor, 'edit.cut')).toEqual({ ok: true });
    expect(editor.setEditText('12345').ok).toBe(true);
    await clip.end();
    expect(editor.snapshot()).toMatchObject({ editText: '345', refusal: null });
    expect(await savedA1(editor)).toBe('345');
  });

  test('removes the text only after the write ended', async () => {
    const { editor, win } = await mounted();
    const clip = systemClipboard(win, 'deferred');
    const input = edit(editor, win);
    expect(runToolbarCommand(editor, 'edit.cut')).toEqual({ ok: true });
    expect(input.value).toBe('12345');
    await clip.end();
    expect(clip.written).toEqual(['12']);
    expect(input.value).toBe('345');
    // The caret stands where the text was, as after the key.
    expect([input.selectionStart, input.selectionEnd]).toEqual([0, 0]);
    expect(editor.snapshot()).toMatchObject({ editText: '345', refusal: null });
    expect(await savedA1(editor)).toBe('345');
  });

  for (const mode of ['rejects', 'missing', 'throws'] as const)
    test(`keeps the text when the write ${mode === 'missing' ? 'is missing' : mode}`, async () => {
      const { editor, win } = await mounted();
      systemClipboard(win, mode);
      const input = edit(editor, win);
      const result = runToolbarCommand(editor, 'edit.cut');
      const refusal: EditRefusal = { code: 'clipboard-write', command: 'cut' };
      // A write that never started is refused at once; a write that rejects, when it rejects.
      expect(result).toEqual(mode === 'rejects' ? { ok: true } : { ok: false, refusal });
      await Bun.sleep(0);
      expect(input.value).toBe('12345');
      expect(editor.snapshot()).toMatchObject({ editing: true, editText: '12345', refusal });
      expect(refusalText(editor.snapshot().refusal!, english)).toStartWith('Nothing was cut: ');
      expect(await savedA1(editor)).toBe('12345');
    });

  const changes: [string, (editor: XlsxEditorInstance, win: Window) => void, string][] = [
    ['a move of the selected text', (_e, win) => edit2(win).setSelectionRange(2, 5), '12345'],
    [
      'a typed character',
      (_e, win) => {
        const input = edit2(win);
        input.setRangeText('9', 5, 5, 'end');
        input.dispatchEvent(event(win, 'input'));
      },
      '123459',
    ],
    ['a text from the formula bar', (e) => void e.setEditText('77'), '77'],
    [
      'a cancel and a new edit with the same text and range',
      (e, win) => {
        e.cancelEdit();
        edit(e, win);
      },
      '12345',
    ],
    [
      'a composition that started and ended',
      (_e, win) => {
        edit2(win).dispatchEvent(event(win, 'compositionstart'));
        edit2(win).dispatchEvent(event(win, 'compositionend'));
      },
      '12345',
    ],
    ['a composition of the same text in the formula bar', barComposition, '12345'],
    ['another copy of the text', (e) => void runToolbarCommand(e, 'edit.copy'), '12345'],
  ];
  for (const [name, change, kept] of changes)
    test(`keeps the text after ${name} while the write ran`, async () => {
      const { editor, win } = await mounted();
      const clip = systemClipboard(win, 'deferred');
      edit(editor, win);
      expect(runToolbarCommand(editor, 'edit.cut')).toEqual({ ok: true });
      change(editor, win);
      await clip.end();
      expect(clip.written).toEqual(['12']);
      expect(edit2(win).value).toBe(kept);
      expect(editor.snapshot()).toMatchObject({
        editing: true,
        editText: kept,
        refusal: { code: 'stale-revision', command: 'cut' },
      });
      expect(refusalText(editor.snapshot().refusal!, english)).toStartWith('Nothing was cut: ');
      expect(await savedA1(editor)).toBe(kept);
    });

  test('a commit while the write ran keeps the committed text', async () => {
    const { editor, win } = await mounted();
    const clip = systemClipboard(win, 'deferred');
    edit(editor, win);
    expect(runToolbarCommand(editor, 'edit.cut')).toEqual({ ok: true });
    expect(editor.commitEdit().ok).toBe(true);
    await clip.end();
    expect(editor.snapshot().refusal).toMatchObject({ code: 'stale-revision', command: 'cut' });
    expect(await savedA1(editor)).toBe('12345');
  });

  test('another workbook gets no edit and no refusal of the cut', async () => {
    for (const ok of [true, false]) {
      const { editor, win } = await mounted();
      const clip = systemClipboard(win, 'deferred');
      edit(editor, win);
      expect(runToolbarCommand(editor, 'edit.cut')).toEqual({ ok: true });
      await editor.load(other());
      await clip.end(ok);
      // The load dropped the open edit and says so; the cut adds no word of its own.
      expect(editor.snapshot()).toMatchObject({
        editing: false,
        refusal: { code: 'edit-dropped' },
      });
      expect(await savedA1(editor)).toBe('7');
    }
  });
});

/** The cell editor input of `win`. */
const edit2 = (win: Window) =>
  win.document.querySelector('.xlsx-cell-editor') as unknown as HTMLTextAreaElement;

describe('Edit > Copy and a cut of cells, when the write fails', () => {
  test('a copy of the text of a cell edit says that nothing was copied', async () => {
    const { editor, win } = await mounted();
    const clip = systemClipboard(win, 'deferred');
    const input = edit(editor, win);
    expect(runToolbarCommand(editor, 'edit.copy')).toEqual({ ok: true });
    await clip.end(false);
    expect(input.value).toBe('12345');
    expect(editor.snapshot().refusal).toEqual({ code: 'clipboard-write' });
    expect(refusalText(editor.snapshot().refusal!, english)).toStartWith('Nothing was copied: ');
  });

  for (const mode of ['rejects', 'missing', 'throws'] as const)
    test(`a copy or a cut of cells ends its outline when the write ${mode}`, async () => {
      for (const kind of ['copy', 'cut'] as const) {
        const { editor, win } = await mounted();
        systemClipboard(win, mode);
        const result = runToolbarCommand(editor, `edit.${kind}`);
        const refusal: EditRefusal =
          kind === 'cut'
            ? { code: 'clipboard-write', command: 'cut' }
            : {
                code: 'clipboard-write',
              };
        expect(result).toEqual(mode === 'rejects' ? { ok: true } : { ok: false, refusal });
        await Bun.sleep(0);
        expect(editor.snapshot().refusal).toEqual(refusal);
        // The cells stay, and no paste can take a copy whose text is not on the clipboard.
        expect(clipboardOf(editor)?.pendingToken()).toBeNull();
        expect(editor.snapshot().activeCell?.content).toBe('12345');
      }
    });

  test('a failed write does not end the outline of a later copy', async () => {
    const { editor, win } = await mounted();
    const clip = systemClipboard(win, 'deferred');
    expect(runToolbarCommand(editor, 'edit.copy')).toEqual({ ok: true });
    editor.select({ row: 0, col: 1 });
    expect(runToolbarCommand(editor, 'edit.copy')).toEqual({ ok: true });
    const later = clipboardOf(editor)?.pendingToken();
    expect(later).not.toBeNull();
    await clip.end(true, 1);
    await clip.end(false, 0);
    expect(clipboardOf(editor)?.pendingToken()).toBe(later!);
    // The failure is still said.
    expect(editor.snapshot().refusal).toEqual({ code: 'clipboard-write' });
  });
});

describe('a delayed Edit > Paste into a cell edit', () => {
  function pressPaste(editor: XlsxEditorInstance) {
    let give: (data: PasteData) => void = () => {};
    const read = new Promise<PasteData>((resolve) => (give = resolve));
    expect(
      runToolbarCommand(editor, 'edit.paste', undefined, { readClipboard: () => read })
    ).toEqual({ ok: true });
    return async (text: string) => {
      give({ text });
      await read;
      await Bun.sleep(0);
    };
  }

  test('the formula bar giving the same text with no composition does not stop it', async () => {
    const { editor, win } = await mounted();
    edit(editor, win);
    const give = pressPaste(editor);
    expect(editor.setEditText('12345').ok).toBe(true);
    await give('9');
    expect(editor.snapshot()).toMatchObject({ editText: '9345', refusal: null });
    expect(await savedA1(editor)).toBe('9345');
  });

  test('lands on the range of the press, with the caret after the text', async () => {
    const { editor, win } = await mounted();
    const input = edit(editor, win);
    const give = pressPaste(editor);
    await give('9');
    expect(input.value).toBe('9345');
    expect([input.selectionStart, input.selectionEnd]).toEqual([1, 1]);
    expect(await savedA1(editor)).toBe('9345');
  });

  const changes: [string, (editor: XlsxEditorInstance, win: Window) => void][] = [
    ['a move of the selected text', (_e, win) => edit2(win).setSelectionRange(2, 5)],
    [
      'a cancel and a new edit with the same text and range',
      (e, win) => {
        e.cancelEdit();
        edit(e, win);
      },
    ],
    [
      'a composition that started and ended',
      (_e, win) => {
        edit2(win).dispatchEvent(event(win, 'compositionstart'));
        edit2(win).dispatchEvent(event(win, 'compositionend'));
      },
    ],
    ['a composition of the same text in the formula bar', barComposition],
  ];
  for (const [name, change] of changes)
    test(`is refused after ${name}`, async () => {
      const { editor, win } = await mounted();
      edit(editor, win);
      const give = pressPaste(editor);
      change(editor, win);
      await give('9');
      expect(edit2(win).value).toBe('12345');
      expect(editor.snapshot()).toMatchObject({
        editing: true,
        editText: '12345',
        refusal: { code: 'stale-revision', command: 'paste' },
      });
      expect(await savedA1(editor)).toBe('12345');
    });
});

describe('code of the host page during a clipboard command', () => {
  /** First!A1, First!B1 and Second!B1 after a save and a reopen. */
  async function saved(editor: XlsxEditorInstance) {
    const bytes = editor.save();
    expect(bytes).not.toBeNull();
    const again = createXlsxEditor({ fonts: FONTS });
    editors.push(again);
    await again.load(bytes!);
    const at = (sheet: number, col: number) => {
      expect(again.setActiveSheet(sheet)).toBe(true);
      expect(again.select({ row: 0, col })).toBe(true);
      return again.snapshot().activeCell?.content;
    };
    return [at(0, 0), at(0, 1), at(1, 1)];
  }

  /** Start a delayed cut or paste of the selected `12` of First!A1; `end` ends it. */
  function press(editor: XlsxEditorInstance, win: Window, kind: 'cut' | 'paste') {
    edit(editor, win);
    let give: (data: PasteData) => void = () => {};
    const read = new Promise<PasteData>((resolve) => (give = resolve));
    const clip = systemClipboard(win, 'deferred');
    const host = { readClipboard: () => read };
    expect(runToolbarCommand(editor, `edit.${kind}`, undefined, host)).toEqual({ ok: true });
    return async () => {
      if (kind === 'cut') return clip.end();
      give({ text: '9' });
      await read;
      await Bun.sleep(0);
    };
  }

  /** A button outside the editor, and a focus listener of the host that changes the edit. */
  function hostPage(editor: XlsxEditorInstance, win: Window, change: 'draft' | 'cell' | 'sheet') {
    const outside = win.document.createElement('button');
    win.document.body.appendChild(outside);
    const host = win.document.querySelector('.xlsx-cell-editor')!.closest('div')!.parentElement!;
    let runs = 0;
    host.addEventListener('focusin', () => {
      // Once: the new edit takes the focus again.
      if (++runs > 1) return;
      if (change === 'draft') return void expect(editor.setEditText('7272').ok).toBe(true);
      editor.cancelEdit();
      if (change === 'sheet') expect(editor.setActiveSheet(1)).toBe(true);
      expect(editor.select({ row: 0, col: 1 })).toBe(true);
      expect(editor.beginEdit('7272').ok).toBe(true);
    });
    return { outside, runs: () => runs };
  }

  for (const kind of ['cut', 'paste'] as const)
    test(`the end of a delayed ${kind} keeps the keyboard where it is`, async () => {
      const { editor, win } = await mounted();
      const end = press(editor, win, kind);
      const page = hostPage(editor, win, 'cell');
      page.outside.focus();
      await end();
      // No focus ran the listener of the host: the edit of the press takes the text.
      expect(page.runs()).toBe(0);
      expect(win.document.activeElement).toBe(page.outside as never);
      expect(editor.snapshot()).toMatchObject({ editText: kind === 'cut' ? '345' : '9345' });
      expect(await saved(editor)).toEqual([kind === 'cut' ? '345' : '9345', '11', '22']);
    });

  for (const kind of ['cut', 'paste'] as const)
    for (const change of ['draft', 'cell', 'sheet'] as const)
      test(`a focus listener that changes the ${change} before the end refuses the ${kind}`, async () => {
        const { editor, win } = await mounted();
        const end = press(editor, win, kind);
        const page = hostPage(editor, win, change);
        page.outside.focus();
        edit2(win).focus();
        expect(page.runs()).toBeGreaterThan(0);
        await end();
        expect(editor.snapshot()).toMatchObject({
          editText: '7272',
          refusal: { code: 'stale-revision', command: kind },
        });
        const expected = {
          draft: ['7272', '11', '22'],
          cell: ['12345', '7272', '22'],
          sheet: ['12345', '11', '7272'],
        };
        expect(await saved(editor)).toEqual(expected[change]);
      });

  test('a clipboard write that changes the edit refuses the cut', async () => {
    const { editor, win } = await mounted();
    edit(editor, win);
    Object.defineProperty(win.navigator, 'clipboard', {
      configurable: true,
      value: {
        writeText: () => {
          expect(editor.setEditText('7272').ok).toBe(true);
          return Promise.resolve();
        },
      },
    });
    expect(runToolbarCommand(editor, 'edit.cut')).toEqual({ ok: true });
    await Bun.sleep(0);
    expect(editor.snapshot()).toMatchObject({
      editText: '7272',
      refusal: { code: 'stale-revision', command: 'cut' },
    });
    expect(await saved(editor)).toEqual(['7272', '11', '22']);
  });

  test('a clipboard event listener that moves the selection refuses a cut, and a copy reads again', async () => {
    for (const kind of ['cut', 'copy'] as const) {
      const { editor, win } = await mounted();
      systemClipboard(win, 'deferred');
      const doc = win.document as unknown as Document;
      // The event goes to the document, not the grid, and a listener of the host page moves the
      // selection to B1.
      (doc as unknown as { execCommand: (k: string) => boolean }).execCommand = (k) =>
        doc.dispatchEvent(new win.Event(k) as never) || true;
      doc.addEventListener(kind, () => void editor.select({ row: 0, col: 1 }));
      const result = runToolbarCommand(editor, `edit.${kind}`);
      if (kind === 'cut') {
        expect(result).toEqual({
          ok: false,
          refusal: { code: 'stale-revision', command: 'cut' },
        });
        expect(clipboardOf(editor)?.pendingToken()).toBeNull();
      } else {
        expect(result).toEqual({ ok: true });
        expect(clipboardOf(editor)?.tokenOfText('11')).toBe(clipboardOf(editor)!.pendingToken()!);
      }
    }
  });
});

describe('a write that fails after a later edit', () => {
  test('a later cell edit keeps its draft and shows no refusal of the cut', async () => {
    const { editor, win } = await mounted();
    const clip = systemClipboard(win, 'deferred');
    edit(editor, win);
    expect(runToolbarCommand(editor, 'edit.cut')).toEqual({ ok: true });
    expect(editor.commitEdit().ok).toBe(true);
    expect(editor.select({ row: 0, col: 1 })).toBe(true);
    expect(editor.beginEdit('77').ok).toBe(true);
    await clip.end(false);
    expect(editor.snapshot()).toMatchObject({ editing: true, editText: '77', refusal: null });
    expect(edit2(win).value).toBe('77');
    expect(editor.commitEdit().ok).toBe(true);
    expect(await savedA1(editor)).toBe('12345');
  });

  test('a later edit of the workbook shows no refusal of a copy at the revision before it', async () => {
    const { editor, win } = await mounted();
    const clip = systemClipboard(win, 'deferred');
    expect(runToolbarCommand(editor, 'edit.copy')).toEqual({ ok: true });
    expect(editor.enterValue('5', { row: 2, col: 0 }).ok).toBe(true);
    await clip.end(false);
    expect(editor.snapshot().refusal).toBeNull();
    expect(clipboardOf(editor)?.pendingToken()).toBeNull();
  });

  test('at the revision and cell edit of the command, the failure shows', async () => {
    const { editor, win } = await mounted();
    const clip = systemClipboard(win, 'deferred');
    const input = edit(editor, win);
    expect(runToolbarCommand(editor, 'edit.cut')).toEqual({ ok: true });
    input.setSelectionRange(3, 5);
    await clip.end(false);
    expect(editor.snapshot().refusal).toEqual({ code: 'clipboard-write', command: 'cut' });
    expect(input.value).toBe('12345');
  });
});

describe('a copy by the browser or a call with the same mode, while a command of the cell edit waits', () => {
  /**
   * The browser copies the selected text of the cell edit: with the key (`key`), through the
   * menu bar (`menu`), or with the key while a listener of the page on the input cancels it.
   */
  function browserCopy(editor: XlsxEditorInstance, win: Window, route: string) {
    const input = win.document.querySelector('.xlsx-cell-editor') as unknown as HTMLElement;
    const fire = () => {
      const copy = new win.Event('copy', { bubbles: true, cancelable: true });
      input.dispatchEvent(copy as never);
      return true;
    };
    if (route === 'canceled')
      input.addEventListener('copy', (e) => e.preventDefault(), { once: true });
    if (route === 'menu') {
      (win.document as unknown as { execCommand: () => boolean }).execCommand = fire;
      expect(runToolbarCommand(editor, 'edit.copy')).toEqual({ ok: true });
    } else fire();
  }

  async function waiting(action: 'cut' | 'paste') {
    const { editor, win } = await mounted();
    const clip = systemClipboard(win, 'deferred');
    edit(editor, win);
    let give: (data: PasteData) => void = () => {};
    const read = new Promise<PasteData>((resolve) => (give = resolve));
    const context = { readClipboard: () => read };
    expect(runToolbarCommand(editor, `edit.${action}`, undefined, context)).toEqual({ ok: true });
    const end = async () => {
      if (action === 'cut') return clip.end();
      give({ text: '9' });
      await read;
      await Bun.sleep(0);
    };
    return { editor, win, end };
  }

  for (const action of ['cut', 'paste'] as const)
    for (const route of ['key', 'menu', 'canceled'] as const)
      test(`a ${route} copy stops a ${action} that waits${route === 'canceled' ? ' only when not canceled' : ''}`, async () => {
        const { editor, win, end } = await waiting(action);
        browserCopy(editor, win, route);
        await end();
        if (route === 'canceled') {
          const text = action === 'cut' ? '345' : '9345';
          expect(editor.snapshot()).toMatchObject({ editText: text, refusal: null });
          expect(await savedA1(editor)).toBe(text);
        } else {
          expect(editor.snapshot()).toMatchObject({
            editText: '12345',
            refusal: { code: 'stale-revision', command: action },
          });
          expect(await savedA1(editor)).toBe('12345');
        }
      });

  for (const action of ['cut', 'paste'] as const)
    test(`a call with the mode that the editor has keeps a ${action} that waits`, async () => {
      const { editor, end } = await waiting(action);
      const requests = editor.snapshot().modeRequests;
      expect(editor.setMode('edit')).toBe(true);
      // The call still counts for the hosts (`modeRequests`), and changes nothing else.
      expect(editor.snapshot().modeRequests).toBe(requests + 1);
      await end();
      const text = action === 'cut' ? '345' : '9345';
      expect(editor.snapshot()).toMatchObject({ editText: text, refusal: null });
      expect(await savedA1(editor)).toBe(text);
    });
});

describe('a copy or cut of the cell edit by the browser while an older write runs', () => {
  /**
   * Edit > Copy of the cells of First!A1 with its write held, then a cell edit of A1 with `12`
   * selected, and the browser's `kind` of that text: `canceled` when a listener of the page on
   * the input cancels it. Then Edit > Paste at the end of the text.
   */
  async function mixed(kind: 'copy' | 'cut', canceled = false) {
    const { editor, win } = await mounted();
    const clip = systemClipboard(win, 'deferred');
    expect(runToolbarCommand(editor, 'edit.copy')).toEqual({ ok: true });
    const input = edit(editor, win);
    if (canceled) input.addEventListener(kind, (e) => e.preventDefault(), { once: true });
    const event = new win.Event(kind, { bubbles: true, cancelable: true });
    input.dispatchEvent(event as never);
    if (kind === 'cut' && !event.defaultPrevented) {
      input.setRangeText('', 0, 2);
      input.dispatchEvent(new win.Event('input', { bubbles: true }) as never);
    }
    input.setSelectionRange(input.value.length, input.value.length);
    let give: (data: PasteData) => void = () => {};
    const read = new Promise<PasteData>((resolve) => (give = resolve));
    const context = { readClipboard: () => read };
    expect(runToolbarCommand(editor, 'edit.paste', undefined, context)).toEqual({ ok: true });
    const paste = async (text: string) => {
      give({ text });
      await read;
      await Bun.sleep(0);
    };
    return { editor, clip, paste };
  }
  const before = { copy: '12345', cut: '345' };

  for (const kind of ['copy', 'cut'] as const)
    for (const when of ['runs', 'ended before the read'] as const)
      test(`the text of the ${kind} lands while the older write ${when}`, async () => {
        const { editor, clip, paste } = await mixed(kind);
        if (when === 'ended before the read') await clip.end();
        await paste('12');
        await clip.end();
        expect(editor.snapshot()).toMatchObject({ editText: `${before[kind]}12`, refusal: null });
        expect(await savedA1(editor)).toBe(`${before[kind]}12`);
      });

  for (const kind of ['copy', 'cut'] as const)
    test(`a read of the text of the older write after a ${kind} is refused`, async () => {
      const { editor, clip, paste } = await mixed(kind);
      await clip.end();
      await paste('12345');
      expect(editor.snapshot()).toMatchObject({
        editText: before[kind],
        refusal: { code: 'stale-revision', command: 'paste' },
      });
    });

  for (const kind of ['copy', 'cut'] as const)
    test(`a ${kind} that a listener of the page cancels is not the last write`, async () => {
      const { editor, clip, paste } = await mixed(kind, true);
      await paste('12');
      await clip.end();
      expect(editor.snapshot()).toMatchObject({
        editText: '12345',
        refusal: { code: 'stale-revision', command: 'paste' },
      });
    });
});

describe('a copy of the text of a cell edit while a cut of cells waits', () => {
  /**
   * Edit > Cut of First!B1 (11), then a cell edit of A1 with `11345`, `11` selected, and a copy
   * of that text by `route`. The edit is canceled, and Edit > Paste at A1 reads `11`.
   */
  async function cutThenCopy(route: string) {
    const { editor, win } = await mounted();
    const writes: ((ok: boolean) => void)[] = [];
    Object.defineProperty(win.navigator, 'clipboard', {
      configurable: true,
      value: {
        writeText: (t: string) =>
          writes.length === 0
            ? (writes.push(() => {}), Promise.resolve())
            : new Promise<void>((ok, no) => writes.push((y) => (y ? ok() : no(new Error(t))))),
      },
    });
    expect(editor.select({ row: 0, col: 1 })).toBe(true);
    expect(runToolbarCommand(editor, 'edit.cut')).toEqual({ ok: true });
    await Bun.sleep(0);
    expect(editor.select({ row: 0, col: 0 })).toBe(true);
    expect(editor.beginEdit('11345').ok).toBe(true);
    const input = win.document.querySelector('.xlsx-cell-editor') as unknown as HTMLElement & {
      setSelectionRange(start: number, end: number): void;
    };
    input.setSelectionRange(0, 2);
    if (route === 'key' || route === 'canceled') {
      if (route === 'canceled')
        input.addEventListener('copy', (e) => e.preventDefault(), { once: true });
      input.dispatchEvent(new win.Event('copy', { bubbles: true, cancelable: true }) as never);
    } else {
      // Edit > Copy where the browser fires no event: the editor writes the text itself.
      expect(runToolbarCommand(editor, 'edit.copy')).toEqual({ ok: true });
      writes[1]!(route === 'menu');
      await Bun.sleep(0);
    }
    editor.cancelEdit();
    expect(editor.snapshot().editing).toBe(false);
    expect(
      runToolbarCommand(editor, 'edit.paste', undefined, {
        readClipboard: async () => ({ text: '11' }),
      }).ok
    ).toBe(true);
    await Bun.sleep(0);
    const bytes = editor.save();
    expect(bytes).not.toBeNull();
    const again = createXlsxEditor({ fonts: FONTS });
    editors.push(again);
    await again.load(bytes!);
    const cells: (string | undefined)[] = [];
    for (const col of [0, 1]) {
      expect(again.select({ row: 0, col })).toBe(true);
      cells.push(again.snapshot().activeCell?.content);
    }
    return cells;
  }

  for (const route of ['key', 'menu'] as const)
    test(`a ${route} copy of the same text ends the cut: the paste is plain text`, async () => {
      expect(await cutThenCopy(route)).toEqual(['11', '11']);
    });

  for (const route of ['canceled', 'failed'] as const)
    test(`a ${route} copy keeps the cut: the paste moves it`, async () => {
      expect(await cutThenCopy(route)).toEqual(['11', '']);
    });
});

describe('a delayed paste of the text of a cell edit that replaced a copy or cut of cells', () => {
  /**
   * Edit > `cells` of First!B1 (11) whose write ends well, a cell edit of A1 with `draft` and its
   * first two characters selected, Edit > Copy of that text with its write held, Escape, and
   * Edit > Paste at A1 with its read held.
   */
  async function textOverCells(cells: 'copy' | 'cut', draft: string) {
    const { editor, win } = await mounted();
    const ends: ((ok: boolean) => void)[] = [];
    Object.defineProperty(win.navigator, 'clipboard', {
      configurable: true,
      value: {
        writeText: () =>
          ends.length === 0
            ? (ends.push(() => {}), Promise.resolve())
            : new Promise<void>((ok, no) => ends.push((y) => (y ? ok() : no(new Error('no'))))),
      },
    });
    expect(editor.select({ row: 0, col: 1 })).toBe(true);
    expect(runToolbarCommand(editor, `edit.${cells}`)).toEqual({ ok: true });
    await Bun.sleep(0);
    expect(editor.select({ row: 0, col: 0 })).toBe(true);
    expect(editor.beginEdit(draft).ok).toBe(true);
    const input = win.document.querySelector('.xlsx-cell-editor') as unknown as HTMLTextAreaElement;
    input.setSelectionRange(0, 2);
    expect(runToolbarCommand(editor, 'edit.copy')).toEqual({ ok: true });
    editor.cancelEdit();
    let give: (data: PasteData) => void = () => {};
    const read = new Promise<PasteData>((resolve) => (give = resolve));
    const context = { readClipboard: () => read };
    expect(runToolbarCommand(editor, 'edit.paste', undefined, context)).toEqual({ ok: true });
    const write = async (ok: boolean) => {
      ends[1]!(ok);
      await Bun.sleep(0);
    };
    const paste = async (text: string) => {
      give({ text });
      await read;
      await Bun.sleep(0);
    };
    return { editor, write, paste };
  }
  /** First!A1 and First!B1 after a save and a reopen. */
  async function firstRow(editor: XlsxEditorInstance) {
    const again = createXlsxEditor({ fonts: FONTS });
    editors.push(again);
    await again.load(editor.save()!);
    const out: (string | undefined)[] = [];
    for (const col of [0, 1]) {
      expect(again.select({ row: 0, col })).toBe(true);
      out.push(again.snapshot().activeCell?.content);
    }
    return out;
  }

  for (const cells of ['copy', 'cut'] as const)
    for (const [draft, text] of [
      ['65345', '65'],
      ['11345', '11'],
    ] as const)
      test(`over a ${cells} of cells, the text ${text} pastes as plain text`, async () => {
        const { editor, write, paste } = await textOverCells(cells, draft);
        await write(true);
        await paste(text);
        expect(editor.snapshot().refusal).toBeNull();
        // The cells of the copy or cut are never taken: a cut of B1 does not move.
        expect(await firstRow(editor)).toEqual([text, '11']);
      });

  for (const cells of ['copy', 'cut'] as const)
    for (const end of [
      'a read that ends first',
      'a write that fails',
      'a copy after the press',
    ] as const)
      test(`over a ${cells} of cells, ${end} is refused`, async () => {
        const { editor, write, paste } = await textOverCells(cells, '65345');
        if (end === 'a copy after the press') {
          expect(editor.select({ row: 0, col: 1 })).toBe(true);
          expect(editor.copy().ok).toBe(true);
          expect(editor.select({ row: 0, col: 0 })).toBe(true);
        }
        if (end === 'a read that ends first') await paste('65');
        await write(end !== 'a write that fails');
        // The end of the write never ends a copy of cells that came after it.
        if (end === 'a copy after the press')
          expect(clipboardOf(editor)?.pendingToken()).toBeTruthy();
        if (end !== 'a read that ends first') await paste('65');
        expect(editor.snapshot().refusal).toMatchObject({
          code: 'stale-revision',
          command: 'paste',
        });
        expect(await firstRow(editor)).toEqual(['12345', '11']);
      });
});

describe('a later write of the text of a cell edit owns the clipboard over an older write', () => {
  type Cells = 'copy' | 'cut';
  /**
   * Edit > `cells` of First!B1 (11) with its write held, a cell edit of A1 on `sheet` with
   * `draft` and its first two characters selected, and Edit > `text` of that text with its write
   * held. A copy cancels the edit and presses Edit > Paste with its read held.
   */
  async function overText(cells: Cells, draft: string, text: 'copy' | 'cut', sheet = 0) {
    const { editor, win } = await mounted();
    const ends: ((ok: boolean) => void)[] = [];
    Object.defineProperty(win.navigator, 'clipboard', {
      configurable: true,
      value: {
        writeText: () =>
          new Promise<void>((ok, no) => {
            ends.push((y) => (y ? ok() : no(new Error('no'))));
          }),
      },
    });
    expect(editor.select({ row: 0, col: 1 })).toBe(true);
    expect(runToolbarCommand(editor, `edit.${cells}`)).toEqual({ ok: true });
    expect(editor.setActiveSheet(sheet)).toBe(true);
    expect(editor.select({ row: 0, col: 0 })).toBe(true);
    expect(editor.beginEdit(draft).ok).toBe(true);
    const input = win.document.querySelector('.xlsx-cell-editor') as unknown as HTMLTextAreaElement;
    input.setSelectionRange(0, 2);
    expect(runToolbarCommand(editor, `edit.${text}`)).toEqual({ ok: true });
    let give: (data: PasteData) => void = () => {};
    const read = new Promise<PasteData>((resolve) => (give = resolve));
    const press = () => {
      editor.cancelEdit();
      const context = { readClipboard: () => read };
      expect(runToolbarCommand(editor, 'edit.paste', undefined, context)).toEqual({ ok: true });
    };
    const end = async (which: 'older' | 'text', ok: boolean) => {
      ends[which === 'older' ? 0 : 1]!(ok);
      await Bun.sleep(0);
    };
    const paste = async (got: string) => {
      give({ text: got });
      await read;
      await Bun.sleep(0);
    };
    return { editor, press, end, paste };
  }
  /** The first row of each sheet after a save and a reopen. */
  async function rows(editor: XlsxEditorInstance) {
    const again = createXlsxEditor({ fonts: FONTS });
    editors.push(again);
    await again.load(editor.save()!);
    const out: (string | undefined)[] = [];
    for (const s of [0, 1])
      for (const col of [0, 1]) {
        expect(again.setActiveSheet(s)).toBe(true);
        expect(again.select({ row: 0, col })).toBe(true);
        out.push(again.snapshot().activeCell?.content);
      }
    return out;
  }
  type Step = 'press' | 'older fails' | 'older ends well' | 'text ends well';
  const ORDERS: [string, Step[]][] = [
    ['the older write fails first', ['press', 'older fails', 'text ends well']],
    ['the older write fails last', ['press', 'text ends well', 'older fails']],
    ['the older write fails before the press', ['older fails', 'press', 'text ends well']],
    ['the older write ends well first', ['press', 'older ends well', 'text ends well']],
    ['the older write ends well last', ['press', 'text ends well', 'older ends well']],
  ];
  async function run(t: Awaited<ReturnType<typeof overText>>, steps: Step[]) {
    for (const step of steps)
      if (step === 'press') t.press();
      else await t.end(step === 'text ends well' ? 'text' : 'older', step !== 'older fails');
  }

  for (const cells of ['copy', 'cut'] as const)
    for (const [draft, text] of [
      ['65345', '65'],
      ['11345', '11'],
    ] as const)
      for (const [name, steps] of ORDERS)
        test(`over a ${cells} of cells, ${name}: the paste of ${text} lands`, async () => {
          const t = await overText(cells, draft, 'copy');
          await run(t, steps);
          await t.paste(text);
          expect(t.editor.snapshot().refusal).toBeNull();
          // B1 of the cut never moves: the paste takes the text, never the cells.
          expect(await rows(t.editor)).toEqual([text, '11', '2', '22']);
        });

  for (const cells of ['copy', 'cut'] as const)
    test(`over a ${cells} of cells, a paste on another sheet lands there`, async () => {
      const t = await overText(cells, '65345', 'copy', 1);
      await run(t, ['press', 'older fails', 'text ends well']);
      await t.paste('65');
      expect(t.editor.snapshot().refusal).toBeNull();
      expect(await rows(t.editor)).toEqual(['12345', '11', '65', '22']);
    });

  for (const cells of ['copy', 'cut'] as const)
    for (const end of ['the text write fails', 'Escape after the press', 'the older text'] as const)
      test(`over a ${cells} of cells, ${end} is refused`, async () => {
        const t = await overText(cells, '65345', 'copy');
        t.press();
        if (end === 'Escape after the press')
          expect((t.editor as unknown as { escape(): boolean }).escape()).toBe(true);
        await t.end('older', end !== 'the older text');
        await t.end('text', end !== 'the text write fails');
        await t.paste(end === 'the older text' ? '11' : '65');
        expect(t.editor.snapshot().refusal).toMatchObject({ code: 'stale-revision' });
        expect(await rows(t.editor)).toEqual(['12345', '11', '2', '22']);
      });

  for (const cells of ['copy', 'cut'] as const)
    for (const older of ['fails', 'ends well'] as const)
      test(`over a ${cells} of cells whose write ${older}, a cut of the text removes it`, async () => {
        const t = await overText(cells, '65345', 'cut');
        await t.end('older', older === 'ends well');
        await t.end('text', true);
        expect(t.editor.snapshot()).toMatchObject({ editText: '345' });
        // A later cell edit keeps its own state: the failure of the older write is not shown.
        expect(t.editor.snapshot().refusal).toBeNull();
        expect(t.editor.commitEdit().ok).toBe(true);
        expect(await rows(t.editor)).toEqual(['345', '11', '2', '22']);
      });

  for (const cells of ['copy', 'cut'] as const)
    test(`a ${cells} of cells whose write fails as the last write changes the intent`, async () => {
      const { editor, win } = await mounted();
      const clip = systemClipboard(win, 'deferred');
      expect(editor.select({ row: 0, col: 1 })).toBe(true);
      expect(runToolbarCommand(editor, `edit.${cells}`)).toEqual({ ok: true });
      const stamp = stampOf(editor);
      await clip.end(false);
      // Its text never reached the clipboard: the copy or cut ends, as a change of the intent.
      expect(clipboardOf(editor)?.pendingToken()).toBeNull();
      expect(stampHolds(editor, stamp)).toBe(false);
    });

  test('a cut of the text whose own write fails keeps the text', async () => {
    const t = await overText('cut', '65345', 'cut');
    await t.end('older', false);
    await t.end('text', false);
    expect(t.editor.snapshot()).toMatchObject({
      editText: '65345',
      refusal: { code: 'clipboard-write', command: 'cut' },
    });
  });
});
