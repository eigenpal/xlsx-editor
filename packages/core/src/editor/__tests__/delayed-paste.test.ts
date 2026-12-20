// Edit > Paste waits for the read of the system clipboard (`delayed-command.ts`). The paste lands
// only on the workbook, sheet, selection and cell edit of the press, at its revision and mode.
// Else it is refused with `stale-revision` while that workbook still shows, and nothing else
// changes. Another workbook, or a closed or destroyed editor, gets no edit and no refusal.
// The intent of the clipboard counts too: a copy or cut after the press, the end of one with
// Escape, or a write of the clipboard that still ran at the press and did not reach the read.

import { afterEach, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { Window } from 'happy-dom';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { createXlsxEditor, runToolbarCommand, type XlsxEditorInstance } from '../index.ts';
import { clipboardOf, type PasteData } from '../clipboard.ts';
import { stampOf } from '../delayed-command.ts';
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

/** document1: First (A1 = 1, B1 = 11) and Second (A1 = 2, B1 = 22). */
const document1 = () =>
  buildXlsx({
    sheets: [
      { name: 'First', rows: row(1, [c('A1', 1), c('B1', 11)]) },
      { name: 'Second', rows: row(1, [c('A1', 2), c('B1', 22)]) },
    ],
  });
/** document2: Other (A1 = 2, B1 = 22). */
const document2 = () =>
  buildXlsx({ sheets: [{ name: 'Other', rows: row(1, [c('A1', 2), c('B1', 22)]) }] });

let editors: XlsxEditorInstance[] = [];
afterEach(() => {
  for (const e of editors) e.destroy();
  editors = [];
});

/** The window of the last `mounted` editor, for a fake system clipboard. */
let lastWindow: Window | null = null;

async function mounted() {
  const win = new Window();
  lastWindow = win;
  const host = win.document.createElement('div') as unknown as HTMLElement;
  win.document.body.appendChild(host as never);
  const editor = createXlsxEditor({ fonts: FONTS, translate: (k) => k });
  editors.push(editor);
  editor.attach(host);
  await editor.load(document1());
  return editor;
}

/** Press Edit > Paste; the clipboard read ends when the test calls `give` or `fail`. */
function pressPaste(editor: XlsxEditorInstance) {
  let give: (data: PasteData) => void = () => {};
  let fail: (cause: unknown) => void = () => {};
  const read = new Promise<PasteData>((resolve, reject) => {
    give = resolve;
    fail = reject;
  });
  expect(runToolbarCommand(editor, 'edit.paste', undefined, { readClipboard: () => read })).toEqual(
    { ok: true }
  );
  return {
    give: async (text: string) => {
      give({ text });
      await read;
      await Bun.sleep(0);
    },
    fail: async () => {
      fail(new Error('no permission'));
      await read.catch(() => undefined);
      await Bun.sleep(0);
    },
  };
}

/** The content of each cell of the first row of each sheet, by sheet name and reference. */
async function cells(bytes: Uint8Array | null) {
  expect(bytes).not.toBeNull();
  const again = createXlsxEditor({ fonts: FONTS });
  editors.push(again);
  await again.load(bytes!);
  const found: Record<string, string | undefined> = {};
  for (const [sheet, s] of again.snapshot().sheets.entries())
    for (const col of [0, 1]) {
      expect(again.setActiveSheet(sheet)).toBe(true);
      expect(again.select({ row: 0, col })).toBe(true);
      found[`${s.name}!${'AB'[col]}1`] = again.snapshot().activeCell?.content;
    }
  return found;
}

const UNCHANGED = { 'First!A1': '1', 'First!B1': '11', 'Second!A1': '2', 'Second!B1': '22' };

describe('a delayed paste of the menu', () => {
  test('lands on the cell of the press when nothing changed', async () => {
    const editor = await mounted();
    const paste = pressPaste(editor);
    await paste.give('813');
    expect(editor.snapshot().refusal).toBeNull();
    expect(await cells(editor.save())).toEqual({ ...UNCHANGED, 'First!A1': '813' });
  });

  const CHANGES: Record<string, (e: XlsxEditorInstance) => void> = {
    selection: (e) => expect(e.select({ row: 0, col: 1 })).toBe(true),
    'active cell in the range': (e) => {
      expect(e.select({ row: 0, col: 0 }, { row: 0, col: 1 })).toBe(true);
    },
    sheet: (e) => expect(e.setActiveSheet(1)).toBe(true),
    revision: (e) => expect(e.enterValue('5', { row: 0, col: 1 }).ok).toBe(true),
    mode: (e) => expect(e.setMode('view')).toBe(true),
    draft: (e) => expect(e.setEditText('7').ok).toBe(true),
    'undo and redo': (e) => {
      expect(e.enterValue('5', { row: 0, col: 1 }).ok).toBe(true);
      expect(e.undo().ok).toBe(true);
    },
  };

  for (const [name, change] of Object.entries(CHANGES)) {
    test(`is refused after a change of the ${name}, and changes nothing more`, async () => {
      const editor = await mounted();
      // The selection-in-range case starts from a range with its active cell at A1.
      if (name === 'active cell in the range')
        expect(editor.select({ row: 0, col: 1 }, { row: 0, col: 0 })).toBe(true);
      const paste = pressPaste(editor);
      change(editor);
      const before = editor.snapshot();
      await paste.give('813');
      const after = editor.snapshot();
      expect(after.refusal).toMatchObject({ code: 'stale-revision', command: 'paste' });
      // Only the refusal changed: the cells, the revision, the selection, the draft stay.
      expect({ ...after, refusal: null }).toMatchObject({
        revision: before.revision,
        activeSheet: before.activeSheet,
        selectionRef: before.selectionRef,
        editing: before.editing,
        editText: before.editText,
        mode: before.mode,
      });
      if (name === 'mode') expect(editor.setMode('edit')).toBe(true);
      if (name === 'draft') editor.cancelEdit();
      const saved = await cells(editor.save());
      expect(saved).toEqual({
        ...UNCHANGED,
        ...(name === 'revision' ? { 'First!B1': '5' } : {}),
      });
    });
  }

  test('a refusal names the paste', async () => {
    const editor = await mounted();
    const paste = pressPaste(editor);
    expect(editor.select({ row: 0, col: 1 })).toBe(true);
    await paste.give('813');
    expect(editor.snapshot().refusal?.code).toBe('stale-revision');
    // The editor's text for it (`refusalText`) is the paste's own.
    const { refusalText } = await import('../cell-input.ts');
    expect(refusalText(editor.snapshot().refusal!, (k) => k)).toBe('editing.pasteStale');
  });

  test('never lands on another workbook, and shows no refusal there', async () => {
    const editor = await mounted();
    const paste = pressPaste(editor);
    await editor.load(document2());
    await paste.give('813');
    expect(editor.snapshot()).toMatchObject({ revision: 0, refusal: null, selectionRef: 'A1' });
    expect(await cells(editor.save())).toEqual({ 'Other!A1': '2', 'Other!B1': '22' });
  });

  test('a read that fails after another open shows no refusal on the new workbook', async () => {
    const editor = await mounted();
    const paste = pressPaste(editor);
    await editor.load(document2());
    await paste.fail();
    expect(editor.snapshot().refusal).toBeNull();
  });

  test('a read that fails on the workbook of the press shows its refusal', async () => {
    const editor = await mounted();
    const paste = pressPaste(editor);
    expect(editor.select({ row: 0, col: 1 })).toBe(true);
    await paste.fail();
    expect(editor.snapshot().refusal?.code).toBe('clipboard-read');
  });

  test('a load that runs when the read ends gets no edit', async () => {
    const editor = await mounted();
    const paste = pressPaste(editor);
    const loading = editor.load(document2());
    await paste.give('813');
    await loading;
    expect(editor.snapshot()).toMatchObject({ revision: 0, refusal: null });
    expect(await cells(editor.save())).toEqual({ 'Other!A1': '2', 'Other!B1': '22' });
  });

  test('a close or a destroy gets no edit and no throw', async () => {
    for (const end of ['close', 'destroy'] as const) {
      const editor = await mounted();
      const paste = pressPaste(editor);
      editor[end]();
      await paste.give('813');
      if (end === 'close')
        expect(editor.snapshot()).toMatchObject({ status: 'empty', refusal: null });
    }
  });

  test('a cut moves only from the press; a later move of the selection refuses it', async () => {
    for (const moved of [false, true]) {
      const editor = await mounted();
      const cut = editor.cut();
      expect(cut.ok).toBe(true);
      expect(editor.select({ row: 0, col: 1 })).toBe(true);
      const paste = pressPaste(editor);
      if (moved) expect(editor.setActiveSheet(1)).toBe(true);
      await paste.give(cut.ok ? cut.content.text : '');
      // A save clears the refusal: read it first.
      const refusal = editor.snapshot().refusal;
      const saved = await cells(editor.save());
      if (moved) {
        expect(refusal?.code).toBe('stale-revision');
        expect(saved).toEqual(UNCHANGED);
      } else {
        expect(refusal).toBeNull();
        expect(saved).toEqual({ ...UNCHANGED, 'First!A1': '', 'First!B1': '1' });
      }
    }
  });

  test('a paste into an open cell edit needs the same edit and draft', async () => {
    const editor = await mounted();
    expect(editor.setEditText('4').ok).toBe(true);
    const paste = pressPaste(editor);
    expect(editor.setEditText('45').ok).toBe(true);
    await paste.give('813');
    expect(editor.snapshot()).toMatchObject({
      editing: true,
      editText: '45',
      refusal: { code: 'stale-revision', command: 'paste' },
    });
  });

  test('never takes a cut that came after the press', async () => {
    for (const text of ['2', '99']) {
      const editor = await mounted();
      const paste = pressPaste(editor);
      expect(editor.setActiveSheet(1)).toBe(true);
      const cut = editor.cut();
      expect(cut.ok && cut.content.text).toBe('2');
      expect(editor.setActiveSheet(0)).toBe(true);
      await paste.give(text);
      expect(editor.snapshot().refusal).toMatchObject({ code: 'stale-revision', command: 'paste' });
      expect(await cells(editor.save())).toEqual(UNCHANGED);
    }
  });

  test('a cut that waited at the press moves; Escape or a new copy after the press stops it', async () => {
    for (const after of ['nothing', 'escape', 'copy'] as const) {
      const editor = await mounted();
      expect(editor.setActiveSheet(1)).toBe(true);
      expect(editor.cut().ok).toBe(true);
      expect(editor.setActiveSheet(0)).toBe(true);
      const paste = pressPaste(editor);
      if (after === 'escape')
        expect((editor as unknown as { escape(): boolean }).escape()).toBe(true);
      if (after === 'copy') {
        expect(editor.setActiveSheet(1)).toBe(true);
        expect(editor.cut().ok).toBe(true);
        expect(editor.setActiveSheet(0)).toBe(true);
      }
      await paste.give('2');
      const refusal = editor.snapshot().refusal;
      const saved = await cells(editor.save());
      if (after === 'nothing') {
        expect(refusal).toBeNull();
        expect(saved).toEqual({ ...UNCHANGED, 'First!A1': '2', 'Second!A1': '' });
      } else {
        expect(refusal?.code).toBe('stale-revision');
        expect(saved).toEqual(UNCHANGED);
      }
    }
  });

  test('a read must hold the clipboard write that ran at the press', async () => {
    for (const read of ['old', 'written', 'copy after the press'] as const) {
      const editor = await mounted();
      let ended: () => void = () => {};
      const writing = new Promise<void>((resolve) => (ended = resolve));
      const written: string[] = [];
      Object.defineProperty(lastWindow!.navigator, 'clipboard', {
        configurable: true,
        value: { writeText: (t: string) => (written.push(t), writing), readText: async () => '' },
      });
      // Edit > Copy of B1: the grid fires no clipboard event here, so the editor writes the
      // system clipboard itself, and the write still runs at the press of Paste.
      expect(editor.select({ row: 0, col: 1 })).toBe(true);
      expect(runToolbarCommand(editor, 'edit.copy').ok).toBe(true);
      expect(written).toEqual(['11']);
      expect(editor.select({ row: 0, col: 0 })).toBe(true);
      const paste = pressPaste(editor);
      if (read === 'copy after the press') {
        expect(runToolbarCommand(editor, 'edit.copy').ok).toBe(true);
        expect(written).toEqual(['11', '1']);
      }
      ended();
      await paste.give(read === 'old' ? 'from before' : '11');
      const refusal = editor.snapshot().refusal;
      const saved = await cells(editor.save());
      if (read === 'written') {
        expect(refusal).toBeNull();
        expect(saved).toEqual({ ...UNCHANGED, 'First!A1': '11' });
      } else {
        expect(refusal).toMatchObject({ code: 'stale-revision', command: 'paste' });
        expect(saved).toEqual(UNCHANGED);
      }
    }
  });

  test('a copy of the cell edit text after the press stops the paste', async () => {
    const editor = await mounted();
    const written: string[] = [];
    Object.defineProperty(lastWindow!.navigator, 'clipboard', {
      configurable: true,
      value: { writeText: async (t: string) => void written.push(t), readText: async () => '' },
    });
    expect(editor.beginEdit('45').ok).toBe(true);
    const input = lastWindow!.document.querySelector('.xlsx-cell-editor') as unknown as {
      setSelectionRange(start: number, end: number): void;
    };
    input.setSelectionRange(0, 2);
    const paste = pressPaste(editor);
    // Edit > Copy in the open cell edit writes its selected text, and changes no edit state.
    expect(runToolbarCommand(editor, 'edit.copy').ok).toBe(true);
    expect(written).toEqual(['45']);
    await paste.give('45');
    expect(editor.snapshot()).toMatchObject({
      editing: true,
      editText: '45',
      refusal: { code: 'stale-revision', command: 'paste' },
    });
  });
});

describe('a delayed paste and the write of a cut through the editor', () => {
  /** Edit > Cut of First!B1 through the editor with its write held, then Edit > Paste at A1. */
  async function cutThenPaste() {
    const editor = await mounted();
    let succeed: () => void = () => {};
    let reject: (cause: unknown) => void = () => {};
    const writing = new Promise<void>((resolve, fail) => {
      succeed = resolve;
      reject = fail;
    });
    writing.catch(() => undefined);
    Object.defineProperty(lastWindow!.navigator, 'clipboard', {
      configurable: true,
      value: { writeText: () => writing, readText: async () => '' },
    });
    expect(editor.select({ row: 0, col: 1 })).toBe(true);
    expect(runToolbarCommand(editor, 'edit.cut').ok).toBe(true);
    expect(editor.select({ row: 0, col: 0 })).toBe(true);
    const paste = pressPaste(editor);
    const settle = async (ok: boolean) => {
      if (ok) succeed();
      else reject(new Error('refused'));
      await Bun.sleep(0);
    };
    return { editor, paste, settle };
  }
  const MOVED = { ...UNCHANGED, 'First!A1': '11', 'First!B1': '' };

  test('a cut whose write ended well before the read moves', async () => {
    const { editor, paste, settle } = await cutThenPaste();
    await settle(true);
    await paste.give('11');
    expect(editor.snapshot().refusal).toBeNull();
    expect(await cells(editor.save())).toEqual(MOVED);
  });

  test('a read that ends while the write of the cut runs never takes the cut', async () => {
    const { editor, paste, settle } = await cutThenPaste();
    const token = clipboardOf(editor)?.pendingToken();
    await paste.give('11');
    expect(editor.snapshot().refusal).toMatchObject({ code: 'stale-revision', command: 'paste' });
    // The write ends well later: the cut still waits, and Paste again moves it.
    await settle(true);
    expect(clipboardOf(editor)?.pendingToken()).toBe(token!);
    expect(await cells(editor.save())).toEqual(UNCHANGED);
    const again = pressPaste(editor);
    await again.give('11');
    expect(editor.snapshot().refusal).toBeNull();
    expect(await cells(editor.save())).toEqual(MOVED);
  });

  test('a write that fails after the read keeps both cells, and says that nothing was cut', async () => {
    const { editor, paste, settle } = await cutThenPaste();
    await paste.give('11');
    await settle(false);
    expect(editor.snapshot().refusal).toEqual({ code: 'clipboard-write', command: 'cut' });
    expect(clipboardOf(editor)?.pendingToken()).toBeNull();
    expect(await cells(editor.save())).toEqual(UNCHANGED);
  });

  test('a write that failed before the read keeps both cells', async () => {
    const { editor, paste, settle } = await cutThenPaste();
    await settle(false);
    await paste.give('11');
    expect(editor.snapshot().refusal).toMatchObject({ code: 'stale-revision', command: 'paste' });
    expect(await cells(editor.save())).toEqual(UNCHANGED);
  });
});

describe('a delayed paste after a change that comes back', () => {
  for (const change of ['copy and Escape', 'cut and Escape', 'view mode and back'] as const)
    test(`${change} after the press stops the paste`, async () => {
      const editor = await mounted();
      const paste = pressPaste(editor);
      const escape = () => (editor as unknown as { escape(): boolean }).escape();
      if (change === 'copy and Escape') expect(editor.copy().ok && escape()).toBe(true);
      if (change === 'cut and Escape') expect(editor.cut().ok && escape()).toBe(true);
      if (change === 'view mode and back')
        expect(editor.setMode('view') && editor.setMode('edit')).toBe(true);
      await paste.give('813');
      expect(editor.snapshot().refusal).toMatchObject({ code: 'stale-revision', command: 'paste' });
      expect(await cells(editor.save())).toEqual(UNCHANGED);
    });

  test('a call with the mode that the editor has is no change: the paste lands', async () => {
    const editor = await mounted();
    const paste = pressPaste(editor);
    const requests = editor.snapshot().modeRequests;
    expect(editor.setMode('edit')).toBe(true);
    expect(editor.snapshot().modeRequests).toBe(requests + 1);
    await paste.give('813');
    expect(editor.snapshot().refusal).toBeNull();
    expect(await cells(editor.save())).toEqual({ ...UNCHANGED, 'First!A1': '813' });
  });

  test('a move of the selection away and back is the same selection: the paste lands', async () => {
    const editor = await mounted();
    const paste = pressPaste(editor);
    expect(editor.select({ row: 0, col: 1 })).toBe(true);
    expect(editor.select({ row: 0, col: 0 })).toBe(true);
    await paste.give('813');
    expect(editor.snapshot().refusal).toBeNull();
    expect(await cells(editor.save())).toEqual({ ...UNCHANGED, 'First!A1': '813' });
  });
});

describe('a delayed paste while an older clipboard write runs', () => {
  type Route = 'editor' | 'browser';
  interface Overlap {
    /** Runs after the copy of A1. */
    readonly between?: (e: XlsxEditorInstance) => unknown;
    /** `browser`: the grid takes the clipboard event of the latest command, and the browser writes. */
    readonly route?: Route;
  }
  /**
   * Edit > Copy of First!A1 with its write held, then `latest` of B1 with a write that ends at
   * once (`route`), then Edit > Paste at A1 (`press`).
   */
  async function overlap(latest: 'copy' | 'cut', { between, route = 'editor' }: Overlap = {}) {
    const editor = await mounted();
    const doc = lastWindow!.document;
    let release: () => void = () => {};
    const holding = new Promise<void>((resolve) => (release = resolve));
    const written: string[] = [];
    Object.defineProperty(lastWindow!.navigator, 'clipboard', {
      configurable: true,
      value: {
        writeText: (t: string) => (written.push(t), written.length === 1 ? holding : undefined),
        readText: async () => '',
      },
    });
    expect(runToolbarCommand(editor, 'edit.copy').ok).toBe(true);
    await between?.(editor);
    expect(editor.select({ row: 0, col: 1 })).toBe(true);
    // The browser fires the event at the focused grid, which writes the clipboard data.
    if (route === 'browser')
      (doc as unknown as { execCommand(kind: string): boolean }).execCommand = (kind) => {
        const event = new lastWindow!.Event(kind, { bubbles: true, cancelable: true });
        const setData = (type: string, text: string) => {
          if (type === 'text/plain') written.push(text);
        };
        Object.defineProperty(event, 'clipboardData', { value: { setData, types: [] } });
        doc.activeElement!.dispatchEvent(event);
        return true;
      };
    expect(runToolbarCommand(editor, `edit.${latest}`).ok).toBe(true);
    await Bun.sleep(0);
    expect(written).toEqual(['1', '11']);
    expect(editor.select({ row: 0, col: 0 })).toBe(true);
    const end = async () => {
      release();
      await Bun.sleep(0);
    };
    return { editor, press: () => pressPaste(editor), end };
  }
  const result = (latest: 'copy' | 'cut') =>
    latest === 'cut'
      ? { ...UNCHANGED, 'First!A1': '11', 'First!B1': '' }
      : { ...UNCHANGED, 'First!A1': '11' };
  const escape = (e: XlsxEditorInstance) => (e as unknown as { escape(): boolean }).escape();

  for (const route of ['editor', 'browser'] as const)
    for (const latest of ['copy', 'cut'] as const)
      for (const when of ['runs', 'ended before the read', 'Escape', 'another open'] as const)
        test(`${route}: the text of the last ${latest} lands while the older write ${when}`, async () => {
          const between = (e: XlsxEditorInstance) =>
            when === 'Escape' ? escape(e) : when === 'another open' ? e.load(document1()) : null;
          const { editor, press, end } = await overlap(latest, { between, route });
          const paste = press();
          if (when === 'ended before the read') await end();
          await paste.give('11');
          expect(editor.snapshot().refusal).toBeNull();
          await end();
          expect(await cells(editor.save())).toEqual(result(latest));
        });

  for (const route of ['editor', 'browser'] as const)
    for (const text of ['1', 'other'])
      test(`${route}: a read of "${text}", not the text of the last write, is refused`, async () => {
        const { editor, press, end } = await overlap('cut', { route });
        const paste = press();
        await end();
        await paste.give(text);
        expect(editor.snapshot().refusal).toMatchObject({
          code: 'stale-revision',
          command: 'paste',
        });
        expect(await cells(editor.save())).toEqual(UNCHANGED);
      });

  for (const route of ['editor', 'browser'] as const)
    test(`${route}: the older write that ends after the last one puts its text back`, async () => {
      const { editor, press, end } = await overlap('copy', { route });
      await end();
      // No write runs at this press. The text of the older write is not the last copy.
      const stale = press();
      await stale.give('1');
      expect(editor.snapshot().refusal).toMatchObject({ code: 'stale-revision', command: 'paste' });
      // Another text, such as a copy of another program, pastes.
      const other = press();
      await other.give('813');
      expect(editor.snapshot().refusal).toBeNull();
      expect(await cells(editor.save())).toEqual({ ...UNCHANGED, 'First!A1': '813' });
      // The next write of the editor ends the stale text.
      expect(runToolbarCommand(editor, 'edit.copy').ok).toBe(true);
      await Bun.sleep(0);
      expect(stampOf(editor).stale).toBeNull();
    });

  test('with no write that runs, the editor keeps only the text that an older write put back', async () => {
    const { editor, press, end } = await overlap('copy');
    const paste = press();
    expect(stampOf(editor)).toMatchObject({
      writing: { text: '11', state: 'written' },
      stale: null,
    });
    await end();
    expect(stampOf(editor)).toMatchObject({ writing: null, stale: '1' });
    await paste.give('11');
    expect(editor.snapshot().refusal).toBeNull();
  });
});
