// A destroyed editor shows no workbook. Its snapshot is the empty one in its mode, as an adapter
// root shows with no editor (`emptySnapshotOf`): no sheet names, no selection, no refusal. The
// editor keeps no copy or cut and no host. A load through either entry, `load` or the picked-file
// load (`openPickedWorkbook`), that was running at the destroy or that starts after it, opens
// nothing, notifies no one, and resolves with that snapshot: never `loading` that cannot settle,
// and never `ready` for a released workbook. A new editor in the same host still opens.

import { afterEach, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { Window } from 'happy-dom';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import {
  createXlsxEditor,
  emptySnapshotOf,
  type EditorSnapshot,
  type XlsxEditorInstance,
} from '../index.ts';
import { clipboardOf } from '../clipboard.ts';
import { editingOf } from '../editing-registry.ts';
import { openPickedWorkbook } from '../file-open.ts';
import { hostElementOfEditor } from '../host-realm.ts';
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

/** One worksheet `name` with A1 = `value` (ECMA-376 Part 1, 18.2.19 `CT_Sheet`, 18.3.1.4 `CT_Cell`). */
const book = (name: string, value: number) =>
  buildXlsx({ sheets: [{ name, rows: row(1, [c('A1', value)]) }] });

let windows: Window[] = [];
afterEach(async () => {
  for (const w of windows) await w.happyDOM.close();
  windows = [];
});

function hostIn(win: Window): HTMLElement {
  const host = win.document.createElement('div') as unknown as HTMLElement;
  win.document.body.appendChild(host as never);
  return host;
}

async function opened(mode: 'edit' | 'view' = 'edit') {
  const win = new Window();
  windows.push(win);
  const host = hostIn(win);
  const editor = createXlsxEditor({ fonts: FONTS, translate: (k) => k, mode });
  editor.attach(host);
  expect((await editor.load(book('Old', 1))).status).toBe('ready');
  return { editor, host, win };
}

/** Every listener notice of `editor` from now on, as the status it read. */
function notices(editor: XlsxEditorInstance): string[] {
  const heard: string[] = [];
  editor.subscribe(() => heard.push(editor.snapshot().status));
  return heard;
}

/** The snapshot of a destroyed editor in `mode`: the empty one, with nothing of the workbook. */
function expectCleared(s: EditorSnapshot, mode: 'edit' | 'view' = 'edit') {
  expect(s).toEqual(emptySnapshotOf(mode));
  expect(s.status).toBe('empty');
  expect(s.sheets).toEqual([]);
  expect(s.activeSheet).toBe(-1);
  expect(s.selection).toBeNull();
  expect(s.selectionRef).toBeNull();
  expect(s.activeCell).toBeNull();
  expect(s.refusal).toBeNull();
  expect(s.editing).toBe(false);
}

/** The two load entries of the editor. */
const ENTRIES = {
  load: (e: XlsxEditorInstance, bytes: Uint8Array) => e.load(bytes),
  picked: (e: XlsxEditorInstance, bytes: Uint8Array) =>
    openPickedWorkbook(e, new Blob([bytes.slice()])),
} as const;

describe('a destroyed editor', () => {
  test('keeps no sheet names, selection, copy, cut or host', async () => {
    const { editor, host, win } = await opened();
    expect(editor.select({ row: 0, col: 0 })).toBe(true);
    const copied = editor.copy();
    expect(copied.ok).toBe(true);
    const text = copied.ok ? copied.content.text : '';
    expect(clipboardOf(editor)?.pendingToken()).not.toBeNull();
    expect(editor.beginEdit('7').ok).toBe(true);
    const heard = notices(editor);
    editor.destroy();
    expectCleared(editor.snapshot());
    expect(clipboardOf(editor)?.pendingToken() ?? null).toBeNull();
    expect(clipboardOf(editor)?.tokenOfText(text)).toBeUndefined();
    expect(editingOf(editor)?.target ?? null).toBeNull();
    expect(hostElementOfEditor(editor)).toBeNull();
    expect(host.childElementCount).toBe(0);
    // A later attach is refused: the editor takes no host again.
    const other = hostIn(win);
    editor.attach(other);
    expect(other.childElementCount).toBe(0);
    expect(hostElementOfEditor(editor)).toBeNull();
    // The destroy committed the open edit, and its one notice read the workbook while it was open
    // (`destroy-last-edit.test.ts`). The release that followed told no one.
    expect(heard).toEqual(['ready']);
  });

  test('keeps its mode in the empty snapshot', async () => {
    const { editor } = await opened('view');
    editor.destroy();
    expectCleared(editor.snapshot(), 'view');
  });

  test('answers each existing caller without a throw or a change', async () => {
    const { editor, win } = await opened();
    editor.destroy();
    const before = editor.snapshot();
    expect(editor.select({ row: 0, col: 0 })).toBe(false);
    expect(editor.setActiveSheet(0)).toBe(false);
    expect(editor.enterValue('5').ok).toBe(false);
    expect(editor.paste({ text: '5' }).ok).toBe(false);
    expect(editor.copy().ok).toBe(false);
    expect(editor.save()).toBeNull();
    expect(await editor.saveInTasks()).toBeNull();
    expect(editor.renderPreview(hostIn(win))).toBe(false);
    expect(() => {
      editor.focus();
      editor.dismissRefusal();
      editor.detach();
      editor.close();
      editor.destroy();
    }).not.toThrow();
    expect(editor.snapshot()).toEqual(before);
    expectCleared(editor.snapshot());
  });

  for (const [name, entry] of Object.entries(ENTRIES)) {
    test(`${name}: a load after the destroy opens nothing and answers with the empty snapshot`, async () => {
      const { editor } = await opened();
      const heard = notices(editor);
      editor.destroy();
      const cleared = editor.snapshot();
      const answer = await entry(editor, book('New', 2));
      expect(answer).toBe(cleared);
      expect(editor.snapshot()).toBe(cleared);
      expectCleared(answer);
      expect(heard).toEqual([]);
      expect(editor.select({ row: 0, col: 0 })).toBe(false);
    });

    test(`${name}: a load that runs at the destroy settles with the empty snapshot`, async () => {
      const { editor } = await opened();
      const heard = notices(editor);
      const running = entry(editor, book('New', 2));
      // The load published `loading` at once; the destroy comes before its read ends.
      expect(editor.snapshot().status).toBe('loading');
      editor.destroy();
      const answer = await running;
      expectCleared(answer);
      expect(editor.snapshot()).toBe(answer);
      expect(heard).toEqual(['loading']);
    });

    test(`${name}: a destroy between two slices of the read still opens nothing`, async () => {
      const { editor, win } = await opened();
      const heard = notices(editor);
      // Each reading of the clock jumps a second, so the read yields after every step
      // (`runStepsInSlices`). Without `MessageChannel`, each slice waits for a timer of the host
      // window (`queueTask`), in order with the timers below: the destroy lands between two
      // slices of the read.
      const clock = globalThis.performance;
      const channel = Object.getOwnPropertyDescriptor(globalThis, 'MessageChannel');
      const reading = Object.getOwnPropertyDescriptor(clock, 'now');
      let now = clock.now();
      Object.defineProperty(clock, 'now', { configurable: true, value: () => (now += 1000) });
      Object.defineProperty(globalThis, 'MessageChannel', { configurable: true, value: undefined });
      try {
        const running = entry(editor, book('New', 2));
        await new Promise((resolve) => win.setTimeout(resolve, 0));
        await new Promise((resolve) => win.setTimeout(resolve, 0));
        expect(editor.snapshot().status).toBe('loading');
        editor.destroy();
        const answer = await running;
        expectCleared(answer);
        expect(editor.snapshot()).toBe(answer);
        expect(heard).toEqual(['loading']);
      } finally {
        // Both are put back as they were: an own property, or none.
        if (reading) Object.defineProperty(clock, 'now', reading);
        else Reflect.deleteProperty(clock, 'now');
        if (channel) Object.defineProperty(globalThis, 'MessageChannel', channel);
        else Reflect.deleteProperty(globalThis, 'MessageChannel');
      }
    });
  }

  for (const [name, entry] of Object.entries(ENTRIES)) {
    test(`${name}: fonts that fail after the destroy leave the empty snapshot`, async () => {
      const win = new Window();
      windows.push(win);
      let fail: (cause: Error) => void = () => {};
      const editor = createXlsxEditor({
        fonts: () => new Promise((_, reject) => (fail = reject)),
        translate: (k) => k,
      });
      editor.attach(hostIn(win));
      const heard = notices(editor);
      const running = entry(editor, book('New', 2));
      // Let the first open reach the font load, which waits.
      for (let i = 0; i < 5; i += 1) await Promise.resolve();
      expect(editor.snapshot().status).toBe('loading');
      editor.destroy();
      fail(new Error('offline'));
      const answer = await running;
      expectCleared(answer);
      expect(editor.snapshot().failure).toBeNull();
      expect(heard).toEqual(['loading']);
    });
  }

  test('picked: a destroy while the browser reads the file settles with the empty snapshot', async () => {
    const { editor } = await opened();
    const heard = notices(editor);
    let give: (b: ArrayBuffer) => void = () => {};
    const file = { arrayBuffer: () => new Promise<ArrayBuffer>((r) => (give = r)) } as Blob;
    const running = openPickedWorkbook(editor, file);
    expect(editor.snapshot().status).toBe('loading');
    editor.destroy();
    give(book('New', 2).slice().buffer as ArrayBuffer);
    const answer = await running;
    expectCleared(answer);
    expect(heard).toEqual(['loading']);
  });

  test('control: a live editor opens through each entry, and a new editor opens in the old host', async () => {
    const { editor, host } = await opened();
    expect((await editor.load(book('Next', 2))).sheets.map((s) => s.name)).toEqual(['Next']);
    const picked = await openPickedWorkbook(editor, new Blob([book('Picked', 3).slice()]));
    expect(picked.status).toBe('ready');
    expect(picked.sheets.map((s) => s.name)).toEqual(['Picked']);
    editor.destroy();
    const fresh = createXlsxEditor({ fonts: FONTS, translate: (k) => k });
    fresh.attach(host);
    const answer = await fresh.load(book('Fresh', 4));
    expect(answer.status).toBe('ready');
    expect(answer.sheets.map((s) => s.name)).toEqual(['Fresh']);
    expect(hostElementOfEditor(fresh)).toBe(host);
    expect(fresh.select({ row: 0, col: 0 })).toBe(true);
    expect(fresh.snapshot().activeCell?.content).toBe('4');
    fresh.destroy();
  });
});
