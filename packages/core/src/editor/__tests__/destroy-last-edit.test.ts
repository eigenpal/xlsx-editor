// A destroy tells the listeners of the open edit before the workbook goes (`destroy` in
// `editor-instance.ts`). The edit commits, and the listeners hear the `change` of the new revision
// while the workbook is still open, so a listener can save it. While an input method composes,
// the edit is dropped, and the listeners hear the `edit-dropped` refusal. Only then does the
// workbook go, with no notice, and the snapshot is the empty one. This holds for a destroy that a
// host calls directly, for one inside another command, and after a detach (the adapters' unmount).
// A listener that destroys again, attaches or loads during that last notice changes nothing, and a
// load that runs at the destroy opens nothing, at each step of the load.

import { afterEach, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { Window } from 'happy-dom';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { createXlsxEditor, emptySnapshotOf, type XlsxEditorInstance } from '../index.ts';
import { editorCommand } from '../command-boundary.ts';
import { openPickedWorkbook } from '../file-open.ts';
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

/** A mounted editor with sheet `Old` open, A1 = 1. */
async function opened() {
  const win = new Window();
  windows.push(win);
  const host = hostIn(win);
  const editor = createXlsxEditor({ fonts: FONTS, translate: (k) => k });
  editor.attach(host);
  expect((await editor.load(book('Old', 1))).status).toBe('ready');
  return { editor, host, win };
}

type Entry = [string, ...unknown[]];

/**
 * What the listeners of `editor` hear from now on: each `change` with the status, the A1 text and
 * the revision that it reads, and the bytes of a save that it starts for a change with no source,
 * as the `DocumentChange.source` documentation recommends; each `rejection`; each notice.
 */
function listen(editor: XlsxEditorInstance) {
  const log: Entry[] = [];
  const saved: Uint8Array[] = [];
  const read = () => {
    const s = editor.snapshot();
    return [s.status, s.activeCell?.content ?? null, s.revision] as const;
  };
  editor.on('change', (change) => {
    log.push(['change', change, ...read()]);
    if (change.source) return;
    const bytes = editor.save();
    if (bytes) saved.push(bytes);
  });
  editor.on('rejection', (r) => log.push(['rejection', r.code, ...read()]));
  editor.subscribe(() => log.push(['notice', ...read()]));
  return { log, saved };
}

/** A1 of `bytes`, opened in a new editor. */
async function cellA1(bytes: Uint8Array): Promise<string | null> {
  const editor = createXlsxEditor({ fonts: FONTS, translate: (k) => k });
  const s = await editor.load(bytes);
  expect(s.status).toBe('ready');
  return s.activeCell?.content ?? null;
}

const WAYS: Record<string, (e: XlsxEditorInstance) => void> = {
  direct: (e) => e.destroy(),
  'inside a command': (e) => editorCommand(e, () => e.destroy()),
  'after a detach': (e) => {
    e.detach();
    e.destroy();
  },
};

describe('a destroy tells the last edit first', () => {
  for (const [way, destroy] of Object.entries(WAYS)) {
    test(`${way}: the listeners hear the commit on the open workbook and can save it`, async () => {
      const { editor } = await opened();
      expect(editor.setEditText('7').ok).toBe(true);
      const { log, saved } = listen(editor);
      destroy(editor);
      expect(log).toEqual([
        ['change', { revision: 1 }, 'ready', '7', 1],
        ['notice', 'ready', '7', 1],
      ]);
      // No `close` change follows: the workbook goes after the listeners, with no notice.
      expect(saved).toHaveLength(1);
      expect(await cellA1(saved[0]!)).toBe('7');
      expect(editor.snapshot()).toEqual(emptySnapshotOf('edit'));
    });

    test(`${way}: while an input method composes, the listeners hear edit-dropped`, async () => {
      const { editor } = await opened();
      expect(editor.setEditText('7', { composing: true }).ok).toBe(true);
      const { log, saved } = listen(editor);
      destroy(editor);
      expect(log).toEqual([
        ['rejection', 'edit-dropped', 'ready', '1', 0],
        ['notice', 'ready', '1', 0],
      ]);
      expect(saved).toHaveLength(0);
      expect(editor.snapshot()).toEqual(emptySnapshotOf('edit'));
    });
  }

  test('a destroy with no open edit tells no one', async () => {
    const { editor } = await opened();
    const { log } = listen(editor);
    editor.destroy();
    expect(log).toEqual([]);
    expect(editor.snapshot()).toEqual(emptySnapshotOf('edit'));
  });

  test('a listener that destroys again, attaches or loads in the last notice changes nothing', async () => {
    const { editor, win } = await opened();
    expect(editor.setEditText('7').ok).toBe(true);
    const other = hostIn(win);
    const loads: Promise<unknown>[] = [];
    let calls = 0;
    editor.on('change', () => {
      calls += 1;
      editor.destroy();
      editor.attach(other);
      loads.push(editor.load(book('Late', 9)));
      loads.push(openPickedWorkbook(editor, book('Picked', 8)));
    });
    const { log } = listen(editor);
    editor.destroy();
    expect(calls).toBe(1);
    expect(log.map((e) => e[0])).toEqual(['change', 'notice']);
    expect(other.childElementCount).toBe(0);
    const cleared = editor.snapshot();
    expect(cleared).toEqual(emptySnapshotOf('edit'));
    // A repeat does nothing: the snapshot stays the same object.
    editor.destroy();
    expect(editor.snapshot()).toBe(cleared);
    // Each load answers after the release, with the empty snapshot, and tells no one.
    for (const answer of await Promise.all(loads)) expect(answer).toBe(cleared);
    expect(log).toHaveLength(2);
    expect(editor.snapshot()).toBe(cleared);
  });
});

const ENTRIES = {
  load: (e: XlsxEditorInstance, bytes: Uint8Array) => e.load(bytes),
  picked: (e: XlsxEditorInstance, bytes: Uint8Array) => openPickedWorkbook(e, bytes),
} as const;

describe('a destroy while a load runs', () => {
  for (const [name, entry] of Object.entries(ENTRIES)) {
    test(`${name}: at each step of the load, the load opens nothing`, async () => {
      // Each count of turns stops the load at a later step: the font load, the read, its end.
      let loading = 0;
      for (let turns = 0; turns < 8; turns++) {
        const { editor } = await opened();
        const running = entry(editor, book('Next', 2));
        for (let i = 0; i < turns; i++) await Promise.resolve();
        const before = editor.snapshot().status;
        if (before === 'loading') loading += 1;
        const { log } = listen(editor);
        editor.destroy();
        const cleared = editor.snapshot();
        expect(cleared).toEqual(emptySnapshotOf('edit'));
        const answer = await running;
        // A load that ran at the destroy answers with the empty snapshot; one that had settled
        // answered before it, with its own snapshot.
        if (before === 'loading') expect(answer).toBe(cleared);
        expect(editor.snapshot()).toBe(cleared);
        expect(log).toEqual([]);
      }
      // The control: the counts reached the steps where the load still runs.
      expect(loading).toBeGreaterThanOrEqual(3);
    });
  }
});
