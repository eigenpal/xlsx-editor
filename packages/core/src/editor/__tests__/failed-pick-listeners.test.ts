// A picked file that does not open puts back the workbook, its open edit and the refusal
// `open-failed` in one notification (`openPickedWorkbook`, `EditorListeners`). That restored state
// is the baseline of each listener of the round, also when an earlier listener of the same round
// acts on the editor: a later `change` listener hears an edit as an edit (no `source`), so a host
// that saves on such a change saves it, and a dismissed refusal or no action fires no change. The
// pick answers with the snapshot after its listeners acted.
//
// The workbook is one worksheet `Old` with A1 = 1 (ECMA-376 Part 1, 18.2.19 `CT_Sheet`, 18.3.1.4
// `CT_Cell`). The picked file is empty bytes, which do not open.

import { afterEach, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { Window } from 'happy-dom';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { createXlsxEditor, emptySnapshotOf, type XlsxEditorInstance } from '../index.ts';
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

const OLD = buildXlsx({ sheets: [{ name: 'Old', rows: row(1, [c('A1', 1)]) }] });
const BAD = new Uint8Array(0);

let windows: Window[] = [];
afterEach(async () => {
  for (const w of windows) await w.happyDOM.close();
  windows = [];
});

/** A mounted editor with `Old` open and an open edit of A1 with the text 7. */
async function editing() {
  const win = new Window();
  windows.push(win);
  const host = win.document.createElement('div') as unknown as HTMLElement;
  win.document.body.appendChild(host as never);
  const editor = createXlsxEditor({ fonts: FONTS, translate: (k) => k });
  editor.attach(host);
  expect((await editor.load(OLD)).status).toBe('ready');
  expect(editor.setEditText('7').ok).toBe(true);
  return editor;
}

type Entry = [string, ...unknown[]];

/** The status, the A1 text, the revision and whether an edit is open. */
const read = (e: XlsxEditorInstance) => {
  const s = e.snapshot();
  return [s.status, s.activeCell?.content ?? null, s.revision, s.editing] as const;
};

/**
 * A `change` listener that saves each change with no source, as the `DocumentChange.source`
 * documentation recommends, and logs what it reads.
 */
function saver(editor: XlsxEditorInstance, log: Entry[]) {
  const saved: Uint8Array[] = [];
  editor.on('change', (change) => {
    log.push(['change', change, ...read(editor)]);
    if (change.source) return;
    const bytes = editor.save();
    if (bytes) saved.push(bytes);
  });
  return saved;
}

/** A1 of `bytes`, opened in a new editor. */
async function cellA1(bytes: Uint8Array): Promise<string | null> {
  const editor = createXlsxEditor({ fonts: FONTS, translate: (k) => k });
  const s = await editor.load(bytes);
  editor.destroy();
  expect(s.status).toBe('ready');
  return s.activeCell?.content ?? null;
}

const ACTIONS: Record<string, (e: XlsxEditorInstance) => void> = {
  destroy: (e) => e.destroy(),
  commit: (e) => void e.commitEdit(),
  dismiss: (e) => e.dismissRefusal(),
  none: () => {},
};

describe('a failed pick: the restored state is the baseline of each listener', () => {
  for (const [name, act] of Object.entries(ACTIONS)) {
    test(`a rejection listener that does "${name}" before a saving change listener`, async () => {
      const editor = await editing();
      const log: Entry[] = [];
      editor.on('rejection', (r) => {
        log.push(['rejection', r.code, ...read(editor)]);
        if (r.code === 'open-failed') act(editor);
      });
      const saved = saver(editor, log);
      editor.on('openFailure', (f) => log.push(['openFailure', f.code]));
      const answer = await openPickedWorkbook(editor, BAD);
      const rejection: Entry = ['rejection', 'open-failed', 'ready', '1', 0, true];
      if (name === 'destroy' || name === 'commit') {
        // The commit is an edit of the same workbook: a change with no source, which saves 7.
        expect(log).toEqual([rejection, ['change', { revision: 1 }, 'ready', '7', 1, false]]);
        expect(saved).toHaveLength(1);
        expect(await cellA1(saved[0]!)).toBe('7');
      } else {
        // No content change: a dismissed refusal or no action fires no change.
        expect(log).toEqual([rejection]);
        expect(saved).toHaveLength(0);
      }
      // The pick answers with the state after its listeners.
      expect(answer).toBe(editor.snapshot());
      if (name === 'destroy') expect(answer).toEqual(emptySnapshotOf('edit'));
      if (name === 'commit') expect(read(editor)).toEqual(['ready', '7', 1, false]);
      if (name === 'dismiss') {
        expect(read(editor)).toEqual(['ready', '1', 0, true]);
        expect(answer.refusal).toBeNull();
      }
      if (name === 'none') expect(answer.refusal?.code).toBe('open-failed');
      editor.destroy();
    });
  }

  test('a change listener before the acting listener hears the commit in the next round', async () => {
    const editor = await editing();
    const log: Entry[] = [];
    const saved = saver(editor, log);
    editor.on('rejection', (r) => {
      log.push(['rejection', r.code, ...read(editor)]);
      editor.commitEdit();
    });
    await openPickedWorkbook(editor, BAD);
    expect(log).toEqual([
      ['rejection', 'open-failed', 'ready', '1', 0, true],
      ['change', { revision: 1 }, 'ready', '7', 1, false],
    ]);
    expect(await cellA1(saved[0]!)).toBe('7');
    editor.destroy();
  });

  test('a later rejection listener hears open-failed after an earlier one dismissed it', async () => {
    const editor = await editing();
    const heard: [string, string | null][] = [];
    editor.on('rejection', () => editor.dismissRefusal());
    editor.on('rejection', (r, s) => heard.push([r.code, s.refusal?.code ?? null]));
    const selections: number[] = [];
    editor.on('selectionChange', (s) => selections.push(s.activeSheet));
    await openPickedWorkbook(editor, BAD);
    // The refusal and the snapshot that shows it, once.
    expect(heard).toEqual([['open-failed', 'open-failed']]);
    // The kept workbook keeps its selection through the pick: no selection change.
    expect(selections).toEqual([]);
    expect(editor.snapshot().refusal).toBeNull();
    editor.destroy();
  });

  test('a listener that throws after its commit stops no later listener', async () => {
    const host = globalThis as { reportError?: (e: unknown) => void };
    const before = host.reportError;
    const reported: unknown[] = [];
    host.reportError = (e) => reported.push(e);
    try {
      const editor = await editing();
      const log: Entry[] = [];
      editor.on('rejection', () => {
        editor.commitEdit();
        throw new Error('host listener');
      });
      const saved = saver(editor, log);
      const answer = await openPickedWorkbook(editor, BAD);
      expect(log).toEqual([['change', { revision: 1 }, 'ready', '7', 1, false]]);
      expect(await cellA1(saved[0]!)).toBe('7');
      expect(reported).toHaveLength(1);
      expect(answer).toBe(editor.snapshot());
      editor.destroy();
    } finally {
      host.reportError = before;
    }
  });

  test('a listener that subscribes during the round takes the state at its call', async () => {
    const editor = await editing();
    const late: Entry[] = [];
    editor.on('rejection', () => {
      editor.commitEdit();
      editor.on('change', (change) => late.push(['change', change, ...read(editor)]));
    });
    await openPickedWorkbook(editor, BAD);
    // Its baseline is the state after the commit: it hears nothing of the restore or the commit.
    expect(late).toEqual([]);
    expect(editor.setEditText('8').ok).toBe(true);
    editor.commitEdit();
    expect(late).toEqual([['change', { revision: 2 }, 'ready', '8', 2, false]]);
    editor.destroy();
  });

  test('a second failed pick gives a new baseline, once', async () => {
    const editor = await editing();
    const log: Entry[] = [];
    let commits = 0;
    editor.on('rejection', (r) => {
      log.push(['rejection', r.code]);
      if (commits++ === 0) editor.commitEdit();
    });
    const saved = saver(editor, log);
    await openPickedWorkbook(editor, BAD);
    expect(editor.setEditText('9').ok).toBe(true);
    await openPickedWorkbook(editor, BAD);
    expect(log).toEqual([
      ['rejection', 'open-failed'],
      ['change', { revision: 1 }, 'ready', '7', 1, false],
      ['rejection', 'open-failed'],
    ]);
    expect(saved).toHaveLength(1);
    // The second open edit stays open (its text is not yet a stored value).
    expect(read(editor)).toEqual(['ready', '7', 1, true]);
    expect(editor.snapshot().refusal?.code).toBe('open-failed');
    editor.destroy();
  });
});

describe('the change of an open settles before an edit by a listener', () => {
  const next = buildXlsx({ sheets: [{ name: 'Next', rows: row(1, [c('A1', 2)]) }] });
  for (const via of ['load', 'pick'] as const)
    for (const earlier of [true, false]) {
      test(`${via} unsubscribe during load, edit by ${earlier ? 'earlier' : 'same'} listener`, async () => {
        const editor = await editing();
        editor.cancelEdit();
        if (earlier)
          editor.on('change', (c) => {
            if (c.source === 'load') editor.enterValue('7');
          });
        const heard: unknown[] = [];
        const off = editor.on('change', (c) => {
          heard.push(c);
          if (c.source !== 'load') return;
          off();
          if (!earlier) editor.enterValue('7');
        });
        const log: Entry[] = [];
        const saved = saver(editor, log);
        if (via === 'load') await editor.load(next);
        else await openPickedWorkbook(editor, next);
        expect(heard).toEqual([{ source: 'load', revision: 0 }]);
        expect(log.map((entry) => entry[1])).toEqual([
          { source: 'load', revision: 0 },
          { revision: 1 },
        ]);
        expect(saved).toHaveLength(1);
        expect(await cellA1(saved[0]!)).toBe('7');
        editor.destroy();
      });
    }

  for (const via of ['load', 'pick'] as const)
    for (const on of ['change', 'subscribe'] as const)
      for (const action of ['commit', 'destroy', 'none'] as const) {
        test([via, on, action].join(' '), async () => {
          const editor = await editing();
          editor.cancelEdit();
          let called = false;
          const edit = () => {
            if (
              called ||
              editor.snapshot().status !== 'ready' ||
              editor.snapshot().sheets[0]?.name !== 'Next'
            )
              return;
            called = true;
            if (action === 'none') return;
            editor.setEditText('7');
            if (action === 'commit') editor.commitEdit();
            else editor.destroy();
          };
          if (on === 'change') editor.on('change', edit);
          else editor.subscribe(edit);
          const log: Entry[] = [];
          const saved = saver(editor, log);
          if (via === 'load') await editor.load(next);
          else await openPickedWorkbook(editor, next);
          expect(called).toBe(true);
          expect(log.map((entry) => entry[1])).toEqual(
            action === 'none'
              ? [{ source: 'load', revision: 0 }]
              : [{ source: 'load', revision: 0 }, { revision: 1 }]
          );
          // The load event still identifies revision 0. The earlier listener can already
          // have committed revision 1 by the time the save listener reads the editor.
          expect(log[0]![4]).toBe(action === 'none' ? 0 : 1);
          expect(saved).toHaveLength(action === 'none' ? 0 : 1);
          if (action !== 'none') expect(await cellA1(saved[0]!)).toBe('7');
          editor.destroy();
        });
      }
});
