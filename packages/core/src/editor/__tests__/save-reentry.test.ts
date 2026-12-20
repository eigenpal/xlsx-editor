// A command that commits an open cell edit first, such as a save: the listeners of the editor
// hear the commit only after the whole command returns (`command-boundary.ts`). A listener can
// then close, replace or destroy the workbook, edit another cell, or open a new draft, but the
// command already acted on the state that it read, and it never throws. A save writes the
// committed workbook, and a new draft of a listener waits for the next save. The commit of Enter
// and the unmount of the surface act in the same way. Every other command that commits the open
// edit first runs to its end on the cells that it read; a listener's draft then opens on the
// cell that shows. An undo or a redo is heard once, after its sheet and selection show, so a
// listener never edits on the sheet that the step then leaves.

import { afterEach, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { Window } from 'happy-dom';
import { strFromU8, unzipSync } from 'fflate';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { createXlsxEditor, runToolbarCommand, type XlsxEditorInstance } from '../index.ts';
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

const file = (n: number) => buildXlsx({ sheets: [{ name: `S${n}`, rows: row(1, [c('A1', n)]) }] });

let editors: XlsxEditorInstance[] = [];
afterEach(() => {
  for (const e of editors) e.destroy();
  editors = [];
});

/** The values of the first worksheet of `bytes`, by cell reference. */
function values(bytes: Uint8Array): Record<string, string> {
  const parts = unzipSync(bytes);
  const name = Object.keys(parts).find((p) => /^xl\/worksheets\/[^/]+\.xml$/.test(p))!;
  const found: Record<string, string> = {};
  for (const m of strFromU8(parts[name]!).matchAll(/<c r="([A-Z]+\d+)"[^>]*>.*?<v>([^<]*)<\/v>/g))
    found[m[1]!] = m[2]!;
  return found;
}

const ACTIONS = ['close', 'replace', 'destroy', 'edit', 'draft'] as const;
type Action = (typeof ACTIONS)[number];

/** An attached editor of `bytes` (A1 = 1), with an open cell edit of A1 with the text 41. */
async function drafted(bytes = file(1)): Promise<XlsxEditorInstance> {
  const win = new Window();
  const host = win.document.createElement('div') as unknown as HTMLElement;
  win.document.body.appendChild(host as never);
  const editor = createXlsxEditor({ fonts: FONTS, translate: (k) => k });
  editors.push(editor);
  editor.attach(host);
  await editor.load(bytes);
  expect(editor.setEditText('41').ok).toBe(true);
  return editor;
}

/**
 * Act once, when a listener first hears the commit (revision 1). Keep what the listener saw
 * then, and every refusal code that a listener sees from then on.
 */
function onCommit(editor: XlsxEditorInstance, action: Action) {
  const seen = { codes: [] as string[], editing: null as boolean | null, draft: '' as unknown };
  const later: { load?: Promise<unknown> } = {};
  let done = false;
  editor.subscribe(() => {
    const code = editor.snapshot().refusal?.code;
    if (done && code) seen.codes.push(code);
    if (done || editor.snapshot().revision !== 1) return;
    done = true;
    ({ editing: seen.editing, editText: seen.draft } = editor.snapshot());
    if (action === 'close') editor.close();
    else if (action === 'destroy') editor.destroy();
    else if (action === 'replace') later.load = editor.load(file(3));
    else if (action === 'edit') expect(editor.enterValue('7', { row: 0, col: 1 }).ok).toBe(true);
    else expect(editor.setEditText('99')).toEqual({ ok: true });
  });
  return { seen, later };
}

/** The end state after the save: a new draft stays open, and the next save writes it. */
function expectAfter(
  editor: XlsxEditorInstance,
  action: Action,
  seen: ReturnType<typeof onCommit>['seen']
) {
  expect(seen).toMatchObject({ editing: false, draft: null });
  expect(seen.codes).toEqual([]);
  expect(editor.snapshot().refusal).toBeNull();
  if (action !== 'draft') return;
  expect(editor.snapshot()).toMatchObject({ editing: true, editText: '99' });
  expect(values(editor.save()!)).toEqual({ A1: '99' });
}

describe('a listener of the commit of a save', () => {
  for (const action of ACTIONS) {
    test(`save writes the committed workbook before a ${action}`, async () => {
      const editor = await drafted();
      const { seen, later } = onCommit(editor, action);
      const bytes = editor.save();
      expect(bytes).not.toBeNull();
      // The listener hears the commit after the save: its edit of B1 is for the next save.
      expect(values(bytes!)).toEqual({ A1: '41' });
      await later.load;
      expectAfter(editor, action, seen);
      if (action === 'edit') expect(values(editor.save()!)).toEqual({ A1: '41', B1: '7' });
    });

    test(`saveInTasks writes the committed workbook before a ${action}`, async () => {
      const editor = await drafted();
      const { seen, later } = onCommit(editor, action);
      const saved = await editor.saveInTasks();
      expect(saved).not.toBeNull();
      expect(saved!.stillOpen).toBe(action === 'edit' || action === 'draft');
      // The save reads the workbook when it starts; the listener's edit of B1 comes after.
      expect(values(saved!.bytes)).toEqual({ A1: '41' });
      await later.load;
      expectAfter(editor, action, seen);
      if (action === 'replace') expect(editor.snapshot().sheets.map((s) => s.name)).toEqual(['S3']);
      if (action === 'close') expect(editor.snapshot().status).toBe('empty');
    });
  }
});

type Saved = Awaited<ReturnType<XlsxEditorInstance['saveInTasks']>>;

describe('a save of the revision of a finished save', () => {
  for (const action of ['close', 'replace', 'destroy'] as const)
    for (const route of ['saveInTasks', 'toolbar'] as const)
      test(`${route}: a ${action} that a listener makes at the end of the edit is not open`, async () => {
        const editor = await drafted();
        const first = await editor.saveInTasks();
        expect(first).toMatchObject({ revision: 1, stillOpen: true });
        // An edit with no change: the save ends it, and the revision stays, so the save takes
        // the bytes of the finished save.
        expect(editor.beginEdit().ok).toBe(true);
        let later: Promise<unknown> | undefined;
        let done = false;
        editor.subscribe(() => {
          if (done || editor.snapshot().editing) return;
          done = true;
          if (action === 'close') editor.close();
          else if (action === 'destroy') editor.destroy();
          else later = editor.load(file(3));
        });
        let saved: Saved = null;
        if (route === 'saveInTasks') saved = await editor.saveInTasks();
        else {
          const delivered = new Promise<Saved>((resolve) => {
            const save = (_bytes: Uint8Array, result: Saved) => resolve(result);
            expect(runToolbarCommand(editor, 'file.save', undefined, { save }).ok).toBe(true);
          });
          saved = await delivered;
        }
        expect(done).toBe(true);
        // The bytes and the revision are those of the call; the workbook went after it.
        expect(saved).toMatchObject({ revision: 1, stillOpen: false });
        expect(values(saved!.bytes)).toEqual({ A1: '41' });
        await later;
      });

  test('with no listener that ends the workbook, it is still open', async () => {
    const editor = await drafted();
    expect(await editor.saveInTasks()).toMatchObject({ revision: 1, stillOpen: true });
    expect(editor.beginEdit().ok).toBe(true);
    const saved = await editor.saveInTasks();
    expect(saved).toMatchObject({ revision: 1, stillOpen: true });
    expect(values(saved!.bytes)).toEqual({ A1: '41' });
  });
});

describe('a listener of the write of an open edit', () => {
  test('a listener hears Enter after the move, and drafts on the next cell', async () => {
    const editor = await drafted();
    const { seen } = onCommit(editor, 'draft');
    expect(editor.commitEdit('down')).toEqual({ ok: true });
    expect(editor.snapshot()).toMatchObject({ editing: true, editText: '99' });
    expect(editor.snapshot().activeCell?.ref).toBe('A2');
    expect(seen).toMatchObject({ editing: false, draft: null, codes: [] });
    expect(values(editor.save()!)).toEqual({ A1: '41', A2: '99' });
  });

  test('a listener hears the unmount after it: a draft with no surface is refused', async () => {
    const editor = await drafted();
    const heard: unknown[] = [];
    editor.subscribe(() => {
      if (heard.length > 0) return;
      heard.push(editor.snapshot().editing, editor.setEditText('99'));
    });
    editor.detach();
    expect(heard).toEqual([false, { ok: false, refusal: expect.objectContaining({}) }]);
    expect(editor.snapshot()).toMatchObject({ editing: false, refusal: { code: 'not-editable' } });
    expect(values(editor.save()!)).toEqual({ A1: '41' });
  });

  test('a refused commit keeps its edit open with its text', async () => {
    const editor = await drafted();
    expect(editor.setEditText('=1+')).toEqual({ ok: true });
    const seen: (boolean | null)[] = [];
    editor.subscribe(() => seen.push(editor.snapshot().editing));
    expect(editor.commitEdit().ok).toBe(false);
    expect(editor.snapshot()).toMatchObject({ editing: true, editText: '=1+' });
    expect(seen.at(-1)).toBe(true);
  });
});

describe('a command whose commit a listener answers', () => {
  const twoSheets = () =>
    buildXlsx({
      sheets: [
        { name: 'First', rows: row(1, [c('A1', 1)]) },
        { name: 'Second', rows: row(1, [c('A1', 22)]) },
      ],
    });

  /** The values of each worksheet part of `bytes`, by part name. */
  function sheets(bytes: Uint8Array): Record<string, Record<string, string>> {
    const parts = unzipSync(bytes);
    const found: Record<string, Record<string, string>> = {};
    for (const name of Object.keys(parts).filter((p) => /^xl\/worksheets\/[^/]+\.xml$/.test(p))) {
      const cells: Record<string, string> = {};
      const xml = strFromU8(parts[name]!);
      for (const m of xml.matchAll(/<c r="([A-Z]+\d+)"[^>]*>.*?<v>([^<]*)<\/v>/g))
        cells[m[1]!] = m[2]!;
      found[name.slice('xl/worksheets/'.length)] = cells;
    }
    return found;
  }

  /**
   * An editor of First (A1 = 1) and Second (A1 = 22), with a draft of 41 over First!A1. `act`
   * runs once, when a listener first hears the commit, with the snapshot that it heard.
   */
  async function twoDrafted(act: (editor: XlsxEditorInstance) => void) {
    const editor = await drafted(twoSheets());
    const heard: { revision: number; sheet: number; cell?: string; editing: boolean }[] = [];
    editor.subscribe(() => {
      const s = editor.snapshot();
      if (heard.length > 0 || s.revision < 1) return;
      heard.push({
        revision: s.revision,
        sheet: s.activeSheet,
        cell: s.activeCell?.ref,
        editing: s.editing,
      });
      act(editor);
    });
    return { editor, heard };
  }

  /** The content of `ref` on sheet `sheet` of `bytes`, opened in a new editor. */
  async function cellOf(bytes: Uint8Array, sheet: number, ref: string) {
    const again = createXlsxEditor({ fonts: FONTS });
    editors.push(again);
    await again.load(bytes);
    expect(again.setActiveSheet(sheet)).toBe(true);
    expect(again.selectReference(ref).ok).toBe(true);
    return again.snapshot().activeCell?.content;
  }

  const ok = (r: boolean | { readonly ok: boolean }) => (typeof r === 'boolean' ? r : r.ok);
  const COMMANDS: Record<string, (e: XlsxEditorInstance) => boolean | { readonly ok: boolean }> = {
    sheet: (e) => e.setActiveSheet(1),
    view: (e) => e.setMode('view'),
    select: (e) => e.select({ row: 1, col: 0 }),
    reference: (e) => e.selectReference('B2'),
    bold: (e) => e.toggleFormat('bold'),
    format: (e) => e.applyFormat({ italic: true }),
    clear: (e) => e.clearValues(),
    rows: (e) => e.insertRows(),
    width: (e) => e.setColumnWidth(0, 0, 20),
    headings: (e) => e.setShowHeadings(false),
    'add sheet': (e) => e.addSheet(),
    paste: (e) => e.paste({ text: '5' }),
    copy: (e) => e.copy(),
  };

  for (const [name, command] of Object.entries(COMMANDS)) {
    test(`${name}: runs to its end, and a listener then drafts on the shown cell`, async () => {
      const { editor, heard } = await twoDrafted((e) => void e.setEditText('99'));
      const before = editor.snapshot();
      expect(ok(command(editor))).toBe(true);
      const after = editor.snapshot();
      // The listener heard the settled command once: the edit had closed, and the sheet and the
      // cell were those that the command left.
      expect(heard).toEqual([
        {
          revision: after.revision,
          sheet: after.activeSheet,
          cell: after.activeCell?.ref,
          editing: false,
        },
      ]);
      if (name === 'view') {
        // In view mode the draft of the listener is refused, visibly.
        expect(after).toMatchObject({ editing: false, refusal: { code: 'view-mode' } });
        expect(sheets(editor.save()!)['sheet1.xml']).toEqual({ A1: '41' });
        return;
      }
      expect(after).toMatchObject({ editing: true, editText: '99', refusal: null });
      const saved = editor.save()!;
      const shown = after.activeCell!.ref;
      expect(await cellOf(saved, after.activeSheet, shown)).toBe('99');
      // The commit of 41 is in First, where the command left it: below a new row, or in A1
      // unless the listener's draft is there now (a clear or a paste changed A1 before it).
      if (name === 'rows') expect(await cellOf(saved, 0, 'A2')).toBe('41');
      else if (after.activeSheet !== 0 || shown !== 'A1')
        expect(await cellOf(saved, 0, 'A1')).toBe('41');
      expect(before.editText).toBe('41');
    });
  }

  const CHANGES: Record<string, (e: XlsxEditorInstance) => unknown> = {
    sheet: (e) => e.setActiveSheet(1),
    view: (e) => e.setMode('view'),
    rows: (e) => e.insertRows(),
  };
  for (const [name, change] of Object.entries(CHANGES)) {
    test(`a listener's ${name} change comes after the command that it heard`, async () => {
      const { editor, heard } = await twoDrafted((e) => change(e));
      expect(editor.toggleFormat('bold')).toEqual({ ok: true });
      expect(heard).toEqual([{ revision: 2, sheet: 0, cell: 'A1', editing: false }]);
      expect(editor.snapshot()).toMatchObject({
        editing: false,
        refusal: null,
        activeSheet: name === 'sheet' ? 1 : 0,
        mode: name === 'view' ? 'view' : 'edit',
        revision: name === 'rows' ? 3 : 2,
      });
    });
  }

  test('a close that a listener makes comes after the sheet switch that it heard', async () => {
    const { editor, heard } = await twoDrafted((e) => e.close());
    expect(editor.setActiveSheet(1)).toBe(true);
    expect(heard).toEqual([{ revision: 1, sheet: 1, cell: 'A1', editing: false }]);
    expect(editor.snapshot()).toMatchObject({ status: 'empty', editing: false, refusal: null });
  });

  for (const step of ['undo', 'redo'] as const) {
    test(`${step}: the listeners hear the step after its sheet and selection show`, async () => {
      const editor = await drafted(twoSheets());
      editor.cancelEdit();
      expect(editor.enterValue('41').ok).toBe(true);
      if (step === 'redo') expect(editor.undo().ok).toBe(true);
      expect(editor.setActiveSheet(1)).toBe(true);
      const revision = editor.snapshot().revision + 1;
      const heard: { revision: number; sheet: number; cell?: string }[] = [];
      let replied: unknown = null;
      let asked = false;
      editor.subscribe(() => {
        const s = editor.snapshot();
        heard.push({ revision: s.revision, sheet: s.activeSheet, cell: s.activeCell?.content });
        if (s.revision !== revision || asked) return;
        asked = true;
        replied = editor.setEditText('99');
      });
      expect(editor[step]().ok).toBe(true);
      // No listener hears the new revision with the sheet that showed before the step.
      expect(heard.filter((h) => h.revision === revision && h.sheet !== 0)).toEqual([]);
      expect(heard[0]).toEqual({ revision, sheet: 0, cell: step === 'undo' ? '1' : '41' });
      expect(replied).toEqual({ ok: true });
      expect(editor.snapshot()).toMatchObject({
        activeSheet: 0,
        editing: true,
        editText: '99',
        refusal: null,
      });
      const saved = sheets(editor.save()!);
      expect(saved['sheet1.xml']).toEqual({ A1: '99' });
      expect(saved['sheet2.xml']).toEqual({ A1: '22' });
    });
  }

  test('an undo clears an earlier refusal in its one publish', async () => {
    const editor = await drafted(twoSheets());
    editor.cancelEdit();
    expect(editor.enterValue('41').ok).toBe(true);
    expect(editor.setColumnWidth(0, 0, -1).ok).toBe(false);
    expect(editor.snapshot().refusal?.code).toBe('bad-size');
    const heard: unknown[] = [];
    editor.subscribe(() => heard.push(editor.snapshot().refusal));
    expect(editor.undo().ok).toBe(true);
    expect(heard).toEqual([null]);
  });
});
