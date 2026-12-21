// The file session of an editor (change `workbook-everyday-editing`, tasks 1.1 and 1.2): a
// refused file keeps the open workbook and its edits; a blank workbook and a workbook from a
// template open as new, unsaved documents; a save conflict keeps every edit; autosave never
// commits an open cell edit; a recovery copy opens only by an explicit call; and an open by
// another caller ends the save session of the old workbook.

import { afterEach, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { Window } from 'happy-dom';
import { strFromU8, unzipSync } from 'fflate';
import {
  createWorkbookFileSession,
  createXlsxEditor,
  memoryRecoveryStore,
  type DestinationWrite,
  type RecoveryStore,
  type RecoveryCopy,
  type WorkbookDestination,
  type XlsxEditorInstance,
} from '../index.ts';
import type { FontSource } from '../../layout/index.ts';
import { flushEditor } from './flush-editor.ts';
import { blankWorkbook } from '../../store/index.ts';
import {
  compoundFile,
  plainWorkbook,
  protectedTemplate,
  signedPackage,
} from '../../store/__tests__/file-variants.ts';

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

let editors: XlsxEditorInstance[] = [];
afterEach(() => {
  for (const e of editors) e.destroy();
  editors = [];
});

function mount(): XlsxEditorInstance {
  const doc = new Window().document as unknown as Document;
  const host = doc.createElement('div');
  doc.body.appendChild(host);
  const editor = createXlsxEditor({ fonts: FONTS });
  editors.push(editor);
  editor.attach(host);
  return editor;
}

interface MemoryDestination {
  bytes: Uint8Array | null;
  writes: number;
  fail: boolean;
  external(bytes: Uint8Array): void;
  readonly destination: WorkbookDestination;
}

function memoryDestination(initial: Uint8Array | null): MemoryDestination {
  let version = initial ? 1 : 0;
  const d: MemoryDestination = {
    bytes: initial,
    writes: 0,
    fail: false,
    external(bytes: Uint8Array) {
      d.bytes = bytes;
      version += 1;
    },
    destination: {
      version: async () => (d.bytes ? `v${version}` : null),
      write: async (bytes: Uint8Array, expected: string | null): Promise<DestinationWrite> => {
        if ((d.bytes ? `v${version}` : null) !== expected) return { ok: false, reason: 'conflict' };
        if (d.fail) return { ok: false, reason: 'failed' };
        d.writes += 1;
        d.bytes = bytes.slice();
        version += 1;
        return { ok: true, version: `v${version}` };
      },
    },
  };
  return d;
}

const sheetXml = (bytes: Uint8Array) => strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']!);

describe('open', () => {
  test('a refused file keeps the open workbook, its edits, and its save session', async () => {
    const editor = mount();
    const session = createWorkbookFileSession(editor);
    const original = plainWorkbook();
    const dest = memoryDestination(original);
    const opened = await session.open(original, { destination: dest.destination, version: 'v1' });
    expect(opened.ok && opened.inventory.variant).toBe('workbook');
    flushEditor(editor);
    expect(editor.enterValue('77').ok).toBe(true);
    const revision = editor.snapshot().revision;
    for (const bytes of [compoundFile(512), compoundFile(), new TextEncoder().encode('a,b\n')]) {
      const r = await session.open(bytes);
      expect(r.ok).toBe(false);
    }
    expect((await session.open(compoundFile(512))).ok === false).toBe(true);
    expect(editor.snapshot().revision).toBe(revision);
    expect(editor.snapshot().canUndo).toBe(true);
    // The refused opens left the save session of the open workbook in place.
    expect((await session.save()).ok).toBe(true);
    expect(sheetXml(dest.bytes!)).toContain('<v>77</v>');
  });

  test('gives the refusal code of each damaged or unsupported file', async () => {
    const editor = mount();
    const session = createWorkbookFileSession(editor);
    const codes = [];
    for (const bytes of [compoundFile(64), compoundFile(), plainWorkbook().subarray(0, 300)]) {
      const r = await session.open(bytes);
      codes.push(r.ok ? 'ok' : r.code);
    }
    expect(codes).toEqual(['encrypted-package', 'compound-file', 'damaged-package']);
  });

  test('a signed package opens and refuses a save over its source', async () => {
    const editor = mount();
    const session = createWorkbookFileSession(editor);
    const signed = signedPackage();
    const dest = memoryDestination(signed);
    const opened = await session.open(signed, { destination: dest.destination, version: 'v1' });
    expect(opened.ok && opened.inventory.saveRefusal).toBe('signed-package');
    expect(await session.save()).toEqual({ ok: false, code: 'signed-package' });
    expect(dest.bytes).toBe(signed);
  });
});

describe('new workbooks', () => {
  test('a blank workbook opens unsaved, with the catalog name of a new sheet', async () => {
    const editor = mount();
    const session = createWorkbookFileSession(editor);
    const dest = memoryDestination(null);
    const r = await session.openBlank({ destination: dest.destination });
    expect(r.ok).toBe(true);
    flushEditor(editor);
    expect(editor.snapshot().sheets.map((s) => s.name)).toEqual(['Sheet1']);
    expect(session.state().save?.savedRevision).toBeNull();
    expect(editor.enterValue('5').ok).toBe(true);
    expect((await session.save()).ok).toBe(true);
    expect(sheetXml(dest.bytes!)).toContain('<v>5</v>');
    // The destination held no bytes, so the first write expected none.
    expect(dest.writes).toBe(1);
  });

  test('a workbook from a template is a workbook with the inputs reset', async () => {
    const editor = mount();
    const session = createWorkbookFileSession(editor);
    const template = protectedTemplate();
    const before = template.slice();
    const r = await session.openFromTemplate(template, [{ sheet: 'Form', ref: 'B2:B3' }]);
    expect(r.ok && r.inventory.variant).toBe('workbook');
    expect(editor.snapshot().workbookKind).toBe('workbook');
    expect(template).toEqual(before);
    const refused = await session.openFromTemplate(template, [{ sheet: 'Form', ref: 'B4' }]);
    expect(refused.ok === false && refused.code).toBe('locked');
  });
});

describe('save conflicts and recovery', () => {
  test('a conflict keeps the edits and the old destination bytes', async () => {
    const editor = mount();
    const recovery = memoryRecoveryStore();
    const session = createWorkbookFileSession(editor, {
      id: 'tab',
      recovery: { store: recovery, maxCopies: 3, maxBytes: 10_000_000 },
    });
    const original = plainWorkbook();
    const dest = memoryDestination(original);
    await session.open(original, { destination: dest.destination, version: 'v1' });
    flushEditor(editor);
    editor.enterValue('31');
    const theirs = plainWorkbook({ activeTab: 1 });
    dest.external(theirs);
    const r = await session.save();
    expect(r.ok === false && r.code).toBe('save-conflict');
    expect(dest.bytes).toBe(theirs);
    expect(editor.snapshot().canUndo).toBe(true);
    expect(session.state().save?.conflict).toBe(true);
    // The recovery copy does not open by itself: the open workbook stays.
    const [copy] = await session.recoveries();
    expect(copy?.reason).toBe('conflict');
    expect(editor.snapshot().revision).toBeGreaterThan(0);
    // An explicit restore opens it as an unsaved document.
    const restored = await session.restoreRecovery(copy!);
    expect(restored.ok).toBe(true);
    expect(session.state().save?.savedRevision).toBeNull();
    expect((await session.restoreRecovery(selectedCopy('missing'))).ok === false).toBe(true);
  });

  test('autosave never commits an open cell edit', async () => {
    const editor = mount();
    const recovery = memoryRecoveryStore();
    let pending: (() => void) | null = null;
    const session = createWorkbookFileSession(editor, {
      id: 'tab',
      recovery: { store: recovery, maxCopies: 3, maxBytes: 10_000_000 },
      autosave: {
        mode: 'recovery',
        delayMs: 1000,
        schedule: (run) => {
          pending = run;
          return () => (pending = null);
        },
      },
    });
    await session.open(plainWorkbook());
    flushEditor(editor);
    expect(editor.enterValue('1').ok).toBe(true);
    expect(editor.beginEdit('2').ok).toBe(true);
    (pending as (() => void) | null)?.();
    await new Promise((r) => setTimeout(r, 0));
    expect(editor.snapshot().editing).toBe(true);
    expect(await recovery.list()).toEqual([]);
    expect(editor.commitEdit().ok).toBe(true);
    // A shown refusal stays: an automatic copy changes nothing that the user sees.
    expect(editor.redo().ok).toBe(false);
    const shown = editor.snapshot().refusal;
    expect(shown?.code).toBe('nothing-to-redo');
    (pending as (() => void) | null)?.();
    for (let i = 0; i < 5 && (await recovery.list()).length === 0; i += 1)
      await new Promise((r) => setTimeout(r, 5));
    expect((await recovery.list()).map((c) => c.revision)).toEqual([editor.snapshot().revision]);
    expect(editor.snapshot().refusal).toBe(shown);
  });

  test('an open by another caller ends the save session of the old workbook', async () => {
    const editor = mount();
    const session = createWorkbookFileSession(editor);
    const original = plainWorkbook();
    const dest = memoryDestination(original);
    await session.open(original, { destination: dest.destination, version: 'v1' });
    await editor.load(plainWorkbook({ activeTab: 1 }));
    expect(session.state().detached).toBe(true);
    expect(await session.save()).toEqual({ ok: false, code: 'session-closed' });
    expect(dest.writes).toBe(0);
    session.close();
    expect((await session.openBlank()).ok === false).toBe(true);
  });
});

/** A session over an opened plain workbook with its own destination at version v1. */
async function openedSession(options: Parameters<typeof createWorkbookFileSession>[1] = {}) {
  const editor = mount();
  const session = createWorkbookFileSession(editor, options);
  const original = plainWorkbook();
  const dest = memoryDestination(original);
  const opened = await session.open(original, { destination: dest.destination, version: 'v1' });
  if (!opened.ok) throw new Error(opened.code);
  flushEditor(editor);
  return { editor, session, original, dest };
}

const turn = () => new Promise((r) => setTimeout(r, 0));

describe('the binding of a save to its document', () => {
  test('a save from the change event of a new load never writes the old destination', async () => {
    const { editor, session, original, dest } = await openedSession();
    const during: Promise<unknown>[] = [];
    const off = editor.on('change', (change) => {
      if (change.source === 'load')
        during.push(session.save(), session.saveCopy(memoryDestination(null).destination));
    });
    const opened = await session.openBlank({ sheetName: 'Another' });
    off();
    expect(opened.ok).toBe(true);
    expect(await Promise.all(during)).toEqual([
      { ok: false, code: 'file-opening' },
      { ok: false, code: 'file-opening' },
    ]);
    expect(dest.writes).toBe(0);
    expect(dest.bytes).toBe(original);
    // The blank workbook has no destination of its own.
    expect(await session.save()).toEqual({ ok: false, code: 'no-destination' });
    expect(dest.writes).toBe(0);
  });

  test('a load by another caller ends the binding before its change listeners save', async () => {
    const { editor, session, dest } = await openedSession();
    const during: Promise<unknown>[] = [];
    const off = editor.on('change', (change) => {
      if (change.source === 'load') during.push(session.save());
    });
    await editor.load(plainWorkbook({ activeTab: 1 }));
    off();
    const [result] = (await Promise.all(during)) as { ok: boolean; code: string }[];
    expect(result?.ok).toBe(false);
    expect(['document-changed', 'session-closed']).toContain(result!.code);
    expect(dest.writes).toBe(0);
    expect(session.state().detached).toBe(true);
  });

  test('a load by another caller during an open supersedes it and binds nothing', async () => {
    const { editor, session, dest } = await openedSession();
    const mine = memoryDestination(null);
    const opening = session.openBlank({ sheetName: 'Mine', destination: mine.destination });
    const other = editor.load(plainWorkbook({ activeTab: 1 }));
    const result = await opening;
    await other;
    expect(result.ok).toBe(false);
    expect(await session.save()).toEqual({ ok: false, code: 'session-closed' });
    expect(dest.writes + mine.writes).toBe(0);
  });

  test('of two opens of the session, only the later one binds', async () => {
    const { session, dest } = await openedSession();
    const first = memoryDestination(null);
    const second = memoryDestination(null);
    const a = session.openBlank({ sheetName: 'First', destination: first.destination });
    const b = session.openBlank({ sheetName: 'Second', destination: second.destination });
    expect(await a).toEqual({ ok: false, code: 'open-superseded' });
    expect((await b).ok).toBe(true);
    expect((await session.save()).ok).toBe(true);
    expect([dest.writes, first.writes, second.writes]).toEqual([0, 0, 1]);
    expect(strFromU8(unzipSync(second.bytes!)['xl/workbook.xml']!)).toContain('name="Second"');
  });

  test('a failed open keeps the binding of the workbook that stays open', async () => {
    const { editor, session, dest } = await openedSession();
    expect(editor.enterValue('12').ok).toBe(true);
    // A damaged package reaches the editor, which keeps the open workbook.
    const damaged = plainWorkbook().slice();
    damaged.fill(0, 40, 400);
    const r = await session.open(damaged);
    expect(r.ok).toBe(false);
    expect(session.state().detached).toBe(false);
    expect((await session.save()).ok).toBe(true);
    expect(sheetXml(dest.bytes!)).toContain('<v>12</v>');
  });

  test('close during an open binds nothing', async () => {
    const { session, dest } = await openedSession();
    const opening = session.openBlank({ sheetName: 'Another' });
    session.close();
    expect(await opening).toEqual({ ok: false, code: 'session-closed' });
    expect(session.state().save).toBeNull();
    expect(await session.save()).toEqual({ ok: false, code: 'session-closed' });
    expect(dest.writes).toBe(0);
  });

  test('a workbook from a template never saves over the template', async () => {
    const editor = mount();
    const session = createWorkbookFileSession(editor);
    const template = protectedTemplate();
    const source = memoryDestination(template);
    // A host that gives the template's own destination, even with its version, gets a conflict.
    const target = { destination: source.destination, version: 'v1' } as {
      destination: WorkbookDestination;
    };
    expect(
      (await session.openFromTemplate(template, [{ sheet: 'Form', ref: 'B2' }], target)).ok
    ).toBe(true);
    expect(await session.save()).toEqual({ ok: false, code: 'save-conflict', version: 'v1' });
    expect(await session.save({ overwrite: 'v1' })).toEqual({
      ok: false,
      code: 'overwrite-refused',
    });
    expect(source.writes).toBe(0);
    expect(source.bytes).toBe(template);
  });

  test.each([['conflict'], ['failure']])(
    'a save with an open draft (%s) is refused and keeps the draft and the history',
    async (fault) => {
      const { editor, session, dest } = await openedSession();
      expect(editor.enterValue('77').ok).toBe(true);
      expect(editor.beginEdit('8123').ok).toBe(true);
      if (fault === 'conflict') dest.external(plainWorkbook({ activeTab: 1 }));
      else dest.fail = true;
      const before = editor.snapshot();
      expect(await session.save()).toEqual({ ok: false, code: 'edit-open' });
      const after = editor.snapshot();
      expect([after.editing, after.editText, after.revision]).toEqual([
        true,
        '8123',
        before.revision,
      ]);
      expect(dest.writes).toBe(0);
      // After the commit, the failed save keeps the committed edits.
      expect(editor.commitEdit().ok).toBe(true);
      const committed = editor.snapshot().revision;
      const r = await session.save();
      expect(r.ok === false && r.code).toBe(fault === 'conflict' ? 'save-conflict' : 'save-failed');
      expect(editor.snapshot().revision).toBe(committed);
      expect(editor.snapshot().canUndo).toBe(true);
    }
  );

  test('autosave to the destination waits during an open and never writes the old file', async () => {
    let pending: (() => void) | null = null;
    const { editor, session, dest } = await openedSession({
      recovery: { store: memoryRecoveryStore(), maxCopies: 3, maxBytes: 10_000_000 },
      autosave: {
        mode: 'destination',
        delayMs: 100,
        schedule: (run) => {
          pending = run;
          return () => (pending = null);
        },
      },
    });
    expect(editor.enterValue('5').ok).toBe(true);
    const tick = pending as (() => void) | null;
    expect(tick).not.toBeNull();
    const opening = session.openBlank({ sheetName: 'Another' });
    tick?.();
    await turn();
    expect((await opening).ok).toBe(true);
    await turn();
    expect(dest.writes).toBe(0);
  });
});

const selectedCopy = (id: string, sequence = 1): RecoveryCopy => ({
  id,
  sequence,
  session: 'old',
  revision: 1,
  bytes: 1,
  reason: 'autosave',
});

/** A recovery store whose reads wait until the test releases the id. */
function gatedRecovery() {
  const inner = memoryRecoveryStore();
  const gates = new Map<string, { readonly wait: Promise<void>; readonly open: () => void }>();
  const gate = (id: string) => {
    let g = gates.get(id);
    if (!g) {
      let open: () => void = () => {};
      const wait = new Promise<void>((r) => (open = r));
      g = { wait, open };
      gates.set(id, g);
    }
    return g;
  };
  const store: RecoveryStore = {
    put: (copy, bytes) => inner.put(copy, bytes),
    list: () => inner.list(),
    remove: (copyId) => inner.remove(copyId),
    get: async (copyId) => {
      const bytes = await inner.get(copyId);
      await gate(copyId.id).wait;
      return bytes;
    },
  };
  let seeded = 0;
  return {
    store,
    release: (copyId: string) => gate(copyId).open(),
    /** Keep a blank workbook with one sheet named `sheet` as the copy `copyId`. */
    async add(copyId: string, sheet: string) {
      const made = blankWorkbook(sheet);
      if (!made.ok) throw new Error(made.code);
      const meta = { session: 'old', revision: 1, reason: 'autosave' } as const;
      seeded += 1;
      const copy = { id: copyId, sequence: seeded, bytes: made.bytes.length, ...meta };
      await inner.put(copy, made.bytes);
    },
  };
}

describe('a restore that reads its copy slowly', () => {
  async function restoring() {
    const gated = gatedRecovery();
    await gated.add('A', 'CopyA');
    await gated.add('B', 'CopyB');
    const s = await openedSession({
      recovery: { store: gated.store, maxCopies: 5, maxBytes: 10_000_000 },
    });
    return { ...s, gated };
  }
  const sheets = (editor: XlsxEditorInstance) => editor.snapshot().sheets.map((x) => x.name);
  const kept = (editor: XlsxEditorInstance) => {
    const s = editor.snapshot();
    return [sheets(editor), s.revision, s.canUndo, s.editing, s.editText];
  };

  test('loses to a later open, which keeps its edits, its cell edit, and its history', async () => {
    const { editor, session, dest, gated } = await restoring();
    const restore = session.restoreRecovery(selectedCopy('A'));
    const later = memoryDestination(null);
    const opened = await session.openBlank({ sheetName: 'Later', destination: later.destination });
    expect(opened.ok).toBe(true);
    flushEditor(editor);
    expect(editor.selectReference('D9').ok).toBe(true);
    expect(editor.enterValue('8123').ok).toBe(true);
    expect(editor.beginEdit('3567').ok).toBe(true);
    const before = kept(editor);
    gated.release('A');
    expect(await restore).toEqual({ ok: false, code: 'open-superseded' });
    flushEditor(editor);
    expect(kept(editor)).toEqual(before);
    expect(before.slice(2)).toEqual([true, true, '3567']);
    expect(editor.commitEdit().ok).toBe(true);
    expect((await session.save()).ok).toBe(true);
    expect([dest.writes, later.writes]).toEqual([0, 1]);
  });

  test('loses to a load by another caller', async () => {
    const { editor, session, dest, gated } = await restoring();
    const restore = session.restoreRecovery(selectedCopy('A'));
    await editor.load(plainWorkbook({ activeTab: 1 }));
    flushEditor(editor);
    expect(editor.enterValue('8123').ok).toBe(true);
    const before = kept(editor);
    gated.release('A');
    expect(await restore).toEqual({ ok: false, code: 'document-changed' });
    expect(kept(editor)).toEqual(before);
    expect(session.state().detached).toBe(true);
    expect(dest.writes).toBe(0);
  });

  test('loses to a later edit of the same document, and the edit saves', async () => {
    const { editor, session, dest, gated } = await restoring();
    const restore = session.restoreRecovery(selectedCopy('A'));
    expect(editor.enterValue('8123').ok).toBe(true);
    const before = kept(editor);
    gated.release('A');
    expect(await restore).toEqual({ ok: false, code: 'document-changed' });
    expect(kept(editor)).toEqual(before);
    expect((await session.save()).ok).toBe(true);
    expect(sheetXml(dest.bytes!)).toContain('<v>8123</v>');
  });

  test('loses to a cell edit that starts during the read', async () => {
    const { editor, session, gated } = await restoring();
    const restore = session.restoreRecovery(selectedCopy('A'));
    expect(editor.beginEdit('44').ok).toBe(true);
    gated.release('A');
    expect(await restore).toEqual({ ok: false, code: 'document-changed' });
    expect(kept(editor)).toEqual([['Input', 'Total'], 0, false, true, '44']);
  });

  test('loses to close', async () => {
    const { editor, session, gated } = await restoring();
    const restore = session.restoreRecovery(selectedCopy('A'));
    session.close();
    gated.release('A');
    expect(await restore).toEqual({ ok: false, code: 'session-closed' });
    expect(sheets(editor)).toEqual(['Input', 'Total']);
  });

  test.each([[['A', 'B']], [['B', 'A']]])(
    'of two restores, only the later call loads, whatever order the reads end in (%j)',
    async (order) => {
      const { editor, session, gated } = await restoring();
      const a = session.restoreRecovery(selectedCopy('A'));
      const b = session.restoreRecovery(selectedCopy('B', 2));
      for (const copyId of order) {
        gated.release(copyId);
        await turn();
      }
      expect(await a).toEqual({ ok: false, code: 'open-superseded' });
      expect((await b).ok).toBe(true);
      expect(sheets(editor)).toEqual(['CopyB']);
      expect(session.state().detached).toBe(false);
    }
  );

  test('is refused while an open or a load runs', async () => {
    const { editor, session, gated } = await restoring();
    gated.release('A');
    const opening = session.openBlank({ sheetName: 'Later' });
    expect(await session.restoreRecovery(selectedCopy('A'))).toEqual({
      ok: false,
      code: 'file-opening',
    });
    expect((await opening).ok).toBe(true);
    const loading = editor.load(plainWorkbook());
    expect(editor.snapshot().status).toBe('loading');
    expect(await session.restoreRecovery(selectedCopy('A'))).toEqual({
      ok: false,
      code: 'file-opening',
    });
    await loading;
    expect(sheets(editor)).toEqual(['Input', 'Total']);
  });

  test('a read that throws gives no-recovery-copy and changes nothing', async () => {
    const editor = mount();
    const store: RecoveryStore = {
      ...memoryRecoveryStore(),
      get: async () => {
        throw new Error('storage down');
      },
    };
    const session = createWorkbookFileSession(editor, {
      recovery: { store, maxCopies: 3, maxBytes: 10_000_000 },
    });
    expect((await session.open(plainWorkbook())).ok).toBe(true);
    expect(await session.restoreRecovery(selectedCopy('A'))).toEqual({
      ok: false,
      code: 'no-recovery-copy',
    });
    expect(sheets(editor)).toEqual(['Input', 'Total']);
  });
});

describe('an open cell edit and the requests that load', () => {
  test('every request that loads is refused with edit-open, and the cell edit stays', async () => {
    const gated = gatedRecovery();
    await gated.add('A', 'CopyA');
    gated.release('A');
    const { editor, session } = await openedSession({
      recovery: { store: gated.store, maxCopies: 5, maxBytes: 10_000_000 },
    });
    expect(editor.beginEdit('5').ok).toBe(true);
    const refused = { ok: false, code: 'edit-open' } as const;
    expect(await session.open(plainWorkbook())).toEqual(refused);
    expect(await session.openBlank()).toEqual(refused);
    expect(await session.openFromTemplate(protectedTemplate())).toEqual(refused);
    expect(await session.restoreRecovery(selectedCopy('A'))).toEqual(refused);
    const s = editor.snapshot();
    expect([s.editing, s.editText, s.sheets.map((x) => x.name)]).toEqual([
      true,
      '5',
      ['Input', 'Total'],
    ]);
  });

  test('a refused request never supersedes an earlier one', async () => {
    const gated = gatedRecovery();
    await gated.add('A', 'CopyA');
    const { editor, session } = await openedSession({
      recovery: { store: gated.store, maxCopies: 5, maxBytes: 10_000_000 },
    });
    const restore = session.restoreRecovery(selectedCopy('A'));
    expect(editor.beginEdit('5').ok).toBe(true);
    expect(await session.openBlank()).toEqual({ ok: false, code: 'edit-open' });
    editor.cancelEdit();
    expect(editor.snapshot().editing).toBe(false);
    gated.release('A');
    expect((await restore).ok).toBe(true);
    expect(editor.snapshot().sheets.map((x) => x.name)).toEqual(['CopyA']);
  });
});

describe('a state listener that acts while an open starts', () => {
  test('an open from the listener wins, and the outer open loads nothing', async () => {
    const { editor, session } = await openedSession();
    let armed = true;
    let inner: Promise<{ ok: boolean }> | null = null;
    session.subscribe(() => {
      if (!armed) return;
      armed = false;
      inner = session.openBlank({ sheetName: 'Inner' });
    });
    const outer = await session.openBlank({ sheetName: 'Outer' });
    expect(outer).toEqual({ ok: false, code: 'open-superseded' });
    expect((await inner!)?.ok).toBe(true);
    expect(editor.snapshot().sheets.map((x) => x.name)).toEqual(['Inner']);
    expect(session.state().detached).toBe(false);
  });

  test('a close from the listener stops the open before it loads', async () => {
    const { editor, session, dest } = await openedSession();
    session.subscribe(() => session.close());
    expect(await session.openBlank({ sheetName: 'Outer' })).toEqual({
      ok: false,
      code: 'session-closed',
    });
    expect(editor.snapshot().sheets.map((x) => x.name)).toEqual(['Input', 'Total']);
    expect(dest.writes).toBe(0);
  });
});

describe('the boundaries of the session', () => {
  test('a bad policy throws when the session starts, before any open', () => {
    const editor = mount();
    const recovery = { store: memoryRecoveryStore(), maxCopies: 0, maxBytes: 10_000 };
    expect(() => createWorkbookFileSession(editor, { recovery })).toThrow(TypeError);
    expect(() =>
      createWorkbookFileSession(editor, { autosave: { mode: 'recovery', delayMs: 10 } })
    ).toThrow(TypeError);
    expect(editor.snapshot().status).not.toBe('ready');
  });

  test('a close from a listener of the bind gives session-closed', async () => {
    const { session } = await openedSession();
    let closedIn = false;
    session.subscribe(() => {
      if (!closedIn && session.state().save?.savedRevision === null) {
        closedIn = true;
        session.close();
      }
    });
    const target = memoryDestination(null);
    const r = await session.openBlank({ sheetName: 'Other', destination: target.destination });
    expect(r).toEqual({ ok: false, code: 'session-closed' });
    expect(session.state().save).toBeNull();
    expect(await session.save()).toEqual({ ok: false, code: 'session-closed' });
    expect(target.writes).toBe(0);
  });

  test('a detached buffer gives not-a-package and keeps the open workbook', async () => {
    const { editor, session } = await openedSession();
    const buffer = plainWorkbook().slice().buffer;
    const view = new Uint8Array(plainWorkbook().slice().buffer);
    structuredClone(buffer, { transfer: [buffer] });
    structuredClone(view.buffer, { transfer: [view.buffer] });
    expect(await session.open(buffer)).toMatchObject({ ok: false, code: 'not-a-package' });
    expect(await session.open(view)).toMatchObject({ ok: false, code: 'not-a-package' });
    expect(await session.openFromTemplate(buffer)).toMatchObject({
      ok: false,
      code: 'not-a-package',
    });
    expect(editor.snapshot().sheets.map((x) => x.name)).toEqual(['Input', 'Total']);
    expect(session.state().detached).toBe(false);
  });

  test('a recovery store that throws gives typed results', async () => {
    const editor = mount();
    const failing = (): never => {
      throw new Error('storage down');
    };
    const store: RecoveryStore = { put: failing, list: failing, get: failing, remove: failing };
    const session = createWorkbookFileSession(editor, {
      recovery: { store, maxCopies: 3, maxBytes: 10_000_000 },
    });
    expect(await session.recoveries()).toEqual([]);
    expect(await session.discardRecovery(selectedCopy('A'))).toBe(false);
    expect(await session.restoreRecovery(selectedCopy('A'))).toEqual({
      ok: false,
      code: 'no-recovery-copy',
    });
    const none = createWorkbookFileSession(mount());
    expect(await none.discardRecovery(selectedCopy('A'))).toBe(false);
  });

  test('a recovery copy that is no array gives no-recovery-copy', async () => {
    const editor = mount();
    const store: RecoveryStore = {
      ...memoryRecoveryStore(),
      get: async () => 'not bytes' as unknown as Uint8Array,
    };
    const session = createWorkbookFileSession(editor, {
      recovery: { store, maxCopies: 3, maxBytes: 10_000_000 },
    });
    expect(await session.restoreRecovery(selectedCopy('A'))).toEqual({
      ok: false,
      code: 'no-recovery-copy',
    });
  });
});

describe('an overwrite through the session', () => {
  test('replaces only the version that the conflict reported', async () => {
    const { editor, session, dest } = await openedSession();
    expect(editor.enterValue('77').ok).toBe(true);
    dest.external(plainWorkbook({ activeTab: 1 }));
    const conflict = await session.save();
    expect(conflict).toMatchObject({ ok: false, code: 'save-conflict', version: 'v2' });
    expect(session.state().save?.conflictVersion).toBe('v2');
    const later = plainWorkbook({ activeTab: 2 });
    const saving = session.save({ overwrite: 'v2' });
    dest.external(later);
    expect(await saving).toMatchObject({ ok: false, code: 'save-conflict', version: 'v3' });
    expect([dest.writes, dest.bytes]).toEqual([0, later]);
    expect((await session.save({ overwrite: 'v3' })).ok).toBe(true);
    expect(sheetXml(dest.bytes!)).toContain('<v>77</v>');
  });
});

describe('an edit from a load listener', () => {
  test('is unsaved, and autosave starts its delay for it', async () => {
    const editor = mount();
    const timer: (() => void)[] = [];
    const session = createWorkbookFileSession(editor, {
      recovery: { store: memoryRecoveryStore(), maxCopies: 3, maxBytes: 10_000_000 },
      autosave: {
        mode: 'destination',
        delayMs: 10,
        schedule: (run) => {
          timer.push(run);
          return () => {};
        },
      },
    });
    const original = plainWorkbook();
    const dest = memoryDestination(original);
    const off = editor.on('change', (c) => {
      if (c.source === 'load') editor.enterValue('613');
    });
    expect(
      (await session.open(original, { destination: dest.destination, version: 'v1' })).ok
    ).toBe(true);
    off();
    expect(timer.length).toBe(1);
    timer[0]!();
    for (let i = 0; i < 4; i += 1) await turn();
    expect(dest.writes).toBe(1);
    expect(sheetXml(dest.bytes!)).toContain('<v>613</v>');
  });
});

describe('recovery copies of two file sessions with default ids', () => {
  test('a save in one never removes the copy of the other, which restores', async () => {
    const shared = memoryRecoveryStore();
    const recovery = { store: shared, maxCopies: 5, maxBytes: 10_000_000 };
    const first = mount();
    const a = createWorkbookFileSession(first, { recovery });
    const aDest = memoryDestination(plainWorkbook());
    expect(
      (await a.open(plainWorkbook(), { destination: aDest.destination, version: 'v1' })).ok
    ).toBe(true);
    flushEditor(first);
    expect(first.enterValue('77').ok).toBe(true);
    aDest.external(plainWorkbook({ activeTab: 1 }));
    const conflict = await a.save();
    const copy = conflict.ok ? undefined : conflict.recovery;
    expect(copy).toBeString();
    a.close();
    const second = mount();
    const b = createWorkbookFileSession(second, { recovery });
    const bDest = memoryDestination(plainWorkbook());
    expect(
      (await b.open(plainWorkbook(), { destination: bDest.destination, version: 'v1' })).ok
    ).toBe(true);
    flushEditor(second);
    expect(second.enterValue('88').ok).toBe(true);
    expect((await b.save()).ok).toBe(true);
    await turn();
    expect((await b.recoveries()).map((c) => c.id)).toEqual([copy!]);
    const [chosen] = await b.recoveries();
    expect((await b.restoreRecovery(chosen!)).ok).toBe(true);
    flushEditor(second);
    expect(second.snapshot().activeCell?.content).toBe('77');
    expect(sheetXml(aDest.bytes!)).not.toContain('<v>77</v>');
    // The restored document saves, and makes a conflict copy of its own: the copy that it came
    // from stays until the host discards it, and the new copy is later in the store.
    const restoredDest = memoryDestination(plainWorkbook());
    const restored = await b.restoreRecovery(chosen!, {
      destination: restoredDest.destination,
      version: 'v1',
    });
    expect(restored.ok).toBe(true);
    flushEditor(second);
    expect(second.enterValue('99').ok).toBe(true);
    restoredDest.external(plainWorkbook({ activeTab: 1 }));
    const again = await b.save();
    const newer = again.ok ? undefined : again.recovery;
    const listed = await b.recoveries();
    expect(listed.map((c) => c.id)).toEqual([copy!, newer!]);
    expect(listed[1]!.sequence).toBeGreaterThan(listed[0]!.sequence);
    expect(await b.discardRecovery(chosen!)).toBe(true);
    expect((await b.recoveries()).map((c) => c.id)).toEqual([newer!]);
  });

  test('options are copied at the start: a later change of them changes nothing', async () => {
    const editor = mount();
    const recovery = { store: memoryRecoveryStore(), maxCopies: 2, maxBytes: 100_000 };
    const autosave = { mode: 'recovery' as const, delayMs: 5, schedule: () => () => {} };
    const session = createWorkbookFileSession(editor, { recovery, autosave });
    Object.assign(recovery, { maxCopies: 0, store: null });
    Object.assign(autosave, { mode: 'unknown' });
    const r = await session.openBlank({ sheetName: 'Example' });
    expect(r.ok).toBe(true);
    expect(session.state().save).not.toBeNull();
    expect(() =>
      createWorkbookFileSession(mount(), {
        recovery: { store: {} as RecoveryStore, maxCopies: 1, maxBytes: 1 },
      })
    ).toThrow(TypeError);
  });
});
