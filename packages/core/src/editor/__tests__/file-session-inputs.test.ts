// The inputs of the file session (change `workbook-everyday-editing`, task 1.2): each request
// reads its target, with the functions of its destination and its version, at the call. A host
// that changes its selection object while an open, a new workbook, or a restore runs changes
// nothing: the save goes to the destination of the call, and every other file keeps its bytes.

import { afterEach, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { Window } from 'happy-dom';
import { strFromU8, unzipSync } from 'fflate';
import {
  createWorkbookFileSession,
  createXlsxEditor,
  memoryRecoveryStore,
  type WorkbookDestination,
  type WorkbookFileSession,
  type XlsxEditorInstance,
} from '../index.ts';
import type { FontSource } from '../../layout/index.ts';
import { flushEditor } from './flush-editor.ts';
import { blankWorkbook } from '../../store/index.ts';
import { plainWorkbook, protectedTemplate } from '../../store/__tests__/file-variants.ts';
import { memoryDestination } from '../../store/__tests__/save-session-fixtures.ts';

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

const cell = (bytes: Uint8Array | null, ref: string) =>
  bytes
    ? new RegExp(`<c r="${ref}"[^>]*><v>([^<]+)`).exec(
        strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']!)
      )?.[1]
    : null;

type Request = (
  session: WorkbookFileSession,
  selection: { destination: WorkbookDestination; version?: string }
) => Promise<{ ok: boolean }>;

/**
 * Each request that loads a document, with the version that its own destination starts at, and
 * a cell that takes an edit (the template protects A1).
 */
const requests: readonly (readonly [string, Request, 'v1' | null, string])[] = [
  ['open', (s, sel) => s.open(plainWorkbook(), sel), 'v1', 'A1'],
  [
    'openBlank',
    (s, sel) => s.openBlank({ sheetName: 'New', destination: sel.destination }),
    null,
    'A1',
  ],
  [
    'openFromTemplate',
    (s, sel) => s.openFromTemplate(protectedTemplate(), [], { destination: sel.destination }),
    null,
    'B2',
  ],
  [
    'restoreRecovery',
    (s, sel) =>
      s.restoreRecovery(
        { id: 'copy', session: 'earlier', sequence: 1, revision: 1, bytes: 1, reason: 'autosave' },
        sel
      ),
    'v1',
    'A1',
  ],
];

describe('a target that the host changes while a request runs', () => {
  test.each(requests)(
    '%s saves to the destination of the call',
    async (_, request, version, ref) => {
      const editor = mount();
      const recovery = memoryRecoveryStore();
      const restored = blankWorkbook('Restored');
      if (!restored.ok) throw new Error(restored.code);
      await recovery.put(
        {
          id: 'copy',
          session: 'earlier',
          sequence: 1,
          revision: 1,
          bytes: restored.bytes.length,
          reason: 'autosave',
        },
        restored.bytes
      );
      const session = createWorkbookFileSession(editor, {
        recovery: { store: recovery, maxCopies: 3, maxBytes: 10_000_000 },
      });
      const mine = memoryDestination(version ? plainWorkbook() : null);
      const other = memoryDestination(plainWorkbook());
      const otherBytes = other.bytes;
      const selection: { destination: WorkbookDestination; version?: string } = {
        destination: mine.destination,
        ...(version ? { version } : {}),
      };
      const pending = request(session, selection);
      // The host points its selection at another file, and at its version, before the open ends.
      selection.destination = other.destination;
      selection.version = 'v1';
      expect((await pending).ok).toBe(true);
      flushEditor(editor);
      expect(editor.selectReference(ref).ok).toBe(true);
      expect(editor.enterValue('77').ok).toBe(true);
      expect((await session.save()).ok).toBe(true);
      expect([mine.writes, other.writes]).toEqual([1, 0]);
      expect(other.bytes).toBe(otherBytes);
      expect(cell(mine.bytes, ref)).toBe('77');
    }
  );

  test('open keeps the version of the call for one destination', async () => {
    const editor = mount();
    const session = createWorkbookFileSession(editor);
    const mine = memoryDestination(plainWorkbook());
    const selection = { destination: mine.destination, version: 'v1' };
    const pending = session.open(plainWorkbook(), selection);
    // The host changes only the version. A save then still expects the version of the call.
    selection.version = 'v9';
    expect((await pending).ok).toBe(true);
    flushEditor(editor);
    expect(editor.enterValue('77').ok).toBe(true);
    expect(await session.save()).toMatchObject({ ok: true, version: 'v2' });
    expect(cell(mine.bytes, 'A1')).toBe('77');
  });

  test.each(requests)(
    '%s refuses a destination with no functions, and loads nothing',
    async (_, request) => {
      const editor = mount();
      const session = createWorkbookFileSession(editor, {
        recovery: { store: memoryRecoveryStore(), maxCopies: 3, maxBytes: 10_000_000 },
      });
      const bad = { version: async () => null } as unknown as WorkbookDestination;
      expect(await request(session, { destination: bad })).toMatchObject({
        ok: false,
        code: 'bad-destination',
      });
      expect(editor.snapshot().status).not.toBe('ready');
    }
  );
});
