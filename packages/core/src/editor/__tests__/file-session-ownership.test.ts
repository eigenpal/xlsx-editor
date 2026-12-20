// The bytes that the file session owns (change `workbook-everyday-editing`, task 1.2). An open
// and a restore copy the exact view of their input before any wait. A host that reads its next
// file into the same array, while the open runs or after it settled, changes neither the
// workbook on screen nor the destination that a save writes.

import { afterEach, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { runInNewContext } from 'node:vm';
import { Window } from 'happy-dom';
import { strFromU8, unzipSync, zipSync } from 'fflate';
import {
  createWorkbookFileSession,
  createXlsxEditor,
  memoryRecoveryStore,
  type RecoveryStore,
  type XlsxEditorInstance,
} from '../index.ts';
import type { FontSource } from '../../layout/index.ts';
import { flushEditor } from './flush-editor.ts';
import { plainWorkbook } from '../../store/__tests__/file-variants.ts';
import { memoryDestination } from '../../store/__tests__/save-session-fixtures.ts';
import { c, row } from '../../../../../scripts/fixtures/builder.ts';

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

/** The first sheet name and A1 of a package. */
const shown = (bytes: Uint8Array | null) => {
  if (!bytes) return null;
  const files = unzipSync(bytes);
  const name = /<sheet name="([^"]+)/.exec(strFromU8(files['xl/workbook.xml']!))?.[1];
  const a1 = /<c r="A1"[^>]*><v>([^<]+)/.exec(strFromU8(files['xl/worksheets/sheet1.xml']!))?.[1];
  return [name, a1];
};

/** One sheet with A1 = `amount`, stored, so that North and South have the same length. */
const book = (name: string, amount: number) =>
  zipSync(unzipSync(plainWorkbook({ sheets: [{ name, rows: row(1, [c('A1', amount)]) }] })), {
    level: 0,
  });

describe('a host that reuses the array of an open', () => {
  const cases = [
    ['while the open runs', 'pending'],
    ['after the open settled', 'settled'],
    ['into a separate array', 'separate'],
  ] as const;

  test.each(cases)('%s keeps North on screen and in its destination', async (_, mode) => {
    const north = book('North', 11);
    const south = book('South', 22);
    expect(north.length).toBe(south.length);
    const editor = mount();
    const session = createWorkbookFileSession(editor);
    const northDest = memoryDestination(north.slice());
    const southDest = memoryDestination(south.slice());
    const buffer = north.slice();
    const opening = session.open(buffer, { destination: northDest.destination, version: 'v1' });
    if (mode === 'settled') await opening;
    (mode === 'separate' ? buffer.slice() : buffer).set(south);
    expect((await opening).ok).toBe(true);
    flushEditor(editor);
    expect(editor.snapshot().sheets.map((s) => s.name)).toEqual(['North']);
    expect((await session.save()).ok).toBe(true);
    expect([shown(northDest.bytes), shown(southDest.bytes)]).toEqual([
      ['North', '11'],
      ['South', '22'],
    ]);
    expect(southDest.writes).toBe(0);
  });

  test('an offset view opens exactly its bytes', async () => {
    const north = book('North', 11);
    const wide = new Uint8Array(north.length + 16).fill(0xff);
    wide.set(north, 8);
    const editor = mount();
    const session = createWorkbookFileSession(editor);
    const view = wide.subarray(8, 8 + north.length);
    const opening = session.open(view, {});
    wide.fill(0);
    expect((await opening).ok).toBe(true);
    flushEditor(editor);
    expect(editor.snapshot().sheets.map((s) => s.name)).toEqual(['North']);
  });

  test('an array of another window opens', async () => {
    const editor = mount();
    const session = createWorkbookFileSession(editor);
    const foreign = runInNewContext('new Uint8Array(bytes)', { bytes: book('North', 11) });
    expect((await session.open(foreign, {})).ok).toBe(true);
  });
});

describe('a restore', () => {
  /** A session with one recovery copy of A1 = 77, in a store whose `get` the test wraps. */
  async function withCopy(wrap: (get: RecoveryStore['get']) => RecoveryStore['get']) {
    const memory = memoryRecoveryStore();
    const store: RecoveryStore = { ...memory, get: wrap(memory.get) };
    const editor = mount();
    const session = createWorkbookFileSession(editor, {
      recovery: { store, maxCopies: 3, maxBytes: 10_000_000 },
    });
    const dest = memoryDestination(book('North', 11));
    expect(
      (await session.open(book('North', 11), { destination: dest.destination, version: 'v1' })).ok
    ).toBe(true);
    flushEditor(editor);
    expect(editor.enterValue('77').ok).toBe(true);
    dest.external(book('Other', 33));
    const failed = await session.save();
    const id = !failed.ok ? failed.recovery : undefined;
    expect(id).toBeString();
    const [chosen] = await session.recoveries();
    expect(chosen?.id).toBe(id!);
    return { editor, session, chosen: chosen! };
  }

  test('reads a copy that another window gives', async () => {
    const { session, editor, chosen } = await withCopy(
      (get) => async (copy) => runInNewContext('new Uint8Array(bytes)', { bytes: await get(copy) })
    );
    const fresh = memoryDestination(null);
    expect((await session.restoreRecovery(chosen, { destination: fresh.destination })).ok).toBe(
      true
    );
    flushEditor(editor);
    expect((await session.save()).ok).toBe(true);
    expect(shown(fresh.bytes)).toEqual(['North', '77']);
  });

  test('keeps its own copy when the store reuses its array', async () => {
    let given: Uint8Array | null = null;
    const { session, editor, chosen } = await withCopy((get) => async (copy) => {
      given = await get(copy);
      return given;
    });
    // The store reads its next record into the same array as soon as the load starts.
    const off = editor.subscribe(() => {
      if (editor.snapshot().status === 'loading') given?.fill(0);
    });
    const fresh = memoryDestination(null);
    expect((await session.restoreRecovery(chosen, { destination: fresh.destination })).ok).toBe(
      true
    );
    off();
    flushEditor(editor);
    expect((await session.save()).ok).toBe(true);
    expect(shown(fresh.bytes)).toEqual(['North', '77']);
  });
});
