// The binding of the file session (change `workbook-everyday-editing`, task 1.2): an open binds
// only the store that its own load committed (`LoadRequest`), never a store found by the
// identity of the bytes. A load that fails keeps the workbook that was open, also when the host
// reads the next file into the same array, and the open gives a refusal; the next save goes to
// the destination of the workbook on screen. A save with an open cell edit gives `edit-open` at
// the call, and never joins an earlier save.

import { afterEach, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { Window } from 'happy-dom';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import {
  createWorkbookFileSession,
  createXlsxEditor,
  memoryRecoveryStore,
  type RecoveryCopy,
  type XlsxEditorInstance,
} from '../index.ts';
import type { FontSource } from '../../layout/index.ts';
import { flushEditor } from './flush-editor.ts';
import { checkOutput } from '../../store/file/openable-output.ts';
import { plainWorkbook, unopenableVariants } from '../../store/__tests__/file-variants.ts';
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

const a1 = (bytes: Uint8Array | null) =>
  bytes
    ? /<c r="A1"[^>]*><v>([^<]+)/.exec(
        strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']!)
      )?.[1]
    : null;

/**
 * A workbook with one sheet, A1 = `amount`, and the sheet state. Stored without compression, so
 * that `First` (visible) and `Second` (hidden) have the same length, and one array holds either.
 */
function oneSheet(name: string, amount: number, state: 'visible' | 'hidden'): Uint8Array {
  const files = unzipSync(plainWorkbook({ sheets: [{ name, rows: row(1, [c('A1', amount)]) }] }));
  const xml = strFromU8(files['xl/workbook.xml']!);
  files['xl/workbook.xml'] = strToU8(xml.replace('<sheet ', `<sheet state="${state}" `));
  return zipSync(files, { level: 0 });
}

/** Open First from `buffer`, and commit 77 over its 11. */
async function openFirst(buffer: Uint8Array) {
  const editor = mount();
  const session = createWorkbookFileSession(editor);
  const first = memoryDestination(buffer.slice());
  const second = memoryDestination(oneSheet('Second', 22, 'hidden'));
  expect((await session.open(buffer, { destination: first.destination, version: 'v1' })).ok).toBe(
    true
  );
  flushEditor(editor);
  expect(editor.enterValue('77').ok).toBe(true);
  return { editor, session, first, second };
}

describe('the last notification of an open', () => {
  test.each(['open', 'load', 'close'] as const)(
    'a listener can %s before the call settles',
    async (action) => {
      const editor = mount();
      const session = createWorkbookFileSession(editor);
      const first = memoryDestination(null);
      const later = memoryDestination(null);
      let next: Promise<unknown> | undefined;
      const off = session.subscribe(() => {
        if (!session.state().save) return;
        off();
        if (action === 'open')
          next = session.openBlank({ sheetName: 'Later', destination: later.destination });
        if (action === 'load') next = editor.load(plainWorkbook());
        if (action === 'close') editor.close();
      });
      const result = await session.openBlank({
        sheetName: 'First',
        destination: first.destination,
      });
      await next;
      expect(result).toEqual({ ok: false, code: 'open-superseded' });
      expect((await session.save()).ok).toBe(action === 'open');
      expect([first.writes, later.writes]).toEqual([0, action === 'open' ? 1 : 0]);
      session.close();
    }
  );
});

describe('the selected recovery record', () => {
  for (const action of ['restore', 'discard'] as const) {
    test.each(['unchanged', 'before', 'during'] as const)(
      action + ' when another page replaces the copy %s',
      async (when) => {
        const memory = memoryRecoveryStore();
        const first = oneSheet('First', 11, 'visible');
        const next = oneSheet('Second', 22, 'visible');
        const original: RecoveryCopy = {
          id: 'key',
          session: 'tab',
          owner: 'first',
          bytes: first.length,
          sequence: 42,
          revision: 1,
          reason: 'failed-save',
        };
        const replacement = { ...original, owner: 'second', sequence: 43, bytes: next.length };
        const replace = async () => {
          expect(await memory.remove(original)).toBe(true);
          await memory.put(replacement, next);
        };
        await memory.put(original, first);
        const editor = mount();
        const session = createWorkbookFileSession(editor, {
          recovery: {
            maxBytes: 50000,
            maxCopies: 3,
            store: {
              ...memory,
              async get(copy) {
                if (when === 'during') await replace();
                return memory.get(copy);
              },
              async remove(copy) {
                if (when === 'during') await replace();
                return memory.remove(copy);
              },
            },
          },
        });
        const [selected] = await session.recoveries();
        if (when === 'before') await replace();
        const stays = when === 'unchanged';
        if (action === 'restore') {
          const dest = memoryDestination(first);
          const restored = await session.restoreRecovery(selected!, {
            destination: dest.destination,
            version: 'v1',
          });
          expect(restored.ok).toBe(stays);
          if (!stays) expect(restored).toMatchObject({ code: 'no-recovery-copy' });
          expect((await session.save()).ok).toBe(stays);
          expect(dest.writes).toBe(stays ? 1 : 0);
          expect(a1(dest.bytes)).toBe('11');
        } else {
          expect(await session.discardRecovery(selected!)).toBe(stays);
        }
        if (!stays) {
          expect(await memory.list()).toEqual([replacement]);
          expect(await memory.get(replacement)).toEqual(next);
        }
        session.close();
      }
    );
  }
});

describe('an open that fails, from the array of the open workbook', () => {
  const cases: readonly (readonly [string, boolean, (buffer: Uint8Array) => void])[] = [
    ['the next file, in the same array', true, (b) => b.set(oneSheet('Second', 22, 'hidden'))],
    ['the next file, in a new array', false, (b) => b.set(oneSheet('Second', 22, 'hidden'))],
    ['a damaged archive, in the same array', true, (b) => b.fill(0, 4)],
    ['a damaged archive, in a new array', false, (b) => b.fill(0, 4)],
  ];

  test.each(cases)(
    '%s gives a refusal, and the save keeps its destination',
    async (_, same, fill) => {
      const buffer = oneSheet('First', 11, 'visible');
      expect(buffer.length).toBe(oneSheet('Second', 22, 'hidden').length);
      const { editor, session, first, second } = await openFirst(buffer);
      const next = same ? buffer : buffer.slice();
      fill(next);
      const opened = await session.open(next, { destination: second.destination, version: 'v1' });
      expect(opened.ok).toBe(false);
      expect(editor.snapshot().sheets.map((s) => s.name)).toEqual(['First']);
      expect((await session.save()).ok).toBe(true);
      expect([a1(first.bytes), a1(second.bytes)]).toEqual(['77', '22']);
      expect([first.writes, second.writes]).toEqual([1, 0]);
    }
  );
});

describe('opens that share one array', () => {
  test('two opens of the same array: only the later one binds', async () => {
    const editor = mount();
    const session = createWorkbookFileSession(editor);
    const buffer = oneSheet('First', 11, 'visible');
    const mine = memoryDestination(buffer.slice());
    const other = memoryDestination(buffer.slice());
    const earlier = session.open(buffer, { destination: other.destination, version: 'v1' });
    const later = session.open(buffer, { destination: mine.destination, version: 'v1' });
    expect(await earlier).toMatchObject({ ok: false, code: 'open-superseded' });
    expect((await later).ok).toBe(true);
    flushEditor(editor);
    expect(editor.enterValue('77').ok).toBe(true);
    expect((await session.save()).ok).toBe(true);
    expect([mine.writes, other.writes]).toEqual([1, 0]);
  });

  test('a host that loads the same array again during the open binds nothing', async () => {
    const editor = mount();
    const session = createWorkbookFileSession(editor);
    const buffer = oneSheet('First', 11, 'visible');
    const dest = memoryDestination(buffer.slice());
    let host: Promise<unknown> | null = null;
    const off = editor.on('change', () => {
      if (host || editor.snapshot().status !== 'ready') return;
      host = editor.load(buffer);
    });
    const opened = await session.open(buffer, { destination: dest.destination, version: 'v1' });
    off();
    await host;
    flushEditor(editor);
    expect(opened.ok).toBe(false);
    expect(editor.snapshot().status).toBe('ready');
    expect(editor.enterValue('77').ok).toBe(true);
    expect(await session.save()).toEqual({ ok: false, code: 'session-closed' });
    expect(dest.writes).toBe(0);
  });
});

describe('output that the editor opens', () => {
  test.each([
    ['a plain workbook', plainWorkbook()] as const,
    ...Object.entries(unopenableVariants()),
  ])('%s: the save check and the editor agree', async (_, bytes) => {
    const editor = mount();
    await editor.load(bytes);
    expect(editor.snapshot().status === 'ready').toBe(checkOutput(bytes).ok);
  });
});

describe('a save with an open cell edit', () => {
  async function opened() {
    const editor = mount();
    const session = createWorkbookFileSession(editor);
    const dest = memoryDestination(plainWorkbook());
    expect(
      (await session.open(plainWorkbook(), { destination: dest.destination, version: 'v1' })).ok
    ).toBe(true);
    flushEditor(editor);
    expect(editor.enterValue('77').ok).toBe(true);
    return { editor, session, dest };
  }

  test('does not join a save that writes', async () => {
    const { editor, session, dest } = await opened();
    dest.hold = true;
    const first = session.save();
    await new Promise((r) => setTimeout(r, 0));
    expect(editor.beginEdit('8123').ok).toBe(true);
    const second = session.save();
    expect(second).not.toBe(first);
    dest.release();
    expect(await first).toMatchObject({ ok: true, revision: 1 });
    expect(await second).toEqual({ ok: false, code: 'edit-open' });
    expect(editor.snapshot().editText).toBe('8123');
    expect([dest.writes, a1(dest.bytes)]).toEqual([1, '77']);
  });

  test('does not join a save that waits', async () => {
    const { editor, session, dest } = await opened();
    dest.hold = true;
    const first = session.save();
    await new Promise((r) => setTimeout(r, 0));
    expect(editor.enterValue('88').ok).toBe(true);
    const queued = session.save();
    expect(editor.beginEdit('8123').ok).toBe(true);
    const third = session.save();
    expect(third).not.toBe(queued);
    expect(await third).toEqual({ ok: false, code: 'edit-open' });
    dest.release();
    await first;
    await new Promise((r) => setTimeout(r, 0));
    dest.release();
    expect(await queued).toMatchObject({ ok: true, revision: 2 });
    expect(a1(dest.bytes)).toBe('88');
  });

  test('a save after the cell edit closed writes', async () => {
    const { editor, session, dest } = await opened();
    expect(editor.beginEdit('8123').ok).toBe(true);
    const refused = session.save();
    editor.cancelEdit();
    const next = session.save();
    expect(await refused).toEqual({ ok: false, code: 'edit-open' });
    expect(await next).toMatchObject({ ok: true, revision: 1 });
    expect(a1(dest.bytes)).toBe('77');
  });

  test('a copy gives edit-open', async () => {
    const { editor, session } = await opened();
    expect(editor.beginEdit('8123').ok).toBe(true);
    const copy = memoryDestination(null);
    expect(await session.saveCopy(copy.destination)).toEqual({ ok: false, code: 'edit-open' });
    expect(copy.writes).toBe(0);
  });
});
