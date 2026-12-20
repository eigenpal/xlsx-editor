// Every save route writes the save copy of the store (change `workbook-pivot-tables`, task 1.4;
// design, "Standalone and connected saves"): the editor's `save()` and `saveInTasks()`, and the
// headless automation host. After a source edit, a reopened copy holds `@invalid="1"` on the
// shared cache (`CT_PivotCacheDefinition`, ECMA-376 Part 1, 18.10.1.67), so both reports read as
// stale with no opened package. An undo back to the opened content writes no flag.

import { afterEach, describe, expect, spyOn, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { Window } from 'happy-dom';
import { readZip } from '@eigenpal/ooxml-core';
import { buildPivotWorkbook } from '../../../../../scripts/fixtures/pivot-report-cases.ts';
import type { FontSource } from '../../layout/index.ts';
import { TYPES, withMainType } from '../../store/__tests__/file-variants.ts';
import {
  pivotTablePreview,
  readXlsx,
  workbookFromTemplate,
  WorkbookDocumentStore,
} from '../../store/index.ts';
import { openAutomationHost } from '../../automation/host.ts';
import { createXlsxEditor } from '../create-editor.ts';
import {
  createWorkbookFileSession,
  memoryRecoveryStore,
  type WorkbookDestination,
} from '../index.ts';
import type { XlsxEditorInstance } from '../xlsx-editor.ts';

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

const CACHE = 'xl/pivotCache/pivotCacheDefinition1.xml';

let viewers: XlsxEditorInstance[] = [];
afterEach(() => {
  for (const v of viewers) v.destroy();
  viewers = [];
});

async function opened(bytes: Uint8Array): Promise<XlsxEditorInstance> {
  const doc = new Window().document as unknown as Document;
  const host = doc.createElement('div');
  doc.body.appendChild(host);
  const viewer = createXlsxEditor({ fonts: FONTS });
  viewers.push(viewer);
  viewer.attach(host);
  await viewer.load(bytes);
  return viewer;
}

/** The state and stale reasons of each report of saved bytes, with no opened package. */
function reopened(bytes: Uint8Array) {
  const read = readXlsx(bytes);
  if (!read.ok) throw new Error(read.error.reason);
  return pivotTablePreview(read.pkg).tables.map((t) => [t.name, t.state, t.stale]);
}

const cacheText = (bytes: Uint8Array) => {
  const zip = readZip(bytes);
  if (!zip.ok) throw new Error(zip.reason);
  const entry = zip.entries.get(CACHE) ?? zip.entries.get(`/${CACHE}`);
  return new TextDecoder().decode(entry);
};

const STALE: ReturnType<typeof reopened> = [
  ['Sales', 'stale', ['cache-invalid']],
  ['Filtered', 'stale', ['cache-invalid']],
];
const UNVERIFIED: ReturnType<typeof reopened> = [
  ['Sales', 'unverified', []],
  ['Filtered', 'unverified', []],
];

describe('editor saves', () => {
  test('save(): edit, undo, redo, save, and reopen give two stale reports', async () => {
    const original = buildPivotWorkbook();
    const viewer = await opened(original);
    // Data!C2 is row 1, column 2 (0-based) of the first sheet.
    expect(viewer.enterValue('25', { row: 1, col: 2 }).ok).toBe(true);
    expect(viewer.undo().ok).toBe(true);
    // An undo back to the opened content writes no flag.
    const undone = viewer.save()!;
    expect(cacheText(undone)).toBe(cacheText(original));
    expect(reopened(undone)).toEqual(UNVERIFIED);
    expect(viewer.redo().ok).toBe(true);
    const saved = viewer.save()!;
    expect(cacheText(saved)).toBe(
      cacheText(original).replace('<pivotCacheDefinition', '<pivotCacheDefinition invalid="1"')
    );
    expect(reopened(saved)).toEqual(STALE);
    // The save changes no live state: a repeated save gives the same bytes at the same revision.
    const revision = viewer.snapshot().revision;
    expect(viewer.save()).toEqual(saved);
    expect(viewer.snapshot().revision).toBe(revision);
  });

  test('saveInTasks() writes the same bytes as save()', async () => {
    const viewer = await opened(buildPivotWorkbook());
    expect(viewer.enterValue('25', { row: 1, col: 2 }).ok).toBe(true);
    const saved = await viewer.saveInTasks();
    expect(saved?.bytes).toEqual(viewer.save()!);
    expect(reopened(saved!.bytes)).toEqual(STALE);
  });
});

/** Makes each save copy fail as a cache flag that does not read back fails (`pivotSaveCopy`). */
const failingSaveCopy = () =>
  spyOn(WorkbookDocumentStore.prototype, 'saveCopy').mockImplementation(() => {
    throw new Error(`/${CACHE}: the written part does not state the flag`);
  });

describe('templates that reset source cells', () => {
  for (const type of [TYPES.template, TYPES.macroTemplate]) {
    test.each([
      ['C2', STALE],
      ['C2:C4', STALE],
      ['A11', UNVERIFIED],
      ['', UNVERIFIED],
    ] as const)(
      type + ' reset %s gives the same state on creation and after saving again',
      async (ref, expected) => {
        const original = buildPivotWorkbook();
        const template = withMainType(original, type);
        const resets = ref ? [{ sheet: 'Data', ref }] : [];
        const made = workbookFromTemplate(template, resets);
        if (!made.ok) throw new Error(made.code);
        expect(reopened(made.bytes)).toEqual(expected);
        const viewer = await opened(original);
        const session = createWorkbookFileSession(viewer);
        try {
          expect((await session.openFromTemplate(template, resets)).ok).toBe(true);
          expect(reopened(viewer.save()!)).toEqual(expected);
          expect(viewer.snapshot().canUndo).toBe(false);
          expect(reopened(template)).toEqual(UNVERIFIED);
        } finally {
          session.close();
        }
      }
    );
  }
  test('a failed cache write refuses the template and leaves the current workbook open', async () => {
    const original = buildPivotWorkbook();
    const template = withMainType(original, TYPES.template);
    const viewer = await opened(original);
    const session = createWorkbookFileSession(viewer);
    const before = viewer.save();
    const resets = [{ sheet: 'Data', ref: 'C2' }];
    const spy = failingSaveCopy();
    try {
      expect(workbookFromTemplate(template, resets)).toMatchObject({
        ok: false,
        code: 'save-failed',
      });
      expect(await session.openFromTemplate(template, resets)).toMatchObject({
        ok: false,
        code: 'save-failed',
      });
    } finally {
      spy.mockRestore();
      session.close();
    }
    expect(viewer.save()).toEqual(before);
  });
});

describe('file session saves', () => {
  for (const route of ['save', 'copy', 'autosave', 'conflict', 'refusal'] as const) {
    test(`${route} uses the cache flags of the saved revision`, async () => {
      const original = buildPivotWorkbook();
      const viewer = await opened(original);
      const recovery = memoryRecoveryStore();
      let done!: () => void;
      const written = new Promise<void>((resolve) => {
        done = resolve;
      });
      const writes: Uint8Array[] = [];
      const destination: WorkbookDestination = {
        version: async () => (route === 'copy' ? null : route === 'conflict' ? 'v2' : 'v1'),
        write: async (bytes) => {
          writes.push(bytes.slice());
          return { ok: true, version: 'v3' };
        },
      };
      let scheduled: (() => void) | undefined;
      const session = createWorkbookFileSession(viewer, {
        recovery: {
          store: {
            ...recovery,
            put: async (copy, bytes) => {
              await recovery.put(copy, bytes);
              done();
            },
          },
          maxCopies: 3,
          maxBytes: 1000000,
        },
        ...(route === 'autosave'
          ? {
              autosave: {
                mode: 'recovery' as const,
                delayMs: 1000,
                schedule(run: () => void) {
                  scheduled = run;
                  return () => {
                    scheduled = undefined;
                  };
                },
              },
            }
          : {}),
      });
      try {
        expect((await session.open(original, { destination, version: 'v1' })).ok).toBe(true);
        expect(viewer.enterValue('25', { row: 1, col: 2 }).ok).toBe(true);
        const revision = viewer.snapshot().revision;
        if (route === 'refusal') {
          const spy = failingSaveCopy();
          try {
            expect(await session.save()).toMatchObject({ ok: false, code: 'save-failed' });
            expect(writes).toEqual([]);
            expect(await recovery.list()).toEqual([]);
          } finally {
            spy.mockRestore();
          }
        } else if (route === 'conflict' || route === 'autosave') {
          if (route === 'conflict')
            expect(await session.save()).toMatchObject({ ok: false, code: 'save-conflict' });
          else {
            expect(scheduled).toBeDefined();
            scheduled!();
          }
          await written;
          const copies = await recovery.list();
          expect(copies).toHaveLength(1);
          expect(copies[0]?.revision).toBe(revision);
          expect(reopened((await recovery.get(copies[0]!))!)).toEqual(STALE);
          expect(writes).toEqual([]);
        } else {
          const answer = await (route === 'copy' ? session.saveCopy(destination) : session.save());
          expect(answer.ok).toBe(true);
          expect(writes).toHaveLength(1);
          expect(reopened(writes[0]!)).toEqual(STALE);
          expect(writes[0]).toEqual(viewer.save()!);
        }
        expect(viewer.snapshot().revision).toBe(revision);
        expect(viewer.undo().ok).toBe(true);
        expect(reopened(viewer.save()!)).toEqual(UNVERIFIED);
      } finally {
        session.close();
      }
    });
  }
});

describe('automation saves', () => {
  test('a write to the source, then save, gives two stale reports', () => {
    const original = buildPivotWorkbook();
    const open = openAutomationHost(original);
    if (!open.ok) throw new Error(open.reason);
    const host = open.host;
    // A save with no edit keeps the cache part.
    const plain = host.save();
    if (!plain.ok) throw new Error(plain.error.code);
    expect(cacheText(plain.bytes)).toBe(cacheText(original));
    const response = host.execute({
      operations: [
        {
          op: 'writeValues',
          sheet: { name: 'Data' },
          address: 'C2',
          values: [[{ type: 'number', value: 25 }]],
        },
      ],
    });
    expect(response.ok).toBe(true);
    const saved = host.save();
    if (!saved.ok) throw new Error(saved.error.code);
    expect(reopened(saved.bytes)).toEqual(STALE);
    host.dispose();
  });
});

describe('a save copy that cannot be written', () => {
  test('every route refuses with its own typed answer, and gives no bytes', async () => {
    const viewer = await opened(buildPivotWorkbook());
    const open = openAutomationHost(buildPivotWorkbook());
    if (!open.ok) throw new Error(open.reason);
    const host = open.host;
    expect(viewer.enterValue('25', { row: 1, col: 2 }).ok).toBe(true);
    const write = host.execute({
      operations: [
        {
          op: 'writeValues',
          sheet: { name: 'Data' },
          address: 'C2',
          values: [[{ type: 'number', value: 25 }]],
        },
      ],
    });
    expect(write.ok).toBe(true);
    const revision = viewer.snapshot().revision;
    const spy = failingSaveCopy();
    try {
      // The editor: `save()` and `saveInTasks()` both refuse with `save-failed` and its cause.
      expect(viewer.save()).toBeNull();
      expect(viewer.snapshot().refusal).toMatchObject({ code: 'save-failed', command: 'save' });
      expect(viewer.snapshot().refusal?.detail).toContain('does not state the flag');
      expect(await viewer.saveInTasks()).toBeNull();
      expect(viewer.snapshot().refusal).toMatchObject({ code: 'save-failed', command: 'save' });
      // The automation host: a failed result, never thrown, with no bytes.
      const saved = host.save();
      expect(saved.ok).toBe(false);
      if (!saved.ok)
        expect(saved.error).toMatchObject({ code: 'unsupported', detail: 'save-failed' });
      expect('bytes' in saved).toBe(false);
    } finally {
      spy.mockRestore();
    }
    // The refusal changed no live state, and the next save writes the flag.
    expect(viewer.snapshot().revision).toBe(revision);
    expect(reopened(viewer.save()!)).toEqual(STALE);
    const again = host.save();
    if (!again.ok) throw new Error(again.error.code);
    expect(reopened(again.bytes)).toEqual(STALE);
    host.dispose();
  });
});
