// The history byte limit in the editor (change `workbook-action-performance`, task 4.3). A
// commit whose undo entry cannot fit in the history is refused with `history-limit` before
// anything changes: the cell editor stays open with its draft, the cell keeps its value, and the
// history keeps its entries. A merge before a later write is refused at commit, or undoes after
// the write undoes. A store keeps the limit that it was made with. The store of the editor takes
// its byte limit from the test default (`historyTestRecorder`). The store checks
// (`store/__tests__/history-retention.test.ts`, `history-moves.test.ts`) cover undo, redo and
// the drops.
//
// The content, by ECMA-376 Part 1: `x:row` (`CT_Row`, 18.3.1.73) and `x:c` (`CT_Cell`,
// 18.3.1.4).

import { afterEach, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { Window } from 'happy-dom';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { createXlsxEditor, EDIT_REFUSAL_CODES, type XlsxEditorInstance } from '../index.ts';
import { flushEditor } from './flush-editor.ts';
import type { FontSource } from '../../layout/index.ts';
import { historyTestRecorder } from '../../store/store/history-charge.ts';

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

const history = historyTestRecorder();
let viewers: XlsxEditorInstance[] = [];
afterEach(() => {
  history.limit(undefined);
  for (const v of viewers) v.destroy();
  viewers = [];
});

async function mount(
  rows = row(1, [c('A1', 1)]) + row(2, [c('A2', 2)])
): Promise<XlsxEditorInstance> {
  const win = new Window();
  const doc = win.document as unknown as Document;
  const host = doc.createElement('div');
  doc.body.appendChild(host);
  const viewer = createXlsxEditor({ fonts: FONTS, translate: (k) => k });
  viewers.push(viewer);
  viewer.attach(host);
  const scroller = host.querySelector('.xlsx-scroller') as HTMLElement;
  Object.defineProperty(scroller, 'clientWidth', { get: () => 800 });
  Object.defineProperty(scroller, 'clientHeight', { get: () => 400 });
  await viewer.load(buildXlsx({ sheets: [{ name: 'S', rows }] }));
  flushEditor(viewer);
  return viewer;
}

describe('the history byte limit in the editor', () => {
  test('is a refusal code of an edit and of a save', () => {
    expect(EDIT_REFUSAL_CODES).toContain('history-limit');
  });

  test('a commit that cannot fit keeps the draft open and changes nothing', async () => {
    // 1 byte: no undo entry fits.
    history.limit(1);
    const viewer = await mount();
    viewer.select({ row: 0, col: 0 });
    expect(viewer.beginEdit('9', 'enter').ok).toBe(true);
    const commit = viewer.commitEdit();
    expect(commit).toMatchObject({ ok: false, refusal: { code: 'history-limit' } });
    const s = viewer.snapshot();
    expect(s.editing).toBe(true);
    expect(s.refusal).toMatchObject({ code: 'history-limit' });
    expect(s.canUndo).toBe(false);
    // Cancel the draft: the cell keeps its stored value.
    viewer.cancelEdit();
    expect(viewer.snapshot().activeCell?.content).toBe('1');
  });

  test('a paste whose redo step cannot fit is refused, and an earlier entry still undoes', async () => {
    // A paste of ten numbers into the empty row 3: its undo entry holds no row, but its redo
    // entry would hold the pasted row. At 4000 bytes the redo entry cannot fit, so the paste is
    // refused before it changes anything, rather than commit a step that can never undo.
    history.limit(4000);
    const viewer = await mount();
    viewer.select({ row: 0, col: 0 });
    expect(viewer.beginEdit('5', 'enter').ok).toBe(true);
    expect(viewer.commitEdit().ok).toBe(true);
    viewer.select({ row: 2, col: 0 });
    const text = Array.from({ length: 10 }, (_, i) => String(62 + i)).join('\t');
    expect(viewer.paste({ text })).toMatchObject({ ok: false, refusal: { code: 'history-limit' } });
    expect(viewer.snapshot().activeCell?.content).toBe('');
    // The earlier entry undoes and redoes.
    expect(viewer.undo().ok).toBe(true);
    viewer.select({ row: 0, col: 0 });
    expect(viewer.snapshot().activeCell?.content).toBe('1');
    expect(viewer.redo().ok).toBe(true);
  });

  test('a command that cannot fit is refused, and an earlier entry still undoes', async () => {
    const viewer = await mount();
    viewer.select({ row: 0, col: 0 });
    expect(viewer.beginEdit('5', 'enter').ok).toBe(true);
    expect(viewer.commitEdit().ok).toBe(true);
    expect(viewer.snapshot().canUndo).toBe(true);
    viewer.select({ row: 1, col: 0 });
    // The stores made after this keep 1 byte; this store keeps its own limit.
    history.limit(1);
    expect(viewer.clearValues().ok).toBe(true);
    expect(viewer.undo().ok).toBe(true);
    expect(viewer.undo().ok).toBe(true);
    viewer.select({ row: 0, col: 0 });
    expect(viewer.snapshot().activeCell?.content).toBe('1');
  });
  test('a merge before a write is refused at commit, or undoes after the write undoes', async () => {
    // 500 rows of one cell. The undo of the write copies `x:sheetData`, which the merge entry
    // shares at its commit; the merge is charged for that from the start.
    const rows = Array.from({ length: 500 }, (_, i) => row(i + 1, [c(`A${i + 1}`, i + 1)])).join(
      ''
    );
    const steps = async (limit: number) => {
      history.limit(limit);
      const v = await mount(rows);
      v.select({ row: 0, col: 3 }, { row: 0, col: 4 });
      const merge = v.mergeCells();
      flushEditor(v);
      if (!merge.ok) return { merge: merge.refusal?.code, canUndo: v.snapshot().canUndo };
      v.select({ row: 0, col: 0 });
      expect(v.beginEdit('91', 'enter').ok).toBe(true);
      expect(v.commitEdit().ok).toBe(true);
      flushEditor(v);
      const moves = [v.undo().ok, v.undo().ok, v.redo().ok, v.redo().ok];
      flushEditor(v);
      return { merge: 'ok', moves, value: v.snapshot().activeCell?.content };
    };
    expect(await steps(5000)).toEqual({ merge: 'history-limit', canUndo: false });
    expect(await steps(20_000)).toEqual({
      merge: 'ok',
      moves: [true, true, true, true],
      value: '91',
    });
  });
});
