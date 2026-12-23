// The grid canvas stays in the document while the grid repaints (`paintWindow`). A browser sends
// no `click` and no `dblclick` for a press whose element left the document, even when the element
// came back at once. The first press of a double-click selects the cell, which paints, so a
// canvas that a paint takes out and puts back leaves a normal double-click with no `dblclick`,
// and no cell editor opens. These tests check that the canvas stays in the document.
// `scripts/verify-demo-double-click.ts` checks the double-click in a browser.
//
// A double-click edits the active cell (`x:selection/@activeCell`, `CT_Selection`, ECMA-376
// Part 1, 18.3.1.78). The standard does not say when a consumer paints.

import { afterEach, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { Window } from 'happy-dom';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { createXlsxEditor, type XlsxEditorInstance } from '../index.ts';
import { flushEditor } from './flush-editor.ts';

const fontsDir = join(
  dirname(Bun.resolveSync('@docx-editor.dev/fonts/package.json', import.meta.dir)),
  'assets'
);
const FONTS = [
  {
    family: 'Carlito',
    bold: false,
    italic: false,
    bytes: new Uint8Array(readFileSync(join(fontsDir, 'Carlito-Regular.ttf'))),
    origin: 'substitute' as const,
  },
];

let editors: XlsxEditorInstance[] = [];
afterEach(() => {
  for (const e of editors) e.destroy();
  editors = [];
});

const invoices = Array.from({ length: 200 }, (_, i) =>
  row(i + 1, [c(`A${i + 1}`, `INV-${1001 + i}`), c(`B${i + 1}`, 100 + i)])
).join('');

async function mount() {
  const win = new Window();
  const doc = win.document as unknown as Document;
  const host = doc.createElement('div');
  doc.body.appendChild(host);
  const editor = createXlsxEditor({ fonts: FONTS });
  editors.push(editor);
  editor.attach(host);
  const scroller = host.querySelector('.xlsx-scroller') as HTMLElement;
  Object.defineProperty(scroller, 'clientWidth', { get: () => 800 });
  Object.defineProperty(scroller, 'clientHeight', { get: () => 400 });
  await editor.load(
    buildXlsx({
      sheets: [
        { name: 'Invoices', headings: true, rows: invoices },
        { name: 'Paid', headings: true, rows: row(1, [c('A1', 'INV-0999')]) },
      ],
    })
  );
  flushEditor(editor);
  const grid = host.querySelector('.xlsx-grid') as HTMLElement;
  const Observer = (win as unknown as typeof globalThis).MutationObserver;
  const observer = new Observer(() => {});
  observer.observe(grid, { childList: true });
  /** The local names of the children that left the grid since the last call. */
  const removed = () =>
    observer
      .takeRecords()
      .flatMap((r) => [...r.removedNodes])
      .map((n) => (n as Element).localName);
  return { editor, scroller, grid, removed, canvas: grid.querySelector('canvas')! };
}

type Mounted = Awaited<ReturnType<typeof mount>>;

const REPAINTS: Readonly<Record<string, (m: Mounted) => void>> = {
  'a new selection': ({ editor }) => void editor.select({ row: 4, col: 1 }),
  'a committed value': ({ scroller }) => {
    const W = scroller.ownerDocument.defaultView as unknown as typeof globalThis;
    const init = { bubbles: true, cancelable: true };
    scroller.dispatchEvent(new W.KeyboardEvent('keydown', { ...init, key: '5' }));
    scroller.dispatchEvent(new W.KeyboardEvent('keydown', { ...init, key: 'Enter' }));
  },
  'a scroll': ({ scroller }) => {
    scroller.scrollTop = 900;
    const W = scroller.ownerDocument.defaultView as unknown as typeof globalThis;
    scroller.dispatchEvent(new W.Event('scroll'));
  },
  'a zoom': ({ editor }) => editor.setZoom(1.5),
  'another sheet': ({ editor }) => void editor.setActiveSheet(1),
};

describe('the grid canvas during a repaint', () => {
  for (const [name, change] of Object.entries(REPAINTS))
    test(`stays in the document after ${name}`, async () => {
      const m = await mount();
      const rows = m.grid.querySelector('.xlsx-a11y-rows');
      change(m);
      flushEditor(m.editor);
      // The paint ran: it wrote new accessible rows, in place of the old ones.
      expect(m.grid.querySelector('.xlsx-a11y-rows')).not.toBe(rows);
      const removed = m.removed();
      expect(removed).toContain('div');
      expect(removed).not.toContain('canvas');
      expect([...m.grid.children].map((el) => el.localName)).toEqual(['canvas', 'div']);
      expect(m.grid.firstElementChild).toBe(m.canvas);
    });
});
