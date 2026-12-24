// The mark of a cell whose stored result can be out of date: which cells get it, that it stays
// through undo, save and reopen, that it lives in the overlay only, and what it costs. The next
// step of the notice shows only in an editor with no connected session.

import { afterEach, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { Window } from 'happy-dom';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { createXlsxEditor, type XlsxEditorInstance } from '../index.ts';
import { statusSlice, statusView } from '../chrome-status.ts';
import { englishText } from '../english.ts';
import { flushEditor } from './flush-editor.ts';
import { noResultSignsOf, staleMarksOf } from './stale-marks.ts';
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
const FLAG = 'fullCalcOnLoad="1"';

let viewers: XlsxEditorInstance[] = [];
afterEach(() => {
  for (const v of viewers) v.destroy();
  viewers = [];
});

async function mount(bytes: Uint8Array) {
  const doc = new Window().document as unknown as Document;
  const host = doc.createElement('div');
  doc.body.appendChild(host);
  const viewer = createXlsxEditor({ fonts: FONTS, translate: englishText });
  viewers.push(viewer);
  viewer.attach(host);
  const scroller = host.querySelector('.xlsx-scroller') as HTMLElement;
  Object.defineProperty(scroller, 'clientWidth', { get: () => 800 });
  Object.defineProperty(scroller, 'clientHeight', { get: () => 400 });
  await viewer.load(bytes);
  flushEditor(viewer);
  const marks = () => {
    flushEditor(viewer);
    return staleMarksOf(host);
  };
  /** The cells that the accessible rows say are not recalculated. */
  const said = () => {
    flushEditor(viewer);
    return [...host.querySelectorAll('[data-stale]')].map((el) => el.getAttribute('data-cell'));
  };
  const notice = () => {
    const strip = statusView(statusSlice(viewer.snapshot()), false, englishText);
    if (strip.kind !== 'strip') throw new Error('no strip');
    return strip.notices.find((n) => n.id === 'stale' && n.on)?.text;
  };
  const signs = () => {
    flushEditor(viewer);
    return noResultSignsOf(host);
  };
  return { viewer, host, scroller, marks, signs, said, notice };
}

const LEDGER = buildXlsx({
  sheets: [
    {
      name: 'Ledger',
      rows:
        row(1, [c('A1', 10), c('B1', 20, { f: 'A1*2' })]) +
        row(2, [c('A2', 5), c('B2', 10, { f: 'A2*2' })]),
    },
    { name: 'Notes', rows: row(1, [c('A1', 1)]) },
  ],
});

describe('the mark of a stale cell', () => {
  test('each formula cell gets one after an edit, and an input cell gets none', async () => {
    const { viewer, marks, said, notice } = await mount(LEDGER);
    expect([marks().length, said(), notice()]).toEqual([0, [], undefined]);
    expect(viewer.enterValue('11', { row: 0, col: 0 }).ok).toBe(true);
    expect(marks()).toHaveLength(2);
    expect(said()).toEqual(['B1', 'B2']);
    // The marks are in the corners of column B, one above the other.
    const [first, second] = marks();
    expect(first!.x).toBe(second!.x);
    expect(first!.x).toBeGreaterThan(0);
    expect(second!.y).toBeGreaterThan(0);
    // The notice explains the mark and names the next step.
    expect(notice()).toContain('A corner mark');
    expect(notice()).toContain('To update a saved copy, open it in an application that calculates');
    // A sheet with no formula cell shows no mark and no notice.
    viewer.setActiveSheet(1);
    expect([marks().length, notice()]).toEqual([0, undefined]);
  });

  test('undo, save and reopen keep the mark, the notice and the stored results', async () => {
    const first = await mount(LEDGER);
    first.viewer.enterValue('11', { row: 0, col: 0 });
    first.viewer.undo();
    // The spec keeps the stale state: the flag is outside the history.
    expect(first.marks()).toHaveLength(2);
    first.viewer.redo();
    const saved = first.viewer.save()!;
    expect(first.marks()).toHaveLength(2);
    expect(first.notice()).toBeDefined();
    const again = await mount(saved);
    expect(again.marks()).toHaveLength(2);
    expect(again.said()).toEqual(['B1', 'B2']);
    expect(again.notice()).toBe(first.notice());
    expect(again.host.querySelector('[data-cell="B1"]')?.textContent).toBe('20, not recalculated');
  });

  test('a formula with no stored result gets one', async () => {
    const { viewer, marks } = await mount(LEDGER);
    viewer.enterValue('=A1+A2', { row: 3, col: 3 });
    expect(marks()).toHaveLength(3);
  });

  test('a formula with no stored result has the mark and the notice on open', async () => {
    // `B1` has an `x:f` and no `x:v` (`CT_Cell`, 18.3.1.4), and no flag asks for a calculation.
    const { viewer, marks, said, notice } = await mount(
      buildXlsx({
        sheets: [
          {
            name: 'S',
            rows:
              '<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f>A1*2</f></c></row>' +
              row(2, [c('A2', 2), c('B2', 4, { f: 'A2*2' })]),
          },
          { name: 'T', rows: row(1, [c('A1', 4, { f: '2+2' })]) },
        ],
      })
    );
    expect(said()).toEqual(['B1']);
    expect(marks()).toHaveLength(1);
    expect(notice()).toContain('missing. A corner mark');
    // Another sheet, whose formula has a stored result, shows neither.
    viewer.setActiveSheet(1);
    expect([marks().length, said(), notice()]).toEqual([0, [], undefined]);
  });

  test('a merged range gets one mark', async () => {
    const { marks } = await mount(
      buildXlsx({
        calcPr: FLAG,
        sheets: [
          {
            name: 'S',
            rows:
              row(1, [c('A1', 2, { f: '1+1' })]) + row(2, []) + row(4, [c('A4', 3, { f: '3' })]),
            merges: ['A1:B2'],
          },
        ],
      })
    );
    // `A1:B2` gets one mark in its corner, and `A4` gets one.
    expect(marks().map((m) => m.x)).toEqual([0, 0]);
    expect(marks()[0]!.y).toBe(0);
  });

  test('the output of an array formula is marked and said, also with no formula of its own', async () => {
    const book = (calcPr?: string) =>
      buildXlsx({
        ...(calcPr ? { calcPr } : {}),
        sheets: [
          {
            name: 'S',
            rows:
              '<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f t="array" ref="B1:B2">A1:A2*2</f><v>2</v></c></row>' +
              '<row r="2"><c r="A2"><v>2</v></c><c r="B2"><v>4</v></c></row>',
          },
        ],
      });
    const fresh = await mount(book());
    expect([fresh.marks().length, fresh.said()]).toEqual([0, []]);
    const stale = await mount(book(FLAG));
    expect(stale.said()).toEqual(['B1', 'B2']);
    expect(stale.marks()).toHaveLength(2);
    stale.viewer.select({ row: 1, col: 1 });
    flushEditor(stale.viewer);
    expect(stale.host.querySelector('.xlsx-live')?.textContent).toEndWith('not recalculated');
  });

  test('the count of marks follows the window, not the sheet', async () => {
    const rows = Array.from({ length: 3000 }, (_, i) =>
      row(i + 1, [c(`A${i + 1}`, i, { f: `${i}` })])
    ).join('');
    const { marks, said } = await mount(buildXlsx({ calcPr: FLAG, sheets: [{ name: 'S', rows }] }));
    expect(marks().length).toBeGreaterThan(5);
    expect(marks().length).toBeLessThan(60);
    expect(marks()).toHaveLength(said().length);
  });

  test('a dense sheet at a low zoom adds no node for a mark, and a mark stays in its cell', async () => {
    const letters = [...'ABCDEFGHIJKLMNOPQRSTUVWXYZ'];
    const rows = Array.from({ length: 200 }, (_, i) =>
      row(
        i + 1,
        letters.map((l) => c(`${l}${i + 1}`, i, { f: `${i}` }))
      )
    ).join('');
    const { viewer, host, marks } = await mount(
      buildXlsx({ calcPr: FLAG, sheets: [{ name: 'S', rows }] })
    );
    const nodes = () => host.querySelectorAll('.xlsx-overlay *').length;
    const full = marks();
    expect(full[0]).toEqual({ x: 0, y: 0, leg: 7 });
    const before = nodes();
    expect(before).toBeLessThan(8);
    viewer.setZoom(0.1);
    const small = marks();
    expect(small.length).toBeGreaterThan(1000);
    expect(small.length).toBeGreaterThan(full.length * 5);
    expect(nodes()).toBe(before);
    // A row is 3 pixels high here, and the mark takes half of it at most.
    expect(Math.max(...small.map((m) => m.leg))).toBeLessThanOrEqual(1.5);
  });

  // The canvas keeps the colors of the workbook in every theme, so a system color of a dark
  // contrast theme (white text) disappears on it.
  test('the style draws a dark mark with a light edge in every theme, and none in print', () => {
    const css = readFileSync(join(import.meta.dir, '../../styles/editor.css'), 'utf8');
    const rules = [...css.matchAll(/([^{}]*xlsx-stale-cells[^{}]*)\{([^}]*)\}/g)].map((m) => ({
      on: m[1]!.replace(/\/\*[\s\S]*?\*\//g, '').trim(),
      body: m[2]!,
    }));
    expect(rules).toHaveLength(4);
    expect(rules[0]!.body).toContain('forced-color-adjust: none');
    for (const { body } of rules) expect(body).not.toMatch(/Canvas|Highlight|ButtonText/);
    const tone = (name: string, dark: boolean) => {
      // The first definition of a token is the light one, and the second is the dark one.
      const hex = [...css.matchAll(new RegExp(`${name}: #([0-9a-f]{6})`, 'g'))][+dark]![1]!;
      const [r, g, b] = [0, 2, 4].map((i) => {
        const v = Number.parseInt(hex.slice(i, i + 2), 16) / 255;
        return v <= 0.04045 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4;
      });
      return 0.2126 * r! + 0.7152 * g! + 0.0722 * b!;
    };
    const [markRule, edgeRule] = [rules[1]!, rules[2]!];
    expect(markRule.on).toContain('.xlsx-editor.dark .xlsx-stale-cells__edge');
    expect(edgeRule.on).toContain('.xlsx-editor.dark .xlsx-stale-cells__mark');
    for (const dark of [false, true]) {
      const [text, bg] = [tone('--doc-warning-text', dark), tone('--doc-warning-bg', dark)];
      const [mark, edge] = dark ? [bg, text] : [text, bg];
      // At least 4.5:1 on a white cell, and between the mark and its edge.
      expect(1.05 / (mark + 0.05)).toBeGreaterThan(4.5);
      expect((edge + 0.05) / (mark + 0.05)).toBeGreaterThan(4.5);
    }
  });
});

/** A formula cell with no `x:v`. */
const bare = (ref: string, s?: number) => c(ref, undefined, { f: '1+1', ...(s ? { s } : {}) });

describe('the sign of a formula with no result', () => {
  test('an entered formula shows one until an undo, and also after a save and reopen', async () => {
    const book = buildXlsx({
      sheets: [{ name: 'S', rows: row(10, [c('F10', 12), c('G10', 3.5)]) }],
    });
    const { viewer, host, marks, signs } = await mount(book);
    expect(signs()).toEqual([]);
    expect(viewer.enterValue('=F10*G10', { row: 9, col: 7 }).ok).toBe(true);
    expect([marks().length, signs().length]).toEqual([1, 1]);
    // It is a drawing: no text node, and the words of the cell stay as they were.
    expect(host.querySelector('.xlsx-overlay')?.textContent).toBe('');
    expect(host.querySelector('[data-cell="H10"]')?.textContent).toBe(
      'No result, not recalculated'
    );
    const saved = viewer.save()!;
    viewer.undo();
    expect([marks().length, signs().length]).toEqual([0, 0]);
    const again = await mount(saved);
    expect([again.marks().length, again.signs().length]).toEqual([1, 1]);
    // The saved cell holds the formula and no result.
    expect(again.viewer.enterValue('7', { row: 9, col: 7 }).ok).toBe(true);
    expect(again.signs()).toEqual([]);
  });

  test('a stored result never gets one, also when the cell shows no text', async () => {
    const f = '1+1';
    const stored = [
      c('A1', 0, { f }),
      c('B1', -12.5, { f }),
      c('C1', true, { f }),
      c('D1', '#N/A', { f, t: 'e' }),
      c('E1', 'text', { f, t: 'str' }),
      // An empty string and spaces, and an empty string in a cell that wraps its text.
      c('F1', '', { f, t: 'str' }),
      c('G1', '  ', { f, t: 'str' }),
      c('H1', '', { f, t: 'str', s: 1 }),
      // A number that its number format hides, and a value that cannot be read.
      c('I1', 5, { f, s: 2 }),
      c('J1', 'x', { f, t: 'n' }),
    ];
    const { marks, signs } = await mount(
      buildXlsx({
        calcPr: FLAG,
        styles: {
          numFmts: ['<numFmt numFmtId="200" formatCode=";;;"/>'],
          cellXfs: [
            '<xf applyAlignment="1"><alignment wrapText="1"/></xf>',
            '<xf numFmtId="200" applyNumberFormat="1"/>',
          ],
        },
        sheets: [{ name: 'S', rows: row(1, stored) + row(2, [bare('A2'), bare('B2', 1)]) }],
      })
    );
    expect(marks()).toHaveLength(stored.length + 2);
    // Only the cells of row 2, which starts 20 pixels down.
    expect(signs()).toHaveLength(2);
    for (const { y } of signs()) expect(y).toBeGreaterThan(20);
  });

  test('each sign stays in its cell, after the mark, and a cell with no room gets none', async () => {
    const { viewer, signs, marks, scroller } = await mount(
      buildXlsx({
        sheets: [
          {
            name: 'S',
            cols: '<cols><col min="2" max="2" width="1" customWidth="1"/></cols>',
            rows:
              row(1, [bare('A1'), bare('B1'), bare('C1')]) +
              row(2, [bare('A2')], 'ht="6" customHeight="1"') +
              row(4, [bare('C4')]),
            merges: ['C4:D8'],
          },
        ],
      })
    );
    // `B1` is too narrow and `A2` is too low. Both keep the mark.
    expect([marks().length, signs().length]).toEqual([5, 3]);
    // The rectangle of a cell, from the outline of the active cell.
    const cellAt = (at: number, col: number) => {
      viewer.select({ row: at, col });
      flushEditor(viewer);
      const { left, top, width, height } = (
        scroller.querySelector('.xlsx-active-cell') as HTMLElement
      ).style;
      const [x, y] = [parseFloat(left), parseFloat(top)];
      return { x, y, right: x + parseFloat(width), bottom: y + parseFloat(height) };
    };
    for (const zoom of [0.75, 1, 1.5, 2]) {
      viewer.setZoom(zoom);
      const found = signs();
      expect(found).toHaveLength(3);
      for (const [r, col] of [
        [0, 0],
        [0, 2],
        [3, 2],
      ] as const) {
        const cell = cellAt(r, col);
        const inside = found.filter(
          (sign) =>
            sign.x > cell.x + 7 &&
            sign.y > cell.y &&
            sign.x + sign.width < cell.right &&
            sign.y + sign.height < cell.bottom
        );
        expect(inside).toHaveLength(1);
        expect(inside[0]!.height).toBeGreaterThanOrEqual(11);
      }
    }
    // At a low zoom a row of one line has no room, and the merged range has.
    viewer.setZoom(0.5);
    expect([marks().length, signs().length]).toEqual([5, 1]);
    // A row that the window cuts to 8 pixels has no room for a sign.
    viewer.setZoom(1);
    scroller.scrollTop = 12;
    scroller.dispatchEvent(new scroller.ownerDocument.defaultView!.Event('scroll'));
    expect([marks().length, signs().length]).toEqual([5, 1]);
  });

  test('a dense sheet adds two nodes for all signs, and a repaint keeps no old one', async () => {
    const letters = [...'ABCDEFGHIJKL'];
    const rows = Array.from({ length: 300 }, (_, i) =>
      row(
        i + 1,
        letters.map((l) => bare(`${l}${i + 1}`))
      )
    ).join('');
    const { viewer, host, marks, signs } = await mount(
      buildXlsx({ sheets: [{ name: 'S', rows }] })
    );
    const drawn = () => {
      const paths = [...host.querySelectorAll('.xlsx-stale-cells > path')];
      return { nodes: paths.length, size: paths.map((p) => p.getAttribute('d')!.length) };
    };
    const count = signs().length;
    expect(count).toBeGreaterThan(100);
    expect(count).toBeLessThan(400);
    const first = drawn();
    expect(first.nodes).toBe(4);
    // The text of the paths follows the shown cells, with a small constant for each sign.
    expect(first.size[2]! + first.size[3]!).toBeLessThan(count * 280);
    for (let i = 0; i < 5; i += 1) {
      viewer.select({ row: i, col: 1 });
      signs();
    }
    expect(drawn()).toEqual(first);
    expect(host.querySelectorAll('.xlsx-stale-cells')).toHaveLength(1);
    // Many more cells show at a low zoom, and no row has room for a sign.
    viewer.setZoom(0.25);
    expect(marks().length).toBeGreaterThan(count);
    expect([signs().length, drawn().nodes]).toEqual([0, 2]);
  });
});
