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
import { staleMarksOf } from './stale-marks.ts';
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
  return { viewer, host, scroller, marks, said, notice };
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
