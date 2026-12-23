/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The styles and the sheet decide whether a cell shows its digits (x:calcPr/@fullPrecision,
// CT_CalcPr, ECMA-376 Part 1, 18.2.2). These tests check the evidence, the refusals, the work of
// each read and its reuse after an edit.
import { beforeAll, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { readZip, writeZip } from '@eigenpal/ooxml-core';
import { createHarfBuzzMeasurer, initializeHarfBuzz } from '@xlsx-editor.dev/core/layout';
import { attr, cellKey, child, styleLists, type WorkbookOp } from '@xlsx-editor.dev/core/store';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { undo } from '../../workbook-results/__tests__/results-fixtures';
import { saveWorkbookCopy } from '../../workbook-save/save-copy';
import { capture, open } from '../../workbook-source/__tests__/fixtures';
import { plainText, sheetIndexOf, snapshotState } from '../../workbook-source/snapshot';
import { connectedInputs, revisionInputs } from '../bindings';
import { GraphBudget, GraphStopped } from '../budget';
import type { Released } from '../committed-ops';
import { ConnectedCalculation } from '../connected';
import {
  DisplayReader,
  MAX_ENTRY_SIZE,
  MAX_NUMBER_FORMATS,
  MAX_THEME_SIZE,
  type DisplayFacts,
} from '../displayed-facts';
import {
  displayRule,
  displayedValues,
  MEASURED_FACES,
  spaceOf,
  spaceOfNumber,
  type Displayed,
  type Shown,
} from '../displayed-precision';
import { RevisionGraph } from '../revision';
import { book, current, finish, money, REFUSED, workbook, type Extra } from './displayed-fixtures';

const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const ROWS = row(1, [money('A1', 1.114), money('B1', 0, 'A1*2')]);
const run = (extra: Extra, code = '0.00', rows = ROWS) =>
  book(workbook(rows, [code], '0', extra)).run();
describe('committed evidence', () => {
  beforeAll(() => initializeHarfBuzz());
  const at = (name: string) => join(import.meta.dir, '../../../../../fixtures', name);
  const snapshotOf = (name: string) =>
    open(new Uint8Array(readFileSync(at(`${name}.xlsx`)))).snapshot;
  const measured = JSON.parse(readFileSync(at('measured.json'), 'utf8')) as {
    fixtures: Record<string, { cells: Record<string, { text: string }> }>;
  };

  test('B26 of cell-styles shows its own number format with applyNumberFormat off', () => {
    const { pkg, book: index } = snapshotState(snapshotOf('cell-styles'))!;
    const lists = styleLists(pkg, index);
    const own = lists.cellXfs[26];
    expect(['numFmtId', 'applyNumberFormat', 'xfId'].map((name) => attr(own, name))).toEqual([
      '0',
      '0',
      '1',
    ]);
    expect(attr(lists.cellStyleXfs[1], 'numFmtId')).toBe('10');
    const { cells } = measured.fixtures['cell-styles']!;
    expect([cells.B26!.text, cells.B1!.text]).toEqual(['0,5', '50,00%']);
    // The same cascade gives the calculation its format: 1.6 shows as 2, and 2 * 2 = 4.
    // The format of the style would give 1.60 and 3.2.
    for (const apply of ['', ' applyNumberFormat="0"', ' applyNumberFormat="1"']) {
      const xf = `<xf numFmtId="1" fontId="0" fillId="0" borderId="0" xfId="1"${apply}/>`;
      const b = book(
        workbook(row(1, [money('A1', 1.6), money('B1', 0, 'A1*2')]), [], '0', {
          styles: {
            cellXfs: [xf],
            cellStyleXfs: ['<xf numFmtId="2" fontId="0" fillId="0" borderId="0"/>'],
            cellStyles: ['<cellStyle name="Amount" xfId="1"/>'],
          },
        })
      );
      expect(b.run().ok).toBe(true);
      expect(b.value(1)).toMatchObject(current(4));
    }
  });
  test('the space of each character holds in the measured faces', () => {
    const fonts = dirname(
      Bun.resolveSync(
        '@docx-editor.dev/fonts/package.json',
        `${import.meta.dir}/../../../../core/src`
      )
    );
    const chars = Array.from({ length: 0x20ad }, (_, i) => String.fromCharCode(i)).filter(
      (ch) => spaceOf(ch) !== undefined
    );
    expect(chars.length).toBeGreaterThan(300);
    const open = [...MEASURED_FACES].filter((f) => f === 'carlito' || f.startsWith('liberation'));
    expect(open).toHaveLength(4);
    for (const family of open) {
      const file = family.replace(/(?:^| )(.)/g, (_, ch: string) => ch.toUpperCase());
      let digit = 0;
      for (const [style, bold, italic] of [
        ['Regular', false, false],
        ['Bold', true, false],
        ['Italic', false, true],
        ['BoldItalic', true, true],
      ] as const) {
        const bytes = new Uint8Array(readFileSync(join(fonts, 'assets', `${file}-${style}.ttf`)));
        const measurer = createHarfBuzzMeasurer([
          { family, bold, italic, bytes, origin: 'substitute' },
        ]);
        const face = measurer.resolve({ family, bold, italic });
        const width = (ch: string) => measurer.advances(face, ch)[0]!;
        digit ||= width('0');
        for (const ch of '0123456789') expect(width(ch)).toBe(digit);
        // An advance rounds to whole pixels, so check the whole range of small sizes too.
        const wide = chars.filter((ch) =>
          [1000, 28, 20, 16, 14, 12, 11, 10, 9, 8].some(
            (size) => Math.round(width(ch) * size) > spaceOf(ch)! * Math.round(digit * size)
          )
        );
        expect([family, style, wide]).toEqual([family, style, []]);
      }
    }
  });
  test('the number that text-layout.pdf shows as number signs has no displayed value', () => {
    // G8 holds 1234.5 in format `0.00` and a column of 5 digits. The PDF shows `#####`.
    const shown = finish(
      displayedValues(snapshotOf('text-layout'), new DisplayReader()) as Generator<void, Displayed>
    );
    expect(() =>
      shown({ sheet: 'Layout', row: 7, col: 6 }, { kind: 'number', value: 1234.5 })
    ).toThrow('precision-unverified');
  });
});

describe('a cell without proven space', () => {
  const widths = (width: number, more = '') => ({
    sheet: { cols: `<cols><col min="1" max="1" width="${width}"${more}/></cols>` },
  });
  const xf = (more: string) => ({
    styles: { cellXfs: [`<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0"${more}`] },
  });
  const font = (more: string) => ({
    styles: {
      fonts: [`<font>${more}</font>`],
      cellXfs: ['<xf numFmtId="164" fontId="1" fillId="0" borderId="0" xfId="0"/>'],
    },
  });

  test('the space counts each digit, mark and other character', () => {
    for (const [code, value, space] of [
      ['0', 5, 1],
      ['0.', 5, 2],
      ['0.00', 1234.5, 7],
      ['0.00', -1234.5, 8],
      ['000', 5, 3],
      ['#,##0.00', 5, 4],
      ['#,##0.00', 1234567.89, 12],
      ['.00', 0.5, 3],
      ['"USD "0', 5, 8],
      ['_(* #,##0_)', 5, 3],
    ] as const) {
      const rule = displayRule(code);
      const shown = (value < 0 ? rule.negative : rule.positive) as Shown;
      expect([code, value, spaceOfNumber(value, shown)]).toEqual([code, value, space]);
    }
  });
  test('the padding is at most five digits of the column width', () => {
    // 1.11 takes four digits, and four digits need a width of nine.
    expect(run(widths(9)).ok).toBe(true);
    expect(run(widths(8.99))).toEqual(REFUSED);
    expect(run({ sheet: { formatPr: 'defaultColWidth="9"' } }).ok).toBe(true);
    expect(run({ sheet: { formatPr: 'defaultColWidth="8.5"' } })).toEqual(REFUSED);
    // The base width has no padding in it.
    expect(run({ sheet: { formatPr: 'baseColWidth="4"' } }).ok).toBe(true);
    expect(run({ sheet: { formatPr: 'baseColWidth="3"' } })).toEqual(REFUSED);
    // Another column keeps the usual width.
    expect(run({ sheet: { cols: '<cols><col min="3" max="9" width="1"/></cols>' } }).ok).toBe(true);
  });
  test('a hidden, covered or changed number stops the run', () => {
    const cases: readonly Extra[] = [
      widths(20, ' hidden="1"'),
      {
        sheet: {
          cols: '<cols><col min="1" max="2" width="20"/><col min="2" max="3" width="20"/></cols>',
        },
      },
      { sheet: { cols: '<cols><col min="1" max="2" width="wide"/></cols>' } },
      { sheet: { formatPr: 'zeroHeight="1"' } },
      { sheet: { formatPr: 'customHeight="1" defaultRowHeight="5"' } },
      { sheet: { viewAttrs: 'showFormulas="1"' } },
      { sheet: { merges: ['A1:B1'] } },
      xf('><alignment textRotation="90"/></xf>'),
      xf('><alignment horizontal="fill"/></xf>'),
      xf('><alignment horizontal="right" indent="2"/></xf>'),
      font('<sz val="20"/><name val="Carlito"/>'),
      font('<sz val="11"/><name val="Liberation Sans"/>'),
    ];
    for (const extra of cases) expect([extra, run(extra)]).toEqual([extra, REFUSED]);
    for (const extra of [
      widths(20),
      { sheet: { merges: ['A1:A2'] } },
      xf('><alignment horizontal="right" indent="1"/></xf>'),
      font('<b/><sz val="11"/><name val="Carlito"/>'),
    ])
      expect([extra, run(extra).ok]).toEqual([extra, true]);
    const height = (attrs: string) => ROWS.replace('<row ', `<row ${attrs} `);
    expect(run({}, '0.00', height('hidden="1"'))).toEqual(REFUSED);
    expect(run({}, '0.00', height('ht="4"'))).toEqual(REFUSED);
    expect(run({}, '0.00', height('ht="15"')).ok).toBe(true);
  });
  test('a face with no measurement and a zero that the view hides stop the run', () => {
    const other = buildXlsx({
      calcPr: 'calcMode="manual" fullPrecision="0"',
      defaultFont: '<sz val="11"/><name val="Unmeasured"/>',
      styles: { cellXfs: ['<xf numFmtId="2" fontId="0" fillId="0" borderId="0" xfId="0"/>'] },
      sheets: [{ name: 'Inputs', rows: ROWS }],
    });
    expect(book(other).run()).toEqual(REFUSED);
    const zero = row(1, [money('A1', 0), money('B1', 0, 'A1+1')]);
    expect(run({}, '0.00', zero).ok).toBe(true);
    expect(run({ sheet: { viewAttrs: 'showZeros="0"' } }, '0.00', zero)).toEqual(REFUSED);
  });
  test('a new column width or row height drops the earlier results of the workbook', () => {
    const { store, snapshot } = open(workbook(ROWS, ['0.00']));
    const engine = new ConnectedCalculation();
    const events: Released[] = [];
    store.subscribe((change) =>
      events.push({
        fromRevision: change.fromRevision + 1,
        toRevision: change.toRevision + 1,
        change,
      })
    );
    const calculate = (view = capture(store)) => {
      const at = { revision: store.revision + 1, storeRevision: store.revision, snapshot: view };
      const frame = finish(engine.synchronize(at, events.splice(0), new GraphBudget()));
      const candidate = finish(engine.prepare(frame, {}, new GraphBudget()));
      expect(finish(engine.commit(candidate, new GraphBudget(), () => true))).toBe(true);
      return engine.outcome({ sheet: 'Inputs', row: 0, col: 1 });
    };
    const size = { sheet: 'Inputs', first: 1, last: 1 };
    const result = { kind: 'number' as const, value: 2.22 };
    expect(calculate(snapshot)).toEqual(result);
    for (const op of [
      { op: 'setColumnWidth', ...size, width: 5 },
      { op: 'setRowHeight', ...size, height: 4 },
    ] satisfies WorkbookOp[]) {
      expect(store.transact([op]).ok).toBe(true);
      expect(() => calculate()).toThrow('precision-unverified');
      expect(engine.outcome({ sheet: 'Inputs', row: 0, col: 1 })).toBeUndefined();
      store.undo();
      expect(calculate()).toEqual(result);
    }
  });
});

describe('the work of the reads', () => {
  const N = 6000;
  const many = (item: (i: number) => string) => Array.from({ length: N }, (_, i) => item(i));
  const formats = many((i) => `<numFmt numFmtId="${200 + i}" formatCode="0.0"/>`);
  const LARGE: Extra = {
    dxfs: many(() => '<dxf><font><b/></font></dxf>'),
    styles: { numFmts: ['<numFmt numFmtId="164" formatCode="0.00"/>', ...formats] },
    others: [
      {
        name: 'Other',
        rows: '',
        ext: `<ext uri="urn:rules" xmlns:r="${X14}">${'<r:cfRule/>'.repeat(N)}</ext>`,
      },
    ],
  };
  const large = (extra = LARGE) => book(workbook(ROWS, ['0.00'], '0', extra));

  test('the first read charges each entry, and an edit of a value reads no list again', () => {
    const b = large();
    const first = new GraphBudget();
    expect(b.run(first).ok).toBe(true);
    // Each format is read twice, each differential format three times, each extension entry once.
    expect(first.visits).toBeGreaterThan(6 * N);
    for (const [value, result] of [
      [2.005, 4.02],
      [-3, -6],
    ] as const) {
      b.set('A1', value);
      const next = new GraphBudget({ visits: 200 });
      expect(b.run(next)).toMatchObject({ ok: true, counts: { evaluations: 1 } });
      expect(b.value(1)).toMatchObject(current(result));
    }
    undo(b.writer);
    expect(b.run(new GraphBudget({ visits: 200 })).ok).toBe(true);
    expect(b.value(1)).toMatchObject(current(4.02));
  });
  test('a spent budget and a cancellation publish nothing, and a later run finishes', () => {
    const b = large();
    expect(b.run(new GraphBudget({ visits: 3 * N }))).toEqual({ ok: false, code: 'work-limit' });
    expect(b.ledger.published()).toBeNull();
    const stop = new AbortController();
    const { snapshot } = open(workbook(ROWS, ['0.00'], '0', LARGE));
    const graph = new RevisionGraph();
    const view = { revision: 1, storeRevision: 0, snapshot };
    const budget = new GraphBudget({}, stop.signal);
    const job = graph.synchronize(view, [], budget);
    expect(job.next().done).toBe(false);
    // One slice of the scan. The abort stops the next one.
    expect(budget.visits).toBeLessThanOrEqual(2100);
    stop.abort();
    expect(() => job.next()).toThrow('cancelled');
    expect(graph.current).toBeUndefined();
    expect(finish(graph.synchronize(view, [], new GraphBudget())).route).toBe('cold');
    expect(b.run().ok).toBe(true);
    expect(b.value(1)).toMatchObject(current(2.22));
  });
  test('a list that core cannot index in one short step stops the run before that step', () => {
    const over = Array.from(
      { length: MAX_NUMBER_FORMATS + 1 },
      (_, i) => `<numFmt numFmtId="${164 + i}" formatCode="0.00"/>`
    );
    const budget = new GraphBudget();
    const b = large({ styles: { numFmts: over } });
    expect(b.run(budget)).toEqual({ ok: false, code: 'work-limit' });
    expect(budget.visits).toBeLessThan(100);
  });
  // The content of the entries that core reads for each cell format, in x:fonts (18.8.23), x:fills
  // (18.8.21), x:borders (18.8.5), x:cellXfs (18.8.10) and the lists that name them.
  const FORMATS = 40;
  const nodes = (n: number) => '<i val="0"/>'.repeat(n);
  const attrs = (n: number) => Array.from({ length: n }, (_, i) => ` a${i}="1"`).join('');
  interface Entries {
    font?: string;
    fill?: string;
    border?: string;
    xf?: string;
    numFmt?: string;
    style?: string;
    more?: Partial<Extra['styles']>;
  }
  /** `SUM` over cells with one x:xf each. All of them name the same font, fill and border. */
  const shared = (of: Entries) =>
    workbook(
      row(1, [money('A1', 0, `SUM(A2:A${FORMATS + 1})`)]) +
        Array.from({ length: FORMATS }, (_, i) =>
          row(i + 2, [c(`A${i + 2}`, 1.005, { s: i + 2 })])
        ).join(''),
      [],
      '0',
      {
        styles: {
          numFmts: [`<numFmt numFmtId="164" formatCode="0.00"${of.numFmt ?? ''}/>`],
          fonts: [`<font><sz val="11"/><name val="Carlito"/>${of.font ?? ''}</font>`],
          fills: [`<fill>${of.fill ?? ''}</fill>`],
          borders: [`<border>${of.border ?? ''}</border>`],
          cellStyles: [`<cellStyle name="Amount" xfId="0"${of.style ?? ''}/>`],
          cellXfs: Array.from(
            { length: FORMATS + 1 },
            () =>
              `<xf numFmtId="164" fontId="1" fillId="2" borderId="1" xfId="0">${of.xf ?? ''}</xf>`
          ),
          ...of.more,
        },
      }
    );
  const over = MAX_ENTRY_SIZE + 1;
  const TOO_LARGE: readonly (readonly [string, Entries])[] = [
    ['font children', { font: nodes(over) }],
    ['font attributes', { font: `<b${attrs(over)}/>` }],
    ['font value', { font: `<charset val="${'0'.repeat(256 * over)}"/>` }],
    ['fill children', { fill: nodes(over) }],
    ['pattern', { fill: `<patternFill>${nodes(over)}</patternFill>` }],
    ['gradient', { fill: `<gradientFill>${nodes(over)}</gradientFill>` }],
    ['stop', { fill: `<gradientFill><stop position="0">${nodes(over)}</stop></gradientFill>` }],
    [
      'stop color',
      { fill: `<gradientFill><stop position="0"><color${attrs(over)}/></stop></gradientFill>` },
    ],
    ['border children', { border: nodes(over) }],
    ['edge', { border: `<left style="thin">${nodes(over)}</left>` }],
    ['edge color', { border: `<left style="thin"><color${attrs(over)}/></left>` }],
    ['format children', { xf: nodes(over) }],
    ['alignment', { xf: `<alignment${attrs(over)}/>` }],
    ['number format', { numFmt: attrs(over) }],
    ['cell style', { style: attrs(over) }],
    [
      'style format',
      { more: { cellStyleXfs: [`<xf numFmtId="0" fontId="0">${nodes(over)}</xf>`] } },
    ],
  ];
  test.each(TOO_LARGE)('too large content of an entry stops the run early: %s', (_, entries) => {
    const b = book(shared(entries));
    const budget = new GraphBudget();
    // The second run finds the same entry: a stopped read keeps no fact.
    for (let i = 0; i < 2; i += 1) {
      const before = budget.visits;
      expect(b.run(budget)).toEqual({ ok: false, code: 'work-limit' });
      // Fewer steps than the entry has nodes: the length stops the read before them.
      expect(budget.visits - before).toBeLessThan(5 * FORMATS);
      expect(b.ledger.published()).toBeNull();
    }
  });
  test('content of a usual size, or content that core never reads, does not stop the run', () => {
    const color = '<color rgb="FF000000" tint="0.5"/>';
    const edges = ['left', 'right', 'top', 'bottom', 'diagonal', 'vertical', 'horizontal'];
    const usual: Entries = {
      font:
        '<b/><i/><strike/><condense/><extend/><outline/><shadow/><u/><vertAlign val="baseline"/>' +
        `${color}<family val="2"/><charset val="0"/><scheme val="none"/>`,
      fill:
        '<gradientFill type="path" left="0" right="1" top="0" bottom="1">' +
        `${`<stop position="0.5">${color}</stop>`.repeat(16)}</gradientFill>`,
      border: edges.map((edge) => `<${edge} style="thin">${color}</${edge}>`).join(''),
      // x:extLst of x:xf (CT_Xf, 18.8.45).
      xf: `<alignment horizontal="right"/><extLst><ext uri="urn:x">${nodes(over)}</ext></extLst>`,
    };
    const run = (entries: Entries) => {
      const b = book(shared(entries));
      const budget = new GraphBudget();
      expect(b.run(budget).ok).toBe(true);
      expect(b.value(0)).toMatchObject(current(FORMATS * 1.01));
      return budget.visits;
    };
    // Each entry is read once, and not once for each format that names it.
    expect(run(usual) - run({})).toBeLessThan(5 * FORMATS);
  });
  test('a theme with too large content that core reads stops the run', () => {
    // The theme of a workbook, with extra content in one of its elements.
    const themed = (element: string, more: string) => {
      const zip = readZip(workbook(ROWS, ['0.00']));
      if (!zip.ok) throw Error('zip');
      const files = new Map(zip.entries);
      const name = '/xl/theme/theme1.xml';
      const xml = new TextDecoder().decode(files.get(name));
      const end = `</a:${element}>`;
      expect(xml.split(end)).toHaveLength(2);
      files.set(name, new TextEncoder().encode(xml.replace(end, more + end)));
      return writeZip(files);
    };
    const more = '<a:extLst/>'.repeat(MAX_THEME_SIZE + 1);
    for (const element of ['theme', 'themeElements', 'clrScheme', 'accent1', 'majorFont'])
      expect([element, book(themed(element, more)).run()]).toEqual([
        element,
        { ok: false, code: 'work-limit' },
      ]);
    expect(book(themed('fmtScheme', more)).run().ok).toBe(true);
  });
  test('a read that stops at any step keeps no fact of an unfinished list', () => {
    const state = snapshotState(open(shared({ font: nodes(over) })).snapshot)!;
    const total = () => {
      let steps = 0;
      const work = new DisplayReader().read(state);
      expect(() => {
        while (!work.next().done) steps += 1;
      }).toThrow('visits');
      return steps;
    };
    const steps = total();
    expect(steps).toBeGreaterThan(20);
    for (let stop = 1; stop <= steps; stop += 1) {
      const facts = new DisplayReader();
      const work = facts.read(state);
      for (let i = 0; i < stop; i += 1) work.next();
      work.return(undefined as never);
      // The next read finds the large entry again.
      const next = facts.read(state) as Generator<void, DisplayFacts>;
      expect(() => finish(next)).toThrow('visits');
    }
  });
  test('many cells of one row read its attributes once', () => {
    const view = snapshotState(open(workbook(ROWS, ['0.00'])).snapshot)!;
    const { sheets } = finish(new DisplayReader().read(view) as Generator<void, DisplayFacts>);
    const el = sheetIndexOf(view, 0)!.rows.get(0)!;
    let reads = 0;
    const counted = new Proxy(el, {
      get(target, key, self) {
        if (key === 'attrs') reads += 1;
        return Reflect.get(target, key, self) as unknown;
      },
    });
    for (let col = 0; col < 50; col += 1) expect(sheets[0]!.shows(0, col, counted, 11)).toBe(true);
    expect(reads).toBe(2);
  });
  test('a changed list is read again, and an unread list stays', () => {
    const facts = new DisplayReader();
    const state = (extra: Extra) =>
      snapshotState(open(workbook(ROWS, ['0.00'], '0', extra)).snapshot)!;
    const read = (of: ReturnType<typeof state>) => {
      const steps = facts.read(of);
      let count = 0;
      for (;;) {
        const next = steps.next();
        if (next.done) return { count, settled: next.value.settled };
        count += 1;
      }
    };
    const a = state(LARGE);
    expect(read(a).count).toBeGreaterThan(6 * N);
    expect(read(a)).toEqual({ count: 2, settled: true });
    // Another workbook never takes the facts of the first one.
    const b = state({ dxfs: ['<dxf><numFmt numFmtId="1" formatCode="0"/></dxf>'] });
    expect(read(b).settled).toBe(false);
    expect(read(a)).toEqual({ count: 2, settled: true });
  });
});

describe('a refused run', () => {
  test('an unclear precision setting never reads the stored values', () => {
    const snapshotWith = (precision: string) => open(workbook(ROWS, ['0.00'], precision)).snapshot;
    const inputs = (precision: string) =>
      finish(
        revisionInputs(snapshotWith(precision), new DisplayReader()) as Generator<void, unknown>
      );
    expect(inputs('1')).toBeDefined();
    expect(inputs('0')).toBeDefined();
    for (const call of [
      () => inputs('on'),
      () => connectedInputs(snapshotWith('on')),
      () => connectedInputs(snapshotWith('0')),
    ])
      expect(call).toThrow(new GraphStopped('precision-unverified'));
    expect(book(workbook(ROWS, ['0.00'], 'on')).run()).toEqual({
      ok: false,
      code: 'settings-conflict',
    });
  });
  test('a refused run over a partial generation keeps its result and blocks a complete save', () => {
    // C1 reads the percentage in D1, which has no verified value. B1 has one.
    const rows = row(1, [
      money('A1', 1.114),
      money('B1', 7, 'A1*2'),
      money('C1', 8, 'D1*2'),
      c('D1', 0.2, { s: 2 }),
    ]);
    const b = book(workbook(rows, ['0.00', '0%']));
    expect(b.run(undefined, { kind: 'cell', sheet: 0, row: 0, col: 1 }).ok).toBe(true);
    expect(b.value(1)).toMatchObject(current(2.22));
    expect(b.ledger.saveFacts().current).toMatchObject({ complete: false });
    expect(b.run()).toEqual(REFUSED);
    expect(b.value(1)).toMatchObject(current(2.22));
    expect(b.value(2).state).toBe('failed');
    expect(b.ledger.saveFacts()).toMatchObject({
      current: { complete: false },
      lastEnd: 'rejected',
    });
    const save = (kind: 'plain' | 'after-calculation' | 'stale-save') =>
      saveWorkbookCopy(b.writer, b.ledger, { kind, unattended: false });
    for (const kind of ['plain', 'after-calculation'] as const)
      expect(save(kind)).toMatchObject({ ok: false, stage: 'decision' });
    // Only an explicit stale save writes a file, and that file records the missing result.
    expect(save('stale-save')).toMatchObject({ ok: true, incomplete: true });
  });
  test('no result of the run is current, and a copy keeps each stored result', () => {
    // B1 and C1 have verified values. D1 reads the percentage in E1, which has none.
    const rows = row(1, [
      money('A1', 1.114),
      money('B1', 7, 'A1*2'),
      money('C1', 8, 'B1+1'),
      money('D1', 9, 'C1*E1'),
      c('E1', 0.2, { s: 2 }),
    ]);
    const b = book(workbook(rows, ['0.00', '0%']));
    expect(b.run()).toEqual(REFUSED);
    for (const col of [1, 2, 3]) expect(b.value(col).state).not.toBe('current');
    expect(b.ledger.published()).toBeNull();
    const saved = saveWorkbookCopy(b.writer, b.ledger, { kind: 'plain', unattended: false });
    if (!saved.ok) throw Error('no saved copy');
    expect(saved.caches).not.toBe('current');
    const again = book(saved.bytes);
    expect(again.run()).toEqual(REFUSED);
    const text = open(saved.bytes).snapshot;
    const index = sheetIndexOf(snapshotState(text)!, 0)!;
    const values = [0, 1, 2, 3].map((col) =>
      plainText(child(index.cells.get(cellKey(0, col))!.el, 'x:v')!)
    );
    expect(values).toEqual(['1.114', '7', '8', '9']);
  });
});
