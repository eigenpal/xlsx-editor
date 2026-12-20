// The derived row axis (`row-axis-delta.ts`, change `workbook-action-performance`, task 2.3).
// After each edit, the geometry and the window layout from the warm caches must equal those of
// the saved bytes read again, which no cache holds. The workbook has rows with `@ht`, hidden
// rows (`CT_Row`, ECMA-376 Part 1, 18.3.1.73), wrapped text (`x:alignment/@wrapText`,
// `CT_CellAlignment`, 18.8.1) in a narrow column (`x:col`, `CT_Col`, 18.3.1.13), a merged range
// with wrapped text (`x:mergeCell`, `CT_MergeCell`, 18.3.1.54), a cell format (`x:xf`, `CT_Xf`,
// 18.8.45) with a larger font (`x:font`, `CT_Font`, 18.8.22), shared string items (`x:si`,
// `CT_Rst`, 18.4.8) and two drawings anchored to rows (`xdr:twoCellAnchor`, `CT_TwoCellAnchor`,
// Part 1, 20.5.2.33). An edit of cells derives
// the axis from the changed rows; an edit of the fonts, the column widths, the merges or the row
// structure builds it in full, with its reason.

import { beforeAll, beforeEach, describe, expect, test } from 'bun:test';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { readXlsx, xmlPartOf, type XlsxPackage } from '../../store/package/package.ts';
import { saveXlsx } from '../../store/package-write/save.ts';
import { WorkbookDocumentStore } from '../../store/store/document-store.ts';
import { applyOps, type WorkbookOp } from '../../store/store/ops.ts';
import { workbookIndex } from '../../store/workbook/workbook-index.ts';
import { workProbeTestRecorder } from '../../store/work-probe.ts';
import type { AxisIndex } from '../axis.ts';
import { PRINT_PROFILE, SCREEN_PROFILE, zoomProfile, type GridProfile } from '../metrics.ts';
import { rowHeightTestRecorder, WRAP_MEASURE_BUDGET_CHARS } from '../row-height.ts';
import { rowAxisTestRecorder, type RowAxisRebuild } from '../row-axis-delta.ts';
import { layoutSheet, type SheetLayout } from '../sheet-layout.ts';
import type { TextMeasurer } from '../text/measurer.ts';
import { substituteMeasurer } from './test-fonts.ts';

let measurer: TextMeasurer;
beforeAll(async () => {
  measurer = await substituteMeasurer();
});

const probe = workProbeTestRecorder();
const reasons = rowAxisTestRecorder();
const heights = rowHeightTestRecorder();
beforeEach(() => {
  probe.reset();
  reasons.reset();
  heights.reset();
});

const ROWS = 120;
/**
 * The print and screen profiles at 72 pixels per inch, and the editor at zoom 1, at 96 pixels per
 * inch: a pixel is 0.75 point, a binary fraction, so its sizes are exact.
 */
const PROFILES: readonly GridProfile[] = [PRINT_PROFILE, SCREEN_PROFILE, zoomProfile(1)];
const N = PROFILES.length;
const WRAP =
  '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1">' +
  '<alignment wrapText="1"/></xf>';
const LARGE_FONT =
  '<font><sz val="30"/><color theme="1"/><name val="Carlito"/><family val="2"/>' +
  '<scheme val="minor"/></font>';
/** Cell format 2: the large font. Cell format 3: the large font, wrapped. */
const LARGE = '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>';
const LARGE_WRAP =
  '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1" ' +
  'applyAlignment="1"><alignment wrapText="1"/></xf>';
const LONG = 'word '.repeat(30);
const PNG = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
const anchorAt = (id: number, top: number, bottom: number) => {
  const at = (tag: string, col: number, r: number) =>
    `<xdr:${tag}><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${r}</xdr:row>` +
    `<xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;
  return (
    `<xdr:twoCellAnchor>${at('from', 5, top)}${at('to', 7, bottom)}` +
    `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${id}" name="Picture ${id}"/><xdr:cNvPicPr/></xdr:nvPicPr>` +
    '<xdr:blipFill><a:blip r:embed="rIdImg1"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>' +
    '<xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>' +
    '<xdr:clientData/></xdr:twoCellAnchor>'
  );
};

/** The workbook of the test, read from its bytes. */
function workbook(): XlsxPackage {
  const rows: string[] = [];
  for (let n = 1; n <= ROWS; n += 1) {
    const cells = [c(`A${n}`, n), c(`B${n}`, n % 2, { t: 's' })];
    if (n % 7 === 0) cells.push(c(`C${n}`, `${LONG}${n}`, { s: 1 }));
    if (n === 20) cells.push(c('D20', LONG, { s: 1 }));
    const attrs =
      n === 5 || n === 6 ? 'ht="30" customHeight="1"' : n >= 10 && n <= 12 ? 'hidden="1"' : '';
    rows.push(row(n, cells, attrs));
  }
  const read = readXlsx(
    buildXlsx({
      sheets: [
        {
          name: 'S',
          rows: rows.join(''),
          cols: '<cols><col min="3" max="3" width="10" customWidth="1"/></cols>',
          merges: ['D20:E22', 'A30:B30'],
          drawing: {
            anchors: anchorAt(2, 40, 44) + anchorAt(3, 100, 103),
            images: [
              { relId: 'rIdImg1', name: 'image1.png', bytes: PNG, contentType: 'image/png' },
            ],
          },
        },
      ],
      strings: ['a', 'b'],
      styles: { fonts: [LARGE_FONT], cellXfs: [WRAP, LARGE, LARGE_WRAP] },
    })
  );
  if (!read.ok) throw new Error('the workbook did not read');
  return read.pkg;
}

/** Windows at the top, at the drawing of row 41, and past the last row. */
const VIEWS = [
  { width: 600, height: 900, scrollX: 0, scrollY: 0 },
  { width: 600, height: 400, scrollX: 0, scrollY: 700 },
  { width: 600, height: 300, scrollX: 0, scrollY: 2600 },
];

function layout(pkg: XlsxPackage, profile: GridProfile, view = VIEWS[0]!): SheetLayout {
  const out = layoutSheet(pkg, 'S', view, { measurer, profile });
  if (!out) throw new Error('no sheet');
  return out;
}

/** The answers of an axis at the rows of the workbook and the offsets around them. */
function answers(axis: AxisIndex): unknown {
  const sizes: number[] = [];
  const offsets: number[] = [];
  const at: number[] = [];
  for (let r = 0; r <= ROWS + 3; r += 1) {
    sizes.push(axis.sizeOf(r));
    offsets.push(axis.offsetOf(r));
    for (const d of [-0.5, 0, 0.5, 7.25]) at.push(axis.indexAt(axis.offsetOf(r) + d));
  }
  return {
    sizes,
    offsets,
    at,
    total: axis.total,
    far: [axis.offsetOf(1_048_575), axis.indexAt(1e9), axis.indexAt(-3)],
  };
}

/** The layout of each window, without the objects that no reader compares. */
const windows = (pkg: XlsxPackage, profile: GridProfile) =>
  VIEWS.map((view) => {
    const out = layout(pkg, profile, view);
    return { panes: out.panes, problems: out.problems, frozenEdges: out.frozenEdges };
  });

/** The saved bytes of `pkg`, read again: no cache holds any of its objects. */
function reopened(pkg: XlsxPackage): XlsxPackage {
  const read = readXlsx(saveXlsx(pkg));
  if (!read.ok) throw new Error('the saved workbook did not read');
  return read.pkg;
}

/** Lays out the warm and the reopened revision, and compares them. */
function expectFresh(pkg: XlsxPackage, step: string): void {
  for (const profile of PROFILES) {
    const warm = layout(pkg, profile).geometry.rows;
    const warmWindows = windows(pkg, profile);
    const cold = reopened(pkg);
    expect({ step, rows: answers(warm) }).toEqual({
      step,
      rows: answers(layout(cold, profile).geometry.rows),
    });
    expect({ step, windows: warmWindows }).toEqual({ step, windows: windows(cold, profile) });
  }
}

function edit(store: WorkbookDocumentStore, ...ops: WorkbookOp[]): void {
  const result = store.transact(ops);
  if (!result.ok) throw new Error(`the edit was refused: ${JSON.stringify(result)}`);
}

/** Lays out once in each profile, and gives the derivations and the reasons of full builds. */
function laidOut(pkg: XlsxPackage): {
  deltas: number;
  builds: number;
  reasons: Partial<Record<RowAxisRebuild, number>>;
  measured: number;
  cached: number;
} {
  probe.reset();
  reasons.reset();
  heights.reset();
  for (const profile of PROFILES) layout(pkg, profile);
  const w = probe.snapshot();
  return {
    deltas: w.rowAxisDeltas,
    builds: w.rowAxisBuilds,
    reasons: Object.fromEntries(reasons.rebuilds),
    measured: heights.measured,
    cached: heights.cached,
  };
}

const value = (ref: string, v: number | string): WorkbookOp => ({
  op: 'setCellValue',
  sheet: 'S',
  ref,
  value: typeof v === 'number' ? { type: 'number', value: v } : { type: 'string', value: v },
});

describe('a derived row axis', () => {
  test('an edit of cells derives the axis, and each step equals a fresh read', () => {
    const store = new WorkbookDocumentStore(workbook());
    expect(laidOut(store.package)).toMatchObject({ deltas: 0, builds: N });
    expectFresh(store.package, 'open');
    const steps: [string, WorkbookOp][] = [
      // A number in an unwrapped row with the default height.
      ['number', value('A2', 7)],
      // A longer text in a wrapped cell: row 7 grows.
      ['wrapped text', value('C7', `${LONG}${LONG}grown`)],
      // A value in a hidden row: the row keeps size 0.
      ['hidden row', value('A11', 3)],
      // An existing cell format with a larger font: row 15 grows, and no styles part is written.
      ['larger font', { op: 'setCellFormatIndex', sheet: 'S', ref: 'B15', index: 2 }],
      // A wrapped cell inside a merged range: the row does not fit it.
      ['merged text', value('D20', `${LONG}${LONG}`)],
      // A new shared string: the item list extends the previous one.
      ['new string', value('E50', 'a new text')],
      // A wrapped, larger text above the drawing of rows 41 to 45: the drawing moves down.
      ['above a drawing', { op: 'setCellFormatIndex', sheet: 'S', ref: 'C41', index: 3 }],
      ['drawing row text', value('C41', LONG)],
      // A row with `@ht` keeps its height.
      ['row with height', value('C5', LONG)],
      // A cleared wrapped cell: row 7 shrinks again.
      ['clear', { op: 'clearValues', sheet: 'S', ref: 'C7' }],
    ];
    for (const [step, op] of steps) {
      edit(store, op);
      const work = laidOut(store.package);
      expect({ step, deltas: work.deltas, builds: work.builds }).toEqual({
        step,
        deltas: N,
        builds: 0,
      });
      // Only the changed row is measured or read from the cache, in each profile. A hidden row
      // and a row with `@ht` need no height.
      const fixed = step === 'hidden row' || step === 'row with height';
      expect({ step, rows: work.measured + work.cached }).toEqual({ step, rows: fixed ? 0 : N });
      expectFresh(store.package, step);
    }
    // Undo and redo restore rows: each derives from the revision before it.
    for (const step of ['undo', 'undo', 'undo', 'redo', 'redo', 'undo']) {
      if (step === 'undo') store.undo();
      else store.redo();
      const work = laidOut(store.package);
      expect({ step, deltas: work.deltas, builds: work.builds }).toEqual({
        step,
        deltas: N,
        builds: 0,
      });
      expectFresh(store.package, step);
    }
  });

  test('an edit of what every row reads builds the axis in full, with its reason', () => {
    const store = new WorkbookDocumentStore(workbook());
    laidOut(store.package);
    const steps: [string, WorkbookOp, RowAxisRebuild][] = [
      ['merge', { op: 'mergeCells', sheet: 'S', ref: 'F60:G61' }, 'merges'],
      [
        'font size',
        { op: 'applyFormat', sheet: 'S', ref: 'B70', patch: { fontSize: 24 } },
        'styles',
      ],
      [
        'column width',
        { op: 'setColumnWidth', sheet: 'S', first: 3, last: 3, width: 20 },
        'columns',
      ],
      [
        'row height',
        { op: 'setRowHeight', sheet: 'S', first: 8, last: 8, height: 40 },
        'no-record',
      ],
      [
        'insert rows',
        { op: 'insertRows', sheet: 'S', start: 3, count: 2 } as WorkbookOp,
        'no-record',
      ],
    ];
    for (const [step, op, reason] of steps) {
      edit(store, op);
      const work = laidOut(store.package);
      expect({ step, deltas: work.deltas, builds: work.builds, reasons: work.reasons }).toEqual({
        step,
        deltas: 0,
        builds: N,
        reasons: { [reason]: N },
      });
      expectFresh(store.package, step);
      // The next edit of a cell derives from the full build.
      edit(store, value('A90', step.length));
      expect({ step, after: laidOut(store.package).deltas }).toEqual({ step, after: N });
      expectFresh(store.package, `${step}, then a value`);
    }
  });

  test('a new measurer builds in full, and two edits between layouts build from no axis', () => {
    const store = new WorkbookDocumentStore(workbook());
    laidOut(store.package);
    edit(store, value('A2', 1));
    edit(store, value('A3', 1));
    expect(laidOut(store.package)).toMatchObject({
      deltas: 0,
      builds: N,
      reasons: { 'no-previous-axis': N },
    });
    expectFresh(store.package, 'two edits');
  });
});

describe('the shared string items of a derived row axis', () => {
  /**
   * Strings `a` and `b`. Row 40 wraps a cell that names item 2, past the end of the table
   * (`x:c/@t="s"`, `CT_Cell`, ECMA-376 Part 1, 18.3.1.4): it shows no text until an append makes
   * item 2. Row 5 wraps the long item 1. Without `missing`, row 40 is left out.
   */
  function dangling(missing = true): XlsxPackage {
    const read = readXlsx(
      buildXlsx({
        sheets: [
          {
            name: 'S',
            rows:
              row(2, [c('A2', 1)]) +
              row(5, [c('C5', 1, { t: 's', s: 1 })]) +
              (missing ? row(40, [c('C40', 2, { t: 's', s: 1 })]) : ''),
            cols: '<cols><col min="3" max="3" width="10" customWidth="1"/></cols>',
          },
        ],
        strings: ['a', LONG],
        styles: { fonts: [LARGE_FONT], cellXfs: [WRAP, LARGE, LARGE_WRAP] },
      })
    );
    if (!read.ok) throw new Error('the workbook did not read');
    return read.pkg;
  }

  test('a row that names a missing item keeps the bound through a derivation', () => {
    const store = new WorkbookDocumentStore(dangling());
    layout(store.package, PRINT_PROFILE);
    // A number edit derives the axis; the bound of the full build stays.
    edit(store, value('A2', 2));
    reasons.reset();
    layout(store.package, PRINT_PROFILE);
    expect(Object.fromEntries(reasons.rebuilds)).toEqual({});
    // The append makes item 2, which row 40 names: the axis is built in full again.
    edit(store, value('E60', `${LONG}${LONG}`));
    reasons.reset();
    const warm = layout(store.package, PRINT_PROFILE).geometry.rows;
    expect(Object.fromEntries(reasons.rebuilds)).toEqual({ 'shared-strings': 1 });
    expect(answers(warm)).toEqual(
      answers(layout(reopened(store.package), PRINT_PROFILE).geometry.rows)
    );
  });

  test('a table replaced other than by an append builds in full', () => {
    // Every row names an item of the table, so only the proof of the append refuses.
    const before = dangling(false);
    layout(before, PRINT_PROFILE);
    // The same table with its two items in the other order, from another workbook: item 1 of
    // row 5 is now the short text.
    const swapped = readXlsx(
      buildXlsx({
        sheets: [{ name: 'S', rows: row(1, [c('A1', 0, { t: 's' })]) }],
        strings: [LONG, 'a'],
      })
    );
    if (!swapped.ok) throw new Error('the workbook did not read');
    const sst = workbookIndex(before)!.sharedStringsPart!;
    const result = applyOps(
      before,
      [
        { op: 'restoreParts', parts: [{ partName: sst, part: swapped.pkg.parts.get(sst)! }] },
        value('A2', 3),
      ],
      true
    );
    if (!result.ok) throw new Error('the edit was refused');
    reasons.reset();
    const warm = layout(result.pkg, PRINT_PROFILE).geometry.rows;
    expect(Object.fromEntries(reasons.rebuilds)).toEqual({ 'shared-strings': 1 });
    expect(answers(warm)).toEqual(
      answers(layout(reopened(result.pkg), PRINT_PROFILE).geometry.rows)
    );
  });
});

describe('the records of a derived row axis', () => {
  test('wrapped text past the measurement budget builds in full, as a fresh read', () => {
    // Two rows of wrapped text that spend the whole budget, then a short wrapped cell: a full
    // build takes its lines from its length (`row-height.ts`), so a derivation that measured it
    // alone would differ.
    const long = 'x'.repeat(Math.ceil(WRAP_MEASURE_BUDGET_CHARS / 2));
    const short = 'il '.repeat(100);
    const read = readXlsx(
      buildXlsx({
        sheets: [
          {
            name: 'S',
            rows:
              row(1, [c('A1', long, { s: 1 })]) +
              row(2, [c('A2', long, { s: 1 })]) +
              row(3, [c('A3', short, { s: 1 })]),
          },
        ],
        // A shared string table, so the new text appends an item to it.
        strings: ['seed'],
        styles: { cellXfs: [WRAP] },
      })
    );
    if (!read.ok) throw new Error('the workbook did not read');
    const store = new WorkbookDocumentStore(read.pkg);
    layout(store.package, PRINT_PROFILE);
    edit(store, value('A3', `${short}il`));
    reasons.reset();
    const warm = layout(store.package, PRINT_PROFILE).geometry.rows;
    expect(Object.fromEntries(reasons.rebuilds)).toEqual({ 'wrap-budget': 1 });
    const cold = layout(reopened(store.package), PRINT_PROFILE).geometry.rows;
    expect([0, 1, 2, 3].map((r) => warm.sizeOf(r))).toEqual(
      [0, 1, 2, 3].map((r) => cold.sizeOf(r))
    );
  }, 60_000);

  test('a zoom whose pixel is no binary fraction of a point builds in full, as a fresh read', () => {
    // At 125 percent, 120 pixels per inch: a pixel is 0.6 point.
    const zoomed = zoomProfile(1.25);
    const store = new WorkbookDocumentStore(workbook());
    layout(store.package, zoomed);
    edit(store, value('C7', `${LONG}${LONG}`));
    reasons.reset();
    probe.reset();
    const warm = layout(store.package, zoomed).geometry.rows;
    expect(Object.fromEntries(reasons.rebuilds)).toEqual({ inexact: 1 });
    expect(probe.snapshot().rowAxisDeltas).toBe(0);
    expect(answers(warm)).toEqual(answers(layout(reopened(store.package), zoomed).geometry.rows));
  });

  test('at any zoom, an edit that keeps every row size reuses the axis and reads one row', () => {
    // 110, 125 and 140 percent: a pixel is no binary fraction of a point, so the axis is inexact;
    // 150 percent is exact. Row 1 has `@ht`, so the axis has a segment of an inexact size.
    for (const zoom of [1.1, 1.25, 1.4, 1.5]) {
      const profile = zoomProfile(zoom);
      for (const n of [64, 512]) {
        const rows = Array.from({ length: n }, (_, i) =>
          row(i + 1, [c(`A${i + 1}`, i + 1)], i === 0 ? 'ht="14" customHeight="1"' : '')
        ).join('');
        const read = readXlsx(
          buildXlsx({
            sheets: [{ name: 'S', rows }],
            styles: { fonts: [LARGE_FONT], cellXfs: [WRAP, LARGE, LARGE_WRAP] },
          })
        );
        if (!read.ok) throw new Error('the workbook did not read');
        const store = new WorkbookDocumentStore(read.pkg);
        const before = layout(store.package, profile).geometry.rows;
        edit(store, value('A3', 88));
        probe.reset();
        reasons.reset();
        heights.reset();
        const after = layout(store.package, profile).geometry.rows;
        const where = { zoom, n };
        // The same axis object: no block is rebuilt, and no other row is read.
        expect({ where, same: after === before }).toEqual({ where, same: true });
        expect({
          where,
          deltas: probe.snapshot().rowAxisDeltas,
          builds: probe.snapshot().rowAxisBuilds,
        }).toEqual({ where, deltas: 1, builds: 0 });
        expect({ where, rows: heights.measured + heights.cached }).toEqual({ where, rows: 1 });
        expect({ where, reasons: Object.fromEntries(reasons.rebuilds) }).toEqual({
          where,
          reasons: {},
        });
        expect({ where, a: answers(after) }).toEqual({
          where,
          a: answers(layout(reopened(store.package), profile).geometry.rows),
        });
        // A row that grows at an inexact zoom still builds in full: the large font of format 3.
        edit(store, { op: 'setCellFormatIndex', sheet: 'S', ref: 'A4', index: 3 });
        reasons.reset();
        const grown = layout(store.package, profile).geometry.rows;
        expect({ where, reasons: Object.fromEntries(reasons.rebuilds) }).toEqual({
          where,
          reasons: zoom === 1.5 ? {} : { inexact: 1 },
        });
        expect({ where, a: answers(grown) }).toEqual({
          where,
          a: answers(layout(reopened(store.package), profile).geometry.rows),
        });
      }
    }
  });

  test('a released previous revision is a miss, and the full build equals a fresh read', async () => {
    // The previous revision lives only in this function: no history keeps it.
    const prepare = () => {
      const before = workbook();
      layout(before, PRINT_PROFILE);
      const result = applyOps(before, [value('C7', `${LONG}${LONG}`)]);
      if (!result.ok) throw new Error('the edit was refused');
      const part = xmlPartOf(before, workbookIndex(before)!.sheets[0]!.partName)!;
      return { next: result.pkg, old: new WeakRef(part) };
    };
    const { next, old } = prepare();
    for (let i = 0; i < 20 && old.deref(); i += 1) {
      await new Promise((resolve) => setTimeout(resolve, 1));
      Bun.gc(true);
    }
    expect(old.deref()).toBeUndefined();
    reasons.reset();
    probe.reset();
    const warm = layout(next, PRINT_PROFILE).geometry.rows;
    expect(Object.fromEntries(reasons.rebuilds)).toEqual({ released: 1 });
    expect(probe.snapshot().rowAxisDeltas).toBe(0);
    expect(answers(warm)).toEqual(answers(layout(reopened(next), PRINT_PROFILE).geometry.rows));
  });

  test('a shipped build keeps no count and no record of the reasons', async () => {
    const build = async (entry: string, shipping: boolean) => {
      const r = await Bun.build({
        entrypoints: [`${import.meta.dir}/../${entry}`],
        target: 'browser',
        format: 'esm',
        minify: { syntax: true, whitespace: false, identifiers: false },
        define: shipping ? { __XLSX_SHIPPING__: 'true' } : {},
      });
      if (!r.success) throw new Error('the build failed');
      return (await Promise.all(r.outputs.map((o) => o.text()))).join('\n');
    };
    for (const entry of ['row-axis-delta.ts', 'axis.ts']) {
      const [shipped, development] = [await build(entry, true), await build(entry, false)];
      for (const pattern of [/countWork\(/, /rebuilds\.set\(/]) {
        const name = `${entry} ${String(pattern)}`;
        expect({ name, shipped: pattern.test(shipped) }).toEqual({ name, shipped: false });
        if (entry === 'row-axis-delta.ts' || String(pattern).includes('countWork'))
          expect({ name, development: pattern.test(development) }).toEqual({
            name,
            development: true,
          });
      }
    }
  }, 60_000);
});
