// One-factor scaling of unrelated content (change `workbook-action-performance`, task 4.2). A
// fixed edit, clear, undo and redo in rows 1 to 20, and a fixed window over them, must do the same
// work when one unrelated dimension of the workbook grows fourfold: rows, worksheets, shared
// strings, formatted blank cells, formulas, drawings, row groups, hidden rows, merged ranges,
// conditional formatting rules and column records. Each dimension grows alone: every workbook
// holds the same far rows, and a dimension changes only its own feature on them, or adds rows of
// its own for the rows dimension. A count of each dimension from the parts of the workbook proves
// that only the varied one changes. The first actions after open build the item lists once;
// those builds may grow with the cells, and the checks after them may not. Two copies stay linear
// and are named: the row references of `x:sheetData` and the item list of a new shared string.
// The growth of each dimension is exact. Before each count is accepted, the window of the edited
// workbook equals the window of its saved bytes read again.
//
// The content, by ECMA-376 Part 1: `x:row` (`CT_Row`, 18.3.1.73) with `@hidden` and
// `@outlineLevel`, `x:c` (`CT_Cell`, 18.3.1.4) with `@s` and no value, `x:f` (`CT_CellFormula`,
// 18.3.1.40), `x:si` (`CT_Rst`, 18.4.8), `x:mergeCell` (`CT_MergeCell`, 18.3.1.54),
// `x:conditionalFormatting` (`CT_ConditionalFormatting`, 18.3.1.18), `x:col` (`CT_Col`,
// 18.3.1.13) and `xdr:twoCellAnchor` (`CT_TwoCellAnchor`, 20.5.2.33).

import { beforeAll, describe, expect, test } from 'bun:test';
import { buildXlsx, c, row, type FixtureSheet } from '../../../../../scripts/fixtures/builder.ts';
import { readXlsx, type XlsxPackage } from '../../store/package/package.ts';
import { serializeXmlPart } from '../../store/package-write/serialize.ts';
import { workbookIndex } from '../../store/workbook/workbook-index.ts';
import { saveXlsx } from '../../store/package-write/save.ts';
import { WorkbookDocumentStore } from '../../store/store/document-store.ts';
import type { WorkbookOp } from '../../store/store/ops.ts';
import { workProbeTestRecorder } from '../../store/work-probe.ts';
import { sheetIndexTestRecorder } from '../../store/workbook/sheet-index.ts';
import { PRINT_PROFILE } from '../../layout/metrics.ts';
import { rowHeightTestRecorder } from '../../layout/row-height.ts';
import { layoutSheet } from '../../layout/sheet-layout.ts';
import type { TextMeasurer } from '../../layout/text/measurer.ts';
import { substituteMeasurer } from '../../layout/__tests__/test-fonts.ts';

let measurer: TextMeasurer;
beforeAll(async () => {
  measurer = await substituteMeasurer();
});

const DIMENSIONS = [
  'rows',
  'sheets',
  'strings',
  'blanks',
  'formulas',
  'drawings',
  'groups',
  'hidden',
  'merges',
  'rules',
  'columns',
] as const;
type Dimension = (typeof DIMENSIONS)[number];

const PNG = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
const anchor = (id: number, r: number): string =>
  `<xdr:twoCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${r}` +
  '</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>2</xdr:col><xdr:colOff>0' +
  `</xdr:colOff><xdr:row>${r + 1}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:pic>` +
  `<xdr:nvPicPr><xdr:cNvPr id="${id}" name="Picture ${id}"/><xdr:cNvPicPr/></xdr:nvPicPr>` +
  '<xdr:blipFill><a:blip r:embed="rIdImg1"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>' +
  '<xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>' +
  '<xdr:clientData/></xdr:twoCellAnchor>';

/** The far rows that every workbook holds, at both scales: each dimension changes only its own
 * feature on them, or adds rows of its own. */
const FAR_ROWS = 200;

/** The workbook with `dimension` at `scale` (1 or 4): 50 unrelated items for each unit. */
function workbook(dimension: Dimension, scale: number): XlsxPackage {
  const n = 50 * scale;
  const near: string[] = [];
  for (let r = 1; r <= 20; r += 1) near.push(row(r, [c(`A${r}`, r), c(`B${r}`, 0, { t: 's' })]));
  const far: string[] = [];
  for (let i = 0; i < FAR_ROWS; i += 1) {
    const r = 1000 + 2 * i;
    // The first `n` far rows carry the item of the dimension; the others stay plain.
    const item = i < n ? dimension : undefined;
    const cell =
      item === 'strings'
        ? c(`A${r}`, i + 1, { t: 's' })
        : item === 'formulas'
          ? c(`A${r}`, i, { f: `B${r}+1` })
          : c(`A${r}`, i);
    // Every far row has a blank cell in C; the blanks dimension only formats it.
    const blank = [item === 'blanks' ? `<c r="C${r}" s="1"/>` : `<c r="C${r}"/>`];
    const attrs =
      item === 'groups' ? 'outlineLevel="1"' : item === 'hidden' ? 'hidden="1"' : undefined;
    far.push(row(r, [cell, ...blank], attrs));
  }
  // The rows dimension adds rows of its own, below the far rows.
  if (dimension === 'rows')
    for (let i = 0; i < n; i += 1) {
      const r = 2000 + 2 * i;
      far.push(row(r, [c(`A${r}`, i)]));
    }
  const sheet: FixtureSheet = {
    name: 'S',
    rows: near.join('') + far.join(''),
    ...(dimension === 'merges'
      ? { merges: Array.from({ length: n }, (_, i) => `A${1000 + 2 * i}:B${1000 + 2 * i}`) }
      : {}),
    ...(dimension === 'drawings'
      ? {
          drawing: {
            anchors: Array.from({ length: n }, (_, i) => anchor(i + 2, 1000 + 3 * i)).join(''),
            images: [
              { relId: 'rIdImg1', name: 'image1.png', bytes: PNG, contentType: 'image/png' },
            ],
          },
        }
      : {}),
    ...(dimension === 'rules'
      ? {
          afterMerges: Array.from(
            { length: n },
            (_, i) =>
              `<conditionalFormatting sqref="D${1000 + i}"><cfRule type="cellIs" dxfId="0" ` +
              `priority="${i + 1}" operator="greaterThan"><formula>5</formula></cfRule>` +
              '</conditionalFormatting>'
          ).join(''),
        }
      : {}),
    ...(dimension === 'columns'
      ? {
          cols: `<cols>${Array.from(
            { length: n },
            (_, i) => `<col min="${100 + i}" max="${100 + i}" width="12" customWidth="1"/>`
          ).join('')}</cols>`,
        }
      : {}),
  };
  const sheets: FixtureSheet[] = [sheet];
  if (dimension === 'sheets')
    for (let k = 0; k < 3 * scale; k += 1)
      sheets.push({
        name: `X${k}`,
        rows: Array.from({ length: 50 }, (_, r) => row(r + 1, [c(`A${r + 1}`, r)])).join(''),
      });
  const strings = [
    's0',
    ...(dimension === 'strings' ? Array.from({ length: n }, (_, i) => `t${i}`) : []),
  ];
  const read = readXlsx(
    buildXlsx({
      sheets,
      strings,
      styles: {
        cellXfs: ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'],
        dxfs: ['<dxf><font><b/></font></dxf>'],
      },
    })
  );
  if (!read.ok) throw new Error('the workbook did not read');
  return read.pkg;
}

const probe = workProbeTestRecorder();
const heights = rowHeightTestRecorder();
const builds = sheetIndexTestRecorder();
const VIEW = { width: 400, height: 300, scrollX: 0, scrollY: 0 };

const window = (pkg: XlsxPackage) => {
  const out = layoutSheet(pkg, 'S', VIEW, { measurer, profile: PRINT_PROFILE });
  if (!out) throw new Error('no sheet S');
  return { panes: out.panes, problems: out.problems, total: out.geometry.rows.offsetOf(40) };
};

const value = (ref: string, v: number | string): WorkbookOp => ({
  op: 'setCellValue',
  sheet: 'S',
  ref,
  value: typeof v === 'number' ? { type: 'number', value: v } : { type: 'string', value: v },
});

type Step = Readonly<Record<string, number>>;

/** The work of each action and of the window layout after it, and the checked answers. */
function run(pkg: XlsxPackage): Record<string, Step> {
  const store = new WorkbookDocumentStore(pkg);
  window(store.package);
  const steps: Record<string, Step> = {};
  const step = (name: string, act: () => boolean) => {
    probe.reset();
    heights.reset();
    builds.reset();
    expect({ name, ok: act() }).toEqual({ name, ok: true });
    const shown = window(store.package);
    steps[name] = {
      ...probe.snapshot(),
      rowsMeasured: heights.measured,
      rowsCached: heights.cached,
      sheetIndexBuilds: builds.builds,
      sheetIndexCells: builds.cells,
    };
    // The answer is right before its count is accepted.
    const read = readXlsx(saveXlsx(store.package));
    if (!read.ok) throw new Error('the saved workbook did not read');
    expect({ name, shown }).toEqual({ name, shown: window(read.pkg) });
  };
  // The first actions after open build the item lists of the sheet.
  step('cold commit', () => store.transact([value('A2', 5)]).ok);
  step('cold clear', () => store.transact([{ op: 'clearValues', sheet: 'S', ref: 'A6' }]).ok);
  step('cold text', () => store.transact([value('D2', 'warm')]).ok);
  step('commit', () => store.transact([value('A3', 7)]).ok);
  step('text', () => store.transact([value('C3', 'a new text')]).ok);
  step('clear', () => store.transact([{ op: 'clearValues', sheet: 'S', ref: 'A4:B5' }]).ok);
  step('undo', () => store.undo().ok);
  step('redo', () => store.redo().ok);
  return steps;
}

/** The counters of each step that differ between the two runs. */
function grows(small: Record<string, Step>, large: Record<string, Step>): Record<string, string[]> {
  const out: Record<string, string[]> = {};
  for (const [name, s] of Object.entries(small)) {
    const keys = Object.keys(s).filter((k) => s[k] !== large[name]![k]);
    if (keys.length > 0) out[name] = keys.sort();
  }
  return out;
}

/**
 * The work that grows with each dimension, exactly. The cold steps build the item lists and the
 * formula flags from every cell once, the text index from every shared string once, and the
 * first formula scan reads every child of the worksheet root and every worksheet once. Each edit
 * copies the row references of `x:sheetData` and the child references of the worksheet root
 * (`childNodesCopied`): one for each row, and one for each `x:conditionalFormatting`. A new text
 * copies the item list of the shared string table (`sharedStringItemsCopied`). These are
 * reference copies, which visit no element. Formatted blank cells, drawings, row groups and
 * hidden rows grow nothing.
 */
const COLD_LISTS = [
  'arrayRangesVisits',
  'blockedCellsVisits',
  'formulaScanElements',
  'masterCellsVisits',
];
const EVERY_STEP = [
  'cold commit',
  'cold clear',
  'cold text',
  'commit',
  'text',
  'clear',
  'undo',
  'redo',
];
/** The cold builds over the cells: the formula ranges, the formula scan and the masters. */
const CELL_LISTS = {
  'cold commit': ['arrayRangesVisits', 'formulaScanElements'],
  'cold clear': ['blockedCellsVisits', 'masterCellsVisits'],
};
const ROOT_SCAN = { 'cold commit': ['formulaScanElements'] };
function allowed(dimension: Dimension): Record<string, string[]> {
  switch (dimension) {
    case 'rows':
      return {
        ...CELL_LISTS,
        'cold commit': ['arrayRangesVisits', 'childNodesCopied', 'formulaScanElements'],
        'cold text': ['childNodesCopied'],
        commit: ['childNodesCopied'],
        text: ['childNodesCopied'],
      };
    case 'sheets':
      return { 'cold commit': ['formulaScanElements', 'formulaScans'] };
    case 'strings':
      return {
        'cold text': ['sharedStringIndexItems', 'sharedStringItemsCopied'],
        text: ['sharedStringItemsCopied'],
      };
    case 'formulas':
    case 'merges':
    case 'columns':
      return ROOT_SCAN;
    case 'rules':
      return Object.fromEntries(
        EVERY_STEP.map((name) => [
          name,
          name === 'cold commit'
            ? ['childNodesCopied', 'formulaScanElements']
            : ['childNodesCopied'],
        ])
      );
    case 'blanks':
    case 'drawings':
    case 'groups':
    case 'hidden':
      return {};
  }
}

/**
 * The count of each dimension in a workbook, from the text of its parts: the rows of worksheet
 * `S`, the worksheets, the shared string items, the formatted blank cells, the formulas, the
 * drawing anchors, the grouped rows, the hidden rows, the merged ranges, the rules and the
 * column records.
 */
function profile(pkg: XlsxPackage): Record<Dimension, number> {
  const index = workbookIndex(pkg)!;
  const textOf = (name: string | undefined) => {
    const part = name ? pkg.parts.get(name) : undefined;
    return part?.kind === 'xml' ? serializeXmlPart(part.xml) : '';
  };
  const sheet = textOf(index.sheets.find((s) => s.name === 'S')?.partName);
  const drawings = [...pkg.parts.keys()].filter((n) => n.includes('/drawings/drawing'));
  const count = (text: string, re: RegExp) => text.match(re)?.length ?? 0;
  return {
    rows: count(sheet, /<row /g),
    sheets: index.sheets.length,
    strings: count(textOf(index.sharedStringsPart), /<si>/g),
    blanks: count(sheet, /<c r="[A-Z]+\d+" s="1"\/>/g),
    formulas: count(sheet, /<f>/g),
    drawings: drawings.reduce((sum, n) => sum + count(textOf(n), /<xdr:twoCellAnchor>/g), 0),
    groups: count(sheet, /outlineLevel="/g),
    hidden: count(sheet, /<row [^>]*hidden="1"/g),
    merges: count(sheet, /<mergeCell /g),
    rules: count(sheet, /<cfRule /g),
    columns: count(sheet, /<col /g),
  };
}

/** The cells of worksheet `S`. */
function cellsOf(pkg: XlsxPackage): number {
  const entry = workbookIndex(pkg)!.sheets.find((s) => s.name === 'S');
  const part = entry?.partName ? pkg.parts.get(entry.partName) : undefined;
  return part?.kind === 'xml' ? (serializeXmlPart(part.xml).match(/<c r="/g)?.length ?? 0) : 0;
}

describe('each dimension varies alone', () => {
  for (const dimension of DIMENSIONS)
    test(`${dimension}: only its own count changes`, () => {
      const [small, large] = [profile(workbook(dimension, 1)), profile(workbook(dimension, 4))];
      const changed = DIMENSIONS.filter((d) => small[d] !== large[d]);
      expect(changed).toEqual([dimension]);
      // Only the rows dimension adds cells to worksheet S.
      const [few, many] = [cellsOf(workbook(dimension, 1)), cellsOf(workbook(dimension, 4))];
      expect(many - few).toBe(dimension === 'rows' ? 150 : 0);
      // 50 items for each unit of scale, or 3 worksheets: 150 more items, or 9 more worksheets.
      expect(large[dimension] - small[dimension]).toBe(dimension === 'sheets' ? 9 : 150);
    });
});

describe('the work of a fixed edit does not grow with unrelated content', () => {
  for (const dimension of DIMENSIONS)
    test(`${dimension}: only the named copies and the cold item list builds grow`, () => {
      const small = run(workbook(dimension, 1));
      const large = run(workbook(dimension, 4));
      const actual = grows(small, large);
      expect(actual).toEqual(allowed(dimension));
      // Undo, redo and a clear after the first one grow with no dimension but the root copy.
      if (dimension !== 'rules')
        for (const name of ['clear', 'undo', 'redo']) expect(actual[name]).toBeUndefined();
      // A cold build is the only step that visits every cell of a list.
      for (const name of ['commit', 'text', 'clear', 'undo', 'redo'])
        for (const k of COLD_LISTS)
          expect({ name, k, v: large[name]![k] }).toEqual({ name, k, v: small[name]![k] });
    });
});
