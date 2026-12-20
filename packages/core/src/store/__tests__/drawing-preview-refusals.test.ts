// Structural refusals around charts, chart sheets, and diagrams (change `workbook-diagrams`,
// task 1.4). Until every reference and anchor that an edit moves has a tested typed
// transformation, a structural edit or a sheet rename or delete that could invalidate a chart
// reference is refused before any change, and the package stays as it was. The edits that have
// a tested transformation (a sheet move, a sheet add, a resize of cells under a two-cell anchor)
// go through and keep every chart and diagram part, and undo restores the package.

import { describe, expect, test } from 'bun:test';
import {
  chartFrame,
  chartSpace,
  DRAWING_PREVIEW_CASES,
  drawingPreviewCase,
  numRef,
  pts,
  PREVIEW_RELS,
  relsXml,
  ser,
  twoCell,
} from '../../../../../scripts/fixtures/drawing-preview-cases.ts';
import { c, row, type FixtureWorkbook } from '../../../../../scripts/fixtures/builder.ts';
import { packageFingerprints, type XlsxPackage } from '../package/package.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import type { WorkbookOp } from '../store/ops.ts';
import { chartLinkedParts } from '../structure/chart-links.ts';
import { open } from './structure-helpers.ts';

const plain = (name: string) => ({ name, rows: row(1, [c('A1', 1)]) });

/** A case with one more worksheet, `Other`, that holds no drawing. */
const withOther = (wb: FixtureWorkbook): FixtureWorkbook => ({
  ...wb,
  sheets: [...wb.sheets, plain('Other')],
});

/** The edits that can move or rename a reference that a chart holds. */
const moving = (sheet: string): WorkbookOp[] => [
  { op: 'insertRows', sheet, start: 2, count: 1 },
  { op: 'deleteRows', sheet, start: 3, count: 1 },
  { op: 'insertColumns', sheet, start: 2, count: 1 },
  { op: 'deleteColumns', sheet, start: 3, count: 1 },
  { op: 'renameSheet', sheet, name: 'Renamed' },
  { op: 'deleteSheet', sheet },
];

/**
 * The edits with a tested transformation: no reference or anchor moves out of its cells. The
 * move takes the sheet to the other end of the list, so it is never a no-op.
 */
const safe = (sheet: string, sheets: readonly string[]): WorkbookOp[] => [
  { op: 'moveSheet', sheet, index: sheets.indexOf(sheet) === 0 ? sheets.length - 1 : 0 },
  { op: 'addSheet', name: 'Added', index: 0 },
  { op: 'setColumnWidth', sheet, first: 5, last: 6, width: 20 },
  { op: 'setRowHeight', sheet, first: 2, last: 3, height: 30 },
];

/** The fingerprints of the drawing, chart, chart sheet, diagram, and unknown parts. */
function drawingPrints(pkg: XlsxPackage): Map<string, string> {
  const out = new Map<string, string>();
  for (const [name, print] of packageFingerprints(pkg))
    if (/\/(drawings|charts|chartsheets|diagrams|custom)\//.test(name)) out.set(name, print);
  return out;
}

/** Apply `op` and check that a refusal leaves the store as it was. */
function attempt(wb: FixtureWorkbook, op: WorkbookOp) {
  const store = new WorkbookDocumentStore(open(wb));
  const before = store.package;
  const revision = store.revision;
  const r = store.transact([op]);
  if (!r.ok) {
    expect(store.package).toBe(before);
    expect(store.revision).toBe(revision);
  }
  return { store, before, r };
}

const CHART_CASES = DRAWING_PREVIEW_CASES.filter((x) => x.name !== 'diagram');

describe.each(CHART_CASES.map((x) => [x.name, x] as const))(
  'with the chart case %s',
  (_name, chartCase) => {
    const wb = withOther(chartCase.workbook());
    const sheets = wb.sheets.map((s) => s.name);

    test.each(sheets)('an edit that moves a reference on %s is refused', (sheet) => {
      for (const op of moving(sheet)) {
        const { r } = attempt(wb, op);
        expect(r.ok).toBe(false);
        if (!r.ok) {
          expect(r.rejection.code).toBe('structure-blocked');
          expect(r.rejection.about).toEqual({ kind: 'chart' });
        }
      }
    });

    test.each(sheets)('an edit with a tested transformation on %s keeps the charts', (sheet) => {
      for (const op of safe(sheet, sheets)) {
        const { store, before, r } = attempt(wb, op);
        // The drawing of this case links a binary part of an unknown type: the scan cannot read
        // it, so a sheet move, which can change a range across sheets, is refused
        // (`drawing-link-refusals.test.ts`).
        if (chartCase.name === 'unknown-extension' && op.op === 'moveSheet') {
          expect(r.ok).toBe(false);
          if (!r.ok) expect(r.rejection.subject).toContain('/xl/custom/item1.bin');
          continue;
        }
        expect(r.ok).toBe(true);
        expect(store.revision).toBe(1);
        expect(drawingPrints(store.package)).toEqual(drawingPrints(before));
        expect(store.undo().ok).toBe(true);
        expect(packageFingerprints(store.package)).toEqual(packageFingerprints(before));
      }
    });
  }
);

describe('the chart sheet', () => {
  const wb = drawingPreviewCase('chart-sheet').workbook();

  test('refuses a rename and a delete of the chart sheet itself', () => {
    for (const op of [
      { op: 'renameSheet', sheet: 'Chart1', name: 'Renamed' },
      { op: 'deleteSheet', sheet: 'Chart1' },
    ] as const) {
      const { r } = attempt(wb, op);
      expect(r.ok).toBe(false);
    }
  });
});

describe('a diagram', () => {
  const wb = withOther(drawingPreviewCase('diagram').workbook());

  test('refuses an edit that moves the cells of its own sheet', () => {
    for (const op of moving('Data').filter((o) => o.op !== 'renameSheet')) {
      const { r } = attempt(wb, op);
      expect(r.ok).toBe(false);
    }
  });

  test('refuses nothing on another sheet: its data model holds no reference', () => {
    for (const op of [...moving('Other'), ...safe('Data', ['Data', 'Other'])]) {
      const { store, before, r } = attempt(wb, op);
      expect(r.ok).toBe(true);
      expect(drawingPrints(store.package)).toEqual(drawingPrints(before));
    }
  });
});

describe('a chart part that its content type does not name', () => {
  const chart = chartSpace(
    `<c:lineChart><c:grouping val="standard"/>${ser(0, `<c:val>${numRef('Data!$B$2:$B$5', 4, pts([[0, 1]]))}</c:val>`)}<c:axId val="1"/><c:axId val="2"/></c:lineChart>`
  );
  /** `Data` holds the values; the drawing of `Other` holds the chart, with the default type. */
  const wb = (relType: string = PREVIEW_RELS.chart, body: Uint8Array = chart): FixtureWorkbook => ({
    sheets: [
      plain('Data'),
      { ...plain('Other'), drawing: { anchors: twoCell([1, 1], [6, 10], chartFrame(2, 'rId1')) } },
    ],
    extraParts: [
      [
        '/xl/drawings/_rels/drawing2.xml.rels',
        '',
        relsXml([['rId1', relType, '../charts/chart1.xml']]),
      ],
      ['/xl/charts/chart1.xml', '', body],
    ],
  });

  test('is found by its relationship type, and refuses an edit of the sheet that it names', () => {
    for (const op of moving('Data')) {
      const { r } = attempt(wb(), op);
      expect(r.ok).toBe(false);
      if (!r.ok)
        expect(r.rejection).toMatchObject({
          subject: '/xl/charts/chart1.xml',
          about: { kind: 'chart' },
        });
    }
  });

  test('the scan takes internal chart relationships only', () => {
    expect(chartLinkedParts(open(wb()))).toEqual(['/xl/charts/chart1.xml']);
    expect(chartLinkedParts(open(wb(PREVIEW_RELS.unknown)))).toEqual([]);
    const external: FixtureWorkbook = {
      ...wb(),
      extraParts: [
        [
          '/xl/drawings/_rels/drawing2.xml.rels',
          '',
          relsXml([['rId1', PREVIEW_RELS.chart, 'https://example.invalid/chart1.xml', true]]),
        ],
      ],
    };
    expect(chartLinkedParts(open(external))).toEqual([]);
  });

  test('refuses a rename of an added sheet that the chart names, and allows one it does not', () => {
    const named = chartSpace(
      `<c:lineChart>${ser(0, `<c:val>${numRef('Added!$A$1:$A$2', 2, pts([[0, 1]]))}</c:val>`)}</c:lineChart>`
    );
    for (const [body, ok] of [
      [chart, true],
      [named, false],
    ] as const) {
      const store = new WorkbookDocumentStore(open(wb(PREVIEW_RELS.chart, body)));
      expect(store.transact([{ op: 'addSheet', name: 'Added', index: 2 }]).ok).toBe(true);
      expect(store.transact([{ op: 'renameSheet', sheet: 'Added', name: 'Later' }]).ok).toBe(ok);
    }
  });
});

describe('a chart anchor that keeps its size in points', () => {
  test('refuses a resize of the cells under it', () => {
    const base = drawingPreviewCase('unknown-extension').workbook();
    const wb: FixtureWorkbook = {
      ...base,
      sheets: [
        {
          ...base.sheets[0]!,
          drawing: {
            anchors: twoCell([4, 1], [10, 16], chartFrame(2, 'rId1'), ' editAs="oneCell"'),
          },
        },
      ],
    };
    const { r } = attempt(wb, {
      op: 'setColumnWidth',
      sheet: 'Data',
      first: 5,
      last: 6,
      width: 20,
    });
    expect(r.ok).toBe(false);
    if (!r.ok) expect(r.rejection).toMatchObject({ code: 'resize-anchor', subject: 'Chart 2' });
  });
});
