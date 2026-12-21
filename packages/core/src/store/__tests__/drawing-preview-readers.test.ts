// The stored preview readers of charts, chart sheets, and diagrams (change `workbook-diagrams`,
// task 1.3) over the synthetic cases of task 1.2 (`scripts/fixtures/drawing-preview-cases.ts`).

import { describe, expect, test } from 'bun:test';
import {
  chartWorkbook,
  drawingPreviewCase,
  numRef,
  pts,
  ser,
  chartSpace,
  salesBars,
  PREVIEW_RELS,
} from '../../../../../scripts/fixtures/drawing-preview-cases.ts';
import type { FixtureWorkbook } from '../../../../../scripts/fixtures/builder.ts';
import { xmlPartOf, type XlsxPackage } from '../package/package.ts';
import type { Element } from '../package/tree.ts';
import {
  chartPreview,
  chartSheetFrames,
  diagramPreview,
  DrawingPreviewCache,
  graphicFrameTarget,
  isRefusal,
  type ChartPreview,
  type DiagramPreview,
  type FrameTarget,
} from '../drawing-preview/index.ts';
import { open } from './structure-helpers.ts';

const DRAWING = '/xl/drawings/drawing1.xml';
const enc = new TextEncoder();

/** Every `xdr:graphicFrame` of a drawing part, in document order, through wrappers. */
function frames(pkg: XlsxPackage, part = DRAWING): Element[] {
  const out: Element[] = [];
  const walk = (el: Element, depth: number) => {
    for (const c of el.children) {
      if (c.type !== 'element' || depth > 6) continue;
      if (c.local === 'graphicFrame') out.push(c);
      else walk(c, depth + 1);
    }
  };
  walk(xmlPartOf(pkg, part)!.root, 0);
  return out;
}

const targets = (pkg: XlsxPackage, part = DRAWING): FrameTarget[] =>
  frames(pkg, part).map((f) => graphicFrameTarget(pkg, part, f));

function chartOf(pkg: XlsxPackage, cache: DrawingPreviewCache, i = 0): ChartPreview {
  const t = targets(pkg)[i]!;
  if (isRefusal(t) || t.kind !== 'chart') throw new Error(`frame ${i} is not a chart`);
  const p = chartPreview(cache, t.chart);
  if (isRefusal(p)) throw new Error(`chart ${i}: ${p.reason}`);
  return p;
}

const caseOf = (name: string) => open(drawingPreviewCase(name).workbook());

describe('a stored chart preview', () => {
  test('keeps sparse points by index: a gap is not a zero, and an empty text is not a gap', () => {
    const pkg = caseOf('chart-frame');
    const chart = chartOf(pkg, new DrawingPreviewCache());
    expect(chart.freshness).toBe('stored');
    expect(chart.groups).toEqual(['barChart']);
    expect(chart.title).toBe('Sales by region');
    expect(chart.plotVisibleOnly).toBe(true);
    expect(chart.blanksAs).toBe('gap');
    expect(chart.series).toHaveLength(2);
    const [sales, plan] = chart.series;
    expect(sales!.name).toMatchObject({ source: 'cache', formula: 'Data!$B$1' });
    expect(sales!.name!.points).toEqual([{ idx: 0, value: 'Sales' }]);
    expect(sales!.categories!.points).toEqual([
      { idx: 0, value: 'North' },
      { idx: 1, value: '' },
      { idx: 2, value: 'South' },
      { idx: 3, value: 'West' },
    ]);
    expect(sales!.values).toMatchObject({ source: 'cache', formula: 'Data!$B$2:$B$5', count: 4 });
    // Index 2 has no stored point: a gap. Index 1 stores 0.
    expect(sales!.values!.points).toEqual([
      { idx: 0, value: 10 },
      { idx: 1, value: 0 },
      { idx: 3, value: 40 },
    ]);
    expect(plan!.name).toMatchObject({ source: 'literal', points: [{ idx: 0, value: 'Plan' }] });
    expect(plan!.values).toMatchObject({ source: 'literal', count: 4 });
    expect(plan!.values!.points.map((p) => p.value)).toEqual([12, 22, 32, 42]);
    expect(chart.unresolved).toBe(0);
    expect(chart.externalData).toBe(false);
  });

  test('marks a reference with no cache as unresolved and never reads external data', () => {
    const pkg = caseOf('chart-frame');
    const cache = new DrawingPreviewCache();
    const chart = chartOf(pkg, cache, 1);
    expect(chart.groups).toEqual(['lineChart']);
    expect(chart.externalData).toBe(true);
    expect(chart.unresolved).toBe(1);
    expect(chart.series[0]!.values).toEqual({
      source: 'missing',
      formula: 'Data!$C$2:$C$5',
      points: [],
      problems: 0,
      truncated: false,
      cut: false,
      malformed: false,
    });
    // One part decoded: the chart. The external relationship is never followed.
    expect(cache.work()).toMatchObject({ decodedObjects: 1, unresolvedBindings: 1 });
  });

  test('reads a shared chart part once for two frames on two sheets', () => {
    const pkg = caseOf('shared-chart');
    const cache = new DrawingPreviewCache();
    const a = targets(pkg, '/xl/drawings/drawing1.xml')[0]!;
    const b = targets(pkg, '/xl/drawings/drawing2.xml')[0]!;
    if (isRefusal(a) || isRefusal(b) || a.kind !== 'chart' || b.kind !== 'chart')
      throw new Error('not charts');
    expect(a.chart.partName).toBe('/xl/charts/chart1.xml');
    expect(b.chart.partName).toBe('/xl/charts/chart1.xml');
    const first = chartPreview(cache, a.chart);
    const second = chartPreview(cache, b.chart);
    expect(second).toBe(first);
    expect(cache.work()).toMatchObject({ decodedObjects: 1, cacheHits: 1 });
  });

  test('ignores an unknown extension and reads the series', () => {
    const pkg = caseOf('unknown-extension');
    const chart = chartOf(pkg, new DrawingPreviewCache());
    expect(chart.series).toHaveLength(2);
  });
});

describe('a chart sheet', () => {
  test('resolves the chart frame of its drawing', () => {
    const pkg = caseOf('chart-sheet');
    const cache = new DrawingPreviewCache();
    const read = chartSheetFrames(pkg, cache, '/xl/chartsheets/sheet1.xml');
    if (isRefusal(read)) throw new Error(read.reason);
    expect(read.drawingPart).toBe('/xl/drawings/drawing9.xml');
    expect(read.frames).toHaveLength(1);
    const t = read.frames[0]!.target;
    if (isRefusal(t) || t.kind !== 'chart') throw new Error('not a chart');
    const pie = chartPreview(cache, t.chart);
    if (isRefusal(pie)) throw new Error(pie.reason);
    expect(pie.groups).toEqual(['pieChart']);
    expect(pie.series[0]!.categories!.points.map((p) => p.value)).toEqual(['A', 'B', 'C']);
    // The chart sheet part and the chart part.
    expect(cache.work().decodedObjects).toBe(2);
  });

  test('refuses a part that is not a chart sheet', () => {
    const pkg = caseOf('chart-sheet');
    const cache = new DrawingPreviewCache();
    expect(chartSheetFrames(pkg, cache, '/xl/charts/chart1.xml')).toMatchObject({
      reason: 'wrong-root',
    });
    expect(chartSheetFrames(pkg, cache, '/xl/chartsheets/none.xml')).toMatchObject({
      reason: 'missing-part',
    });
  });
});

describe('a stored diagram preview', () => {
  const diagram = (pkg: XlsxPackage, cache: DrawingPreviewCache, i: number): DiagramPreview => {
    const t = targets(pkg)[i]!;
    if (isRefusal(t) || t.kind !== 'diagram') throw new Error(`frame ${i} is not a diagram`);
    const p = diagramPreview(cache, t);
    if (isRefusal(p)) throw new Error(p.reason);
    return p;
  };

  test('counts nodes and connections of a cyclic model and finds its fallback drawing', () => {
    const pkg = caseOf('diagram');
    const d = diagram(pkg, new DrawingPreviewCache(), 0);
    expect(d).toMatchObject({
      freshness: 'stored',
      dataPart: '/xl/diagrams/data1.xml',
      fallback: { partName: '/xl/diagrams/drawing1.xml' },
      nodes: 4,
      connections: 4,
      missing: [],
      truncated: false,
    });
    expect(d.texts).toEqual(['Plan', 'Build', 'Check', 'Help']);
  });

  test('identifies a diagram with no fallback and a layout relationship of the wrong type', () => {
    const pkg = caseOf('diagram');
    const d = diagram(pkg, new DrawingPreviewCache(), 1);
    expect(d.fallback).toBe('absent');
    expect(d.missing).toEqual(['layout']);
  });

  test('stops at the item limit', () => {
    const pkg = caseOf('diagram');
    const d = diagram(pkg, new DrawingPreviewCache({ maxDiagramItems: 3 }), 0);
    expect(d.truncated).toBe(true);
    expect(d.nodes + d.connections).toBeLessThanOrEqual(3);
  });
});

describe('objects that core does not read', () => {
  test('an extension chart and an unknown object are other objects', () => {
    const pkg = caseOf('chart-fallback');
    const t = targets(pkg);
    expect(t).toEqual([
      { kind: 'other', uri: 'http://schemas.microsoft.com/office/drawing/2014/chartex' },
      { kind: 'other', uri: 'urn:example:object' },
    ]);
  });
});

/** A one-series chart with `points` in its value cache. */
const valueChart = (points: string, count: number | undefined = 4) =>
  chartSpace(
    `<c:lineChart><c:grouping val="standard"/>${ser(0, `<c:val>${numRef('Data!$B$2:$B$5', count, points)}</c:val>`)}<c:axId val="1"/><c:axId val="2"/></c:lineChart>`
  );

const hostile = (wb: FixtureWorkbook, limits = {}) => {
  const pkg = open(wb);
  const cache = new DrawingPreviewCache(limits);
  return {
    pkg,
    cache,
    previews: targets(pkg).map((t) =>
      isRefusal(t) || t.kind !== 'chart' ? t : chartPreview(cache, t.chart)
    ),
  };
};

describe('hostile chart content', () => {
  test('a huge point index and count allocate nothing', () => {
    const { previews } = hostile(
      chartWorkbook([
        [
          'chart1.xml',
          valueChart(
            pts([
              [0, 1],
              [4294967294, 2],
            ]),
            4294967295
          ),
        ],
      ])
    );
    const values = (previews[0] as ChartPreview).series[0]!.values!;
    expect(values.count).toBe(4294967295);
    expect(values.points).toEqual([
      { idx: 0, value: 1 },
      { idx: 4294967294, value: 2 },
    ]);
  });

  test('drops points with a bad, repeated, or out-of-range index, and sorts the rest', () => {
    const { previews } = hostile(
      chartWorkbook([
        [
          'chart1.xml',
          valueChart(
            pts([
              [3, 4],
              [1, 2],
              [1, 9],
              ['-1', 7],
              ['x', 7],
              ['99999999999', 7],
              [4, 7],
              [0, 'n/a'],
            ])
          ),
        ],
      ])
    );
    const values = (previews[0] as ChartPreview).series[0]!.values!;
    expect(values.points).toEqual([
      { idx: 0, value: 'n/a' },
      { idx: 1, value: 2 },
      { idx: 3, value: 4 },
    ]);
    expect(values.problems).toBe(5);
  });

  test('refuses malformed XML, a root that is not a chart space, and a part past the byte limit', () => {
    const big = valueChart(pts([[0, 1]]));
    const { previews, cache } = hostile(
      chartWorkbook([
        ['chart1.xml', enc.encode('<c:chartSpace xmlns:c="urn:x"><c:chart>')],
        ['chart2.xml', enc.encode('<x:root xmlns:x="urn:example"/>')],
        ['chart3.xml', big],
      ]),
      { maxPartBytes: big.byteLength - 1 }
    );
    expect(previews.map((p) => (isRefusal(p) ? p.reason : 'read'))).toEqual([
      'malformed',
      'wrong-root',
      'too-large',
    ]);
    // The byte check comes before any decode: the third part was never decoded.
    expect(cache.work()).toMatchObject({ decodedObjects: 2, refusedParts: 2 });
  });

  test('refuses a part past the element limit', () => {
    const { previews } = hostile(chartWorkbook([['chart1.xml', chartSpace(salesBars)]]), {
      maxElements: 20,
    });
    expect(previews[0]).toMatchObject({ reason: 'malformed' });
  });

  test('refuses missing, repeated, external, and mistyped relationships and missing parts', () => {
    const frames = (ids: readonly string[]) =>
      ids
        .map(
          (id, i) =>
            `<xdr:absoluteAnchor><xdr:pos x="0" y="${i * 100000}"/><xdr:ext cx="10" cy="10"/>` +
            `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${i + 2}" name="F"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm/>` +
            `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"${id ? ` r:id="${id}"` : ''}/></a:graphicData></a:graphic>` +
            '</xdr:graphicFrame><xdr:clientData/></xdr:absoluteAnchor>'
        )
        .join('');
    const base = chartWorkbook([['chart1.xml', valueChart(pts([[0, 1]]))]], {
      rels: [
        ['rIdDup', PREVIEW_RELS.chart, '../charts/chart1.xml'],
        ['rIdDup', PREVIEW_RELS.chart, '../charts/chart1.xml'],
        ['rIdExt', PREVIEW_RELS.chart, 'https://example.invalid/chart.xml', true],
        ['rIdType', PREVIEW_RELS.unknown, '../charts/chart1.xml'],
        ['rIdGone', PREVIEW_RELS.chart, '../charts/none.xml'],
      ],
    });
    const anchors = frames(['rId1', 'rIdNone', 'rIdDup', 'rIdExt', 'rIdType', 'rIdGone', '']);
    const { previews } = hostile({
      ...base,
      sheets: [{ ...base.sheets[0]!, drawing: { anchors } }],
    });
    expect(previews.map((p) => (isRefusal(p) ? p.reason : 'read'))).toEqual([
      'read',
      'missing-relationship',
      'duplicate-relationship',
      'external',
      'wrong-type',
      'missing-part',
      'unreadable',
    ]);
  });
});

describe('preview limits', () => {
  const twoSeries = chartSpace(salesBars);

  test('stop at the series limit', () => {
    const { previews } = hostile(chartWorkbook([['chart1.xml', twoSeries]]), { maxSeries: 1 });
    expect(previews[0]).toMatchObject({ truncated: true });
    expect((previews[0] as ChartPreview).series).toHaveLength(1);
  });

  test('stop at the point limits of a source and of a chart', () => {
    const one = hostile(chartWorkbook([['chart1.xml', twoSeries]]), { maxPoints: 2 });
    const sales = (one.previews[0] as ChartPreview).series[0]!;
    expect(sales.categories!.points).toHaveLength(2);
    expect(sales.categories!.truncated).toBe(true);
    const all = hostile(chartWorkbook([['chart1.xml', twoSeries]]), { maxChartPoints: 3 });
    const chart = all.previews[0] as ChartPreview;
    const read = chart.series.flatMap((s) =>
      [s.name, s.categories, s.values].flatMap((v) => v?.points ?? [])
    );
    expect(read.length).toBeLessThanOrEqual(3);
    expect(chart.truncated).toBe(true);
  });

  test('cut each text at the text limit and mark it, and never cut a formula or a number', () => {
    const { previews } = hostile(chartWorkbook([['chart1.xml', twoSeries]]), { maxText: 3 });
    const chart = previews[0] as ChartPreview;
    const sales = chart.series[0]!;
    expect(sales.categories!.points[0]).toEqual({ idx: 0, value: 'Nor', cut: true });
    expect(sales.categories!.cut).toBe(true);
    // A formula longer than the limit is left out, not cut into another reference.
    expect(sales.values!.formula).toBeUndefined();
    expect(sales.values!.cut).toBe(true);
    // Numbers read from their whole text: 10 and 40 are longer than the limit of 3 only as text.
    expect(sales.values!.points.map((p) => p.value)).toEqual([10, 0, 40]);
    expect(chart.cut).toBe(true);
  });

  test('retain at most the byte limit, prune parts that a package dropped, and dispose', () => {
    const body = valueChart(pts([[0, 1]]));
    const { pkg, cache } = hostile(
      chartWorkbook([
        ['chart1.xml', body],
        ['chart2.xml', body],
        ['chart3.xml', body],
      ]),
      { maxRetainedBytes: body.byteLength * 2 }
    );
    expect(cache.retainedBytes()).toBeLessThanOrEqual(body.byteLength * 2);
    expect(cache.size()).toBe(2);
    expect(cache.work().evictions).toBe(1);
    // A package without the chart parts: every entry goes.
    const parts = new Map(pkg.parts);
    for (const name of [...parts.keys()]) if (name.startsWith('/xl/charts/')) parts.delete(name);
    cache.prune({ parts });
    expect(cache.size()).toBe(0);
    expect(cache.retainedBytes()).toBe(0);
    chartOf(pkg, cache, 0);
    cache.dispose();
    expect(cache.retainedBytes()).toBe(0);
    expect(cache.size()).toBe(0);
  });

  test('retain at most the entry limit, oldest read first', () => {
    const body = valueChart(pts([[0, 1]]));
    const { pkg, cache } = hostile(
      chartWorkbook([
        ['chart1.xml', body],
        ['chart2.xml', body],
        ['chart3.xml', body],
      ]),
      { maxEntries: 2 }
    );
    expect(cache.size()).toBe(2);
    expect(cache.work().evictions).toBe(1);
    // The first chart went; the two later ones stay warm.
    cache.resetWork();
    chartOf(pkg, cache, 2);
    chartOf(pkg, cache, 1);
    expect(cache.work()).toMatchObject({ decodedObjects: 0, modelsBuilt: 0, cacheHits: 2 });
  });

  test('do not retain a part larger than the byte limit', () => {
    const body = valueChart(pts([[0, 1]]));
    const { pkg, cache } = hostile(chartWorkbook([['chart1.xml', body]]), {
      maxRetainedBytes: body.byteLength - 1,
    });
    expect(cache.size()).toBe(0);
    expect(cache.retainedBytes()).toBe(0);
    // A later read decodes again: memory stays bounded, at the cost of the warm read.
    chartOf(pkg, cache, 0);
    expect(cache.work().decodedObjects).toBe(2);
    expect(cache.size()).toBe(0);
  });
});
