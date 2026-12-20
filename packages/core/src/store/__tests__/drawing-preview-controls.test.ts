// Controls for the stored preview readers (change `workbook-diagrams`, task 1.3): stored values
// read whole or marked, required structure refused when it is absent or ambiguous, and limits on
// work and retention that a test can count. Each control pairs the case that the reader must
// refuse or mark with one that it must read.

import { describe, expect, test } from 'bun:test';
import {
  chartSpace,
  chartWorkbook,
  drawingPreviewCase,
  numRef,
  pts,
  salesBars,
  ser,
  strRef,
  PREVIEW_RELS,
} from '../../../../../scripts/fixtures/drawing-preview-cases.ts';
import type { FixtureWorkbook } from '../../../../../scripts/fixtures/builder.ts';
import {
  relationshipsOf,
  xmlPartOf,
  type PackagePart,
  type XlsxPackage,
} from '../package/package.ts';
import type { Element, XmlPart } from '../package/tree.ts';
import {
  chartPreview,
  chartSheetFrames,
  diagramPreview,
  DrawingPreviewCache,
  graphicFrameTarget,
  isRefusal,
  type ChartPreview,
  type FrameTarget,
} from '../drawing-preview/index.ts';
import { MAX_CHART_SHEET_ANCHORS } from '../drawing-preview/chart-sheet.ts';
import { chartLinkedParts } from '../structure/chart-links.ts';
import { measureTree } from '../drawing-preview/preview-cache.ts';
import { open } from './structure-helpers.ts';

const DRAWING = '/xl/drawings/drawing1.xml';
const enc = new TextEncoder();
const dec = new TextDecoder();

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

const targets = (pkg: XlsxPackage): FrameTarget[] =>
  frames(pkg).map((f) => graphicFrameTarget(pkg, DRAWING, f));

/** The preview of the first frame, or its refusal. */
function first(wb: FixtureWorkbook, limits = {}) {
  const pkg = open(wb);
  const cache = new DrawingPreviewCache(limits);
  const t = targets(pkg)[0]!;
  if (isRefusal(t) || t.kind !== 'chart') return { cache, preview: t };
  return { cache, preview: chartPreview(cache, t.chart) };
}

const chartOf = (body: Uint8Array, limits = {}): ChartPreview => {
  const { preview } = first(chartWorkbook([['chart1.xml', body]]), limits);
  if (isRefusal(preview) || preview.kind !== 'chart') throw new Error('not a chart preview');
  return preview;
};

/** A one-series line chart with `values` and `categories` caches. */
const lineChart = (values: string, categories = pts([[0, 'North']])) =>
  chartSpace(
    `<c:lineChart><c:grouping val="standard"/>${ser(
      0,
      `<c:cat>${strRef('Data!$A$2:$A$5', 4, categories)}</c:cat>` +
        `<c:val>${numRef('Data!$B$2:$B$5', 4, values)}</c:val>`
    )}<c:axId val="1"/><c:axId val="2"/></c:lineChart>`
  );

/** `wb` with the body of each extra part whose name ends with `end` changed by `change`. */
const changePart = (
  wb: FixtureWorkbook,
  end: string,
  change: (text: string) => string
): FixtureWorkbook => ({
  ...wb,
  extraParts: (wb.extraParts ?? []).map(([name, type, body, ...rest]) =>
    name.endsWith(end)
      ? [name, type, enc.encode(change(dec.decode(body))), ...rest]
      : [name, type, body, ...rest]
  ) as FixtureWorkbook['extraParts'],
});

describe('stored values', () => {
  test('a number is read from its whole text, also after 1024 leading zeros', () => {
    const v = chartOf(lineChart(`<c:pt idx="0"><c:v>${'0'.repeat(1024)}5</c:v></c:pt>`)).series[0]!
      .values!;
    expect(v.points).toEqual([{ idx: 0, value: 5 }]);
    expect([v.truncated, v.cut, v.problems]).toEqual([false, false, 0]);
  });

  test('an index with leading zeros is valid, and one with a sign is dropped', () => {
    const read = (idx: string) =>
      chartOf(lineChart(`<c:pt idx="${idx}"><c:v>7</c:v></c:pt>`)).series[0]!.values!;
    expect(read('00000000000').points).toEqual([{ idx: 0, value: 7 }]);
    expect(read('+0')).toMatchObject({ points: [], problems: 1 });
  });

  test('a point value decodes its ST_Xstring escapes, and a formula keeps its text', () => {
    const chart = chartOf(
      chartSpace(
        salesBars
          .replace('<c:v>North</c:v>', '<c:v>_x004E_orth</c:v>')
          .replace('<c:v>South</c:v>', '<c:v>_x005F_x004E_orth</c:v>')
          .replace('Data!$B$2:$B$5', 'Data_x0041_!$B$2:$B$5')
      )
    );
    const sales = chart.series[0]!;
    expect(sales.categories!.points.map((p) => p.value)).toEqual([
      'North',
      '',
      '_x004E_orth',
      'West',
    ]);
    expect(sales.values!.formula).toBe('Data_x0041_!$B$2:$B$5');
  });

  test('a point with no c:v is dropped and counted, not read as an empty value', () => {
    const v = chartOf(lineChart('<c:pt idx="0"/><c:pt idx="1"><c:v>3</c:v></c:pt>')).series[0]!
      .values!;
    expect(v.points).toEqual([{ idx: 1, value: 3 }]);
    expect(v.problems).toBe(1);
  });

  test('each examined point counts against the limit, also a dropped one', () => {
    const bad = Array.from({ length: 12 }, () => '<c:pt idx="x"><c:v>1</c:v></c:pt>').join('');
    const v = chartOf(lineChart(`${bad}<c:pt idx="0"><c:v>9</c:v></c:pt>`), { maxPoints: 1 })
      .series[0]!.values!;
    expect(v).toMatchObject({ points: [], problems: 1, truncated: true });
  });

  test('a literal series name counts against the point limit of a source', () => {
    const none = chartOf(chartSpace(salesBars), { maxPoints: 0 });
    expect(none.series[1]!.name).toMatchObject({ source: 'literal', points: [], truncated: true });
    expect(none.truncated).toBe(true);
    const one = chartOf(chartSpace(salesBars), { maxPoints: 1 });
    expect(one.series[1]!.name!.points).toEqual([{ idx: 0, value: 'Plan' }]);
  });
});

describe('required chart structure', () => {
  test('a chart space with no chart, plot area, or chart group is refused', () => {
    const ok = dec.decode(chartSpace(salesBars));
    const NS = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"';
    const cases = [
      ok.replace(/<c:chart>.*<\/c:chart>/, ''),
      ok.replace(/<c:plotArea>.*<\/c:plotArea>/, ''),
      ok.replace(/<c:barChart>.*<\/c:barChart>/, ''),
      ok.replace(/<c:chart>.*<\/c:chart>/, (m) => m + m),
      ok.replace(/<c:plotArea>.*<\/c:plotArea>/, (m) => m + m),
    ];
    for (const body of cases) {
      expect(body).toContain(NS);
      const { preview } = first(chartWorkbook([['chart1.xml', enc.encode(body)]]));
      expect(preview).toMatchObject({ kind: 'refused', reason: 'malformed' });
    }
    expect(chartOf(enc.encode(ok)).groups).toEqual(['barChart']);
  });
});

describe('ambiguous references', () => {
  const chart = chartSpace(salesBars);

  test('a second relationship with the id refuses the frame, whatever its target or type', () => {
    for (const second of [
      ['rId1', PREVIEW_RELS.chart, '../../../../escape.xml'],
      ['rId1', '', '../charts/chart1.xml'],
      ['rId1', PREVIEW_RELS.chart, '../charts/chart1.xml'],
    ] as const) {
      const { preview } = first(chartWorkbook([['chart1.xml', chart]], { rels: [second] }));
      expect(preview).toMatchObject({ kind: 'refused', reason: 'duplicate-relationship' });
    }
    expect(first(chartWorkbook([['chart1.xml', chart]])).preview).toMatchObject({ kind: 'chart' });
  });

  test('a frame with two chart references is refused, not read through the first', () => {
    const wb = chartWorkbook([['chart1.xml', chart]]);
    const sheet = wb.sheets[0]!;
    const anchors = sheet.drawing!.anchors.replace(/<c:chart [^>]+\/>/, (m) => m + m);
    const two = { ...wb, sheets: [{ ...sheet, drawing: { ...sheet.drawing, anchors } }] };
    expect(first(two).preview).toMatchObject({ kind: 'refused', reason: 'unreadable' });
  });
});

/** A cache that counts the reads of the children of the elements that `watched` selects. */
class Inspected extends DrawingPreviewCache {
  visits = 0;
  readonly #watched: (el: Element) => boolean;
  readonly #trees = new WeakMap<object, XmlPart>();
  constructor(watched: (el: Element) => boolean, limits = {}) {
    super(limits);
    this.#watched = watched;
  }
  #wrap(el: Element): Element {
    const kids = el.children.map((c) => (c.type === 'element' ? this.#wrap(c) : c));
    if (!this.#watched(el)) return { ...el, children: kids };
    const counted = new Proxy(kids, {
      get: (target, key, receiver) => {
        if (typeof key === 'string' && /^\d+$/.test(key)) this.visits += 1;
        return Reflect.get(target, key, receiver) as unknown;
      },
    });
    return { ...el, children: counted };
  }
  override xml(part: PackagePart) {
    const xml = super.xml(part);
    if (isRefusal(xml)) return xml;
    let out = this.#trees.get(xml);
    if (!out) {
      out = { ...xml, root: this.#wrap(xml.root) };
      this.#trees.set(xml, out);
    }
    return out;
  }
  override derived<T>(part: PackagePart, _name: string, build: (xml: XmlPart) => T) {
    const xml = this.xml(part);
    return isRefusal(xml) ? xml : build(xml);
  }
}

/** A map of parts that counts each lookup. */
class CountedParts extends Map<string, PackagePart> {
  reads = 0;
  override get(key: string) {
    this.reads += 1;
    return super.get(key);
  }
  override has(key: string) {
    this.reads += 1;
    return super.has(key);
  }
}

describe('relationship lookups', () => {
  const counted = (n: number) => {
    const body = lineChart(pts([[0, 1]]));
    const charts = Array.from({ length: n }, (_, i) => [`chart${i + 1}.xml`, body] as const);
    const pkg = open(chartWorkbook(charts, { spacing: 1 }));
    const parts = new CountedParts(pkg.parts);
    return { pkg: { parts } satisfies XlsxPackage, parts };
  };

  test('one frame costs a few part lookups, whatever the relationships of its drawing', () => {
    for (const n of [4, 128]) {
      const { pkg, parts } = counted(n);
      const all = frames(pkg);
      expect(all).toHaveLength(n);
      graphicFrameTarget(pkg, DRAWING, all[0]!);
      parts.reads = 0;
      expect(graphicFrameTarget(pkg, DRAWING, all[n - 1]!)).toMatchObject({ kind: 'chart' });
      expect(parts.reads).toBeLessThanOrEqual(3);
      parts.reads = 0;
      for (const f of all) graphicFrameTarget(pkg, DRAWING, f);
      expect(parts.reads).toBeLessThanOrEqual(3 * n);
    }
  });

  test('negative control: the count catches a lookup that maps every relationship', () => {
    const { pkg, parts } = counted(128);
    parts.reads = 0;
    relationshipsOf(pkg, DRAWING);
    expect(parts.reads).toBeGreaterThan(3 * 4);
  });
});

describe('retention', () => {
  const body = lineChart(pts([[0, 1]]));

  test('a limit that is not a nonnegative integer is refused', () => {
    for (const bad of [-1, 1.5, Number.NaN, Number.POSITIVE_INFINITY])
      expect(() => new DrawingPreviewCache({ maxEntries: bad })).toThrow(RangeError);
    expect(new DrawingPreviewCache({ maxEntries: 0 }).limits.maxEntries).toBe(0);
  });

  test('an entry limit of 0 keeps nothing, and the preview is still read', () => {
    const { cache, preview } = first(chartWorkbook([['chart1.xml', body]]), { maxEntries: 0 });
    expect(preview).toMatchObject({ kind: 'chart' });
    expect([cache.size(), cache.retainedBytes()]).toEqual([0, 0]);
    expect(cache.work().notRetained).toBe(1);
  });

  test('a refusal is remembered without an entry, and a second read does not decode', () => {
    const pkg = open(chartWorkbook([['chart1.xml', body]]));
    const t = targets(pkg)[0]!;
    if (isRefusal(t) || t.kind !== 'chart') throw new Error('not a chart');
    const cache = new DrawingPreviewCache({ maxPartBytes: 1 });
    expect(chartPreview(cache, t.chart)).toMatchObject({ reason: 'too-large' });
    expect(chartPreview(cache, t.chart)).toMatchObject({ reason: 'too-large' });
    expect([cache.size(), cache.retainedBytes()]).toEqual([0, 0]);
    expect(cache.work()).toMatchObject({ refusedParts: 1, cacheHits: 1, decodedObjects: 0 });
  });

  test('a refusal does not keep its part alive', async () => {
    const cache = new DrawingPreviewCache({ maxPartBytes: 1 });
    const read = () => {
      const pkg = open(chartWorkbook([['chart1.xml', body]]));
      const t = targets(pkg)[0]!;
      if (isRefusal(t) || t.kind !== 'chart') throw new Error('not a chart');
      expect(chartPreview(cache, t.chart)).toMatchObject({ reason: 'too-large' });
      return new WeakRef(t.chart.part);
    };
    const part = read();
    for (let i = 0; i < 10 && part.deref() !== undefined; i += 1) {
      await new Promise((resolve) => setTimeout(resolve, 0));
      Bun.gc(true);
    }
    expect(part.deref()).toBeUndefined();
  });

  test('a part that the package reader parsed is measured against the limits and retained by its estimate', () => {
    // The drawing content type makes the package reader parse the chart part itself.
    const parsed = chartWorkbook([['chart1.xml', body]], {
      type: 'application/vnd.openxmlformats-officedocument.drawing+xml',
    });
    expect(open(parsed).parts.get('/xl/charts/chart1.xml')?.kind).toBe('xml');
    for (const limits of [{ maxElements: 1 }, { maxPartBytes: 1 }]) {
      const { cache, preview } = first(parsed, limits);
      expect(preview).toMatchObject({ kind: 'refused', reason: 'too-large' });
      expect(cache.work()).toMatchObject({ measuredTrees: 1, modelsBuilt: 0 });
    }
    const { cache, preview } = first(parsed);
    expect(preview).toMatchObject({ kind: 'chart' });
    expect(cache.retainedBytes()).toBeGreaterThan(0);
    // The estimate is of the same order as the text of the part.
    expect(cache.retainedBytes()).toBeLessThanOrEqual(2 * body.byteLength);
  });
});

describe('chart sheet', () => {
  const SHEET = '/xl/chartsheets/sheet1.xml';
  const sheet = drawingPreviewCase('chart-sheet').workbook();
  const anchor = /<xdr:absoluteAnchor>.*?<\/xdr:absoluteAnchor>/;
  const repeat = (m: string, n: number) => Array.from({ length: n }, () => m).join('');

  test('reads at most the anchor limit, marks the overflow, and counts its work', () => {
    const many = (n: number, wrap: (s: string) => string) =>
      changePart(sheet, '/drawings/drawing9.xml', (s) =>
        s.replace(anchor, (m) => wrap(repeat(m, n)))
      );
    const fallback = (s: string) =>
      `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Fallback>${s}</mc:Fallback></mc:AlternateContent>`;
    const lists = (el: Element) => el.local === 'wsDr' || el.local === 'Fallback';
    for (const wrap of [(s: string) => s, fallback]) {
      for (const n of [MAX_CHART_SHEET_ANCHORS, MAX_CHART_SHEET_ANCHORS + 1, 100]) {
        const cache = new Inspected(lists);
        const pkg = open(many(n, wrap));
        chartSheetFrames(pkg, cache, SHEET);
        cache.resetWork();
        cache.visits = 0;
        const read = chartSheetFrames(pkg, cache, SHEET);
        if (isRefusal(read)) throw new Error(read.reason);
        const over = n > MAX_CHART_SHEET_ANCHORS;
        expect([read.frames.length, read.truncated]).toEqual([MAX_CHART_SHEET_ANCHORS, over]);
        // The anchors read, and the one past the limit that shows the overflow.
        const examined = Math.min(n, MAX_CHART_SHEET_ANCHORS + 1);
        expect(cache.work()).toMatchObject({
          visibleAnchors: examined,
          framesResolved: MAX_CHART_SHEET_ANCHORS,
        });
        // A wrapped drawing also reads its one `mc:AlternateContent` child.
        expect(cache.visits).toBe(examined + (wrap === fallback ? 1 : 0));
      }
    }
  });

  test('a chart sheet with two drawings is refused', () => {
    const two = changePart(sheet, '/chartsheets/sheet1.xml', (s) =>
      s.replace('<drawing r:id="rId1"/>', '<drawing r:id="rId1"/><drawing r:id="rId1"/>')
    );
    expect(chartSheetFrames(open(two), new DrawingPreviewCache(), SHEET)).toMatchObject({
      reason: 'unreadable',
    });
  });
});

describe('diagram structure', () => {
  const diagram = drawingPreviewCase('diagram').workbook();
  const read = (wb: FixtureWorkbook, limits = {}) => {
    const pkg = open(wb);
    const t = targets(pkg)[0]!;
    if (isRefusal(t) || t.kind !== 'diagram') throw new Error('not a diagram');
    return diagramPreview(new DrawingPreviewCache(limits), t);
  };

  test('a data model with no point list, or with two, is refused', () => {
    const list = /<dgm:ptLst>.*?<\/dgm:ptLst>/;
    expect(
      read(changePart(diagram, '/diagrams/data1.xml', (s) => s.replace(list, '')))
    ).toMatchObject({ kind: 'refused', reason: 'malformed' });
    expect(
      read(changePart(diagram, '/diagrams/data1.xml', (s) => s.replace(list, (m) => m + m)))
    ).toMatchObject({ kind: 'refused', reason: 'malformed' });
    expect(read(diagram)).toMatchObject({ kind: 'diagram', missing: [], unreadable: [] });
  });

  test('a companion part with another root is unreadable, not missing', () => {
    const wrong = changePart(
      diagram,
      '/diagrams/layout1.xml',
      () => '<u:plain xmlns:u="urn:example"/>'
    );
    expect(read(wrong)).toMatchObject({ missing: [], unreadable: ['layout'] });
  });

  test('two fallback extensions that name different relationships refuse the fallback', () => {
    const two = changePart(diagram, '/diagrams/data1.xml', (s) =>
      s.replace(
        /<a:ext uri="urn:example:fallback">.*?<\/a:ext>/,
        (m) => m + m.replace('rId5', 'rId3')
      )
    );
    expect(read(two)).toMatchObject({ fallback: { kind: 'refused', reason: 'unreadable' } });
  });

  test('the item limit stops the read at the first item past it', () => {
    const pkg = open(diagram);
    const t = targets(pkg)[0]!;
    if (isRefusal(t) || t.kind !== 'diagram') throw new Error('not a diagram');
    const cache = new Inspected((el) => el.local === 'ptLst' || el.local === 'cxnLst', {
      maxDiagramItems: 1,
    });
    const d = diagramPreview(cache, t);
    expect(d).toMatchObject({ truncated: true });
    // The item read, and the one past the limit. The connection list is not read.
    expect(cache.visits).toBe(2);
  });

  test('a cut node text marks the preview truncated', () => {
    const d = read(diagram, { maxText: 2 });
    if (isRefusal(d)) throw new Error(d.reason);
    expect(d.texts[0]).toBe('Pl');
    expect(d.truncated).toBe(true);
    const whole = read(diagram);
    expect(isRefusal(whole) ? undefined : whole.truncated).toBe(false);
  });
});

describe('a tree measure', () => {
  test('refuses at the first element past the limit, before it walks the rest', () => {
    const pkg = open(chartWorkbook([['chart1.xml', lineChart(pts([[0, 1]]))]]));
    const leaf = xmlPartOf(pkg, DRAWING)!.root;
    let visits = 0;
    const kids = new Proxy(
      Array.from({ length: 64 }, () => leaf),
      {
        get: (target, key, receiver) => {
          if (typeof key === 'string' && /^\d+$/.test(key)) visits += 1;
          return Reflect.get(target, key, receiver) as unknown;
        },
      }
    );
    expect(measureTree({ ...leaf, children: kids }, 1, 1 << 20)).toBeUndefined();
    expect(visits).toBe(1);
    expect(measureTree({ ...leaf, children: kids }, 1 << 20, 1 << 30)).toBeGreaterThan(0);
  });
});

/** A rich title or a diagram node with `paragraphs`. */
const RUN_EXTENSION = (label: string, text: string) =>
  `<a:r><a:rPr><a:extLst><a:ext uri="urn:example:custom"><u:payload xmlns:u="urn:example:custom"><a:t>${label}</a:t></u:payload></a:ext></a:extLst></a:rPr><a:t>${text}</a:t></a:r>`;

describe('text bodies', () => {
  const title = (paragraphs: string) =>
    chartOf(
      chartSpace(salesBars, {
        chart: `<c:title><c:tx><c:rich><a:bodyPr/>${paragraphs}</c:rich></c:tx></c:title>`,
      })
    ).title;

  test('a title reads the runs and fields of its paragraphs, with their breaks', () => {
    expect(title('<a:p><a:r><a:t>Net</a:t></a:r></a:p>')).toBe('Net');
    expect(
      title(
        '<a:p><a:r><a:t>Net</a:t></a:r><a:br/><a:r><a:t>Costs</a:t></a:r></a:p><a:p><a:r><a:t>Total</a:t></a:r></a:p>'
      )
    ).toBe('Net\nCosts\nTotal');
    expect(
      title('<a:p><a:fld id="{27D078D7-A187-4273-BA9C-395333B2CF2E}"><a:t>2026</a:t></a:fld></a:p>')
    ).toBe('2026');
  });

  test('text in a run property extension is not visible text', () => {
    expect(title(`<a:p>${RUN_EXTENSION('Extra', 'Net')}</a:p>`)).toBe('Net');
    const wb = drawingPreviewCase('diagram').workbook();
    const node = changePart(wb, '/diagrams/data1.xml', (s) =>
      s.replace('<a:r><a:t>Plan</a:t></a:r>', RUN_EXTENSION('Extra', 'Plan'))
    );
    const pkg = open(node);
    const t = targets(pkg)[0]!;
    if (isRefusal(t) || t.kind !== 'diagram') throw new Error('not a diagram');
    const d = diagramPreview(new DrawingPreviewCache(), t);
    expect(isRefusal(d) ? undefined : d.texts[0]).toBe('Plan');
  });
});

describe('a diagram target', () => {
  test('reads every part from the package that resolved it, also with a shared cache', () => {
    const wb = drawingPreviewCase('diagram').workbook();
    // Workbook B names its fallback drawing `drawing2.xml` and its first node `Budget`.
    const other = changePart(
      changePart(
        changePart(wb, '/diagrams/data1.xml', (s) => s.replace('>Plan<', '>Budget<')),
        '/drawings/_rels/drawing1.xml.rels',
        (s) => s.replace('../diagrams/drawing1.xml', '../diagrams/drawing2.xml')
      ),
      '/diagrams/drawing1.xml',
      (s) => s
    );
    const renamed: FixtureWorkbook = {
      ...other,
      extraParts: (other.extraParts ?? []).map(([name, ...rest]) =>
        name === '/xl/diagrams/drawing1.xml'
          ? ['/xl/diagrams/drawing2.xml', ...rest]
          : [name, ...rest]
      ) as FixtureWorkbook['extraParts'],
    };
    const a = open(wb);
    const b = open(renamed);
    const cache = new DrawingPreviewCache();
    const read = (pkg: XlsxPackage) => {
      const t = targets(pkg)[0]!;
      if (isRefusal(t) || t.kind !== 'diagram') throw new Error('not a diagram');
      expect(t.owner).toEqual({ pkg, drawingPart: DRAWING });
      const d = diagramPreview(cache, t);
      if (isRefusal(d)) throw new Error(d.reason);
      return [d.texts[0], d.fallback];
    };
    expect(read(b)).toEqual(['Budget', { partName: '/xl/diagrams/drawing2.xml' }]);
    expect(read(a)).toEqual(['Plan', { partName: '/xl/diagrams/drawing1.xml' }]);
  });
});

describe('bindings', () => {
  const values = (body: Uint8Array) => chartOf(body).series[0]!.values!;
  const cache = (inner: string, formula = '<c:f>Data!$B$2:$B$5</c:f>') =>
    chartSpace(
      `<c:lineChart><c:grouping val="standard"/>${ser(0, `<c:val><c:numRef>${formula}<c:numCache>${inner}</c:numCache></c:numRef></c:val>`)}<c:axId val="1"/><c:axId val="2"/></c:lineChart>`
    );

  test('an index and a count with many leading zeros are read in one pass', () => {
    const v = values(
      cache(
        `<c:ptCount val="${'0'.repeat(64)}2"/><c:pt idx="${'0'.repeat(65)}"><c:v>1</c:v></c:pt><c:pt idx="3"><c:v>4</c:v></c:pt>`
      )
    );
    expect(v).toMatchObject({ count: 2, points: [{ idx: 0, value: 1 }], problems: 1 });
    expect(v.malformed).toBe(false);
  });

  test('a point with two c:v is dropped and counted, not read through one of them', () => {
    const v = values(
      cache(
        '<c:ptCount val="2"/><c:pt idx="0"><c:v>1</c:v><c:v>100</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt>'
      )
    );
    expect(v.points).toEqual([{ idx: 1, value: 2 }]);
    expect(v.problems).toBe(1);
  });

  test('a reference with no c:f, two c:f, or two point counts is malformed', () => {
    const pt = '<c:ptCount val="1"/><c:pt idx="0"><c:v>1</c:v></c:pt>';
    for (const body of [
      cache(pt, ''),
      cache(pt, '<c:f>Data!$B$2:$B$5</c:f><c:f>Data!$D$2:$D$5</c:f>'),
      cache(`<c:ptCount val="1"/>${pt}`),
      cache('<c:ptCount val="x"/><c:pt idx="0"><c:v>1</c:v></c:pt>'),
    ]) {
      const chart = chartOf(body);
      const v = chart.series[0]!.values!;
      expect(v.malformed).toBe(true);
      expect(chart.malformed).toBe(1);
      if (v.formula !== undefined) expect(v.formula).toBe('Data!$B$2:$B$5');
    }
    // With no c:f or two, the formula is left out: the binding has no one formula.
    expect(values(cache(pt, '')).formula).toBeUndefined();
    const ok = chartOf(cache(pt));
    expect([ok.malformed, ok.series[0]!.values!.malformed]).toEqual([0, false]);
  });

  test('the point count scan stops at the first point, and series are read as a stream', () => {
    const many = (n: number) => pts(Array.from({ length: n }, (_, i) => [i, i] as const));
    for (const n of [4, 64]) {
      for (const counted of [true, false]) {
        const body = cache(`${counted ? `<c:ptCount val="${n}"/>` : ''}${many(n)}`);
        const watch = new Inspected((el) => el.local === 'numCache', { maxPoints: 1 });
        const { preview } = first(chartWorkbook([['chart1.xml', body]]), {});
        expect(preview).toMatchObject({ kind: 'chart' });
        const pkg = open(chartWorkbook([['chart1.xml', body]]));
        const t = targets(pkg)[0]!;
        if (isRefusal(t) || t.kind !== 'chart') throw new Error('not a chart');
        chartPreview(watch, t.chart);
        // The count, the point read, and the one past the limit, each read at most twice.
        expect(watch.visits).toBeLessThanOrEqual(counted ? 5 : 3);
      }
      const series = Array.from({ length: n }, (_, i) =>
        ser(i, `<c:val>${numRef('Data!$B$2:$B$5', 1, pts([[0, i]]))}</c:val>`)
      ).join('');
      const body = chartSpace(
        `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>${series}<c:axId val="1"/><c:axId val="2"/></c:barChart>`
      );
      const pkg = open(chartWorkbook([['chart1.xml', body]]));
      const t = targets(pkg)[0]!;
      if (isRefusal(t) || t.kind !== 'chart') throw new Error('not a chart');
      const watch = new Inspected((el) => el.local === 'barChart', { maxSeries: 1 });
      const read = chartPreview(watch, t.chart);
      expect(read).toMatchObject({ truncated: true });
      // `c:barDir`, `c:grouping`, the series read, and the one past the limit.
      expect(watch.visits).toBe(4);
    }
  });
});

describe('relationships parts', () => {
  const chart = chartSpace(salesBars);
  const rels = (change: (text: string) => string) =>
    changePart(chartWorkbook([['chart1.xml', chart]]), '/drawings/_rels/drawing1.xml.rels', change);

  test('a part with another root or child, or a relationship with another mode, is unreadable', () => {
    for (const change of [
      (s: string) => s.replaceAll('Relationships', 'Other'),
      (s: string) => s.replace('<Relationship ', '<Relationship TargetMode="Unsupported" '),
      (s: string) => s.replace('<Relationship ', '<Other/><Relationship '),
      (s: string) => s.replace(/ Target="[^"]*"/, ''),
    ])
      expect(first(rels(change)).preview).toMatchObject({ kind: 'refused', reason: 'unreadable' });
    const internal = rels((s) =>
      s.replace('<Relationship ', '<Relationship TargetMode="Internal" ')
    );
    expect(first(internal).preview).toMatchObject({ kind: 'chart' });
  });

  test('an id is read when it is an NCName after its XML white space collapses', () => {
    // Part 2, 6.5.3.4: `Id` is an `xsd:ID`. Each case: the written id, and the r:id of the frame.
    const cases: readonly (readonly [string, string, boolean])[] = [
      ['rId1', 'rId1', true],
      ['   rId1  ', 'rId1', true],
      ['\trId1\n', 'rId1', true],
      ['資料_2', '資料_2', true],
      ['_1', '_1', true],
      [' ', ' ', false],
      ['', '', false],
      ['1rid', '1rid', false],
      ['r Id', 'r Id', false],
      ['r:id', 'r:id', false],
      ['@i', '@i', false],
      ['\u00a0rId1\u00a0', 'rId1', false],
      ['\u00a0rId1\u00a0', '\u00a0rId1\u00a0', false],
      ['\u202frId1', 'rId1', false],
      ['\u202frId1', '\u202frId1', false],
    ];
    for (const [written, link, read] of cases) {
      const wb = chartWorkbook([['chart1.xml', chart]]);
      const sheet = wb.sheets[0]!;
      const anchors = sheet.drawing!.anchors.replaceAll('r:id="rId1"', `r:id="${link}"`);
      const book: FixtureWorkbook = {
        ...changePart(wb, '/drawings/_rels/drawing1.xml.rels', (s) =>
          s.replace('Id="rId1"', `Id="${written}"`)
        ),
        sheets: [{ ...sheet, drawing: { ...sheet.drawing, anchors } }],
      };
      const { cache, preview } = first(book);
      expect([written, link, preview.kind]).toEqual([written, link, read ? 'chart' : 'refused']);
      if (!read) expect(cache.work().decodedObjects).toBe(0);
    }
  });

  test('ids compare after their white space collapses, so a padded id is a duplicate', () => {
    const padded = rels((s) =>
      s.replace(/<Relationship [^>]*\/>/, (m) => m + m.replace('Id="rId1"', 'Id=" rId1 "'))
    );
    expect(first(padded).preview).toMatchObject({ reason: 'duplicate-relationship' });
  });
});

describe('data sources', () => {
  const formula = '<c:f>Data!$B$2:$B$5</c:f>';
  const pt = (v: string | number, idx = '0') => `<c:pt idx="${idx}"><c:v>${v}</c:v></c:pt>`;
  const ref = (data: string) => `<c:numRef>${formula}<c:numCache>${data}</c:numCache></c:numRef>`;
  const lit = (v: number) => `<c:numLit><c:ptCount val="1"/>${pt(v)}</c:numLit>`;
  const one = ref(`<c:ptCount val="1"/>${pt(10)}`);
  const other = ref(`<c:ptCount val="1"/>${pt(17)}`);
  const withValues = (inner: string, limits = {}) =>
    chartOf(
      chartSpace(salesBars.replace(/<c:val>.*?<\/c:val>/, `<c:val>${inner}</c:val>`)),
      limits
    );

  test('a source with no choice, two, or another one is malformed, whatever the order', () => {
    for (const inner of [
      '',
      one + other,
      lit(17) + one,
      one + lit(17),
      `<c:numRef>${formula}<c:numCache><c:ptCount val="1"/>${pt(10)}</c:numCache><c:numCache><c:ptCount val="1"/>${pt(17)}</c:numCache></c:numRef>`,
      one.replaceAll('numRef', 'strRef').replaceAll('numCache', 'strCache'),
      `${one}</c:val><c:val>${other}`,
    ]) {
      const chart = withValues(inner);
      expect(chart.series[0]!.values).toMatchObject({ points: [], malformed: true });
      expect(chart.malformed).toBe(1);
    }
    const ok = withValues(one);
    expect(ok.series[0]!.values).toMatchObject({
      points: [{ idx: 0, value: 10 }],
      malformed: false,
    });
    expect(withValues(lit(17)).series[0]!.values!.points).toEqual([{ idx: 0, value: 17 }]);
  });

  test('a point count after a point is malformed', () => {
    const v = withValues(ref(`<c:ptCount val="1"/>${pt(10)}<c:ptCount val="1"/>`)).series[0]!
      .values!;
    expect(v.malformed).toBe(true);
  });

  test('an index taken by a dropped point is not read again', () => {
    const v = withValues(ref(`<c:ptCount val="1"/><c:pt idx="0"/>${pt(17)}`)).series[0]!.values!;
    expect(v).toMatchObject({ points: [], problems: 2 });
  });

  test('numbers drop XML white space at their ends only', () => {
    const read = (data: string) => withValues(ref(data)).series[0]!.values!;
    expect(read(`<c:ptCount val="1"/>${pt(10, '\u00a00')}`)).toMatchObject({
      points: [],
      problems: 1,
    });
    expect(read(`<c:ptCount val="\u00a01"/>${pt(10)}`).malformed).toBe(true);
    expect(read(`<c:ptCount val="1"/>${pt('\u00a010')}`).points).toEqual([
      { idx: 0, value: '\u00a010' },
    ]);
    expect(read(`<c:ptCount val=" 1\t"/>${pt(' 10\t', ' 0 ')}`)).toMatchObject({
      count: 1,
      points: [{ idx: 0, value: 10 }],
      malformed: false,
    });
  });

  test('a series limit of 0 truncates the chart, and does not make it malformed', () => {
    expect(withValues(one, { maxSeries: 0 })).toMatchObject({
      kind: 'chart',
      series: [],
      truncated: true,
      malformed: 0,
    });
  });
});

describe('cold reads', () => {
  const ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const counted = (n: number) => {
    let visits = 0;
    const element = (local: string, children: Element['children'] = []): Element =>
      ({
        type: 'element',
        id: 0,
        kind: 'unknown',
        ns,
        local,
        nsDecls: [],
        attrs: [],
        children,
      }) as unknown as Element;
    const kids = new Proxy(
      Array.from({ length: n }, () => element('si')),
      {
        get: (target, key, receiver) => {
          if (typeof key === 'string' && /^\d+$/.test(key)) visits += 1;
          return Reflect.get(target, key, receiver) as unknown;
        },
      }
    );
    return { root: element('sst', kids), visits: () => visits };
  };

  test('a tree measure reads no child of a root that alone passes the byte limit', () => {
    const { root, visits } = counted(64);
    expect(measureTree(root, 1000, 1)).toBeUndefined();
    expect(visits()).toBe(0);
  });

  test('the chart link scan reads no tree of a part that is not a relationships part', () => {
    const { root, visits } = counted(64);
    const name = '/xl/sharedStrings.xml';
    const part = { kind: 'xml', partName: name, xml: { partName: name, root, nextId: 1 } };
    const pkg = { parts: new Map([[name, part as PackagePart]]) };
    expect(chartLinkedParts(pkg)).toEqual([]);
    expect(visits()).toBe(0);
  });
});

describe('title and multilevel category choices', () => {
  const rich = (t: string) => `<c:rich><a:bodyPr/><a:p><a:r><a:t>${t}</a:t></a:r></a:p></c:rich>`;
  const ref = strRef('Data!$B$2', 1, pts([[0, 'Latest']]));
  const title = (tx: string) => `<c:title><c:tx>${tx}</c:tx></c:title>`;
  const titled = (chart: string) => chartOf(chartSpace(salesBars, { chart }));

  test('one choice of `CT_Tx` gives the title', () => {
    expect(titled(title(rich('Net')))).toMatchObject({ title: 'Net', malformed: 0 });
    expect(titled(title(ref))).toMatchObject({ title: 'Latest', malformed: 0 });
  });

  test('two titles, two `c:tx`, two choices, or another child give no title, in any order', () => {
    for (const chart of [
      title(rich('Net') + ref),
      title(ref + rich('Net')),
      title(ref + ref),
      title(rich('Net') + rich('Profit')),
      title(rich('Profit') + rich('Net')),
      title(rich('Net')) + title(ref),
      title(ref) + title(rich('Net')),
      title(`${rich('Net')}</c:tx><c:tx>${ref}`),
      title(`${rich('Net')}<c:v>Gross</c:v>`),
    ]) {
      const preview = titled(chart);
      expect(preview.title).toBeUndefined();
      expect(preview.malformed).toBe(1);
    }
  });

  test('a multilevel cache with a `c:ptCount` after a level is malformed', () => {
    const level = `<c:lvl>${pts([[0, 'Latest']])}</c:lvl>`;
    const count = (n: number) => `<c:ptCount val="${n}"/>`;
    const categories = (body: string) =>
      chartOf(
        chartSpace(
          salesBars.replace(
            /<c:cat>.*?<\/c:cat>/,
            `<c:cat><c:multiLvlStrRef><c:f>Data!$A$2</c:f><c:multiLvlStrCache>${body}</c:multiLvlStrCache></c:multiLvlStrRef></c:cat>`
          )
        )
      ).series[0]!.categories!;
    expect(categories(count(1) + level)).toMatchObject({ count: 1, malformed: false });
    for (const body of [
      level + count(0),
      count(1) + level + count(0),
      count(0) + level + count(1),
      count(1) + count(0) + level,
    ])
      expect(categories(body).malformed).toBe(true);
  });
});

describe('a point count that the scan of the cache confirms', () => {
  const point = pts([[0, 'Latest']]);
  const count = (n: number) => `<c:ptCount val="${n}"/>`;
  const level = `<c:lvl>${point}</c:lvl>`;
  const categories = (cache: string) =>
    chartOf(chartSpace(salesBars.replace(/<c:cat>.*?<\/c:cat>/, `<c:cat>${cache}</c:cat>`)))
      .series[0]!.categories!;
  const single = (body: string) =>
    categories(`<c:strRef><c:f>Data!$A$2</c:f><c:strCache>${body}</c:strCache></c:strRef>`);
  const multi = (body: string) =>
    categories(
      `<c:multiLvlStrRef><c:f>Data!$A$2</c:f><c:multiLvlStrCache>${body}</c:multiLvlStrCache></c:multiLvlStrRef>`
    );
  const shape = (v: ReturnType<typeof single>) => ({
    count: v.count,
    points: v.points.length,
    problems: v.problems,
    malformed: v.malformed,
  });

  test('drops a point past a count only when no other count contradicts it, in either order', () => {
    for (const read of [single, (b: string) => multi(b.replace(point, level))]) {
      expect(shape(read(count(1) + point))).toEqual({
        count: 1,
        points: 1,
        problems: 0,
        malformed: false,
      });
      // A confirmed count of 0 drops the point.
      expect(shape(read(count(0) + point))).toEqual({
        count: 0,
        points: 0,
        problems: 1,
        malformed: false,
      });
      // A second or late count: no count, and no point dropped for it, whatever the order.
      for (const body of [
        count(0) + point + count(1),
        count(1) + point + count(0),
        point + count(0),
        count(0) + count(1) + point,
      ])
        expect(shape(read(body))).toEqual({
          count: undefined,
          points: 1,
          problems: 0,
          malformed: true,
        });
    }
  });

  test('an element after `c:extLst` is out of place', () => {
    for (const body of [`<c:extLst/>${count(0)}${point}`, `${count(1)}<c:extLst/>${point}`]) {
      expect(shape(single(body))).toEqual({
        count: undefined,
        points: 1,
        problems: 0,
        malformed: true,
      });
    }
    expect(multi(`${count(1)}<c:extLst/>${level}`).malformed).toBe(true);
    expect(shape(single(`${count(1)}${point}<c:extLst/>`)).malformed).toBe(false);
  });
});

describe('a preview pass over more parts than the entry limit', () => {
  const body = lineChart(pts([[0, 1]]));
  const parts = (n: number, from = 0) =>
    open(
      chartWorkbook(
        Array.from({ length: n }, (_, i) => [`chart${from + i + 1}.xml`, body] as const)
      )
    );
  const read = (cache: DrawingPreviewCache, pkg: XlsxPackage) => {
    cache.beginPass();
    for (const t of targets(pkg))
      if (!isRefusal(t) && t.kind === 'chart') chartPreview(cache, t.chart);
  };

  test('keeps the first parts, and a repeated pass decodes only the parts past the limit', () => {
    const pkg = parts(5);
    const cache = new DrawingPreviewCache({ maxEntries: 3 });
    read(cache, pkg);
    expect(cache.work()).toMatchObject({ decodedObjects: 5, evictions: 0, notRetained: 2 });
    for (let pass = 0; pass < 3; pass += 1) {
      cache.resetWork();
      read(cache, pkg);
      expect(cache.work()).toMatchObject({ cacheHits: 3, decodedObjects: 2, evictions: 0 });
      expect(cache.size()).toBe(3);
    }
  });

  test('a later pass over other parts evicts the entries of the earlier pass', () => {
    const cache = new DrawingPreviewCache({ maxEntries: 3 });
    read(cache, parts(3));
    cache.resetWork();
    read(cache, parts(3, 3));
    expect(cache.work()).toMatchObject({ decodedObjects: 3, evictions: 3, notRetained: 0 });
    expect(cache.size()).toBe(3);
  });

  test('outside a pass, the least recently read entry goes first', () => {
    const cache = new DrawingPreviewCache({ maxEntries: 3 });
    for (const t of targets(parts(5)))
      if (!isRefusal(t) && t.kind === 'chart') chartPreview(cache, t.chart);
    expect(cache.work()).toMatchObject({ decodedObjects: 5, evictions: 2, notRetained: 0 });
  });
});
