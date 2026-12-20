// Synthetic workbooks with charts, chart sheets, diagrams, fallbacks, shared relationships, and
// unknown extensions (change `workbook-diagrams`, task 1.2). Tests build them at run time. They
// are not in the fixture catalog yet: a catalog fixture needs its reference PDF and its save
// check record, which come with the preview paint (task 2.2).
//
// The parts follow ECMA-376 Part 1: a Drawings part (12.3.8) with `xdr:graphicFrame`
// (20.5.2.16) frames, Chart parts (14.2.1) with `c:chartSpace` (21.2.2.29), a Chartsheet part
// (12.3.2) with `x:chartsheet` (18.3.1.12), and the four diagram parts (14.2.3 to 14.2.6) that
// `dgm:relIds` (21.4.2.22) names. The extension chart, the diagram fallback drawing, and their
// relationship types are extensions that ECMA-376 does not define. The fixtures use them as
// opaque content that a save keeps.
//
// The stored chart caches are sparse on purpose: a gap at an index is not a zero.

import { c, row, type FixtureSheet, type FixtureWorkbook } from './builder.ts';

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS_C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const NS_DGM = 'http://schemas.openxmlformats.org/drawingml/2006/diagram';
const NS_DSP = 'http://schemas.microsoft.com/office/drawing/2008/diagram';
const NS_MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const NS_CX = 'http://schemas.microsoft.com/office/drawing/2014/chartex';
const NS_CX1 = 'http://schemas.microsoft.com/office/drawing/2015/9/8/chartex';
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const DML = 'application/vnd.openxmlformats-officedocument.drawingml';

export const PREVIEW_TYPES = Object.freeze({
  chart: `${DML}.chart+xml`,
  chartsheet: 'application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml',
  diagramData: `${DML}.diagramData+xml`,
  diagramLayout: `${DML}.diagramLayout+xml`,
  diagramStyle: `${DML}.diagramStyle+xml`,
  diagramColors: `${DML}.diagramColors+xml`,
  chartEx: 'application/vnd.ms-office.chartex+xml',
  diagramDrawing: 'application/vnd.ms-office.drawingml.diagramDrawing+xml',
});

export const PREVIEW_RELS = Object.freeze({
  chart: `${R}/chart`,
  chartsheet: `${R}/chartsheet`,
  drawing: `${R}/drawing`,
  diagramData: `${R}/diagramData`,
  diagramLayout: `${R}/diagramLayout`,
  diagramStyle: `${R}/diagramQuickStyle`,
  diagramColors: `${R}/diagramColors`,
  package: `${R}/package`,
  diagramDrawing: 'http://schemas.microsoft.com/office/2007/relationships/diagramDrawing',
  chartEx: 'http://schemas.microsoft.com/office/2014/relationships/chartEx',
  /** A relationship type that no reader knows: content that a save keeps as it is. */
  unknown: 'urn:example:relationships/unknown-sibling',
});

const enc = new TextEncoder();
const bytes = (text: string) => enc.encode(text);

/** One relationship: `[id, type, target, external?]`. */
export type Rel = readonly [string, string, string, boolean?];

export function relsXml(list: readonly Rel[]): Uint8Array {
  return bytes(
    `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      list
        .map(
          ([id, type, target, external]) =>
            `<Relationship Id="${id}" Type="${type}" Target="${target}"${external ? ' TargetMode="External"' : ''}/>`
        )
        .join('') +
      '</Relationships>'
  );
}

const marker = (tag: string, col: number, r: number) =>
  `<xdr:${tag}><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${r}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;

/** A two-cell anchor from (col, row) to (col2, row2), 0-based, around `body`. */
export const twoCell = (from: [number, number], to: [number, number], body: string, attrs = '') =>
  `<xdr:twoCellAnchor${attrs}>${marker('from', ...from)}${marker('to', ...to)}${body}<xdr:clientData/></xdr:twoCellAnchor>`;

const frame = (id: number, name: string, graphicData: string) =>
  `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${id}" name="${name}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>` +
  '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>' +
  `<a:graphic>${graphicData}</a:graphic></xdr:graphicFrame>`;

/** A chart frame (`c:chart`, `CT_RelId`) with the relationship id `relId`. */
export const chartFrame = (id: number, relId: string) =>
  frame(
    id,
    `Chart ${id}`,
    `<a:graphicData uri="${NS_C}"><c:chart xmlns:c="${NS_C}" r:id="${relId}"/></a:graphicData>`
  );

/** A diagram frame (`dgm:relIds`). */
export const diagramFrame = (id: number, dm: string, lo: string, qs: string, cs: string) =>
  frame(
    id,
    `Diagram ${id}`,
    `<a:graphicData uri="${NS_DGM}"><dgm:relIds xmlns:dgm="${NS_DGM}" r:dm="${dm}" r:lo="${lo}" r:qs="${qs}" r:cs="${cs}"/></a:graphicData>`
  );

/** A frame of an object that core does not read. */
export const otherFrame = (id: number, uri: string) =>
  frame(id, `Object ${id}`, `<a:graphicData uri="${uri}"/>`);

const v = (x: string | number) => `<c:v>${x}</c:v>`;

/** Points of a cache: `[idx, value]`. A value is written as stored, numbers as text. */
export const pts = (list: readonly (readonly [number | string, string | number])[]) =>
  list.map(([idx, x]) => `<c:pt idx="${idx}">${v(x)}</c:pt>`).join('');

export const numRef = (f: string, count: number | undefined, points: string) =>
  `<c:numRef><c:f>${f}</c:f><c:numCache><c:formatCode>General</c:formatCode>` +
  `${count === undefined ? '' : `<c:ptCount val="${count}"/>`}${points}</c:numCache></c:numRef>`;

export const strRef = (f: string, count: number, points: string) =>
  `<c:strRef><c:f>${f}</c:f><c:strCache><c:ptCount val="${count}"/>${points}</c:strCache></c:strRef>`;

/** One series of a chart group. `body` holds `c:tx`, `c:cat`, `c:val`, and the like. */
export const ser = (idx: number, body: string) =>
  `<c:ser><c:idx val="${idx}"/><c:order val="${idx}"/>${body}</c:ser>`;

/** A Chart part (`c:chartSpace`) with `groups` in its plot area. */
export function chartSpace(
  groups: string,
  opts: { before?: string; after?: string; chart?: string } = {}
) {
  return bytes(
    `${XML}<c:chartSpace xmlns:c="${NS_C}" xmlns:a="${NS_A}" xmlns:r="${R}">` +
      `${opts.before ?? ''}<c:chart>${opts.chart ?? ''}<c:plotArea><c:layout/>${groups}</c:plotArea>` +
      '<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>' +
      `${opts.after ?? ''}</c:chartSpace>`
  );
}

/** A bar chart group with two series over `Data`: one sparse cache with a gap, one literal. */
export const salesBars =
  '<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>' +
  ser(
    0,
    `<c:tx>${strRef('Data!$B$1', 1, pts([[0, 'Sales']]))}</c:tx>` +
      `<c:cat>${strRef(
        'Data!$A$2:$A$5',
        4,
        pts([
          [0, 'North'],
          [1, ''],
          [2, 'South'],
          [3, 'West'],
        ])
      )}</c:cat>` +
      `<c:val>${numRef(
        'Data!$B$2:$B$5',
        4,
        pts([
          [0, 10],
          [1, 0],
          [3, 40],
        ])
      )}</c:val>`
  ) +
  ser(
    1,
    '<c:tx><c:v>Plan</c:v></c:tx>' +
      `<c:val><c:numLit><c:ptCount val="4"/>${pts([
        [0, 12],
        [1, 22],
        [2, 32],
        [3, 42],
      ])}</c:numLit></c:val>`
  ) +
  '<c:axId val="10"/><c:axId val="20"/></c:barChart>' +
  '<c:catAx><c:axId val="10"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="20"/></c:catAx>' +
  '<c:valAx><c:axId val="20"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="10"/></c:valAx>';

/** A line chart whose series has a formula and no cache, and whose data is external. */
const unresolvedLine =
  '<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>' +
  ser(0, '<c:val><c:numRef><c:f>Data!$C$2:$C$5</c:f></c:numRef></c:val>') +
  '<c:axId val="30"/><c:axId val="40"/></c:lineChart>' +
  '<c:catAx><c:axId val="30"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="40"/></c:catAx>' +
  '<c:valAx><c:axId val="40"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="30"/></c:valAx>';

/** A pie chart with literal data only. */
const literalPie =
  '<c:pieChart><c:varyColors val="1"/>' +
  ser(
    0,
    '<c:tx><c:v>Share</c:v></c:tx>' +
      `<c:cat><c:strLit><c:ptCount val="3"/>${pts([
        [0, 'A'],
        [1, 'B'],
        [2, 'C'],
      ])}</c:strLit></c:cat>` +
      `<c:val><c:numLit><c:ptCount val="3"/>${pts([
        [0, 5],
        [1, 3],
        [2, 2],
      ])}</c:numLit></c:val>`
  ) +
  '<c:firstSliceAng val="0"/></c:pieChart>';

/** An unknown extension inside a chart: a save keeps it, a preview ignores it. */
const unknownChartExt =
  '<c:extLst><c:ext uri="{00000000-0000-4000-8000-000000000001}" xmlns:u="urn:example:unknown">' +
  '<u:payload><u:item>kept</u:item></u:payload></c:ext></c:extLst>';

const title =
  '<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>Sales by region</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>';

/** The data sheet that the charts name. */
export const dataSheet = (drawing?: FixtureSheet['drawing']): FixtureSheet => ({
  name: 'Data',
  rows:
    row(1, [c('A1', 'Region'), c('B1', 'Sales'), c('C1', 'Plan')]) +
    row(2, [c('A2', 'North'), c('B2', 10), c('C2', 12)]) +
    row(3, [c('B3', 0), c('C3', 22)]) +
    row(4, [c('A4', 'South'), c('C4', 32)]) +
    row(5, [c('A5', 'West'), c('B5', 40), c('C5', 42)]),
  ...(drawing ? { drawing } : {}),
});

const sheetWith = (name: string, anchors: string): FixtureSheet => ({
  name,
  rows: row(1, [c('A1', 1)]),
  drawing: { anchors },
});

/** One extra part of the builder: `[partName, contentType, bytes, workbook relationship type?]`. */
export type Extra = readonly [string, string, Uint8Array, string?];

/**
 * One chart sheet `Chart1` over the chart part `chartPart`: the chart sheet part, its drawing,
 * and their relationships, as extra parts of the builder. Put them first among the extra parts:
 * the workbook relationship of the chart sheet part is then `rIdX1`.
 */
function chartSheetParts(chartPart: string): Extra[] {
  return [
    [
      '/xl/chartsheets/sheet1.xml',
      PREVIEW_TYPES.chartsheet,
      bytes(
        `${XML}<chartsheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${R}">` +
          '<sheetPr/><sheetViews><sheetView zoomToFit="1" workbookViewId="0"/></sheetViews>' +
          '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>' +
          '<drawing r:id="rId1"/></chartsheet>'
      ),
      PREVIEW_RELS.chartsheet,
    ],
    [
      '/xl/chartsheets/_rels/sheet1.xml.rels',
      '',
      relsXml([['rId1', PREVIEW_RELS.drawing, '../drawings/drawing9.xml']]),
    ],
    [
      '/xl/drawings/drawing9.xml',
      'application/vnd.openxmlformats-officedocument.drawing+xml',
      bytes(
        `${XML}<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="${NS_A}" xmlns:r="${R}">` +
          '<xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="8666667" cy="6300000"/>' +
          `${chartFrame(2, 'rId1')}<xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>`
      ),
    ],
    [
      '/xl/drawings/_rels/drawing9.xml.rels',
      '',
      relsXml([['rId1', PREVIEW_RELS.chart, chartPart]]),
    ],
  ];
}

/** The four diagram parts of 14.2.3 to 14.2.6 with the number `n`, around the data model `model`. */
export const diagramParts = (n: number, model: string): Extra[] => [
  [`/xl/diagrams/data${n}.xml`, PREVIEW_TYPES.diagramData, bytes(model)],
  [
    `/xl/diagrams/layout${n}.xml`,
    PREVIEW_TYPES.diagramLayout,
    bytes(
      `${XML}<dgm:layoutDef xmlns:dgm="${NS_DGM}" uniqueId="urn:example:layout/list"><dgm:layoutNode name="root"/></dgm:layoutDef>`
    ),
  ],
  [
    `/xl/diagrams/quickStyle${n}.xml`,
    PREVIEW_TYPES.diagramStyle,
    bytes(
      `${XML}<dgm:styleDef xmlns:dgm="${NS_DGM}" xmlns:a="${NS_A}" uniqueId="urn:example:style/plain"><dgm:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></dgm:scene3d><dgm:styleLbl name="node0"/></dgm:styleDef>`
    ),
  ],
  [
    `/xl/diagrams/colors${n}.xml`,
    PREVIEW_TYPES.diagramColors,
    bytes(
      `${XML}<dgm:colorsDef xmlns:dgm="${NS_DGM}" xmlns:a="${NS_A}" uniqueId="urn:example:colors/plain"/>`
    ),
  ],
];

/**
 * A data model with a document point, three nodes, an assistant, a presentation point, and
 * connections that make a cycle (A to B, B to C, C to A). `fallback` is the relationship id of
 * the fallback drawing extension, when it has one. With `acyclic`, the parent-of connections
 * (`ST_CxnType`, ECMA-376 Part 1, 21.4.7.23) make a tree in place of the cycle: the last
 * connection goes from the first node to the assistant, so every point except the presentation
 * point has one parent.
 */
export function diagramModel(fallback?: string, opts: { readonly acyclic?: boolean } = {}): string {
  const node = (id: string, text: string, type = '') =>
    `<dgm:pt modelId="${id}"${type ? ` type="${type}"` : ''}><dgm:prSet/><dgm:spPr/><dgm:t><a:bodyPr/><a:p><a:r><a:t>${text}</a:t></a:r></a:p></dgm:t></dgm:pt>`;
  const cxn = (id: string, src: string, dest: string, type = '') =>
    `<dgm:cxn modelId="${id}"${type ? ` type="${type}"` : ''} srcId="${src}" destId="${dest}" srcOrd="0" destOrd="0"/>`;
  return (
    `${XML}<dgm:dataModel xmlns:dgm="${NS_DGM}" xmlns:a="${NS_A}"><dgm:ptLst>` +
    `<dgm:pt modelId="0" type="doc"><dgm:prSet/><dgm:spPr/><dgm:t><a:bodyPr/><a:p/></dgm:t></dgm:pt>` +
    node('1', 'Plan') +
    node('2', 'Build') +
    node('3', 'Check') +
    node('4', 'Help', 'asst') +
    '<dgm:pt modelId="9" type="pres"><dgm:prSet/><dgm:spPr/></dgm:pt>' +
    '</dgm:ptLst><dgm:cxnLst>' +
    cxn('11', '0', '1') +
    cxn('12', '1', '2') +
    cxn('13', '2', '3') +
    (opts.acyclic ? cxn('14', '1', '4') : cxn('14', '3', '1')) +
    cxn('15', '9', '1', 'presOf') +
    '</dgm:cxnLst><dgm:bg/><dgm:whole/>' +
    (fallback
      ? `<dgm:extLst><a:ext uri="urn:example:fallback"><dsp:dataModelExt xmlns:dsp="${NS_DSP}" relId="${fallback}" minVer="urn:example:min"/></a:ext></dgm:extLst>`
      : '') +
    '</dgm:dataModel>'
  );
}

/** The fallback drawing of a diagram: an empty shape tree. */
export const fallbackDrawing = bytes(
  `${XML}<dsp:drawing xmlns:dsp="${NS_DSP}" xmlns:a="${NS_A}"><dsp:spTree><dsp:nvGrpSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvGrpSpPr/></dsp:nvGrpSpPr><dsp:grpSpPr/></dsp:spTree></dsp:drawing>`
);

/** A shape that a producer stores as the fallback of an extension chart. */
const fallbackShape =
  '<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="5" name="Fallback 5"/><xdr:cNvSpPr/></xdr:nvSpPr>' +
  '<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></xdr:spPr>' +
  '<xdr:txBody><a:bodyPr/><a:p><a:r><a:t>This object needs a newer reader.</a:t></a:r></a:p></xdr:txBody></xdr:sp>';

const chartExPart = bytes(
  `${XML}<cx:chartSpace xmlns:cx="${NS_CX}" xmlns:a="${NS_A}" xmlns:r="${R}"><cx:chartData><cx:data id="0"><cx:numDim type="val"><cx:f>Data!$B$2:$B$5</cx:f></cx:numDim></cx:data></cx:chartData><cx:chart><cx:plotArea><cx:plotAreaRegion><cx:series layoutId="clusteredColumn"><cx:dataId val="0"/></cx:series></cx:plotAreaRegion></cx:plotArea></cx:chart></cx:chartSpace>`
);

/** One named fixture: a workbook and what it covers. */
export interface DrawingPreviewCase {
  readonly name: string;
  readonly purpose: string;
  readonly workbook: () => FixtureWorkbook;
}

/** The drawing part of the n-th sheet (1-based) in a built workbook. */
export const drawingPartName = (n: number) => `/xl/drawings/drawing${n}.xml`;
const drawingRels = (n: number, list: readonly Rel[]): Extra => [
  `/xl/drawings/_rels/drawing${n}.xml.rels`,
  '',
  relsXml(list),
];

export const DRAWING_PREVIEW_CASES: readonly DrawingPreviewCase[] = [
  {
    name: 'chart-frame',
    purpose:
      'A visible bar chart with a sparse stored cache, a literal series, a title and an unknown chart sibling, and an offscreen line chart with an unresolved binding and external data.',
    workbook: () => ({
      sheets: [
        dataSheet({
          anchors:
            twoCell([4, 1], [10, 16], chartFrame(2, 'rId1')) +
            twoCell([4, 400], [10, 416], chartFrame(3, 'rId2')),
        }),
      ],
      extraParts: [
        drawingRels(1, [
          ['rId1', PREVIEW_RELS.chart, '../charts/chart1.xml'],
          ['rId2', PREVIEW_RELS.chart, '../charts/chart2.xml'],
        ]),
        [
          '/xl/charts/chart1.xml',
          PREVIEW_TYPES.chart,
          chartSpace(salesBars, { chart: title, after: unknownChartExt }),
        ],
        [
          '/xl/charts/_rels/chart1.xml.rels',
          '',
          relsXml([['rId1', PREVIEW_RELS.unknown, 'sibling1.xml']]),
        ],
        [
          '/xl/charts/sibling1.xml',
          '',
          bytes(`${XML}<u:sibling xmlns:u="urn:example:unknown"><u:keep/></u:sibling>`),
        ],
        [
          '/xl/charts/chart2.xml',
          PREVIEW_TYPES.chart,
          chartSpace(unresolvedLine, {
            after: '<c:externalData r:id="rId1"><c:autoUpdate val="0"/></c:externalData>',
          }),
        ],
        [
          '/xl/charts/_rels/chart2.xml.rels',
          '',
          relsXml([['rId1', PREVIEW_RELS.package, 'https://example.invalid/source.xlsx', true]]),
        ],
      ],
    }),
  },
  {
    name: 'chart-sheet',
    purpose:
      'A chart sheet whose drawing holds one absolute anchor with a pie chart of literal data.',
    workbook: () => ({
      sheets: [dataSheet()],
      extraParts: [
        ...chartSheetParts('../charts/chart1.xml'),
        ['/xl/charts/chart1.xml', PREVIEW_TYPES.chart, chartSpace(literalPie)],
      ],
      extraSheets: '<sheet name="Chart1" sheetId="9" r:id="rIdX1"/>',
    }),
  },
  {
    name: 'diagram',
    purpose:
      'A diagram with a cyclic data model and a fallback drawing, and a diagram with no fallback and no layout part.',
    workbook: () => ({
      sheets: [
        dataSheet({
          anchors:
            twoCell([4, 1], [9, 10], diagramFrame(2, 'rId1', 'rId2', 'rId3', 'rId4')) +
            twoCell([4, 12], [9, 20], diagramFrame(3, 'rId6', 'rId9', 'rId8', 'rId9')),
        }),
      ],
      extraParts: [
        drawingRels(1, [
          ['rId1', PREVIEW_RELS.diagramData, '../diagrams/data1.xml'],
          ['rId2', PREVIEW_RELS.diagramLayout, '../diagrams/layout1.xml'],
          ['rId3', PREVIEW_RELS.diagramStyle, '../diagrams/quickStyle1.xml'],
          ['rId4', PREVIEW_RELS.diagramColors, '../diagrams/colors1.xml'],
          ['rId5', PREVIEW_RELS.diagramDrawing, '../diagrams/drawing1.xml'],
          ['rId6', PREVIEW_RELS.diagramData, '../diagrams/data2.xml'],
          ['rId8', PREVIEW_RELS.diagramStyle, '../diagrams/quickStyle1.xml'],
          ['rId9', PREVIEW_RELS.diagramColors, '../diagrams/colors1.xml'],
        ]),
        ...diagramParts(1, diagramModel('rId5')),
        ['/xl/diagrams/data2.xml', PREVIEW_TYPES.diagramData, bytes(diagramModel())],
        ['/xl/diagrams/drawing1.xml', PREVIEW_TYPES.diagramDrawing, fallbackDrawing],
      ],
    }),
  },
  {
    name: 'chart-fallback',
    purpose:
      'An extension chart in markup-compatibility content with a fallback shape, and a frame of an object that core does not read.',
    workbook: () => ({
      sheets: [
        dataSheet({
          anchors:
            `<mc:AlternateContent xmlns:mc="${NS_MC}"><mc:Choice xmlns:cx1="${NS_CX1}" Requires="cx1">` +
            twoCell(
              [4, 1],
              [10, 16],
              frame(
                4,
                'Extension chart 4',
                `<a:graphicData uri="${NS_CX}"><cx:chart xmlns:cx="${NS_CX}" r:id="rId1"/></a:graphicData>`
              )
            ) +
            '</mc:Choice><mc:Fallback>' +
            twoCell([4, 1], [10, 16], fallbackShape) +
            '</mc:Fallback></mc:AlternateContent>' +
            twoCell([4, 18], [10, 30], otherFrame(6, 'urn:example:object')),
        }),
      ],
      extraParts: [
        drawingRels(1, [['rId1', PREVIEW_RELS.chartEx, '../charts/chartEx1.xml']]),
        ['/xl/charts/chartEx1.xml', PREVIEW_TYPES.chartEx, chartExPart],
      ],
    }),
  },
  {
    name: 'shared-chart',
    purpose:
      'Two drawings on two sheets relate to one chart part, with different relationship ids.',
    workbook: () => ({
      sheets: [
        dataSheet({ anchors: twoCell([4, 1], [10, 16], chartFrame(2, 'rId1')) }),
        sheetWith('Copy', twoCell([1, 1], [7, 16], chartFrame(2, 'rId7'))),
      ],
      extraParts: [
        drawingRels(1, [['rId1', PREVIEW_RELS.chart, '../charts/chart1.xml']]),
        drawingRels(2, [['rId7', PREVIEW_RELS.chart, '/xl/charts/chart1.xml']]),
        ['/xl/charts/chart1.xml', PREVIEW_TYPES.chart, chartSpace(salesBars)],
      ],
    }),
  },
  {
    name: 'unknown-extension',
    purpose:
      'A chart with an unknown extension and an unknown relationship of its drawing, which a save keeps.',
    workbook: () => ({
      sheets: [dataSheet({ anchors: twoCell([4, 1], [10, 16], chartFrame(2, 'rId1')) })],
      extraParts: [
        drawingRels(1, [
          ['rId1', PREVIEW_RELS.chart, '../charts/chart1.xml'],
          ['rId2', PREVIEW_RELS.unknown, '../custom/item1.bin'],
        ]),
        [
          '/xl/charts/chart1.xml',
          PREVIEW_TYPES.chart,
          chartSpace(salesBars, { after: unknownChartExt }),
        ],
        ['/xl/custom/item1.bin', 'application/octet-stream', new Uint8Array([0, 1, 2, 3, 255])],
      ],
    }),
  },
];

/** The case named `name`. */
export function drawingPreviewCase(name: string): DrawingPreviewCase {
  const found = DRAWING_PREVIEW_CASES.find((x) => x.name === name);
  if (!found) throw new Error(`no drawing preview case ${name}`);
  return found;
}

/**
 * A workbook whose data sheet holds one chart frame per entry of `charts`, each at its own row,
 * with the chart part bytes and the relationships that `rels` adds. The hostile reader tests
 * build their cases with it.
 */
export function chartWorkbook(
  charts: readonly (readonly [string, Uint8Array])[],
  opts: { rels?: readonly Rel[]; type?: string; spacing?: number } = {}
): FixtureWorkbook {
  const spacing = opts.spacing ?? 20;
  return {
    sheets: [
      dataSheet({
        anchors: charts
          .map((_, i) =>
            twoCell([4, i * spacing], [10, i * spacing + 15], chartFrame(i + 2, `rId${i + 1}`))
          )
          .join(''),
      }),
    ],
    extraParts: [
      drawingRels(1, [
        ...charts.map(([name], i): Rel => [`rId${i + 1}`, PREVIEW_RELS.chart, `../charts/${name}`]),
        ...(opts.rels ?? []),
      ]),
      ...charts.map(([name, body]): Extra => [
        `/xl/charts/${name}`,
        opts.type ?? PREVIEW_TYPES.chart,
        body,
      ]),
    ],
  };
}
