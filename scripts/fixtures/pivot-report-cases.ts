// Synthetic pivot table workbooks for the report preview of core (change
// `workbook-pivot-tables`, task 1.2). Every case is built by this script, from the worked case of
// that change's design ("Local acceptance"): source rows (East, A, 10), (East, B, 30), and
// (West, A, 20) on sheet `Data`, one report `Sales` with region on rows and product on columns,
// and one report `Filtered` that shares the cache and filters product to A.
//
// The parts follow ECMA-376 Part 1, 12.3.11 (Pivot Table Part), 12.3.12 (Pivot Table Cache
// Definition Part), and 12.3.13 (Pivot Table Cache Records Part). The workbook lists the cache
// in `x:pivotCaches` (`CT_PivotCaches`, 18.2.18) with `x:pivotCache` (`CT_PivotCache`, 18.2.17).
// Each report part is `x:pivotTableDefinition` (`CT_pivotTableDefinition`, 18.10.1.73) with its
// `x:location` (`CT_Location`, 18.10.1.49). The cache is `x:pivotCacheDefinition`
// (`CT_PivotCacheDefinition`, 18.10.1.67) with `x:cacheSource` (`CT_CacheSource`, 18.10.1.7),
// `x:worksheetSource` (`CT_WorksheetSource`, 18.10.1.95), `x:cacheField` (`CT_CacheField`,
// 18.10.1.3), and `x:sharedItems` (`CT_SharedItems`, 18.10.1.90) with `x:s` (`CT_String`,
// 18.10.1.85) items. The records are `x:pivotCacheRecords` (`CT_PivotCacheRecords`, 18.10.1.68)
// with `x:r` (`CT_Record`, 18.10.1.77), `x:x` (`CT_Index`, 18.10.1.97), and `x:n` (`CT_Number`,
// 18.10.1.60). Tests add `x:m` (`CT_Missing`, 18.10.1.50), `x:b` (`CT_Boolean`, 18.10.1.2), `x:e`
// (`CT_Error`, 18.10.1.27), and `x:d` (`CT_DateTime`, 18.10.1.21) values through `fieldsXml` and
// `recordsXml`.
//
// The stored output cells hold the values that a refresh of the worked case gives, written by
// hand, so a test can compare the shown cells with an independent answer. No case is in the
// fixture catalog: a catalog fixture needs a reference PDF and a save-check record, and no case
// has them yet. Every external target is under the reserved `example.invalid` domain, and nothing
// reads it.

import {
  buildXlsx,
  c,
  esc,
  NS_R,
  NS_X,
  REL_BASE,
  row,
  type FixtureSheet,
  type FixtureWorkbook,
} from './builder.ts';

const SML = 'application/vnd.openxmlformats-officedocument.spreadsheetml';
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const enc = new TextEncoder();

/** The content types of 12.3.11, 12.3.12, 12.3.13, and 12.3.4 (Connections Part). */
export const PIVOT_CONTENT_TYPE = Object.freeze({
  table: `${SML}.pivotTable+xml`,
  cache: `${SML}.pivotCacheDefinition+xml`,
  records: `${SML}.pivotCacheRecords+xml`,
  connections: `${SML}.connections+xml`,
});

/** The relationship types of the same parts. */
export const PIVOT_REL = Object.freeze({
  table: `${REL_BASE}/pivotTable`,
  cache: `${REL_BASE}/pivotCacheDefinition`,
  records: `${REL_BASE}/pivotCacheRecords`,
  connections: `${REL_BASE}/connections`,
});

/** A marker for unknown extension content. A test looks for it in the saved bytes. */
export const UNKNOWN_EXTENSION_MARK = 'urn:example:pivot-preview-extension';

/** The source rows of the worked case, as (region, product, amount). */
export const WORKED_SOURCE: readonly (readonly [string, string, number])[] = [
  ['East', 'A', 10],
  ['East', 'B', 30],
  ['West', 'A', 20],
];

/** One report of a case. */
export interface PivotReportSpec {
  readonly name: string;
  /** `x:location/@ref`. */
  readonly ref: string;
  readonly firstHeaderRow?: number;
  readonly firstDataRow?: number;
  readonly firstDataCol?: number;
  readonly rowPageCount?: number;
  readonly colPageCount?: number;
  /** `x:pivotTableDefinition/@cacheId`. The workbook lists cache id 5. */
  readonly cacheId?: number;
  /** `x:rowFields`, `x:colFields`, `x:pageFields`, and `x:dataFields` field indexes. */
  readonly rows?: readonly number[];
  readonly cols?: readonly number[];
  readonly pages?: readonly number[];
  /**
   * `x:pageField/@item` (`CT_PageField`, ECMA-376 Part 1, 18.10.1.62) of each page field: the
   * selected item. The items of a field are in shared item order, so item 0 of the product field
   * is `A`.
   */
  readonly pageItem?: number;
  readonly data?: readonly number[];
  /**
   * The `x:i` elements (`CT_I`) of `x:rowItems` (`CT_rowItems`, ECMA-376 Part 1, 18.10.1.84) and
   * of `x:colItems` (`CT_colItems`, 18.10.1.17): the items of each output row and column. No
   * element when absent.
   */
  readonly rowItems?: string;
  readonly colItems?: string;
  /** The number of `x:pivotField` elements. The cache has 3 fields. */
  readonly pivotFields?: number;
  /** The stored output cells on the report sheet, as `x:c` XML by row number. */
  readonly output?: ReadonlyMap<number, readonly string[]>;
  /** Write an `x:extLst` with unknown content in the report part. */
  readonly extension?: boolean;
  /** Write no relationship from the report part to the cache. */
  readonly noCacheRelationship?: boolean;
  /** Raw XML in place of the whole part. */
  readonly rawXml?: string;
}

/** The cache of a case. */
export interface PivotCacheSpec {
  readonly invalid?: boolean;
  readonly saveData?: boolean;
  readonly refreshOnLoad?: boolean;
  readonly enableRefresh?: boolean;
  /** `present` writes the records part; `absent` writes no relationship; `dangling` names no part. */
  readonly records?: 'present' | 'absent' | 'dangling';
  /** The source: a sheet range, a named range, an external connection, or a missing sheet. */
  readonly source?: 'worksheet' | 'named' | 'external' | 'missing-sheet' | 'consolidation';
  readonly extension?: boolean;
  /** `x:cacheField` XML in place of the three fields of the worked case. */
  readonly fieldsXml?: string;
  /** `x:r` XML in place of the records of the worked case. */
  readonly recordsXml?: string;
  /** Extra attributes of `x:pivotCacheDefinition`, such as a stated record count. */
  readonly attrs?: string;
  /** Raw XML in place of the whole cache definition part. */
  readonly rawXml?: string;
}

export interface PivotCaseOptions {
  readonly cache?: PivotCacheSpec;
  /** The reports, all on sheet `Report`. Both reports of the worked case when absent. */
  readonly reports?: readonly PivotReportSpec[];
  /** How the workbook lists the cache: by id 5, by another id, or not at all. */
  readonly workbookCache?: 'listed' | 'other-id' | 'unlisted';
  /** Write no cache definition part (its relationships still name it). */
  readonly noCachePart?: boolean;
  /** Write a connections part with one connection, for the external source. */
  readonly connections?: boolean;
  /** The source cells on sheet `Data`. The worked case when absent. */
  readonly source?: readonly (readonly [string, string, number])[];
}

/** The stored output of report `Sales` at `A3:D7`, as a refresh of the worked case gives it. */
export function salesOutput(): ReadonlyMap<number, readonly string[]> {
  return new Map([
    [3, [c('A3', 'Sum of Amount'), c('B3', 'Product')]],
    [4, [c('A4', 'Region'), c('B4', 'A'), c('C4', 'B'), c('D4', 'Grand Total')]],
    [5, [c('A5', 'East'), c('B5', 10), c('C5', 30), c('D5', 40)]],
    // The missing West/B combination stays empty (design, "Local acceptance").
    [6, [c('A6', 'West'), c('B6', 20), c('D6', 20)]],
    [7, [c('A7', 'Grand Total'), c('B7', 30), c('C7', 30), c('D7', 60)]],
  ]);
}

/** The stored output of report `Filtered` at `F3:F4`, with its page field at `F1:G1`. */
export function filteredOutput(): ReadonlyMap<number, readonly string[]> {
  return new Map([
    [1, [c('F1', 'Product'), c('G1', 'A')]],
    [3, [c('F3', 'Sum of Amount')]],
    [4, [c('F4', 30)]],
  ]);
}

/** Report `Sales` of the worked case. */
export const SALES: PivotReportSpec = {
  name: 'Sales',
  ref: 'A3:D7',
  firstHeaderRow: 1,
  firstDataRow: 2,
  firstDataCol: 1,
  rows: [0],
  cols: [1],
  data: [2],
  output: salesOutput(),
};

/**
 * Report `Filtered` of the worked case: it shares the cache, and its page field selects item 0
 * of the product field, `A`. The stored total is 30, the sum of the two `A` records.
 */
export const FILTERED: PivotReportSpec = {
  name: 'Filtered',
  ref: 'F3:F4',
  firstHeaderRow: 1,
  firstDataRow: 1,
  firstDataCol: 0,
  rowPageCount: 1,
  colPageCount: 1,
  pages: [1],
  pageItem: 0,
  data: [2],
  output: filteredOutput(),
};

const ext = (where: string) =>
  `<extLst><ext uri="${UNKNOWN_EXTENSION_MARK}"><u:${where} xmlns:u="${UNKNOWN_EXTENSION_MARK}" keep="1"/></ext></extLst>`;

const WORKED_FIELDS =
  '<cacheField name="Region" numFmtId="0"><sharedItems count="2"><s v="East"/><s v="West"/></sharedItems></cacheField>' +
  '<cacheField name="Product" numFmtId="0"><sharedItems count="2"><s v="A"/><s v="B"/></sharedItems></cacheField>' +
  '<cacheField name="Amount" numFmtId="0"><sharedItems containsSemiMixedTypes="0" containsString="0" containsNumber="1" containsInteger="1" minValue="10" maxValue="30"/></cacheField>';

/** The records of `source`, with the region and product as shared item indexes. */
function workedRecords(source: readonly (readonly [string, string, number])[]): string {
  const region = (r: string) => (r === 'East' ? 0 : 1);
  const product = (p: string) => (p === 'A' ? 0 : 1);
  return source
    .map(([r, p, n]) => `<r><x v="${region(r)}"/><x v="${product(p)}"/><n v="${n}"/></r>`)
    .join('');
}

function cacheSource(spec: PivotCacheSpec): string {
  switch (spec.source ?? 'worksheet') {
    case 'worksheet':
      return '<cacheSource type="worksheet"><worksheetSource ref="A1:C4" sheet="Data"/></cacheSource>';
    case 'named':
      return '<cacheSource type="worksheet"><worksheetSource name="SalesSource"/></cacheSource>';
    case 'missing-sheet':
      return '<cacheSource type="worksheet"><worksheetSource ref="A1:C4" sheet="Gone"/></cacheSource>';
    case 'external':
      return '<cacheSource type="external" connectionId="1"/>';
    case 'consolidation':
      return '<cacheSource type="consolidation"><consolidation><rangeSets count="1"><rangeSet ref="A1:C4" sheet="Data"/></rangeSets></consolidation></cacheSource>';
  }
}

function cacheXml(spec: PivotCacheSpec, source: PivotCaseOptions['source']): string {
  if (spec.rawXml !== undefined) return spec.rawXml;
  const records = spec.records ?? 'present';
  const attrs = [
    records === 'absent' ? '' : ' r:id="rId1"',
    spec.invalid ? ' invalid="1"' : '',
    spec.saveData === false ? ' saveData="0"' : '',
    spec.refreshOnLoad ? ' refreshOnLoad="1"' : '',
    spec.enableRefresh === false ? ' enableRefresh="0"' : '',
    ' createdVersion="3" refreshedVersion="3" minRefreshableVersion="3"',
    records === 'present' && !spec.attrs?.includes('recordCount')
      ? ` recordCount="${(source ?? WORKED_SOURCE).length}"`
      : '',
    spec.attrs ? ` ${spec.attrs}` : '',
  ].join('');
  const fields = spec.fieldsXml ?? WORKED_FIELDS;
  const count = (fields.match(/<cacheField[\s>]/g) ?? []).length;
  return (
    `${XML}<pivotCacheDefinition xmlns="${NS_X}" xmlns:r="${NS_R}"${attrs}>` +
    cacheSource(spec) +
    `<cacheFields count="${count}">${fields}</cacheFields>` +
    (spec.extension ? ext('cache') : '') +
    '</pivotCacheDefinition>'
  );
}

function recordsXml(spec: PivotCacheSpec, source: PivotCaseOptions['source']): string {
  const body = spec.recordsXml ?? workedRecords(source ?? WORKED_SOURCE);
  const count = (body.match(/<r[\s>]/g) ?? []).length;
  return `${XML}<pivotCacheRecords xmlns="${NS_X}" count="${count}">${body}</pivotCacheRecords>`;
}

const fieldList = (
  name: string,
  item: (x: number) => string,
  list: readonly number[] | undefined
) => (list?.length ? `<${name} count="${list.length}">${list.map(item).join('')}</${name}>` : '');

const itemList = (name: string, items: string | undefined) =>
  items ? `<${name} count="${(items.match(/<i[\s/>]/g) ?? []).length}">${items}</${name}>` : '';

function reportXml(spec: PivotReportSpec): string {
  if (spec.rawXml !== undefined) return spec.rawXml;
  const axis = (i: number) =>
    spec.rows?.includes(i)
      ? ' axis="axisRow"'
      : spec.cols?.includes(i)
        ? ' axis="axisCol"'
        : spec.pages?.includes(i)
          ? ' axis="axisPage"'
          : '';
  const n = spec.pivotFields ?? 3;
  // The region and product fields of the worked case have two shared items each. A field on an
  // axis lists them as `x:item` (`CT_Item`, 18.10.1.45) in shared item order, then its default
  // subtotal.
  const items = (i: number) =>
    i < 2 && axis(i)
      ? '<items count="3"><item x="0"/><item x="1"/><item t="default"/></items>'
      : '';
  const pivotFields = Array.from({ length: n }, (_, i) => {
    const attrs = `${axis(i)}${spec.data?.includes(i) ? ' dataField="1"' : ''} showAll="0"`;
    const body = items(i);
    return body ? `<pivotField${attrs}>${body}</pivotField>` : `<pivotField${attrs}/>`;
  }).join('');
  return (
    `${XML}<pivotTableDefinition xmlns="${NS_X}" name="${esc(spec.name)}" cacheId="${spec.cacheId ?? 5}" dataCaption="Values" updatedVersion="3" minRefreshableVersion="3" createdVersion="3" outline="1" outlineData="1">` +
    `<location ref="${spec.ref}" firstHeaderRow="${spec.firstHeaderRow ?? 1}" firstDataRow="${spec.firstDataRow ?? 1}" firstDataCol="${spec.firstDataCol ?? 0}"` +
    (spec.rowPageCount ? ` rowPageCount="${spec.rowPageCount}"` : '') +
    (spec.colPageCount ? ` colPageCount="${spec.colPageCount}"` : '') +
    '/>' +
    `<pivotFields count="${n}">${pivotFields}</pivotFields>` +
    fieldList('rowFields', (x) => `<field x="${x}"/>`, spec.rows) +
    itemList('rowItems', spec.rowItems) +
    fieldList('colFields', (x) => `<field x="${x}"/>`, spec.cols) +
    itemList('colItems', spec.colItems) +
    fieldList(
      'pageFields',
      (x) =>
        `<pageField fld="${x}"${spec.pageItem === undefined ? '' : ` item="${spec.pageItem}"`} hier="-1"/>`,
      spec.pages
    ) +
    fieldList(
      'dataFields',
      (x) => `<dataField name="Sum of Amount" fld="${x}" baseField="0" baseItem="0"/>`,
      spec.data
    ) +
    '<pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/>' +
    (spec.extension ? ext('report') : '') +
    '</pivotTableDefinition>'
  );
}

const CONNECTIONS =
  `${XML}<connections xmlns="${NS_X}">` +
  '<connection id="1" name="Remote sales" type="1" refreshedVersion="3" refreshOnLoad="1">' +
  '<dbPr connection="DSN=example.invalid;Server=example.invalid" command="SELECT 1" commandType="2"/>' +
  '</connection></connections>';

/** The rows of `x:sheetData` from cells by row number. */
function sheetRows(byRow: ReadonlyMap<number, readonly string[]>): string {
  return [...byRow.entries()]
    .sort((a, b) => a[0] - b[0])
    .map(([r, cells]) => row(r, cells))
    .join('');
}

/** The source sheet `Data`: a header row and one row for each source row. */
function dataSheet(source: readonly (readonly [string, string, number])[]): FixtureSheet {
  return {
    name: 'Data',
    rows:
      row(1, [c('A1', 'Region'), c('B1', 'Product'), c('C1', 'Amount')]) +
      source
        .map(([r, p, n], i) =>
          row(i + 2, [c(`A${i + 2}`, r), c(`B${i + 2}`, p), c(`C${i + 2}`, n)])
        )
        .join(''),
  };
}

/** Build one case. The default is the worked case: two reports that share one cache. */
export function buildPivotWorkbook(options: PivotCaseOptions = {}): Uint8Array {
  return buildXlsx(pivotWorkbook(options));
}

/** The workbook of one case, for a fixture catalog entry or a builder change. */
export function pivotWorkbook(options: PivotCaseOptions = {}): FixtureWorkbook {
  const cache = options.cache ?? {};
  const reports = options.reports ?? [SALES, FILTERED];
  const source = options.source ?? WORKED_SOURCE;
  const output = new Map<number, string[]>();
  for (const report of reports)
    for (const [r, cells] of report.output ?? [])
      output.set(r, [...(output.get(r) ?? []), ...cells]);
  // Cells of one row in column order, as `CT_Row` needs them.
  const col = (cell: string) => /r="([A-Z]+)/.exec(cell)![1]!;
  for (const cells of output.values())
    cells.sort((a, b) => col(a).length - col(b).length || col(a).localeCompare(col(b)));
  const extraParts: (readonly [string, string, Uint8Array, string?])[] = [];
  const part = (name: string, type: string, text: string, rel?: string) =>
    extraParts.push([name, type, enc.encode(text), rel]);
  // The first extra part is the cache, so its workbook relationship is `rIdX1`.
  if (!options.noCachePart)
    part(
      'xl/pivotCache/pivotCacheDefinition1.xml',
      PIVOT_CONTENT_TYPE.cache,
      cacheXml(cache, source),
      PIVOT_REL.cache
    );
  const records = cache.records ?? 'present';
  if (records !== 'absent') {
    const target = records === 'present' ? 'pivotCacheRecords1.xml' : 'pivotCacheRecordsGone.xml';
    part(
      'xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels',
      '',
      `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${PIVOT_REL.records}" Target="${target}"/></Relationships>`
    );
    if (records === 'present')
      part(
        'xl/pivotCache/pivotCacheRecords1.xml',
        PIVOT_CONTENT_TYPE.records,
        recordsXml(cache, source)
      );
  }
  reports.forEach((report, i) => {
    const n = i + 1;
    part(`xl/pivotTables/pivotTable${n}.xml`, PIVOT_CONTENT_TYPE.table, reportXml(report));
    if (!report.noCacheRelationship)
      part(
        `xl/pivotTables/_rels/pivotTable${n}.xml.rels`,
        '',
        `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${PIVOT_REL.cache}" Target="../pivotCache/pivotCacheDefinition1.xml"/></Relationships>`
      );
  });
  if (options.connections)
    part('xl/connections.xml', PIVOT_CONTENT_TYPE.connections, CONNECTIONS, PIVOT_REL.connections);
  const listed = options.workbookCache ?? 'listed';
  const pivotCaches =
    listed === 'unlisted' || options.noCachePart
      ? ''
      : `<pivotCaches><pivotCache cacheId="${listed === 'listed' ? 5 : 9}" r:id="rIdX1"/></pivotCaches>`;
  return {
    sheets: [
      dataSheet(source),
      {
        name: 'Report',
        rows: sheetRows(output),
        rels: reports.map(
          (_, i) =>
            [`rIdP${i + 1}`, PIVOT_REL.table, `../pivotTables/pivotTable${i + 1}.xml`] as const
        ),
      },
    ],
    definedNames:
      cache.source === 'named'
        ? '<definedName name="SalesSource">Data!$A$1:$C$4</definedName>'
        : undefined,
    afterCalcPr: pivotCaches,
    extraParts,
  };
}

/**
 * The named cases of task 1.2. Each builds the worked case with one difference. A test reads
 * each one through the same reader, so a case and its expected state stay together.
 */
export const PIVOT_REPORT_CASES = {
  /** Two reports that share one cache, with records. */
  shared: () => buildPivotWorkbook(),
  /** `saveData="0"` and no records part: the stored cells are the only output. */
  'missing-records': () => buildPivotWorkbook({ cache: { saveData: false, records: 'absent' } }),
  /** The records relationship names no part. */
  'dangling-records': () => buildPivotWorkbook({ cache: { records: 'dangling' } }),
  /** An external source with a connection that asks for a refresh on open. */
  external: () =>
    buildPivotWorkbook({
      cache: { source: 'external', records: 'absent', saveData: false, refreshOnLoad: true },
      connections: true,
    }),
  /** Unknown extensions in the report and the cache. */
  'unknown-extensions': () =>
    buildPivotWorkbook({
      cache: { extension: true },
      reports: [{ ...SALES, extension: true }, FILTERED],
    }),
  /** `invalid="1"`: the cache needs a refresh. */
  'invalid-cache': () => buildPivotWorkbook({ cache: { invalid: true } }),
  /** `refreshOnLoad="1"` on a worksheet source. */
  'refresh-on-open': () => buildPivotWorkbook({ cache: { refreshOnLoad: true } }),
  /** A report with no stored output cell. */
  'missing-output': () => buildPivotWorkbook({ reports: [{ ...SALES, output: undefined }] }),
  /** The workbook lists no cache for the report's cache id. */
  'unlisted-cache': () => buildPivotWorkbook({ workbookCache: 'other-id' }),
  /** The relationships name a cache definition part that the package does not hold. */
  'missing-cache': () => buildPivotWorkbook({ noCachePart: true }),
  /** A source sheet that the workbook does not hold. */
  'missing-source': () => buildPivotWorkbook({ cache: { source: 'missing-sheet' } }),
  /** A source by a defined name. */
  'named-source': () => buildPivotWorkbook({ cache: { source: 'named' } }),
  /** A consolidation source, which the preview keeps without reading. */
  consolidation: () =>
    buildPivotWorkbook({ cache: { source: 'consolidation', records: 'absent', saveData: false } }),
  /** A shared item index past the shared items of its field, and a short record. */
  'bad-records': () =>
    buildPivotWorkbook({
      cache: { recordsXml: '<r><x v="0"/><x v="7"/><n v="10"/></r><r><x v="1"/><n v="20"/></r>' },
    }),
  /** One field on the row axis twice. */
  'duplicate-field': () => buildPivotWorkbook({ reports: [{ ...SALES, rows: [0, 0], cols: [] }] }),
  /** A field index past the cache fields. */
  'bad-field-index': () => buildPivotWorkbook({ reports: [{ ...SALES, cols: [4] }] }),
  /** Two reports whose outputs overlap. */
  overlapping: () => buildPivotWorkbook({ reports: [SALES, { ...FILTERED, ref: 'D3:F4' }] }),
} as const satisfies Record<string, () => Uint8Array>;

export type PivotReportCase = keyof typeof PIVOT_REPORT_CASES;
