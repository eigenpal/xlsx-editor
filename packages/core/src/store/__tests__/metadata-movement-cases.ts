// The map of each movement and each kind of worksheet metadata (change `workbook-table-editing`,
// task 4.1, work check `range.move`). Every row of the map runs a real typed op through
// `WorkbookDocumentStore.transact` on a synthetic workbook, and states its expected outcome
// apart from the store code: a literal moved range, a literal refusal, or a literal "stays".
//
// The metadata sits on the cells C3:E5 of the sheet `Data`. The movements are the four
// structural ops of design D4 (insert and delete of rows and columns) against that range, at five
// insert places and seven delete places (nine named places in all); the ops that a paste, a copy,
// a cut and a clear write (`setCellValue`, `clearValues`, `clearFormats`, `setCellFormatIndex`);
// a merge; and undo and redo. The typed ops of the store have no sort, no fill, no range move
// and no cut that carries metadata. The map lists them as absent, runs nothing for them and
// claims nothing about them. A table resize is a typed table op (`table-edit/apply.ts`) that
// moves no row or column; its own tests cover it.
//
// Elements and parts (ECMA-376 Part 1): `x:table` (`CT_Table`, 18.5.1.2) with `x:tableColumn`
// (`CT_TableColumn`, 18.5.1.3), through `x:tablePart` (`CT_TablePart`, 18.3.1.94); `x:autoFilter` (`CT_AutoFilter`, 18.3.1.2); `x:sortState` (`CT_SortState`,
// 18.3.1.92); `x:conditionalFormatting` (`CT_ConditionalFormatting`, 18.3.1.18);
// `x:dataValidations` (`CT_DataValidations`, 18.3.1.33); `x:hyperlink` (`CT_Hyperlink`,
// 18.3.1.47); `x:comment` (`CT_Comment`, 18.7.3); `x:protectedRange` (`CT_ProtectedRange`,
// 18.3.1.71) in `x:protectedRanges` (`CT_ProtectedRanges`, 18.3.1.72); `x:sheetProtection` (`CT_SheetProtection`, 18.3.1.85); `x:workbookProtection`
// (`CT_WorkbookProtection`, 18.2.29); `x:mergeCell` (`CT_MergeCell`, 18.3.1.54);
// `x:definedName` (`CT_DefinedName`, 18.2.5); `x:extLst` (`CT_ExtensionList`, 18.2.10);
// `x:ignoredErrors` (`CT_IgnoredErrors`, 18.3.1.51); and a two-cell drawing anchor
// (`xdr:twoCellAnchor`, `CT_TwoCellAnchor`, 20.5.2.33).
//
// Run `bun packages/core/src/store/__tests__/metadata-movement-cases.ts` to print the map with
// the outcome of each row on the current store.

import {
  buildXlsx,
  c,
  NS_R,
  NS_X,
  row,
  type FixtureSheet,
  type FixtureWorkbook,
} from '../../../../../scripts/fixtures/builder.ts';
import { readXlsx, relationshipsOf, xmlPartOf, type XlsxPackage } from '../package/package.ts';
import { serializeXmlPart } from '../package-write/serialize.ts';
import { attr, child, textOf } from '../package/query.ts';
import { NS } from '../package/namespaces.ts';
import type { Element } from '../package/tree.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import type { OpRejection, StructuralOpName, WorkbookOp } from '../store/ops.ts';
import { definedNames, formulaOf, refsOf, sheetRoot } from './structure-helpers.ts';

// ---------------------------------------------------------------- movements

/** Where a structural op acts, against the metadata on rows or columns 3 to 5. */
export type Place =
  | 'past'
  | 'ahead'
  | 'edge'
  | 'inside'
  | 'just-after'
  | 'crosses-start'
  | 'crosses-end'
  | 'covers'
  | 'wider';

/** The start and count of a structural op at each place, by op kind. */
export const PLACES: Readonly<
  Record<'insert' | 'delete', Partial<Record<Place, readonly [number, number]>>>
> = {
  insert: { past: [8, 1], ahead: [1, 1], edge: [3, 1], inside: [4, 2], 'just-after': [6, 1] },
  delete: {
    past: [8, 1],
    ahead: [1, 1],
    inside: [4, 1],
    'crosses-start': [2, 2],
    'crosses-end': [4, 3],
    covers: [3, 3],
    wider: [2, 5],
  },
};

export const STRUCTURAL_OPS: readonly StructuralOpName[] = [
  'insertRows',
  'deleteRows',
  'insertColumns',
  'deleteColumns',
];

const opKind = (name: StructuralOpName) => (name.startsWith('insert') ? 'insert' : 'delete');
const rowsOp = (name: StructuralOpName) => name.endsWith('Rows');

/** Every structural op at every place that applies to it. */
export function structuralMovements(): readonly (readonly [StructuralOpName, Place])[] {
  return STRUCTURAL_OPS.flatMap((name) =>
    (Object.keys(PLACES[opKind(name)]) as Place[]).map((place) => [name, place] as const)
  );
}

/** The structural op of a movement. */
export function structuralOp(name: StructuralOpName, place: Place): WorkbookOp {
  const [start, count] = PLACES[opKind(name)][place]!;
  return { op: name, sheet: 'Data', start, count };
}

/**
 * The range C3:E5 after each movement, written by hand from the movement rules of design D4: an
 * insertion at or before the first row or column moves the range, one inside it grows it, and
 * one after it leaves it; a deletion before it moves it, one that takes part of it shrinks it,
 * and one that takes all of it removes it (`gone`).
 */
export const MOVED_RANGE: Readonly<Record<StructuralOpName, Partial<Record<Place, string>>>> = {
  insertRows: {
    past: 'C3:E5',
    ahead: 'C4:E6',
    edge: 'C4:E6',
    inside: 'C3:E7',
    'just-after': 'C3:E5',
  },
  deleteRows: {
    past: 'C3:E5',
    ahead: 'C2:E4',
    inside: 'C3:E4',
    'crosses-start': 'C2:E3',
    'crosses-end': 'C3:E3',
    covers: 'gone',
    wider: 'gone',
  },
  insertColumns: {
    past: 'C3:E5',
    ahead: 'D3:F5',
    edge: 'D3:F5',
    inside: 'C3:G5',
    'just-after': 'C3:E5',
  },
  deleteColumns: {
    past: 'C3:E5',
    ahead: 'B3:D5',
    inside: 'C3:D5',
    'crosses-start': 'B3:C5',
    'crosses-end': 'C3:C5',
    covers: 'gone',
    wider: 'gone',
  },
};

/**
 * The drawing anchor after each movement, along the axis of the op: the zero-based index of its
 * `xdr:from` corner, of its `xdr:to` corner, and the offset of `xdr:to`. Before the edit it is
 * `[2, 4, 10]`: from the start of C3 to a point inside E5. A corner in a deleted band goes to the
 * start of the first row or column after the band, with offset 0. Rows and columns give the same
 * numbers, because the anchor and the places are the same on both axes.
 */
export const MOVED_ANCHOR: Readonly<
  Record<'insert' | 'delete', Partial<Record<Place, readonly [number, number, number]>>>
> = {
  insert: {
    past: [2, 4, 10],
    ahead: [3, 5, 10],
    edge: [3, 5, 10],
    inside: [2, 6, 10],
    'just-after': [2, 4, 10],
  },
  delete: {
    past: [2, 4, 10],
    ahead: [1, 3, 10],
    inside: [2, 3, 10],
    'crosses-start': [1, 2, 10],
    'crosses-end': [2, 3, 0],
    covers: [2, 2, 0],
    wider: [1, 1, 0],
  },
};

/**
 * The corners of the anchor that each movement moves, by hand from `MOVED_ANCHOR`: a corner whose
 * cell index changes, or whose offset goes to 0 in a deleted band.
 */
export const MOVED_CORNERS: Readonly<Record<'insert' | 'delete', Partial<Record<Place, number>>>> =
  {
    insert: { past: 0, ahead: 2, edge: 2, inside: 1, 'just-after': 0 },
    delete: {
      past: 0,
      ahead: 2,
      inside: 1,
      'crosses-start': 2,
      'crosses-end': 1,
      covers: 2,
      wider: 2,
    },
  };

/**
 * The movements that no typed op of the store performs. No name here is a `WorkbookOp` (a type
 * check in the test), and the map runs nothing for them.
 */
export const ABSENT_MOVEMENTS = ['sort', 'fill', 'cutWithMetadata', 'moveRange'] as const;

// ---------------------------------------------------------------- metadata

const SHEET1 = '/xl/worksheets/sheet1.xml';
const enc = (s: string) => new TextEncoder().encode(s);
const CT = 'application/vnd.openxmlformats-officedocument';

/** The outcome that a row of the map expects. */
export type Expected =
  | { readonly kind: 'moves' }
  | { readonly kind: 'refused'; readonly code: OpRejection['code']; readonly subject?: string }
  | { readonly kind: 'locked'; readonly lock: NonNullable<OpRejection['lock']> };

/** One kind of metadata on C3:E5 of `Data`, with how it reads after an edit. */
export interface MetadataKind {
  readonly id: string;
  /** The sheet `Data`, apart from its name. */
  readonly sheet: Partial<FixtureSheet>;
  /** The workbook, apart from its sheets. */
  readonly book?: Partial<FixtureWorkbook>;
  /** The formula of `Other!A1`, when the kind is a reference from another sheet. */
  readonly other?: string;
  /** The expected outcome of a structural op. */
  readonly structural: Expected;
  /** For a kind that moves with some structural ops only, the refusal of each other one. */
  readonly refuses?: (name: StructuralOpName, place: Place) => Expected | undefined;
  /**
   * For a kind that moves, its reading after an edit, and the reading that `MOVED_RANGE` or
   * `MOVED_ANCHOR` gives for a movement.
   */
  readonly read?: (pkg: XlsxPackage, name: StructuralOpName) => unknown;
  readonly expect?: (name: StructuralOpName, place: Place) => unknown;
  /** The references that the kind holds, which the movement counters count. */
  readonly references?: number;
  /** The references of the kind that a movement moves, from the literal tables above. */
  readonly moves?: (name: StructuralOpName, place: Place) => number;
}

const refused = (subject: string): Expected => ({
  kind: 'refused',
  code: 'structure-blocked',
  subject,
});

/** The expected outcome of a structural op at a place. */
export const structuralOutcome = (
  kind: MetadataKind,
  name: StructuralOpName,
  place: Place
): Expected => kind.refuses?.(name, place) ?? kind.structural;

/**
 * The refusals of the sheet filter C3:E5, whose header is row 3 and whose records are rows 4 and
 * 5: every column edit, and a row edit that takes the header, both records, or two rows.
 */
function filterRefuses(name: StructuralOpName, place: Place): Expected | undefined {
  if (!rowsOp(name)) return refused(`x:autoFilter (${SHEET1})`);
  const code = {
    insertRows: { inside: 'filter-row-count' },
    deleteRows: {
      'crosses-start': 'filter-header',
      'crosses-end': 'filter-last-record',
      covers: 'filter-header',
      wider: 'filter-header',
    },
  }[name as 'insertRows' | 'deleteRows'] as Partial<Record<Place, OpRejection['code']>>;
  return code[place] && { kind: 'refused', code: code[place], subject: 'Data!C3:E5' };
}

const absolute = (box: string) => box.replace(/([A-Z]+)(\d+)/g, '$$$1$$$2');
const boxRead =
  (container: string, item: string) =>
  (pkg: XlsxPackage): string =>
    refsOf(pkg, 'Data', container, item)[0] ?? 'gone';
const boxExpect = (name: StructuralOpName, place: Place) => MOVED_RANGE[name][place]!;
const boxMoves = (name: StructuralOpName, place: Place) =>
  MOVED_RANGE[name][place] === 'C3:E5' ? 0 : 1;

/** The anchor corners of the drawing of `Data` along the axis of an op. */
function anchorRead(pkg: XlsxPackage, name: StructuralOpName): readonly [number, number, number] {
  const anchor = xmlPartOf(pkg, '/xl/drawings/drawing1.xml')!.root.children.find(
    (n): n is Element => n.type === 'element'
  )!;
  const key = rowsOp(name) ? 'row' : 'col';
  const at = (tag: string, k: string) =>
    Number(textOf(child(child(anchor, { ns: NS.xdr, local: tag }), { ns: NS.xdr, local: k })));
  return [at('from', key), at('to', key), at('to', `${key}Off`)];
}

const point = (tag: string, index: number, off: number) =>
  `<xdr:${tag}><xdr:col>${index}</xdr:col><xdr:colOff>${off}</xdr:colOff><xdr:row>${index}</xdr:row><xdr:rowOff>${off}</xdr:rowOff></xdr:${tag}>`;
const ANCHOR =
  `<xdr:twoCellAnchor>${point('from', 2, 0)}${point('to', 4, 10)}` +
  '<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="2" name="S2"/><xdr:cNvSpPr/></xdr:nvSpPr>' +
  '<xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>';

/** A table on C3:E5 with a header row (`CT_Table`, 18.5.1.2) over the two record rows. */
const TABLE_XML =
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
  `<table xmlns="${NS_X}" id="1" name="Records" displayName="Records" ref="C3:E5">` +
  '<autoFilter ref="C3:E5"/><tableColumns count="3"><tableColumn id="1" name="K1"/>' +
  '<tableColumn id="2" name="K2"/><tableColumn id="3" name="K3"/></tableColumns>' +
  '<tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/></table>';
const TABLE_HEADERS = row(3, [c('C3', 'K1'), c('D3', 'K2'), c('E3', 'K3')]);
/** The record cells C4:E5, with values, on every kind. D4 has the cell format 1. */
const RECORDS =
  row(4, [c('C4', 1), c('D4', 2, { s: 1 }), c('E4', 3)]) +
  row(5, [c('C5', 4), c('D5', 5), c('E5', 6)]);

/** The cells of `Data` before an edit, as `value|cell format index` by reference. */
export const RECORD_CELLS: Readonly<Record<string, string>> = {
  C4: '1|0',
  D4: '2|1',
  E4: '3|0',
  C5: '4|0',
  D5: '5|0',
  E5: '6|0',
};
/** The header cells of the table kind. */
export const TABLE_HEADER_CELLS: Readonly<Record<string, string>> = {
  C3: 'K1|0',
  D3: 'K2|0',
  E3: 'K3|0',
};

/** A note on D4 (`CT_Comment`, 18.7.3) in a comments part of the sheet. */
const COMMENTS_XML =
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
  `<comments xmlns="${NS_X}"><authors><author>A</author></authors><commentList>` +
  '<comment ref="D4" authorId="0"><text><t>Note</t></text></comment></commentList></comments>';

/** A chart with one series of C4:C5 (`c:chartSpace`, `CT_ChartSpace`, Part 1, 21.2.2.29). */
const CHART_XML =
  '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart>' +
  '<c:plotArea><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:order val="0"/>' +
  '<c:val><c:numRef><c:f>Data!$C$4:$C$5</c:f></c:numRef></c:val></c:ser><c:axId val="1"/>' +
  '<c:axId val="2"/></c:barChart></c:plotArea></c:chart></c:chartSpace>';
/** A pivot cache of C3:E5 (`x:pivotCacheDefinition`, `CT_PivotCacheDefinition`, 18.10.1.67). */
const PIVOT_CACHE_XML =
  `<pivotCacheDefinition xmlns="${NS_X}"><cacheSource type="worksheet">` +
  '<worksheetSource ref="C3:E5" sheet="Data"/></cacheSource><cacheFields count="1">' +
  '<cacheField name="K1" numFmtId="0"><sharedItems/></cacheField></cacheFields></pivotCacheDefinition>';

const ALLOW_STRUCTURE = 'insertRows="0" deleteRows="0" insertColumns="0" deleteColumns="0"';
const PROTECTED_RANGES =
  '<protectedRanges><protectedRange sqref="C3:E5" name="Range1"/></protectedRanges>';
const merges = ['C3:E5'];
const mergeRead = boxRead('x:mergeCells', 'x:mergeCell');

export const METADATA: readonly MetadataKind[] = [
  // Kinds that move with every structural op.
  {
    id: 'merged range',
    sheet: { merges },
    structural: { kind: 'moves' },
    read: mergeRead,
    expect: boxExpect,
    references: 1,
    moves: boxMoves,
  },
  {
    id: 'hyperlink',
    sheet: { afterMerges: '<hyperlinks><hyperlink ref="C3:E5" location="Other!A1"/></hyperlinks>' },
    structural: { kind: 'moves' },
    read: boxRead('x:hyperlinks', 'x:hyperlink'),
    expect: boxExpect,
    // `@ref`, and `@location`, which names another sheet and stays.
    references: 2,
    moves: boxMoves,
  },
  {
    id: 'defined name',
    sheet: {},
    book: { definedNames: '<definedName name="Block">Data!$C$3:$E$5</definedName>' },
    structural: { kind: 'moves' },
    read: (pkg) => definedNames(pkg).Block,
    expect: (name, place) => {
      const box = MOVED_RANGE[name][place]!;
      return box === 'gone' ? 'Data!#REF!' : `Data!${absolute(box)}`;
    },
    references: 1,
    moves: boxMoves,
  },
  {
    id: 'formula on another sheet',
    sheet: {},
    other: 'SUM(Data!C3:E5)',
    structural: { kind: 'moves' },
    read: (pkg) => formulaOf(pkg, 'Other', 'A1'),
    expect: (name, place) => {
      const box = MOVED_RANGE[name][place]!;
      return box === 'gone' ? 'SUM(Data!#REF!)' : `SUM(Data!${box})`;
    },
    references: 1,
    moves: boxMoves,
  },
  {
    id: 'drawing anchor',
    sheet: { drawing: { anchors: ANCHOR } },
    structural: { kind: 'moves' },
    read: anchorRead,
    expect: (name, place) => MOVED_ANCHOR[opKind(name)][place]!,
    references: 2,
    moves: (name, place) => MOVED_CORNERS[opKind(name)][place]!,
  },
  // Kinds that refuse every structural op of their sheet (`blockers.ts`), and the sheet filter,
  // which moves with some row edits only (`filter-records.ts`).
  {
    id: 'table',
    sheet: {
      rows: TABLE_HEADERS + RECORDS,
      afterPageSetup: '<tableParts count="1"><tablePart r:id="rIdT"/></tableParts>',
      rels: [['rIdT', `${NS_R}/table`, '../tables/table1.xml']],
    },
    book: {
      extraParts: [['xl/tables/table1.xml', `${CT}.spreadsheetml.table+xml`, enc(TABLE_XML)]],
    },
    structural: refused(`x:tableParts (${SHEET1})`),
  },
  {
    id: 'sheet filter',
    sheet: { beforeMerges: '<autoFilter ref="C3:E5"/>' },
    structural: { kind: 'moves' },
    refuses: filterRefuses,
    read: (pkg) => attr(child(sheetRoot(pkg, 'Data'), 'x:autoFilter'), 'ref') ?? 'gone',
    expect: boxExpect,
    references: 1,
    moves: boxMoves,
  },
  {
    id: 'sort state',
    sheet: {
      beforeMerges: '<sortState ref="C4:E5"><sortCondition ref="C4:C5"/></sortState>',
    },
    structural: refused(`x:sortState (${SHEET1})`),
  },
  {
    id: 'conditional formatting',
    sheet: {
      afterMerges:
        '<conditionalFormatting sqref="C3:E5"><cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>2</formula></cfRule></conditionalFormatting>',
    },
    structural: refused(`x:conditionalFormatting (${SHEET1})`),
  },
  {
    id: 'data validation',
    sheet: {
      afterMerges:
        '<dataValidations count="1"><dataValidation type="whole" operator="greaterThan" sqref="C3:E5"><formula1>1</formula1></dataValidation></dataValidations>',
    },
    structural: refused(`x:dataValidations (${SHEET1})`),
  },
  {
    id: 'note',
    sheet: { rels: [['rIdC', `${NS_R}/comments`, '../comments1.xml']] },
    book: {
      extraParts: [['xl/comments1.xml', `${CT}.spreadsheetml.comments+xml`, enc(COMMENTS_XML)]],
    },
    structural: refused('/xl/comments1.xml'),
  },
  {
    id: 'protected range',
    sheet: { beforeMerges: PROTECTED_RANGES },
    structural: refused(`x:protectedRanges (${SHEET1})`),
  },
  {
    id: 'extension list',
    sheet: {
      ext: '<ext uri="{00000000-0000-0000-0000-000000000001}"><x14:any xmlns:x14="urn:t"/></ext>',
    },
    structural: refused(`x:extLst (${SHEET1})`),
  },
  {
    id: 'ignored errors',
    // `x:ignoredErrors` follows `x:pageSetup` in the `CT_Worksheet` sequence of sml.xsd.
    sheet: {
      afterPageSetup:
        '<ignoredErrors><ignoredError sqref="C3:E5" numberStoredAsText="1"/></ignoredErrors>',
    },
    structural: refused(`x:ignoredErrors (${SHEET1})`),
  },
  {
    id: 'chart part',
    sheet: {},
    book: {
      extraParts: [['xl/charts/chart1.xml', `${CT}.drawingml.chart+xml`, enc(CHART_XML)]],
    },
    structural: refused('/xl/charts/chart1.xml'),
  },
  {
    id: 'pivot cache part',
    sheet: {},
    book: {
      extraParts: [
        [
          'xl/pivotCache/pivotCacheDefinition1.xml',
          `${CT}.spreadsheetml.pivotCacheDefinition+xml`,
          enc(PIVOT_CACHE_XML),
        ],
      ],
    },
    structural: refused('/xl/pivotCache/pivotCacheDefinition1.xml'),
  },
  // Protection with a merged range on C3:E5 as the moving metadata.
  {
    id: 'sheet protection that locks structure',
    sheet: { merges, beforeMerges: '<sheetProtection sheet="1"/>' },
    structural: { kind: 'locked', lock: 'structure' },
  },
  {
    id: 'sheet protection that allows structure',
    sheet: { merges, beforeMerges: `<sheetProtection sheet="1" ${ALLOW_STRUCTURE}/>` },
    structural: { kind: 'moves' },
    read: mergeRead,
    expect: boxExpect,
    references: 1,
    moves: boxMoves,
  },
  {
    id: 'sheet protection that allows structure, with a protected range',
    sheet: {
      merges,
      beforeMerges: `<sheetProtection sheet="1" ${ALLOW_STRUCTURE}/>${PROTECTED_RANGES}`,
    },
    structural: refused(`x:protectedRanges (${SHEET1})`),
  },
  {
    id: 'sheet protection that locks structure, with a protected range',
    sheet: { merges, beforeMerges: `<sheetProtection sheet="1"/>${PROTECTED_RANGES}` },
    structural: { kind: 'locked', lock: 'structure' },
  },
  {
    id: 'workbook protection of the sheet list',
    sheet: { merges },
    book: { workbookProtection: 'lockStructure="1"' },
    structural: { kind: 'moves' },
    read: mergeRead,
    expect: boxExpect,
    references: 1,
    moves: boxMoves,
  },
];

/** The items of `inventory` that every workbook of the map has. */
export const BASE_ITEMS = [
  'Other!A1',
  'part:/[Content_Types].xml',
  'part:/_rels/.rels',
  'part:/xl/_rels/workbook.xml.rels',
];

/**
 * The items of `inventory` that each kind adds to `BASE_ITEMS`, written by hand from the kind,
 * and, for a kind that moves, the one item that a structural op may change.
 */
export const KIND_ITEMS: Readonly<
  Record<string, { readonly items: readonly string[]; readonly owner?: string }>
> = {
  'merged range': { items: ['sheet:mergeCells'], owner: 'sheet:mergeCells' },
  hyperlink: { items: ['sheet:hyperlinks'], owner: 'sheet:hyperlinks' },
  'defined name': { items: ['name:Block'], owner: 'name:Block' },
  'formula on another sheet': { items: [], owner: 'Other!A1' },
  'drawing anchor': {
    items: ['sheet:drawing', 'rel:rIdDrawing', 'part:/xl/drawings/drawing1.xml'],
    owner: 'part:/xl/drawings/drawing1.xml',
  },
  table: { items: ['sheet:tableParts', 'rel:rIdT', 'part:/xl/tables/table1.xml'] },
  'sheet filter': { items: ['sheet:autoFilter'], owner: 'sheet:autoFilter' },
  'sort state': { items: ['sheet:sortState'] },
  'conditional formatting': { items: ['sheet:conditionalFormatting'] },
  'data validation': { items: ['sheet:dataValidations'] },
  note: { items: ['rel:rIdC', 'part:/xl/comments1.xml'] },
  'protected range': { items: ['sheet:protectedRanges'] },
  'extension list': { items: ['sheet:extLst'] },
  'ignored errors': { items: ['sheet:ignoredErrors'] },
  'chart part': { items: ['part:/xl/charts/chart1.xml'] },
  'pivot cache part': { items: ['part:/xl/pivotCache/pivotCacheDefinition1.xml'] },
  'sheet protection that locks structure': { items: ['sheet:sheetProtection', 'sheet:mergeCells'] },
  'sheet protection that allows structure': {
    items: ['sheet:sheetProtection', 'sheet:mergeCells'],
    owner: 'sheet:mergeCells',
  },
  'sheet protection that allows structure, with a protected range': {
    items: ['sheet:sheetProtection', 'sheet:protectedRanges', 'sheet:mergeCells'],
  },
  'sheet protection that locks structure, with a protected range': {
    items: ['sheet:sheetProtection', 'sheet:protectedRanges', 'sheet:mergeCells'],
  },
  'workbook protection of the sheet list': {
    items: ['sheet:mergeCells', 'book:workbookProtection'],
    owner: 'sheet:mergeCells',
  },
};

/** The workbook of one kind: `Data` with the metadata, and `Other`. */
export function workbookOf(kind: MetadataKind): FixtureWorkbook {
  const other = kind.other ? row(1, [c('A1', undefined, { f: kind.other })]) : row(1, [c('A1', 1)]);
  return {
    ...kind.book,
    sheets: [
      { name: 'Data', rows: RECORDS, ...kind.sheet },
      { name: 'Other', rows: other },
    ],
    // Cell format 1 (`x:xf`, `CT_Xf`, 18.8.45) has the number format 10 of D4.
    styles: {
      dxfs: ['<dxf/>'],
      cellXfs: [
        '<xf numFmtId="10" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>',
      ],
    },
  };
}

export function storeOfKind(kind: MetadataKind): WorkbookDocumentStore {
  const read = readXlsx(buildXlsx(workbookOf(kind)));
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  return new WorkbookDocumentStore(read.pkg);
}

// ---------------------------------------------------------------- value edits

/**
 * The value edits that a paste, a copy, a cut and a clear write over the metadata, and a merge.
 * A copy of the editor writes the source input and cell format to its target. A cut also clears
 * the values and formats of its source, in the same transaction (`editor/clipboard.ts`). Both
 * write values and formats, never metadata. The copy and the cut write to F4, an empty cell
 * outside the metadata. Each edit gives the cells of `Data` that it leaves, apart from the kind,
 * as `value|cell format index`.
 */
export interface ValueEdit {
  readonly id: string;
  readonly ops: readonly WorkbookOp[];
  readonly cells: Readonly<Record<string, string>>;
  readonly merges?: readonly string[];
}

export const VALUE_EDITS: readonly ValueEdit[] = [
  {
    id: 'paste into a record cell',
    ops: [{ op: 'setCellValue', sheet: 'Data', ref: 'D4', value: { type: 'number', value: 7 } }],
    cells: { ...RECORD_CELLS, D4: '7|1' },
  },
  {
    id: 'clear the records',
    ops: [{ op: 'clearValues', sheet: 'Data', ref: 'C4:E5' }],
    cells: { C4: '|0', D4: '|1', E4: '|0', C5: '|0', D5: '|0', E5: '|0' },
  },
  {
    id: 'copy a record cell to the empty cell F4',
    ops: [
      { op: 'setCellValue', sheet: 'Data', ref: 'F4', value: { type: 'number', value: 2 } },
      { op: 'setCellFormatIndex', sheet: 'Data', ref: 'F4', index: 1 },
    ],
    cells: { ...RECORD_CELLS, F4: '2|1' },
  },
  {
    id: 'cut a record cell to the empty cell F4',
    ops: [
      { op: 'clearValues', sheet: 'Data', ref: 'D4' },
      { op: 'clearFormats', sheet: 'Data', ref: 'D4' },
      { op: 'setCellValue', sheet: 'Data', ref: 'F4', value: { type: 'number', value: 2 } },
      { op: 'setCellFormatIndex', sheet: 'Data', ref: 'F4', index: 1 },
    ],
    cells: { ...RECORD_CELLS, D4: '|0', F4: '2|1' },
  },
  {
    id: 'clear and merge record cells',
    ops: [
      { op: 'clearValues', sheet: 'Data', ref: 'D4:E5' },
      { op: 'mergeCells', sheet: 'Data', ref: 'D4:E5' },
    ],
    cells: { C4: '1|0', D4: '|1', E4: '|0', C5: '4|0', D5: '|0', E5: '|0' },
    merges: ['D4:E5'],
  },
];

// ---------------------------------------------------------------- the inventory

/** The exact bytes of a part that the reader keeps as bytes, as hexadecimal text. */
const bytesText = (bytes: Uint8Array) =>
  Array.from(bytes, (b) => b.toString(16).padStart(2, '0')).join('');

const serialize = (root: Element) => serializeXmlPart({ partName: '/inventory', root, nextId: 0 });

/** The worksheet elements of `Data` that the inventory lists, apart from its cells. */
const SHEET_ITEMS = [
  'mergeCells',
  'autoFilter',
  'sortState',
  'conditionalFormatting',
  'dataValidations',
  'hyperlinks',
  'protectedRanges',
  'sheetProtection',
  'ignoredErrors',
  'drawing',
  'tableParts',
  'extLst',
];

/**
 * Every metadata item of a package that a row of the map can touch, apart from the cells: the
 * listed worksheet elements of `Data` as serialized text, the workbook protection, the defined
 * names, the formula of `Other!A1`, the relationships of `Data`, and every part apart from the
 * worksheets, the workbook, the styles, the shared string table and the properties. The test
 * compares this inventory before and after an edit, and after a save and a reopen.
 */
export function inventory(pkg: XlsxPackage): Readonly<Record<string, string>> {
  const out: Record<string, string> = {};
  const root = sheetRoot(pkg, 'Data');
  for (const n of root.children) {
    if (n.type !== 'element' || !SHEET_ITEMS.includes(n.local)) continue;
    const key = `sheet:${n.local}`;
    out[key] = (out[key] ? out[key] + '\n' : '') + serialize(n);
  }
  const book = xmlPartOf(pkg, '/xl/workbook.xml')!.root;
  const protection = child(book, { ns: NS.x, local: 'workbookProtection' });
  if (protection) out['book:workbookProtection'] = serialize(protection);
  for (const [name, text] of Object.entries(definedNames(pkg))) out[`name:${name}`] = text;
  out['Other!A1'] = formulaOf(pkg, 'Other', 'A1') ?? '';
  for (const r of relationshipsOf(pkg, SHEET1)) out[`rel:${r.id}`] = `${r.type} ${r.target}`;
  for (const name of [...pkg.parts.keys()].sort()) {
    if (
      /^\/xl\/(worksheets\/|workbook\.xml$|styles\.xml$|sharedStrings\.xml$|theme\/)|^\/docProps\//.test(
        name
      )
    )
      continue;
    const part = pkg.parts.get(name)!;
    out[`part:${name}`] =
      part.kind === 'xml' ? serializeXmlPart(part.xml) : `bytes ${bytesText(part.bytes)}`;
  }
  return out;
}

// ---------------------------------------------------------------- the printed map

/** The outcome of one transaction, as the printed map shows it. */
export function outcomeOf(store: WorkbookDocumentStore, ops: readonly WorkbookOp[]): string {
  const before = store.package;
  const r = store.transact(ops);
  if (r.ok) return store.package === before ? 'no change' : 'applied';
  const { code, lock, subject } = r.rejection;
  return [code, lock, subject].filter(Boolean).join(' ');
}

if (import.meta.main) {
  const lines: string[] = ['kind\tmovement\tplace\toutcome'];
  for (const kind of METADATA) {
    for (const [name, place] of structuralMovements())
      lines.push(
        [kind.id, name, place, outcomeOf(storeOfKind(kind), [structuralOp(name, place)])].join('\t')
      );
    for (const edit of VALUE_EDITS)
      lines.push([kind.id, edit.id, '', outcomeOf(storeOfKind(kind), edit.ops)].join('\t'));
  }
  for (const name of ABSENT_MOVEMENTS) lines.push(['any', name, '', 'absent'].join('\t'));
  console.log(lines.join('\n'));
}
