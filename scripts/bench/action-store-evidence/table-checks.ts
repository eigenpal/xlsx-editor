// Runtime evidence for the table consumer sites of the action inventory (change
// `workbook-table-editing`, tasks 1.1 and 1.2, work check `table.preview`). The checks run the
// table index (`store/workbook/table-index.ts`) and the table preview (`cascade/table-preview.ts`)
// on the catalog fixture `table-preview` (`scripts/fixtures/table-cases.ts`) and on changed
// copies of it. `storeChecks` (`store-checks.ts`) runs them with the store checks: it starts
// each check with cold table caches, and records the table work counters
// (`store/workbook/table-work.ts`) as `table.<name>`.
//
// Each site has at least two checks with different results, so a site that gives the same answer
// for every input does not pass. A result is a projection of the facts that the site decides:
// the table names and owners, the header, data and totals rows, the filter owner and buttons, the
// style source and stripe bands, the cell styles that apply, the problems, and for a preview the
// header captions, the stored totals and the cell counts. A repeated call shows the cache origin:
// a warm call returns the same object and builds nothing, and the counters show it.
//
// ECMA-376 Part 1, 18.5.1.2, 18.3.1.95, 18.3.1.94, 18.2.5, 18.5.1.3, 18.5.1.1, 18.5.1.6,
// 18.5.1.5, 18.8.42, 18.8.40, 18.8.41, 18.3.1.2 and 18.3.2.7 specify these workbook parts.
// - The table part `x:table` (`CT_Table`, 18.5.1.2), named by `x:tableParts/x:tablePart`
//   (`CT_TableParts`, `CT_TablePart`, 18.3.1.95 and 18.3.1.94). `@displayName` is unique among
//   the table names and the defined names (`x:definedName`, `CT_DefinedName`, 18.2.5).
//   `@dataDxfId` is an `ST_DxfId` into `x:dxfs`, and `@dataCellStyle` names a cell style.
// - The columns `x:tableColumn` (`CT_TableColumn`, 18.5.1.3), whose `@name` is the header
//   caption, with stored formulas (`CT_TableFormula`, 18.5.1.1 and 18.5.1.6).
// - `x:tableStyleInfo` (`CT_TableStyleInfo`, 18.5.1.5) names a style of `x:tableStyles`
//   (`CT_TableStyles`, 18.8.42). The `x:tableStyle` (`CT_TableStyle`, 18.8.40) can include
//   a stripe element (`CT_TableStyleElement`, 18.8.41) with a band
//   `@size`.
// - The table filter and the sheet filter `x:autoFilter` (`CT_AutoFilter`, 18.3.1.2), with
//   `x:filterColumn` (`CT_FilterColumn`, 18.3.2.7).

import type { FixtureWorkbook } from '../../fixtures/builder.ts';
import { c } from '../../fixtures/builder.ts';
import {
  itemsTableXml,
  MISSING_TABLE_STYLE,
  tablePreviewFixture,
  tablePreviewWorkbook,
} from '../../fixtures/table-cases.ts';
import type { PackagePart, XlsxPackage } from '../../../packages/core/src/store/package/package.ts';
import {
  checkFormulaReferences,
  formulaScope,
} from '../../../packages/core/src/store/formula/references.ts';
import { tokenizeFormula } from '../../../packages/core/src/store/formula/tokenizer.ts';
import { withPart } from '../../../packages/core/src/store/store/cells.ts';
import {
  sheetTables,
  workbookTables,
  type SheetTables,
  type TableInfo,
} from '../../../packages/core/src/store/workbook/table-index.ts';
import { referenceTables } from '../../../packages/core/src/store/workbook/table-references.ts';
import {
  tablePreview,
  type TablePreviewResult,
} from '../../../packages/core/src/cascade/table-preview.ts';
import type { ResolvedValue } from '../../../packages/core/src/cascade/values.ts';
import type { StoreCase } from './check-case.ts';

const consumer = (file: string, symbol: string, reader: string) =>
  `consumer:packages/core/src/${file}#${symbol}:store.${reader}:1`;

const INDEX = 'store/workbook/table-index.ts';
const PREVIEW = 'cascade/table-preview.ts';
const SHEET_BOOK = consumer(INDEX, 'sheetTables', 'workbookIndex');
const SHEET_STYLES = consumer(INDEX, 'sheetTables', 'styleLists');
const FACTS_STYLES = consumer(INDEX, 'styleFacts', 'styleLists');
const BOOK_TABLES = consumer(INDEX, 'workbookTables', 'workbookIndex');
const REFERENCE_BOOK = consumer(
  'store/workbook/table-references.ts',
  'referenceTables',
  'workbookIndex'
);
const PREVIEW_BOOK = consumer(PREVIEW, 'tablePreview', 'workbookIndex');
const PREVIEW_INDEX = consumer(PREVIEW, 'tablePreview', 'sheetIndex');
const SCOPE_BOOK = consumer('store/formula/references.ts', 'formulaScope', 'workbookIndex');

/**
 * The consumer IDs that the table checks cover, each with the calls that every one of its
 * records must show as nonzero. A cold read must build style facts. A hit on an unchanged
 * Styles part proves reuse after another part changes.
 */
export const TABLE_CONSUMERS: Readonly<Record<string, readonly string[]>> = {
  [SHEET_BOOK]: ['sheetTables', 'table.sheetBuilds'],
  [SHEET_STYLES]: ['sheetTables', 'table.sheetBuilds', 'table.definitionReads'],
  [FACTS_STYLES]: ['sheetTables', 'table.sheetBuilds', 'table.styleFactsBuilds'],
  [BOOK_TABLES]: ['workbookTables', 'table.sheetBuilds'],
  [REFERENCE_BOOK]: ['referenceTables', 'table.sheetBuilds'],
  [PREVIEW_BOOK]: ['tablePreview', 'table.sheetBuilds'],
  [PREVIEW_INDEX]: ['tablePreview', 'sheetIndexBuilds', 'table.cellLookups'],
  [SCOPE_BOOK]: ['formulaScope', 'table.definitionParses', 'table.contentTypeChecks'],
};

const ITEMS = '/xl/worksheets/sheet1.xml';
const LOG = '/xl/worksheets/sheet2.xml';
const TABLE1 = '/xl/tables/table1.xml';

/** `text` with the one occurrence of `from` replaced. A variant that changes nothing throws. */
function replaceOnce(text: string, from: string, to: string): string {
  const at = text.indexOf(from);
  if (at < 0 || text.indexOf(from, at + 1) >= 0)
    throw new Error(`a changed fixture does not hold one ${from}`);
  return text.slice(0, at) + to + text.slice(at + from.length);
}

/**
 * The fixture with the table `Items` on a style name that the workbook does not define, a
 * `@dataDxfId` past `x:dxfs` (two records), and a `@dataCellStyle` that names no cell style.
 */
const changedStylesBook = (): FixtureWorkbook =>
  tablePreviewWorkbook({
    ratesStyle: MISSING_TABLE_STYLE,
    items: replaceOnce(
      replaceOnce(
        itemsTableXml(),
        'tableStyleInfo name="FixtureStripes"',
        'tableStyleInfo name="FixtureGone"'
      ),
      'dataDxfId="1" dataCellStyle="Normal"',
      'dataDxfId="7" dataCellStyle="FixtureMissingCell"'
    ),
  });

/**
 * The fixture with the table `Rates` shown as `ITEMS`, which repeats `Items` without case, and a
 * defined name `Items`.
 */
function renamedBook(): FixtureWorkbook {
  const book = tablePreviewFixture();
  return {
    ...book,
    definedNames: `${book.definedNames ?? ''}<definedName name="Items">Items!$A$1</definedName>`,
    extraParts: (book.extraParts ?? []).map(([name, type, bytes]) =>
      name === 'xl/tables/table2.xml'
        ? [
            name,
            type,
            new TextEncoder().encode(
              replaceOnce(
                new TextDecoder().decode(bytes),
                'displayName="Rates"',
                'displayName="ITEMS"'
              )
            ),
          ]
        : [name, type, bytes]
    ),
  };
}

/** The fixture with the stored header text of `Items[Qty]` changed to `Quantity`. */
function captionBook(): FixtureWorkbook {
  const book = tablePreviewFixture();
  const [items, ...rest] = book.sheets;
  return {
    ...book,
    sheets: [
      { ...items!, rows: replaceOnce(items!.rows, c('B1', 'Qty'), c('B1', 'Quantity')) },
      ...rest,
    ],
  };
}

const orNull = <T>(v: T | undefined): T | null => (v === undefined ? null : v);

/** The facts of one table that the index decides. */
const tableFacts = (t: TableInfo) => ({
  name: t.displayName,
  programmatic: orNull(t.name),
  owner: [t.partName, t.relId],
  range: t.range,
  rows: [orNull(t.headerRows), orNull(t.dataRows), orNull(t.totalsRows)],
  columns: t.columns.map((col) => col.name),
  dataStyles: t.columns.map((col) => orNull(col.appliedCellStyle.data)),
  filter: t.filter ? [t.filter.owner.kind, orNull(t.filter.buttons)] : null,
  style: t.style ? [orNull(t.style.name), t.style.source, t.style.rowBands] : null,
  overlaps: t.overlaps,
});

/** The facts of one sheet that the index decides. */
const sheetFacts = (s: SheetTables) => ({
  sheet: s.sheetPart,
  tables: s.tables.map(tableFacts),
  filter: s.filter ? [s.filter.owner.kind, orNull(s.filter.range), orNull(s.filter.buttons)] : null,
  problems: s.problems.map((p) => [p.code, orNull(p.partName), orNull(p.relId)]),
});

const valueFacts = (v: ResolvedValue | undefined) => {
  if (!v) return null;
  const x = v.value;
  const shown =
    x.kind === 'string' ? x.text : x.kind === 'number' || x.kind === 'boolean' ? x.value : x.kind;
  return [shown, v.formula, v.stale];
};

/** The facts of one preview: per table, the header cells, the totals cells and the counts. */
export function previewFacts(r: TablePreviewResult) {
  if (!r.ok) return { refused: r.reason };
  return {
    tables: r.tables.map((t) => ({
      name: t.table.displayName,
      ambiguous: t.ambiguous,
      cells: t.cells.length,
      header: t.cells
        .filter((x) => x.area === 'header')
        .map((x) => [
          x.col,
          orNull(x.caption),
          orNull(x.captionMatches),
          orNull(x.filterButton),
          orNull(x.criterion),
        ]),
      totals: t.cells
        .filter((x) => x.area === 'totals')
        .map((x) => [
          x.col,
          orNull(x.totals?.function),
          orNull(x.totals?.label),
          orNull(x.totals?.formula?.text),
          valueFacts(x.value),
        ]),
      calculated: t.cells.filter((x) => x.calculatedFormula !== undefined).length,
    })),
    sheetButtons: r.sheetButtons.map((b) => [b.row, b.col, orNull(b.criterion)]),
    problems: r.problems.map((p) => p.code),
  };
}

const partOf = (pkg: XlsxPackage, name: string): PackagePart => {
  const part = pkg.parts.get(name);
  if (!part) throw new Error(`the generated workbook has no part ${name}`);
  return part;
};

const TABLE2 = '/xl/tables/table2.xml';

/** The facts of `workbookTables`: the tables of each sheet with their owner and id. */
const bookFacts = (w: ReturnType<typeof workbookTables>) => ({
  sheets: w.sheets.map((s) => [
    s.sheetPart,
    s.tables.map((t) => [t.displayName, t.partName, t.relId, orNull(t.id)]),
    s.problems.map((p) => p.code),
  ]),
  problems: w.problems.map((p) => [p.code, orNull(p.partName), orNull(p.relId)]),
});

/** The facts of `referenceTables`: the place, the row areas and the captions of each table. */
const referenceFacts = (tables: ReturnType<typeof referenceTables>) =>
  tables?.map((t) => [
    t.displayName,
    t.sheet,
    t.partName,
    t.range,
    [orNull(t.headerRows), orNull(t.dataRows), orNull(t.totalsRows)],
    t.columns,
  ]) ?? null;

const BUTTONS = { row: 0, left: 0, right: 3 };
/** The table `Items` of the fixture: `A1:D6`, a header row, four records and a totals row. */
const ITEMS_TABLE = {
  name: 'Items',
  programmatic: 'Items',
  owner: [TABLE1, 'rIdT1'],
  range: [0, 0, 5, 3],
  rows: [
    [0, 0],
    [1, 4],
    [5, 5],
  ],
  columns: ['Item', 'Qty', 'Price', 'Total'],
  dataStyles: [null, null, 'Normal', null],
  filter: ['table', BUTTONS],
  style: ['FixtureStripes', 'workbook', [2, 1]],
  overlaps: false,
};
/** The table `Rates` of the fixture: `F1:G3`, a header row, no filter, an undefined style. */
const RATES_TABLE = {
  name: 'Rates',
  programmatic: 'Rates',
  owner: [TABLE2, 'rIdT2'],
  range: [0, 5, 2, 6],
  rows: [[0, 0], [1, 2], null],
  columns: ['Code', 'Rate'],
  dataStyles: [null, null],
  filter: null,
  style: [MISSING_TABLE_STYLE, 'implied', [1, 1]],
  overlaps: false,
};
const LOG_SHEET = {
  sheet: LOG,
  tables: [],
  filter: ['sheet', [0, 0, 3, 1], { row: 0, left: 0, right: 1 }],
  problems: [],
};
/** One build of the sheet `Items` of the fixture, cold: two parts, two filters with `Log`. */
const ITEMS_BUILD = {
  'table.styleFactsBuilds': 1,
  'table.styleFactsHits': 0,
  'table.contentTypeChecks': 1,
  'table.definitionReads': 2,
  'table.definitionParses': 2,
  'table.contentTypeReads': 2,
  // Two relationships of the sheet, read once by the reader and once as written.
  'table.relationshipReads': 4,
  'table.overlapChecks': 1,
};

/** The header cells of the table `Items` in a preview: column, caption, match, button, criterion. */
const ITEMS_HEADER = [
  [0, 'Item', true, true, null],
  [1, 'Qty', true, true, 'custom'],
  [2, 'Price', true, true, null],
  [3, 'Total', true, true, null],
];
const ITEMS_PREVIEW = {
  name: 'Items',
  ambiguous: false,
  cells: 24,
  header: ITEMS_HEADER,
  // The stored totals: a label, two stored formulas with their stored results, and no value.
  totals: [
    [0, 'none', 'Total', null, ['Total', false, false]],
    [1, 'custom', null, 'SUBTOTAL(109,Items[Qty])', [10, true, false]],
    [2, 'none', null, null, null],
    [3, 'custom', null, 'SUBTOTAL(109,Items[Total])', [19.5, true, false]],
  ],
  calculated: 4,
};
const RATES_PREVIEW = {
  name: 'Rates',
  ambiguous: false,
  cells: 6,
  header: [
    [5, 'Code', true, false, null],
    [6, 'Rate', true, false, null],
  ],
  totals: [],
  calculated: 0,
};
/** The cells of the sheet `Items`, which one build of its cell index reads. */
const ITEMS_CELLS = 29;

// A Table Definition part needs an x:table root (ECMA-376 Part 1, 12.3.21). A different root
// cannot supply a table name to the formula editor, even with the same attributes and columns.
const readScope: StoreCase['run'] = ([pkg], call) => {
  const scope = call('formulaScope', formulaScope);
  const first = scope(pkg!);
  const parsed = call('tokenizeFormula', tokenizeFormula)('Items[Qty]');
  if (!parsed.ok) throw new Error('invalid table reference fixture');
  return {
    sheets: [...first.sheets],
    tables: [...first.tables],
    problem: checkFormulaReferences(parsed.tokens, first)?.problem ?? null,
    reused: first === scope(pkg!),
  };
};
// Both inputs have seven distinct content types and two table parts. The warm call reads neither.
const SCOPE_WORK = { 'table.contentTypeChecks': 7, 'table.definitionParses': 2 };

const CASES: readonly StoreCase[] = [
  {
    check: 'table.scope.structured-reference',
    ids: [SCOPE_BOOK],
    books: [tablePreviewFixture()],
    expected: {
      result: { sheets: ['ITEMS', 'LOG'], tables: ['ITEMS', 'RATES'], problem: null, reused: true },
      work: SCOPE_WORK,
    },
    run: readScope,
  },
  {
    check: 'table.scope.wrong-root',
    ids: [SCOPE_BOOK],
    books: [
      tablePreviewWorkbook({
        items: replaceOnce(
          replaceOnce(itemsTableXml(), '<table ', '<other '),
          '</table>',
          '</other>'
        ),
      }),
    ],
    expected: {
      result: {
        sheets: ['ITEMS', 'LOG'],
        tables: ['RATES'],
        problem: 'unknown-table',
        reused: true,
      },
      work: SCOPE_WORK,
    },
    run: readScope,
  },
  {
    check: 'table.index.sheet-tables.cold-warm',
    ids: [SHEET_BOOK, SHEET_STYLES, FACTS_STYLES],
    books: [tablePreviewFixture()],
    // The second call of `Items` reuses the cold build: one identity check for each table part.
    expected: {
      result: [
        { sheet: ITEMS, tables: [ITEMS_TABLE, RATES_TABLE], filter: null, problems: [] },
        true,
        LOG_SHEET,
      ],
      work: {
        ...ITEMS_BUILD,
        'table.sheetBuilds': 2,
        'table.partChecks': 2,
        'table.filterColumns': 2,
      },
    },
    run: ([pkg], call) => {
      const read = call('sheetTables', sheetTables);
      const cold = read(pkg!, ITEMS);
      const warm = read(pkg!, ITEMS);
      return [sheetFacts(cold), warm === cold, sheetFacts(read(pkg!, LOG))];
    },
  },
  {
    check: 'table.index.sheet-tables.changed-part',
    ids: [SHEET_BOOK, SHEET_STYLES, FACTS_STYLES],
    books: [tablePreviewFixture(), changedStylesBook()],
    // The second build reads the changed part again and the unchanged part from the cache. The
    // styles part is the same object, so the style facts of the first build apply.
    expected: {
      result: {
        sheet: ITEMS,
        tables: [
          {
            ...ITEMS_TABLE,
            dataStyles: [null, null, null, null],
            style: ['FixtureGone', 'implied', [1, 1]],
          },
          RATES_TABLE,
        ],
        filter: null,
        problems: [
          ['dxf-out-of-range', TABLE1, 'rIdT1'],
          ['unknown-cell-style', TABLE1, 'rIdT1'],
        ],
      },
      work: {
        'table.sheetBuilds': 2,
        'table.partChecks': 1,
        'table.definitionReads': 4,
        'table.definitionParses': 3,
        'table.contentTypeReads': 4,
        'table.contentTypeChecks': 2,
        'table.styleFactsBuilds': 1,
        'table.styleFactsHits': 1,
        'table.relationshipReads': 8,
        'table.overlapChecks': 2,
        'table.filterColumns': 2,
      },
    },
    run: ([base, changed], call) => {
      const read = call('sheetTables', sheetTables);
      read(base!, ITEMS);
      return sheetFacts(read(withPart(base!, partOf(changed!, TABLE1)), ITEMS));
    },
  },
  {
    check: 'table.index.workbook-tables.names',
    ids: [BOOK_TABLES],
    books: [tablePreviewFixture()],
    // The second call builds no sheet and returns the same sheet indexes.
    expected: {
      result: [
        {
          sheets: [
            [
              ITEMS,
              [
                ['Items', TABLE1, 'rIdT1', 1],
                ['Rates', TABLE2, 'rIdT2', 2],
              ],
              [],
            ],
            [LOG, [], []],
          ],
          problems: [],
        },
        true,
      ],
      work: { ...ITEMS_BUILD, 'table.sheetBuilds': 2, 'table.partChecks': 2 },
    },
    run: ([pkg], call) => {
      const all = call('workbookTables', workbookTables);
      const cold = all(pkg!);
      const warm = all(pkg!);
      return [bookFacts(cold), warm.sheets.every((s, i) => s === cold.sheets[i])];
    },
  },
  {
    check: 'table.index.workbook-tables.renamed',
    ids: [BOOK_TABLES],
    books: [renamedBook()],
    expected: {
      result: {
        sheets: [
          [
            ITEMS,
            [
              ['Items', TABLE1, 'rIdT1', 1],
              ['ITEMS', TABLE2, 'rIdT2', 2],
            ],
            [],
          ],
          [LOG, [], []],
        ],
        problems: [
          ['table-name-is-defined-name', TABLE1, 'rIdT1'],
          ['duplicate-table-name', TABLE2, 'rIdT2'],
          ['table-name-is-defined-name', TABLE2, 'rIdT2'],
        ],
      },
      work: { ...ITEMS_BUILD, 'table.sheetBuilds': 2, 'table.partChecks': 0 },
    },
    run: ([pkg], call) => bookFacts(call('workbookTables', workbookTables)(pkg!)),
  },
  {
    check: 'table.references.names',
    ids: [REFERENCE_BOOK],
    books: [tablePreviewFixture()],
    // The second call builds no sheet again. No cell index is built.
    expected: {
      result: [
        [
          ['Items', 0, TABLE1, [0, 0, 5, 3], ITEMS_TABLE.rows, ITEMS_TABLE.columns],
          ['Rates', 0, TABLE2, [0, 5, 2, 6], RATES_TABLE.rows, RATES_TABLE.columns],
        ],
        true,
      ],
      work: {
        ...ITEMS_BUILD,
        'table.sheetBuilds': 2,
        'table.partChecks': 2,
        sheetIndexBuilds: 0,
      },
    },
    run: ([pkg], call) => {
      const read = call('referenceTables', referenceTables);
      const cold = referenceFacts(read(pkg!));
      return [cold, JSON.stringify(referenceFacts(read(pkg!))) === JSON.stringify(cold)];
    },
  },
  {
    check: 'table.references.renamed',
    ids: [REFERENCE_BOOK],
    books: [renamedBook()],
    // Two tables and a defined name have one key: a formula can name neither table.
    expected: {
      result: [],
      work: { ...ITEMS_BUILD, 'table.sheetBuilds': 2, 'table.partChecks': 0 },
    },
    run: ([pkg], call) => referenceFacts(call('referenceTables', referenceTables)(pkg!)),
  },
  {
    check: 'table.preview.items.cold-warm',
    ids: [PREVIEW_BOOK, PREVIEW_INDEX],
    books: [tablePreviewFixture()],
    // Each preview looks up each visible row of a table once (6 + 3) and each visible cell by its
    // key (24 + 6), never a scan. The second preview builds neither index again.
    expected: {
      result: [{ tables: [ITEMS_PREVIEW, RATES_PREVIEW], sheetButtons: [], problems: [] }, true],
      work: {
        'table.sheetBuilds': 1,
        'table.partChecks': 2,
        'table.tableVisits': 4,
        'table.rowLookups': 18,
        'table.cellLookups': 60,
        'table.headerReads': 12,
        'table.filterSearchSteps': 8,
        sheetIndexBuilds: 1,
        sheetIndexCells: ITEMS_CELLS,
      },
    },
    run: ([pkg], call) => {
      const preview = call('tablePreview', tablePreview);
      const cold = previewFacts(preview(pkg!, 'Items', [0, 0, 5, 6]));
      const warm = previewFacts(preview(pkg!, 'Items', [0, 0, 5, 6]));
      return [cold, JSON.stringify(warm) === JSON.stringify(cold)];
    },
  },
  {
    check: 'table.preview.bounded',
    ids: [PREVIEW_BOOK, PREVIEW_INDEX],
    books: [tablePreviewFixture()],
    // The two refusals read no cell. The small viewport reads the four cells of `A1:B2`.
    expected: {
      result: [
        { refused: 'viewport-too-large' },
        { refused: 'bad-viewport' },
        {
          tables: [
            {
              name: 'Items',
              ambiguous: false,
              cells: 4,
              header: ITEMS_HEADER.slice(0, 2),
              totals: [],
              calculated: 0,
            },
          ],
          sheetButtons: [],
          problems: [],
        },
      ],
      work: {
        'table.sheetBuilds': 1,
        'table.tableVisits': 2,
        'table.rowLookups': 2,
        'table.cellLookups': 4,
        'table.headerReads': 2,
        'table.filterSearchSteps': 2,
        sheetIndexBuilds: 1,
        sheetIndexCells: ITEMS_CELLS,
      },
    },
    run: ([pkg], call) => {
      const preview = call('tablePreview', tablePreview);
      return [
        previewFacts(preview(pkg!, 'Items', [0, 0, 1000, 1000])),
        previewFacts(preview(pkg!, 'Items', [1, 0, 0, 0])),
        previewFacts(preview(pkg!, 'Items', [0, 0, 1, 1])),
      ];
    },
  },
  {
    check: 'table.preview.sheet-filter',
    ids: [PREVIEW_BOOK],
    books: [tablePreviewFixture()],
    // The sheet `Log` has no table: the preview shows the two buttons and reads no cell.
    expected: {
      result: {
        tables: [],
        sheetButtons: [
          [0, 0, 'values'],
          [0, 1, null],
        ],
        problems: [],
      },
      work: {
        'table.sheetBuilds': 1,
        'table.tableVisits': 0,
        'table.cellLookups': 0,
        'table.filterSearchSteps': 2,
        sheetIndexBuilds: 0,
      },
    },
    run: ([pkg], call) =>
      previewFacts(call('tablePreview', tablePreview)(pkg!, 'Log', [0, 0, 3, 1])),
  },
  {
    check: 'table.preview.changed-caption',
    ids: [PREVIEW_BOOK, PREVIEW_INDEX],
    books: [captionBook()],
    // The header row of `Items` only: the stored text of `B1` no longer equals the caption.
    expected: {
      result: {
        tables: [
          {
            name: 'Items',
            ambiguous: false,
            cells: 4,
            header: [ITEMS_HEADER[0], [1, 'Qty', false, true, 'custom'], ...ITEMS_HEADER.slice(2)],
            totals: [],
            calculated: 0,
          },
        ],
        sheetButtons: [],
        problems: [],
      },
      work: {
        'table.sheetBuilds': 1,
        'table.tableVisits': 2,
        'table.rowLookups': 1,
        'table.cellLookups': 4,
        'table.headerReads': 4,
        'table.filterSearchSteps': 4,
        sheetIndexBuilds: 1,
        sheetIndexCells: ITEMS_CELLS,
      },
    },
    run: ([pkg], call) =>
      previewFacts(call('tablePreview', tablePreview)(pkg!, 'Items', [0, 0, 0, 3])),
  },
];

/** The fixed table checks, in run order. */
export const TABLE_CASES: readonly StoreCase[] = CASES;
