// Limits and lifetime of the table readers (change `workbook-table-editing`, task 1.1): formula
// edits past the definition cache capacity, oversized fields and filters against the charge
// limits, release of a dropped revision while a successor is live, content type swaps in both
// directions, and malformed values (ECMA-376 Part 1, 18.2.5, 18.3.1.94, 18.5.1.2, 18.5.1.3 and
// 18.18.78).

import { describe, expect, test } from 'bun:test';
import {
  buildXlsx,
  c,
  row,
  type FixtureWorkbook,
} from '../../../../../scripts/fixtures/builder.ts';
import {
  TABLE_CONTENT_TYPE,
  itemsTableXml,
  tablePreviewWorkbook,
} from '../../../../../scripts/fixtures/table-cases.ts';
import { CONTENT_TYPES_PART, readXlsx, type XlsxPackage } from '../package/package.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import { formulaScope } from '../formula/references.ts';
import {
  MAX_CACHED_SHEET_CHARGE,
  sheetTables,
  tableAt,
  tableRange,
  tableSheetCacheTestHooks,
  type TableProblemCode,
} from '../workbook/table-index.ts';
import {
  MAX_CACHED_TABLE_CHARGE,
  MAX_CACHED_TABLE_DEFINITIONS,
  tableDefinition,
  tableDefinitionCacheTestHooks,
} from '../workbook/table-definition.ts';
import { tableWorkTestRecorder } from '../workbook/table-work.ts';

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const TABLE_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/table';
const SHEET = '/xl/worksheets/sheet1.xml';
const enc = new TextEncoder();
const rec = tableWorkTestRecorder();
const definitions = tableDefinitionCacheTestHooks();
const sheets = tableSheetCacheTestHooks();

function open(wb: FixtureWorkbook): XlsxPackage {
  const read = readXlsx(buildXlsx(wb));
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  return read.pkg;
}

const codes = (st: { problems: readonly { code: TableProblemCode }[] }) =>
  st.problems.map((p) => p.code);
const ITEMS = itemsTableXml();
const items = (xml: string, extra: Partial<FixtureWorkbook> = {}) =>
  sheetTables(open({ ...tablePreviewWorkbook({ items: xml }), ...extra }), SHEET);

/** `n` disjoint one-column tables on column A of the sheet `S`. */
function manyTables(n: number): FixtureWorkbook {
  const ids = Array.from({ length: n }, (_, i) => i + 1);
  return {
    sheets: [
      {
        name: 'S',
        rows: row(1, [c('A1', 1)]),
        afterPageSetup: `<tableParts count="${n}">${ids.map((i) => `<tablePart r:id="rIdT${i}"/>`).join('')}</tableParts>`,
        rels: ids.map((i) => [`rIdT${i}`, TABLE_REL, `../tables/table${i}.xml`] as const),
      },
    ],
    extraParts: ids.map(
      (i) =>
        [
          `xl/tables/table${i}.xml`,
          TABLE_CONTENT_TYPE,
          enc.encode(
            `<table xmlns="${NS}" id="${i}" displayName="Table_${i}" ref="A${2 * i}:A${2 * i + 1}"><tableColumns><tableColumn id="1" name="A"/></tableColumns></table>`
          ),
        ] as const
    ),
  };
}

describe('formula edits past the capacity of the definition cache', () => {
  for (const n of [MAX_CACHED_TABLE_DEFINITIONS, MAX_CACHED_TABLE_DEFINITIONS + 1])
    test(`${n} tables: three formula edits decode no unchanged table part`, () => {
      const store = new WorkbookDocumentStore(open(manyTables(n)));
      definitions.clear();
      rec.reset();
      expect(formulaScope(store.package).tables.size).toBe(n);
      expect(rec.snapshot().definitionParses).toBe(n);
      for (let i = 0; i < 3; i += 1) {
        const before = store.package;
        rec.reset();
        const edit = store.transact([
          {
            op: 'setCellValue',
            sheet: 'S',
            ref: 'D1',
            value: { type: 'formula', text: `A1+${i + 1}` },
          },
        ]);
        expect(edit.ok).toBe(true);
        formulaScope(before);
        formulaScope(store.package);
        expect(rec.snapshot().definitionParses).toBe(0);
      }
    });

  test('a changed table part is read again for the formula scope', () => {
    const wb = tablePreviewWorkbook();
    const a = open(wb);
    formulaScope(a);
    const b = open(
      tablePreviewWorkbook({ items: ITEMS.replace('displayName="Items"', 'displayName="Goods"') })
    );
    rec.reset();
    expect(formulaScope(b).tables.has('GOODS')).toBe(true);
    expect(rec.snapshot().definitionParses).toBe(2);
  });
});

describe('oversized fields and filters stay inside the charge limits', () => {
  test('an invalid table type is replaced by the default and not kept', () => {
    definitions.clear();
    const long = 't'.repeat(MAX_CACHED_TABLE_CHARGE + 1);
    const definition = tableDefinition({
      kind: 'binary',
      partName: '/xl/tables/t.xml',
      bytes: enc.encode(ITEMS.replace('id="1"', `tableType="${long}" id="1"`)),
    });
    expect(definition.table?.tableType).toBe('worksheet');
    expect(definition.problems).toEqual(['bad-attribute']);
    expect(definitions.stats().charge).toBeLessThan(10_000);
    expect(codes(items(ITEMS.replace('id="1"', 'tableType="queryTable" id="1"')))).toEqual([]);
  });

  test('an oversized comment makes a definition that is read and not kept', () => {
    definitions.clear();
    rec.reset();
    const definition = tableDefinition({
      kind: 'binary',
      partName: '/xl/tables/t.xml',
      bytes: enc.encode(
        ITEMS.replace('id="1"', `comment="${'c'.repeat(MAX_CACHED_TABLE_CHARGE)}" id="1"`)
      ),
    });
    expect(definition.table?.comment?.length).toBe(MAX_CACHED_TABLE_CHARGE);
    expect(rec.snapshot().definitionsNotKept).toBe(1);
    expect(definitions.stats()).toEqual({ entries: 0, charge: 0 });
  });

  test('sheet filters of 16,384 columns are charged, so nine sheets cannot all stay', () => {
    sheets.clear();
    const n = 16_384;
    const wide = () =>
      open({
        sheets: [
          {
            name: 'Wide',
            rows: row(1, [c('A1', 1)]),
            beforeMerges: `<autoFilter ref="A1:XFD2">${Array.from({ length: n }, (_, i) => `<filterColumn colId="${i}"/>`).join('')}</autoFilter>`,
          },
        ],
      });
    const all = Array.from({ length: 9 }, wide);
    rec.reset();
    for (const pkg of all) sheetTables(pkg, SHEET);
    expect(rec.snapshot().cacheEvictions).toBeGreaterThan(0);
    const { entries, charge } = sheets.stats();
    expect(entries).toBeLessThan(9);
    expect(charge).toBeLessThanOrEqual(MAX_CACHED_SHEET_CHARGE);
    expect(charge).toBeGreaterThanOrEqual(entries * 32 * n);
  });
});

describe('a dropped revision is released while its successor is live', () => {
  test('the shared x:tableParts key keeps no part of the dropped revision', async () => {
    sheets.clear();
    definitions.clear();
    const table = '/xl/tables/table1.xml';
    const made = (() => {
      const a = open(tablePreviewWorkbook());
      const b = open(
        tablePreviewWorkbook({ items: ITEMS.replace('name="Qty"', 'name="Quantity"') })
      );
      sheetTables(a, SHEET);
      // The successor shares the worksheet part, so it shares the x:tableParts key.
      const successor: XlsxPackage = { parts: new Map(a.parts).set(table, b.parts.get(table)!) };
      const old = a.parts.get(table)!;
      return {
        successor,
        oldPart: new WeakRef(old),
        oldBytes: new WeakRef(old.kind === 'binary' ? old.bytes : {}),
      };
    })();
    // No read of the successor before the collection.
    for (let i = 0; i < 2; i += 1) {
      await Bun.sleep(0);
      Bun.gc(true);
    }
    expect([made.oldPart.deref(), made.oldBytes.deref()]).toEqual([undefined, undefined]);
    expect(sheetTables(made.successor, SHEET).tables[0]?.columns[1]?.name).toBe('Quantity');
  });
});

describe('a change of the content types alone', () => {
  test('both directions: tables become unknown parts, and are tables again', () => {
    const wb = tablePreviewWorkbook();
    const a = open(wb);
    const b = open({
      ...wb,
      extraParts: wb.extraParts!.map((p) => [p[0], 'application/octet-stream', p[2]] as const),
    });
    const withTypes = (from: XlsxPackage, types: XlsxPackage): XlsxPackage => ({
      parts: new Map(from.parts).set(CONTENT_TYPES_PART, types.parts.get(CONTENT_TYPES_PART)!),
    });
    expect(sheetTables(a, SHEET).tables.length).toBe(2);
    rec.reset();
    const binary = withTypes(a, b);
    expect(codes(sheetTables(binary, SHEET))).toEqual(['wrong-content-type', 'wrong-content-type']);
    expect(formulaScope(binary).tables.size).toBe(0);
    const back = withTypes(binary, a);
    const again = sheetTables(back, SHEET);
    expect(again.tables.map((t) => t.displayName)).toEqual(['Items', 'Rates']);
    expect(rec.snapshot()).toMatchObject({ sheetBuilds: 2, definitionParses: 0 });
  });
});

describe('malformed values', () => {
  test('a display name in the range A1 to XFD1048576 is an error, in any case (18.2.5)', () => {
    for (const name of ['A1', 'xfd1048576', 'LOG10'])
      expect(codes(items(ITEMS.replace('displayName="Items"', `displayName="${name}"`)))).toEqual([
        'bad-display-name',
      ]);
    for (const name of ['LOGO1000', 'Items_2', 'XFE1'])
      expect(codes(items(ITEMS.replace('displayName="Items"', `displayName="${name}"`)))).toEqual(
        []
      );
  });

  test('a column without @name records bad-column-name', () => {
    expect(codes(items(ITEMS.replace(' name="Item"', '')))).toEqual(['bad-column-name']);
  });

  test('two tables of a sheet with one @name record duplicate-programmatic-name', () => {
    expect(codes(items(ITEMS.replace('name="Items"', 'name="Rates"')))).toEqual([
      'duplicate-programmatic-name',
    ]);
  });

  test('a relationship id that two relationships share is declined (18.3.1.94)', () => {
    const wb = tablePreviewWorkbook();
    const rels = [
      ['rIdT1', TABLE_REL, '../tables/table1.xml'],
      ['rIdT1', TABLE_REL, '../tables/table2.xml'],
      wb.sheets[0]!.rels![1]!,
    ] as const;
    const st = sheetTables(
      open({ ...wb, sheets: [{ ...wb.sheets[0]!, rels }, wb.sheets[1]!] }),
      SHEET
    );
    expect(codes(st)).toEqual(['duplicate-relationship-id']);
    expect(st.tables.map((t) => t.displayName)).toEqual(['Rates']);
  });

  test('a cell that two tables share has no unique owner', () => {
    const st = items(ITEMS.replace('ref="A1:D6"', 'ref="D1:G6"'));
    expect(tableAt(st, 0, 5)).toBeUndefined();
    expect(tableAt(st, 0, 3)?.displayName).toBe('Items');
  });

  test('a reference of more than one area is refused', () => {
    // The work bound of a long text is tested in `table-index-owners.test.ts`.
    expect(tableRange(':'.repeat(1024))).toBeUndefined();
    expect(tableRange('A1:XFD1048576')).toEqual([0, 0, 1_048_575, 16_383]);
    expect(tableRange('A1:B2:C3')).toBeUndefined();
  });
});
