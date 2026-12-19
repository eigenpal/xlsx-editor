// Table names, padded flags, part identity and relationship ids of the table readers (change
// `workbook-table-editing`, task 1.1). A table `@displayName` and `@name` have the restrictions of
// a defined name (ECMA-376 Part 1, 18.5.1.2), whose grammar and forbidden forms are in 18.17.2.5
// and whose grid limit is in 18.17.5.1. The names are `ST_Xstring` (22.9.2.19). A relationship
// `@Id` is unique within its relationship part (ECMA-376 Part 2, 6.5.3.4).

import { describe, expect, test } from 'bun:test';
import { buildXlsx, type FixtureWorkbook } from '../../../../../scripts/fixtures/builder.ts';
import {
  itemsTableXml,
  tablePreviewWorkbook,
} from '../../../../../scripts/fixtures/table-cases.ts';
import { readXlsx, type PackagePart, type XlsxPackage } from '../package/package.ts';
import { sheetTables, type TableProblemCode } from '../workbook/table-index.ts';
import { isTableName, readBoolean } from '../workbook/table-definition.ts';

const TABLE_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/table';
const SHEET = '/xl/worksheets/sheet1.xml';
const ITEMS = itemsTableXml();

function open(wb: FixtureWorkbook): XlsxPackage {
  const read = readXlsx(buildXlsx(wb));
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  return read.pkg;
}

const codes = (st: { problems: readonly { code: TableProblemCode }[] }) =>
  st.problems.map((p) => p.code);
const items = (xml: string) => sheetTables(open(tablePreviewWorkbook({ items: xml })), SHEET);
const withDisplayName = (name: string) =>
  items(ITEMS.replace('displayName="Items"', `displayName="${name}"`));
const withName = (name: string) => items(ITEMS.replace(' name="Items"', ` name="${name}"`));

describe('the name grammar of 18.17.2.5', () => {
  test('a name starts with a letter, an underscore or a backslash', () => {
    for (const name of ['Items', '_ok', '\\.2', 'A.b', 'Items_2', 'x.1_y']) {
      expect(isTableName(name)).toBe(true);
    }
    for (const name of ['3-Invalid', '1ab', '.a', 'Table#', 'a!b', '$A$1', 'a\\b', 'A 1', '']) {
      expect(isTableName(name)).toBe(false);
    }
  });

  test('TRUE and FALSE are refused in any case, and a longer name is not', () => {
    for (const name of ['TRUE', 'true', 'False', 'FALSE']) expect(isTableName(name)).toBe(false);
    for (const name of ['True1', 'FALSEHOOD', '_TRUE']) expect(isTableName(name)).toBe(true);
  });

  test('a cell reference of the grid is refused, and a name outside the grid is kept', () => {
    // A1 forms, with leading zeros in the row (`digit-sequence`, 18.17.2.3.1).
    for (const name of ['A1', 'a1', 'xfd1048576', 'LOG10', 'X0001', `A${'0'.repeat(30)}1`]) {
      expect(isTableName(name)).toBe(false);
    }
    // R1C1 forms (18.17.2.3.2): `R` and `C` alone name the current row and column. `C16385`
    // and `CR1` are A1 references.
    for (const name of [
      'R1C1',
      'R',
      'C',
      'rc',
      'RC1',
      'R5',
      'C16384',
      'R1048576C16384',
      'C16385',
      'CR1',
    ]) {
      expect(isTableName(name)).toBe(false);
    }
    // Outside the grid, or not a reference: 18.17.5.1 gives `LOGO1000` as a name.
    for (const name of ['LOGO1000', 'XFE1', 'A0', 'R0', 'R0C1', 'RC0', 'R1048577', 'XFD1048577']) {
      expect(isTableName(name)).toBe(true);
    }
  });

  test('a letter of any script is accepted, and other characters above U+007F are not', () => {
    for (const name of ['Données', '表1', 'Ölpreis', 'a\u0301', '_δ.2']) {
      expect(isTableName(name)).toBe(true);
    }
    // A no-break space, an ideographic space, a symbol, a mark first, an unpaired surrogate.
    for (const name of ['x\u00a0y', 'x\u3000y', 'x€', '\u0301a', 'x\ud800', '\udc00x']) {
      expect(isTableName(name)).toBe(false);
    }
    // A full upper-case map would make `ß1` the cell reference `SS1`; the fold is ASCII only.
    expect(isTableName('ß1')).toBe(true);
  });
});

describe('table names in a part', () => {
  test('a bad display name or @name is recorded, and the table and its columns are kept', () => {
    for (const name of ['3-Invalid', 'TRUE', 'false', 'R1C1', 'X0001']) {
      const st = withDisplayName(name);
      expect(codes(st)).toEqual(['bad-display-name']);
      const table = st.tables.find((t) => t.displayName === name);
      expect(table?.range).toEqual([0, 0, 5, 3]);
      expect(table?.columns.map((c) => c.name)).toEqual(['Item', 'Qty', 'Price', 'Total']);
    }
    for (const name of ['3-Invalid', 'TRUE', 'A1', 'Table#', '']) {
      const st = withName(name);
      expect(codes(st)).toEqual(['bad-programmatic-name']);
      expect(st.tables.find((t) => t.displayName === 'Items')?.name).toBe(name);
    }
    expect(codes(withName('LOGO1000'))).toEqual([]);
    expect(codes(withDisplayName('LOGO1000'))).toEqual([]);
  });

  test('the check reads the decoded ST_Xstring', () => {
    // `_x0020_` is a space, `_x0031_` a digit first, and `_x00E9_` a letter.
    expect(codes(withDisplayName('Items_x0020_A'))).toEqual(['bad-display-name']);
    expect(codes(withDisplayName('_x0031_ab'))).toEqual(['bad-display-name']);
    expect(codes(withName('_x0054_RUE'))).toEqual(['bad-programmatic-name']);
    const st = withDisplayName('A_x00E9_');
    expect(codes(st)).toEqual([]);
    expect(st.tables.map((t) => t.displayName)).toContain('Aé');
    // `_x005F_` escapes the underscore, so the name is `Items_x0041_`, which is valid.
    expect(codes(withDisplayName('Items_x005F_x0041_'))).toEqual([]);
  });
});

describe('a padded xsd:boolean', () => {
  test('the whitespace collapses before the length check', () => {
    for (const n of [0, 59, 60, 65, 4096]) {
      expect(readBoolean(`${' '.repeat(n)}false\t`)).toBe(false);
      const st = items(
        ITEMS.replace(
          '<filterColumn colId="1">',
          `<filterColumn colId="1" showButton="${' '.repeat(n)}false">`
        )
      );
      expect(codes(st)).toEqual([]);
      const items1 = st.tables.find((t) => t.displayName === 'Items');
      expect(items1?.filter?.columns.find((c) => c.colId === 1)?.showButton).toBe(false);
    }
    expect(readBoolean(`${' '.repeat(64)}fals e`)).toBeNull();
    expect(readBoolean('false false')).toBeNull();
  });
});

describe('part identity', () => {
  test('two parts that share one byte array each keep their own part name', () => {
    const pkg = open(tablePreviewWorkbook());
    const one = pkg.parts.get('/xl/tables/table1.xml') as PackagePart & { kind: 'binary' };
    const two = pkg.parts.get('/xl/tables/table2.xml')!;
    expect(sheetTables(pkg, SHEET).tables.map((t) => t.partName)).toEqual([
      '/xl/tables/table1.xml',
      '/xl/tables/table2.xml',
    ]);
    const aliased: XlsxPackage = {
      ...pkg,
      parts: new Map(pkg.parts).set(two.partName, { ...two, kind: 'binary', bytes: one.bytes }),
    };
    const st = sheetTables(aliased, SHEET);
    expect(st.tables.map((t) => [t.partName, t.filter?.owner])).toEqual([
      ['/xl/tables/table1.xml', { kind: 'table', partName: '/xl/tables/table1.xml' }],
      ['/xl/tables/table2.xml', { kind: 'table', partName: '/xl/tables/table2.xml' }],
    ]);
  });

  test('a renamed part that reuses the bytes reports the new name', () => {
    const wb = tablePreviewWorkbook();
    const first = open(wb);
    const renamed = open({
      ...wb,
      sheets: [
        {
          ...wb.sheets[0]!,
          rels: [['rIdT1', TABLE_REL, '../tables/new.xml'], wb.sheets[0]!.rels![1]!],
        },
        wb.sheets[1]!,
      ],
      extraParts: [
        ['xl/tables/new.xml', ...wb.extraParts![0]!.slice(1)],
        wb.extraParts![1]!,
      ] as FixtureWorkbook['extraParts'],
    });
    const old = first.parts.get('/xl/tables/table1.xml') as PackagePart & { kind: 'binary' };
    expect(sheetTables(first, SHEET).tables[0]?.partName).toBe('/xl/tables/table1.xml');
    const moved = renamed.parts.get('/xl/tables/new.xml')!;
    const reused: XlsxPackage = {
      ...renamed,
      parts: new Map(renamed.parts).set(moved.partName, {
        ...moved,
        kind: 'binary',
        bytes: old.bytes,
      }),
    };
    const table = sheetTables(reused, SHEET).tables[0];
    expect(table?.partName).toBe('/xl/tables/new.xml');
    expect(table?.filter?.owner).toEqual({ kind: 'table', partName: '/xl/tables/new.xml' });
  });
});

describe('relationship ids as written', () => {
  test('a duplicate id is declined when the second target is invalid (Part 2, 6.5.3.4)', () => {
    const wb = tablePreviewWorkbook();
    const rels = [
      ['rIdT1', TABLE_REL, '../tables/table1.xml'],
      ['rIdT1', TABLE_REL, '../../../bad.xml'],
      wb.sheets[0]!.rels![1]!,
    ] as const;
    const st = sheetTables(
      open({ ...wb, sheets: [{ ...wb.sheets[0]!, rels }, wb.sheets[1]!] }),
      SHEET
    );
    expect(st.problems).toEqual([{ code: 'duplicate-relationship-id', relId: 'rIdT1' }]);
    expect(st.tables.map((t) => t.partName)).toEqual(['/xl/tables/table2.xml']);
  });
});
