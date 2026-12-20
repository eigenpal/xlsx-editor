// The table ops keep what they do not name (change `workbook-table-editing`, task 2.1): the other
// children of `x:tableParts` (`CT_TableParts`, ECMA-376 Part 1, 18.3.1.95) and of
// `x:tableColumns` (`CT_TableColumns`, 18.5.1.4) stay in place, with their attributes and
// namespace declarations, through the op, save and reopen, undo, redo, and a reload after redo.
// Markup Compatibility content (ECMA-376 Part 3: `mc:AlternateContent`, 7.5; `mc:ProcessContent`,
// 7.3) that can change the items of a list is refused before any write.

import { afterEach, beforeEach, describe, expect, test } from 'bun:test';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { buildXlsx } from '../../../../../scripts/fixtures/builder.ts';
import { readXlsx, relsPartName, type XlsxPackage } from '../package/package.ts';
import { relativeTarget } from '../table-edit/table-package.ts';
import { child, elements } from '../package/query.ts';
import { saveXlsx } from '../package-write/save.ts';
import { serializeXmlPart } from '../package-write/serialize.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import type { OpRejection, WorkbookOp } from '../store/ops.ts';
import { tableChecksTestHook } from '../table-edit/checks.ts';
import { sheetTables } from '../workbook/table-index.ts';
import {
  fruitWorkbook,
  fruitXml,
  open,
  sheetPart,
  tablesOn,
  testChecks,
} from './table-edit-helpers.ts';

beforeEach(() => tableChecksTestHook(testChecks()));
afterEach(() => tableChecksTestHook());

const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const ADD = 'urn:example:added';
const STAMP = '<add:stamp label="retain-note"/>';
const listWith = (inner: string, count = 1) =>
  `<tableParts xmlns:mc="${MC}" xmlns:add="${ADD}" mc:Ignorable="add" count="${count}">${inner}</tableParts>`;
const STAMPED = listWith(`<tablePart r:id="rIdT1"/>${STAMP}`);

/** The text of a part as it saves: a tree is serialized, bytes are decoded. */
function text(pkg: XlsxPackage, name: string): string {
  const part = pkg.parts.get(name);
  if (!part) return '';
  return part.kind === 'xml'
    ? String(serializeXmlPart(part.xml))
    : new TextDecoder().decode(part.bytes);
}
const sheetText = (pkg: XlsxPackage, sheet = 'S') => text(pkg, sheetPart(pkg, sheet));
const listText = (pkg: XlsxPackage, sheet = 'S') =>
  /<tableParts[\s\S]*<\/tableParts>|<tableParts[^>]*\/>/.exec(sheetText(pkg, sheet))?.[0];
const tableText = (pkg: XlsxPackage) => text(pkg, '/xl/tables/table1.xml');

function reload(pkg: XlsxPackage): XlsxPackage {
  const read = readXlsx(saveXlsx(pkg));
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  return read.pkg;
}

function apply(store: WorkbookDocumentStore, ...ops: WorkbookOp[]): XlsxPackage {
  const r = store.transact(ops);
  if (!r.ok) throw new Error(JSON.stringify(r.rejection));
  return store.package;
}

function refused(store: WorkbookDocumentStore, code: OpRejection['code'], ...ops: WorkbookOp[]) {
  const before = store.package;
  const r = store.transact(ops);
  expect(r.ok ? 'ok' : r.rejection.code).toBe(code);
  expect(store.package).toBe(before);
  expect(store.canUndo).toBe(false);
  return r.ok ? '' : (r.rejection.detail ?? '');
}

/**
 * Apply `ops`, then check `kept` after the op, after save and reopen, after undo (the source
 * text), after redo, and after a reload of the redone package.
 */
function keeps(
  store: WorkbookDocumentStore,
  read: (pkg: XlsxPackage) => string | undefined,
  kept: (s: string | undefined) => void,
  ...ops: WorkbookOp[]
) {
  const source = read(store.package);
  const after = apply(store, ...ops);
  kept(read(after));
  kept(read(reload(after)));
  expect(store.undo().ok).toBe(true);
  expect(read(store.package)).toBe(source);
  expect(store.redo().ok).toBe(true);
  expect(read(store.package)).toBe(read(after));
  kept(read(reload(store.package)));
}

const create: WorkbookOp = {
  op: 'createTable',
  sheet: 'S',
  ref: 'C1:C2',
  name: 'Notes',
  hasHeaders: true,
};

describe('x:tableParts keeps its other children in place', () => {
  test('a new table goes after the last x:tablePart; the stamp, mc:Ignorable and declarations stay', () => {
    const store = new WorkbookDocumentStore(open(fruitWorkbook({ tableParts: STAMPED })));
    keeps(
      store,
      listText,
      (s) => {
        expect(s).toContain('mc:Ignorable="add"');
        expect(s).toContain(`xmlns:add="${ADD}"`);
        expect(s).toContain('count="2"');
        expect(s).toMatch(
          /<tablePart r:id="rIdT1"\/><tablePart r:id="rId\d+"\/><add:stamp label="retain-note"\/>/
        );
      },
      create
    );
    expect(tablesOn(reload(store.package), 'S').map((t) => t.displayName)).toEqual([
      'Fruit',
      'Notes',
    ]);
  });

  test('a removed table takes out its x:tablePart only', () => {
    const store = new WorkbookDocumentStore(open(fruitWorkbook({ tableParts: STAMPED })));
    apply(store, create);
    keeps(
      store,
      listText,
      (s) => {
        expect(s).toMatch(
          /count="1"><tablePart r:id="rId\d+"\/><add:stamp label="retain-note"\/><\/tableParts>/
        );
      },
      { op: 'convertTableToRange', sheet: 'S', table: 'Fruit' }
    );
  });

  test('a list left with no x:tablePart and other children stays, with count 0', () => {
    for (const op of [
      { op: 'convertTableToRange', sheet: 'S', table: 'Fruit' },
      { op: 'deleteTable', sheet: 'S', table: 'Fruit', confirm: 'delete-values' },
    ] as const) {
      const store = new WorkbookDocumentStore(open(fruitWorkbook({ tableParts: STAMPED })));
      keeps(store, listText, (s) => expect(s).toBe(listWith(STAMP, 0)), op);
      const back = reload(store.package);
      expect(sheetTables(back, sheetPart(back, 'S'))).toMatchObject({ tables: [], problems: [] });
      // A new table joins that list.
      apply(store, create);
      expect(listText(store.package)).toMatch(/count="1"><tablePart r:id="rId\d+"\/><add:stamp/);
    }
  });

  test('a new x:tableParts goes before x:extLst of the worksheet', () => {
    const ext = `<ext uri="{00000000-0000-0000-0000-000000000001}"><add:k xmlns:add="${ADD}"/></ext>`;
    const store = new WorkbookDocumentStore(open(fruitWorkbook({ otherExt: ext })));
    keeps(
      store,
      (pkg) => sheetText(pkg, 'Other'),
      (s) => {
        expect(s).toMatch(
          /<tableParts count="1"><tablePart r:id="rId\d+"\/><\/tableParts><extLst>/
        );
        expect(s).toContain('<add:k');
      },
      { op: 'createTable', sheet: 'Other', ref: 'A1:B2', name: 'Sales', hasHeaders: true }
    );
  });

  test('markup compatibility content that can hold a table list is refused', () => {
    const cases = [
      // mc:AlternateContent among the children of x:tableParts.
      listWith(
        `<tablePart r:id="rIdT1"/><mc:AlternateContent><mc:Choice Requires="add"><add:x/></mc:Choice></mc:AlternateContent>`
      ),
      // An element of an ignorable namespace that holds an x:tablePart (mc:ProcessContent).
      listWith(`<add:wrap><tablePart r:id="rIdT1"/></add:wrap>`, 0).replace(
        'mc:Ignorable="add"',
        'mc:Ignorable="add" mc:ProcessContent="add:wrap"'
      ),
      // x:tableParts inside mc:AlternateContent of the worksheet.
      `<mc:AlternateContent xmlns:mc="${MC}" xmlns:fo="urn:example:opt"><mc:Choice Requires="fo"/><mc:Fallback><tableParts count="1"><tablePart r:id="rIdT1"/></tableParts></mc:Fallback></mc:AlternateContent>`,
    ];
    for (const tableParts of cases) {
      const store = new WorkbookDocumentStore(open(fruitWorkbook({ tableParts })));
      refused(store, 'table-unverified', create);
    }
    const store = new WorkbookDocumentStore(open(fruitWorkbook({ tableParts: cases[0] })));
    expect(
      refused(store, 'table-unverified', { op: 'convertTableToRange', sheet: 'S', table: 'Fruit' })
    ).toContain('markup compatibility');
  });
});

/** The table `Fruit` with foreign attributes and children, from `fruitXml`. */
const foreignTable = (columnsExtra: string, rootExtra = '') =>
  fruitXml(` xmlns:mc="${MC}" xmlns:add="${ADD}" mc:Ignorable="add" add:flag="1"`)
    .replace(
      '<tableColumn id="5" name="Qty"/>',
      `<tableColumn id="5" name="Qty" add:uid="{Q}"/>${columnsExtra}`
    )
    .replace('<tableStyleInfo', `${rootExtra}<tableStyleInfo`);

describe('x:table and x:tableColumns keep their other children in place', () => {
  const NOTE = '<add:note v="n"/>';

  test('a wider range adds the column after the last x:tableColumn and keeps the rest', () => {
    const store = new WorkbookDocumentStore(open(fruitWorkbook({ table: foreignTable(NOTE) })));
    keeps(
      store,
      tableText,
      (s) => {
        expect(s).toContain('add:flag="1"');
        expect(s).toContain('mc:Ignorable="add"');
        expect(s).toMatch(
          /count="3"><tableColumn id="1" name="Item"\/><tableColumn id="5" name="Qty" add:uid="\{Q\}"\/><tableColumn id="6" name="Note"\/><add:note v="n"\/><\/tableColumns>/
        );
      },
      { op: 'resizeTable', sheet: 'S', table: 'Fruit', ref: 'A1:C3' }
    );
  });

  test('a narrower range drops a column with foreign attributes only, and keeps the rest', () => {
    const store = new WorkbookDocumentStore(open(fruitWorkbook({ table: foreignTable(NOTE) })));
    keeps(
      store,
      tableText,
      (s) =>
        expect(s).toMatch(
          /count="1"><tableColumn id="1" name="Item"\/><add:note v="n"\/><\/tableColumns>/
        ),
      { op: 'resizeTable', sheet: 'S', table: 'Fruit', ref: 'A1:A3' }
    );
  });

  test('a column rename and a table rename keep attributes and children', () => {
    const store = new WorkbookDocumentStore(open(fruitWorkbook({ table: foreignTable(NOTE) })));
    keeps(
      store,
      tableText,
      (s) => {
        expect(s).toContain('<tableColumn id="5" name="Count" add:uid="{Q}"/><add:note v="n"/>');
        expect(s).toContain('name="Produce" displayName="Produce"');
        expect(s).toContain('add:flag="1"');
      },
      { op: 'renameTableColumn', sheet: 'S', table: 'Fruit', column: 5, name: 'Count' },
      { op: 'renameTable', sheet: 'S', table: 'Fruit', name: 'Produce' }
    );
  });

  test('a dropped column with a child element is refused', () => {
    const store = new WorkbookDocumentStore(
      open(
        fruitWorkbook({
          table: foreignTable('').replace(
            'add:uid="{Q}"/>',
            'add:uid="{Q}"><add:k/></tableColumn>'
          ),
        })
      )
    );
    const detail = refused(store, 'table-unverified', {
      op: 'resizeTable',
      sheet: 'S',
      table: 'Fruit',
      ref: 'A1:A3',
    });
    expect(detail).toContain('Qty');
  });

  test('markup compatibility content in x:tableColumns or x:table refuses a range or column edit', () => {
    const ac =
      '<mc:AlternateContent><mc:Choice Requires="add"><add:x/></mc:Choice></mc:AlternateContent>';
    const inColumns = new WorkbookDocumentStore(open(fruitWorkbook({ table: foreignTable(ac) })));
    refused(inColumns, 'table-unverified', {
      op: 'resizeTable',
      sheet: 'S',
      table: 'Fruit',
      ref: 'A1:C3',
    });
    refused(inColumns, 'table-unverified', {
      op: 'renameTableColumn',
      sheet: 'S',
      table: 'Fruit',
      column: 5,
      name: 'Count',
    });
    const inTable = new WorkbookDocumentStore(open(fruitWorkbook({ table: foreignTable('', ac) })));
    refused(inTable, 'table-unverified', {
      op: 'appendTableRows',
      sheet: 'S',
      table: 'Fruit',
      count: 1,
    });
    // A rename changes attributes only, so the content stays and the rename applies.
    for (const store of [inColumns, inTable]) {
      const after = apply(store, {
        op: 'renameTable',
        sheet: 'S',
        table: 'Fruit',
        name: 'Produce',
      });
      expect(tableText(reload(after))).toContain('<mc:AlternateContent>');
    }
  });
});

describe('an x:tableParts left with no x:tablePart keeps what it holds', () => {
  // `CT_TableParts` (18.3.1.95) permits zero `x:tablePart` children. An attribute of the list
  // itself (`mc:Ignorable` and an attribute of an ignorable namespace, Part 3, 7.2) and its
  // namespace declarations stay; only a list with nothing else is removed.
  const OWN = `xmlns:mc="${MC}" xmlns:add="${ADD}" mc:Ignorable="add" add:stamp="retain-attribute"`;
  const ownList = (inner: string, count: number) =>
    `<tableParts count="${count}" ${OWN}>${inner}</tableParts>`;
  // As the list saves: the declarations first, then `@count` and the other attributes.
  const saved = (count: number) =>
    `<tableParts xmlns:mc="${MC}" xmlns:add="${ADD}" count="${count}" mc:Ignorable="add" add:stamp="retain-attribute"`;
  const EMPTY = `${saved(0)}/>`;
  const escape = (t: string) => t.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const removals = [
    { op: 'convertTableToRange', sheet: 'S', table: 'Fruit' },
    { op: 'deleteTable', sheet: 'S', table: 'Fruit', confirm: 'delete-values' },
  ] as const;

  for (const op of removals)
    test(`${op.op} of the last table keeps the attributes and declarations of the list`, () => {
      const store = new WorkbookDocumentStore(
        open(fruitWorkbook({ tableParts: ownList('<tablePart r:id="rIdT1"/>', 1) }))
      );
      keeps(store, listText, (s) => expect(s).toBe(EMPTY), op);
      const back = reload(store.package);
      expect(sheetTables(back, sheetPart(back, 'S'))).toMatchObject({ tables: [], problems: [] });
      // A new table joins the kept list.
      apply(store, create);
      expect(listText(store.package)).toMatch(
        new RegExp(`^${escape(saved(1))}><tablePart r:id="rId\\d+"/></tableParts>$`)
      );
    });

  test('removing several tables one by one keeps the list until the last, then keeps it empty', () => {
    const store = new WorkbookDocumentStore(
      open(fruitWorkbook({ tableParts: ownList('<tablePart r:id="rIdT1"/>', 1) }))
    );
    const source = listText(store.package);
    apply(store, create);
    apply(store, { op: 'convertTableToRange', sheet: 'S', table: 'Fruit' });
    expect(listText(store.package)).toMatch(
      new RegExp(`^${escape(saved(1))}><tablePart r:id="rId\\d+"/></tableParts>$`)
    );
    apply(store, { op: 'deleteTable', sheet: 'S', table: 'Notes', confirm: 'delete-values' });
    expect(listText(store.package)).toBe(EMPTY);
    expect(listText(reload(store.package))).toBe(EMPTY);
    for (let i = 0; i < 3; i += 1) expect(store.undo().ok).toBe(true);
    expect(listText(store.package)).toBe(source);
    for (let i = 0; i < 3; i += 1) expect(store.redo().ok).toBe(true);
    expect(listText(store.package)).toBe(EMPTY);
    expect(listText(reload(store.package))).toBe(EMPTY);
  });

  test('attributes of the list whose namespaces the worksheet declares stay', () => {
    // The declarations are on `x:worksheet`, so `x:tableParts` has attributes and no declaration.
    const files = unzipSync(
      buildXlsx(
        fruitWorkbook({
          tableParts:
            '<tableParts count="1" mc:Ignorable="add" add:stamp="retain-attribute"><tablePart r:id="rIdT1"/></tableParts>',
        })
      )
    );
    const name = 'xl/worksheets/sheet1.xml';
    files[name] = strToU8(
      strFromU8(files[name]!).replace(
        '<worksheet ',
        `<worksheet xmlns:mc="${MC}" xmlns:add="${ADD}" `
      )
    );
    const read = readXlsx(zipSync(files));
    if (!read.ok) throw new Error(JSON.stringify(read.error));
    for (const op of removals) {
      const store = new WorkbookDocumentStore(read.pkg);
      const kept = `<tableParts count="0" mc:Ignorable="add" add:stamp="retain-attribute"/>`;
      keeps(store, listText, (s) => expect(s).toBe(kept), op);
    }
  });

  test('a namespace declaration alone keeps the list; a bare list is removed', () => {
    const declared = new WorkbookDocumentStore(
      open(
        fruitWorkbook({
          tableParts: `<tableParts count="1" xmlns:add="${ADD}"><tablePart r:id="rIdT1"/></tableParts>`,
        })
      )
    );
    apply(declared, removals[0]);
    expect(listText(reload(declared.package))).toBe(`<tableParts xmlns:add="${ADD}" count="0"/>`);
    const bare = new WorkbookDocumentStore(open(fruitWorkbook()));
    apply(bare, removals[0]);
    expect(listText(reload(bare.package))).toBeUndefined();
  });
});

describe('a new id stays an xsd:unsignedInt and unique', () => {
  // `x:tableColumn/@id` (18.5.1.3) and `x:table/@id` (18.5.1.2) are `xsd:unsignedInt`: at most
  // 4294967295. When the largest id in use is that value, the smallest free id is taken.
  const withIds = (item: string, qty: string) =>
    fruitXml()
      .replace('<tableColumn id="1"', `<tableColumn id="${item}"`)
      .replace('<tableColumn id="5"', `<tableColumn id="${qty}"`);
  const columnIds = (pkg: XlsxPackage) => tablesOn(reload(pkg), 'S')[0]!.columns.map((c) => c.id);

  test('a new column after the largest id takes the smallest free id', () => {
    for (const [item, qty, added] of [
      ['1', '4294967295', 2],
      ['2', '4294967295', 1],
      ['1', ' +5 ', 6],
    ] as const) {
      const store = new WorkbookDocumentStore(open(fruitWorkbook({ table: withIds(item, qty) })));
      apply(store, { op: 'resizeTable', sheet: 'S', table: 'Fruit', ref: 'A1:C3' });
      expect(columnIds(store.package).at(-1)).toBe(added);
      const back = reload(store.package);
      expect(sheetTables(back, sheetPart(back, 'S')).problems).toEqual([]);
    }
  });

  test('a new table after the largest table id takes the smallest free id', () => {
    const store = new WorkbookDocumentStore(
      open(fruitWorkbook({ table: fruitXml().replace('id="3"', 'id="4294967295"') }))
    );
    apply(store, {
      op: 'createTable',
      sheet: 'Other',
      ref: 'A1:B2',
      name: 'Sales',
      hasHeaders: true,
    });
    expect(tablesOn(reload(store.package), 'Other').map((t) => t.id)).toEqual([1]);
  });
});

describe('a new table part of a worksheet at any folder depth', () => {
  // The worksheet relationship to the new table part (Part 2, 6.5.3.4) resolves from the folder
  // of the worksheet; the part takes the name `tables/tableN.xml` beside the worksheet folder.
  const moved = (part: string) => {
    const files = unzipSync(buildXlsx(fruitWorkbook()));
    const old = 'xl/worksheets/sheet3.xml';
    if (part !== old) {
      files[part] = files[old]!;
      delete files[old];
      const rels = 'xl/_rels/workbook.xml.rels';
      files[rels] = strToU8(
        strFromU8(files[rels]!).replace('Target="worksheets/sheet3.xml"', `Target="/${part}"`)
      );
      const types = '[Content_Types].xml';
      files[types] = strToU8(strFromU8(files[types]!).replace(`/${old}`, `/${part}`));
    }
    const read = readXlsx(zipSync(files));
    if (!read.ok) throw new Error(JSON.stringify(read.error));
    return read.pkg;
  };
  for (const [part, table, target] of [
    ['other.xml', '/tables/table1.xml', 'tables/table1.xml'],
    ['worksheets/sheet3.xml', '/tables/table1.xml', '../tables/table1.xml'],
    ['xl/worksheets/sheet3.xml', '/xl/tables/table2.xml', '../tables/table2.xml'],
    ['a/b/c/sheet3.xml', '/a/b/tables/table1.xml', '../tables/table1.xml'],
  ] as const)
    test(`/${part}`, () => {
      const pkg = moved(part);
      expect(sheetPart(pkg, 'Other')).toBe(`/${part}`);
      const store = new WorkbookDocumentStore(pkg);
      apply(store, {
        op: 'createTable',
        sheet: 'Other',
        ref: 'A1:B2',
        name: 'Notes',
        hasHeaders: true,
      });
      const rels = text(store.package, relsPartName(`/${part}`));
      expect(rels).toContain(`Target="${target}"`);
      for (const p of [store.package, reload(store.package)]) {
        const tables = sheetTables(p, `/${part}`);
        expect(tables.problems).toEqual([]);
        expect(tables.tables.map((t) => [t.displayName, t.partName])).toEqual([['Notes', table]]);
      }
      expect(store.undo().ok).toBe(true);
      expect(sheetTables(store.package, `/${part}`).tables).toEqual([]);
      expect(store.redo().ok).toBe(true);
      expect(sheetTables(reload(store.package), `/${part}`).tables.length).toBe(1);
    });

  test('relative targets', () => {
    expect(relativeTarget('/other.xml', '/tables/t.xml')).toBe('tables/t.xml');
    expect(relativeTarget('/xl/worksheets/s.xml', '/xl/tables/t.xml')).toBe('../tables/t.xml');
    expect(relativeTarget('/XL/worksheets/s.xml', '/xl/tables/t.xml')).toBe('../tables/t.xml');
    expect(relativeTarget('/a/b/c/s.xml', '/tables/t.xml')).toBe('../../../tables/t.xml');
    expect(relativeTarget('/a/s.xml', '/a/b/t.xml')).toBe('b/t.xml');
  });
});

describe('a relationship id with whitespace', () => {
  // `@Id` is an `xsd:ID` (Part 2, 6.5.3.4), so ` rId1 ` is the id `rId1`, which the worksheet
  // names with `r:id="rId1"`. A new relationship takes another id, and a removal finds it.
  const SHEET = 'xl/worksheets/sheet1.xml';
  const RELS = 'xl/worksheets/_rels/sheet1.xml.rels';
  const padded = (id: string) => {
    const files = unzipSync(buildXlsx(fruitWorkbook()));
    files[RELS] = strToU8(strFromU8(files[RELS]!).replace('Id="rIdT1"', `Id="${id}"`));
    files[SHEET] = strToU8(strFromU8(files[SHEET]!).replace('r:id="rIdT1"', 'r:id="rId1"'));
    const read = readXlsx(zipSync(files));
    if (!read.ok) throw new Error(JSON.stringify(read.error));
    return read.pkg;
  };
  const ids = (pkg: XlsxPackage) =>
    [...text(pkg, relsPartName(`/${SHEET}`)).matchAll(/ Id="([^"]*)"/g)].map((m) => m[1]);
  const names = (pkg: XlsxPackage) => {
    const tables = sheetTables(pkg, `/${SHEET}`);
    expect(tables.problems).toEqual([]);
    return tables.tables.map((t) => t.displayName);
  };
  for (const id of ['rId1', ' rId1 ', '\trId1\n', 'rId1 '])
    test(`a new table beside the id ${JSON.stringify(id)}`, () => {
      const pkg = padded(id);
      expect(names(pkg)).toEqual(['Fruit']);
      const store = new WorkbookDocumentStore(pkg);
      apply(store, {
        op: 'createTable',
        sheet: 'S',
        ref: 'C1:C3',
        name: 'Notes',
        hasHeaders: true,
      });
      // The written id keeps its text; whitespace in a value reads as a space (XML 1.0, 3.3.3).
      const written = id.replace(/[\t\n]/g, ' ');
      expect(ids(store.package)).toEqual([written, 'rId2']);
      for (const p of [store.package, reload(store.package)])
        expect(names(p)).toEqual(['Fruit', 'Notes']);
      expect(store.undo().ok).toBe(true);
      expect(names(reload(store.package))).toEqual(['Fruit']);
      expect(store.redo().ok).toBe(true);
      expect(names(reload(store.package))).toEqual(['Fruit', 'Notes']);
      // An edit of records on the sheet still passes the guard.
      apply(store, {
        op: 'setCellValue',
        sheet: 'S',
        ref: 'B2',
        value: { type: 'number', value: 4 },
      });
    });
  for (const op of ['deleteTable', 'convertTableToRange'] as const)
    test(`${op} removes the relationship with the id " rId1 "`, () => {
      const store = new WorkbookDocumentStore(padded(' rId1 '));
      apply(
        store,
        op === 'deleteTable'
          ? { op, sheet: 'S', table: 'Fruit', confirm: 'delete-values' }
          : { op, sheet: 'S', table: 'Fruit' }
      );
      expect(ids(store.package)).toEqual([]);
      for (const p of [store.package, reload(store.package)]) expect(names(p)).toEqual([]);
      expect(store.undo().ok).toBe(true);
      expect(ids(store.package)).toEqual([' rId1 ']);
      expect(names(reload(store.package))).toEqual(['Fruit']);
    });
});

describe('a removed table part has no other owner', () => {
  // The table part is the target of one relationship of its worksheet (12.3.21). A second
  // relationship to it, of the worksheet or of another part, would lose its target.
  const withRels = (sheet: number, rels: readonly (readonly [string, string, string])[]) => {
    const wb = fruitWorkbook();
    return {
      ...wb,
      sheets: wb.sheets.map((s, i) =>
        i === sheet ? { ...s, rels: [...(s.rels ?? []), ...rels] } : s
      ),
    };
  };
  test('a second relationship of the worksheet or of another part refuses the removal', () => {
    for (const [sheet, owner] of [
      [0, '/xl/worksheets/sheet1.xml'],
      [1, '/xl/worksheets/sheet2.xml'],
    ] as const) {
      const store = new WorkbookDocumentStore(
        open(withRels(sheet, [['rIdX9', 'urn:example:relation', '../tables/table1.xml']]))
      );
      for (const op of [
        { op: 'convertTableToRange', sheet: 'S', table: 'Fruit' },
        { op: 'deleteTable', sheet: 'S', table: 'Fruit', confirm: 'delete-values' },
      ] as const)
        expect(refused(store, 'table-unverified', op)).toBe(
          `${owner} relates to the table part too`
        );
    }
  });
});

describe('the worksheet keeps the child order of CT_Worksheet', () => {
  test('x:tableParts stays the last child before x:extLst', () => {
    const store = new WorkbookDocumentStore(open(fruitWorkbook({ tableParts: STAMPED })));
    apply(store, create);
    const root = reload(store.package).parts.get(sheetPart(store.package, 'S'));
    if (root?.kind !== 'xml') throw new Error('sheet');
    const names = elements(root.xml.root).map((e) => e.local);
    expect(names.at(-1)).toBe('tableParts');
    expect(child(root.xml.root, 'x:tableParts')).toBeDefined();
  });
});
