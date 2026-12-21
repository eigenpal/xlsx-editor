// Table lists and columns that depend on Markup Compatibility (change `workbook-table-editing`,
// task 2.1), with the checks of this build. `mc:AlternateContent` (ECMA-376 Part 3, 7.5) and
// `mc:ProcessContent` (7.3) can make the `x:tablePart` elements (`CT_TablePart`, Part 1,
// 18.3.1.94) of a worksheet, or the `x:tableColumn` elements (`CT_TableColumn`, 18.5.1.3) of a
// table, depend on the consumer. The table index reads only a plain list, so the guard
// (`table-edit/header-guard.ts`) places every table that a relationship of the sheet names and
// refuses conservatively. Records stay editable, and the list stays as the file wrote it.

import { beforeEach, describe, expect, test } from 'bun:test';
import { readXlsx, xmlPartOf, type XlsxPackage } from '../package/package.ts';
import { saveXlsx } from '../package-write/save.ts';
import { serializeXmlPart } from '../package-write/serialize.ts';
import { WorkbookDocumentStore, changedParts } from '../store/document-store.ts';
import type { OpRejection, WorkbookOp } from '../store/ops.ts';
import { tableGuardRejection } from '../table-edit/header-guard.ts';
import { tableListProblem } from '../table-edit/table-links.ts';
import { newTableXml } from '../table-edit/table-xml.ts';
import { tableEditWorkTestRecorder } from '../table-edit/table-edit-work.ts';
import { decodeXstring } from '../workbook/xstring.ts';
import {
  cellText,
  fruitWorkbook,
  fruitXml,
  open,
  sheetPart,
  TABLE_REL,
  tablesOn,
} from './table-edit-helpers.ts';

const work = tableEditWorkTestRecorder();
beforeEach(() => work.reset());

const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const ADD = 'urn:example:added';
/** The forms of a table list that depends on Markup Compatibility. */
const WRAPPED: Readonly<Record<string, string>> = {
  'x:tableParts in mc:Fallback': `<mc:AlternateContent xmlns:mc="${MC}" xmlns:fo="urn:example:opt"><mc:Choice Requires="fo"/><mc:Fallback><tableParts count="1"><tablePart r:id="rIdT1"/></tableParts></mc:Fallback></mc:AlternateContent>`,
  'x:tableParts in mc:Choice': `<mc:AlternateContent xmlns:mc="${MC}" xmlns:add="${ADD}"><mc:Choice Requires="add"><tableParts count="1"><tablePart r:id="rIdT1"/></tableParts></mc:Choice><mc:Fallback/></mc:AlternateContent>`,
  'x:tablePart in mc:AlternateContent': `<tableParts xmlns:mc="${MC}" xmlns:add="${ADD}" count="0"><mc:AlternateContent><mc:Choice Requires="add"><tablePart r:id="rIdT1"/></mc:Choice></mc:AlternateContent></tableParts>`,
  'x:tablePart beside mc:AlternateContent': `<tableParts xmlns:mc="${MC}" xmlns:add="${ADD}" count="1"><tablePart r:id="rIdT1"/><mc:AlternateContent><mc:Choice Requires="add"><add:x/></mc:Choice></mc:AlternateContent></tableParts>`,
  'x:tablePart in mc:ProcessContent': `<tableParts xmlns:mc="${MC}" xmlns:add="${ADD}" mc:Ignorable="add" mc:ProcessContent="add:wrap" count="0"><add:wrap><tablePart r:id="rIdT1"/></add:wrap></tableParts>`,
};

const text = (pkg: XlsxPackage, name: string) => {
  const part = pkg.parts.get(name);
  if (!part) return '';
  return part.kind === 'xml'
    ? String(serializeXmlPart(part.xml))
    : new TextDecoder().decode(part.bytes);
};
const sheetText = (pkg: XlsxPackage) => text(pkg, sheetPart(pkg, 'S'));
const reload = (pkg: XlsxPackage) => {
  const read = readXlsx(saveXlsx(pkg));
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  return read.pkg;
};
const set = (ref: string, value: string): WorkbookOp => ({
  op: 'setCellValue',
  sheet: 'S',
  ref,
  value: { type: 'string', value },
});

function refused(store: WorkbookDocumentStore, code: OpRejection['code'], ...ops: WorkbookOp[]) {
  const before = store.package;
  const r = store.transact(ops);
  expect(r.ok ? 'ok' : r.rejection.code).toBe(code);
  expect(store.package).toBe(before);
}
function applied(store: WorkbookDocumentStore, ...ops: WorkbookOp[]) {
  const r = store.transact(ops);
  expect(r.ok ? 'ok' : JSON.stringify(r.rejection)).toBe('ok');
}

/** The list text of a source: the wrapper or `x:tableParts`, as the sheet saves it. */
const listOf = (s: string) =>
  /<mc:AlternateContent[\s\S]*<\/mc:AlternateContent>|<tableParts[\s\S]*<\/tableParts>/.exec(
    s
  )?.[0];

// A worksheet relationship can still identify a table definition (ECMA-376 Part 1,
// 12.3.21) when x:tableParts (CT_TableParts, 18.3.1.95) omits the reference.
describe('a table relationship missing from the worksheet list', () => {
  for (const [kind, tableParts] of [
    ['missing', ''],
    ['empty', '<tableParts count="0"/>'],
  ] as const) {
    test(`${kind} list: the guard protects headers and the table range`, () => {
      const store = new WorkbookDocumentStore(open(fruitWorkbook({ tableParts })));
      refused(store, 'table-unverified', set('C2', 'z'), set('A1', 'Product'));
      refused(store, 'table-unverified', { op: 'clearValues', sheet: 'S', ref: 'A1:B3' });
      refused(store, 'table-overlap', { op: 'mergeCells', sheet: 'S', ref: 'A3:A4' });
      refused(store, 'table-unverified', {
        op: 'createTable',
        sheet: 'S',
        ref: 'A1:B3',
        name: 'NewFruit',
        hasHeaders: true,
      });
      expect(store.canUndo).toBe(false);
      const part = '/xl/tables/table1.xml';
      const rels = '/xl/worksheets/_rels/sheet1.xml.rels';
      const before = store.package;
      applied(store, set('A2', 'Plums'), { op: 'mergeCells', sheet: 'S', ref: 'D2:D3' });
      expect(store.undo().ok).toBe(true);
      expect(store.redo().ok).toBe(true);
      const back = reload(store.package);
      expect(cellText(back, 'S', 1, 0)).toBe('Plums');
      expect(text(back, part)).toBe(text(before, part));
      expect(text(back, rels)).toBe(text(before, rels));
      expect(tablesOn(back, 'S')).toHaveLength(0);
    });
  }

  for (const [name, id, target] of [
    ['a missing id', '', '../tables/table1.xml'],
    ['an unresolvable target', 'rIdBroken', '../../../tables/table1.xml'],
  ] as const) {
    test(`a second table link with ${name} leaves the range unknown`, () => {
      const wb = fruitWorkbook();
      const store = new WorkbookDocumentStore(
        open({
          ...wb,
          sheets: wb.sheets.map((s) =>
            s.name === 'S' ? { ...s, rels: [...s.rels!, [id, TABLE_REL, target] as const] } : s
          ),
        })
      );
      refused(store, 'table-unverified', set('C1', 'New heading'));
      refused(store, 'table-unverified', { op: 'mergeCells', sheet: 'S', ref: 'H1:H2' });
      expect(store.canUndo).toBe(false);
      applied(store, {
        op: 'setCellValue',
        sheet: 'Other',
        ref: 'A2',
        value: { type: 'number', value: 8 },
      });
    });
  }

  test('a listed table cannot expand over a second, unlisted table', () => {
    const wb = fruitWorkbook();
    const second = newTableXml(4, 'Notes', [0, 2, 1, 2], ['Note']);
    const pkg = open({
      ...wb,
      sheets: wb.sheets.map((s) =>
        s.name === 'S'
          ? { ...s, rels: [...s.rels!, ['rIdT2', TABLE_REL, '../tables/table2.xml'] as const] }
          : s
      ),
      extraParts: [
        ...wb.extraParts!,
        ['xl/tables/table2.xml', wb.extraParts![0]![1], new TextEncoder().encode(second)],
      ],
    });
    expect(tablesOn(pkg, 'S').map((t) => t.displayName)).toEqual(['Fruit']);
    const store = new WorkbookDocumentStore(pkg);
    refused(store, 'table-unverified', set('C1', 'New heading'));
    refused(store, 'table-unverified', {
      op: 'resizeTable',
      sheet: 'S',
      table: 'Fruit',
      ref: 'A1:C3',
    });
    applied(store, set('A2', 'Plums'), set('C2', 'New note'));
  });

  test('an ordinary edit reuses the list check until the list or relationships change', () => {
    const store = new WorkbookDocumentStore(open(fruitWorkbook()));
    applied(store, set('A2', 'Plums'));
    expect(work.snapshot().tableLinkChecks).toBe(1);
    applied(store, set('A3', 'Limes'));
    expect(work.snapshot().tableLinkChecks).toBe(1);
    applied(store, {
      op: 'createTable',
      sheet: 'S',
      name: 'Notes',
      ref: 'C1:C2',
      hasHeaders: true,
    });
    expect(work.snapshot().tableLinkChecks).toBe(2);
    refused(store, 'table-header', set('C1', 'Note heading'));
    expect(work.snapshot().tableLinkChecks).toBe(2);
  });

  test('a change to either the list or the relationship part requires a new check', () => {
    const book = open(fruitWorkbook());
    const sheet = xmlPartOf(book, sheetPart(book, 'S'))!;
    const missing = open(fruitWorkbook({ tableParts: '' }));
    const noList = xmlPartOf(missing, sheetPart(missing, 'S'))!;
    const other = fruitWorkbook();
    const revised = open({
      ...other,
      sheets: other.sheets.map((s) =>
        s.name === 'S' ? { ...s, rels: [['rIdT2', TABLE_REL, '../tables/table1.xml']] } : s
      ),
    });
    expect(tableListProblem(book, sheet)).toBeUndefined();
    expect(tableListProblem(book, noList)).toBeDefined();
    expect(tableListProblem(revised, sheet)).toBeDefined();
    expect(tableListProblem(book, sheet)).toBeUndefined();
    expect(work.snapshot().tableLinkChecks).toBe(3);
  });
});

describe('a worksheet whose table list depends on Markup Compatibility', () => {
  for (const [kind, tableParts] of Object.entries(WRAPPED))
    test(`${kind}: records stay editable, and the list stays`, () => {
      const store = new WorkbookDocumentStore(open(fruitWorkbook({ tableParts })));
      const list = listOf(sheetText(store.package));
      expect(list).toBeDefined();
      applied(store, set('A2', 'Plums'), set('C2', 'y'));
      expect([work.snapshot().guardWrapped, work.snapshot().guardTables]).toEqual([1, 1]);
      // A format change of a header cell keeps its value.
      applied(store, { op: 'applyFormat', sheet: 'S', ref: 'A1:B1', patch: { bold: true } });
      applied(store, { op: 'mergeCells', sheet: 'S', ref: 'D2:D3' });
      for (const pkg of [store.package, reload(store.package)])
        expect(listOf(sheetText(pkg))).toBe(list);
      expect(cellText(reload(store.package), 'S', 1, 0)).toBe('Plums');
    });

  for (const [kind, tableParts] of Object.entries(WRAPPED))
    test(`${kind}: header, merge, structure and table edits are refused`, () => {
      const store = new WorkbookDocumentStore(open(fruitWorkbook({ tableParts })));
      refused(store, 'table-unverified', set('B1', 'Count'));
      refused(store, 'table-unverified', set('B1', 'Qty'));
      refused(store, 'table-unverified', { op: 'clearValues', sheet: 'S', ref: 'A1:B3' });
      refused(store, 'table-overlap', { op: 'mergeCells', sheet: 'S', ref: 'A3:A4' });
      refused(store, 'structure-blocked', { op: 'insertRows', sheet: 'S', start: 2, count: 1 });
      refused(store, 'structure-blocked', { op: 'deleteColumns', sheet: 'S', start: 1, count: 1 });
      refused(store, 'table-unverified', {
        op: 'createTable',
        sheet: 'S',
        ref: 'C1:C2',
        name: 'Notes',
        hasHeaders: true,
      });
      for (const op of [
        { op: 'renameTable', sheet: 'S', table: 'Fruit', name: 'Produce' },
        { op: 'convertTableToRange', sheet: 'S', table: 'Fruit' },
        { op: 'deleteTable', sheet: 'S', table: 'Fruit', confirm: 'delete-values' },
      ] as const) {
        const r = store.transact([op]);
        expect(r.ok ? 'ok' : r.rejection.code).toMatch(/^table-(unknown|unverified)$/);
      }
      expect(store.canUndo).toBe(false);
    });

  test('an edit that loses or changes the list, the relationships or a table is refused', () => {
    // No store op does this today: the guard refuses any later edit path that would.
    const before = open(fruitWorkbook({ tableParts: WRAPPED['x:tableParts in mc:Fallback'] }));
    const name = sheetPart(before, 'S');
    const sheet = before.parts.get(name)!;
    if (sheet.kind !== 'xml') throw new Error('sheet');
    const lost: XlsxPackage = {
      parts: new Map(before.parts).set(name, {
        ...sheet,
        xml: {
          ...sheet.xml,
          root: {
            ...sheet.xml.root,
            children: sheet.xml.root.children.filter(
              (c) => c.type !== 'element' || c.local !== 'AlternateContent'
            ),
          },
        },
      }),
    };
    expect(tableGuardRejection(before, lost, [name])?.detail).toContain('the edit changes it');
    const rels = '/xl/worksheets/_rels/sheet1.xml.rels';
    const relsChanged: XlsxPackage = {
      parts: new Map(before.parts)
        .set(name, { ...sheet, xml: { ...sheet.xml, root: { ...sheet.xml.root } } })
        .set(rels, { ...before.parts.get(rels)! }),
    };
    expect(tableGuardRejection(before, relsChanged, [name])?.detail).toContain('relationships');
    const tableChanged: XlsxPackage = {
      parts: new Map(before.parts)
        .set(name, { ...sheet, xml: { ...sheet.xml, root: { ...sheet.xml.root } } })
        .set('/xl/tables/table1.xml', { ...before.parts.get('/xl/tables/table1.xml')! }),
    };
    expect(tableGuardRejection(before, tableChanged, [name])?.detail).toContain(
      'missing or changed'
    );
  });

  test('a new table elsewhere takes an id that no table of the workbook has', () => {
    // The wrapped table has id 1. The table index does not read it, so only the package scan
    // of the table parts finds its id.
    const store = new WorkbookDocumentStore(
      open(
        fruitWorkbook({
          tableParts: WRAPPED['x:tableParts in mc:Fallback'],
          table: fruitXml().replace('id="3"', 'id="1"'),
        })
      )
    );
    applied(store, {
      op: 'createTable',
      sheet: 'Other',
      ref: 'A1:B2',
      name: 'Sales',
      hasHeaders: true,
    });
    expect(tablesOn(reload(store.package), 'Other').map((t) => t.id)).toEqual([2]);
    // A name that the wrapped table has is taken.
    refused(store, 'table-name-taken', {
      op: 'createTable',
      sheet: 'Plain',
      ref: 'A1:A2',
      name: 'fruit',
      hasHeaders: true,
    });
  });
});

describe('a table whose columns depend on Markup Compatibility', () => {
  const AC =
    '<mc:AlternateContent><mc:Choice Requires="add"><tableColumn id="9" name="Hidden"/></mc:Choice></mc:AlternateContent>';
  const table = fruitXml(` xmlns:mc="${MC}" xmlns:add="${ADD}"`).replace(
    '</tableColumns>',
    `${AC}</tableColumns>`
  );

  test('a change of a header value is refused; records and formats pass', () => {
    const store = new WorkbookDocumentStore(open(fruitWorkbook({ table })));
    refused(store, 'table-unverified', set('A1', 'Item'));
    refused(store, 'table-unverified', { op: 'clearValues', sheet: 'S', ref: 'B1' });
    applied(store, set('A2', 'Plums'), {
      op: 'applyFormat',
      sheet: 'S',
      ref: 'A1:B1',
      patch: { bold: true },
    });
    expect(text(reload(store.package), '/xl/tables/table1.xml')).toContain(AC);
  });
});

describe('the guard reads the header cells that exist (wrapped list or columns)', () => {
  // A table `A1:<last>2` of `n` columns, with only `A1`, `Z1` and `A2` on the sheet. The guard
  // compares each column that holds a cell in the header row before or after the edit
  // (`guardHeaderCells`), never each column of the range.
  const sparse = (n: number, columns = false) => {
    const last = String.fromCharCode(64 + n);
    const cols = Array.from({ length: n }, (_, i) => `<tableColumn id="${i + 1}" name="X${i}"/>`);
    const extra = columns ? ` xmlns:mc="${MC}" xmlns:add="${ADD}"` : '';
    const ac = columns
      ? '<mc:AlternateContent><mc:Choice Requires="add"><tableColumn id="99" name="Hidden"/></mc:Choice></mc:AlternateContent>'
      : '';
    const table = fruitXml(extra, `A1:${last}2`).replace(
      /<tableColumns.*?<\/tableColumns>/,
      `<tableColumns count="${n}">${cols.join('')}${ac}</tableColumns>`
    );
    const wb = fruitWorkbook({
      table,
      ...(columns ? {} : { tableParts: WRAPPED['x:tableParts in mc:Fallback'] }),
    });
    const sheet = wb.sheets[0]!;
    const rows =
      '<row r="1"><c r="A1" t="inlineStr"><is><t>X0</t></is></c><c r="Z1"><v>1</v></c></row>' +
      '<row r="2"><c r="A2"><v>5</v></c></row>';
    return open({ ...wb, sheets: [{ ...sheet, rows }, ...wb.sheets.slice(1)] });
  };
  const number = (ref: string): WorkbookOp => ({
    op: 'setCellValue',
    sheet: 'S',
    ref,
    value: { type: 'number', value: 22 },
  });

  for (const columns of [false, true])
    for (const n of [4, 8, 16])
      test(`${columns ? 'wrapped columns' : 'a wrapped list'}, ${n} columns`, () => {
        const store = new WorkbookDocumentStore(sparse(n, columns));
        const counts = () => {
          const w = work.snapshot();
          work.reset();
          return [w.guardHeaderCells, w.guardTables];
        };
        // A header row edit outside the table: `A1` only, in both revisions.
        applied(store, number('Z1'));
        expect(counts()).toEqual([1, 1]);
        // A record edit leaves the header row as it was.
        applied(store, number('Z2'));
        expect(counts()).toEqual([0, 1]);
        // A new cell in the header row: `A1`, then `B1`, which is new, and the edit refuses.
        refused(store, 'table-unverified', number('B1'));
        expect(counts()).toEqual([2, 1]);
      });
});

describe('header text and counts after a table op', () => {
  test('a column name with escapes, a tab and a line feed is the header text after reload', () => {
    const name = 'A_x0041_\tB\nC';
    const store = new WorkbookDocumentStore(open(fruitWorkbook()));
    applied(store, { op: 'renameTableColumn', sheet: 'S', table: 'Fruit', column: 5, name });
    const back = reload(store.package);
    const column = tablesOn(back, 'S')[0]!.columns[1]!;
    expect([column.name, cellText(back, 'S', 0, 1)]).toEqual([name, name]);
    expect(text(back, '/xl/tables/table1.xml')).toContain('name="A_x005F_x0041_');
    // The header check of this build finds the name in place: writing the same text passes,
    // and other text is refused.
    const again = new WorkbookDocumentStore(back);
    applied(again, set('B1', name));
    refused(again, 'table-header', set('B1', 'A_x0041_'));
    expect(decodeXstring('A_x005F_x0041_')).toBe('A_x0041_');
  });

  test('a new table takes the decoded header text as the column name', () => {
    const store = new WorkbookDocumentStore(open(fruitWorkbook()));
    applied(store, set('C1', 'N_x0041_'));
    applied(store, {
      op: 'createTable',
      sheet: 'S',
      ref: 'C1:C2',
      name: 'Notes',
      hasHeaders: true,
    });
    const back = reload(store.package);
    expect(tablesOn(back, 'S')[1]!.columns.map((c) => c.name)).toEqual(['N_x0041_']);
    expect(text(back, '/xl/tables/table2.xml')).toContain(
      '<tableColumn id="1" name="N_x005F_x0041_"/>'
    );
  });

  test('@count is the number of items, also where the file wrote none', () => {
    const store = new WorkbookDocumentStore(
      open(fruitWorkbook({ table: fruitXml().replace(' count="2"', '') }))
    );
    applied(store, { op: 'resizeTable', sheet: 'S', table: 'Fruit', ref: 'A1:C3' });
    expect(text(store.package, '/xl/tables/table1.xml')).toContain('<tableColumns count="3">');
    applied(store, set('E1', 'Extra'));
    applied(store, {
      op: 'createTable',
      sheet: 'S',
      ref: 'E1:E2',
      name: 'Extra',
      hasHeaders: true,
    });
    expect(sheetText(store.package)).toMatch(
      /<tableParts count="2"><tablePart r:id="rIdT1"\/><tablePart/
    );
  });

  test('each op changes only its own parts', () => {
    const SHEET = '/xl/worksheets/sheet1.xml';
    const TABLE = '/xl/tables/table1.xml';
    const TYPES = '/[Content_Types].xml';
    const BOOK = '/xl/workbook.xml'; // `x:calcPr/@fullCalcOnLoad` (design D3)
    const RELS = '/xl/worksheets/_rels/sheet1.xml.rels';
    const cases: [WorkbookOp, string[]][] = [
      [{ op: 'resizeTable', sheet: 'S', table: 'Fruit', ref: 'A1:C3' }, [TABLE, BOOK]],
      [{ op: 'appendTableRows', sheet: 'S', table: 'Fruit', count: 1 }, [TABLE, BOOK]],
      [{ op: 'renameTable', sheet: 'S', table: 'Fruit', name: 'Produce' }, [TABLE, BOOK]],
      // The header cell takes a shared string; this workbook has no shared string table yet.
      [
        { op: 'renameTableColumn', sheet: 'S', table: 'Fruit', column: 5, name: 'Count' },
        [TABLE, BOOK, SHEET, TYPES, '/xl/_rels/workbook.xml.rels', '/xl/sharedStrings.xml'],
      ],
      [
        { op: 'convertTableToRange', sheet: 'S', table: 'Fruit' },
        [TABLE, BOOK, SHEET, TYPES, RELS],
      ],
      [
        { op: 'deleteTable', sheet: 'S', table: 'Fruit', confirm: 'delete-values' },
        [TABLE, BOOK, SHEET, TYPES, RELS],
      ],
      [
        { op: 'createTable', sheet: 'Other', ref: 'A1:B2', name: 'Sales', hasHeaders: true },
        [
          TYPES,
          BOOK,
          '/xl/worksheets/sheet3.xml',
          '/xl/tables/table2.xml',
          '/xl/worksheets/_rels/sheet3.xml.rels',
        ],
      ],
    ];
    for (const [op, parts] of cases) {
      const store = new WorkbookDocumentStore(open(fruitWorkbook()));
      const before = store.package;
      applied(store, op);
      expect(changedParts(before, store.package).sort()).toEqual(parts.sort());
    }
  });
});
