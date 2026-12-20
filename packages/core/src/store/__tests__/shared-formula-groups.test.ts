// Shared formula groups by the number of `@si`, and formula text with Markup Compatibility
// content, on each path that reads a group: the unshare of a table delete and of a value edit,
// the formula bar text, a structural edit, and the table reference check.
//
// ECMA-376 Part 1, 18.3.1.40 (`x:f`, `CT_CellFormula`): `@si` is a W3C XML Schema `unsignedInt`
// (whitespace `collapse`), so `0`, `00`, `+0`, `-0` and ` 0 ` name group 0, and "the master
// formula shall override" the text of a child. `ST_Formula` (18.18.35) is text only, so an
// element in an `x:f` is Markup Compatibility content (Part 3: an ignorable element, 7.2, that
// `mc:ProcessContent`, 7.3, unwraps, 9.2; `mc:AlternateContent`, 7.5 to 7.7, 9.3). Each edit
// either writes every member of a group as the master gives it, or refuses before any write.
//
// The fixture: table `Fruit` is `S!A1:B3` (18.5.1.2); `B2` is the master of the group `B2:B4`
// with text `E2`, `B3` and `B4` are children, and `E2:E4` hold 3, 5 and 8.

import { describe, expect, test } from 'bun:test';
import { strFromU8, strToU8, unzipSync } from 'fflate';
import {
  buildXlsx,
  c,
  row,
  type FixtureWorkbook,
} from '../../../../../scripts/fixtures/builder.ts';
import { TABLE_CONTENT_TYPE } from '../../../../../scripts/fixtures/table-cases.ts';
import {
  canonicalPackageFingerprint,
  readXlsx,
  xmlPartOf,
  type XlsxPackage,
} from '../package/package.ts';
import { saveXlsx } from '../package-write/save.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import type { WorkbookOp } from '../store/ops.ts';
import { clearRangeBlocker } from '../store/clear-range.ts';
import { sharedFormulaText } from '../store/shared-formulas.ts';
import { cellKey, sheetIndex } from '../workbook/sheet-index.ts';
import { sharedIndexKey } from '../workbook/shared-index.ts';
import { fruitWorkbook, fruitXml, sheetPart, TABLE_REL } from './table-edit-helpers.ts';

const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const wrap = (body: string, prefix = 'mc') =>
  `<add:wrapper xmlns:add="urn:example:added" xmlns:${prefix}="${MC}" ${prefix}:Ignorable="add" ${prefix}:ProcessContent="add:wrapper">${body}</add:wrapper>`;
const alt = (choice: string, fallback: string) =>
  `<mc:AlternateContent xmlns:mc="${MC}" xmlns:foo="urn:example:opt"><mc:Choice Requires="foo">${choice}</mc:Choice><mc:Fallback>${fallback}</mc:Fallback></mc:AlternateContent>`;
const beside = (body: string) =>
  `<mc:AlternateContent xmlns:mc="${MC}" xmlns:add="urn:example:added" mc:Ignorable="add" mc:ProcessContent="add:wrapper"><add:wrapper>${body}</add:wrapper><mc:Choice Requires="add"/><mc:Fallback/></mc:AlternateContent>`;
const NOTE = `<add:note xmlns:add="urn:example:added" xmlns:mc="${MC}" mc:Ignorable="add">kept</add:note>`;
const plain = (s: string) => s;

const remove: WorkbookOp = {
  op: 'deleteTable',
  sheet: 'S',
  table: 'Fruit',
  confirm: 'delete-values',
};

function open(bytes: Uint8Array): XlsxPackage {
  const read = readXlsx(bytes);
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  return read.pkg;
}

interface Group {
  /** `@si` of the master `B2`, of the child `B3`, and of the child `B4`. */
  readonly master?: string;
  readonly b3?: string;
  readonly b4?: string;
  /** The text of the master `x:f`, and what holds the `x:f` of `B4`. */
  readonly text?: string;
  readonly b4Wrap?: (s: string) => string;
  /** The content of the `x:f` of `B4`, and more cells of row 4. */
  readonly b4Text?: string;
  readonly row4?: string;
}

function group(g: Group = {}): XlsxPackage {
  const wb = fruitWorkbook();
  const sheet = wb.sheets[0]!;
  const si = (v: string | undefined) => (v === undefined ? '' : ` si="${v}"`);
  // An absent member of `g` is `0`; one given as undefined has no `@si`.
  const of = (k: 'master' | 'b3' | 'b4') => (k in g ? g[k] : '0');
  const b4 = (g.b4Wrap ?? plain)(`<f t="shared"${si(of('b4'))}>${g.b4Text ?? ''}</f>`);
  const rows =
    sheet.rows
      .replace(
        /<c r="B2".*?<\/c>/,
        `<c r="B2"><f t="shared"${si(of('master'))} ref="B2:B4">${g.text ?? 'E2'}</f><v>3</v></c>`
      )
      .replace(/<c r="B3".*?<\/c>/, `<c r="B3"><f t="shared"${si(of('b3'))}/><v>5</v></c>`)
      .replace(/(<row r="2".*?)<\/row>/, '$1<c r="E2"><v>3</v></c></row>')
      .replace(/(<row r="3".*?)<\/row>/, '$1<c r="E3"><v>5</v></c></row>') +
    `<row r="4"><c r="B4">${b4}<v>8</v></c><c r="E4"><v>8</v></c>${g.row4 ?? ''}</row>`;
  return open(buildXlsx({ ...wb, sheets: [{ ...sheet, rows }, ...wb.sheets.slice(1)] }));
}

function outcome(pkg: XlsxPackage, op: WorkbookOp): string {
  const store = new WorkbookDocumentStore(pkg);
  const before = canonicalPackageFingerprint(store.package);
  const r = store.transact([op]);
  if (r.ok) return 'ok';
  expect(canonicalPackageFingerprint(store.package)).toBe(before);
  return `${r.rejection.code} ${r.rejection.subject}`;
}

const sheetXml = (pkg: XlsxPackage) =>
  strFromU8(unzipSync(saveXlsx(pkg))['xl/worksheets/sheet1.xml']!);
const cellXml = (pkg: XlsxPackage, ref: string) =>
  sheetXml(pkg).match(new RegExp(`<c r="${ref}"[^>]*>.*?</c>`))?.[0];

/** The store after `op`, which must apply; its package after save and reopen. */
function applied(pkg: XlsxPackage, op: WorkbookOp) {
  const store = new WorkbookDocumentStore(pkg);
  const r = store.transact([op]);
  if (!r.ok) throw new Error(JSON.stringify(r.rejection));
  return { store, reopened: open(saveXlsx(store.package)) };
}

describe('the group index is a number (18.3.1.40, unsignedInt)', () => {
  test('the lexical forms of one number name one group, and other text names none', () => {
    for (const raw of ['0', '00', '+0', '-0', ' 0 ', '\t000\n'])
      expect(sharedIndexKey(raw), raw).toBe('0');
    expect(sharedIndexKey('+0042')).toBe('42');
    expect(sharedIndexKey('4294967295')).toBe('4294967295');
    for (const raw of ['', ' ', 'x', '-1', '1.0', '0x1', '4294967296', '1 2', '++1', '١'])
      expect(sharedIndexKey(raw), raw).toBeUndefined();
  });

  const forms: readonly (readonly [string, Group])[] = [
    ['the same text', {}],
    ['a padded child', { b4: '00' }],
    ['a padded master', { master: '00' }],
    ['a signed master', { master: '+0' }],
    ['a negative zero child', { b4: '-0' }],
    ['a master with spaces', { master: ' 0 ' }],
    ['every member in another form', { master: '000', b3: '+00', b4: ' 0' }],
  ];
  for (const [name, g] of forms)
    test(`a table delete unshares the child outside the table: ${name}`, () => {
      const pkg = group(g);
      const { store, reopened } = applied(pkg, remove);
      expect(cellXml(reopened, 'B4')).toBe('<c r="B4"><f>E4</f><v>8</v></c>');
      expect(store.undo().ok).toBe(true);
      expect(sheetXml(store.package)).toBe(sheetXml(pkg));
      expect(store.redo().ok).toBe(true);
      expect(cellXml(open(saveXlsx(store.package)), 'B4')).toBe('<c r="B4"><f>E4</f><v>8</v></c>');
    });

  test('the formula bar of a padded child shows the text of its master', () => {
    const pkg = group({ master: '+0', b4: '00' });
    const part = xmlPartOf(pkg, sheetPart(pkg, 'S'))!;
    const b4 = sheetIndex(part).cells.get(cellKey(3, 1))!;
    expect(sharedFormulaText(part, b4)).toBe('E4');
  });

  test('a value edit of a padded master unshares its children', () => {
    const set: WorkbookOp = {
      op: 'setCellValue',
      sheet: 'S',
      ref: 'B2',
      value: { type: 'number', value: 1 },
    };
    const { reopened } = applied(group({ master: '00', b3: '+0' }), set);
    expect(cellXml(reopened, 'B3')).toBe('<c r="B3"><f>E3</f><v>5</v></c>');
    expect(cellXml(reopened, 'B4')).toBe('<c r="B4"><f>E4</f><v>8</v></c>');
  });

  test('a group in doubt refuses, and no cell changes', () => {
    // A master `@si` that is not a number: its children are not known.
    expect(outcome(group({ master: 'x', b3: 'x', b4: 'x' }), remove)).toBe(
      'shared-formula S!B2:B4'
    );
    // A shared formula anywhere on the sheet with an `@si` that is not a number.
    for (const bad of ['x', '-1', '4294967296'])
      expect(
        outcome(group({ row4: `<c r="G4"><f t="shared" si="${bad}"/><v>1</v></c>` }), remove),
        bad
      ).toMatch(/^shared-formula /);
    // Two masters of one group, in two forms of its number.
    expect(
      outcome(
        group({ row4: '<c r="G4"><f t="shared" si="00" ref="G4:G5">E4</f><v>8</v></c>' }),
        remove
      )
    ).toMatch(/^shared-formula /);
  });

  test('controls: a master with no @si has no children, and another group stays as it is', () => {
    const lone = group({ master: undefined, b3: '7', b4: '7' });
    expect(outcome(lone, remove)).toBe('ok');
    const other = group({ row4: '<c r="G4"><f t="shared" si="1" ref="G4">E4</f><v>8</v></c>' });
    const { reopened } = applied(other, remove);
    expect(cellXml(reopened, 'G4')).toBe(
      '<c r="G4"><f t="shared" si="1" ref="G4">E4</f><v>8</v></c>'
    );
  });
});

describe('the table reference check reads a group by its number', () => {
  test('a padded child on a row that the resize removes takes the text of its master', () => {
    // `D2` is a master with a row item of `Fruit`, whose `@ref` is its own cell, so only the
    // child decides. `D3`, a child with `@si="00"` outside that range (implementation defined
    // in 18.3.1.40, read as a member here), is on row 3, which the resize removes.
    const wb = fruitWorkbook();
    const sheet = wb.sheets[0]!;
    const rows = sheet.rows
      .replace(
        /(<row r="2".*?)<\/row>/,
        '$1<c r="D2"><f t="shared" si="0" ref="D2">Fruit[@Qty]</f><v>3</v></c></row>'
      )
      .replace(/(<row r="3".*?)<\/row>/, '$1<c r="D3"><f t="shared" si="00"/><v>5</v></c></row>');
    const pkg = open(buildXlsx({ ...wb, sheets: [{ ...sheet, rows }, ...wb.sheets.slice(1)] }));
    const store = new WorkbookDocumentStore(pkg);
    const r = store.transact([{ op: 'resizeTable', sheet: 'S', table: 'Fruit', ref: 'A1:B2' }]);
    expect(r.ok ? 'ok' : r.rejection.detail).toContain('the resize adds or removes the row');
  });
});

describe('Markup Compatibility content in a shared group (Part 3, 9.2, 9.3)', () => {
  const masterTexts: readonly (readonly [string, string])[] = [
    ['a branch inside the text', `E${alt('2', '2')}`],
    ['the whole text in a branch', alt('E2', 'E2')],
    ['the text in a processed wrapper', wrap('E2')],
    ['a note beside the text', `E2${NOTE}`],
  ];
  for (const [name, text] of masterTexts) {
    test(`a master whose x:f holds an element refuses: ${name}`, () => {
      const pkg = group({ text });
      expect(outcome(pkg, remove)).toBe('shared-formula S!B2:B4');
      const set: WorkbookOp = {
        op: 'setCellValue',
        sheet: 'S',
        ref: 'B2',
        value: { type: 'number', value: 1 },
      };
      expect(outcome(pkg, set)).toBe('shared-formula S!B2:B4');
      // The formula bar shows no joined text of the branches for a child.
      const part = xmlPartOf(pkg, sheetPart(pkg, 'S'))!;
      expect(sharedFormulaText(part, sheetIndex(part).cells.get(cellKey(3, 1))!)).toBeUndefined();
    });
  }

  test('a child whose x:f holds an element refuses, as its rewrite would drop it', () => {
    expect(outcome(group({ b4Text: NOTE }), remove)).toBe('shared-formula S!B2:B4');
  });

  const ancestors: readonly (readonly [string, (s: string) => string])[] = [
    ['a processed wrapper', (s) => wrap(s)],
    ['a processed wrapper with an alias prefix', (s) => wrap(s, 'q')],
    ['a processed wrapper in a processed wrapper', (s) => wrap(wrap(s))],
    ['a Choice', (s) => alt(s, '')],
    ['a Fallback', (s) => alt('', s)],
    ['a processed wrapper in a Choice', (s) => alt(wrap(s), '')],
    ['an alternate in a processed wrapper', (s) => wrap(alt(s, s))],
    ['an ignorable child beside the branches', beside],
  ];
  for (const [name, w] of ancestors)
    for (const b4 of ['0', '00', '+0'])
      test(`a wrapped child of the group refuses: ${name}, @si="${b4}"`, () => {
        expect(outcome(group({ b4, b4Wrap: w }), remove)).toBe('shared-formula S!B2:B4');
      });

  test('a wrapped child with an @si that is not a number refuses', () => {
    expect(outcome(group({ b4: 'x', b4Wrap: (s) => wrap(s) }), remove)).toMatch(/^shared-formula /);
  });

  test('controls: a wrapped child of another group, and a wrapped note, stay whole', () => {
    const other = applied(group({ b4: '1', b4Wrap: (s) => wrap(s) }), remove).reopened;
    expect(cellXml(other, 'B4')).toBe(`<c r="B4">${wrap('<f t="shared" si="1"/>')}<v>8</v></c>`);
  });
});

describe('a structural edit of a shared group and of held formula text', () => {
  const del = (start: number): WorkbookOp => ({
    op: 'deleteRows',
    sheet: 'Other',
    start,
    count: 1,
  });
  /** Sheet `Other` with `rows`, and no table. */
  function other(rows: string): XlsxPackage {
    const wb: FixtureWorkbook = {
      sheets: [
        { name: 'Other', rows },
        { name: 'Two', rows: '' },
      ],
    };
    return open(buildXlsx(wb));
  }
  const otherXml = (pkg: XlsxPackage) =>
    strFromU8(unzipSync(saveXlsx(pkg))['xl/worksheets/sheet1.xml']!);
  const SHARED =
    '<row r="1"><c r="A1"><v>1</v></c></row>' +
    '<row r="2"><c r="A2"><v>2</v></c><c r="B2"><f t="shared" si="0" ref="B2:B3">A2</f><v>2</v></c></row>' +
    '<row r="3"><c r="A3"><v>3</v></c><c r="B3"><f t="shared" si="00"/><v>3</v></c></row>';

  test('deleting the row of the master writes its padded child as its own formula', () => {
    // `start` is the 1-based row: row 2 holds the master, and the child in row 3 moves to row 2.
    const store = new WorkbookDocumentStore(other(SHARED));
    const r = store.transact([del(2)]);
    if (!r.ok) throw new Error(JSON.stringify(r.rejection));
    expect(otherXml(store.package)).toContain('<c r="B2"><f>A2</f><v>3</v></c>');
  });

  test('a master whose x:f holds an element refuses the edit', () => {
    const held = SHARED.replace('ref="B2:B3">A2</f>', `ref="B2:B3">A${alt('2', '2')}</f>`);
    const store = new WorkbookDocumentStore(other(held));
    const r = store.transact([del(1)]);
    expect(r.ok ? 'ok' : r.rejection.detail).toContain('inside markup compatibility content');
  });

  test('an @si that is not a number refuses the edit', () => {
    const bad = SHARED.replace('si="00"', 'si="x"');
    const store = new WorkbookDocumentStore(other(bad));
    expect(store.transact([del(2)]).ok).toBe(false);
  });

  test('held formula text: an edit that moves any reading refuses, one that moves none keeps it', () => {
    const held = (text: string) =>
      other(
        `<row r="1"><c r="A1"><v>1</v></c></row><row r="2"><c r="A2"><v>2</v></c></row><row r="5"><c r="C5"><f>${text}</f><v>1</v></c></row>`
      );
    for (const text of [`SUM(${wrap('A2')})`, `SUM(A${alt('2', '1')})`, alt('A2', 'Two!A1')]) {
      const store = new WorkbookDocumentStore(held(text));
      expect(store.transact([del(1)]).ok, text).toBe(false);
    }
    const kept = `SUM(${wrap('Two!A1')})`;
    const store = new WorkbookDocumentStore(held(kept));
    expect(store.transact([del(1)]).ok).toBe(true);
    expect(otherXml(store.package)).toContain(`<f>${kept}</f>`);
  });
});

describe('the table formulas of another table (18.5.1.1, 18.5.1.6)', () => {
  const shrink: WorkbookOp = { op: 'resizeTable', sheet: 'S', table: 'Fruit', ref: 'A1:B2' };
  const rename: WorkbookOp = {
    op: 'renameTableColumn',
    sheet: 'S',
    table: 'Fruit',
    column: 5,
    name: 'Count',
  };
  /** Table `Log` at `Plain!A1:A3`, with a calculated column formula, or a totals row formula. */
  function log(f: string, totals = false): XlsxPackage {
    const wb = fruitWorkbook();
    const plainSheet = wb.sheets[1]!;
    const element = totals ? 'totalsRowFormula' : 'calculatedColumnFormula';
    const xml =
      `<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="7" name="Log" displayName="Log" ref="A1:A${totals ? 4 : 3}"${totals ? ' totalsRowCount="1"' : ''}>` +
      `<tableColumns count="1"><tableColumn id="1" name="CopyQty"${totals ? ' totalsRowFunction="custom"' : ''}><${element}>${f}</${element}></tableColumn></tableColumns></table>`;
    const rows =
      '<row r="1"><c r="A1" t="inlineStr"><is><t>CopyQty</t></is></c></row><row r="2"><c r="A2"><v>3</v></c></row><row r="3"><c r="A3"><v>5</v></c></row>' +
      (totals ? '<row r="4"><c r="A4"><v>8</v></c></row>' : '');
    return open(
      buildXlsx({
        ...wb,
        sheets: [
          wb.sheets[0]!,
          {
            ...plainSheet,
            rows,
            afterPageSetup: '<tableParts count="1"><tablePart r:id="rIdL1"/></tableParts>',
            rels: [['rIdL1', TABLE_REL, '../tables/table9.xml']],
          },
          wb.sheets[2]!,
        ],
        extraParts: [...wb.extraParts!, ['xl/tables/table9.xml', TABLE_CONTENT_TYPE, strToU8(xml)]],
      })
    );
  }

  test('a row item of a calculated column on a row that the resize removes refuses', () => {
    expect(outcome(log('Fruit[@Qty]'), shrink)).toBe('table-reference table Log column CopyQty');
    expect(outcome(log('Fruit[[#This Row],[Qty]]'), shrink)).toMatch(/^table-reference table Log/);
  });

  test('a row item in a table part that no sheet lists counts as moved', () => {
    const orphan = (f: string) => {
      const wb = fruitWorkbook();
      const xml =
        '<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="8" name="Lost" displayName="Lost" ref="A1:A3">' +
        `<tableColumns count="1"><tableColumn id="1" name="Q"><calculatedColumnFormula>${f}</calculatedColumnFormula></tableColumn></tableColumns></table>`;
      return open(
        buildXlsx({
          ...wb,
          extraParts: [
            ...wb.extraParts!,
            ['xl/tables/table8.xml', TABLE_CONTENT_TYPE, strToU8(xml)],
          ],
        })
      );
    };
    expect(outcome(orphan('Fruit[@Qty]'), shrink)).toBe(
      'table-reference table part /xl/tables/table8.xml'
    );
    expect(outcome(orphan('SUM(Fruit[Qty])'), shrink)).toBe('ok');
  });

  test('controls: no row item, an absolute reference, or a totals row that stays', () => {
    expect(outcome(log('SUM(Fruit[Qty])'), shrink)).toBe('ok');
    expect(outcome(log('S!$B$3'), shrink)).toBe('ok');
    // The totals row of `Log` is row 4, which the rows of `Fruit` never held.
    expect(outcome(log('Fruit[@Qty]', true), shrink)).toBe('ok');
  });

  const fragments: readonly (readonly [string, (s: string) => string])[] = [
    ['a Choice', (s) => alt(s, 'Item')],
    ['a Fallback', (s) => alt('Item', s)],
    ['a processed wrapper', (s) => wrap(s)],
    ['a processed wrapper in a Choice', (s) => alt(wrap(s), 'Item')],
  ];
  for (const [name, w] of fragments)
    test(`a fragment of a calculated column formula in ${name} refuses a column rename`, () => {
      const table = fruitXml().replace(
        '<tableColumn id="1" name="Item"/>',
        `<tableColumn id="1" name="Item"><calculatedColumnFormula>SUM(Fruit[${w('Qty')}])</calculatedColumnFormula></tableColumn>`
      );
      expect(outcome(open(buildXlsx(fruitWorkbook({ table }))), rename)).toMatch(
        /^table-reference table Fruit/
      );
    });

  test('control: branches that name another column apply', () => {
    const table = fruitXml().replace(
      '<tableColumn id="1" name="Item"/>',
      `<tableColumn id="1" name="Item"><calculatedColumnFormula>SUM(Fruit[${alt('Item', 'Item')}])</calculatedColumnFormula></tableColumn>`
    );
    expect(outcome(open(buildXlsx(fruitWorkbook({ table }))), rename)).toBe('ok');
  });
});

describe('the work of the clear check (the toolbar asks on each publish)', () => {
  /** The cells that `check` reads from the sheet index of `part`, by its cell walk. */
  function visits(pkg: XlsxPackage, check: () => void): number {
    const cells = sheetIndex(xmlPartOf(pkg, '/xl/worksheets/sheet1.xml')!).cells;
    const walk = cells.values.bind(cells);
    let n = 0;
    Object.defineProperty(cells, 'values', {
      configurable: true,
      value: function* () {
        for (const cell of walk()) {
          n += 1;
          yield cell;
        }
      },
    });
    check();
    return n;
  }

  for (const n of [4, 16])
    test(`a range with no master reads no cell after an edit: ${n} cells`, () => {
      const rows = Array.from({ length: n }, (_, i) => row(i + 1, [c(`A${i + 1}`, i + 1)])).join(
        ''
      );
      const store = new WorkbookDocumentStore(open(buildXlsx({ sheets: [{ name: 'S', rows }] })));
      const part = () => xmlPartOf(store.package, '/xl/worksheets/sheet1.xml')!;
      const check = () => expect(clearRangeBlocker(part(), 'S', [0, 0, 0, 0])).toBeUndefined();
      check();
      const set: WorkbookOp = {
        op: 'setCellValue',
        sheet: 'S',
        ref: 'A1',
        value: { type: 'number', value: 22 },
      };
      expect(store.transact([set]).ok).toBe(true);
      expect(visits(store.package, check)).toBe(0);
      expect(visits(store.package, check)).toBe(0);
    });

  test('a range with a master reads the groups once for each revision', () => {
    const pkg = group();
    const part = xmlPartOf(pkg, '/xl/worksheets/sheet1.xml')!;
    // The table delete clears `A2:B3`, which holds the master `B2`.
    const check = () => expect(clearRangeBlocker(part, 'S', [1, 0, 2, 1])).toBeUndefined();
    const first = visits(pkg, check);
    expect(first).toBeGreaterThan(0);
    expect(visits(pkg, check)).toBe(0);
  });
});

describe('the reference check and an @si that does not read', () => {
  const shrink: WorkbookOp = { op: 'resizeTable', sheet: 'S', table: 'Fruit', ref: 'A1:B2' };
  /** `D2` is the master of `D2:D3` (`B2`) and `D3` its child, with `si` on both, or none. */
  function pair(si: string | undefined): XlsxPackage {
    const wb = fruitWorkbook();
    const sheet = wb.sheets[0]!;
    const at = si === undefined ? '' : ` si="${si}"`;
    const rows = sheet.rows
      .replace(
        /(<row r="2".*?)<\/row>/,
        `$1<c r="D2"><f t="shared"${at} ref="D2:D3">B2</f><v>3</v></c></row>`
      )
      .replace(/(<row r="3".*?)<\/row>/, `$1<c r="D3"><f t="shared"${at}/><v>5</v></c></row>`);
    return open(buildXlsx({ ...wb, sheets: [{ ...sheet, rows }, ...wb.sheets.slice(1)] }));
  }

  for (const si of ['x', '4294967296', '-1'])
    test(`a moved pair with @si="${si}" refuses`, () => {
      const store = new WorkbookDocumentStore(pair(si));
      const r = store.transact([shrink]);
      expect(r.ok ? 'ok' : r.rejection.detail).toContain('its group index cannot be read');
    });

  test('controls: a lexical form of a number applies, and so does a pair with no @si', () => {
    expect(outcome(pair('+000'), shrink)).toBe('ok');
    // With no `@si`, no cell is shared (18.3.1.40): each formula is its own text.
    expect(outcome(pair(undefined), shrink)).toBe('ok');
  });
});

describe('the branches of a table formula are not one joined text (Part 3, 9.3)', () => {
  const rename: WorkbookOp = {
    op: 'renameTableColumn',
    sheet: 'S',
    table: 'Fruit',
    column: 5,
    name: 'Count',
  };
  /** Columns `Q`, `Qty` and `ty`; `Q` holds `SUM(Fruit[text])` as `element`. */
  function captions(text: string, element = 'calculatedColumnFormula'): XlsxPackage {
    const table = fruitXml('', 'A1:C3', '<tableColumn id="6" name="ty"/>').replace(
      '<tableColumn id="1" name="Item"/>',
      `<tableColumn id="1" name="Q"><${element}>SUM(Fruit[${text}])</${element}></tableColumn>`
    );
    const wb = fruitWorkbook({ table });
    const sheet = wb.sheets[0]!;
    const rows = sheet.rows.replace('>Item<', '>Q<').replace('>Note<', '>ty<');
    return open(buildXlsx({ ...wb, sheets: [{ ...sheet, rows }, ...wb.sheets.slice(1)] }));
  }

  for (const element of ['calculatedColumnFormula', 'totalsRowFormula'])
    test(`${element}: branches Q and ty apply, and a branch that names Qty refuses`, () => {
      expect(outcome(captions('Q', element), rename)).toBe('ok');
      expect(outcome(captions('ty', element), rename)).toBe('ok');
      expect(outcome(captions(alt('Q', 'ty'), element), rename)).toBe('ok');
      expect(outcome(captions(wrap('Q') + 'ty', element), rename)).toMatch(/^table-reference /);
      expect(outcome(captions(alt('Qty', 'ty'), element), rename)).toMatch(/^table-reference /);
      expect(outcome(captions(alt('ty', 'Qty'), element), rename)).toMatch(/^table-reference /);
    });
});

describe('each listed table formula with its own rows (18.5.1.1, 18.5.1.6)', () => {
  const shrink: WorkbookOp = { op: 'resizeTable', sheet: 'S', table: 'Fruit', ref: 'A1:B2' };
  const renameQty: WorkbookOp = {
    op: 'renameTableColumn',
    sheet: 'S',
    table: 'Fruit',
    column: 5,
    name: 'Count',
  };
  /**
   * Table `Log` at `Plain!A1:A3` with one data row (2) and a totals row (3), whose column holds
   * `text` as `element`. `captions` renames the columns of `Fruit` to `Q`, `Qty` and `ty`.
   */
  function logOf(text: string, element: string, captions = false): XlsxPackage {
    const wb = fruitWorkbook(
      captions
        ? {
            table: fruitXml('', 'A1:C3', '<tableColumn id="6" name="ty"/>').replace(
              'name="Item"',
              'name="Q"'
            ),
          }
        : {}
    );
    const sheet = wb.sheets[0]!;
    const rows = captions
      ? sheet.rows.replace('>Item<', '>Q<').replace('>Note<', '>ty<')
      : sheet.rows;
    const totals = element === 'totalsRowFormula' ? ' totalsRowFunction="custom"' : '';
    const xml =
      '<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="7" name="Log" displayName="Log" ref="A1:A3" totalsRowCount="1">' +
      `<tableColumns count="1"><tableColumn id="1" name="Copy"${totals}><${element}>${text}</${element}></tableColumn></tableColumns></table>`;
    return open(
      buildXlsx({
        ...wb,
        sheets: [
          { ...sheet, rows },
          {
            ...wb.sheets[1]!,
            rows: '<row r="1"><c r="A1" t="inlineStr"><is><t>Copy</t></is></c></row><row r="2"><c r="A2"><v>3</v></c></row><row r="3"><c r="A3"><v>5</v></c></row>',
            afterPageSetup: '<tableParts count="1"><tablePart r:id="rIdL1"/></tableParts>',
            rels: [['rIdL1', TABLE_REL, '../tables/table9.xml']],
          },
          wb.sheets[2]!,
        ],
        extraParts: [...wb.extraParts!, ['xl/tables/table9.xml', TABLE_CONTENT_TYPE, strToU8(xml)]],
      })
    );
  }

  const forms: readonly (readonly [string, string])[] = [
    ['plain', 'Fruit[@Qty]'],
    ['both branches', alt('Fruit[@Qty]', 'Fruit[@Qty]')],
    ['the Fallback', alt('0', 'Fruit[@Qty]')],
    ['the Choice', alt('Fruit[@Qty]', '0')],
    ['a processed wrapper', wrap('Fruit[@Qty]')],
  ];
  for (const [name, text] of forms)
    test(`a row item in ${name}: the data row stays, and the totals row moves`, () => {
      // The resize keeps row 2 in `Fruit` and removes row 3.
      expect(outcome(logOf(text, 'calculatedColumnFormula'), shrink)).toBe('ok');
      expect(outcome(logOf(text, 'totalsRowFormula'), shrink)).toBe(
        'table-reference table Log column Copy'
      );
    });

  test('the branches of another table formula are not one joined text', () => {
    const at = (text: string) =>
      outcome(logOf(`SUM(Fruit[${text}])`, 'calculatedColumnFormula', true), renameQty);
    expect(at('Q')).toBe('ok');
    expect(at('ty')).toBe('ok');
    expect(at(alt('Q', 'ty'))).toBe('ok');
    expect(at(alt('ty', 'Q'))).toBe('ok');
    expect(at(alt('Qty', 'ty'))).toBe('table-reference table Log column Copy');
  });
});

describe('a shared formula follower is read where it is (18.3.1.40)', () => {
  /**
   * `Fruit` at `A1:B3` with columns `Qty` and `Copy`, and `Log` at `C1:D3` with columns `Copy`
   * and `Qty`. `B2` is the master of `B2:C2` with `master`; `C2`, inside `Log`, holds `child`.
   */
  function neighbors(master: string, child: string): XlsxPackage {
    const left = fruitXml()
      .replace('name="Qty"', 'name="Copy"')
      .replace('name="Item"', 'name="Qty"');
    const right = fruitXml('', 'C1:D3')
      .replaceAll('Fruit', 'Log')
      .replace('id="3"', 'id="7"')
      .replace('name="Item"', 'name="Copy"');
    const wb = fruitWorkbook({ table: left });
    const sheet = wb.sheets[0]!;
    const rows =
      row(1, [c('A1', 'Qty'), c('B1', 'Copy'), c('C1', 'Copy'), c('D1', 'Qty')]) +
      row(2, [
        c('A2', 3),
        `<c r="B2"><f t="shared" si="0" ref="B2:C2">${master}</f><v>3</v></c>`,
        `<c r="C2">${child}<v>5</v></c>`,
        c('D2', 5),
      ]) +
      row(3, [c('A3', 7), c('B3', 7), c('C3', 9), c('D3', 9)]);
    return open(
      buildXlsx({
        ...wb,
        sheets: [
          {
            ...sheet,
            rows,
            afterPageSetup:
              '<tableParts count="2"><tablePart r:id="rIdT1"/><tablePart r:id="rIdL1"/></tableParts>',
            rels: [...sheet.rels!, ['rIdL1', TABLE_REL, '../tables/table9.xml']],
          },
          ...wb.sheets.slice(1),
        ],
        extraParts: [
          ...wb.extraParts!,
          ['xl/tables/table9.xml', TABLE_CONTENT_TYPE, strToU8(right)],
        ],
      })
    );
  }
  const renameLog = (column: number): WorkbookOp => ({
    op: 'renameTableColumn',
    sheet: 'S',
    table: 'Log',
    column,
    name: 'Count',
  });
  const convertLog: WorkbookOp = { op: 'convertTableToRange', sheet: 'S', table: 'Log' };
  const renameFruit: WorkbookOp = {
    op: 'renameTableColumn',
    sheet: 'S',
    table: 'Fruit',
    column: 1,
    name: 'Count',
  };

  for (const [name, child] of [
    ['a follower', '<f t="shared" si="0"/>'],
    ['a padded follower', '<f t="shared" si="+000"/>'],
    ['a wrapped follower', wrap('<f t="shared" si="0"/>')],
    ['a direct formula', '<f>[@Qty]</f>'],
  ] as const)
    test(`[@Qty] at C2 names Log[Qty]: ${name}`, () => {
      const pkg = neighbors('[@Qty]', child);
      expect(outcome(pkg, renameLog(5))).toBe('table-reference S!C2');
      expect(outcome(pkg, convertLog)).toBe('table-reference S!C2');
      expect(outcome(pkg, renameFruit)).toBe('table-reference S!B2');
    });

  test('controls: a master that names no column, and a rename of another Log column', () => {
    const plain = neighbors('2*2', '<f t="shared" si="0"/>');
    for (const op of [renameLog(5), convertLog, renameFruit]) expect(outcome(plain, op)).toBe('ok');
    const store = new WorkbookDocumentStore(neighbors('[@Qty]', '<f t="shared" si="0"/>'));
    // `Log` column 1 is `Copy`, which `[@Qty]` does not name.
    expect(store.transact([renameLog(1)]).ok).toBe(true);
    expect(cellXml(open(saveXlsx(store.package)), 'C2')).toBe(
      '<c r="C2"><f t="shared" si="0"/><v>5</v></c>'
    );
  });

  /** `A2` is the master of `A2:A3` with `master`, and `A3` a follower with its own `text`. */
  function ignored(master: string, text: string, si = '0'): XlsxPackage {
    const wb = fruitWorkbook();
    const sheet = wb.sheets[0]!;
    const rows = sheet.rows
      .replace(
        /<c r="A2".*?<\/c>/,
        `<c r="A2"><f t="shared" si="0" ref="A2:A3">${master}</f><v>3</v></c>`
      )
      .replace(/<c r="A3".*?<\/c>/, `<c r="A3"><f t="shared" si="${si}">${text}</f><v>5</v></c>`);
    return open(buildXlsx({ ...wb, sheets: [{ ...sheet, rows }, ...wb.sheets.slice(1)] }));
  }
  const shrink: WorkbookOp = { op: 'resizeTable', sheet: 'S', table: 'Fruit', ref: 'A1:B2' };
  const renameQty: WorkbookOp = {
    op: 'renameTableColumn',
    sheet: 'S',
    table: 'Fruit',
    column: 5,
    name: 'Count',
  };

  test('the own text of a follower is ignored: the master text decides', () => {
    for (const text of ['[@Qty]', 'Fruit[@Qty]', alt('[@Qty]', '0')])
      for (const op of [shrink, renameQty])
        expect(outcome(ignored('B2', text), op), text).toBe('ok');
    for (const master of ['[@Qty]', 'Fruit[@Qty]']) {
      // The rename hits the master; the shrink moves only the follower `A3` out of the table.
      expect(outcome(ignored(master, 'B3'), renameQty), master).toBe('table-reference S!A2');
      expect(outcome(ignored(master, 'B3'), shrink), master).toBe('table-reference S!A3');
    }
  });

  test('a follower with no master that stays: its own text counts, inside or outside', () => {
    expect(outcome(ignored('B2', '[@Qty]', '5'), renameQty)).toBe('table-reference S!A3');
    expect(outcome(ignored('B2', 'B2*2', '5'), renameQty)).toBe('ok');
    // The shrink moves `A3` out of the table, and a follower that moves needs its master.
    expect(outcome(ignored('B2', 'B2*2', '5'), shrink)).toBe('table-reference S!A3');
    const outside = (text: string) => {
      const wb = fruitWorkbook();
      const sheet = wb.sheets[0]!;
      const rows = sheet.rows.replace(
        /(<row r="2".*?)<\/row>/,
        `$1<c r="F2"><f t="shared" si="9">${text}</f><v>1</v></c></row>`
      );
      return open(buildXlsx({ ...wb, sheets: [{ ...sheet, rows }, ...wb.sheets.slice(1)] }));
    };
    expect(outcome(outside('SUM(Fruit[Qty])'), renameQty)).toBe('table-reference S!F2');
    expect(outcome(outside('SUM(B2:B3)'), renameQty)).toBe('ok');
  });
});

describe('an alternate with a Fallback always gives a branch (Part 3, 9.3)', () => {
  const renameQty: WorkbookOp = {
    op: 'renameTableColumn',
    sheet: 'S',
    table: 'Fruit',
    column: 5,
    name: 'Count',
  };
  /** Columns `Q1ty`, `Qty` and `Q2ty`; `Log`, with `decl` on its root, holds `SUM(Fruit[text])`. */
  function omit(text: string, decl = ''): XlsxPackage {
    const wb = fruitWorkbook({
      table: fruitXml('', 'A1:C3', '<tableColumn id="6" name="Q2ty"/>').replace(
        'name="Item"',
        'name="Q1ty"'
      ),
    });
    const sheet = wb.sheets[0]!;
    const rows = sheet.rows.replace('>Item<', '>Q1ty<').replace('>Note<', '>Q2ty<');
    const xml =
      `<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="7" name="Log" displayName="Log" ref="A1:A3"${decl}>` +
      `<tableColumns count="1"><tableColumn id="1" name="Copy"><calculatedColumnFormula>SUM(Fruit[${text}])</calculatedColumnFormula></tableColumn></tableColumns></table>`;
    return open(
      buildXlsx({
        ...wb,
        sheets: [
          { ...sheet, rows },
          {
            ...wb.sheets[1]!,
            rows: '<row r="1"><c r="A1" t="inlineStr"><is><t>Copy</t></is></c></row><row r="2"><c r="A2"><v>0</v></c></row><row r="3"><c r="A3"><v>0</v></c></row>',
            afterPageSetup: '<tableParts count="1"><tablePart r:id="rIdL1"/></tableParts>',
            rels: [['rIdL1', TABLE_REL, '../tables/table9.xml']],
          },
          wb.sheets[2]!,
        ],
        extraParts: [...wb.extraParts!, ['xl/tables/table9.xml', TABLE_CONTENT_TYPE, strToU8(xml)]],
      })
    );
  }

  test('a Choice and a Fallback give their texts and never none', () => {
    expect(outcome(omit(`Q${alt('1', '2')}ty`), renameQty)).toBe('ok');
    expect(outcome(omit(`Q${alt('2', '2')}ty`), renameQty)).toBe('ok');
    // An empty Fallback, and no Fallback, can give `Qty`.
    expect(outcome(omit(`Q${alt('1', '')}ty`), renameQty)).toMatch(/^table-reference /);
    const none = `Q${alt('1', '2').replace(/<mc:Fallback>.*<\/mc:Fallback>/, '')}ty`;
    expect(outcome(omit(none), renameQty)).toMatch(/^table-reference /);
  });

  // One reader understands one set of namespaces (9.3): two alternates that require one
  // namespace take the branches of one configuration together.
  const on = (choice: string, fallback: string, prefix = 'foo', uri = 'urn:example:opt') =>
    `<mc:AlternateContent xmlns:mc="${MC}" xmlns:${prefix}="${uri}"><mc:Choice Requires="${prefix}">${choice}</mc:Choice><mc:Fallback>${fallback}</mc:Fallback></mc:AlternateContent>`;
  test('linked choices: one namespace gives one configuration', () => {
    const cases: [string, string, boolean][] = [
      // `1` and `` with foo, `` and `2` without: `Q1ty` or `Q2ty`.
      ['one namespace', `Q${on('1', '')}${on('', '2')}ty`, true],
      ['an alias of it', `Q${on('1', '')}${on('', '2', 'bar')}ty`, true],
      ['a nested alternate', `Q${on('1', on('', '2'))}ty`, true],
      // The second Choice is never selected: it needs foo, and the first one takes foo.
      [
        'a repeated choice',
        `Q${on('1', '2').replace('<mc:Fallback>', '<mc:Choice Requires="foo"></mc:Choice><mc:Fallback>')}ty`,
        true,
      ],
      // Two namespaces are independent, so one reader can take `Qty`.
      ['two namespaces', `Q${on('1', '')}${on('', '2', 'bar', 'urn:example:other')}ty`, false],
      // A prefix that the carrier does not declare stands for its one outer binding.
      [
        'an outer prefix',
        `Q${on('1', '')}${on('', '2')}ty`.replaceAll(' xmlns:foo="urn:example:opt"', ''),
        true,
      ],
      // Two outer prefixes count as two namespaces, although they name one: more readings.
      [
        'two outer prefixes',
        `Q${on('1', '')}${on('', '2', 'bar')}ty`
          .replaceAll(' xmlns:foo="urn:example:opt"', '')
          .replaceAll(' xmlns:bar="urn:example:opt"', ''),
        false,
      ],
    ];
    const outer = ' xmlns:foo="urn:example:opt" xmlns:bar="urn:example:opt"';
    for (const [name, text, permit] of cases) {
      const pkg = omit(text, name.includes('outer') ? outer : '');
      expect(outcome(pkg, renameQty), name).toBe(
        permit ? 'ok' : 'table-reference table Log column Copy'
      );
    }
  });

  test('a Choice that needs two namespaces: the next one is selected when either is missing', () => {
    const two = (choice: string, next: string, fallback: string) =>
      `<mc:AlternateContent xmlns:mc="${MC}" xmlns:foo="urn:example:opt" xmlns:bar="urn:example:other"><mc:Choice Requires="foo bar">${choice}</mc:Choice><mc:Choice Requires="foo">${next}</mc:Choice><mc:Fallback>${fallback}</mc:Fallback></mc:AlternateContent>`;
    // foo and bar: `1`; foo only: `2`; neither: `2`.
    expect(outcome(omit(`Q${two('1', '2', '2')}ty`), renameQty)).toBe('ok');
    // foo without bar selects the second Choice, whose text is empty.
    expect(outcome(omit(`Q${two('1', '', '2')}ty`), renameQty)).toBe(
      'table-reference table Log column Copy'
    );
    // Joined with an alternate on bar: foo and bar give `1` + `1`, never `Qty`.
    expect(
      outcome(omit(`Q${two('1', '1', '1')}${on('', '', 'bar', 'urn:example:other')}ty`), renameQty)
    ).toBe('ok');
  });

  test('past the limit of readings, a carrier refuses as text that does not read', () => {
    // Five alternates on five namespaces give 32 readings, more than 16.
    const many = Array.from({ length: 5 }, (_, i) =>
      on('1', '2', `n${i}`, `urn:example:n${i}`)
    ).join('');
    expect(outcome(omit(`Q${many}ty`), renameQty)).toBe('table-reference table Log column Copy');
    // The bound counts each text with its condition: five namespaces that each give `1` make
    // one text under 32 conditions, which is past the bound too.
    const same = Array.from({ length: 5 }, (_, i) =>
      on('1', '1', `n${i}`, `urn:example:n${i}`)
    ).join('');
    expect(outcome(omit(`Q${same}ty`), renameQty)).toBe('table-reference table Log column Copy');
    // Five alternates on one namespace give two readings.
    const linked = Array.from({ length: 5 }, () => on('1', '2')).join('');
    expect(outcome(omit(`Q${linked}ty`), renameQty)).toBe('ok');
  });
});

describe('a wrapper around a table formula keeps its rows (18.5.1.1, 18.5.1.6)', () => {
  const shrink: WorkbookOp = { op: 'resizeTable', sheet: 'S', table: 'Fruit', ref: 'A1:B2' };
  /** `Log` at `Plain!A1:A<last>` with a totals row, its column formula wrapped by `outer`. */
  function wrapped(element: string, outer: (s: string) => string, last: 3 | 4): XlsxPackage {
    const wb = fruitWorkbook();
    const f = (text: string) => `<${element}>${text}</${element}>`;
    const totals = element === 'totalsRowFormula' ? ' totalsRowFunction="custom"' : '';
    const xml =
      `<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="7" name="Log" displayName="Log" ref="A1:A${last}" totalsRowCount="1">` +
      `<tableColumns count="1"><tableColumn id="1" name="Copy"${totals}>${outer(f('Fruit[@Qty]'))}</tableColumn></tableColumns></table>`;
    const rows = [1, 2, 3, 4]
      .slice(0, last)
      .map((r) =>
        r === 1
          ? '<row r="1"><c r="A1" t="inlineStr"><is><t>Copy</t></is></c></row>'
          : `<row r="${r}"><c r="A${r}"><v>${r}</v></c></row>`
      )
      .join('');
    return open(
      buildXlsx({
        ...wb,
        sheets: [
          wb.sheets[0]!,
          {
            ...wb.sheets[1]!,
            rows,
            afterPageSetup: '<tableParts count="1"><tablePart r:id="rIdL1"/></tableParts>',
            rels: [['rIdL1', TABLE_REL, '../tables/table9.xml']],
          },
          wb.sheets[2]!,
        ],
        extraParts: [...wb.extraParts!, ['xl/tables/table9.xml', TABLE_CONTENT_TYPE, strToU8(xml)]],
      })
    );
  }
  const outers: readonly (readonly [string, (s: string) => string])[] = [
    ['both branches', (s) => alt(s, s)],
    ['the Choice', (s) => alt(s, s.replace('Fruit[@Qty]', '0'))],
    ['the Fallback', (s) => alt(s.replace('Fruit[@Qty]', '0'), s)],
    ['a processed wrapper', (s) => wrap(s)],
  ];
  for (const [name, outer] of outers)
    test(`${name}: only the rows of the formula's kind count`, () => {
      const L = 'table-reference table Log';
      // `A1:A3`: data row 2 stays in `Fruit`, totals row 3 leaves it.
      expect(outcome(wrapped('calculatedColumnFormula', outer, 3), shrink)).toBe('ok');
      expect(outcome(wrapped('totalsRowFormula', outer, 3), shrink)).toBe(L);
      // `A1:A4`: data rows 2 and 3, of which 3 leaves; totals row 4 was never in `Fruit`.
      expect(outcome(wrapped('calculatedColumnFormula', outer, 4), shrink)).toBe(L);
      expect(outcome(wrapped('totalsRowFormula', outer, 4), shrink)).toBe('ok');
    });

  test('a wrapper inside a column keeps its column (18.5.1.3)', () => {
    // `[@Item]` in a column of `Fruit`; the resize to `A1:A3` drops column `B` (`Qty`).
    const narrow: WorkbookOp = { op: 'resizeTable', sheet: 'S', table: 'Fruit', ref: 'A1:A3' };
    const f = '<calculatedColumnFormula>[@Item]</calculatedColumnFormula>';
    const inColumn = (column: string, outer: (s: string) => string) => {
      const table = fruitXml().replace(column, column.replace('/>', `>${outer(f)}</tableColumn>`));
      return open(buildXlsx(fruitWorkbook({ table })));
    };
    const item = '<tableColumn id="1" name="Item"/>';
    const qty = '<tableColumn id="5" name="Qty"/>';
    for (const [name, outer] of outers) {
      // Column `A` stays in the table, so its rows stay too.
      expect(outcome(inColumn(item, outer), narrow), name).toBe('ok');
      // Column `B` leaves the table, so `[@Item]` there would name no table.
      expect(outcome(inColumn(qty, outer), narrow), name).toBe('table-reference table Fruit');
    }
  });
});
