// A cell with a formula of its own in the `@ref` range of a shared master (change
// `workbook-table-editing`, task 2.1). ECMA-376 Part 1, 18.3.1.40 (`x:f`, `CT_CellFormula`): a
// cell is in a shared group only when its `x:f` has `@t="shared"` and `@si`, and the master text
// overrides the text of each such follower. A cell of the range with its own formula is not in
// the group, so the table reference check reads each member where it is, and not the whole
// range. An array formula (`@t="array"`) still applies to every cell of its range.

import { describe, expect, test } from 'bun:test';
import { strFromU8, strToU8, unzipSync } from 'fflate';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { TABLE_CONTENT_TYPE } from '../../../../../scripts/fixtures/table-cases.ts';
import { canonicalPackageFingerprint, readXlsx, type XlsxPackage } from '../package/package.ts';
import { saveXlsx } from '../package-write/save.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import type { WorkbookOp } from '../store/ops.ts';
import { fruitWorkbook, fruitXml, TABLE_REL } from './table-edit-helpers.ts';

function open(bytes: Uint8Array): XlsxPackage {
  const read = readXlsx(bytes);
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  return read.pkg;
}

/** The code and subject of the refusal of `op`, or `ok`. A refusal changes nothing. */
function outcome(pkg: XlsxPackage, op: WorkbookOp): string {
  const store = new WorkbookDocumentStore(pkg);
  const before = canonicalPackageFingerprint(store.package);
  const r = store.transact([op]);
  if (r.ok) return 'ok';
  expect(canonicalPackageFingerprint(store.package)).toBe(before);
  return `${r.rejection.code} ${r.rejection.subject}`;
}

const cellXml = (pkg: XlsxPackage, ref: string) =>
  strFromU8(unzipSync(saveXlsx(pkg))['xl/worksheets/sheet1.xml']!).match(
    new RegExp(`<c r="${ref}"[^>]*>.*?</c>`)
  )?.[0];

/** The store after `op`, which must apply; its package after save and reopen. */
function applied(pkg: XlsxPackage, op: WorkbookOp) {
  const store = new WorkbookDocumentStore(pkg);
  const r = store.transact([op]);
  if (!r.ok) throw new Error(JSON.stringify(r.rejection));
  return { store, reopened: open(saveXlsx(store.package)) };
}

describe('a cell with its own formula in the range of a shared master (18.3.1.40)', () => {
  // `Fruit` is `A1:C3` (Qty, Copy, Note) and `Log` is `D1:E3` (Copy, Qty). `B2` is the master
  // of `[@Qty]` for `B2:D2`, and `D2` is its follower. `C2` decides.
  function pair(
    middle: string,
    master = '<f t="shared" si="0" ref="B2:D2">[@Qty]</f>'
  ): XlsxPackage {
    const left = fruitXml('', 'A1:C3', '<tableColumn id="6" name="Note"/>')
      .replace('name="Qty"', 'name="Copy"')
      .replace('name="Item"', 'name="Qty"');
    const right = fruitXml('', 'D1:E3')
      .replaceAll('Fruit', 'Log')
      .replace('id="3"', 'id="7"')
      .replace('name="Item"', 'name="Copy"');
    const wb = fruitWorkbook({ table: left });
    const sheet = wb.sheets[0]!;
    const rows =
      row(1, [c('A1', 'Qty'), c('B1', 'Copy'), c('C1', 'Note'), c('D1', 'Copy'), c('E1', 'Qty')]) +
      row(2, [
        c('A2', 3),
        `<c r="B2">${master}<v>3</v></c>`,
        `<c r="C2">${middle}<v>3</v></c>`,
        '<c r="D2"><f t="shared" si="+00"/><v>5</v></c>',
        c('E2', 5),
      ]) +
      row(3, [c('A3', 7), c('B3', 7), c('C3', 9), c('D3', 9), c('E3', 9)]);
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
  const shrinkFruit: WorkbookOp = { op: 'resizeTable', sheet: 'S', table: 'Fruit', ref: 'A1:B3' };
  const shrinkLog: WorkbookOp = { op: 'resizeTable', sheet: 'S', table: 'Log', ref: 'D1:D3' };

  test('a formula of its own is not in the group, so only it leaves the table', () => {
    for (const middle of ['<f>A2</f>', '<f t="normal">A2</f>']) {
      const { store, reopened } = applied(pair(middle), shrinkFruit);
      expect(cellXml(reopened, 'C2'), middle).toBe(`<c r="C2">${middle}<v>3</v></c>`);
      expect(cellXml(reopened, 'D2')).toBe('<c r="D2"><f t="shared" si="+00"/><v>5</v></c>');
      expect(store.undo().ok).toBe(true);
      expect(store.redo().ok).toBe(true);
    }
  });

  test('controls: a member or a dependent formula that leaves, an array, and Log refuse', () => {
    // A follower at `C2` takes `[@Qty]`, and the shrink moves it out of `Fruit`.
    expect(outcome(pair('<f t="shared" si="0"/>'), shrinkFruit)).toBe('table-reference S!C2');
    expect(outcome(pair('<f>[@Qty]</f>'), shrinkFruit)).toBe('table-reference S!C2');
    // An array formula applies to every cell of its range (18.3.1.40), `C2` included, so a
    // range that the new edge cuts refuses before the reference check.
    const array = '<f t="array" ref="B2:C2">[@Qty]</f>';
    expect(outcome(pair('', array), shrinkFruit)).toBe('table-overlap S!B2:C2');
    // The follower `D2` reads `[@Qty]` as the Qty column of `Log`, which the shrink removes.
    expect(outcome(pair('<f>A2</f>'), shrinkLog)).toBe('table-reference S!D2');
  });
});
