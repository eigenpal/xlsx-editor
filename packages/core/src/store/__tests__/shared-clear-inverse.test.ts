// The inverse of a clear that unshares a shared formula (`clearRange`, `unshareChildren`). The
// unshare and the clear can both change one row. The inverse restores each changed row once,
// with the row element of the revision before the op, so the history charge reads it in one
// pass. The undo, redo and undo put back each revision exactly. The restores keep the order of
// the rows, so a row without `@r` is restored after the row before it: mixtures of rows with and
// without `@r` undo and redo in the store, in each layout of masters and children.
//
// The content, by ECMA-376 Part 1: `x:row` (`CT_Row`, 18.3.1.73) and its optional row index
// `@r`, `x:c` (`CT_Cell`, 18.3.1.4)
// and its formula `x:f` (`CT_CellFormula`, 18.3.1.40), whose `@t` value `shared` and `@si`
// refer a cell to the formula of its master.

import { describe, expect, test } from 'bun:test';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { readXlsx, xmlPartOf } from '../package/package.ts';
import { serializeXmlPart } from '../package-write/serialize.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import { applyOps } from '../store/ops.ts';

const SHEET = '/xl/worksheets/sheet1.xml';
const child = (r: number) => `<c r="B${r}"><f t="shared" si="0"/><v>${r * 2}</v></c>`;

describe('the inverse of a clear that unshares children', () => {
  test('restores each changed row once, with its element before the op', () => {
    // Row 1 holds the master, which only the clear changes. Row 2 holds a child that the
    // unshare rewrites and the clear then removes. Rows 3 to 5 hold children that only the
    // unshare changes.
    const rows =
      row(1, [
        c('A1', 1),
        `<c r="B1"><f t="shared" ref="B1:B5" si="0">A1*2</f><v>2</v></c>`,
        c('C1', 7),
      ]) +
      row(2, [c('A2', 2), child(2)]) +
      row(3, [c('A3', 3), child(3)]) +
      row(4, [c('A4', 4), child(4)]) +
      row(5, [c('A5', 5), child(5)]);
    const read = readXlsx(buildXlsx({ sheets: [{ name: 'S', rows }] }));
    if (!read.ok) throw new Error('the workbook did not read');
    const xml = (pkg: typeof read.pkg) => serializeXmlPart(xmlPartOf(pkg, SHEET)!);
    const before = xml(read.pkg);
    const rowsBefore = new Set(
      xmlPartOf(read.pkg, SHEET)!.root.children.flatMap((n) =>
        n.type === 'element' && n.local === 'sheetData' ? n.children : []
      )
    );

    const cleared = applyOps(read.pkg, [{ op: 'clearValues', sheet: 'S', ref: 'A1:C2' }]);
    if (!cleared.ok) throw new Error('the clear was refused');
    const after = xml(cleared.pkg);
    expect(after).not.toContain('t="shared"');
    expect(after).toContain('>A3*2</f>');
    expect(after).toContain('>A5*2</f>');

    const restores = cleared.inverse.filter((op) => op.op === 'restoreRow');
    expect(restores.map((op) => op.row).sort()).toEqual([1, 2, 3, 4, 5]);
    expect(restores.length).toBe(cleared.inverse.length);
    for (const op of restores) expect(op.node && rowsBefore.has(op.node)).toBe(true);

    const undone = applyOps(cleared.pkg, cleared.inverse, true);
    if (!undone.ok) throw new Error('the undo was refused');
    expect(xml(undone.pkg)).toBe(before);
    const redone = applyOps(undone.pkg, undone.inverse, true);
    if (!redone.ok) throw new Error('the redo was refused');
    expect(xml(redone.pkg)).toBe(after);
    const again = applyOps(redone.pkg, redone.inverse, true);
    if (!again.ok) throw new Error('the second undo was refused');
    expect(xml(again.pkg)).toBe(before);
  });
});

/** A `x:row` with its cells, numbered by `@r` or not. */
const rowXml = (r: number, numbered: boolean, cells: string) =>
  `<row${numbered ? ` r="${r}"` : ''}>${cells}</row>`;
const value = (ref: string, v: number) => `<c r="${ref}"><v>${v}</v></c>`;
const master = (ref: string, range: string) =>
  `<c r="${ref}"><f t="shared" ref="${range}" si="0">A1*2</f><v>2</v></c>`;
const shared = (ref: string) => `<c r="${ref}"><f t="shared" si="0"/><v>4</v></c>`;

/** The clear `ref` of the sheet `rows`, then undo, redo and undo in the store, exactly. */
function clearUndoRedo(rows: string, ref: string): number[] {
  const read = readXlsx(buildXlsx({ sheets: [{ name: 'S', rows }] }));
  if (!read.ok) throw new Error('the workbook did not read');
  const check = applyOps(read.pkg, [{ op: 'clearValues', sheet: 'S', ref }]);
  if (!check.ok) throw new Error('the clear was refused');
  const restores = check.inverse.flatMap((op) => (op.op === 'restoreRow' ? [op.row] : []));
  expect(new Set(restores).size).toBe(restores.length);
  const store = new WorkbookDocumentStore(read.pkg);
  const xml = () => serializeXmlPart(xmlPartOf(store.package, SHEET)!);
  const before = xml();
  expect(store.transact([{ op: 'clearValues', sheet: 'S', ref }]).ok).toBe(true);
  const after = xml();
  expect(after).not.toContain('t="shared"');
  expect(store.undo()).toMatchObject({ ok: true });
  expect(xml()).toBe(before);
  expect(store.redo()).toMatchObject({ ok: true });
  expect(xml()).toBe(after);
  expect(store.undo()).toMatchObject({ ok: true });
  expect(xml()).toBe(before);
  expect(store.canRedo).toBe(true);
  return restores;
}

describe('the clear of shared formulas over rows without `@r`', () => {
  test('a dropped row without `@r` after a dropped child row undoes, redoes and undoes', () => {
    // B1 is the master of B1:B2 and B2 its child. B3 holds a value in a row without `@r`. The
    // clear drops all three rows, so row 3 is restored only after row 2.
    for (const numbered of [false, true]) {
      const rows =
        rowXml(1, true, master('B1', 'B1:B2')) +
        rowXml(2, true, shared('B2')) +
        rowXml(3, numbered, value('B3', 99));
      expect(clearUndoRedo(rows, 'B1:B3')).toEqual([1, 2, 3]);
    }
  });

  // Each layout, with each mixture of rows with and without `@r` (rows 1 to 5).
  const layouts: {
    readonly name: string;
    readonly ref: string;
    readonly cells: readonly string[];
  }[] = [
    {
      // Every row drops: the unshare and the clear both change rows 2 to 4.
      name: 'children that the clear drops',
      ref: 'B1:B5',
      cells: [master('B1', 'B1:B4'), shared('B2'), shared('B3'), shared('B4'), value('B5', 99)],
    },
    {
      // Every row stays and takes `@r`.
      name: 'children in rows that the clear keeps',
      ref: 'B1:B5',
      cells: [
        value('A1', 1) + master('B1', 'B1:B4'),
        value('A2', 2) + shared('B2'),
        value('A3', 3) + shared('B3'),
        value('A4', 4) + shared('B4'),
        value('A5', 5) + value('B5', 99),
      ],
    },
    {
      // Rows 1 and 2 drop. Only the unshare changes rows 3 to 5, which follow the dropped rows.
      name: 'children after the rows that the clear drops',
      ref: 'B1:B2',
      cells: [master('B1', 'B1:B5'), shared('B2'), shared('B3'), shared('B4'), shared('B5')],
    },
    {
      // A child in the row of its master: the unshare and the clear both change rows 1 and 2.
      name: 'children in the rows of the cleared cells',
      ref: 'B1:B2',
      cells: [
        master('B1', 'B1:C3') + shared('C1'),
        shared('B2') + shared('C2'),
        shared('B3') + shared('C3'),
        value('D4', 4),
        value('B5', 5),
      ],
    },
  ];
  for (const layout of layouts)
    test(`${layout.name}, with each mixture of rows with and without \`@r\``, () => {
      for (let mask = 0; mask < 1 << layout.cells.length; mask += 1) {
        const rows = layout.cells
          .map((cells, i) => rowXml(i + 1, (mask & (1 << i)) === 0, cells))
          .join('');
        clearUndoRedo(rows, layout.ref);
      }
    });
});
