// A table filter whose children are inside Markup Compatibility content (change
// `workbook-table-editing`, task 2.1). `x:autoFilter` (`CT_AutoFilter`, ECMA-376 Part 1,
// 18.3.1.2) holds `x:filterColumn` and `x:sortState` children whose `@colId` and `@ref` depend on
// the table range. A child inside `mc:AlternateContent` (Part 3, 7.5) or inside an element that
// `mc:ProcessContent` unwraps (7.3) is one that a reader can take (9.2, 9.3) and that the plain
// checks do not see, so a resize or an append of the table refuses before it changes the range.
// Each workbook is a small synthetic fixture.

import { describe, expect, test } from 'bun:test';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import type { WorkbookOp } from '../store/ops.ts';
import { fruitWorkbook, fruitXml, open, sheetPart, tablesOn } from './table-edit-helpers.ts';
import { sheetTables } from '../workbook/table-index.ts';

const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const alternate = (body: string) =>
  `<mc:AlternateContent xmlns:mc="${MC}" xmlns:foo="urn:example:opt">` +
  `<mc:Choice Requires="foo">${body}</mc:Choice><mc:Fallback>${body}</mc:Fallback></mc:AlternateContent>`;
const processed = (body: string) =>
  `<foo:carry xmlns:mc="${MC}" xmlns:foo="urn:example:opt" mc:Ignorable="foo" ` +
  `mc:ProcessContent="foo:carry">${body}</foo:carry>`;
const criteria = '<filterColumn colId="1"><filters><filter val="3"/></filters></filterColumn>';
const sort = '<sortState ref="A2:B3"><sortCondition ref="B2:B3"/></sortState>';

const shrink: WorkbookOp = { op: 'resizeTable', sheet: 'S', table: 'Fruit', ref: 'A1:A3' };
const grow: WorkbookOp = { op: 'resizeTable', sheet: 'S', table: 'Fruit', ref: 'A1:C3' };
const append: WorkbookOp = { op: 'appendTableRows', sheet: 'S', table: 'Fruit', count: 1 };

/** The fruit workbook with `content` as the children of the table filter. */
function filtered(content: string) {
  const table = fruitXml().replace(
    '<autoFilter ref="A1:B3"/>',
    `<autoFilter ref="A1:B3">${content}</autoFilter>`
  );
  return open(fruitWorkbook({ table }));
}

describe('a filter child in markup compatibility content', () => {
  for (const [kind, wrap] of [
    ['alternate', alternate],
    ['processed', processed],
  ] as const)
    for (const [content, raw] of [
      ['filter column', criteria],
      ['sort state', sort],
    ] as const)
      for (const op of [shrink, grow, append])
        test(`${kind} ${content}: ${op.op} ${'ref' in op ? op.ref : ''} refuses and writes nothing`, () => {
          const pkg = filtered(wrap(raw));
          expect(sheetTables(pkg, sheetPart(pkg, 'S')).problems).toEqual([]);
          const store = new WorkbookDocumentStore(pkg);
          const r = store.transact([op]);
          expect(r).toMatchObject({
            ok: false,
            rejection: {
              code: 'table-unverified',
              subject: 'Fruit',
              detail: expect.stringContaining('the autoFilter element holds'),
            },
          });
          expect(store.package).toBe(pkg);
        });

  test('a wrapper with no SpreadsheetML content stays, and the edit goes on', () => {
    const pkg = filtered('<foo:note xmlns:foo="urn:example:opt">kept</foo:note>');
    const store = new WorkbookDocumentStore(pkg);
    expect(store.transact([append])).toMatchObject({ ok: true });
    expect(tablesOn(store.package, 'S')[0]!.range).toEqual([0, 0, 3, 1]);
  });

  test('plain filter children keep their own checks', () => {
    const store = new WorkbookDocumentStore(filtered(criteria));
    expect(store.transact([shrink])).toMatchObject({
      ok: false,
      rejection: { code: 'table-unverified', subject: 'Fruit[Qty]' },
    });
    expect(new WorkbookDocumentStore(filtered(sort)).transact([append])).toMatchObject({
      ok: false,
      rejection: { code: 'table-unverified', detail: expect.stringContaining('sort state') },
    });
    // A filter column on the kept column: the append extends the filter with the table.
    const kept = new WorkbookDocumentStore(
      filtered('<filterColumn colId="0"><filters><filter val="Pears"/></filters></filterColumn>')
    );
    expect(kept.transact([append])).toMatchObject({ ok: true });
    expect(tablesOn(kept.package, 'S')[0]!.filter?.range).toEqual([0, 0, 3, 1]);
  });

  test('a rename changes no range, so a wrapped filter child does not stop it', () => {
    const store = new WorkbookDocumentStore(filtered(alternate(criteria)));
    expect(
      store.transact([{ op: 'renameTable', sheet: 'S', table: 'Fruit', name: 'Crop' }])
    ).toMatchObject({ ok: true });
  });
});
