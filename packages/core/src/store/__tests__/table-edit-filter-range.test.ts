// The range of a table with filter criteria (change `workbook-table-editing`, task 2.3): a resize
// and an append (`x:table/@ref` and `x:autoFilter/@ref`, ECMA-376 Part 1, 18.5.1.2 and 18.3.1.2).
// Only a row that a filter of the session hid (`x:row/@hidden`, 18.3.1.73) limits the range.
// The workbook is in `table-edit-filter-helpers.ts`.

import { beforeEach, describe, expect, test } from 'bun:test';
import { c, row } from '../../../../../scripts/fixtures/builder.ts';
import { canonicalPackageFingerprint } from '../package/package.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import { tableEditWorkTestRecorder } from '../table-edit/table-edit-work.ts';
import {
  NAME,
  items,
  set,
  clear,
  reapply,
  hidden,
  sheet,
  filterXml,
  reload,
  done,
  refusal,
  reasons,
  PEAR,
  resize,
  append,
  tableRef,
  type Options,
} from './table-edit-filter-helpers.ts';

const work = tableEditWorkTestRecorder();
beforeEach(() => work.reset());

describe('the range of a filtered table', () => {
  // The criteria come from the file, so no row has a mark of this store.
  const FOREIGN = PEAR.replace('<filters>', '<filters xmlns:d="urn:demo" d:other="x">');
  const short = (xml: string) => xml.replace('<autoFilter ref="A1:C7"', '<autoFilter ref="A1:C5"');
  const opened: readonly (readonly [string, string, Options])[] = [
    ['known values', PEAR, { filter: PEAR }],
    ['unknown criterion content', FOREIGN, { filter: FOREIGN }],
    ['more records than a filter reads', PEAR, { filter: PEAR, extraRows: 149_994 }],
    ['a filter range shorter than the table', PEAR, { filter: PEAR, tableXml: short }],
  ];
  for (const [name, criterion, options] of opened)
    test(`${name}: criteria of the file do not stop a shrink or a growth`, () => {
      const last = 7 + (options.extraRows ?? 0);
      for (const [op, ref] of [
        [resize('A1:B5'), 'A1:B5'],
        [resize('A1:C3'), 'A1:C3'],
        [resize(`A1:C${last + 1}`), `A1:C${last + 1}`],
        [append(2), `A1:C${last + 2}`],
      ] as const) {
        const pkg = items(options);
        const store = done(new WorkbookDocumentStore(pkg), op);
        const again = reload(store.package);
        expect(tableRef(again)).toBe(ref);
        expect(filterXml(again)).toBe(`<autoFilter ref="${ref}">${criterion}</autoFilter>`);
        expect(hidden(again)).toEqual([4]);
        // The cells outside a smaller table stay, also in the hidden row.
        for (const cell of ['A4', 'B4', 'C4', 'B7', 'C7'])
          expect(sheet(again)).toContain(`<c r="${cell}"`);
        expect(store.undo().ok).toBe(true);
        expect(canonicalPackageFingerprint(store.package)).toBe(canonicalPackageFingerprint(pkg));
      }
    });

  test('criteria of the file do not stop a growth past the records that a filter reads', () => {
    for (const op of [append(1), resize('A1:C100002')]) {
      const store = done(new WorkbookDocumentStore(items({ filter: PEAR, extraRows: 99_994 })), op);
      expect(tableRef(store.package)).toBe('A1:C100002');
      expect(refusal(store, clear())?.code).toBe('range-too-large');
      done(store, resize('A1:C100001'), clear());
      expect(hidden(store.package)).toEqual([4]);
    }
  });

  test('a row that the session hid cannot leave the table until a clear', () => {
    const store = done(new WorkbookDocumentStore(items()), set(NAME, ['pear', 'plum']));
    expect(hidden(store.package)).toEqual([3, 4, 5, 6]);
    for (const ref of ['A1:C5', 'A1:B4', 'A1:C2'])
      expect(refusal(store, resize(ref))).toMatchObject({
        code: 'table-unverified',
        subject: 'Items',
        detail: expect.stringContaining('clear the filter first'),
      });
    done(store, clear(), resize('A1:C2'));
    expect(hidden(store.package)).toEqual([4]);
    expect(store.undo().ok && store.undo().ok).toBe(true);
    expect(refusal(store, resize('A1:C2'))?.code).toBe('table-unverified');
    expect(store.dryRun([clear(), resize('A1:C2')]).ok).toBe(true);
  });

  test('a visible row leaves while the session hides other rows, and a clear shows those', () => {
    const store = done(new WorkbookDocumentStore(items()), set(NAME, ['pear', 'plum']));
    work.reset();
    done(store, resize('A1:C6'));
    expect(work.snapshot().filterOwnerRows).toBe(1);
    expect(hidden(store.package)).toEqual([3, 4, 5, 6]);
    done(store, clear());
    expect(hidden(store.package)).toEqual([4]);
  });

  test('a row hidden in the file leaves a table that the session filters', () => {
    const store = done(
      new WorkbookDocumentStore(
        items({ extraRows: 1, afterRows: row(8, [c('B8', 'kiwi')], 'hidden="1"') })
      ),
      set(NAME, ['pear', 'plum']),
      resize('A1:C7')
    );
    expect(hidden(store.package)).toEqual([3, 4, 5, 6, 8]);
    done(store, clear());
    expect(hidden(reload(store.package))).toEqual([4, 8]);
    expect(sheet(store.package)).toContain('<c r="B8"');
  });

  test('a filter and a shrink in one transaction are refused together', () => {
    const store = new WorkbookDocumentStore(items());
    const before = canonicalPackageFingerprint(store.package);
    expect(store.transact([set(NAME, ['pear']), resize('A1:C5')]).ok).toBe(false);
    expect(canonicalPackageFingerprint(store.package)).toBe(before);
    done(store, resize('A1:C5'));
  });

  test('a hidden row joins, stays hidden and is not shown by a clear', () => {
    for (const op of [append(1), resize('A1:C8')]) {
      const store = done(
        new WorkbookDocumentStore(items({ afterRows: row(8, [], 'hidden="1"') })),
        set(NAME, ['pear']),
        op
      );
      expect(reasons(store).at(-1)).toEqual([8, 'stored', [NAME]]);
      done(store, reapply, clear());
      expect(hidden(store.package)).toEqual([4, 8]);
    }
  });

  test('a visible record that joins follows the criteria after a reapply', () => {
    const store = done(new WorkbookDocumentStore(items()), set(NAME, ['pear']), append(1));
    expect(hidden(store.package)).toEqual([3, 4, 5, 6, 7]);
    done(store, reapply);
    expect(hidden(store.package)).toEqual([3, 4, 5, 6, 7, 8]);
    done(store, clear());
    expect(hidden(store.package)).toEqual([4]);
  });

  test('a table with rows that the session hid stays within the records of a clear', () => {
    const store = done(
      new WorkbookDocumentStore(items({ extraRows: 99_994 })),
      set(NAME, ['pear'], true)
    );
    for (const op of [append(1), resize('A1:C100002')])
      expect(refusal(store, op)).toMatchObject({ code: 'range-too-large', subject: 'Items' });
    done(store, clear());
    expect(hidden(store.package)).toEqual([4]);
    done(store, append(1));
  });

  test('a filter that starts right of the table keeps its criterion on the same column', () => {
    // `@colId` 0 of `B1:C7` is `Name` (18.3.2.7).
    const criterion = PEAR.replace('colId="1"', 'colId="0"');
    const offset = (xml: string) =>
      xml.replace('<autoFilter ref="A1:C7"', '<autoFilter ref="B1:C7"');
    for (const [op, ref] of [
      [resize('A1:C5'), 'B1:C5'],
      [resize('A1:B5'), 'B1:B5'],
      [append(1), 'B1:C8'],
    ] as const) {
      const open = items({ filter: criterion, tableXml: offset });
      const store = done(new WorkbookDocumentStore(open), op);
      expect(filterXml(reload(store.package))).toBe(
        `<autoFilter ref="${ref}">${criterion}</autoFilter>`
      );
    }
  });

  test('a permanent refusal comes before the advice to clear the filter', () => {
    const store = done(new WorkbookDocumentStore(items()), set(NAME, ['pear']));
    expect(refusal(store, resize('A1:C1'))?.code).toBe('table-range-invalid');
    expect(refusal(store, resize('A2:C5'))?.code).toBe('table-range-invalid');
  });
});
