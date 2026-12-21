// The record that an append to the shared string table extends the earlier item list
// (`workbook/shared-string-list.ts#itemListExtends`, change `workbook-action-performance`, task
// 2.3). An append keeps every `x:si` item (`CT_Rst`, ECMA-376 Part 1, 18.4.8) of the earlier
// revision at its index and adds the new ones after the last item (`CT_Sst`, 18.4.9). A derived
// row axis (`layout/row-axis-delta.ts`) reads the record, so it holds only for a recorded
// append from the same list, and for no other list.

import { describe, expect, test } from 'bun:test';
import {
  buildXlsx,
  c,
  row,
  type FixtureWorkbook,
} from '../../../../../scripts/fixtures/builder.ts';
import { readXlsx, xmlPartOf, type XlsxPackage } from '../package/package.ts';
import type { XmlPart } from '../package/tree.ts';
import { sharedStringIndices } from '../store/shared-strings.ts';
import { giveFilteredStringItemList, itemListExtends } from '../workbook/shared-string-list.ts';
import { sharedStringItems, workbookIndex } from '../workbook/workbook-index.ts';

function open(wb: FixtureWorkbook): XlsxPackage {
  const read = readXlsx(buildXlsx(wb));
  if (!read.ok) throw new Error('the workbook did not read');
  return read.pkg;
}

const book = (strings: readonly string[], ext = false): FixtureWorkbook => ({
  sheets: [{ name: 'S', rows: row(1, [c('A1', 0, { t: 's' })]) }],
  ...(ext
    ? { rawStrings: [...strings.map((s) => `<si><t>${s}</t></si>`), '<extLst/>'] }
    : { strings }),
});

const append = (pkg: XlsxPackage, texts: readonly string[]): XlsxPackage => {
  const r = sharedStringIndices(pkg, workbookIndex(pkg)!, texts);
  if ('code' in r) throw new Error(r.code);
  return r.pkg;
};

describe('the extension of the shared string items', () => {
  test('an append extends the list that a reader made, with or without a child after the items', () => {
    for (const ext of [false, true]) {
      const before = open(book(['a', 'b'], ext));
      const items = sharedStringItems(before, workbookIndex(before)!);
      const after = append(before, ['c', 'd']);
      const next = sharedStringItems(after, workbookIndex(after)!);
      expect(next.slice(0, items.length)).toEqual([...items]);
      expect(next).toHaveLength(4);
      expect(itemListExtends(next, items)).toBe(true);
      expect(itemListExtends(next, next)).toBe(true);
      // The record covers one append: the earlier list does not extend the new one, and a
      // second append extends the first append only.
      expect(itemListExtends(items, next)).toBe(false);
      const third = append(after, ['e']);
      const last = sharedStringItems(third, workbookIndex(third)!);
      expect(itemListExtends(last, next)).toBe(true);
      expect(itemListExtends(last, items)).toBe(false);
    }
  });

  test('a list that no reader made before the append, or an equal list of another part, has no record', () => {
    const before = open(book(['a', 'b']));
    // No read of the items before the append: the append has no earlier list to record.
    const after = append(before, ['c']);
    const items = sharedStringItems(before, workbookIndex(before)!);
    expect(itemListExtends(sharedStringItems(after, workbookIndex(after)!), items)).toBe(false);
    // The same texts in another workbook: equal items, but not the same list.
    const other = open(book(['a', 'b']));
    const otherItems = sharedStringItems(other, workbookIndex(other)!);
    const grown = append(other, ['c']);
    expect(itemListExtends(sharedStringItems(grown, workbookIndex(grown)!), items)).toBe(false);
    expect(itemListExtends(sharedStringItems(grown, workbookIndex(grown)!), otherItems)).toBe(true);
  });

  test('a giver records no extension of a list whose items moved', () => {
    const pkg = open(book(['a', 'b', 'c']));
    const part = xmlPartOf(pkg, workbookIndex(pkg)!.sharedStringsPart)!;
    const items = sharedStringItems(pkg, workbookIndex(pkg)!);
    // A new revision whose list starts with other items than `from`, as a caller with the wrong
    // earlier list would give it.
    const next: XmlPart = { ...part, root: { ...part.root, children: [...part.root.children] } };
    const moved = [items[1]!, items[0]!, items[2]!, items[0]!];
    giveFilteredStringItemList(next, moved, items);
    expect(itemListExtends(moved, items)).toBe(false);
    // A list that is not longer records nothing either.
    const same: XmlPart = { ...part, root: { ...part.root, children: [...part.root.children] } };
    const copy = [...items];
    giveFilteredStringItemList(same, copy, items);
    expect(itemListExtends(copy, items)).toBe(false);
  });

  test('an append of texts that the table holds already makes no new list', () => {
    const before = open(book(['a', 'b']));
    const items = sharedStringItems(before, workbookIndex(before)!);
    const after = append(before, ['b']);
    expect(after).toBe(before);
    expect(itemListExtends(sharedStringItems(after, workbookIndex(after)!), items)).toBe(true);
  });
});
