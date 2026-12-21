// Runtime evidence for the store read of the save rules (`store/package-write/save.ts`):
// `applySaveRules` reads the workbook index to find the shared string table and the worksheets,
// then sets `x:sst/@count` to the string cells and `@uniqueCount` to the items. The extension check
// writes both counts. Its fault control holds two items inside `mc:AlternateContent`, which hides
// the effective order, so only `@count` changes.
//
// The content, by ECMA-376: `x:sst` with `@count` and `@uniqueCount` and its `x:si` items (Part 1,
// 18.4.9, `CT_Sst`; 18.4.8, `CT_Rst`), a string cell `x:c/@t="s"` (Part 1, 18.3.1.4, `CT_Cell`),
// and a choice of `mc:AlternateContent` (Part 3, 7.5, 7.6 and 9.3).

import { c, row, type FixtureWorkbook } from '../../fixtures/builder.ts';
import { applySaveRules } from '../../../packages/core/src/store/package-write/save.ts';
import { attr } from '../../../packages/core/src/store/package/query.ts';
import { consumerId, sheet, type StoreCase } from './kit.ts';

const SAVE_BOOK_READ = consumerId(
  'store/package-write/save.ts',
  'applySaveRules',
  'store.workbookIndex',
  1
);

/** The consumer IDs of the save rules, each with the calls that every record must show. */
export const SAVE_CONSUMERS: Readonly<Record<string, readonly string[]>> = {
  [SAVE_BOOK_READ]: ['applySaveRules'],
};

const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const SST = '/xl/sharedStrings.xml';

/** Two plain items and one string cell. With `wrapped`, a third item inside a choice. */
const saveBook = (wrapped: boolean): FixtureWorkbook => ({
  sheets: [sheet('S', row(1, [c('A1', 0, { t: 's' }), c('B1', 1)]))],
  strings: ['a', 'b'],
  rawStrings: wrapped
    ? [
        `<mc:AlternateContent xmlns:mc="${MC}" xmlns:x14="urn:example:x14">` +
          '<mc:Choice Requires="x14"><si><t>c</t></si></mc:Choice></mc:AlternateContent>',
      ]
    : [],
});

/** The builder counts the extra element as an item. Only an unambiguous order permits a correction. */
const withExtension = (wrapped: boolean): FixtureWorkbook => ({
  sheets: [sheet('S', row(1, [c('A1', 0, { t: 's' }), c('B1', 1)]))],
  strings: ['a', 'b'],
  rawStrings: [
    `<m:${wrapped ? 'extLst' : 'note'} xmlns:m="urn:example:extra" xmlns:mc="${MC}" mc:Ignorable="m"/>`,
    ...(wrapped
      ? [
          `<mc:AlternateContent xmlns:mc="${MC}" xmlns:x14="urn:example:x14">` +
            '<mc:Choice Requires="x14"><si><t>c</t></si><si><t>d</t></si></mc:Choice></mc:AlternateContent>',
        ]
      : []),
  ],
});

const run: StoreCase['run'] = ([pkg], call) => {
  const saved = call('applySaveRules', applySaveRules)(pkg!);
  const sst = saved.parts.get(SST);
  if (sst?.kind !== 'xml') throw new Error('the saved package has no shared string table');
  return {
    count: attr(sst.xml.root, 'count'),
    uniqueCount: attr(sst.xml.root, 'uniqueCount'),
    changed: saved !== pkg,
  };
};

export const SAVE_CASES: readonly StoreCase[] = [
  {
    check: 'store.save.string-counts',
    ids: [SAVE_BOOK_READ],
    books: [saveBook(false)],
    expected: {
      result: { count: '1', uniqueCount: '2', changed: true },
      work: {},
    },
    run,
  },
  {
    check: 'store.save.string-order-hidden',
    ids: [SAVE_BOOK_READ],
    books: [saveBook(true)],
    expected: {
      result: { count: '1', uniqueCount: '3', changed: true },
      work: {},
    },
    run,
  },
  {
    check: 'store.save.string-counts-extension',
    ids: [SAVE_BOOK_READ],
    books: [withExtension(false)],
    expected: {
      result: { count: '1', uniqueCount: '2', changed: true },
      work: {},
    },
    run,
  },
  {
    check: 'store.save.string-order-hidden-extension',
    ids: [SAVE_BOOK_READ],
    books: [withExtension(true)],
    expected: {
      result: { count: '1', uniqueCount: '4', changed: true },
      work: {},
    },
    run,
  },
];
