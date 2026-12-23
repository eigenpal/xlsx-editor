// The text of a session that no cell names does not reach the saved file: text that was typed and
// then undone, overwritten or cleared. The shared string table is `x:sst` (`CT_Sst`, ECMA-376
// Part 1, 18.4.9) with its `x:si` items (`CT_Rst`, 18.4.8). A cell of `t="s"` (`ST_CellType`,
// 18.18.11) names an item by its index in `x:v` (18.3.1.96), so a save keeps every index that a
// cell stores. Each item of the opened file stays, and the live package keeps all its items for
// undo and redo.

import { describe, expect, test } from 'bun:test';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import {
  buildXlsx,
  c,
  row,
  type FixtureWorkbook,
} from '../../../../../scripts/fixtures/builder.ts';
import { readXlsx, xmlPartOf, type XlsxPackage } from '../package/package.ts';
import { attr, child, children, textOf } from '../package/query.ts';
import type { Element } from '../package/tree.ts';
import { canonicalForm } from '../package-write/serialize.ts';
import { applySaveRules, saveXlsx, saveXlsxSteps, workbookOracles } from '../package-write/save.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import type { CellInput, WorkbookOp } from '../store/ops.ts';
import { sharedStringItems, sheetByName, workbookIndex } from '../workbook/workbook-index.ts';
import { sheetIndex } from '../workbook/sheet-index.ts';

const SST = '/xl/sharedStrings.xml';
const MARKER = 'synthetic-marker-7f3a';
const RICH = '<si><r><rPr><b/></rPr><t>bold</t></r><r><t> plain</t></r></si>';
const PHONETIC = '<si><t>base</t><rPh sb="0" eb="1"><t>hint</t></rPh></si>';

const read = (bytes: Uint8Array): XlsxPackage => {
  const r = readXlsx(bytes);
  if (!r.ok) throw new Error(JSON.stringify(r.error));
  return r.pkg;
};
const s = (ref: string, index: number) => c(ref, index, { t: 's' });

/** `G27` holds item 0. Items 2 and 3 are rich and phonetic, and no cell names items 4 and 5. */
const BOOK: FixtureWorkbook = {
  sheets: [
    {
      name: 'S',
      rows: row(1, [s('A1', 1), s('B1', 2), s('C1', 3)]) + row(27, [s('G27', 0), c('H27', 5)]),
    },
    { name: 'T', rows: row(1, [s('A1', 1)]) },
  ],
  strings: ['previous', 'other'],
  rawStrings: [RICH, PHONETIC, '<si><t>unused in the file</t></si>', '<si><t>other</t></si>'],
};
const ORIGINAL_ITEMS = 6;

const opened = (book = BOOK) => new WorkbookDocumentStore(read(buildXlsx(book)));
const put = (ref: string, value: CellInput, sheet = 'S'): WorkbookOp => ({
  op: 'setCellValue',
  sheet,
  ref,
  value,
});
const text = (ref: string, value: string, sheet = 'S') =>
  put(ref, { type: 'string', value }, sheet);
const run = (store: WorkbookDocumentStore, ...ops: WorkbookOp[]) => {
  const r = store.transact(ops);
  if (!r.ok) throw new Error(JSON.stringify(r.rejection));
};
const undo = (store: WorkbookDocumentStore) => expect(store.undo().ok).toBe(true);
const redo = (store: WorkbookDocumentStore) => expect(store.redo().ok).toBe(true);

/** The text of every part of a file. */
const allText = (bytes: Uint8Array): string =>
  Object.values(unzipSync(bytes))
    .map((part) => strFromU8(part))
    .join('\n');

const items = (pkg: XlsxPackage) => sharedStringItems(pkg, workbookIndex(pkg)!);
const forms = (list: readonly Element[]) => list.map((item) => canonicalForm(item));

function cellOf(pkg: XlsxPackage, ref: string, sheet = 'S'): Element | undefined {
  const part = xmlPartOf(pkg, sheetByName(workbookIndex(pkg)!, sheet)!.partName)!;
  for (const cell of sheetIndex(part).cells.values())
    if (attr(cell.el, 'r') === ref) return cell.el;
  return undefined;
}
/** The text of a shared string cell, from its stored index. */
function shown(pkg: XlsxPackage, ref: string, sheet = 'S'): string | undefined {
  const cell = cellOf(pkg, ref, sheet);
  if (attr(cell, 't') !== 's') return undefined;
  return textOf(items(pkg)[Number(textOf(child(cell, 'x:v')))]);
}
const counts = (pkg: XlsxPackage) => {
  const root = xmlPartOf(pkg, SST)!.root;
  return [attr(root, 'count'), attr(root, 'uniqueCount'), String(children(root, 'x:si').length)];
};

/** Saves both ways, checks that they agree and lose nothing, and reopens the file. */
function saved(store: WorkbookDocumentStore): { bytes: Uint8Array; pkg: XlsxPackage } {
  const live = store.package;
  const before = items(live);
  const bytes = saveXlsx(store.saveCopy());
  const steps = saveXlsxSteps(store.saveCopy());
  let next = steps.next();
  while (!next.done) next = steps.next();
  expect(next.value).toEqual(bytes);
  // The save reads the live package and changes nothing in it.
  expect(store.package).toBe(live);
  expect(items(store.package)).toBe(before);
  const oracles = workbookOracles(live);
  expect(oracles.changedParts).toEqual([]);
  return { bytes, pkg: read(bytes) };
}

describe('text that no cell names after an edit', () => {
  test('an overwrite, its undo and another edit save without the typed text', () => {
    const store = opened();
    const original = forms(items(store.package));
    run(store, text('G27', MARKER));
    expect(allText(saved(store).bytes)).toContain(MARKER);
    undo(store);
    run(store, put('H27', { type: 'number', value: 6 }));
    const { bytes, pkg } = saved(store);
    expect(allText(bytes)).not.toContain(MARKER);
    expect(shown(pkg, 'G27')).toBe('previous');
    expect(forms(items(pkg))).toEqual(original);
    expect(counts(pkg)).toEqual(['5', '6', '6']);
    // The live table still holds the item.
    expect(items(store.package)).toHaveLength(ORIGINAL_ITEMS + 1);
  });

  for (const [label, last] of [
    ['a number', put('G27', { type: 'number', value: 1 })],
    ['a text of the file', text('G27', 'other')],
    ['no value', put('G27', { type: 'empty' })],
    ['a clear of the range', { op: 'clearValues', sheet: 'S', ref: 'G27:H27' }],
    ['a delete of the row', { op: 'deleteRows', sheet: 'S', start: 27, count: 1 }],
    ['a delete of the sheet', { op: 'deleteSheet', sheet: 'S' }],
  ] as [string, WorkbookOp][])
    test(`typed text that is replaced with ${label} is not in the file`, () => {
      const store = opened();
      const original = forms(items(store.package));
      run(store, text('G27', MARKER));
      run(store, last);
      const { bytes, pkg } = saved(store);
      expect(allText(bytes)).not.toContain(MARKER);
      expect(forms(items(pkg))).toEqual(original);
      expect(counts(pkg)[1]).toBe('6');
    });

  test('an overwrite of typed text keeps the new text at its index', () => {
    const store = opened();
    run(store, text('G27', MARKER));
    run(store, text('G27', 'final'), text('A2', 'later', 'T'));
    const cells = canonicalForm(cellOf(store.package, 'G27')!);
    const { bytes, pkg } = saved(store);
    expect(allText(bytes)).not.toContain(MARKER);
    // The unused item before the used ones is empty, so no stored index moves.
    expect(canonicalForm(cellOf(pkg, 'G27')!)).toBe(cells);
    expect(
      items(pkg)
        .map((item) => textOf(item))
        .slice(ORIGINAL_ITEMS)
    ).toEqual(['', 'final', 'later']);
    expect([shown(pkg, 'G27'), shown(pkg, 'A2', 'T')]).toEqual(['final', 'later']);
    expect(counts(pkg)).toEqual(['6', '9', '9']);
  });

  test('a batch of cells and its undo save without the typed texts', () => {
    const store = opened();
    run(store, text('A5', `${MARKER}-a`), text('B5', `${MARKER}-b`), text('C5', `${MARKER}-c`));
    undo(store);
    run(store, text('A6', 'kept'));
    const { bytes, pkg } = saved(store);
    expect(allText(bytes)).not.toContain(MARKER);
    expect(shown(pkg, 'A6')).toBe('kept');
  });

  test('one cell that names the text is enough to keep it', () => {
    const store = opened();
    run(store, text('G27', MARKER), text('B9', MARKER, 'T'));
    run(store, put('G27', { type: 'empty' }));
    const { pkg } = saved(store);
    expect(shown(pkg, 'B9', 'T')).toBe(MARKER);
    expect(counts(pkg)[1]).toBe('7');
  });
});

describe('the history and the file after such a save', () => {
  test('a redo after the save shows the text again, and the next save holds it', () => {
    const store = opened();
    run(store, text('G27', MARKER));
    run(store, text('A2', 'second'));
    undo(store);
    undo(store);
    expect(allText(saved(store).bytes)).not.toContain(MARKER);
    redo(store);
    expect(shown(store.package, 'G27')).toBe(MARKER);
    const one = saved(store);
    expect(shown(one.pkg, 'G27')).toBe(MARKER);
    expect(allText(one.bytes)).not.toContain('second');
    redo(store);
    expect(shown(saved(store).pkg, 'A2')).toBe('second');
    undo(store);
    undo(store);
    expect(shown(saved(store).pkg, 'G27')).toBe('previous');
  });

  test('a text typed again after its undo uses its item', () => {
    const store = opened();
    run(store, text('G27', MARKER));
    undo(store);
    run(store, text('A2', MARKER));
    expect(items(store.package)).toHaveLength(ORIGINAL_ITEMS + 1);
    expect(shown(saved(store).pkg, 'A2')).toBe(MARKER);
  });

  test('the reopened file takes edits, and its items stay', () => {
    const store = opened();
    run(store, text('G27', MARKER));
    run(store, text('G27', 'final'));
    const again = new WorkbookDocumentStore(saved(store).pkg);
    const before = forms(items(again.package));
    run(again, text('A2', 'typed'));
    run(again, text('A3', 'last'));
    undo(again);
    const { pkg } = saved(again);
    expect(forms(items(pkg)).slice(0, before.length)).toEqual(before);
    expect([shown(pkg, 'G27'), shown(pkg, 'A2'), shown(pkg, 'B1')]).toEqual([
      'final',
      'typed',
      'bold plain',
    ]);
  });

  test('a save with no unused text makes no new item list', () => {
    const store = new WorkbookDocumentStore(read(saveXlsx(opened().package)));
    expect(applySaveRules(store.package)).toBe(store.package);
    run(store, text('G27', 'final'));
    const live = xmlPartOf(store.package, SST)!;
    const kept = xmlPartOf(applySaveRules(store.package), SST)!;
    expect(kept.root.children).toBe(live.root.children);
  });
});

describe('a table that the session made', () => {
  const BARE: FixtureWorkbook = { sheets: [{ name: 'S', rows: row(1, [c('A1', 1)]) }] };

  test('the undo of the first text removes the table', () => {
    const store = opened(BARE);
    run(store, text('A1', MARKER));
    undo(store);
    run(store, put('B1', { type: 'number', value: 2 }));
    const { bytes, pkg } = saved(store);
    expect(allText(bytes)).not.toContain(MARKER);
    expect(pkg.parts.has(SST)).toBe(false);
  });

  test('an overwrite of the only text leaves an empty table', () => {
    const store = opened(BARE);
    run(store, text('A1', MARKER));
    run(store, put('A1', { type: 'number', value: 2 }));
    const { bytes, pkg } = saved(store);
    expect(allText(bytes)).not.toContain(MARKER);
    expect(items(pkg)).toHaveLength(0);
    const again = new WorkbookDocumentStore(pkg);
    run(again, text('A1', 'next'));
    expect(shown(saved(again).pkg, 'A1')).toBe('next');
  });
});

describe('content of the opened file', () => {
  const X = 'urn:example:extra';
  const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
  /** The book with other content in the table, and `rows` before row 27 of `S`. */
  const withContent = (tail: string, rows = ''): XlsxPackage => {
    const files = unzipSync(buildXlsx(BOOK));
    const edit = (name: string, change: (xml: string) => string) => {
      files[name] = strToU8(change(strFromU8(files[name]!)));
    };
    edit('xl/sharedStrings.xml', (xml) =>
      xml
        .replace('<sst ', `<sst xmlns:e="${X}" xmlns:mc="${MC}" mc:Ignorable="e" e:note="kept" `)
        .replace('<si>', '<e:first/><si>')
        .replace('</sst>', `${tail}</sst>`)
    );
    if (rows)
      edit('xl/worksheets/sheet1.xml', (xml) => xml.replace('<row r="27"', `${rows}<row r="27"`));
    return read(zipSync(files));
  };

  for (const tail of [
    '<e:last/>',
    '<extLst><ext uri="{0}"><e:kept/></ext></extLst>',
    '<e:mid/><extLst><ext uri="{0}"><e:kept/></ext></extLst><e:last/>',
  ])
    test(`other elements of the table keep their places: ${tail}`, () => {
      const pkg = withContent(tail);
      const original = canonicalForm(xmlPartOf(applySaveRules(pkg), SST)!.root);
      const store = new WorkbookDocumentStore(pkg);
      run(store, text('G27', MARKER));
      undo(store);
      expect(canonicalForm(xmlPartOf(saved(store).pkg, SST)!.root)).toBe(original);
      run(store, text('A9', 'unused'));
      run(store, text('A9', 'final'));
      const again = saved(store);
      expect(allText(again.bytes)).not.toContain(MARKER);
      expect(shown(again.pkg, 'A9')).toBe('final');
      const root = xmlPartOf(again.pkg, SST)!.root;
      const others = (el: Element) =>
        el.children.filter((n) => n.type === 'element' && n.local !== 'si').map(canonicalForm);
      expect(others(root)).toEqual(others(xmlPartOf(pkg, SST)!.root));
    });

  // Each cell names the index after the last item of the file. The first text takes that index.
  // `mc:AlternateContent` can wrap a cell or a row (ECMA-376 Part 3, 7.5).
  const wrap = (xml: string) =>
    `<mc:AlternateContent xmlns:mc="${MC}"><mc:Choice xmlns:e="${X}" Requires="e">${xml}` +
    '</mc:Choice><mc:Fallback/></mc:AlternateContent>';
  const past = s('A2', ORIGINAL_ITEMS);
  for (const [label, rows] of [
    ['a cell', `<row r="2">${past}</row>`],
    ['a wrapped cell', `<row r="2">${wrap(past)}</row>`],
    ['a cell of a wrapped row', wrap(`<row r="2">${past}</row>`)],
  ] as const)
    test(`an item that ${label} of the file names stays after an undo`, () => {
      const opened = withContent('', rows);
      const store = new WorkbookDocumentStore(opened);
      // The other sheet takes the edits: wrapped content refuses the edits of its own sheet.
      run(store, text('A5', 'named', 'T'));
      run(store, text('A6', MARKER, 'T'));
      undo(store);
      undo(store);
      const { bytes, pkg } = saved(store);
      expect(items(pkg)).toHaveLength(ORIGINAL_ITEMS + 1);
      expect(textOf(items(pkg)[ORIGINAL_ITEMS])).toBe('named');
      expect(allText(bytes)).not.toContain(MARKER);
      // The sheet keeps its wrapper and its stored index.
      const sheet = (from: XlsxPackage) =>
        canonicalForm(xmlPartOf(from, sheetByName(workbookIndex(from)!, 'S')!.partName)!.root);
      expect(sheet(pkg)).toBe(sheet(opened));
    });

  test('a table with an order that is not proven refuses the text and saves as it was', () => {
    const wrapped =
      '<mc:AlternateContent><mc:Choice Requires="e"><si><t>x</t></si></mc:Choice>' +
      '<mc:Fallback/></mc:AlternateContent>';
    const pkg = withContent(wrapped);
    const store = new WorkbookDocumentStore(pkg);
    const r = store.transact([text('G27', MARKER)]);
    expect(r.ok ? 'accepted' : r.rejection.code).toBe('unsupported-package');
    expect(store.package).toBe(pkg);
    run(store, put('H27', { type: 'number', value: 6 }));
    const { bytes, pkg: again } = saved(store);
    expect(allText(bytes)).not.toContain(MARKER);
    expect(canonicalForm(xmlPartOf(again, SST)!.root)).toBe(
      canonicalForm(xmlPartOf(applySaveRules(pkg), SST)!.root)
    );
  });
});
