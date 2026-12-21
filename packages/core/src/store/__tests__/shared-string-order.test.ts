// An x:c/x:v indexes only x:si items (ECMA-376 Part 1, 18.3.1.96 and 18.4.8).
// Ignorable elements can have the same local names (Part 3, 7.2 and 9.2).
import { describe, expect, test } from 'bun:test';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { workProbeTestRecorder } from '../work-probe.ts';
import { NS } from '../package/namespaces.ts';
import { readXlsx, xmlPartOf, type XlsxPackage } from '../package/package.ts';
import { attr, child, textOf } from '../package/query.ts';
import { parseXmlPart } from '../package/tree.ts';
import { saveXlsx } from '../package-write/save.ts';
import { serializeXmlPart } from '../package-write/serialize.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import type { WorkbookOp } from '../store/ops.ts';
import { cellKey, sheetIndex } from '../workbook/sheet-index.ts';
import { sharedStringItems, workbookIndex } from '../workbook/workbook-index.ts';

const NAME = '/xl/sharedStrings.xml';
const EXTRA = 'urn:example:optional';
const EXT = '<extLst><ext uri="urn:example:extension"><extra:kept/></ext></extLst>';
const set = (ref: string, value: string): WorkbookOp => ({
  op: 'setCellValue',
  sheet: 'S',
  ref,
  value: { type: 'string', value },
});

function open(bytes: Uint8Array) {
  const r = readXlsx(bytes);
  if (!r.ok) throw new Error(r.error.reason);
  return r.pkg;
}

function source(before: string, between = '', after = '', attributes = ''): XlsxPackage {
  const pkg = open(
    buildXlsx({
      sheets: [{ name: 'S', rows: row(1, [c('A1', 0, { t: 's' }), c('B1', 1, { t: 's' })]) }],
      strings: ['red', 'green'],
    })
  );
  const xml =
    `<sst xmlns="${NS.x}" xmlns:mc="${NS.mc}" xmlns:extra="${EXTRA}" xmlns:b="urn:other" xmlns:same="${EXTRA}" mc:Ignorable="extra b" ` +
    `count="2" uniqueCount="2" ${attributes}>${before}<si><t>red</t></si>${between}` +
    `<si><t>green</t></si>${after}</sst>`;
  const parsed = parseXmlPart(NAME, xml);
  if (!parsed.ok) throw new Error(parsed.reason);
  const parts = new Map(pkg.parts);
  parts.set(NAME, { kind: 'xml', partName: NAME, xml: parsed.part });
  return { parts };
}

function rowValues(pkg: XlsxPackage) {
  const index = workbookIndex(pkg)!;
  const cells = sheetIndex(xmlPartOf(pkg, index.sheets[0]!.partName)!).cells;
  const items = sharedStringItems(pkg, index);
  return Array.from({ length: 5 }, (_, i) => {
    const cell = cells.get(cellKey(0, i))?.el;
    if (!cell) return null;
    expect(attr(cell, 't')).toBe('s');
    return textOf(items[Number(textOf(child(cell, 'x:v')))]);
  });
}

describe('adding a shared string preserves every earlier index', () => {
  for (const [label, before, between, after] of [
    ['foreign extension before the first item', '<extra:extLst/>', '', ''],
    ['foreign extension between items', '', '<extra:extLst/>', EXT],
    ['foreign item and a real extension', '<extra:si/>', '<extra:note/>', EXT],
    ['real extension and trailing foreign element', '', '', EXT + '<extra:extLst/>'],
  ] as const) {
    test(label, () => {
      const start = source(before, between, after);
      const store = new WorkbookDocumentStore(start);
      const initial = ['red', 'green', null, null, null];
      expect(rowValues(start)).toEqual(initial);
      expect(store.transact([set('C1', 'blue')]).ok).toBe(true);
      const next = ['red', 'green', 'blue', null, null];
      expect(rowValues(store.package)).toEqual(next);
      expect(rowValues(open(saveXlsx(store.package)))).toEqual(next);
      expect(store.transact([set('D1', 'green'), set('E1', 'gold')]).ok).toBe(true);
      const final = ['red', 'green', 'blue', 'green', 'gold'];
      expect(rowValues(store.package)).toEqual(final);
      expect(store.undo().ok).toBe(true);
      expect(rowValues(store.package)).toEqual(next);
      expect(store.undo().ok).toBe(true);
      expect(rowValues(store.package)).toEqual(initial);
      expect(store.redo().ok).toBe(true);
      expect(store.redo().ok).toBe(true);
      const reopened = open(saveXlsx(store.package));
      expect(rowValues(reopened)).toEqual(final);
      const part = xmlPartOf(reopened, NAME)!;
      expect(attr(part.root, 'count')).toBe('5');
      expect(attr(part.root, 'uniqueCount')).toBe('4');
      const xml = serializeXmlPart(part);
      for (const marker of [before, between, after]) if (marker) expect(xml).toContain(marker);
      if (after.includes(EXT)) expect(xml.indexOf(EXT)).toBeGreaterThan(xml.indexOf('gold'));
      expect(rowValues(start)).toEqual(initial);
    });
  }

  for (const [label, before, attributes] of [
    [
      'other local name',
      '<extra:note><extra:kept/></extra:note>',
      'mc:ProcessContent="extra:wrap"',
    ],
    ['other namespace', '<extra:wrap><extra:kept/></extra:wrap>', 'mc:ProcessContent="b:*"'],
    [
      'a prefix rebound on the child',
      '<extra:wrap xmlns:extra="urn:other"><extra:kept/></extra:wrap>',
      'mc:ProcessContent="extra:*"',
    ],
  ] as const) {
    test(`an unrelated process-content name leaves the order provable: ${label}`, () => {
      const start = source(before, '', '', attributes);
      const store = new WorkbookDocumentStore(start);
      expect(store.transact([set('C1', 'blue'), set('D1', 'red')]).ok).toBe(true);
      expect(rowValues(open(saveXlsx(store.package)))).toEqual([
        'red',
        'green',
        'blue',
        'red',
        null,
      ]);
    });
  }

  test('an unresolved item order does not hide a changed reference count', () => {
    const choice =
      '<mc:AlternateContent><mc:Choice Requires="extra"><extra:meta/></mc:Choice><mc:Fallback/></mc:AlternateContent>';
    const store = new WorkbookDocumentStore(source('', '', choice));
    expect(store.transact([{ op: 'clearValues', sheet: 'S', ref: 'A1' }]).ok).toBe(true);
    const saved = open(saveXlsx(store.package));
    const sst = xmlPartOf(saved, NAME)!.root;
    expect(attr(sst, 'count')).toBe('1');
    expect(attr(sst, 'uniqueCount')).toBe('2');
  });

  test('a refused index visits only the children through the first ambiguous item', () => {
    const choice =
      '<mc:AlternateContent><mc:Choice Requires="extra"><si><t>third</t></si></mc:Choice></mc:AlternateContent>';
    const work = workProbeTestRecorder();
    for (const [prefix, visits] of [
      ['', 1],
      ['<extra:note/><extra:note/><extra:note/>', 4],
    ] as const) {
      const start = source(prefix + choice);
      const store = new WorkbookDocumentStore(start);
      work.reset();
      try {
        const result = store.transact([set('C1', 'blue')]);
        expect(result.ok ? 'accepted' : result.rejection.code).toBe('unsupported-package');
        expect(work.snapshot()).toMatchObject({
          sharedStringIndexBuilds: 1,
          sharedStringIndexItems: visits,
        });
        expect(store.package).toBe(start);
      } finally {
        work.reset();
      }
    }
  });

  test('a second edit cannot reuse a partial index from a refused edit', () => {
    // The first x:si precedes a choice that can change the index of the next item
    // (ECMA-376 Part 1, 18.4.8, CT_Rst, and Part 3, 7.5).
    const choice =
      '<mc:AlternateContent><mc:Choice Requires="extra"><si><t>more</t></si></mc:Choice><mc:Fallback/></mc:AlternateContent>';
    const start = source('', choice);
    const store = new WorkbookDocumentStore(start);
    for (const text of ['blue', 'red', 'green']) {
      const result = store.transact([set('C1', text)]);
      expect(result.ok ? 'accepted' : result.rejection.code).toBe('unsupported-package');
      expect(store.package).toBe(start);
    }
    expect(store.undo().ok).toBe(false);
  });

  for (const [label, before, between, attributes] of [
    [
      'a prefix alias',
      '<extra:wrap><si><t>more</t></si></extra:wrap>',
      '',
      'mc:ProcessContent="same:wrap"',
    ],
    [
      'a wildcard on the child',
      '<extra:wrap mc:ProcessContent="extra:*"><si><t>more</t></si></extra:wrap>',
      '',
      '',
    ],
    ['a native extension before an item', '', EXT, ''],
    ['two native extensions', '', EXT + EXT, ''],
    [
      'a wrapper that can contribute an item',
      '<extra:wrap><si><t>more</t></si></extra:wrap>',
      '',
      'mc:ProcessContent="extra:wrap"',
    ],
    [
      'a choice of items',
      '<mc:AlternateContent><mc:Choice Requires="extra"><si><t>more</t></si></mc:Choice><mc:Fallback/></mc:AlternateContent>',
      '',
      '',
    ],
  ] as const) {
    test(`refuses an ambiguous order due to ${label}`, () => {
      const start = source(before, between, '', attributes);
      const store = new WorkbookDocumentStore(start);
      const result = store.transact([set('C1', 'blue'), set('D1', 'green')]);
      expect(result.ok ? 'accepted' : result.rejection.code).toBe('unsupported-package');
      expect(store.package).toBe(start);
      expect(store.undo().ok).toBe(false);
    });
  }
});
