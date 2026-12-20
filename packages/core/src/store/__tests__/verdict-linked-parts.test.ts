// The verdict memo of the structure check (`sheet-verdicts.ts`) and the scan of the parts that a
// drawing links to (`drawing-links.ts`). A sheet whose part, relationships and linked drawing
// are the same objects reuses its verdict only while every part that the deep scan looked up is
// the same too. A Drawings part (ECMA-376 Part 1, 12.3.8) can relate to a part that the engine
// does not model, and that part can name the edited sheet.

import { describe, expect, test } from 'bun:test';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { readXlsx, type PackagePart, type XlsxPackage } from '../package/package.ts';
import { structureBlocker } from '../structure/structure.ts';
import { workProbeTestRecorder } from '../work-probe.ts';

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG_RELS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const ITEM = '/xl/custom/item1.xml';
const ITEM_RELS = '/xl/custom/_rels/item1.xml.rels';
const enc = (text: string) => new TextEncoder().encode(text);
const rels = (target: string) =>
  `<Relationships xmlns="${PKG_RELS}"><Relationship Id="rId1" Type="${REL}/customXml" Target="${target}"/></Relationships>`;

/**
 * Sheets `S` and `T`. The drawing of `T` relates to `item1.xml`, which holds no sheet name. With
 * `deeper`, `item1.xml` relates to `item2.xml`, which holds that text.
 */
function open(deeper?: string): XlsxPackage {
  const read = readXlsx(
    buildXlsx({
      sheets: [
        { name: 'S', rows: row(1, [c('A1', 1)]) },
        { name: 'T', rows: row(1, [c('A1', 1)]), drawing: { anchors: '' } },
      ],
      extraParts: [
        ['/xl/drawings/_rels/drawing2.xml.rels', '', enc(rels('../custom/item1.xml'))],
        [ITEM, '', enc('<d/>')],
        ...(deeper === undefined
          ? []
          : ([
              [ITEM_RELS, '', enc(rels('item2.xml'))],
              ['/xl/custom/item2.xml', '', enc(deeper)],
            ] as const)),
      ],
    })
  );
  if (!read.ok) throw new Error('the generated workbook does not open');
  return read.pkg;
}

/** `pkg` with the part `name` set to `text`, or removed when `text` is undefined. */
function withText(pkg: XlsxPackage, name: string, text: string | undefined): XlsxPackage {
  const parts = new Map(pkg.parts);
  if (text === undefined) parts.delete(name);
  else parts.set(name, { kind: 'binary', partName: name, bytes: enc(text) } as PackagePart);
  return { parts };
}

const work = workProbeTestRecorder();
const kindOf = (pkg: XlsxPackage) => structureBlocker(pkg, 'S')?.about?.kind;

describe('a reused verdict and the parts that a drawing links to', () => {
  test('a linked part that now names the edited sheet refuses the edit', () => {
    const pkg = open();
    expect(kindOf(pkg)).toBeUndefined();
    work.reset();
    expect(kindOf(withText(pkg, ITEM, '<d>S!A1</d>'))).toBe('linked-content');
    // `S` reuses its verdict. `T` keeps its part, relationships and drawing, and is checked again.
    expect(work.snapshot()).toMatchObject({ structureSheetReuses: 1, structureSheetVisits: 1 });
  });

  test('a part one link further that names the sheet refuses the edit', () => {
    const pkg = open();
    expect(kindOf(pkg)).toBeUndefined();
    // The relationships part and the part one link further, as the reader reads them: the
    // relationships part is XML, so the scan reads it and finds the name in `item2.xml`.
    const source = open('<d>S!A1</d>');
    const parts = new Map(pkg.parts);
    for (const name of [ITEM_RELS, '/xl/custom/item2.xml'])
      parts.set(name, source.parts.get(name)!);
    expect(kindOf({ parts })).toBe('linked-content');
    // A relationships part that the scan cannot read refuses too, as content that it cannot check.
    expect(kindOf(withText(pkg, ITEM_RELS, rels('item2.xml')))).toBe('unchecked-link');
  });

  test('a linked part that is gone refuses the edit, as content that cannot be checked', () => {
    const pkg = open();
    expect(kindOf(pkg)).toBeUndefined();
    expect(kindOf(withText(pkg, ITEM, undefined))).toBe('unchecked-link');
  });

  test('an edit of another part reuses both verdicts', () => {
    const pkg = open();
    expect(kindOf(pkg)).toBeUndefined();
    work.reset();
    expect(kindOf(withText(pkg, '/xl/custom/other.xml', '<d>S!A1</d>'))).toBeUndefined();
    expect(work.snapshot()).toMatchObject({ structureSheetReuses: 2, structureSheetVisits: 0 });
  });
});
