// What a drawing reaches through its relationships, for the refusals of a structural edit and a
// sheet rename or move (change `workbook-diagrams`, task 1.4; `structure/drawing-links.ts`). An
// opaque part or target that can name the edited sheet refuses the edit, whatever its
// relationship type. Content that holds no reference, or that the scan reads and finds no name
// in, refuses nothing. The workbooks hold no chart, which would refuse every such edit, except in
// the sheet move cases at the end: a move refuses only for a chart range across sheets.

import { describe, expect, test } from 'bun:test';
import {
  chartSpace,
  relsXml,
  salesBars,
  twoCell,
  PREVIEW_RELS,
  PREVIEW_TYPES,
  type Rel,
} from '../../../../../scripts/fixtures/drawing-preview-cases.ts';
import { c, row, type FixtureWorkbook } from '../../../../../scripts/fixtures/builder.ts';
import { packageFingerprints, readXlsx, xmlPartOf, type PackagePart } from '../package/package.ts';
import { saveXlsx } from '../package-write/save.ts';
import { serializeXmlPart } from '../package-write/serialize.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import type { WorkbookOp } from '../store/ops.ts';
import { MAX_LINK_DEPTH, MAX_LINK_EDGES, opaqueLinkHit } from '../structure/drawing-links.ts';
import { open, valueOf } from './structure-helpers.ts';
import { mentionScanWork } from '../structure/blockers.ts';
import { drawingRefWork } from '../structure/drawing.ts';

const enc = new TextEncoder();
const HYPERLINK = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink';
const SHEETS = ['Data', 'Other', 'Third'] as const;

const shape = twoCell(
  [1, 1],
  [3, 4],
  '<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="2" name="Shape 2"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp>'
);

type Extra = readonly [string, string, Uint8Array, string?];

/** `Data`, `Other`, and `Third`; the sheet `on` holds a drawing with `rels` and `parts`. */
function linked(
  rels: readonly Rel[],
  parts: readonly Extra[] = [],
  on: (typeof SHEETS)[number] = 'Other'
): FixtureWorkbook {
  const n = SHEETS.indexOf(on) + 1;
  return {
    sheets: SHEETS.map((name) => ({
      name,
      rows: row(1, [c('A1', 1)]) + row(5, [c('A5', 5)]),
      ...(name === on ? { drawing: { anchors: shape } } : {}),
    })),
    extraParts: [[`/xl/drawings/_rels/drawing${n}.xml.rels`, '', relsXml(rels)], ...parts],
  };
}

/** An XML part of an unknown kind with `text` in it. */
const opaque = (name: string, text: string): Extra => [
  `/xl/custom/${name}`,
  '',
  enc.encode(`<u:item xmlns:u="urn:example:unknown"><u:ref>${text}</u:ref></u:item>`),
];

const unknown = (id: string, target: string, external = false): Rel => [
  id,
  PREVIEW_RELS.unknown,
  target,
  external,
];

const ROWS = (sheet: string): WorkbookOp => ({ op: 'insertRows', sheet, start: 2, count: 1 });
const COLS = (sheet: string): WorkbookOp => ({ op: 'deleteColumns', sheet, start: 2, count: 1 });
const RENAME = (sheet: string): WorkbookOp => ({ op: 'renameSheet', sheet, name: 'Renamed' });
const MOVE = (sheet: string): WorkbookOp => ({ op: 'moveSheet', sheet, index: 2 });

/** Apply `op`. A refusal leaves the package and the revision as they were. */
function attempt(wb: FixtureWorkbook, op: WorkbookOp) {
  const store = new WorkbookDocumentStore(open(wb));
  const before = store.package;
  const r = store.transact([op]);
  if (!r.ok) {
    expect(store.package).toBe(before);
    expect(store.revision).toBe(0);
  }
  return { store, before, r };
}

const refused = (wb: FixtureWorkbook, op: WorkbookOp, subject?: string) => {
  const { r } = attempt(wb, op);
  expect(r.ok).toBe(false);
  if (!r.ok && subject) expect(r.rejection.subject).toContain(subject);
};

/** The op goes through, and the drawing and its linked parts stay as they were. */
const allowed = (wb: FixtureWorkbook, op: WorkbookOp) => {
  const { store, before, r } = attempt(wb, op);
  expect(r.ok).toBe(true);
  const kept = (pkg: typeof before) =>
    [...packageFingerprints(pkg)].filter(([name]) => /\/(drawings\/_rels|custom)\//.test(name));
  expect(kept(store.package)).toEqual(kept(before));
};

describe('an opaque part that a drawing of another sheet relates to', () => {
  test('refuses an edit of the sheet that it names, of any relationship type', () => {
    const wb = linked([unknown('rId1', '../custom/item1.xml')], [opaque('item1.xml', 'Data!$A$5')]);
    for (const op of [ROWS('Data'), COLS('Data'), RENAME('Data')])
      refused(wb, op, '/xl/custom/item1.xml');
    // A move keeps every sheet name, so a reference to one sheet stays valid.
    allowed(wb, MOVE('Data'));
  });

  test('refuses a sheet move when it names a range across sheets', () => {
    const wb = linked(
      [unknown('rId1', '../custom/item1.xml')],
      [opaque('item1.xml', 'Data:Third!A5')]
    );
    refused(wb, { op: 'moveSheet', sheet: 'Third', index: 0 }, '/xl/custom/item1.xml');
  });

  test('refuses nothing for a sheet that it does not name', () => {
    const wb = linked([unknown('rId1', '../custom/item1.xml')], [opaque('item1.xml', 'Data!$A$5')]);
    for (const op of [ROWS('Third'), COLS('Third'), RENAME('Third')]) allowed(wb, op);
  });

  test('refuses nothing when the scan reads it and finds no sheet name', () => {
    const wb = linked([unknown('rId1', '../custom/item1.xml')], [opaque('item1.xml', 'A5 plain')]);
    for (const op of [ROWS('Data'), COLS('Data'), RENAME('Data'), MOVE('Data')]) allowed(wb, op);
  });

  test('refuses every edit when it is not text that the scan can read', () => {
    const wb = linked(
      [unknown('rId1', '../custom/item1.bin')],
      [['/xl/custom/item1.bin', 'application/octet-stream', new Uint8Array([0, 1, 2, 255])]]
    );
    for (const sheet of SHEETS) refused(wb, ROWS(sheet), '/xl/custom/item1.bin');
  });

  test('refuses a target that the reader drops or that names no part', () => {
    refused(linked([unknown('rId1', '../custom/missing.xml')]), ROWS('Data'), 'missing.xml');
    refused(linked([unknown('rId1', '../../../../outside.xml')]), ROWS('Data'), 'outside.xml');
    refused(linked([unknown('rId1', '')]), ROWS('Data'));
  });

  test('follows the relationships of an opaque part to the part that names the sheet', () => {
    const wb = linked(
      [unknown('rId1', '../custom/item1.xml')],
      [
        opaque('item1.xml', 'no name'),
        ['/xl/custom/_rels/item1.xml.rels', '', relsXml([unknown('rId1', 'item2.xml')])],
        opaque('item2.xml', "'Data'!A5"),
      ]
    );
    refused(wb, ROWS('Data'), '/xl/custom/item2.xml');
    allowed(wb, ROWS('Third'));
  });

  test('refuses a chain longer than the depth limit, and reads a shorter one', () => {
    const chain = (length: number): FixtureWorkbook => {
      const parts: Extra[] = [];
      for (let i = 1; i <= length; i += 1) {
        parts.push(opaque(`item${i}.xml`, 'no name'));
        if (i < length)
          parts.push([
            `/xl/custom/_rels/item${i}.xml.rels`,
            '',
            relsXml([unknown('rId1', `item${i + 1}.xml`)]),
          ]);
      }
      return linked([unknown('rId1', '../custom/item1.xml')], parts);
    };
    allowed(chain(MAX_LINK_DEPTH), ROWS('Data'));
    refused(chain(MAX_LINK_DEPTH + 1), ROWS('Data'), `item${MAX_LINK_DEPTH}.xml`);
  });

  test('reads an external target as text, also with percent escapes', () => {
    refused(linked([unknown('rId1', 'https://example.invalid/Data!A5', true)]), ROWS('Data'));
    refused(linked([unknown('rId1', 'https://example.invalid/%44ata!A5', true)]), ROWS('Data'));
    allowed(linked([unknown('rId1', 'https://example.invalid/report', true)]), ROWS('Data'));
  });
});

describe('a hyperlink of a drawing', () => {
  test('on another sheet, refuses an edit of the sheet that its location names', () => {
    refused(linked([['rId1', HYPERLINK, '#Data!A5', true]]), ROWS('Data'));
    refused(linked([['rId1', HYPERLINK, '#%44ata!A5', true]]), RENAME('Data'));
    refused(linked([['rId1', HYPERLINK, '#Data!A5']]), ROWS('Data'));
  });

  test('is found by the scan itself, with its location as the subject', () => {
    const pkg = open(linked([['rId1', HYPERLINK, '#Data!A5', true]]));
    const scan = (needle: string) => ({
      part: () => false,
      text: (t: string) => t.includes(needle),
    });
    expect(opaqueLinkHit(pkg, '/xl/drawings/drawing2.xml', scan('Data!'))).toBe(
      '#Data!A5 (/xl/drawings/drawing2.xml)'
    );
    expect(opaqueLinkHit(pkg, '/xl/drawings/drawing2.xml', scan('Third!'))).toBeUndefined();
  });

  test('on another sheet, refuses nothing for a location on its own sheet or a web address', () => {
    allowed(linked([['rId1', HYPERLINK, '#A5', true]]), ROWS('Data'));
    allowed(linked([['rId1', HYPERLINK, '#Third!A5', true]]), ROWS('Data'));
    allowed(linked([['rId1', HYPERLINK, 'https://example.invalid/page#part', true]]), ROWS('Data'));
  });

  test('on the edited sheet, refuses an edit for any location, and not for a web address', () => {
    refused(linked([['rId1', HYPERLINK, '#A5', true]], [], 'Data'), ROWS('Data'), '#A5');
    refused(linked([['rId1', HYPERLINK, '#Third!A5', true]], [], 'Data'), COLS('Data'));
    allowed(
      linked([['rId1', HYPERLINK, 'https://example.invalid/', true]], [], 'Data'),
      ROWS('Data')
    );
  });
});

describe('content that holds no reference', () => {
  test('an image and the diagram parts refuse nothing on another sheet, whatever their text', () => {
    const model = enc.encode(
      '<dgm:dataModel xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><dgm:ptLst><dgm:pt modelId="1"><dgm:t><a:bodyPr/><a:p><a:r><a:t>Data!A5</a:t></a:r></a:p></dgm:t></dgm:pt></dgm:ptLst></dgm:dataModel>'
    );
    const wb = linked(
      [
        [
          'rId1',
          'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
          '../media/image1.png',
        ],
        ['rId2', PREVIEW_RELS.diagramData, '../diagrams/data1.xml'],
      ],
      [
        ['/xl/media/image1.png', 'image/png', new Uint8Array([0x89, 0x50, 0x4e, 0x47])],
        ['/xl/diagrams/data1.xml', PREVIEW_TYPES.diagramData, model],
      ]
    );
    for (const op of [ROWS('Data'), RENAME('Data'), MOVE('Data')]) allowed(wb, op);
  });

  test('a part on the edited sheet of an unknown type still refuses, also with no sheet name', () => {
    const wb = linked(
      [unknown('rId1', '../custom/item1.xml')],
      [opaque('item1.xml', 'A5 plain')],
      'Data'
    );
    refused(wb, ROWS('Data'), '/xl/custom/item1.xml');
  });
});

describe('relationships that share an id or a target', () => {
  test('a relationship whose id is not valid is still read, and refuses', () => {
    const parts = [opaque('a.xml', 'no name')];
    for (const id of ['1rid', 'r Id', '\u00a0rId1'])
      refused(linked([unknown(id, '../custom/a.xml')], parts), ROWS('Data'), '../custom/a.xml');
    allowed(linked([unknown('  rId1 ', '../custom/a.xml')], parts), ROWS('Data'));
  });

  test('two relationships with one id are two targets: either order refuses', () => {
    const parts = [opaque('a.xml', 'no name'), opaque('b.xml', 'Data!$A$5')];
    const a = unknown('rId1', '../custom/a.xml');
    const b = unknown('rId1', '../custom/b.xml');
    for (const rels of [
      [a, b],
      [b, a],
    ]) {
      refused(linked(rels, parts), ROWS('Data'), '/xl/custom/b.xml');
      refused(linked(rels, parts), RENAME('Data'), '/xl/custom/b.xml');
      allowed(linked(rels, parts), ROWS('Third'));
    }
  });

  test('a second relationship with one id that names no part refuses', () => {
    const rels = [unknown('rId1', '../custom/a.xml'), unknown('rId1', '../../../../outside.xml')];
    refused(linked(rels, [opaque('a.xml', 'no name')]), ROWS('Data'), 'outside.xml');
  });

  test('many relationships to one part read it once, and the edge limit refuses past it', () => {
    class Counted extends Map<string, PackagePart> {
      reads = 0;
      override get(key: string) {
        this.reads += 1;
        return super.get(key);
      }
    }
    const scan = { part: () => false, text: () => false };
    const reads = (n: number) => {
      const rels = Array.from({ length: n }, (_, i) => unknown(`rId${i}`, '../custom/a.xml'));
      const pkg = open(linked(rels, [opaque('a.xml', 'no name')]));
      const parts = new Counted(pkg.parts);
      const hit = opaqueLinkHit({ parts }, '/xl/drawings/drawing2.xml', scan);
      return { hit, reads: parts.reads };
    };
    const few = reads(8);
    const many = reads(128);
    expect([few.hit, many.hit]).toEqual([undefined, undefined]);
    // Linear: one lookup for each relationship and a few for each part read.
    expect(many.reads).toBeLessThanOrEqual(2 * 128 + 8);
    expect(reads(MAX_LINK_EDGES).hit).toBeUndefined();
    expect(reads(MAX_LINK_EDGES + 1).hit).toBe('/xl/drawings/drawing2.xml');
  });
});

describe('a relationship type that the engine does not know', () => {
  const FLOWCHART = 'urn:example:flowchart';
  const flowchart = (text: string, on: (typeof SHEETS)[number] = 'Other') =>
    linked([['rId1', FLOWCHART, '../custom/item1.xml']], [opaque('item1.xml', text)], on);

  test('refuses nothing on another sheet when its part names no sheet', () => {
    for (const op of [ROWS('Data'), RENAME('Data'), MOVE('Data')]) allowed(flowchart('plain'), op);
  });

  test('refuses when its part names the sheet, and on its own sheet', () => {
    refused(flowchart('Data!A5'), ROWS('Data'), '/xl/custom/item1.xml');
    refused(flowchart('Data!A5'), RENAME('Data'), '/xl/custom/item1.xml');
    refused(flowchart('plain', 'Data'), ROWS('Data'), '/xl/custom/item1.xml');
  });
});

describe('a web address with a fragment', () => {
  test('on the edited sheet refuses nothing, and a location there still refuses', () => {
    const web = linked(
      [['rId1', HYPERLINK, 'https://example.invalid/page#part', true]],
      [],
      'Data'
    );
    allowed(web, ROWS('Data'));
    allowed(web, RENAME('Data'));
    refused(linked([['rId1', HYPERLINK, '#A5', true]], [], 'Data'), ROWS('Data'), '#A5');
  });

  test('on another sheet refuses nothing when its fragment holds escapes', () => {
    const web = linked([['rId1', HYPERLINK, 'https://example.invalid/page#%44ata!A5', true]]);
    const remove: WorkbookOp = { op: 'deleteSheet', sheet: 'Data' };
    allowed(web, ROWS('Data'));
    allowed(web, RENAME('Data'));
    allowed(web, remove);
    // A location with the same escapes names the sheet.
    const place = linked([['rId1', HYPERLINK, '#%44ata!A5', true]]);
    for (const op of [ROWS('Data'), RENAME('Data'), remove]) refused(place, op, '#%44ata!A5');
  });

  test('as written with the sheet name, refuses through the scan of the relationships part', () => {
    // The scan of the workbook reads the relationships part text as written, as it did before.
    const web = linked([['rId1', HYPERLINK, 'https://example.invalid/page#Data!A5', true]]);
    refused(web, ROWS('Data'), '/xl/drawings/_rels/drawing2.xml.rels');
    refused(web, RENAME('Data'), '/xl/drawings/_rels/drawing2.xml.rels');
  });
});

describe('a sheet move or add under a chart range across sheets', () => {
  const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const chart = (
    formula: string,
    type: string = PREVIEW_RELS.chart,
    mime: string = PREVIEW_TYPES.chart
  ) =>
    linked(
      [['rId1', type, '../charts/chart1.xml']],
      [['/xl/charts/chart1.xml', mime, chartSpace(salesBars.replace('Data!$B$2:$B$5', formula))]]
    );
  const THIRD_FIRST: WorkbookOp = { op: 'moveSheet', sheet: 'Third', index: 0 };

  test('refuses a move that changes the sheets of the range', () => {
    refused(chart('Data:Third!$B$2:$B$5'), THIRD_FIRST, '/xl/charts/chart1.xml');
    refused(chart("'Data:Third'!$B$2:$B$5"), THIRD_FIRST, '/xl/charts/chart1.xml');
  });

  test('also when its content type or relationship type does not name a chart', () => {
    refused(chart('Data:Third!$B$2:$B$5', PREVIEW_RELS.chart, 'application/xml'), THIRD_FIRST);
    refused(chart('Data:Third!$B$2:$B$5', `${R}/unknownPart`), THIRD_FIRST);
  });

  test('allows a move when every range of the chart is on one sheet', () => {
    allowed(chart('Data!$B$2:$B$5'), THIRD_FIRST);
  });

  test('refuses a sheet added inside the sheet list, and allows one at either end', () => {
    const add = (index: number): WorkbookOp => ({ op: 'addSheet', name: 'Added', index });
    refused(chart('Data:Third!$B$2:$B$5'), add(1), '/xl/charts/chart1.xml');
    refused(chart('Data:Third!$B$2:$B$5'), add(2), '/xl/charts/chart1.xml');
    allowed(chart('Data:Third!$B$2:$B$5'), add(0));
    allowed(chart('Data:Third!$B$2:$B$5'), add(3));
    allowed(chart('Data!$B$2:$B$5'), add(1));
  });
});

describe('a part that the drawings of many sheets share', () => {
  test('is scanned once for each operation, so the work grows with the part, not the owners', () => {
    const scanned = (owners: number, padding: number) => {
      const names = Array.from({ length: owners }, (_, i) => `Name${i}`);
      const wb: FixtureWorkbook = {
        sheets: [
          { name: 'Data', rows: row(1, [c('A1', 1)]) + row(5, [c('A5', 5)]) },
          ...names.map((name) => ({
            name,
            rows: row(1, [c('A1', 1)]),
            drawing: { anchors: shape },
          })),
        ],
        extraParts: [
          opaque('shared.xml', `no name ${'p'.repeat(padding)}`),
          ...names.map((_, i): Extra => [
            `/xl/drawings/_rels/drawing${i + 2}.xml.rels`,
            '',
            relsXml([unknown('rId1', '../custom/shared.xml')]),
          ]),
        ],
      };
      mentionScanWork.chars = 0;
      const { r } = attempt(wb, ROWS('Data'));
      expect(r.ok).toBe(true);
      return mentionScanWork.chars;
    };
    for (const owners of [4, 16]) {
      const extra = scanned(owners, owners * 16) - scanned(owners, 0);
      // The padding of the one shared part is read once, as text of about its length.
      expect(extra).toBeLessThanOrEqual(owners * 16 + 16);
    }
  });
});

describe('a relationships part that the scan cannot read', () => {
  test('a relationship with another target mode, or a part with another root, refuses', () => {
    const mode: Rel = ['rId1', PREVIEW_RELS.unknown, '../custom/item1.xml'];
    const bad = (on: (typeof SHEETS)[number], change: (s: string) => string): FixtureWorkbook => {
      const wb = linked([mode], [opaque('item1.xml', 'no name')], on);
      return {
        ...wb,
        extraParts: (wb.extraParts ?? []).map(([name, type, body, ...rest]) =>
          name.includes('/_rels/')
            ? [name, type, enc.encode(change(new TextDecoder().decode(body))), ...rest]
            : [name, type, body, ...rest]
        ) as FixtureWorkbook['extraParts'],
      };
    };
    const invalid = (s: string) => s.replace('<Relationship ', '<Relationship TargetMode="Other" ');
    const root = (s: string) => s.replaceAll('Relationships', 'Other');
    for (const change of [invalid, root]) {
      refused(bad('Other', change), ROWS('Data'));
      refused(bad('Data', change), ROWS('Data'));
    }
    allowed(
      bad('Other', (s) => s),
      ROWS('Data')
    );
  });
});

describe('a shape in an absolute anchor', () => {
  const absolute = (link: string): FixtureWorkbook => ({
    sheets: SHEETS.map((name) => ({
      name,
      rows: row(1, [c('A1', 1)]) + row(5, [c('A5', 5)]),
      ...(name === 'Data'
        ? {
            drawing: {
              anchors: `<xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="5000" cy="5000"/><xdr:sp macro="" textlink="${link}"><xdr:nvSpPr><xdr:cNvPr id="2" name="Shape 2"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp><xdr:clientData/></xdr:absoluteAnchor>`,
            },
          }
        : {}),
    })),
  });

  test('refuses an edit when its text links to a cell, as a cell anchor does', () => {
    refused(absolute('A5'), ROWS('Data'), '/xl/drawings/drawing1.xml');
    refused(absolute('A5'), COLS('Data'), '/xl/drawings/drawing1.xml');
  });

  test('refuses nothing when its text links to no cell', () => {
    const { store, r } = attempt(absolute(''), ROWS('Data'));
    expect(r.ok).toBe(true);
    expect(valueOf(store.package, 'Data', 'A6')).toBe('5');
  });
});

describe('a sheet add inside a range across sheets', () => {
  const add = (index: number): WorkbookOp => ({ op: 'addSheet', name: 'Added', index });

  test('refuses for a part that a drawing links to, of any relationship type', () => {
    const wb = linked(
      [unknown('rId1', '../custom/item1.xml')],
      [opaque('item1.xml', 'Data:Third!A5')]
    );
    refused(wb, add(1), '/xl/custom/item1.xml');
    allowed(wb, add(0));
    allowed(wb, add(3));
    allowed(
      linked([unknown('rId1', '../custom/item1.xml')], [opaque('item1.xml', 'Data!A5')]),
      add(1)
    );
  });

  test('refuses for a formula of a worksheet, as a sheet move does', () => {
    const wb: FixtureWorkbook = {
      sheets: SHEETS.map((name) => ({
        name,
        rows:
          name === 'Other'
            ? row(1, [c('A1', 2, { f: 'SUM(Data:Third!A1)' })])
            : row(1, [c('A1', 1)]),
      })),
    };
    refused(wb, add(1));
    refused(wb, { op: 'moveSheet', sheet: 'Third', index: 0 });
    allowed(wb, add(3));
  });
});

describe('a defined name with a range across sheets', () => {
  const add = (index: number): WorkbookOp => ({ op: 'addSheet', name: 'Added', index });
  const named = (names: string): FixtureWorkbook => ({
    sheets: SHEETS.map((name) => ({ name, rows: row(1, [c('A1', 1)]) })),
    definedNames: names,
  });

  test('refuses a sheet added inside its span, as a cell formula does', () => {
    const wb = named('<definedName name="SumRange">Data:Third!$A$5</definedName>');
    refused(wb, add(1), 'SumRange');
    refused(wb, add(2), 'SumRange');
    allowed(wb, add(0));
    allowed(wb, add(3));
    allowed(named('<definedName name="One">Data!$A$5</definedName>'), add(1));
  });

  test('inside mc:AlternateContent, refuses a sheet added between two sheets', () => {
    const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
    const branch = (text: string) => `<definedName name="W">${text}</definedName>`;
    const wrapped = (choice: string, fallback: string) =>
      named(
        `<mc:AlternateContent xmlns:mc="${MC}" xmlns:x14="urn:example:x14">` +
          `<mc:Choice Requires="x14">${branch(choice)}</mc:Choice>` +
          `<mc:Fallback>${branch(fallback)}</mc:Fallback></mc:AlternateContent>`
      );
    refused(wrapped('Data!$A$5', 'Data:Third!$A$5'), add(1));
    refused(wrapped('Data:Third!$A$5', 'Data!$A$5'), add(2));
    allowed(wrapped('Data:Third!$A$5', 'Data:Third!$A$5'), add(3));
    allowed(wrapped('Data!$A$5', 'Third!$A$5'), add(1));
  });
});

describe('an external target that the drawings of many sheets share', () => {
  test('is read once for each operation', () => {
    const scanned = (owners: number, padding: number) => {
      const names = Array.from({ length: owners }, (_, i) => `Name${i}`);
      const address = `https://example.invalid/${'p'.repeat(padding)}`;
      const wb: FixtureWorkbook = {
        sheets: [
          { name: 'Data', rows: row(1, [c('A1', 1)]) + row(5, [c('A5', 5)]) },
          ...names.map((name) => ({
            name,
            rows: row(1, [c('A1', 1)]),
            drawing: { anchors: shape },
          })),
        ],
        extraParts: [
          opaque('shared.xml', 'no name'),
          ['/xl/custom/_rels/shared.xml.rels', '', relsXml([unknown('rId1', address, true)])],
          ...names.map((_, i): Extra => [
            `/xl/drawings/_rels/drawing${i + 2}.xml.rels`,
            '',
            relsXml([unknown('rId1', '../custom/shared.xml')]),
          ]),
        ],
      };
      mentionScanWork.chars = 0;
      const { r } = attempt(wb, ROWS('Data'));
      expect(r.ok).toBe(true);
      return mentionScanWork.chars;
    };
    for (const owners of [4, 16]) {
      const extra = scanned(owners, owners * 16) - scanned(owners, 0);
      // The address is read as written and with its escapes decoded, once in the operation.
      expect(extra).toBeLessThanOrEqual(2 * owners * 16 + 16);
    }
  });
});

describe('a worksheet drawing whose relationship id is padded', () => {
  const padded = (anchors: string): FixtureWorkbook => ({
    sheets: SHEETS.map((name) => ({
      name,
      rows: row(1, [c('A1', 1)]) + row(5, [c('A5', 5)]),
      ...(name === 'Data' ? { drawing: { anchors } } : {}),
    })),
    extraParts: [
      [
        '/xl/worksheets/_rels/sheet1.xml.rels',
        '',
        relsXml([[' rIdDrawing ', PREVIEW_RELS.drawing, '../drawings/drawing1.xml']]),
      ],
    ],
  });
  const sp = (link: string) =>
    `<xdr:sp macro="" textlink="${link}"><xdr:nvSpPr><xdr:cNvPr id="2" name="Shape 2"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp>`;

  test('is found: a linked shape refuses, and a plain anchor moves', () => {
    refused(padded(twoCell([1, 1], [3, 4], sp('A5'))), ROWS('Data'), '/xl/drawings/drawing1.xml');
    const { store, r } = attempt(padded(twoCell([1, 1], [3, 4], sp(''))), ROWS('Data'));
    expect(r.ok).toBe(true);
    const xml = serializeXmlPart(xmlPartOf(store.package, '/xl/drawings/drawing1.xml')!);
    expect([...xml.matchAll(/<xdr:row>(\d+)<\/xdr:row>/g)].map((m) => m[1])).toEqual(['2', '5']);
  });
});

describe('a drawing part that two worksheets show', () => {
  // Data and Other both relate to drawing1.xml through `x:drawing/@r:id` (12.3.8 gives each
  // worksheet its own Drawings part). drawing2.xml, the part that the builder makes for Other,
  // is then related to no sheet.
  const DRAWING1 = '/xl/drawings/drawing1.xml';
  const shared = (
    rels: readonly Rel[] = [['rIdDrawing', PREVIEW_RELS.drawing, '../drawings/drawing1.xml']]
  ) =>
    ({
      sheets: SHEETS.map((name) => ({
        name,
        rows: row(1, [c('A1', 1)]) + row(5, [c('A5', 5)]),
        ...(name === 'Third' ? {} : { drawing: { anchors: shape } }),
      })),
      extraParts: [['/xl/worksheets/_rels/sheet2.xml.rels', '', relsXml(rels)]],
    }) satisfies FixtureWorkbook;
  const rows = (xml: string) => [...xml.matchAll(/<xdr:row>(\d+)<\/xdr:row>/g)].map((m) => m[1]);

  test('refuses an edit of either sheet that would move its anchors', () => {
    refused(shared(), ROWS('Data'), `${DRAWING1} (/xl/worksheets/sheet2.xml)`);
    refused(shared(), ROWS('Other'), `${DRAWING1} (/xl/worksheets/sheet1.xml)`);
    refused(shared(), COLS('Data'), DRAWING1);
  });

  test('allows an edit past every anchor, and saves the part as it was', () => {
    const { store, before, r } = attempt(shared(), {
      op: 'insertRows',
      sheet: 'Data',
      start: 20,
      count: 1,
    });
    expect(r.ok).toBe(true);
    expect(xmlPartOf(store.package, DRAWING1)).toBe(xmlPartOf(before, DRAWING1)!);
    const reopen = (pkg: typeof before) => {
      const read = readXlsx(saveXlsx(pkg));
      if (!read.ok) throw new Error('the saved package does not open');
      return read.pkg;
    };
    const print = (pkg: typeof before) => packageFingerprints(pkg).get(DRAWING1);
    const saved = reopen(store.package);
    expect(print(saved)).toBe(print(reopen(before))!);
    expect(print(saved)).toBe(print(before)!);
    expect(rows(serializeXmlPart(xmlPartOf(saved, DRAWING1)!))).toEqual(['1', '4']);
  });

  test('a drawing that one sheet shows still moves with its cells', () => {
    const one = shared([['rIdDrawing', PREVIEW_RELS.drawing, '../drawings/drawing2.xml']]);
    const { store, r } = attempt(one, ROWS('Data'));
    expect(r.ok).toBe(true);
    expect(rows(serializeXmlPart(xmlPartOf(store.package, DRAWING1)!))).toEqual(['2', '5']);
    expect(rows(serializeXmlPart(xmlPartOf(store.package, '/xl/drawings/drawing2.xml')!))).toEqual([
      '1',
      '4',
    ]);
  });

  test('refuses a move when the drawing relationship of another sheet cannot be read', () => {
    const twice: Rel[] = [
      ['rIdDrawing', PREVIEW_RELS.drawing, '../drawings/drawing2.xml'],
      ['rIdDrawing', PREVIEW_RELS.drawing, '../drawings/drawing1.xml'],
    ];
    refused(shared(twice), ROWS('Data'), '/xl/worksheets/_rels/sheet2.xml.rels');
  });

  test('with many owners, scans the shared part once, so the work grows with the part', () => {
    const scanned = (owners: number, padding: number) => {
      const names = Array.from({ length: owners }, (_, i) => `Name${i}`);
      const long = shape.replace('Shape 2', 'p'.repeat(padding));
      const wb: FixtureWorkbook = {
        sheets: [
          { name: 'Data', rows: row(1, [c('A1', 1)]) + row(5, [c('A5', 5)]) },
          ...names.map((name, i) => ({
            name,
            rows: row(1, [c('A1', 1)]),
            drawing: { anchors: i === 0 ? long : shape },
          })),
        ],
        extraParts: names.map((_, i): Extra => [
          `/xl/worksheets/_rels/sheet${i + 2}.xml.rels`,
          '',
          relsXml([['rIdDrawing', PREVIEW_RELS.drawing, '../drawings/drawing2.xml']]),
        ]),
      };
      mentionScanWork.chars = 0;
      const { r } = attempt(wb, ROWS('Data'));
      expect(r.ok).toBe(true);
      return mentionScanWork.chars;
    };
    for (const owners of [4, 16]) {
      const extra = scanned(owners, owners * 16) - scanned(owners, 0);
      // The name is read in the part and in its text, once in the operation.
      expect(extra).toBeLessThanOrEqual(2 * owners * 16 + 16);
    }
  });
});

describe('a worksheet drawing reference that is padded, wrapped, or repeated', () => {
  const DRAWING1 = '/xl/drawings/drawing1.xml';
  const link = (text: string) =>
    twoCell(
      [1, 1],
      [3, 4],
      `<xdr:sp macro="" textlink="${text}"><xdr:nvSpPr><xdr:cNvPr id="2" name="Shape 2"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp>`
    );
  const ref = (id: string) => `<drawing r:id="${id}"/>`;
  const rel = (id: string): Rel => [id, PREVIEW_RELS.drawing, '../drawings/drawing1.xml'];

  /** Data shows drawing1.xml through `r:id` `refId`, with a relationship whose `Id` is `relId`. */
  const edited = (refId: string, relId: string, anchors: string): FixtureWorkbook => {
    const wb: FixtureWorkbook = {
      sheets: SHEETS.map((name) => ({
        name,
        rows: row(1, [c('A1', 1)]) + row(5, [c('A5', 5)]),
        ...(name === 'Data' ? { drawing: { anchors } } : {}),
      })),
      extraParts: [['/xl/worksheets/_rels/sheet1.xml.rels', '', relsXml([rel(relId)])]],
    };
    const sheet = serializeXmlPart(xmlPartOf(open(wb), '/xl/worksheets/sheet1.xml')!);
    const text = sheet.replace(ref('rIdDrawing'), ref(refId));
    return {
      ...wb,
      extraParts: [...wb.extraParts!, ['/xl/worksheets/sheet1.xml', '', enc.encode(text)]],
    };
  };

  test('a padded `r:id` is not known: the edit refuses, with or without a padded `Id`', () => {
    for (const relId of ['rIdDrawing', ' rIdDrawing '])
      for (const anchors of [link('A5'), link('')])
        refused(
          edited(' rIdDrawing ', relId, anchors),
          ROWS('Data'),
          '/xl/worksheets/_rels/sheet1.xml.rels'
        );
    // A padded `Id` alone is the same id (Part 2, 6.5.3.4): the plain anchor moves.
    const { store, r } = attempt(edited('rIdDrawing', ' rIdDrawing ', link('')), ROWS('Data'));
    expect(r.ok).toBe(true);
    const xml = serializeXmlPart(xmlPartOf(store.package, DRAWING1)!);
    expect([...xml.matchAll(/<xdr:row>(\d+)<\/xdr:row>/g)].map((m) => m[1])).toEqual(['2', '5']);
  });

  /** Data shows drawing1.xml; Other holds `tag` and the relationship `relId` to it. */
  const owner = (tag: string, relId = 'rIdDrawing'): FixtureWorkbook => ({
    sheets: SHEETS.map((name) => ({
      name,
      rows: row(1, [c('A1', 1)]) + row(5, [c('A5', 5)]),
      ...(name === 'Data' ? { drawing: { anchors: link('') } } : {}),
      ...(name === 'Other' ? { afterPageSetup: tag, rels: [rel(relId)] } : {}),
    })),
  });
  const wrap = (inner: string) =>
    `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:f="urn:example:feature"><mc:Choice Requires="f">${inner}</mc:Choice><mc:Fallback>${inner}</mc:Fallback></mc:AlternateContent>`;

  test('a second owner is found when padded, wrapped, or next to another reference', () => {
    // Without a second owner, the anchors move.
    expect(attempt(owner(''), ROWS('Data')).r.ok).toBe(true);
    for (const [tag, relId] of [
      [ref('rIdDrawing'), 'rIdDrawing'],
      [ref(' rIdDrawing '), ' rIdDrawing '],
      [ref(' rIdDrawing '), 'rIdDrawing'],
      [wrap(ref('rIdDrawing')), 'rIdDrawing'],
      [ref('rIdDrawing') + ref('lost'), 'rIdDrawing'],
      [ref('lost') + ref('rIdDrawing'), 'rIdDrawing'],
      [ref(''), 'rIdDrawing'],
    ] as const) {
      const { store, before, r } = attempt(owner(tag, relId), ROWS('Data'));
      expect(r.ok).toBe(false);
      expect(xmlPartOf(store.package, DRAWING1)).toBe(xmlPartOf(before, DRAWING1)!);
    }
  });
});

describe('a sheet add at either end of the sheet list', () => {
  const named = (text: string): FixtureWorkbook => ({
    sheets: SHEETS.map((name) => ({ name, rows: row(1, [c('A1', 1)]) })),
    definedNames: `<definedName name="SumRange">${text}</definedName>`,
  });
  const add = (index: number): WorkbookOp => ({ op: 'addSheet', name: 'New', index });

  test('reads no defined name, so a name whose text cannot be read does not refuse it', () => {
    for (const text of ['A1:Third!A2', 'Data!$A$2:$A$5+~', 'Data:Third!B2']) {
      for (const at of [0, 3]) expect(attempt(named(text), add(at)).r.ok).toBe(true);
      // `A1:Third!A2` is a sheet range prefix whose first end names no sheet (the tokenizer keeps
      // both ends of a stored prefix together, 18.17.2.3): it spans nothing, so no add changes it.
      for (const at of [1, 2])
        if (text.startsWith('A1:')) expect(attempt(named(text), add(at)).r.ok).toBe(true);
        else refused(named(text), add(at));
    }
  });
});

describe('a second owner whose drawing reference is inside nested wrappers', () => {
  const DRAWING1 = '/xl/drawings/drawing1.xml';
  const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
  const shape0 = twoCell(
    [1, 1],
    [3, 4],
    '<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="2" name="Shape 2"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp>'
  );
  const ref = '<drawing r:id="rIdDrawing"/>';
  const alt = (choice: string, fallback: string) =>
    `<mc:AlternateContent xmlns:mc="${MC}" xmlns:z="urn:example:z"><mc:Choice Requires="z">${choice}</mc:Choice><mc:Fallback>${fallback}</mc:Fallback></mc:AlternateContent>`;
  // An element of an ignorable namespace whose content `mc:ProcessContent` keeps (Part 3, 7.3).
  const keep = (body: string, all: boolean) =>
    `<z:holder xmlns:mc="${MC}" xmlns:z="urn:example:z" mc:Ignorable="z" mc:ProcessContent="z:${all ? '*' : 'holder'}">${body}</z:holder>`;
  /** Data shows drawing1.xml; Other holds `tag`, with a relationship to drawing1.xml. */
  const owner = (tag: string): FixtureWorkbook => ({
    sheets: SHEETS.map((name) => ({
      name,
      rows: row(1, [c('A1', 1)]) + row(5, [c('A5', 5)]),
      ...(name === 'Data' ? { drawing: { anchors: shape0 } } : {}),
      ...(name === 'Other'
        ? {
            afterPageSetup: tag,
            rels: [['rIdDrawing', PREVIEW_RELS.drawing, '../drawings/drawing1.xml'] as const],
          }
        : {}),
    })),
  });
  const rows = (pkg: Parameters<typeof xmlPartOf>[0]) =>
    [...serializeXmlPart(xmlPartOf(pkg, DRAWING1)!).matchAll(/<xdr:row>(\d+)<\/xdr:row>/g)].map(
      (m) => m[1]
    );

  test('is found in each wrapper, so the edit refuses and the drawing stays', () => {
    const cases: [string, string, number][] = [
      ['nested', alt(alt(ref, ref), alt(ref, ref)), 12],
      ['nested choice', alt(alt(ref, ref), ''), 7],
      ['nested fallback', alt('', alt(ref, ref)), 7],
      ['inner process content', alt(keep(ref, true), keep(ref, false)), 6],
      ['process content', keep(ref, false), 1],
      ['wildcard process content', keep(ref, true), 1],
      ['double process content', keep(keep(ref, false), true), 2],
      ['process content around a wrapper', keep(alt(ref, ref), false), 5],
    ];
    for (const [, tag, visits] of cases) {
      drawingRefWork.visits = 0;
      const { store, before, r } = attempt(owner(tag), ROWS('Data'));
      expect(r.ok).toBe(false);
      if (!r.ok) expect(r.rejection.subject).toBe(`${DRAWING1} (/xl/worksheets/sheet2.xml)`);
      expect(xmlPartOf(store.package, DRAWING1)).toBe(xmlPartOf(before, DRAWING1)!);
      // Each element inside the wrappers of Other is visited once.
      expect(drawingRefWork.visits).toBe(visits);
    }
  });

  test('with no reference inside, the anchors move, and the walk visits only the wrappers', () => {
    drawingRefWork.visits = 0;
    const { store, r } = attempt(owner(keep('<z:item/>', true)), ROWS('Data'));
    expect(r.ok).toBe(true);
    expect(rows(store.package)).toEqual(['2', '5']);
    expect(drawingRefWork.visits).toBe(1);
  });

  test('stops at its limits, and a sheet past them refuses because its drawing is not known', () => {
    const wide = `<z:holder xmlns:z="urn:example:z">${'<z:item/>'.repeat(1000)}</z:holder>`;
    let deep = '<z:item/>';
    for (let i = 0; i < 20; i += 1) deep = `<z:holder xmlns:z="urn:example:z">${deep}</z:holder>`;
    for (const [tag, most] of [
      [wide, 257],
      [deep, 9],
    ] as const) {
      drawingRefWork.visits = 0;
      const { r } = attempt(owner(tag), ROWS('Data'));
      expect(r.ok).toBe(false);
      if (!r.ok) expect(r.rejection.subject).toBe('/xl/worksheets/sheet2.xml');
      // The edited sheet and the other sheet are each walked at most once for each check.
      expect(drawingRefWork.visits).toBeLessThanOrEqual(2 * most);
    }
  });

  test('does not enter a SpreadsheetML element, so the work does not grow with the cells', () => {
    const many = (n: number): FixtureWorkbook => ({
      sheets: SHEETS.map((name) => ({
        name,
        rows: Array.from({ length: n }, (_, i) => row(i + 1, [c(`A${i + 1}`, i)])).join(''),
        ...(name === 'Data' ? { drawing: { anchors: shape0 } } : {}),
      })),
    });
    for (const n of [5, 500]) {
      drawingRefWork.visits = 0;
      expect(attempt(many(n), ROWS('Data')).r.ok).toBe(true);
      expect(drawingRefWork.visits).toBe(0);
    }
  });
});
