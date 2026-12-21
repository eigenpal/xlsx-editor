// The subject of a refusal for a relationship that a drawing holds (`structure/drawing-links.ts`).
// A Drawings part (ECMA-376 Part 1, 12.3.8) can relate to an external target, whose fragment
// can name the edited sheet. The refusal names the drawing part alone, so its subject and its
// detail for logs do not repeat an address outside the package. A location in the workbook
// (`#Data!A1`) stays in the subject. The check reads no external target over the network.

import { afterEach, beforeEach, describe, expect, test } from 'bun:test';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { readXlsx, type XlsxPackage } from '../package/package.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import type { WorkbookOp } from '../store/ops.ts';
import { relatedPart } from '../drawing-preview/frame-target.ts';

const PKG = 'http://schemas.openxmlformats.org/package/2006/relationships';
const HYPERLINK = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink';
const DRAWING = '/xl/drawings/drawing2.xml';
const ADDRESS = 'https://example.invalid/path?q=sample-marker#%44ata%21A1';
const EDITS: WorkbookOp[] = [
  { op: 'insertRows', sheet: 'Data', start: 1, count: 1 },
  { op: 'insertColumns', sheet: 'Data', start: 1, count: 1 },
  { op: 'renameSheet', sheet: 'Data', name: 'Fresh' },
  { op: 'deleteSheet', sheet: 'Data' },
];

/** `Data`, and `Report` whose drawing holds the relationship `rel`. */
function withRelationship(rel: string): XlsxPackage {
  const rels = `<Relationships xmlns="${PKG}">${rel}</Relationships>`;
  const first = row(1, [c('A1', 1)]);
  const read = readXlsx(
    buildXlsx({
      sheets: [
        { name: 'Data', rows: first },
        { name: 'Report', rows: first, drawing: { anchors: '' } },
      ],
      extraParts: [['/xl/drawings/_rels/drawing2.xml.rels', '', new TextEncoder().encode(rels)]],
    })
  );
  if (!read.ok) throw new Error(read.error.reason);
  return read.pkg;
}

/** The subject and the detail of the refusal of each edit; each edit changes nothing. */
function refusals(pkg: XlsxPackage) {
  return EDITS.map((op) => {
    const store = new WorkbookDocumentStore(pkg);
    const result = store.transact([op]);
    if (result.ok) throw new Error(`${op.op} was applied`);
    expect(store.package).toBe(pkg);
    return { op: op.op, subject: result.rejection.subject, detail: result.rejection.detail };
  });
}

describe('the subject of a refusal for a drawing relationship', () => {
  let calls = 0;
  const original = globalThis.fetch;
  beforeEach(() => {
    calls = 0;
    globalThis.fetch = (() => {
      calls += 1;
      throw new Error('a network read');
    }) as unknown as typeof fetch;
  });
  afterEach(() => {
    globalThis.fetch = original;
    expect(calls).toBe(0);
  });

  test('an external address is not repeated, only the drawing part is named', () => {
    const pkg = withRelationship(
      `<Relationship Id="rel1" Type="urn:example:custom" TargetMode="External" Target="${ADDRESS}"/>`
    );
    for (const r of refusals(pkg)) {
      expect(r.subject).toBe(DRAWING);
      for (const text of [r.subject, r.detail]) {
        expect(text).not.toContain('example.invalid');
        expect(text).not.toContain('sample-marker');
      }
    }
  });

  test('an address marked internal is never a part name', () => {
    const type = 'urn:example:custom';
    const moves: WorkbookOp[] = [
      { op: 'insertRows', sheet: 'Report', start: 1, count: 1 },
      { op: 'insertColumns', sheet: 'Report', start: 1, count: 1 },
    ];
    for (const address of [ADDRESS, ADDRESS.slice(6)]) {
      for (const target of [address, ` ${address} `, `&#x9;${address}`]) {
        const pkg = withRelationship(
          `<Relationship Id="rel1" Type="${type}" TargetMode="Internal" Target="${target}"/>`
        );
        for (const r of refusals(pkg)) {
          expect(r.subject).toBe(DRAWING);
          expect(r.detail).not.toContain('sample-marker');
        }
        for (const move of moves) {
          const store = new WorkbookDocumentStore(pkg);
          const result = store.transact([move]);
          if (result.ok) throw new Error('an unreadable target was moved');
          expect(result.rejection.subject).toBe(DRAWING);
          expect(result.rejection.detail).not.toContain('sample-marker');
          expect(store.package).toBe(pkg);
        }
        expect(relatedPart(pkg, DRAWING, 'rel1', [type])).toMatchObject({
          kind: 'refused',
          partName: DRAWING,
        });
      }
    }
  });

  test('a location in the workbook stays in the subject', () => {
    // The escape keeps the name out of the text of the relationships part, so the walk of the
    // relationships reads the location, with its escapes decoded.
    const pkg = withRelationship(
      `<Relationship Id="rel1" Type="${HYPERLINK}" Target="#%44ata!A1"/>`
    );
    for (const r of refusals(pkg)) expect(r.subject).toBe(`#%44ata!A1 (${DRAWING})`);
  });
});
