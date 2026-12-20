// A reference inside a CDATA section of a part that the reader keeps as bytes. An XML reader
// keeps the text of a CDATA section literal and resolves the references of other text, so
// `<![CDATA['D&amp;'!A1]]>` and `'D<![CDATA[&amp;]]>'!A1` both name the sheet `D&amp;`. A chart
// formula (`c:f`, ECMA-376 Part 1, 21.2.2.65) or a part that a drawing links to (12.3.8) can
// hold such a reference, so the structure checks (`structure/blockers.ts`, `bytesMention`) read
// each run of text outside markup on its own and keep CDATA text as it is.

import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { readXlsx, type XlsxPackage } from '../package/package.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import type { WorkbookOp } from '../store/ops.ts';
import { bytesMention, mentionScanWork } from '../structure/blockers.ts';

const ROOT = join(dirname(new URL(import.meta.url).pathname), '../../../../..');
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG = 'http://schemas.openxmlformats.org/package/2006/relationships';
/** The sheet name `D&amp;`, as the workbook part stores it. */
const SHEET = 'D&amp;';
const FORMS = {
  cdata: "<![CDATA['D&amp;'!A1]]>",
  mixed: "'D<![CDATA[&amp;]]>'!A1",
} as const;

function open(bytes: Uint8Array): XlsxPackage {
  const read = readXlsx(bytes);
  if (!read.ok) throw new Error(read.error.reason);
  return read.pkg;
}

/** What `op` gives on a fresh store of `pkg`, after `before`: `ok`, or the refusal kind. */
function outcome(pkg: XlsxPackage, op: WorkbookOp, before: WorkbookOp[] = []): string {
  const store = new WorkbookDocumentStore(pkg);
  if (before.length) expect(store.transact(before).ok).toBe(true);
  const result = store.transact([op]);
  return result.ok ? 'ok' : `${result.rejection.code} ${result.rejection.about?.kind}`;
}

/** `D&amp;`, and `Report` whose drawing links to a custom XML part with `text`. */
function linked(text: string, sheet: string = SHEET): XlsxPackage {
  const rels = `<Relationships xmlns="${PKG}"><Relationship Id="rel1" Type="${REL}/customXml" Target="../custom/r1.xml"/></Relationships>`;
  const first = row(1, [c('A1', 1)]);
  return open(
    buildXlsx({
      sheets: [
        { name: sheet, rows: first },
        { name: 'Report', rows: first, drawing: { anchors: '' } },
      ],
      extraParts: [
        ['/xl/drawings/_rels/drawing2.xml.rels', '', strToU8(rels)],
        ['/xl/custom/r1.xml', '', strToU8(`<x>${text}</x>`)],
      ],
    })
  );
}

/** The committed chart fixture with `text` in place of a series formula. */
function charted(text: string, sheet = 'Data'): XlsxPackage {
  const path = join(ROOT, 'fixtures/drawing/drawing-unknown-extension.xlsx');
  const files = unzipSync(new Uint8Array(readFileSync(path)));
  files['xl/custom/item1.bin'] = strToU8('<x/>');
  const chart = strFromU8(files['xl/charts/chart1.xml']!);
  files['xl/charts/chart1.xml'] = strToU8(chart.replace('Data!$B$2:$B$5', text));
  const book = strFromU8(files['xl/workbook.xml']!);
  files['xl/workbook.xml'] = strToU8(book.replace('name="Data"', `name="${sheet}"`));
  return open(zipSync(files));
}

/** A row insert, a column insert, a rename, and a delete of `sheet`. */
const edits = (sheet: string): WorkbookOp[] => [
  { op: 'insertRows', sheet, start: 1, count: 1 },
  { op: 'insertColumns', sheet, start: 1, count: 1 },
  { op: 'renameSheet', sheet, name: 'Fresh' },
  { op: 'deleteSheet', sheet },
];

describe('a reference in a CDATA section of a part kept as bytes', () => {
  const EDITS = edits(SHEET);

  for (const [form, text] of Object.entries(FORMS))
    test(`a linked part names the sheet (${form})`, () => {
      const pkg = linked(text);
      for (const op of EDITS)
        expect([op.op, outcome(pkg, op)]).toEqual([op.op, 'structure-blocked linked-content']);
    });

  for (const [form, text] of Object.entries(FORMS))
    test(`a chart names a sheet added in the session (${form})`, () => {
      const pkg = charted(text);
      const add: WorkbookOp = { op: 'addSheet', name: SHEET, index: 1 };
      for (const op of [
        { op: 'renameSheet', sheet: SHEET, name: 'Fresh' },
        { op: 'deleteSheet', sheet: SHEET },
      ] satisfies WorkbookOp[])
        expect([op.op, outcome(pkg, op, [add])]).toEqual([op.op, 'structure-blocked chart']);
    });

  const SPANS = {
    cdata: "<![CDATA['D&amp;:Data'!A1]]>",
    mixed: "'D<![CDATA[&amp;]]>:Data'!A1",
  } as const;
  for (const [form, text] of Object.entries(SPANS))
    test(`a chart range across sheets refuses a move and a middle add (${form})`, () => {
      const pkg = charted(text, 'D&amp;amp;');
      const add: WorkbookOp = { op: 'addSheet', name: 'Data', index: 1 };
      for (const op of [
        { op: 'moveSheet', sheet: SHEET, index: 1 },
        { op: 'addSheet', name: 'Aux', index: 1 },
      ] satisfies WorkbookOp[])
        expect([op.op, outcome(pkg, op, [add])]).toEqual([op.op, 'sheet-range-blocked chart']);
    });

  // `D&&amp;`: the text outside CDATA is decoded, the CDATA text is not, in that order.
  const ORDERED = {
    mixed: "'D&amp;<![CDATA[&amp;]]>'!A1",
    split: "'D&amp;<![CDATA[&]]>amp;'!A1",
  } as const;
  for (const [form, text] of Object.entries(ORDERED))
    test(`each run is decoded on its own, then joined (${form})`, () => {
      const sheet = 'D&&amp;';
      for (const op of edits(sheet))
        expect([op.op, outcome(linked(text, sheet), op)]).toEqual([
          op.op,
          'structure-blocked linked-content',
        ]);
      const add: WorkbookOp = { op: 'addSheet', name: sheet, index: 1 };
      const rename: WorkbookOp = { op: 'renameSheet', sheet, name: 'Fresh' };
      expect(outcome(charted(text), rename, [add])).toBe('structure-blocked chart');
    });

  test('text that names another sheet still allows each edit', () => {
    const pkg = linked('<![CDATA[Other!A1]]> &amp; <![CDATA[&amp;]]>');
    for (const op of EDITS) expect([op.op, outcome(pkg, op)]).toEqual([op.op, 'ok']);
  });

  test('the scan reads each CDATA section once, in linear time', () => {
    const needles = { direct: ["'d&amp;'!"], starts: [], ends: [] };
    const work = (n: number) => {
      mentionScanWork.chars = 0;
      const text = '<x>' + '<![CDATA[a&amp;]]>b&amp;'.repeat(n) + '</x>';
      expect(bytesMention(strToU8(text), needles)).toBeUndefined();
      return { chars: mentionScanWork.chars, length: text.length };
    };
    const small = work(256);
    const large = work(4096);
    // Each of the four reads of the text is read once: 16 times the text is 16 times the work.
    for (const w of [small, large]) expect(w.chars).toBeLessThanOrEqual(4 * w.length);
    expect(large.chars).toBeLessThanOrEqual(16 * small.chars);
  });
});
