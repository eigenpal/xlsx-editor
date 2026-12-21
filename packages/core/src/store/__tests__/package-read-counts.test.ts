// The counted package read (`readXlsxCounted`): the same result as `readXlsx`, with the work of
// the read counted where the read already visits it. The expected counts come from other routes:
// the ZIP items from `readZip`, the elements and typed cells from a walk of the plain read's
// trees, the cells from the builder input, and the decoded text from `decodeXml` of each XML part.
// Every workbook is generated here; no input exceeds a few megabytes.

import { describe, expect, test } from 'bun:test';
import { readZip, writeZip } from '@eigenpal/ooxml-core';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import {
  decodeXml,
  parseXmlPart,
  readXlsx,
  readXlsxCounted,
  type Element,
  type PackageReadCounts,
  type XlsxPackage,
} from '../index.ts';
import { talliedLimits, tallyOf } from '../package/parse-tally.ts';

const NS_X = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const NS_MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';

/** One sheet of `rows` rows and `cols` number cells, with one shared string cell in A1. */
function grid(rows: number, cols: number, extra = '') {
  const lines: string[] = [];
  for (let r = 1; r <= rows; r++) {
    const cells: string[] = [];
    for (let k = 0; k < cols; k++) {
      const ref = `${String.fromCharCode(65 + k)}${r}`;
      cells.push(r === 1 && k === 0 ? c(ref, 0, { t: 's' }) : c(ref, r * 10 + k));
    }
    lines.push(row(r, cells));
  }
  return buildXlsx({
    strings: ['head'],
    sheets: [{ name: 'S', rows: lines.join('') + extra }],
  });
}

function walk(el: Element, visit: (e: Element) => void): void {
  visit(el);
  for (const n of el.children) if (n.type === 'element') walk(n, visit);
}

/** The counts that other routes give for a package that reads. */
function expectedOf(bytes: Uint8Array, pkg: XlsxPackage): PackageReadCounts {
  const zip = readZip(bytes);
  if (!zip.ok) throw new Error('zip');
  let expandedBytes = 0;
  for (const data of zip.entries.values()) expandedBytes += data.byteLength;
  let xmlParts = 0;
  let parsedElements = 0;
  let cells = 0;
  let peakXmlDecodeBytes = 0;
  for (const part of pkg.parts.values()) {
    if (part.kind !== 'xml') continue;
    xmlParts += 1;
    walk(part.xml.root, (e) => {
      parsedElements += 1;
      if (e.kind === 'cell') cells += 1;
    });
    const text = decodeXml(zip.entries.get(part.partName)!);
    peakXmlDecodeBytes = Math.max(peakXmlDecodeBytes, 2 * text.length);
  }
  return {
    compressedBytes: bytes.byteLength,
    inflation: 'complete',
    entries: zip.entries.size,
    expandedBytes,
    xmlParts,
    parsedElements,
    cells,
    peakXmlDecodeBytes,
  };
}

/** The items and inflated bytes of a package, by `readZip` alone. */
function inflated(bytes: Uint8Array): { entries: number; expandedBytes: number } {
  const zip = readZip(bytes);
  if (!zip.ok) throw new Error('zip');
  let expandedBytes = 0;
  for (const data of zip.entries.values()) expandedBytes += data.byteLength;
  return { entries: zip.entries.size, expandedBytes };
}

/** The ZIP items of a generated workbook, by canonical part name, in their order. */
function itemsOf(bytes: Uint8Array): Map<string, Uint8Array> {
  const zip = readZip(bytes);
  if (!zip.ok) throw new Error('zip');
  return new Map(zip.entries);
}

/** The position of the first item whose name passes `test`, and the item count. */
function positionOf(items: ReadonlyMap<string, Uint8Array>, test: (name: string) => boolean) {
  return { at: [...items.keys()].findIndex(test), size: items.size };
}

function counted(bytes: Uint8Array) {
  const r = readXlsxCounted(bytes);
  expect(r.result).toEqual(readXlsx(bytes));
  return r;
}

describe('readXlsxCounted', () => {
  test('counts the view itself and refuses non-byte inputs just like the normal reader', () => {
    const bytes = grid(2, 2);
    const count = bytes.byteLength;
    Object.defineProperty(bytes, 'byteLength', { value: 0 });
    const parsed = counted(bytes);
    expect(parsed.result.ok).toBe(true);
    expect(parsed.counts.compressedBytes).toBe(count);
    for (const input of [null, undefined, { byteLength: 'marker' }, new Uint32Array(2)]) {
      const bad = counted(input as unknown as Uint8Array);
      expect(bad.result.ok).toBe(false);
      expect(bad.counts.compressedBytes).toBe(0);
    }
  });

  test('a workbook: the same result as readXlsx, and the counts of the other routes', () => {
    const bytes = grid(3, 4);
    const r = counted(bytes);
    if (!r.result.ok) throw new Error('read');
    expect(r.counts).toEqual(expectedOf(bytes, r.result.pkg));
    // The builder wrote 12 cells, and every one of them is a typed cell.
    expect(r.counts.cells).toBe(12);
    expect(Object.isFrozen(r.counts)).toBe(true);
    expect(Object.isFrozen(r)).toBe(true);
  });

  test('an ArrayBuffer input reads and counts the same as its bytes', () => {
    const bytes = grid(2, 2);
    const copy = bytes.slice().buffer;
    const r = readXlsxCounted(copy);
    expect(r.result).toEqual(readXlsx(bytes));
    expect(r.counts).toEqual(readXlsxCounted(bytes).counts);
  });

  test('a cell inside a markup-compatibility wrapper is an element but not a typed cell', () => {
    const wrapped =
      `<mc:AlternateContent xmlns:mc="${NS_MC}" xmlns:q="urn:example:q"><mc:Choice Requires="q">` +
      `<c r="A9"><v>1</v></c></mc:Choice></mc:AlternateContent>`;
    const plain = counted(grid(2, 2)).counts;
    const bytes = grid(2, 2, row(9, [wrapped]));
    const r = counted(bytes);
    if (!r.result.ok) throw new Error('read');
    expect(r.counts).toEqual(expectedOf(bytes, r.result.pkg));
    expect(r.counts.cells).toBe(plain.cells);
    // row, AlternateContent, Choice, c, v.
    expect(r.counts.parsedElements).toBe(plain.parsedElements + 5);
  });

  test('a long part read in steps counts the same elements as the tree holds', () => {
    // More than 2,000,000 characters, so the stepped tree builder runs.
    const strings = Array.from({ length: 60_000 }, (_, i) => `text number ${i}`);
    const bytes = buildXlsx({
      strings,
      sheets: [{ name: 'S', rows: row(1, [c('A1', 0, { t: 's' })]) }],
    });
    const r = counted(bytes);
    if (!r.result.ok) throw new Error('read');
    expect(r.counts).toEqual(expectedOf(bytes, r.result.pkg));
    expect(r.counts.peakXmlDecodeBytes).toBeGreaterThan(4_000_000);
  });

  test('a ZIP refusal is indeterminate: its zeros are not totals', () => {
    const bytes = new Uint8Array(64).fill(7);
    const r = counted(bytes);
    expect(r.result.ok).toBe(false);
    expect(r.counts).toEqual({
      compressedBytes: 64,
      inflation: 'indeterminate',
      entries: 0,
      expandedBytes: 0,
      xmlParts: 0,
      parsedElements: 0,
      cells: 0,
      peakXmlDecodeBytes: 0,
    });
  });

  test('a ZIP limit refusal is indeterminate too', () => {
    const bytes = grid(1, 1);
    const limits = { maxEntries: 2, maxTotalBytes: 1 << 20, maxRatio: 200 };
    const r = readXlsxCounted(bytes, limits);
    expect(r.result).toEqual(readXlsx(bytes, limits));
    expect(r.result.ok).toBe(false);
    expect(r.counts.inflation).toBe('indeterminate');
    expect([r.counts.entries, r.counts.expandedBytes, r.counts.xmlParts]).toEqual([0, 0, 0]);
    expect(r.counts.compressedBytes).toBe(bytes.byteLength);
  });

  test('a package with no content types part counts every inflated item', () => {
    const items = itemsOf(grid(2, 2));
    items.delete('/[Content_Types].xml');
    const bytes = writeZip(items);
    const r = counted(bytes);
    expect(r.result.ok).toBe(false);
    expect(r.counts.inflation).toBe('complete');
    expect({ entries: r.counts.entries, expandedBytes: r.counts.expandedBytes }).toEqual(
      inflated(bytes)
    );
    expect([r.counts.xmlParts, r.counts.parsedElements, r.counts.peakXmlDecodeBytes]).toEqual([
      0, 0, 0,
    ]);
  });

  test('a content types part that does not parse counts every item and its decode', () => {
    const items = itemsOf(grid(2, 2));
    items.set('/[Content_Types].xml', new TextEncoder().encode('<Types>'));
    const bytes = writeZip(items);
    const r = counted(bytes);
    expect(r.result.ok).toBe(false);
    expect({ entries: r.counts.entries, expandedBytes: r.counts.expandedBytes }).toEqual(
      inflated(bytes)
    );
    expect(r.counts.xmlParts).toBe(0);
    expect(r.counts.peakXmlDecodeBytes).toBe(2 * '<Types>'.length);
  });

  test('a worksheet that does not parse counts every item once, but not its elements', () => {
    const all = itemsOf(grid(2, 2));
    const sheet = (n: string) => n.includes('/worksheets/');
    const name = [...all.keys()].find(sheet)!;
    // The refused part comes first, so the read stops with the other items not visited.
    const items = new Map<string, Uint8Array>([
      [name, new TextEncoder().encode(`<worksheet xmlns="${NS_X}"><sheetData>`)],
    ]);
    for (const [n, d] of all) if (n !== name) items.set(n, d);
    const place = positionOf(items, sheet);
    expect(place).toEqual({ at: 0, size: all.size });
    const bytes = writeZip(items);
    const r = counted(bytes);
    expect(r.result.ok).toBe(false);
    expect(r.counts.inflation).toBe('complete');
    expect({ entries: r.counts.entries, expandedBytes: r.counts.expandedBytes }).toEqual(
      inflated(bytes)
    );
    expect(r.counts.cells).toBe(0);
    expect(r.counts.xmlParts).toBeLessThan(r.counts.entries);
    expect(r.counts.peakXmlDecodeBytes).toBeGreaterThan(0);
  });

  test('a package with no workbook part refuses as readXlsx does, after counting its items', () => {
    const items = itemsOf(grid(1, 1));
    items.delete('/xl/workbook.xml');
    const bytes = writeZip(items);
    const r = counted(bytes);
    expect(r.result.ok).toBe(false);
    expect({ entries: r.counts.entries, expandedBytes: r.counts.expandedBytes }).toEqual(
      inflated(bytes)
    );
  });

  test('a read that completes reports complete inflation, with the same totals', () => {
    const bytes = grid(2, 3);
    const r = counted(bytes);
    expect(r.counts.inflation).toBe('complete');
    expect({ entries: r.counts.entries, expandedBytes: r.counts.expandedBytes }).toEqual(
      inflated(bytes)
    );
  });
});

describe('fault controls: each count follows its input', () => {
  const base = counted(grid(3, 3)).counts;

  test('one more cell: one more typed cell, and its x:c and x:v elements', () => {
    const more = counted(grid(3, 3, row(4, [c('A4', 1)]))).counts;
    expect(more.cells - base.cells).toBe(1);
    expect(more.parsedElements - base.parsedElements).toBe(3); // row, c, v
  });

  test('one more binary item: one more entry and its bytes, no XML part', () => {
    const zip = readZip(grid(3, 3));
    if (!zip.ok) throw new Error('zip');
    const blob = new Uint8Array(1000).fill(1);
    const entries = new Map(zip.entries);
    entries.set('/xl/media/blob.bin', blob);
    const more = counted(writeZip(entries)).counts;
    expect(more.entries - base.entries).toBe(1);
    expect(more.expandedBytes - base.expandedBytes).toBe(1000);
    expect(more.xmlParts).toBe(base.xmlParts);
  });

  test('a longer largest part: the decode peak follows its code units', () => {
    const strings = Array.from({ length: 2_000 }, (_, i) => `longer text number ${i}`);
    const bytes = buildXlsx({
      strings,
      sheets: [{ name: 'S', rows: row(1, [c('A1', 0, { t: 's' })]) }],
    });
    const r = counted(bytes);
    if (!r.result.ok) throw new Error('read');
    expect(r.counts.peakXmlDecodeBytes).toBe(expectedOf(bytes, r.result.pkg).peakXmlDecodeBytes);
    expect(r.counts.peakXmlDecodeBytes).toBeGreaterThan(base.peakXmlDecodeBytes);
  });
});

describe('the parse tally', () => {
  const xml = `<worksheet xmlns="${NS_X}"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>`;

  test('a tally counts the elements and typed cells, and changes no tree', () => {
    const tally = { elements: 0, cells: 0 };
    const limits = { maxBytes: 1 << 20 };
    const plain = parseXmlPart('/xl/worksheets/sheet1.xml', xml, limits);
    const counted = parseXmlPart('/xl/worksheets/sheet1.xml', xml, talliedLimits(limits, tally));
    expect(counted).toEqual(plain);
    expect(tally).toEqual({ elements: 5, cells: 1 });
  });

  test('plain limits carry no tally, so the editor read counts nothing', () => {
    expect(tallyOf({ maxBytes: 1 << 20 })).toBeUndefined();
    expect(tallyOf(undefined)).toBeUndefined();
  });
});
