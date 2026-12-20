// The expected package counts of an open, by another route than the counted read: the ZIP items
// from `readZip`, and the XML parts, elements, typed cells and decoded text from a walk of the
// plain `readXlsx` result. The checks compare the counts of `openWorkbookSnapshot` and of the
// supervisor's `workbook-opened` event with these, so no count is pinned by hand.
// Each non-interleaved part uses one ZIP item. The count includes the Media Types stream
// (ECMA-376 Part 2, 7.3.2 and 7.3.7). A typed cell is `x:c` (`CT_Cell`, Part 1, 18.3.1.4)
// in `x:row` (`CT_Row`, 18.3.1.73) in `x:sheetData` (`CT_SheetData`, 18.3.1.80).
import { readZip } from '../../../../packages/ooxml-core/src/index.ts';
import {
  decodeXml,
  readXlsx,
  type Element,
  type PackageReadCounts,
} from '../../../../packages/core/src/store/index.ts';

/** The counts that an open reports, without `inflation`, which the worker boundary drops. */
export type RouteCounts = Omit<PackageReadCounts, 'inflation'>;

export const COUNT_FIELDS = [
  'compressedBytes',
  'entries',
  'expandedBytes',
  'xmlParts',
  'parsedElements',
  'cells',
  'peakXmlDecodeBytes',
] as const satisfies readonly (keyof RouteCounts)[];

function walk(root: Element, visit: (e: Element) => void): void {
  const open: Element[] = [root];
  for (let e = open.pop(); e; e = open.pop()) {
    visit(e);
    for (const n of e.children) if (n.type === 'element') open.push(n);
  }
}

/** The counts of a package that reads, or `null` when it does not read. */
export function routeCounts(bytes: Uint8Array): RouteCounts | null {
  const zip = readZip(bytes);
  const read = readXlsx(bytes);
  if (!zip.ok || !read.ok) return null;
  let expandedBytes = 0;
  for (const data of zip.entries.values()) expandedBytes += data.byteLength;
  let xmlParts = 0;
  let parsedElements = 0;
  let cells = 0;
  let peakXmlDecodeBytes = 0;
  for (const part of read.pkg.parts.values()) {
    if (part.kind !== 'xml') continue;
    xmlParts += 1;
    walk(part.xml.root, (e) => {
      parsedElements += 1;
      if (e.kind === 'cell') cells += 1;
    });
    const data = zip.entries.get(part.partName);
    if (data) peakXmlDecodeBytes = Math.max(peakXmlDecodeBytes, 2 * decodeXml(data).length);
  }
  return {
    compressedBytes: bytes.byteLength,
    entries: zip.entries.size,
    expandedBytes,
    xmlParts,
    parsedElements,
    cells,
    peakXmlDecodeBytes,
  };
}

/** Whether every count of `actual` equals the route's count. */
export function sameCounts(actual: RouteCounts | undefined, route: RouteCounts | null): boolean {
  return (
    actual !== undefined &&
    route !== null &&
    COUNT_FIELDS.every((field) => actual[field] === route[field])
  );
}
