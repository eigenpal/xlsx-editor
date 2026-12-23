// The shared parts of the evidence modules of the action inventory (change
// `workbook-action-performance`, tasks 1.2, 1.3, 2.2, 4.3 and 4.4): the shape of one check, the
// consumer ID of a site, and the workbook helpers. Each focused module (`clear-checks.ts`,
// `edit-checks.ts`, `batch-checks.ts`, `save-checks.ts`, `layout-checks.ts`, `geometry-checks.ts`,
// `history-checks.ts` and `automation-checks.ts`) gives its cases and the consumer IDs that they
// cover, and `store-checks.ts` runs and verifies them all. A module reads no file and no private data.

import type { PackagePart, XlsxPackage } from '../../../packages/core/src/store/package/package.ts';
import type { XmlPart } from '../../../packages/core/src/store/package/tree.ts';
import { workbookIndex } from '../../../packages/core/src/store/workbook/workbook-index.ts';

export type { Call, StoreCase } from './check-case.ts';

/** The consumer ID of the inventory for the `n`th read of `reader` in `path#symbol`. */
export const consumerId = (path: string, symbol: string, reader: string, n: number): string =>
  `consumer:packages/core/src/${path}#${symbol}:${reader}:${n}`;

export const sheet = (name: string, rows: string) => ({ name, rows });

export function partOf(pkg: XlsxPackage, name: string): PackagePart {
  const part = pkg.parts.get(name);
  if (!part) throw new Error(`the generated workbook has no part ${name}`);
  return part;
}

export function firstSheet(pkg: XlsxPackage): string {
  const name = workbookIndex(pkg)?.sheets[0]?.partName;
  if (!name) throw new Error('the generated workbook has no first sheet');
  return name;
}

export function sheetXml(pkg: XlsxPackage): XmlPart {
  const part = partOf(pkg, firstSheet(pkg));
  if (part.kind !== 'xml') throw new Error('the first sheet is not XML');
  return part.xml;
}
