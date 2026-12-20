// The executed checks of the stale calculation flag site `withFullCalcOnLoad` (`calc.ts`), which
// reads the workbook index (`store.workbookIndex`) and sets `x:calcPr/@fullCalcOnLoad="1"`
// through the part helper that the history charge shares (`withFullCalcOnLoadPart`). Each case
// opens a generated workbook from its bytes, runs the site once, and observes the result, the
// index of both packages, the order of the workbook children, the attributes of `x:calcPr`, the
// parts that the edit copied, and the list slots that the part helper counts for the same part
// (`SlotCount`, as the history charge reads it).
//
// The content, by ECMA-376 Part 1:
// - `x:calcPr` (`CT_CalcPr`, 18.2.2) is optional in `x:workbook`. Its `@fullCalcOnLoad` is an
//   `xsd:boolean`, `false` when absent, so `1` and `true` both hold the flag and `0` does not.
// - `x:workbook` (`CT_Workbook`, 18.2.27) is a sequence: `x:calcPr` comes after
//   `x:workbookPr` (18.2.28), `x:bookViews` (18.2.1), `x:sheets` (18.2.20) and
//   `x:definedNames` (18.2.6), and before `x:oleSize` (`CT_OleSize`, 18.2.16).
// - The workbook part (12.3.23) is the target of the package relationship. A package that lacks
//   it, or keeps it as unread bytes, has no workbook index, and the site changes nothing.
//
// Each case starts cold: the package comes from new bytes, so its index is not built. A `warm`
// case reads the index first. The site must leave the index of the old package as it was, and
// the new package must give its own index. A value of the workbook never leaves a case: each
// read becomes a count, a boolean, or a list of element and attribute names.

import { createHash } from 'node:crypto';
import { buildXlsx, c, row, type FixtureWorkbook } from '../../../fixtures/builder.ts';
import { readZip, writeZip } from '../../../../packages/ooxml-core/src/zip.ts';
import {
  mainWorkbookPart,
  readXlsx,
  xmlPartOf,
  type PackagePart,
  type XlsxPackage,
} from '../../../../packages/core/src/store/package/package.ts';
import { child } from '../../../../packages/core/src/store/package/query.ts';
import type { Element } from '../../../../packages/core/src/store/package/tree.ts';
import {
  sameNode,
  withFullCalcOnLoad,
  withFullCalcOnLoadPart,
} from '../../../../packages/core/src/store/store/calc.ts';
import { workbookIndex } from '../../../../packages/core/src/store/workbook/workbook-index.ts';

/** The inventory subject of the site. */
export const SITE =
  'consumer:packages/core/src/store/store/calc.ts#withFullCalcOnLoad:store.workbookIndex:1';

/** The site, or a fault of a test in its place. */
export type Flag = (pkg: XlsxPackage) => XlsxPackage | undefined;

export type Observed = string | number | boolean | null;
export type Observation = Readonly<Record<string, Observed>>;

/** The calculation properties as the builder writes them when a case sets none. */
const DEFAULT_CALC_PR = '<calcPr calcId="191029"/>';

/** The generated workbooks. `dropCalcPr` writes the workbook part without `x:calcPr`. */
const BOOKS = {
  plain: { calcPr: 'calcId="191029"' },
  flagFalse: { calcPr: 'calcId="191029" fullCalcOnLoad="0"' },
  flagOne: { calcPr: 'calcId="191029" fullCalcOnLoad="1"' },
  flagTrue: { calcPr: 'calcId="191029" fullCalcOnLoad="true"' },
  noCalcPr: { dropCalcPr: true },
  namesNoCalcPr: {
    dropCalcPr: true,
    definedNames: '<definedName name="N">S!$A$1</definedName>',
    afterCalcPr: '<oleSize ref="A1:B2"/>',
  },
} as const satisfies Record<
  string,
  Partial<Pick<FixtureWorkbook, 'calcPr' | 'definedNames' | 'afterCalcPr'>> & {
    readonly dropCalcPr?: true;
  }
>;
export type BookKey = keyof typeof BOOKS;

const bytesCache = new Map<BookKey, Uint8Array>();

/** The bytes of `key`: one worksheet with a value and a formula, and its calculation flag. */
export function bookBytes(key: BookKey): Uint8Array {
  const hit = bytesCache.get(key);
  if (hit) return hit;
  const { dropCalcPr, ...wb } = { dropCalcPr: false, ...BOOKS[key] };
  const built = buildXlsx({
    sheets: [{ name: 'S', rows: row(1, [c('A1', 1), c('B1', 2, { f: 'A1*2' })]) }],
    ...wb,
  });
  let bytes = built;
  if (dropCalcPr) {
    const zip = readZip(built);
    if (!zip.ok) throw new Error('the generated workbook is not a zip');
    const entries = new Map(zip.entries);
    const text = new TextDecoder().decode(entries.get('/xl/workbook.xml'));
    if (text.split(DEFAULT_CALC_PR).length !== 2) throw new Error('no calculation properties');
    entries.set('/xl/workbook.xml', new TextEncoder().encode(text.replace(DEFAULT_CALC_PR, '')));
    bytes = writeZip(entries);
  }
  bytesCache.set(key, bytes);
  return bytes;
}

/**
 * How a case changes the package after the read: `missing` removes the workbook part, and
 * `bytes` keeps it as unread bytes, as the reader keeps a part that it cannot parse.
 */
export type Compose = 'none' | 'missing' | 'bytes';

export interface FlagCase {
  /** The stable check ID. */
  readonly check: string;
  /** `positive` proves the edit; `control` proves that the site changes nothing. */
  readonly role: 'positive' | 'control';
  /** The outcome code of the case. */
  readonly expected: string;
  readonly book: BookKey;
  readonly warm: boolean;
  readonly compose: Compose;
  /** What the case must observe, fixed before the run. */
  readonly want: Observation;
}

/** The observation of a run that changed nothing: the package and its index stay. */
const KEPT = { changed: false, after: null, order: null, calcPr: null, copied: 0 } as const;

export const CASES: readonly FlagCase[] = [
  {
    check: 'calc-flag.cold.flag-absent',
    role: 'positive',
    expected: 'flag-added',
    book: 'plain',
    warm: false,
    compose: 'none',
    // 4 children and 1 attribute read, then each list read again to copy it: 4 + 1 + 8 + 2.
    want: {
      changed: true,
      after: true,
      old: false,
      order: 'workbookPr,bookViews,sheets,calcPr',
      calcPr: 'calcId,fullCalcOnLoad=1',
      copied: 1,
      shared: 3,
      helper: true,
      slots: 15,
    },
  },
  {
    check: 'calc-flag.warm.flag-absent',
    role: 'positive',
    expected: 'flag-added',
    book: 'plain',
    warm: true,
    compose: 'none',
    want: {
      changed: true,
      after: true,
      old: false,
      indexKept: true,
      order: 'workbookPr,bookViews,sheets,calcPr',
      calcPr: 'calcId,fullCalcOnLoad=1',
      copied: 1,
      shared: 3,
      helper: true,
      slots: 15,
    },
  },
  {
    check: 'calc-flag.cold.flag-false',
    role: 'positive',
    expected: 'flag-set',
    book: 'flagFalse',
    warm: false,
    compose: 'none',
    // The attribute is replaced in place, never added twice: 4 + 2 + 8 + 4.
    want: {
      changed: true,
      after: true,
      old: false,
      order: 'workbookPr,bookViews,sheets,calcPr',
      calcPr: 'calcId,fullCalcOnLoad=1',
      copied: 1,
      shared: 3,
      helper: true,
      slots: 18,
    },
  },
  {
    check: 'calc-flag.warm.position-last',
    role: 'positive',
    expected: 'calc-pr-added',
    book: 'noCalcPr',
    warm: true,
    compose: 'none',
    // A new `x:calcPr` after `x:sheets`: 3 children read, then copied: 3 + 6.
    want: {
      changed: true,
      after: true,
      old: false,
      indexKept: true,
      order: 'workbookPr,bookViews,sheets,calcPr',
      calcPr: 'fullCalcOnLoad=1',
      copied: 1,
      shared: 3,
      helper: true,
      slots: 9,
    },
  },
  {
    check: 'calc-flag.cold.position-before-ole-size',
    role: 'positive',
    expected: 'calc-pr-added',
    book: 'namesNoCalcPr',
    warm: false,
    compose: 'none',
    // After `x:definedNames` and before `x:oleSize`: 5 + 10.
    want: {
      changed: true,
      after: true,
      old: false,
      order: 'workbookPr,bookViews,sheets,definedNames,calcPr,oleSize',
      calcPr: 'fullCalcOnLoad=1',
      copied: 1,
      shared: 5,
      helper: true,
      slots: 15,
    },
  },
  {
    check: 'calc-flag.warm.existing-one',
    role: 'control',
    expected: 'flag-kept',
    book: 'flagOne',
    warm: true,
    compose: 'none',
    // The flag holds: only the search reads, 4 + 2, and no copy.
    want: { ...KEPT, old: true, indexKept: true, helper: true, slots: 6 },
  },
  {
    check: 'calc-flag.cold.existing-true',
    role: 'control',
    expected: 'flag-kept',
    book: 'flagTrue',
    warm: false,
    compose: 'none',
    want: { ...KEPT, old: true, helper: true, slots: 6 },
  },
  {
    check: 'calc-flag.cold.missing-part',
    role: 'control',
    expected: 'refused',
    book: 'plain',
    warm: false,
    compose: 'missing',
    want: { ...KEPT, old: null, helper: null, slots: null },
  },
  {
    check: 'calc-flag.warm.unread-part',
    role: 'control',
    expected: 'refused',
    book: 'plain',
    warm: true,
    compose: 'bytes',
    want: { ...KEPT, old: null, indexKept: true, helper: null, slots: null },
  },
];

function open(bytes: Uint8Array): XlsxPackage {
  const read = readXlsx(bytes);
  if (!read.ok) throw new Error('the generated workbook does not open');
  return read.pkg;
}

/** The bytes of the zip entry of part `name` in the workbook `key`. */
function entryOf(key: BookKey, name: string): Uint8Array {
  const zip = readZip(bookBytes(key));
  const bytes = zip.ok ? zip.entries.get(name) : undefined;
  if (!bytes) throw new Error('the generated workbook has no such entry');
  return bytes;
}

/** The package of a case: read from its bytes, then changed as `compose` says. */
function packageOf(k: FlagCase): XlsxPackage {
  const pkg = open(bookBytes(k.book));
  if (k.compose === 'none') return pkg;
  const main = mainWorkbookPart(pkg);
  const part = main === undefined ? undefined : pkg.parts.get(main);
  if (!main || part?.kind !== 'xml') throw new Error('the generated workbook has no workbook part');
  const parts = new Map<string, PackagePart>(pkg.parts);
  if (k.compose === 'missing') parts.delete(main);
  else parts.set(main, { kind: 'binary', partName: main, bytes: entryOf(k.book, main) });
  return { parts };
}

const names = (root: Element) =>
  root.children.flatMap((n) => (n.type === 'element' ? [n.local] : [])).join(',');

/** The attribute names of `x:calcPr`, with the value of the flag only. */
const calcPrOf = (root: Element) =>
  (child(root, 'x:calcPr')?.attrs ?? [])
    .map((a) => (a.local === 'fullCalcOnLoad' ? `${a.local}=${a.value}` : a.local))
    .join(',');

/** Run `k` with `flag` in place of the site. A throw is an incomplete run. */
export function observe(k: FlagCase, flag: Flag = withFullCalcOnLoad): Observation | null {
  try {
    const pkg = packageOf(k);
    const warmIndex = k.warm ? workbookIndex(pkg) : undefined;
    const before = xmlPartOf(pkg, mainWorkbookPart(pkg));
    const next = flag(pkg);
    const index = workbookIndex(pkg);
    const seen: Record<string, Observed> = {
      changed: next !== undefined,
      old: index?.fullCalcOnLoad ?? null,
      copied: next ? [...next.parts].filter(([n, p]) => pkg.parts.get(n) !== p).length : 0,
    };
    if (k.warm) seen.indexKept = index === warmIndex;
    // The part helper on the part that the site read, as the history charge calls it.
    let slots = 0;
    const helper = before ? withFullCalcOnLoadPart(before, (n) => (slots += n)) : undefined;
    seen.slots = before ? slots : null;
    const after = next ? xmlPartOf(next, mainWorkbookPart(next)) : undefined;
    seen.after = next ? (workbookIndex(next)?.fullCalcOnLoad ?? null) : null;
    seen.order = after ? names(after.root) : null;
    seen.calcPr = after ? calcPrOf(after.root) : null;
    if (after && before)
      seen.shared = after.root.children.filter((n) => before.root.children.includes(n)).length;
    // The site and the helper make the same root, or the site keeps the package when the
    // helper keeps the part.
    seen.helper = before
      ? helper && after
        ? sameNode(after.root, helper.root) && after.nextId === helper.nextId
        : !helper && !after
      : null;
    return seen;
  } catch {
    return null;
  }
}

/** The outcome of `seen` against `k`: its expected code, `mismatch.<key>`, or `incomplete`. */
export function outcomeOf(k: Pick<FlagCase, 'want' | 'expected'>, seen: Observation | null) {
  if (!seen) return 'incomplete';
  for (const [key, value] of Object.entries(k.want)) {
    if (!Object.hasOwn(seen, key)) return 'incomplete';
    if (seen[key] !== value) return `mismatch.${key.toLowerCase()}`;
  }
  return k.expected;
}

const sha256 = (data: Uint8Array | string) => createHash('sha256').update(data).digest('hex');

/** The digest of the check ID, the bytes of its workbook, and its fixed input. */
export function inputDigest(k: FlagCase): string {
  const input = JSON.stringify([k.check, k.book, k.warm, k.compose, k.want]);
  return sha256(`${sha256(bookBytes(k.book))}\0${input}`);
}
