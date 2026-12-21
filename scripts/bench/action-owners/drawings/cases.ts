// The executed checks of the drawing sites that the chart change touches (change
// `workbook-diagrams`, tasks 1.3 and 1.4; work check `drawing.preview` of
// `openspec/changes/workbook-pro-modules/work-checks.md`): the sheet add and move of
// `sheet-ops.ts` with a chart range across sheets, the scan of the parts that a drawing links to
// in `structureBlocker` with the verdict that a sheet keeps across revisions
// (`sheet-verdicts.ts`), and the release of `DrawingPreviewCache.dispose`. Each case runs one
// checked production function on a generated workbook, and fixes its result and its work before
// the run. Every site has a positive case and a fault control with another outcome in each
// required state. The cases read no file and no private data.
//
// The generated workbooks, by ECMA-376 Part 1 (Transitional namespaces, Part 4):
// - A Chart part (14.2.1, root `c:chartSpace`) whose formula (`c:f`, 21.2.2.65) holds a range
//   across sheets (`A:C!$B$1`), found by its content type or by the chart relationship of a
//   Drawings part (12.3.8) only.
// - A Drawings part (12.3.8) that relates to a part that the engine does not model, or to a
//   hyperlink, whose target is a location in the workbook (`#A1`) or a web address.
// - A chart part, or a part that a drawing links to, whose bytes are not text (`NOT_TEXT`): the
//   scan cannot read a range or a sheet name in it, so the edit is refused as unchecked.

import type { Adapter, SubjectState } from '../../action-inventory/index.ts';
import { buildXlsx, c, row, NS_R, type FixtureWorkbook } from '../../../fixtures/builder.ts';
import type {
  PackagePart,
  XlsxPackage,
} from '../../../../packages/core/src/store/package/package.ts';
import { applySheetOp } from '../../../../packages/core/src/store/structure/sheet-ops.ts';
import { withPart } from '../../../../packages/core/src/store/store/cells.ts';
import { structureBlocker } from '../../../../packages/core/src/store/structure/structure.ts';
import { workbookIndex } from '../../../../packages/core/src/store/workbook/workbook-index.ts';
import {
  DrawingPreviewCache,
  isRefusal,
  type DrawingPreviewLimits,
  type DrawingPreviewWork,
} from '../../../../packages/core/src/store/drawing-preview/preview-cache.ts';
import type { OpRejection, OpResult } from '../../../../packages/core/src/store/store/ops.ts';

export { buildXlsx };

/** The owner name: every check ID starts with it. */
export const OWNER = 'drawings';

/** One site that the checks cover, as the inventory must list it. */
export interface Site {
  /** A constant label for errors. It names no path. */
  readonly label: string;
  readonly kind: 'consumer' | 'route';
  readonly adapters: readonly Adapter[];
  readonly states: readonly Extract<SubjectState, 'active' | 'disposed'>[];
  /** The calls or counters that every record of the site must show as nonzero. */
  readonly calls: readonly string[];
}

const OPS = 'consumer:packages/core/src/store/structure/sheet-ops.ts';
export const ADD = `${OPS}#addSheet:store.workbookIndex:1`;
export const APPLY_ADD = `${OPS}#applySheetOp:store.workbookIndex:1`;
export const APPLY_MOVE = `${OPS}#applySheetOp:store.workbookIndex:4`;
export const MOVE = `${OPS}#moveSheet:store.workbookIndex:1`;
export const STRUCTURE =
  'consumer:packages/core/src/store/structure/structure.ts#structureBlocker:store.sheetIndex:1';
export const DISPOSE = 'lifecycle:core/DrawingPreviewCache:dispose>DrawingPreviewCache.dispose';

const OP_CALLS = ['applySheetOp'];

/** The fixed sites, with the adapters and states that the inventory must give each. */
export const SITES: Readonly<Record<string, Site>> = {
  [ADD]: op('drawings.site.add-sheet'),
  [APPLY_ADD]: op('drawings.site.apply-add'),
  [APPLY_MOVE]: op('drawings.site.apply-move'),
  [MOVE]: op('drawings.site.move-sheet'),
  [STRUCTURE]: {
    label: 'drawings.site.structure-blocker',
    kind: 'consumer',
    adapters: ['core'],
    states: ['active'],
    calls: ['structureBlocker', 'structureChecks', 'structureSheetVisits', 'sheetIndexBuilds'],
  },
  [DISPOSE]: {
    label: 'drawings.site.preview-dispose',
    kind: 'route',
    adapters: ['core'],
    states: ['active', 'disposed'],
    calls: ['DrawingPreviewCache', 'dispose'],
  },
};

function op(label: string): Site {
  return { label, kind: 'consumer', adapters: ['core'], states: ['active'], calls: OP_CALLS };
}

// ---------------------------------------------------------------- generated workbooks

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG_RELS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const NS_C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const CHART_CT = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml';

export const CHART_PART = '/xl/charts/chart1.xml';
export const WORKBOOK_PART = '/xl/workbook.xml';

const bytes = (text: string) => new TextEncoder().encode(text);
const relsXml = (...rels: string[]) =>
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${PKG_RELS}">` +
  rels.join('') +
  '</Relationships>';
const relXml = (id: string, type: string, target: string, external = false) =>
  `<Relationship Id="${id}" Type="${type}" Target="${target}"${external ? ' TargetMode="External"' : ''}/>`;

/** A Chart part with one series whose values come from `formula`. */
export const chartXml = (formula: string) =>
  `<c:chartSpace xmlns:c="${NS_C}" xmlns:r="${NS_R}"><c:chart><c:plotArea><c:barChart>` +
  `<c:ser><c:val><c:numRef><c:f>${formula}</c:f></c:numRef></c:val></c:ser>` +
  '</c:barChart></c:plotArea></c:chart></c:chartSpace>';

/** Bytes that are not text: not valid UTF-8, with a NUL character and no byte order mark. */
export const NOT_TEXT = new Uint8Array([0x00, 0x80, 0x41, 0x00]);

/** The range across sheets `A:C`, and a formula on one sheet only. */
export const SPAN = 'A:C!$B$1:$B$2';
export const ONE_SHEET = 'A!$B$1:$B$2';

const plain = (name: string) => ({ name, rows: row(1, [c('A1', 1), c('B1', 2)]) });

/**
 * Three worksheets `A`, `B`, `C`, and a Chart part with `formula`. `typed`: the chart has the
 * chart content type and no relationship. `linked`: the chart part has the default content type,
 * and the drawing of `A` relates to it with the chart relationship type.
 */
export function chartBook(
  formula: string,
  how: 'typed' | 'linked',
  raw?: Uint8Array
): FixtureWorkbook {
  const chart = raw ?? bytes(chartXml(formula));
  if (how === 'typed')
    return {
      sheets: [plain('A'), plain('B'), plain('C')],
      extraParts: [[CHART_PART, CHART_CT, chart]],
    };
  return {
    sheets: [{ ...plain('A'), drawing: { anchors: '' } }, plain('B'), plain('C')],
    extraParts: [
      [CHART_PART, '', chart],
      [
        '/xl/drawings/_rels/drawing1.xml.rels',
        '',
        bytes(relsXml(relXml('rId1', `${REL}/chart`, '../charts/chart1.xml'))),
      ],
    ],
  };
}

/** The variants of the structure workbook: sheets `S` and `T`. */
export type StructureBook =
  | { readonly kind: 'linked'; readonly text: string }
  | { readonly kind: 'chain'; readonly text: string }
  | { readonly kind: 'unchecked' }
  | { readonly kind: 'rows-out-of-order' }
  | { readonly kind: 'hyperlink'; readonly target: string; readonly external: boolean };

/**
 * `linked`: the drawing of `T` relates to a part that the engine does not model, with `text`.
 * `chain`: that part holds no text and relates to a second part with `text`.
 * `unchecked`: that part holds `NOT_TEXT`.
 * `rows-out-of-order`: the rows of `T` are not in ascending order (Part 1, 18.3.1.73).
 * `hyperlink`: the drawing of `S`, the edited sheet, relates to a hyperlink `target`.
 */
export function structureBook(v: StructureBook): FixtureWorkbook {
  const s = plain('S');
  const t = plain('T');
  const custom = `${REL}/customXml`;
  switch (v.kind) {
    case 'linked':
    case 'chain':
    case 'unchecked':
      return {
        sheets: [s, { ...t, drawing: { anchors: '' } }],
        extraParts: [
          [
            '/xl/drawings/_rels/drawing2.xml.rels',
            '',
            bytes(relsXml(relXml('rId1', custom, '../custom/item1.xml'))),
          ],
          [
            '/xl/custom/item1.xml',
            '',
            v.kind === 'unchecked'
              ? NOT_TEXT
              : bytes(v.kind === 'linked' ? `<d>${v.text}</d>` : '<d/>'),
          ],
          ...(v.kind === 'chain'
            ? ([
                [
                  '/xl/custom/_rels/item1.xml.rels',
                  '',
                  bytes(relsXml(relXml('rId1', custom, 'item2.xml'))),
                ],
                ['/xl/custom/item2.xml', '', bytes(`<d>${v.text}</d>`)],
              ] as const)
            : []),
        ],
      };
    case 'rows-out-of-order':
      return {
        sheets: [s, { name: 'T', rows: row(2, [c('A2', 2)]) + row(1, [c('A1', 1)]) }],
      };
    case 'hyperlink':
      return {
        sheets: [{ ...s, drawing: { anchors: '' } }, t],
        extraParts: [
          [
            '/xl/drawings/_rels/drawing1.xml.rels',
            '',
            bytes(relsXml(relXml('rId1', `${REL}/hyperlink`, v.target, v.external))),
          ],
        ],
      };
  }
}

// ---------------------------------------------------------------- cases

/** A wrapped production call: the engine counts it and records its arguments. */
export type Call = <A extends unknown[], R>(
  name: string,
  fn: (...args: A) => R
) => (...args: A) => R;

/** One check. */
export interface OwnerCase {
  /** The stable check ID. It starts with `OWNER`. */
  readonly check: string;
  readonly ids: readonly string[];
  readonly state: 'active' | 'disposed';
  /** The workbooks, each built and opened fresh before the run. */
  readonly books: readonly FixtureWorkbook[];
  /** The result and the pinned work, fixed before the run. */
  readonly expected: { readonly result: unknown; readonly work: Readonly<Record<string, number>> };
  readonly run: (pkgs: readonly XlsxPackage[], call: Call) => unknown;
}

/** `pkg` without the part `name`. */
export const without = (pkg: XlsxPackage, name: string): XlsxPackage => {
  const parts = new Map(pkg.parts);
  parts.delete(name);
  return { parts };
};

const refusal = (r: OpRejection) => ({ ok: false, code: r.code, kind: r.about?.kind ?? null });
const accepted = (r: OpResult) =>
  r.ok
    ? { ok: true, sheets: workbookIndex(r.pkg)?.sheets.map((s) => s.name) ?? null }
    : refusal(r.rejection);
const blockerOf = (r: OpRejection | undefined) =>
  r ? { code: r.code, kind: r.about?.kind ?? null, name: r.about?.name ?? null } : null;

const addAt =
  (index: number, drop = false): OwnerCase['run'] =>
  ([pkg], call) =>
    accepted(
      call('applySheetOp', applySheetOp)(drop ? without(pkg!, WORKBOOK_PART) : pkg!, {
        op: 'addSheet',
        name: 'N',
        index,
      })
    );
const moveTo =
  (sheet: string, index: number, drop = false): OwnerCase['run'] =>
  ([pkg], call) =>
    accepted(
      call('applySheetOp', applySheetOp)(drop ? without(pkg!, WORKBOOK_PART) : pkg!, {
        op: 'moveSheet',
        sheet,
        index,
      })
    );
/** A move whose refusal also says whether the cause could not be read. */
const moveRead =
  (sheet: string, index: number): OwnerCase['run'] =>
  ([pkg], call) => {
    const r = call('applySheetOp', applySheetOp)(pkg!, { op: 'moveSheet', sheet, index });
    return r.ok
      ? accepted(r)
      : { ...refusal(r.rejection), unreadable: r.rejection.causeUnreadable === true };
  };
const blockS: OwnerCase['run'] = ([pkg], call) =>
  blockerOf(call('structureBlocker', structureBlocker)(pkg!, 'S'));
/**
 * Two checks: of the first workbook, then of a revision of it that takes `name` from the second
 * workbook and keeps every other part by identity, as an edit does.
 */
const blockRevision =
  (name: string): OwnerCase['run'] =>
  ([pkg, other], call) => {
    const part = other!.parts.get(name);
    if (!part) throw new Error('the generated workbook has no such part');
    const check = call('structureBlocker', structureBlocker);
    return [blockerOf(check(pkg!, 'S')), blockerOf(check(withPart(pkg!, part), 'S'))];
  };

const SPAN_REFUSED = { ok: false, code: 'sheet-range-blocked', kind: 'chart' };
const NO_WORKBOOK = { ok: false, code: 'unsupported-package', kind: null };
const STRUCTURE_WORK = {
  structureChecks: 1,
  structureSheetVisits: 2,
  structureSheetReuses: 0,
  sheetIndexBuilds: 2,
  structureLinkedRecords: 0,
  structureLinkedRefs: 0,
  structureLinkedLookups: 0,
};
/**
 * One check of a sheet whose drawing links to a part: one shared record, with `refs` weak
 * references, to the drawing and to each part that a name of its scan finds (`sheet-verdicts.ts`).
 * A name that finds no part (an absent relationships part) adds no reference.
 */
const linkedWork = (refs: number) => ({
  ...STRUCTURE_WORK,
  structureLinkedRecords: 1,
  structureLinkedRefs: refs,
});
/** The drawing, its relationships part and the linked part. */
const LINKED_WORK = linkedWork(3);
const LINKED = { code: 'structure-blocked', kind: 'linked-content', name: 'T' };

/** The chart part of a workbook, as the package keeps it. */
const chartOf = (pkg: XlsxPackage): PackagePart => {
  const part = pkg.parts.get(CHART_PART);
  if (!part) throw new Error('the generated workbook has no chart part');
  return part;
};
/** The bytes of the chart of the cache cases: the decode and the retained cost. */
const CHART_BYTES = chartXml(SPAN).length;

const PICKED: readonly (keyof DrawingPreviewWork)[] = [
  'decodedObjects',
  'decodedBytes',
  'cacheHits',
  'refusedParts',
  'notRetained',
  'modelsBuilt',
];

/** A cache with `limits`, and wrapped calls of its methods. */
function cacheCalls(call: Call, limits: Partial<DrawingPreviewLimits>) {
  const cache = call('DrawingPreviewCache', (l: Partial<DrawingPreviewLimits>) => {
    return new DrawingPreviewCache(l);
  })(limits);
  const read = call('xml', (part: PackagePart) => {
    const xml = cache.xml(part);
    return isRefusal(xml) ? xml.reason : xml.root.local;
  });
  const derived = call('derived', (part: PackagePart) => {
    const out = cache.derived(part, 'root', (xml) => xml.root.local);
    return isRefusal(out) ? out.reason : out;
  });
  const dispose = call('dispose', () => cache.dispose());
  const held = () => ({ size: cache.size(), retained: cache.retainedBytes() });
  const work = () => {
    const all = cache.work();
    return Object.fromEntries(PICKED.map((k) => [k, all[k]]));
  };
  return { read, derived, dispose, held, work };
}

const zeroWork = { ...Object.fromEntries(PICKED.map((k) => [k, 0])) };

const CASES: readonly OwnerCase[] = [
  {
    check: 'drawings.sheet-ops.add-inside-chart-span',
    ids: [ADD, APPLY_ADD],
    state: 'active',
    books: [chartBook(SPAN, 'typed')],
    expected: { result: SPAN_REFUSED, work: {} },
    run: addAt(1),
  },
  {
    check: 'drawings.sheet-ops.add-after-chart-span',
    ids: [ADD, APPLY_ADD],
    state: 'active',
    books: [chartBook(SPAN, 'typed')],
    // A sheet added at the end never falls inside a range.
    expected: { result: { ok: true, sheets: ['A', 'B', 'C', 'N'] }, work: {} },
    run: addAt(3),
  },
  {
    check: 'drawings.sheet-ops.add-inside-one-sheet',
    ids: [ADD, APPLY_ADD],
    state: 'active',
    books: [chartBook(ONE_SHEET, 'typed')],
    expected: { result: { ok: true, sheets: ['A', 'N', 'B', 'C'] }, work: {} },
    run: addAt(1),
  },
  {
    check: 'drawings.sheet-ops.add-no-workbook',
    ids: [ADD, APPLY_ADD],
    state: 'active',
    books: [chartBook(SPAN, 'typed')],
    expected: { result: NO_WORKBOOK, work: {} },
    run: addAt(1, true),
  },
  {
    check: 'drawings.sheet-ops.move-chart-span',
    ids: [MOVE, APPLY_MOVE],
    state: 'active',
    books: [chartBook(SPAN, 'typed')],
    expected: { result: SPAN_REFUSED, work: {} },
    run: moveTo('C', 1),
  },
  {
    check: 'drawings.sheet-ops.move-linked-chart-span',
    ids: [MOVE, APPLY_MOVE],
    state: 'active',
    books: [chartBook(SPAN, 'linked')],
    // The chart part has no chart content type: its drawing relationship makes it a chart.
    expected: { result: SPAN_REFUSED, work: {} },
    run: moveTo('C', 1),
  },
  {
    check: 'drawings.sheet-ops.move-one-sheet',
    ids: [MOVE, APPLY_MOVE],
    state: 'active',
    books: [chartBook(ONE_SHEET, 'linked')],
    expected: { result: { ok: true, sheets: ['A', 'C', 'B'] }, work: {} },
    run: moveTo('C', 1),
  },
  {
    check: 'drawings.sheet-ops.move-unreadable-chart',
    ids: [MOVE, APPLY_MOVE],
    state: 'active',
    books: [chartBook(SPAN, 'linked', NOT_TEXT)],
    // The chart that the drawing links to is not text, so no range in it is known: the move is
    // refused with `causeUnreadable`.
    expected: { result: { ...SPAN_REFUSED, unreadable: true }, work: {} },
    run: moveRead('C', 1),
  },
  {
    check: 'drawings.sheet-ops.move-no-workbook',
    ids: [MOVE, APPLY_MOVE],
    state: 'active',
    books: [chartBook(SPAN, 'typed')],
    expected: { result: NO_WORKBOOK, work: {} },
    run: moveTo('C', 1, true),
  },
  {
    check: 'drawings.structure.linked-part-names-sheet',
    ids: [STRUCTURE],
    state: 'active',
    books: [structureBook({ kind: 'linked', text: 'S!A1' })],
    expected: { result: LINKED, work: LINKED_WORK },
    run: blockS,
  },
  {
    check: 'drawings.structure.linked-part-other-sheet',
    ids: [STRUCTURE],
    state: 'active',
    books: [structureBook({ kind: 'linked', text: 'T!A1' })],
    expected: { result: null, work: LINKED_WORK },
    run: blockS,
  },
  {
    check: 'drawings.structure.linked-chain-names-sheet',
    ids: [STRUCTURE],
    state: 'active',
    books: [structureBook({ kind: 'chain', text: 'S!A1' })],
    // The drawing, its relationships part, the first part, its relationships part and the second.
    expected: { result: LINKED, work: linkedWork(5) },
    run: blockS,
  },
  {
    check: 'drawings.structure.linked-part-unchecked',
    ids: [STRUCTURE],
    state: 'active',
    books: [structureBook({ kind: 'unchecked' })],
    // The linked part is not text: the scan stops at it and cannot check it.
    expected: {
      result: { code: 'structure-blocked', kind: 'unchecked-link', name: 'T' },
      work: LINKED_WORK,
    },
    run: blockS,
  },
  {
    check: 'drawings.structure.revision-reuses-verdicts',
    ids: [STRUCTURE],
    state: 'active',
    books: [
      structureBook({ kind: 'linked', text: 'T!A1' }),
      structureBook({ kind: 'linked', text: 'S!A1' }),
    ],
    // The revision changes a part that no scan read: both sheets reuse their verdicts. The second
    // check compares the one record with the package once: its drawing and its three names (the
    // relationships part of the drawing, the linked part, and the absent relationships part of
    // the linked part, which the scan looks up because the linked part does not name `S`).
    expected: {
      result: [null, null],
      work: {
        structureChecks: 2,
        structureSheetVisits: 2,
        structureSheetReuses: 2,
        sheetIndexBuilds: 2,
        structureLinkedRecords: 1,
        structureLinkedRefs: 3,
        structureLinkedLookups: 4,
      },
    },
    run: blockRevision('/xl/styles.xml'),
  },
  {
    check: 'drawings.structure.revision-rechecks-linked-part',
    ids: [STRUCTURE],
    state: 'active',
    books: [
      structureBook({ kind: 'linked', text: 'T!A1' }),
      structureBook({ kind: 'linked', text: 'S!A1' }),
    ],
    // The revision changes the part that the drawing of `T` links to. `T` keeps its part, its
    // relationships and its drawing, and is checked again; `S` reuses its verdict. The compared
    // record misses on item1.xml (lookup 3), so the second scan builds a new record with three
    // references: the linked part names `S`, so the scan stops before its relationships part.
    expected: {
      result: [null, LINKED],
      work: {
        structureChecks: 2,
        structureSheetVisits: 3,
        structureSheetReuses: 1,
        sheetIndexBuilds: 2,
        structureLinkedRecords: 2,
        structureLinkedRefs: 6,
        structureLinkedLookups: 3,
      },
    },
    run: blockRevision('/xl/custom/item1.xml'),
  },
  {
    check: 'drawings.structure.rows-out-of-order',
    ids: [STRUCTURE],
    state: 'active',
    books: [structureBook({ kind: 'rows-out-of-order' })],
    expected: { result: { code: 'invalid-sheet', kind: null, name: null }, work: STRUCTURE_WORK },
    run: blockS,
  },
  {
    check: 'drawings.structure.drawing-location-link',
    ids: [STRUCTURE],
    state: 'active',
    books: [structureBook({ kind: 'hyperlink', target: '#A1', external: false })],
    // A location on the edited sheet names a cell that the edit can move.
    expected: {
      result: { code: 'structure-blocked', kind: 'drawing', name: null },
      work: STRUCTURE_WORK,
    },
    run: blockS,
  },
  {
    check: 'drawings.structure.drawing-web-link',
    ids: [STRUCTURE],
    state: 'active',
    books: [
      structureBook({ kind: 'hyperlink', target: 'https://example.invalid/', external: true }),
    ],
    expected: { result: null, work: STRUCTURE_WORK },
    run: blockS,
  },
  {
    check: 'drawings.preview-cache.dispose-releases-entries',
    ids: [DISPOSE],
    state: 'active',
    books: [chartBook(SPAN, 'typed')],
    // The read after `dispose` decodes the part again, and the disposed cache keeps nothing.
    expected: {
      result: {
        first: 'chartSpace',
        before: { size: 1, retained: CHART_BYTES },
        after: { size: 0, retained: 0 },
        again: 'chartSpace',
        size: 0,
        work: {
          ...zeroWork,
          decodedObjects: 2,
          decodedBytes: 2 * CHART_BYTES,
          notRetained: 1,
        },
      },
      work: {},
    },
    run: ([pkg], call) => {
      const k = cacheCalls(call, {});
      const part = chartOf(pkg!);
      const first = k.read(part);
      const before = k.held();
      k.dispose();
      const after = k.held();
      const again = k.read(part);
      return { first, before, after, again, size: k.held().size, work: k.work() };
    },
  },
  {
    check: 'drawings.preview-cache.dispose-clears-refusals',
    ids: [DISPOSE],
    state: 'active',
    books: [chartBook(SPAN, 'typed')],
    // A refusal is kept until `dispose`: the second read is a hit, the third refuses again.
    expected: {
      result: {
        reads: ['too-large', 'too-large', 'too-large'],
        size: 0,
        work: { ...zeroWork, cacheHits: 1, refusedParts: 2 },
      },
      work: {},
    },
    run: ([pkg], call) => {
      const k = cacheCalls(call, { maxPartBytes: 16 });
      const part = chartOf(pkg!);
      const reads = [k.read(part), k.read(part)];
      k.dispose();
      reads.push(k.read(part));
      return { reads, size: k.held().size, work: k.work() };
    },
  },
  {
    check: 'drawings.preview-cache.disposed-keeps-nothing',
    ids: [DISPOSE],
    state: 'disposed',
    books: [chartBook(SPAN, 'typed')],
    // A second `dispose` changes nothing. Each read model is built again, and none is kept.
    expected: {
      result: {
        first: 'chartSpace',
        held: { size: 0, retained: 0 },
        models: ['chartSpace', 'chartSpace'],
        size: 0,
        work: {
          ...zeroWork,
          decodedObjects: 3,
          decodedBytes: 3 * CHART_BYTES,
          notRetained: 2,
          modelsBuilt: 2,
        },
      },
      work: {},
    },
    run: ([pkg], call) => {
      const k = cacheCalls(call, {});
      const part = chartOf(pkg!);
      const first = k.read(part);
      k.dispose();
      k.dispose();
      const held = k.held();
      const models = [k.derived(part), k.derived(part)];
      return { first, held, models, size: k.held().size, work: k.work() };
    },
  },
  {
    check: 'drawings.preview-cache.disposed-keeps-no-refusal',
    ids: [DISPOSE],
    state: 'disposed',
    books: [chartBook(SPAN, 'typed')],
    // A disposed cache records no refusal: each read refuses again, with no hit.
    expected: {
      result: {
        reads: ['too-large', 'too-large'],
        size: 0,
        work: { ...zeroWork, refusedParts: 2 },
      },
      work: {},
    },
    run: ([pkg], call) => {
      const k = cacheCalls(call, { maxPartBytes: 16 });
      const part = chartOf(pkg!);
      k.dispose();
      k.dispose();
      const reads = [k.read(part), k.read(part)];
      return { reads, size: k.held().size, work: k.work() };
    },
  },
];

/** The fixed checks, in run order. */
export const SOURCE_CASES: readonly OwnerCase[] = CASES;
/** The allowlist of check IDs. */
export const CHECK_IDS: readonly string[] = CASES.map((k) => k.check);
