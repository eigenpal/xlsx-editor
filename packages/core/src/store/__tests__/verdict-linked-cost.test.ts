// The cost of the inputs that a structure check keeps for linked parts (`sheet-verdicts.ts`,
// `drawing-links.ts`). A worksheet links a Drawings part (ECMA-376 Part 1, 12.3.8) through a
// relationship, and that drawing can relate to parts that the engine does not model. Two shapes
// once made a cross product:
//
// - aliases: many relationships of one sheet to one drawing, which relates many times to one
//   part, copied each name that the scan looked up once for each relationship;
// - owners: many sheets that link one drawing, which relates to many parts, made a weak
//   reference to each of those parts for each sheet, and compared each of them for each sheet.
//
// Each check now builds one record for each distinct linked part, the verdicts of every sheet
// share it, and a check compares it with the package once. The counts below are exact, and they
// are the same or grow by a constant step for each added link or sheet.

import { describe, expect, test } from 'bun:test';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { readXlsx, type PackagePart, type XlsxPackage } from '../package/package.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import { structureBlocker } from '../structure/structure.ts';
import { linkedRecordWork } from '../structure/sheet-verdicts.ts';
import { workProbeTestRecorder } from '../work-probe.ts';

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG_RELS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const enc = (text: string) => new TextEncoder().encode(text);
const relsXml = (targets: readonly string[]) =>
  `<Relationships xmlns="${PKG_RELS}">${targets
    .map((t, i) => `<Relationship Id="rel${i}" Type="${REL}/customXml" Target="${t}"/>`)
    .join('')}</Relationships>`;
const first = row(1, [c('A1', 1)]);
const SIZES = [1, 4, 8, 16, 32] as const;

function opened(wb: Parameters<typeof buildXlsx>[0]): XlsxPackage {
  const read = readXlsx(buildXlsx(wb));
  if (!read.ok) throw new Error('the generated workbook does not open');
  return read.pkg;
}

/**
 * Sheet `Report` links its drawing through `n` relationships, and the drawing relates `n` times
 * to one part.
 */
const aliases = (n: number) =>
  opened({
    sheets: [
      { name: 'Data', rows: first },
      {
        name: 'Report',
        rows: first,
        drawing: { anchors: '' },
        rels: Array.from(
          { length: n - 1 },
          (_, i) => [`alias${i}`, `${REL}/drawing`, '../drawings/drawing2.xml'] as const
        ),
      },
    ],
    extraParts: [
      [
        '/xl/drawings/_rels/drawing2.xml.rels',
        '',
        enc(relsXml(Array.from({ length: n }, () => '../custom/r.xml'))),
      ],
      ['/xl/custom/r.xml', '', enc('<x/>')],
    ],
  });

/** `n` sheets link one drawing, which relates to `n` parts. */
const owners = (n: number) =>
  opened({
    sheets: [
      { name: 'Data', rows: first },
      ...Array.from({ length: n }, (_, i) => ({
        name: `Report${i}`,
        rows: first,
        drawing: { anchors: '' },
      })),
    ],
    extraParts: [
      [
        '/xl/drawings/_rels/drawing2.xml.rels',
        '',
        enc(relsXml(Array.from({ length: n }, (_, i) => `../custom/r${i}.xml`))),
      ],
      ...Array.from(
        { length: n },
        (_, i) => [`/xl/custom/r${i}.xml`, '', enc('<x/>')] as [string, string, Uint8Array]
      ),
      // Each sheet relates to the one drawing.
      ...Array.from(
        { length: n },
        (_, i) =>
          [
            `/xl/worksheets/_rels/sheet${i + 2}.xml.rels`,
            '',
            enc(
              `<Relationships xmlns="${PKG_RELS}"><Relationship Id="rIdDrawing" Type="${REL}/drawing" Target="../drawings/drawing2.xml"/></Relationships>`
            ),
          ] as [string, string, Uint8Array]
      ),
    ],
  });

/** `pkg` with the part `name` set to `text`, or removed when `text` is undefined. */
function withText(pkg: XlsxPackage, name: string, text: string | undefined): XlsxPackage {
  const parts = new Map(pkg.parts);
  if (text === undefined) parts.delete(name);
  else parts.set(name, { kind: 'binary', partName: name, bytes: enc(text) } as PackagePart);
  return { parts };
}

const work = workProbeTestRecorder();
const COUNTERS = [
  'structureSheetVisits',
  'structureSheetReuses',
  'structureLinkedRecords',
  'structureLinkedRefs',
  'structureLinkedLookups',
] as const;

/** The verdict kind of a check of `Data`, and the work that the check added. */
type Measured = { readonly kind: string | undefined } & {
  readonly [K in (typeof COUNTERS)[number]]: number;
};
function measure(pkg: XlsxPackage): Measured {
  work.reset();
  linkedRecordWork.records = 0;
  linkedRecordWork.refs = 0;
  linkedRecordWork.lookups = 0;
  const kind = structureBlocker(pkg, 'Data')?.about?.kind;
  const s = work.snapshot();
  return {
    kind,
    structureSheetVisits: s.structureSheetVisits,
    structureSheetReuses: s.structureSheetReuses,
    structureLinkedRecords: linkedRecordWork.records,
    structureLinkedRefs: linkedRecordWork.refs,
    structureLinkedLookups: linkedRecordWork.lookups,
  };
}

describe('the inputs that a structure check keeps for linked parts', () => {
  test('many relationships of one sheet to one drawing share one record', () => {
    for (const n of SIZES) {
      const pkg = aliases(n);
      // One record: the drawing, its relationships part, and the one part that it relates to.
      // The relationships part of that part is absent, so it holds no reference.
      expect({ n, ...measure(pkg) }).toEqual({
        n,
        kind: undefined,
        structureSheetVisits: 2,
        structureSheetReuses: 0,
        structureLinkedRecords: 1,
        structureLinkedRefs: 3,
        structureLinkedLookups: 0,
      });
      // The next check compares the drawing and its three names once, for all `n` relationships.
      expect({ n, ...measure(pkg) }).toEqual({
        n,
        kind: undefined,
        structureSheetVisits: 0,
        structureSheetReuses: 2,
        structureLinkedRecords: 0,
        structureLinkedRefs: 0,
        structureLinkedLookups: 4,
      });
    }
  });

  test('many sheets that link one drawing share one record', () => {
    for (const n of SIZES) {
      const pkg = owners(n);
      // The drawing, its relationships part, and the `n` parts that it relates to. The
      // relationships parts of those `n` parts are absent: names without a reference.
      expect({ n, ...measure(pkg) }).toEqual({
        n,
        kind: undefined,
        structureSheetVisits: n + 1,
        structureSheetReuses: 0,
        structureLinkedRecords: 1,
        structureLinkedRefs: n + 2,
        structureLinkedLookups: 0,
      });
      // One comparison of the drawing and its `2n + 1` names, for all `n` sheets.
      expect({ n, ...measure(pkg) }).toEqual({
        n,
        kind: undefined,
        structureSheetVisits: 0,
        structureSheetReuses: n + 1,
        structureLinkedRecords: 0,
        structureLinkedRefs: 0,
        structureLinkedLookups: 2 * n + 2,
      });
    }
  });

  test('a changed part that the drawing relates to checks each owner again, compared once', () => {
    for (const n of SIZES) {
      const pkg = owners(n);
      measure(pkg);
      const last = `/xl/custom/r${n - 1}.xml`;
      // The comparison reaches the last target, before any of the targets' relationships.
      expect({ n, ...measure(withText(pkg, last, '<x/>')) }).toEqual({
        n,
        kind: undefined,
        structureSheetVisits: n,
        structureSheetReuses: 1,
        structureLinkedRecords: 1,
        structureLinkedRefs: n + 2,
        structureLinkedLookups: n + 2,
      });
      // A part that now names the edited sheet refuses the edit at the first owner. A fresh
      // workbook, so each sheet keeps one earlier verdict.
      const fresh = owners(n);
      measure(fresh);
      expect(measure(withText(fresh, last, '<x>Data!A1</x>'))).toMatchObject({
        kind: 'linked-content',
        structureSheetVisits: 1,
        structureLinkedLookups: n + 2,
      });
    }
  });

  test('the comparison stops at the first changed target', () => {
    for (const n of SIZES) {
      const pkg = owners(n);
      measure(pkg);
      // The drawing, its relationships part and r0.xml, independent of the other owners.
      const next = withText(pkg, '/xl/custom/r0.xml', '<x>Data!A1</x>');
      expect(measure(next)).toMatchObject({ kind: 'linked-content', structureLinkedLookups: 3 });
    }
  });

  test('a new drawing part is checked again, though the parts that it relates to are the same', () => {
    for (const n of SIZES) {
      const pkg = owners(n);
      measure(pkg);
      // The same content in a new part object: a revision that replaced the drawing.
      const drawing = '/xl/drawings/drawing2.xml';
      const parts = new Map(pkg.parts);
      parts.set(drawing, { ...pkg.parts.get(drawing)! });
      expect({ n, ...measure({ parts }) }).toEqual({
        n,
        kind: undefined,
        structureSheetVisits: n,
        structureSheetReuses: 1,
        structureLinkedRecords: 1,
        structureLinkedRefs: n + 2,
        structureLinkedLookups: 2 * n + 2,
      });
    }
  });

  test('a missing part that the drawing relates to refuses the edit, compared once', () => {
    for (const n of SIZES) {
      const pkg = owners(n);
      measure(pkg);
      // A missing part cannot be checked: the refusal does not claim a link to the sheet.
      expect(measure(withText(pkg, '/xl/custom/r0.xml', undefined))).toMatchObject({
        kind: 'unchecked-link',
        structureSheetVisits: 1,
        structureLinkedLookups: 3,
      });
      // A relationships part that now exists, where the scan found none, is a change too.
      const added = withText(pkg, '/xl/custom/_rels/r0.xml.rels', relsXml(['gone.xml']));
      expect(measure(added)).toMatchObject({ kind: 'unchecked-link', structureSheetVisits: 1 });
    }
  });
});

describe('the records across revisions', () => {
  /** A store of `owners(n)` after a check of `Data`, an edit of each owner, and a check each. */
  function churned(n: number) {
    const opened = owners(n);
    const store = new WorkbookDocumentStore(opened);
    measure(store.package);
    let records = 0;
    let refs = 0;
    for (let i = 0; i < n; i += 1) {
      const edit = { type: 'number', value: 42 } as const;
      expect(
        store.transact([{ op: 'setCellValue', sheet: `Report${i}`, ref: 'A1', value: edit }]).ok
      ).toBe(true);
      // The edited owner is checked again, and finds the record of the unchanged owners.
      const m = measure(store.package);
      expect({ i, kind: m.kind, visits: m.structureSheetVisits }).toEqual({
        i,
        kind: undefined,
        visits: 1,
      });
      records += m.structureLinkedRecords;
      refs += m.structureLinkedRefs;
    }
    return { opened, store, records, refs };
  }

  test('owners that the edits change one at a time share one record with the others', () => {
    for (const n of SIZES) {
      const { store, records, refs } = churned(n);
      expect({ n, records, refs }).toEqual({ n, records: 0, refs: 0 });
      // The last check compares one record: the drawing and its `2n + 1` names.
      expect({ n, ...measure(store.package) }).toEqual({
        n,
        kind: undefined,
        structureSheetVisits: 0,
        structureSheetReuses: n + 1,
        structureLinkedRecords: 0,
        structureLinkedRefs: 0,
        structureLinkedLookups: 2 * n + 2,
      });
    }
  });

  test('a changed target after the edits checks each owner again, compared once', () => {
    for (const n of SIZES) {
      const { store } = churned(n);
      const changed = withText(store.package, `/xl/custom/r${n - 1}.xml`, '<x/>');
      expect({ n, ...measure(changed) }).toEqual({
        n,
        kind: undefined,
        structureSheetVisits: n,
        structureSheetReuses: 1,
        structureLinkedRecords: 1,
        structureLinkedRefs: n + 2,
        structureLinkedLookups: n + 2,
      });
      // The next check of the changed package reuses every verdict with the new record.
      expect(measure(changed)).toMatchObject({
        structureSheetVisits: 0,
        structureLinkedRecords: 0,
        structureLinkedLookups: 2 * n + 2,
      });
      // A target that now names the sheet refuses at the first owner.
      const named = withText(store.package, `/xl/custom/r${n - 1}.xml`, '<x>Data!A1</x>');
      expect(measure(named)).toMatchObject({ kind: 'linked-content', structureSheetVisits: 1 });
    }
  });

  test('a record of a scan that stopped early does not stand for a full scan', () => {
    // A check of `Report0` stops the scan at `r0.xml`, which names that sheet: its record holds
    // fewer names than the full scan of a check of `Data`.
    const pkg = withText(owners(4), '/xl/custom/r0.xml', '<x>Report0!A1</x>');
    expect(structureBlocker(pkg, 'Report0')?.about?.kind).toBe('linked-content');
    expect(measure(pkg).kind).toBeUndefined();
    // So a change of a part that only the full scan read still refuses the edit of `Data`.
    expect(measure(withText(pkg, '/xl/custom/r3.xml', '<x>Data!A1</x>')).kind).toBe(
      'linked-content'
    );
  });

  test('the package before the edits reuses its verdicts with the same record', () => {
    for (const n of SIZES) {
      const { opened, store } = churned(n);
      const reused = {
        kind: undefined,
        structureSheetVisits: 0,
        structureSheetReuses: n + 1,
        structureLinkedRecords: 0,
        structureLinkedRefs: 0,
        structureLinkedLookups: 2 * n + 2,
      };
      expect({ n, ...measure(opened) }).toEqual({ n, ...reused });
      expect({ n, ...measure(store.package) }).toEqual({ n, ...reused });
    }
  });
});

describe('the verdicts that a sheet keeps', () => {
  test('stay at four, so a check compares at most four records of each linked part', () => {
    for (const n of SIZES) {
      const pkg = owners(n);
      measure(pkg);
      const last = `/xl/custom/r${n - 1}.xml`;
      // Each revision replaces the part, so each check adds one verdict to each sheet.
      for (let k = 0; k < 10; k += 1) measure(withText(pkg, last, '<x/>'));
      expect({ n, ...measure(withText(pkg, last, '<x/>')) }).toEqual({
        n,
        kind: undefined,
        structureSheetVisits: n,
        structureSheetReuses: 1,
        structureLinkedRecords: 1,
        structureLinkedRefs: n + 2,
        structureLinkedLookups: 4 * (n + 2),
      });
    }
  });
});

describe('the records release the parts that a revision replaced', () => {
  /**
   * The replaced parts that are still reachable after `trials` workbooks each replace one part
   * that their drawing relates to, when only the last package of each is kept. The verdicts of
   * the sheets stay in the cache, because the sheet parts are the same objects.
   */
  function aliveAfterReplace(trials: number): { alive: number; kept: XlsxPackage[] } {
    const refs: WeakRef<PackagePart>[] = [];
    const kept: XlsxPackage[] = [];
    (() => {
      for (let t = 0; t < trials; t += 1) {
        const pkg = owners(4);
        structureBlocker(pkg, 'Data');
        refs.push(new WeakRef(pkg.parts.get('/xl/custom/r0.xml')!));
        const next = withText(pkg, '/xl/custom/r0.xml', '<x/>');
        structureBlocker(next, 'Data');
        kept.push(next);
      }
    })();
    for (let k = 0; k < 4; k += 1) Bun.gc(true);
    return { alive: refs.filter((r) => r.deref() !== undefined).length, kept };
  }

  test('a kept verdict does not keep a replaced part alive', () => {
    const { alive, kept } = aliveAfterReplace(8);
    // The kept packages still reuse their verdicts.
    expect(measure(kept[7]!)).toMatchObject({ kind: undefined, structureSheetVisits: 0 });
    // A conservative collector can keep a few objects of the stack. A record that held its
    // parts strongly would keep all 8.
    expect(alive).toBeLessThan(4);
  });
});
