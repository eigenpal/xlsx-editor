// The save copy of a workbook with pivot tables (change `workbook-pivot-tables`, task 1.4; design,
// "Standalone and connected saves"). A source edit of the session writes `@invalid="1"` on each
// cache that it can make out of date (`x:pivotCacheDefinition`, `CT_PivotCacheDefinition`,
// ECMA-376 Part 1, 18.10.1.67) in the package that a save writes, and never in the live package.
// A reopened copy then shows the reports as stale with no opened package. Every other byte stays.

import { beforeEach, describe, expect, test } from 'bun:test';
import { readZip, writeZip } from '@eigenpal/ooxml-core';
import {
  buildPivotWorkbook,
  PIVOT_CONTENT_TYPE,
  PIVOT_REL,
  PIVOT_REPORT_CASES,
  SALES,
} from '../../../../../scripts/fixtures/pivot-report-cases.ts';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import {
  readXlsx,
  saveXlsx,
  WorkbookDocumentStore,
  type WorkbookOp,
  type XlsxPackage,
} from '../index.ts';
import { pivotTablePreview } from '../pivot/pivot-preview.ts';
import {
  applySaveCopyOps,
  pivotCacheInvalidations,
  withInvalidFlag,
} from '../pivot/pivot-invalidation.ts';
import { pivotWorkTestRecorder } from '../pivot/pivot-work.ts';
import { xmlPartOf } from '../package/package.ts';
import { child } from '../package/query.ts';
import { parseCellRef } from '../cell-ref.ts';
import { cellKey, sheetIndex } from '../workbook/sheet-index.ts';

const work = pivotWorkTestRecorder();
beforeEach(() => work.reset());

const CACHE = '/xl/pivotCache/pivotCacheDefinition1.xml';
const enc = new TextEncoder();
const dec = new TextDecoder();

function open(bytes: Uint8Array): XlsxPackage {
  const read = readXlsx(bytes);
  if (!read.ok) throw new Error(read.error.reason);
  return read.pkg;
}

const num = (sheet: string, ref: string, value: number): WorkbookOp => ({
  op: 'setCellValue',
  sheet,
  ref,
  value: { type: 'number', value },
});

const states = (pkg: XlsxPackage, opened?: XlsxPackage) =>
  pivotTablePreview(pkg, opened ? { opened } : {}).tables.map((t) => [t.name, t.state, t.stale]);

function entries(bytes: Uint8Array): Map<string, Uint8Array> {
  const zip = readZip(bytes);
  if (!zip.ok) throw new Error(zip.reason);
  return new Map([...zip.entries].map(([k, v]) => [k.startsWith('/') ? k : `/${k}`, v]));
}

/** The names of the entries whose bytes differ between two saves. */
function changedEntries(a: Uint8Array, b: Uint8Array): string[] {
  const x = entries(a);
  const y = entries(b);
  return [...new Set([...x.keys(), ...y.keys()])]
    .filter((k) => {
      const p = x.get(k);
      const q = y.get(k);
      return !p || !q || p.length !== q.length || p.some((v, i) => v !== q[i]);
    })
    .sort();
}

const binary = (pkg: XlsxPackage, name: string) => {
  const part = pkg.parts.get(name);
  if (part?.kind !== 'binary') throw new Error(`${name} is not kept as bytes`);
  return part.bytes;
};

/** The stored `x:v` of a cell of a reopened copy. */
function storedValue(pkg: XlsxPackage, sheet: number, ref: string): string | undefined {
  const part = xmlPartOf(pkg, `/xl/worksheets/sheet${sheet}.xml`);
  const at = parseCellRef(ref);
  if (!part || !at) return undefined;
  const cell = sheetIndex(part).cells.get(cellKey(at.row, at.col))?.el;
  const v = child(cell, 'x:v');
  return v?.children.map((n) => (n.type === 'text' ? n.value : '')).join('');
}

describe('the worked case: C2 10 to 25', () => {
  test('the save copy flags the shared cache; the live package and history stay', () => {
    const original = buildPivotWorkbook();
    const store = new WorkbookDocumentStore(open(original));
    const opened = store.package;
    expect(store.transact([num('Data', 'C2', 25)]).ok).toBe(true);
    const live = store.package;
    const revision = store.revision;
    expect(states(live, opened)).toEqual([
      ['Sales', 'stale', ['source-edited']],
      ['Filtered', 'stale', ['source-edited']],
    ]);
    const copy = store.saveCopy();
    expect(copy).not.toBe(live);
    // The live package, the revision, and the history are as they were.
    expect(store.package).toBe(live);
    expect(store.revision).toBe(revision);
    expect(store.canUndo).toBe(true);
    expect(store.canRedo).toBe(false);
    expect(binary(live, CACHE)).toBe(binary(opened, CACHE));
    // Only the cache definition part differs from the live package.
    expect([...copy.parts].filter(([k, v]) => live.parts.get(k) !== v).map(([k]) => k)).toEqual([
      CACHE,
    ]);
    // One root attribute is added: every other byte stays, also `@refreshOnLoad`.
    const was = dec.decode(binary(opened, CACHE));
    const now = dec.decode(binary(copy, CACHE));
    expect(now).toBe(was.replace('<pivotCacheDefinition', '<pivotCacheDefinition invalid="1"'));
    // A second call before the next commit gives the same copy at no cost.
    work.reset();
    expect(store.saveCopy()).toBe(copy);
    expect(Object.values(work.snapshot()).every((n) => n === 0)).toBe(true);
  });

  test('edit, undo, redo, save, reopen: both reports are stale, and the stored cells stay', () => {
    const original = buildPivotWorkbook();
    const store = new WorkbookDocumentStore(open(original));
    expect(store.transact([num('Data', 'C2', 25)]).ok).toBe(true);
    expect(store.undo().ok).toBe(true);
    expect(store.redo().ok).toBe(true);
    const saved = saveXlsx(store.saveCopy());
    // Against a save with no edit, the cache definition part and the edited source sheet are the
    // only changed entries.
    expect(changedEntries(saveXlsx(open(original)), saved)).toEqual([
      CACHE,
      '/xl/worksheets/sheet1.xml',
    ]);
    const reopened = open(saved);
    expect(states(reopened)).toEqual([
      ['Sales', 'stale', ['cache-invalid']],
      ['Filtered', 'stale', ['cache-invalid']],
    ]);
    // The source holds 25, and the stored total stays 60: nothing refreshed or calculated.
    expect(storedValue(reopened, 1, 'C2')).toBe('25');
    expect(storedValue(reopened, 2, 'D7')).toBe('60');
    // The flag is in the file, and the records part is byte for byte.
    expect(dec.decode(entries(saved).get(CACHE)!)).toContain(' invalid="1"');
    const records = '/xl/pivotCache/pivotCacheRecords1.xml';
    expect(entries(saved).get(records)).toEqual(entries(original).get(records)!);
    // A later save of the reopened copy keeps the flag and writes the part again unchanged.
    const again = new WorkbookDocumentStore(reopened);
    expect(again.transact([num('Data', 'C3', 31)]).ok).toBe(true);
    expect(again.saveCopy().parts.get(CACHE)).toBe(reopened.parts.get(CACHE));
  });

  test('undo back to the opened content flags nothing', () => {
    const original = buildPivotWorkbook();
    const store = new WorkbookDocumentStore(open(original));
    store.transact([num('Data', 'C2', 25)]);
    expect(store.undo().ok).toBe(true);
    work.reset();
    expect(store.saveCopy()).toBe(store.package);
    // The content check reads no report and no cache part.
    expect(work.snapshot()).toMatchObject({ tablePartsRead: 0, cachePartsRead: 0 });
    const saved = saveXlsx(store.saveCopy());
    for (const [name, bytes] of entries(original))
      if (/pivot/.test(name)) expect(entries(saved).get(name)).toEqual(bytes);
    expect(states(open(saved))).toEqual([
      ['Sales', 'unverified', []],
      ['Filtered', 'unverified', []],
    ]);
  });

  test('a value written back by a later edit flags nothing', () => {
    const store = new WorkbookDocumentStore(open(buildPivotWorkbook()));
    store.transact([num('Data', 'C2', 25)]);
    store.transact([num('Data', 'C2', 10)]);
    expect(store.saveCopy()).toBe(store.package);
  });

  test('a store with no edit saves the opened package, with no work', () => {
    const store = new WorkbookDocumentStore(open(buildPivotWorkbook()));
    work.reset();
    expect(store.saveCopy()).toBe(store.package);
    expect(Object.values(work.snapshot()).every((n) => n === 0)).toBe(true);
  });

  test('a structural copy with the opened content flags nothing and keeps the pivot bytes', () => {
    const original = buildPivotWorkbook();
    const store = new WorkbookDocumentStore(open(original));
    const opened = store.package;
    // A write that ends where it started: new part objects with the opened content.
    expect(
      store.transact([
        num('Data', 'C2', 9),
        { op: 'clearValues', sheet: 'Data', ref: 'Z99' },
        num('Data', 'C2', 10),
      ]).ok
    ).toBe(true);
    expect(store.package).not.toBe(opened);
    work.reset();
    expect(store.saveCopy()).toBe(store.package);
    expect(work.snapshot()).toMatchObject({ tablePartsRead: 0, cachePartsRead: 0 });
    const saved = entries(saveXlsx(store.saveCopy()));
    for (const [name, bytes] of entries(original))
      if (/pivot/.test(name)) expect(saved.get(name)).toEqual(bytes);
  });

  test('an added sheet flags no cache whose source and binding are certain', () => {
    const original = buildPivotWorkbook();
    const store = new WorkbookDocumentStore(open(original));
    expect(store.transact([{ op: 'addSheet', name: 'Notes', index: 2 }]).ok).toBe(true);
    expect(store.saveCopy()).toBe(store.package);
    const saved = saveXlsx(store.saveCopy());
    for (const [name, bytes] of entries(original))
      if (/pivot/.test(name)) expect(entries(saved).get(name)).toEqual(bytes);
    expect(states(open(saved))).toEqual([
      ['Sales', 'unverified', []],
      ['Filtered', 'unverified', []],
    ]);
  });

  test('a refused or empty transaction keeps the save copy as the package', () => {
    const store = new WorkbookDocumentStore(open(buildPivotWorkbook()));
    expect(store.transact([{ op: 'insertRows', sheet: 'Data', start: 1, count: 1 }]).ok).toBe(
      false
    );
    expect(store.transact([]).ok).toBe(true);
    expect(store.saveCopy()).toBe(store.package);
  });
});

describe('what the store keeps of a save copy', () => {
  /** Collects until every reference in `refs` that nothing holds is gone, at most 10 times. */
  async function collect(refs: readonly WeakRef<object>[], alive: readonly WeakRef<object>[]) {
    for (let i = 0; i < 10 && refs.some((r) => !alive.includes(r) && r.deref()); i += 1) {
      await Bun.sleep(0);
      Bun.gc(true);
    }
    return refs.map((r) => r.deref() !== undefined);
  }

  test('a later commit releases the save copy, its package, and its written cache part', async () => {
    const store = new WorkbookDocumentStore(open(buildPivotWorkbook()));
    const refs = (() => {
      store.transact([num('Data', 'C2', 25)]);
      const live = store.package;
      const copy = store.saveCopy();
      const part = copy.parts.get(CACHE)!;
      expect(part).not.toBe(live.parts.get(CACHE));
      expect(store.transact([num('Data', 'C3', 77)]).ok).toBe(true);
      return [new WeakRef(live), new WeakRef(copy), new WeakRef(part)];
    })();
    // No save runs between the commit and the check.
    expect(await collect(refs, [])).toEqual([false, false, false]);
    // The next save copy is made from the current package, with the flag.
    expect(dec.decode(binary(store.saveCopy(), CACHE))).toContain(' invalid="1"');
  });

  test('an undo that keeps the content releases the save copy of the replaced package', async () => {
    const store = new WorkbookDocumentStore(open(buildPivotWorkbook()));
    store.transact([num('Data', 'C2', 25)]);
    const refs = (() => {
      // A write that ends where it started: new objects with the same content, kept apart so
      // the batch path does not merge them.
      const r = store.transact([
        num('Data', 'C2', 9),
        { op: 'clearValues', sheet: 'Data', ref: 'Z99' },
        num('Data', 'C2', 25),
      ]);
      expect(r.ok).toBe(true);
      const live = store.package;
      const copy = store.saveCopy();
      const part = copy.parts.get(CACHE)!;
      const revision = store.revision;
      // The undo leaves every part as it was: no revision, and the store replaces its package.
      expect(store.undo().ok).toBe(true);
      expect(store.revision).toBe(revision);
      expect(store.package).not.toBe(live);
      return [new WeakRef(live), new WeakRef(copy), new WeakRef(part)];
    })();
    expect(await collect(refs, [])).toEqual([false, false, false]);
    expect(dec.decode(binary(store.saveCopy(), CACHE))).toContain(' invalid="1"');
  });

  test('control: the save copy of the current package stays until the next commit', async () => {
    const store = new WorkbookDocumentStore(open(buildPivotWorkbook()));
    store.transact([num('Data', 'C2', 25)]);
    const ref = (() => new WeakRef(store.saveCopy()))();
    expect(await collect([ref], [ref])).toEqual([true]);
    expect(store.saveCopy()).toBe(ref.deref()!);
  });
});

describe('which caches a source edit flags', () => {
  const flagged = (bytes: Uint8Array, ops: readonly WorkbookOp[]) => {
    const store = new WorkbookDocumentStore(open(bytes));
    expect(store.transact(ops).ok).toBe(true);
    return pivotCacheInvalidations(store.package, open(bytes)).map((op) => op.part);
  };

  test('an edit outside the source range of a certain cache flags nothing', () => {
    expect(flagged(buildPivotWorkbook(), [num('Data', 'E9', 1)])).toEqual([]);
  });

  test('an edit of the stored output flags nothing: the cache is not out of date', () => {
    // The report's own output is not its source (18.10.1.67 names a cache that needs a refresh).
    expect(flagged(buildPivotWorkbook(), [num('Report', 'D7', 61)])).toEqual([]);
  });

  test('a source by a defined name is uncertain: any edit flags its cache', () => {
    expect(flagged(PIVOT_REPORT_CASES['named-source'](), [num('Data', 'E9', 1)])).toEqual([CACHE]);
  });

  test('a missing source sheet is uncertain: any edit flags its cache', () => {
    expect(flagged(PIVOT_REPORT_CASES['missing-source'](), [num('Data', 'E9', 1)])).toEqual([
      CACHE,
    ]);
  });

  test('a report whose cache is not certain flags each candidate on any edit', () => {
    // The report names cache id 5, and the workbook lists the part for id 9 only.
    expect(flagged(PIVOT_REPORT_CASES['unlisted-cache'](), [num('Data', 'E9', 1)])).toEqual([
      CACHE,
    ]);
  });

  test('an external source is never flagged: a workbook edit does not change it', () => {
    expect(flagged(PIVOT_REPORT_CASES.external(), [num('Data', 'C2', 25)])).toEqual([]);
  });

  test('a cache that already states the flag is not written again', () => {
    expect(flagged(PIVOT_REPORT_CASES['invalid-cache'](), [num('Data', 'C2', 25)])).toEqual([]);
    const damaged = buildPivotWorkbook({ cache: { attrs: 'invalid="maybe"' } });
    expect(flagged(damaged, [num('Data', 'C2', 25)])).toEqual([]);
  });

  test('a stated false flag is replaced, with its quote kept', () => {
    const bytes = buildPivotWorkbook({ cache: { attrs: "invalid='0'" } });
    const store = new WorkbookDocumentStore(open(bytes));
    store.transact([num('Data', 'C2', 25)]);
    const text = dec.decode(binary(store.saveCopy(), CACHE));
    expect(text).toContain(" invalid='1'");
    expect(text).not.toContain('invalid="1"');
    expect(states(open(saveXlsx(store.saveCopy())))[0]).toEqual([
      'Sales',
      'stale',
      ['cache-invalid'],
    ]);
  });

  test('a cache part that does not parse keeps its bytes: an incomplete save is allowed', () => {
    const bytes = buildPivotWorkbook({ cache: { rawXml: '<pivotCacheDefinition' } });
    const store = new WorkbookDocumentStore(open(bytes));
    store.transact([num('Data', 'C2', 25)]);
    expect(store.saveCopy()).toBe(store.package);
    // The preview reports the part as unreadable before and after a reopen.
    const problems = pivotTablePreview(open(saveXlsx(store.saveCopy()))).tables[0]!.problems;
    expect(problems.map((p) => p.code)).toContain('unreadable-cache');
  });

  test('a cache whose field list is ambiguous still gets the flag on its root', () => {
    const bytes = buildPivotWorkbook({
      cache: { fieldsXml: '<cacheField name="A"/><extra xmlns="urn:example:x"/>' },
    });
    const store = new WorkbookDocumentStore(open(bytes));
    store.transact([num('Data', 'C2', 25)]);
    expect(dec.decode(binary(store.saveCopy(), CACHE))).toContain(' invalid="1"');
  });

  test('a workbook with no pivot cache saves its package, with no pivot work', () => {
    const bytes = buildXlsx({ sheets: [{ name: 'Data', rows: row(1, [c('A1', 1)]) }] });
    const store = new WorkbookDocumentStore(open(bytes));
    store.transact([num('Data', 'A1', 2)]);
    work.reset();
    expect(store.saveCopy()).toBe(store.package);
    expect(Object.values(work.snapshot()).every((n) => n === 0)).toBe(true);
  });

  test('one plan reads each cache part once and no records part', () => {
    const store = new WorkbookDocumentStore(open(buildPivotWorkbook()));
    store.transact([num('Data', 'C2', 25)]);
    work.reset();
    store.saveCopy();
    const counts = work.snapshot();
    expect(counts.recordsPartsRead).toBe(0);
    expect(counts.cachePartsRead).toBeLessThanOrEqual(1);
    expect(counts.tablePartsRead).toBeLessThanOrEqual(2);
    // The comparison visits the cells of the source rows, not the grid.
    expect(counts.comparedCells).toBeLessThanOrEqual(24);
  });
});

describe('the work of one plan', () => {
  /**
   * `reports` reports on one sheet that all name cache id 5, and `caches` cache parts that the
   * workbook lists, each under id 5: with more than one part, no report has a certain cache.
   */
  function sharedIds(reports: number, caches: number): Uint8Array {
    const zip = readZip(
      buildPivotWorkbook({
        reports: Array.from({ length: reports }, (_, i) => ({
          ...SALES,
          name: `P${i}`,
          ref: `A${i * 6 + 3}`,
          output: undefined,
        })),
      })
    );
    if (!zip.ok) throw new Error(zip.reason);
    const m = new Map(zip.entries);
    const edit = (name: string, f: (text: string) => string) =>
      m.set(name, enc.encode(f(dec.decode(m.get(name)!))));
    for (let i = 2; i <= caches; i += 1) {
      const name = `/xl/pivotCache/pivotCacheDefinition${i}.xml`;
      m.set(name, m.get(CACHE)!);
      edit('/[Content_Types].xml', (t) =>
        t.replace(
          '</Types>',
          `<Override PartName="${name}" ContentType="${PIVOT_CONTENT_TYPE.cache}"/></Types>`
        )
      );
      edit('/xl/workbook.xml', (t) =>
        t.replace('</pivotCaches>', `<pivotCache cacheId="5" r:id="rIdAdd${i}"/></pivotCaches>`)
      );
      edit('/xl/_rels/workbook.xml.rels', (t) =>
        t.replace(
          '</Relationships>',
          `<Relationship Id="rIdAdd${i}" Type="${PIVOT_REL.cache}" Target="${name.slice(4)}"/></Relationships>`
        )
      );
    }
    return writeZip(m);
  }

  /** The cache part lookups and the candidate entries of one plan after a source edit. */
  function planWork(reports: number, caches: number) {
    const bytes = sharedIds(reports, caches);
    const store = new WorkbookDocumentStore(open(bytes));
    const opened = store.package;
    expect(store.transact([num('Data', 'C2', 25)]).ok).toBe(true);
    let lookups = 0;
    class Watched<K, V> extends Map<K, V> {
      override has(key: K): boolean {
        if (String(key).startsWith('/xl/pivotCache/pivotCacheDefinition')) lookups += 1;
        return super.has(key);
      }
    }
    work.reset();
    const ops = pivotCacheInvalidations({ parts: new Watched(store.package.parts) }, opened);
    expect(ops).toHaveLength(caches);
    return { lookups, candidates: work.snapshot().candidateEntries };
  }

  test('the candidates of one uncertain id are walked once, however many reports name it', () => {
    for (const n of [16, 32, 64]) {
      // Each id is summarized once: `n` candidates, not `n` for each of the `n` reports.
      // The lookups grow with the reports plus the candidates: before the candidates of an id
      // were grouped, the same cases made 384, 1,280, and 4,608 lookups. The workbook index
      // reads the workbook relationships once, not once for each sheet.
      expect(planWork(n, n)).toEqual({ lookups: 7 * n, candidates: n });
    }
  });

  test('control: one report with many candidates, and many reports with one cache', () => {
    // The workbook entries and their relationships cost a fixed number of lookups for each
    // listed part, also with one report.
    for (const n of [16, 64]) expect(planWork(1, n)).toEqual({ lookups: 5 * n + 2, candidates: n });
    // One listed part, related from every report: each report is certain, so no candidate walk.
    for (const n of [16, 64]) expect(planWork(n, 1)).toEqual({ lookups: n + 4, candidates: 0 });
  });
});

describe('the byte edit of the root start tag', () => {
  const ROOT = '<pivotCacheDefinition xmlns="urn:x" r:id="rId1" refreshOnLoad="1"><a/>';

  test('an absent flag is inserted after the element name', () => {
    const text = `<?xml version="1.0"?>\r\n<!-- note > here -->\n${ROOT}`;
    const out = withInvalidFlag(enc.encode(text));
    expect(dec.decode(out)).toBe(
      text.replace('<pivotCacheDefinition', '<pivotCacheDefinition invalid="1"')
    );
  });

  test('a stated value is replaced, also with a `>` in another attribute value', () => {
    const text = '<x:pivotCacheDefinition a="b>c" invalid = "false" b=\'1\'/>';
    expect(dec.decode(withInvalidFlag(enc.encode(text)))).toBe(
      '<x:pivotCacheDefinition a="b>c" invalid = "1" b=\'1\'/>'
    );
  });

  test('a prefixed attribute named invalid is not the flag', () => {
    const text = '<pivotCacheDefinition u:invalid="0" xmlns:u="urn:u"/>';
    expect(dec.decode(withInvalidFlag(enc.encode(text)))).toBe(
      '<pivotCacheDefinition invalid="1" u:invalid="0" xmlns:u="urn:u"/>'
    );
  });

  test('UTF-8 with a byte order mark and non-ASCII text keeps every other byte', () => {
    const body = enc.encode('<pivotCacheDefinition refreshedBy="Zoë 日本"/>');
    const bytes = new Uint8Array([0xef, 0xbb, 0xbf, ...body]);
    const out = withInvalidFlag(bytes)!;
    expect([...out.subarray(0, 3)]).toEqual([0xef, 0xbb, 0xbf]);
    expect(dec.decode(out.subarray(3))).toBe(
      '<pivotCacheDefinition invalid="1" refreshedBy="Zoë 日本"/>'
    );
  });

  for (const [name, bom, le] of [
    ['UTF-16LE', [0xff, 0xfe], true],
    ['UTF-16BE', [0xfe, 0xff], false],
  ] as const)
    test(`${name} is written in the same encoding`, () => {
      const text = '<?xml version="1.0" encoding="UTF-16"?><pivotCacheDefinition a="é"/>';
      const units = (s: string) =>
        [...s].flatMap((ch) => {
          const u = ch.charCodeAt(0);
          return le ? [u & 0xff, u >> 8] : [u >> 8, u & 0xff];
        });
      const out = withInvalidFlag(new Uint8Array([...bom, ...units(text)]))!;
      const expected = text.replace('<pivotCacheDefinition', '<pivotCacheDefinition invalid="1"');
      expect([...out]).toEqual([...bom, ...units(expected)]);
    });

  test('content that is not a start tag that the scan can read is refused', () => {
    for (const text of [
      '<!DOCTYPE x><pivotCacheDefinition/>',
      '<pivotTableDefinition/>',
      '<pivotCacheDefinition a="1',
      '<pivotCacheDefinition invalid="0" invalid="1"/>',
      '<pivotCacheDefinition a=1/>',
      '<?xml version="1.0"',
      'text<pivotCacheDefinition/>',
    ])
      expect(withInvalidFlag(enc.encode(text))).toBeUndefined();
  });

  test('an op on a part that is not a cache definition part is refused, and nothing applies', () => {
    const pkg = open(buildPivotWorkbook());
    const r = applySaveCopyOps(pkg, [
      { op: 'invalidatePivotCache', part: CACHE },
      { op: 'invalidatePivotCache', part: '/xl/pivotTables/pivotTable1.xml' },
    ]);
    expect(r.ok).toBe(false);
    if (r.ok) return;
    expect(r.rejection.part).toBe('/xl/pivotTables/pivotTable1.xml');
  });
});
