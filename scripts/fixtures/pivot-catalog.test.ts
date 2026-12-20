// The pivot table reports of the save check (`pivot-catalog.ts`): current and deterministic,
// stored-only, with stored output that an independent reading of the source rows gives, a
// preview that names each report and never calls its output current, and save copies that keep
// every pivot part and unknown extension byte for byte. Each pivot part validates against the
// SpreadsheetML schema of ECMA-376 Part 4. xmllint must be installed, as for
// `scripts/validate-xsd.test.ts`: a missing xmllint fails the test.

import { afterAll, describe, expect, test } from 'bun:test';
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { readZip } from '../../packages/ooxml-core/src/zip.ts';
import {
  attr,
  child,
  children,
  parseXmlPart,
  pivotTablePreview,
  readXlsx,
  sheetByName,
  sheetIndex,
  textOf,
  workbookIndex,
  WorkbookDocumentStore,
  xmlPartOf,
  type Element,
  type XlsxPackage,
} from '../../packages/core/src/store/index.ts';
import { fixtureCopies } from '../save-check/records.ts';
import { runXmllint } from '../validate-xsd.ts';
import type { Fixture } from './catalog.ts';
import { PIVOT_EDIT, PIVOT_FIXTURES } from './pivot-catalog.ts';
import { UNKNOWN_EXTENSION_MARK } from './pivot-report-cases.ts';
import { buildXlsx } from './builder.ts';
import { fixtureSource, SAVE_FIXTURES } from './save-catalog.ts';

const ROOT = join(import.meta.dir, '..', '..');
const SML = join(ROOT, 'reference/ecma-376/part4/transitional-schemas/sml.xsd');
const PIVOT_TYPE = /spreadsheetml\.pivot(Table|CacheDefinition|CacheRecords)\+xml$/;
const dir = mkdtempSync(join(tmpdir(), 'xlsx-pivot-fixtures-'));
afterAll(() => rmSync(dir, { recursive: true, force: true }));

const fixture = (name: string) => PIVOT_FIXTURES.find((f) => f.name === name)!;
const committed = (f: Fixture) => new Uint8Array(readFileSync(join(ROOT, fixtureSource(f.name))));

function open(bytes: Uint8Array): XlsxPackage {
  const read = readXlsx(bytes);
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  return read.pkg;
}

function entries(bytes: Uint8Array): ReadonlyMap<string, Uint8Array> {
  const read = readZip(bytes);
  if (!read.ok) throw new Error('not a zip archive');
  return read.entries;
}

const text = (bytes: Uint8Array, name: string) =>
  new TextDecoder().decode(entries(bytes).get(name)!);

function tree(bytes: Uint8Array, name: string): Element {
  const r = parseXmlPart(name, text(bytes, name));
  if (!r.ok) throw new Error(`${name}: ${r.reason}`);
  return r.part.root;
}

/** The pivot parts of a copy, by the content types of `[Content_Types].xml`. */
function pivotParts(bytes: Uint8Array): string[] {
  const types = text(bytes, '/[Content_Types].xml');
  return [...types.matchAll(/<Override PartName="([^"]+)" ContentType="([^"]+)"\/>/g)]
    .filter((m) => PIVOT_TYPE.test(m[2]!))
    .map((m) => m[1]!)
    .sort();
}

/** The stored value of each cell of a sheet, by reference. The fixtures store no shared string. */
function cellsOf(pkg: XlsxPackage, sheet: string): Map<string, string> {
  const part = xmlPartOf(pkg, sheetByName(workbookIndex(pkg)!, sheet)!.partName!)!;
  const out = new Map<string, string>();
  for (const cell of sheetIndex(part).cells.values()) {
    const t = attr(cell.el, 't');
    expect(t).not.toBe('s');
    out.set(
      attr(cell.el, 'r')!,
      t === 'inlineStr' ? textOf(child(cell.el, 'x:is')) : textOf(child(cell.el, 'x:v'))
    );
  }
  return out;
}

const edit = (pkg: XlsxPackage, sheet: string, ref: string) => {
  const store = new WorkbookDocumentStore(pkg);
  const r = store.transact([
    { op: 'setCellValue', sheet, ref, value: { type: 'number', value: 42 } },
  ]);
  if (!r.ok) throw new Error(r.rejection.detail);
  return store;
};

describe('the pivot fixtures', () => {
  test('are in the save catalog, current, and the same on each build', () => {
    for (const f of PIVOT_FIXTURES) {
      expect(SAVE_FIXTURES).toContain(f);
      expect(fixtureSource(f.name)).toBe(`fixtures/pivot/${f.name}.xlsx`);
      expect(Buffer.from(buildXlsx(f.workbook())).equals(Buffer.from(committed(f)))).toBe(true);
    }
  });

  test('are stored-only: no external target, connection, refresh on open, or stale cache', () => {
    for (const f of PIVOT_FIXTURES) {
      const bytes = committed(f);
      for (const [name, data] of entries(bytes)) {
        const body = new TextDecoder().decode(data);
        expect([
          f.name,
          name,
          /TargetMode="External"|refreshOnLoad|invalid="|example\.invalid/.test(body),
        ]).toEqual([f.name, name, false]);
        expect(name).not.toMatch(/connections|externalLink|queryTable/);
      }
      // Every internal relationship names a part of the package.
      for (const [name, data] of entries(bytes)) {
        if (!name.endsWith('.rels')) continue;
        const base = name.replace(/_rels\/([^/]*)\.rels$/, '');
        for (const m of new TextDecoder().decode(data).matchAll(/Target="([^"]+)"/g)) {
          const target = m[1]!.startsWith('/')
            ? m[1]!
            : new URL(m[1]!, `file://${base === '/' ? '/' : base}`).pathname;
          expect([f.name, name, entries(bytes).has(target)]).toEqual([f.name, name, true]);
        }
      }
    }
  });
});

describe('the stored values', () => {
  test('the output of each report is the sum of the source rows, as an independent reading gives it', () => {
    for (const f of PIVOT_FIXTURES) {
      const pkg = open(committed(f));
      const data = cellsOf(pkg, 'Data');
      const rows: [string, string, number][] = [];
      for (let r = 2; data.has(`A${r}`) && data.has(`C${r}`); r += 1)
        rows.push([data.get(`A${r}`)!, data.get(`B${r}`)!, Number(data.get(`C${r}`))]);
      expect(rows).toEqual([
        ['East', 'A', 10],
        ['East', 'B', 30],
        ['West', 'A', 20],
      ]);
      const sum = (keep: (x: [string, string, number]) => boolean) =>
        rows.filter(keep).reduce((s, x) => s + x[2], 0);
      const report = cellsOf(pkg, 'Report');
      ['East', 'West'].forEach((region, i) => {
        expect(report.get(`A${5 + i}`)).toBe(region);
        ['A', 'B'].forEach((product, j) => {
          const total = sum((x) => x[0] === region && x[1] === product);
          // A combination with no source row stays empty.
          expect(report.get(`${'BC'[j]}${5 + i}`)).toBe(total === 0 ? undefined : String(total));
        });
        expect(report.get(`D${5 + i}`)).toBe(String(sum((x) => x[0] === region)));
      });
      ['A', 'B'].forEach((product, j) =>
        expect(report.get(`${'BC'[j]}7`)).toBe(String(sum((x) => x[1] === product)))
      );
      expect(report.get('D7')).toBe(String(sum(() => true)));
      // `Filtered` selects the item of its page field, whose caption is in G1.
      expect(report.get('F4')).toBe(String(sum((x) => x[1] === report.get('G1'))));
    }
  });

  test('the records decode to the source rows, and the cache with no records says so', () => {
    const bytes = committed(fixture('pivot-shared-cache'));
    const cache = tree(bytes, '/xl/pivotCache/pivotCacheDefinition1.xml');
    const shared = children(child(cache, 'x:cacheFields'), 'x:cacheField').map((field) =>
      children(child(field, 'x:sharedItems'), 'x:s').map((s) => attr(s, 'v'))
    );
    const records = children(tree(bytes, '/xl/pivotCache/pivotCacheRecords1.xml'), 'x:r').map(
      (r) => [
        ...children(r, 'x:x').map((x, i) => shared[i]![Number(attr(x, 'v'))]),
        ...children(r, 'x:n').map((n) => attr(n, 'v')),
      ]
    );
    expect(records).toEqual([
      ['East', 'A', '10'],
      ['East', 'B', '30'],
      ['West', 'A', '20'],
    ]);
    expect(attr(cache, 'recordCount')).toBe('3');
    const missing = committed(fixture('pivot-missing-records'));
    expect(attr(tree(missing, '/xl/pivotCache/pivotCacheDefinition1.xml'), 'saveData')).toBe('0');
    expect(pivotParts(missing)).not.toContain('/xl/pivotCache/pivotCacheRecords1.xml');
  });

  test('the item lists of each report agree with its stored output', () => {
    const bytes = committed(fixture('pivot-shared-cache'));
    const items = (part: string, list: string) => {
      const el = child(tree(bytes, part), list);
      const all = children(el, 'x:i');
      expect(attr(el, 'count')).toBe(String(all.length));
      return all.map((i) => `${attr(i, 't') ?? ''}${attr(child(i, 'x:x'), 'v') ?? ''}`);
    };
    for (const list of ['x:rowItems', 'x:colItems']) {
      // Region or product items in shared item order, then the grand total.
      expect(items('/xl/pivotTables/pivotTable1.xml', list)).toEqual(['', '1', 'grand']);
      expect(items('/xl/pivotTables/pivotTable2.xml', list)).toEqual(['data']);
    }
  });
});

describe('the preview and the save copies', () => {
  test('the preview names both reports over one cache, and their output is unverified', () => {
    for (const f of PIVOT_FIXTURES) {
      const preview = pivotTablePreview(open(committed(f)));
      expect(preview.problems).toEqual([]);
      expect(
        preview.tables.map((t) => [t.name, t.sheet, t.cachePart, t.state, t.problems.length])
      ).toEqual([
        ['Sales', 'Report', '/xl/pivotCache/pivotCacheDefinition1.xml', 'unverified', 0],
        ['Filtered', 'Report', '/xl/pivotCache/pivotCacheDefinition1.xml', 'unverified', 0],
      ]);
    }
  });

  test('the edit leaves each report unverified, and a save of the editor flags no cache', () => {
    for (const f of PIVOT_FIXTURES) {
      const opened = open(committed(f));
      const store = edit(opened, PIVOT_EDIT.sheet, PIVOT_EDIT.ref);
      expect(store.saveCopy()).toBe(store.package);
      const preview = pivotTablePreview(store.package, { opened });
      expect(preview.tables.map((t) => t.state)).toEqual(['unverified', 'unverified']);
    }
  });

  test('negative control: an edit of a source cell makes both reports stale and flags the cache', () => {
    const opened = open(committed(fixture('pivot-shared-cache')));
    const store = edit(opened, 'Data', 'C2');
    expect(pivotTablePreview(store.package, { opened }).tables.map((t) => t.state)).toEqual([
      'stale',
      'stale',
    ]);
    expect(store.saveCopy()).not.toBe(store.package);
  });

  test('a save keeps every pivot part, and the edit changes the source sheet only', () => {
    for (const f of PIVOT_FIXTURES) {
      const source = committed(f);
      const { saved, edited } = fixtureCopies(f);
      const parts = pivotParts(source);
      expect(parts.length).toBeGreaterThanOrEqual(3);
      for (const copy of [saved, edited]) {
        expect(pivotParts(copy)).toEqual(parts);
        for (const part of parts) expect(text(copy, part)).toBe(text(source, part));
      }
      const before = entries(saved);
      const changed = [...entries(edited)]
        .filter(([name, data]) => !Buffer.from(data).equals(Buffer.from(before.get(name) ?? [])))
        .map(([name]) => name);
      expect([f.name, changed]).toEqual([f.name, ['/xl/worksheets/sheet1.xml']]);
      expect(cellsOf(open(edited), 'Data').get(PIVOT_EDIT.ref)).toBe(String(PIVOT_EDIT.value));
    }
  });

  test('the unknown extensions stay in the edited copy', () => {
    const { edited } = fixtureCopies(fixture('pivot-unknown-extensions'));
    for (const part of [
      '/xl/pivotTables/pivotTable1.xml',
      '/xl/pivotCache/pivotCacheDefinition1.xml',
    ])
      expect(text(edited, part)).toContain(`<ext uri="${UNKNOWN_EXTENSION_MARK}">`);
  });
});

describe('the schema', () => {
  let serial = 0;
  /** xmllint's verdict for each text, by label. */
  function verdicts(inputs: readonly (readonly [string, string])[]): Map<string, string> {
    const files = inputs.map(([label, body]) => {
      serial += 1;
      const path = join(dir, `part${serial}.xml`);
      writeFileSync(path, body);
      return [label, path] as const;
    });
    const out = runXmllint(['--noout', '--schema', SML, ...files.map(([, path]) => path)]);
    return new Map(
      files.map(([label, path]) => [
        label,
        out.includes(`${path} validates`)
          ? 'validates'
          : out
              .split('\n')
              .filter((l) => l.includes(path))
              .join('\n') || 'no verdict',
      ])
    );
  }

  test('every pivot part validates against sml.xsd, as built, saved, and edited', () => {
    const inputs: [string, string][] = [];
    for (const f of PIVOT_FIXTURES) {
      const source = committed(f);
      const { saved, edited } = fixtureCopies(f);
      for (const [kind, copy] of [
        ['source', source],
        ['saved', saved],
        ['edited', edited],
      ] as const)
        for (const part of pivotParts(copy))
          inputs.push([`${f.name} ${kind} ${part}`, text(copy, part)]);
    }
    expect(inputs.length).toBe(33);
    for (const [label, verdict] of verdicts(inputs))
      expect(`${label}: ${verdict}`).toBe(`${label}: validates`);
  });

  test('negative control: a report with its row items after the data fields fails', () => {
    const good = text(committed(fixture('pivot-shared-cache')), '/xl/pivotTables/pivotTable1.xml');
    const items = /<rowItems[^>]*>.*?<\/rowItems>/.exec(good)![0];
    const bad = good.replace(items, '').replace('</dataFields>', `</dataFields>${items}`);
    expect(verdicts([['bad', bad]]).get('bad')).toContain('fails to validate');
  });
});
