// The item workbooks of the save check (`items-catalog.ts`) against the expected data that the
// catalog states: current and deterministic, the pinned digests, the parts and relationships,
// the formula text and the stored values, no request for a calculation, and save copies that
// keep all of them after reopening. The parts validate against the SpreadsheetML schema of
// ECMA-376 Part 4. xmllint must be installed, as for `scripts/validate-xsd.test.ts`: a missing
// xmllint fails the test.

import { afterAll, describe, expect, test } from 'bun:test';
import { createHash } from 'node:crypto';
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { readZip } from '../../packages/ooxml-core/src/zip.ts';
import {
  attr,
  child,
  children,
  parseXmlPart,
  readXlsx,
  textOf,
  type Element,
} from '../../packages/core/src/store/index.ts';
import { fixtureCopies } from '../save-check/records.ts';
import { runXmllint } from '../validate-xsd.ts';
import { buildXlsx } from './builder.ts';
import type { Fixture } from './catalog.ts';
import {
  ITEMS_CALC_PR,
  ITEMS_CELLS,
  ITEMS_EDITED_CALC_PR,
  ITEMS_EDIT,
  ITEMS_EXPECTED,
  ITEMS_FIXTURES,
  type ItemsCell,
  type ItemsFixtureName,
} from './items-catalog.ts';
import { fixtureSource, SAVE_FIXTURES } from './save-catalog.ts';

const ROOT = join(import.meta.dir, '..', '..');
const SML = join(ROOT, 'reference/ecma-376/part4/transitional-schemas/sml.xsd');
const SHEET = 'xl/worksheets/sheet1.xml';
const dir = mkdtempSync(join(tmpdir(), 'xlsx-items-fixtures-'));
afterAll(() => rmSync(dir, { recursive: true, force: true }));

/**
 * The SHA-256 of each committed file, and of its content: the sorted part names with the
 * SHA-256 of each part, one `name sha256` line each. The content digest does not depend on the
 * zip container. A change of the builder or of the catalog changes both, on purpose.
 */
const DIGESTS: Readonly<Record<ItemsFixtureName, { file: string; content: string }>> = {
  'items-manual': {
    file: '34e9cf8b6d2172489b3b0d1a10e08b087bead8cabcfeb2bd4e875b34e946b8d3',
    content: 'b3618d278268950e32d574bce6e4f62b1c82fa8eb0d161b41b3e0ee3c8b1b0cb',
  },
};

const committed = (f: Fixture) => new Uint8Array(readFileSync(join(ROOT, fixtureSource(f.name))));
const sha256 = (bytes: Uint8Array | string) => createHash('sha256').update(bytes).digest('hex');

/** The parts of a package by name, with no leading `/`. */
function parts(bytes: Uint8Array): ReadonlyMap<string, Uint8Array> {
  const read = readZip(bytes);
  if (!read.ok) throw new Error('not a zip archive');
  return new Map([...read.entries].map(([name, data]) => [name.replace(/^\//, ''), data]));
}

const contentDigest = (bytes: Uint8Array) =>
  sha256(
    [...parts(bytes)]
      .sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0))
      .map(([name, data]) => `${name} ${sha256(data)}\n`)
      .join('')
  );

const text = (bytes: Uint8Array, name: string) => new TextDecoder().decode(parts(bytes).get(name)!);

function tree(bytes: Uint8Array, name: string): Element {
  const r = parseXmlPart(`/${name}`, text(bytes, name));
  if (!r.ok) throw new Error(`${name}: ${r.reason}`);
  return r.part.root;
}

/**
 * Every cell of the worksheet as the file stores it, read here from the XML with no engine
 * model: the shared string or the number of `x:v`, and the text of `x:f`.
 */
function storedCells(bytes: Uint8Array): ItemsCell[] {
  const sst = parts(bytes).has('xl/sharedStrings.xml')
    ? children(tree(bytes, 'xl/sharedStrings.xml'), 'x:si').map((si) => textOf(child(si, 'x:t')))
    : [];
  const out: ItemsCell[] = [];
  for (const r of children(child(tree(bytes, SHEET), 'x:sheetData'), 'x:row'))
    for (const cell of children(r, 'x:c')) {
      const v = textOf(child(cell, 'x:v'));
      const f = child(cell, 'x:f');
      const t = attr(cell, 't');
      const value =
        t === 's' ? sst[Number(v)]! : t === 'inlineStr' ? textOf(child(cell, 'x:is')) : Number(v);
      out.push({ ref: attr(cell, 'r')!, value, ...(f ? { formula: textOf(f) } : {}) });
    }
  return out;
}

/** The relationships of the worksheet: `[type suffix, target]`, in document order. */
function sheetRels(bytes: Uint8Array): [string, string][] {
  const name = 'xl/worksheets/_rels/sheet1.xml.rels';
  if (!parts(bytes).has(name)) return [];
  return [
    ...text(bytes, name).matchAll(/<Relationship [^>]*?Type="([^"]+)" Target="([^"]+)"/g),
  ].map((m) => [m[1]!.replace(/^.*\//, ''), m[2]!]);
}

/** Every relationship target of the package: `rels part -> [id, target]`, for a comparison. */
function relTargets(bytes: Uint8Array): Record<string, string[]> {
  const out: Record<string, string[]> = {};
  for (const name of [...parts(bytes).keys()].filter((n) => n.endsWith('.rels')).sort())
    out[name] = [...text(bytes, name).matchAll(/Id="([^"]+)"[^>]*?Target="([^"]+)"/g)].map(
      (m) => `${m[1]} ${m[2]}`
    );
  return out;
}

/**
 * The content of a part with no lexical detail: each element with its namespace, its sorted
 * attributes, and its children, with no whitespace-only text. A writer may spell an empty
 * element `<a></a>` or `<a/>`.
 */
function content(bytes: Uint8Array, name: string): string {
  const data = parts(bytes).get(name);
  if (!data) return '';
  if (!/\.(xml|rels|vml)$/.test(name)) return sha256(data);
  const walk = (el: Element): unknown => [
    `${el.ns}|${el.local}`,
    el.attrs.map((a) => `${a.ns}|${a.local}=${a.value}`).sort(),
    el.children
      .filter((c) => c.type === 'element' || c.value.trim() !== '')
      .map((c) => (c.type === 'element' ? walk(c) : c.value)),
  ];
  return JSON.stringify(walk(tree(bytes, name)));
}

const calcPr = (bytes: Uint8Array) => {
  const el = child(tree(bytes, 'xl/workbook.xml'), 'x:calcPr')!;
  return Object.fromEntries(el.attrs.map((a) => [a.local, a.value]));
};

describe('the item fixtures', () => {
  test('are in the save catalog, current, and the same on each build', () => {
    expect(ITEMS_FIXTURES.map((f) => f.name).sort()).toEqual(Object.keys(ITEMS_EXPECTED).sort());
    for (const f of ITEMS_FIXTURES) {
      expect(SAVE_FIXTURES).toContain(f);
      expect(fixtureSource(f.name)).toBe(`fixtures/items/${f.name}.xlsx`);
      expect(f.edits).toEqual([ITEMS_EDIT]);
      const built = buildXlsx(f.workbook());
      expect(Buffer.from(built).equals(Buffer.from(committed(f)))).toBe(true);
      expect(Buffer.from(buildXlsx(f.workbook())).equals(Buffer.from(built))).toBe(true);
    }
  });

  test('have the pinned file and content digests', () => {
    for (const f of ITEMS_FIXTURES) {
      const bytes = committed(f);
      expect([f.name, sha256(bytes), contentDigest(bytes)]).toEqual([
        f.name,
        DIGESTS[f.name as ItemsFixtureName].file,
        DIGESTS[f.name as ItemsFixtureName].content,
      ]);
    }
  });

  test('hold the parts and worksheet relationships of their expectation, all internal', () => {
    for (const f of ITEMS_FIXTURES) {
      const want = ITEMS_EXPECTED[f.name as ItemsFixtureName];
      const bytes = committed(f);
      expect([f.name, [...parts(bytes).keys()].sort()]).toEqual([f.name, [...want.parts]]);
      expect([f.name, sheetRels(bytes)]).toEqual([f.name, want.sheetRels.map((r) => [...r])]);
      for (const [name, data] of parts(bytes)) {
        const body = new TextDecoder().decode(data);
        expect([
          f.name,
          name,
          /TargetMode="External"|refreshOnLoad|fullCalcOnLoad/.test(body),
        ]).toEqual([f.name, name, false]);
        expect(name).not.toMatch(
          /connections|externalLink|queryTable|vbaProject|activeX|ctrlProp|embeddings/
        );
      }
    }
  });

  test('store the formula text and the results of section 2, and ask for no calculation', () => {
    for (const f of ITEMS_FIXTURES) {
      const want = ITEMS_EXPECTED[f.name as ItemsFixtureName];
      const bytes = committed(f);
      expect([f.name, storedCells(bytes)]).toEqual([f.name, [...want.cells]]);
      expect([f.name, calcPr(bytes)]).toEqual([f.name, { ...ITEMS_CALC_PR }]);
      expect(child(tree(bytes, SHEET), 'x:sheetCalcPr')).toBeUndefined();
      // The reader of the engine opens the file with no refusal.
      expect(readXlsx(bytes).ok).toBe(true);
    }
  });

  test('the catalog states the lines of section 2 of the acceptance cases', () => {
    // Copied by hand from `acceptance.md`, section 2, so that a change of the catalog shows here.
    const table = [
      ['A1', 'Item'],
      ['B1', 'Quantity'],
      ['C1', 'Price'],
      ['D1', 'Total'],
      ['A2', 'A'],
      ['B2', 2],
      ['C2', 5],
      ['D2', 10, 'B2*C2'],
      ['A3', 'B'],
      ['B3', 3],
      ['C3', 7],
      ['D3', 21, 'B3*C3'],
      ['D4', 31, 'SUM(D2:D3)'],
    ] as const;
    expect(ITEMS_CELLS).toEqual(
      table.map(([ref, value, formula]) => ({ ref, value, ...(formula ? { formula } : {}) }))
    );
  });

  test('the stored results agree with the arithmetic of the inputs', () => {
    const value = (ref: string) => ITEMS_CELLS.find((c) => c.ref === ref)!.value as number;
    expect(value('D2')).toBe(value('B2') * value('C2'));
    expect(value('D3')).toBe(value('B3') * value('C3'));
    expect(value('D4')).toBe(value('D2') + value('D3'));
  });

  test('the manual workbook has no optional object', () => {
    const bytes = committed(ITEMS_FIXTURES.find((f) => f.name === 'items-manual')!);
    const sheet = tree(bytes, SHEET);
    for (const name of [
      'x:sheetProtection',
      'x:legacyDrawing',
      'x:drawing',
      'x:tableParts',
      'x:extLst',
      'x:hyperlinks',
      'x:dataValidations',
      'x:conditionalFormatting',
      'x:autoFilter',
      'x:mergeCells',
    ])
      expect([name, child(sheet, name)]).toEqual([name, undefined]);
    for (const r of children(child(sheet, 'x:sheetData'), 'x:row')) {
      expect(attr(r, 'hidden')).toBeUndefined();
      expect(child(r, 'x:extLst')).toBeUndefined();
    }
    const workbook = tree(bytes, 'xl/workbook.xml');
    expect(child(workbook, 'x:definedNames')).toBeUndefined();
    expect(child(workbook, 'x:workbookProtection')).toBeUndefined();
  });

  test('the outcome of the manual case agrees with section 2 after the edit', () => {
    const { outcome } = ITEMS_EXPECTED['items-manual'];
    const value = (ref: string) =>
      ref === ITEMS_EDIT.ref
        ? ITEMS_EDIT.value
        : (ITEMS_CELLS.find((c) => c.ref === ref)!.value as number);
    const d2 = value('B2') * value('C2');
    const d3 = value('B3') * value('C3');
    expect(outcome.calculated).toEqual([
      { ref: 'D2', before: 10, after: d2 },
      { ref: 'D3', before: 21, after: d3 },
      { ref: 'D4', before: 31, after: d2 + d3 },
    ]);
    // Only the cells whose result changes are evaluated.
    expect(outcome.evaluated).toEqual(
      outcome.calculated.filter((c) => c.before !== c.after).map((c) => c.ref)
    );
  });
});

describe('the save copies', () => {
  test('keep the formula text and the stored values after reopening; the edit evaluates nothing', () => {
    for (const f of ITEMS_FIXTURES) {
      const want = ITEMS_EXPECTED[f.name as ItemsFixtureName];
      const { saved, edited } = fixtureCopies(f);
      expect([f.name, storedCells(saved)]).toEqual([f.name, [...want.cells]]);
      // The edit writes the quantity, and the stored results stay as the file had them.
      expect([f.name, storedCells(edited)]).toEqual([
        f.name,
        want.cells.map((c) => (c.ref === ITEMS_EDIT.ref ? { ...c, value: ITEMS_EDIT.value } : c)),
      ]);
      expect([f.name, calcPr(saved)]).toEqual([f.name, { ...ITEMS_CALC_PR }]);
      expect([f.name, calcPr(edited)]).toEqual([f.name, { ...ITEMS_EDITED_CALC_PR }]);
      for (const copy of [saved, edited]) {
        expect([f.name, relTargets(copy)]).toEqual([f.name, relTargets(committed(f))]);
        expect([f.name, sheetRels(copy)]).toEqual([f.name, want.sheetRels.map((r) => [...r])]);
        expect(readXlsx(copy).ok).toBe(true);
      }
    }
  });

  test('keep the content of every part, and the bytes of every opaque part', () => {
    for (const f of ITEMS_FIXTURES) {
      const want = ITEMS_EXPECTED[f.name as ItemsFixtureName];
      const original = committed(f);
      const { saved, edited } = fixtureCopies(f);
      // The saved copy changes no content. The edited copy changes the edited cell and the
      // calculation flag only.
      for (const [copy, changed] of [
        [saved, []],
        [edited, ['xl/workbook.xml', SHEET]],
      ] as const) {
        expect([f.name, [...parts(copy).keys()].sort()]).toEqual([f.name, [...want.parts]]);
        const differ = want.parts.filter((name) => content(original, name) !== content(copy, name));
        expect([f.name, differ]).toEqual([f.name, [...changed]]);
        for (const name of want.opaqueParts)
          expect([
            f.name,
            name,
            Buffer.from(parts(copy).get(name)!).equals(Buffer.from(parts(original).get(name)!)),
          ]).toEqual([f.name, name, true]);
      }
    }
  });

  test('every SpreadsheetML part validates against the schema, original, saved, and edited', () => {
    const files: string[] = [];
    for (const f of ITEMS_FIXTURES) {
      const { saved, edited } = fixtureCopies(f);
      for (const [label, bytes] of [
        ['original', committed(f)],
        ['saved', saved],
        ['edited', edited],
      ] as const)
        for (const name of [
          'xl/workbook.xml',
          SHEET,
          'xl/styles.xml',
          'xl/sharedStrings.xml',
          ...(parts(bytes).has('xl/comments1.xml') ? ['xl/comments1.xml'] : []),
        ]) {
          const file = join(dir, `${f.name}-${label}-${name.replace(/\//g, '_')}`);
          writeFileSync(file, parts(bytes).get(name)!);
          files.push(file);
        }
    }
    const out = runXmllint(['--noout', '--nonet', '--schema', SML, ...files]);
    expect(out.split('\n').filter((l) => l && !l.endsWith(' validates'))).toEqual([]);
    expect(out.split('\n').filter((l) => l.endsWith(' validates'))).toHaveLength(files.length);
  });
});
