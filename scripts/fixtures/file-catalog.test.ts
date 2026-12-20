// The generated new workbooks of the save check (`file-catalog.ts`): current and deterministic,
// with the content that the file session promises, and with an edit of an unlocked input cell
// that keeps the protection. A locked cell, a structural edit, and a sheet op stay refused.

import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { readZip } from '../../packages/ooxml-core/src/zip.ts';
import {
  attr,
  cellKey,
  child,
  children,
  parseCellRef,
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
import { protectedTemplate } from '../../packages/core/src/store/__tests__/file-variants.ts';
import { fixtureCopies } from '../save-check/records.ts';
import { sessionOps, structuralOps } from '../validate-xsd.ts';
import { FILE_FIXTURES } from './file-catalog.ts';
import { fixtureSource, SAVE_FIXTURES, type GeneratedFixture } from './save-catalog.ts';

const ROOT = join(import.meta.dir, '..', '..');
const fixture = (name: string) => FILE_FIXTURES.find((f) => f.name === name)!;
const committed = (f: GeneratedFixture) =>
  new Uint8Array(readFileSync(join(ROOT, fixtureSource(f.name))));

function open(bytes: Uint8Array): XlsxPackage {
  const read = readXlsx(bytes);
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  return read.pkg;
}

const sheetRoot = (pkg: XlsxPackage, sheet: string): Element =>
  xmlPartOf(pkg, sheetByName(workbookIndex(pkg)!, sheet)!.partName!)!.root;

function cell(pkg: XlsxPackage, sheet: string, ref: string): Element | undefined {
  const a = parseCellRef(ref)!;
  const part = xmlPartOf(pkg, sheetByName(workbookIndex(pkg)!, sheet)!.partName!)!;
  return sheetIndex(part).cells.get(cellKey(a.row, a.col))?.el;
}

const value = (pkg: XlsxPackage, sheet: string, ref: string) =>
  textOf(child(cell(pkg, sheet, ref), 'x:v'));

const entries = (bytes: Uint8Array) => {
  const read = readZip(bytes);
  if (!read.ok) throw new Error('not a zip archive');
  return read.entries;
};

describe('the generated fixtures', () => {
  test('are in the save catalog, current, and the same on each generation', () => {
    for (const f of FILE_FIXTURES) {
      expect(SAVE_FIXTURES).toContain(f);
      expect(fixtureSource(f.name)).toBe(`fixtures/files/${f.name}.xlsx`);
      expect(Buffer.from(f.generate()).equals(Buffer.from(committed(f)))).toBe(true);
      expect(Buffer.from(f.generate()).equals(Buffer.from(f.generate()))).toBe(true);
    }
  });

  test('the blank workbook holds one empty sheet', () => {
    const pkg = open(committed(fixture('file-blank')));
    expect(workbookIndex(pkg)!.sheets.map((s) => s.name)).toEqual(['New sheet']);
    expect(children(child(sheetRoot(pkg, 'New sheet'), 'x:sheetData'), 'x:row')).toEqual([]);
  });

  test('a workbook from the template clears its input range and keeps the rest', () => {
    const template = open(protectedTemplate());
    for (const [name, b2, b3] of [
      ['file-template', '', ''],
      ['file-template-kept', '4', '2.5'],
    ] as const) {
      const bytes = committed(fixture(name));
      const pkg = open(bytes);
      expect([name, value(pkg, 'Form', 'B2'), value(pkg, 'Form', 'B3')]).toEqual([name, b2, b3]);
      expect(textOf(child(cell(pkg, 'Form', 'B4'), 'x:f'))).toBe('B2*B3');
      expect(child(sheetRoot(pkg, 'Form'), 'x:sheetProtection')).toBeDefined();
      const index = workbookIndex(pkg)!;
      const book = xmlPartOf(pkg, index.mainPart)!.root;
      expect(attr(child(book, 'x:workbookProtection'), 'lockStructure')).toBe('1');
      expect(textOf(child(child(book, 'x:definedNames'), 'x:definedName'))).toBe('Form!$B$2');
      const types = new TextDecoder().decode(entries(bytes).get('/[Content_Types].xml')!);
      expect(types).toContain('spreadsheetml.sheet.main+xml');
      expect(types).not.toContain('template.main+xml');
      // The part that the engine does not model keeps its bytes.
      expect(entries(bytes).get('/customXml/item1.xml')).toEqual(
        entries(protectedTemplate()).get('/customXml/item1.xml')
      );
      expect(value(template, 'Form', 'B2')).toBe('4');
    }
  });
});

describe('the save copies of the generated fixtures', () => {
  // The edit of `file-template-kept` changes an input of the stored formula in B4, so the
  // workbook asks for a full calculation on load, as every edit of a formula input does. The
  // template with its range cleared asks for one already.
  const alsoChanged: Record<string, readonly string[]> = {
    'file-blank': [],
    'file-template': [],
    'file-template-kept': ['/xl/workbook.xml'],
  };

  test('the edit writes 42 in B2, keeps the protection and changes only the expected parts', () => {
    for (const f of FILE_FIXTURES) {
      const { saved, edited } = fixtureCopies(f);
      const sheet = f.edits[0]!.sheet;
      const after = open(edited);
      expect([f.name, value(after, sheet, 'B2')]).toEqual([f.name, '42']);
      if (f.protectedSheets?.includes(sheet))
        expect(child(sheetRoot(after, sheet), 'x:sheetProtection')).toBeDefined();
      const before = entries(saved);
      const changed = [...entries(edited)].filter(
        ([name, bytes]) => !Buffer.from(bytes).equals(Buffer.from(before.get(name) ?? []))
      );
      expect([f.name, changed.map(([name]) => name).sort()]).toEqual([
        f.name,
        [sheetByName(workbookIndex(after)!, sheet)!.partName!, ...alsoChanged[f.name]!].sort(),
      ]);
      if (f.name !== 'file-blank') expect(workbookIndex(after)!.fullCalcOnLoad).toBe(true);
    }
  });

  test('negative control: each declared protected sheet refuses a locked edit and a structural edit', () => {
    for (const f of FILE_FIXTURES.filter((x) => x.protectedSheets)) {
      const pkg = open(committed(f));
      for (const sheet of f.protectedSheets!) {
        for (const ops of [
          sessionOps(sheet),
          structuralOps(sheet),
          [{ op: 'setCellValue', sheet, ref: 'B4', value: { type: 'number', value: 1 } }] as const,
          [{ op: 'renameSheet', sheet, name: 'Renamed' }] as const,
        ]) {
          const r = new WorkbookDocumentStore(pkg).transact([...ops]);
          expect([f.name, r.ok || r.rejection.code]).toEqual([f.name, 'locked']);
        }
      }
    }
    // The blank workbook takes the same edits.
    const blank = open(committed(fixture('file-blank')));
    expect(new WorkbookDocumentStore(blank).transact(sessionOps('New sheet')).ok).toBe(true);
  });
});
